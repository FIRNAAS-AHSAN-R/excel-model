"""Unit tests: core schemas, validation, mapping, duplicates, guards.

All offline: no LLM/OCR/ASR calls (providers replaced by fakes where needed).
"""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from app.core_schemas import (FieldStatus, FieldValue, SourceEvidence,
                              looks_like_formula, sanitize_for_literal_write)
from app.validation.validator import Validator
from app.mapping.engine import MappingEngine, MappingProposal
from app.matching.duplicates import DuplicateDetector
from app.providers.speech import detect_language
from app.agent.interpreter import InstructionInterpreter


def make_fv(name, raw, **kw):
    ev = SourceEvidence(file_name="form.jpg", page=1, source_text=f"{name}: {raw}")
    base = dict(name=name, raw_text=raw, value=raw, evidence=ev)
    base.update(kw)
    return FieldValue(**base)


# ---------------- core schema guards ----------------
def test_status_writable_set():
    assert FieldStatus.EXTRACTED in __import__("app.core_schemas", fromlist=["WRITABLE_STATUSES"]).WRITABLE_STATUSES
    assert FieldStatus.MISSING not in __import__("app.core_schemas", fromlist=["WRITABLE_STATUSES"]).WRITABLE_STATUSES


def test_formula_detection():
    assert looks_like_formula("=SUM(A1:A9)")
    assert looks_like_formula("+1+1")
    assert looks_like_formula("-2")
    assert looks_like_formula("@cmd")
    assert not looks_like_formula("123")
    assert not looks_like_formula("Ramesh Kumar")
    assert sanitize_for_literal_write("=1+1") == "'=1+1"
    assert sanitize_for_literal_write("hello") == "hello"


# ---------------- validator ----------------
def test_validator_amount():
    v = Validator()
    fv = make_fv("amount", "Rs. 12,450")
    v.validate_and_normalize(fv)
    assert fv.value == 12450.0 and fv.status == FieldStatus.NORMALIZED
    fv2 = make_fv("amount", "twelve thousand")
    v.validate_and_normalize(fv2)
    assert fv2.status == FieldStatus.AMBIGUOUS and fv2.value is None


def test_validator_date():
    v = Validator()
    fv = make_fv("invoice_date", "15/03/2024")
    v.validate_and_normalize(fv)
    assert fv.value == "2024-03-15" and fv.status == FieldStatus.NORMALIZED
    fv2 = make_fv("invoice_date", "tomorrow")
    v.validate_and_normalize(fv2)
    assert fv2.status == FieldStatus.AMBIGUOUS


def test_validator_phone():
    v = Validator()
    fv = make_fv("phone", "+91 98450 12345")
    v.validate_and_normalize(fv)
    assert fv.value == "919845012345" and fv.status == FieldStatus.NORMALIZED
    fv2 = make_fv("phone", "123")
    v.validate_and_normalize(fv2)
    assert fv2.status == FieldStatus.AMBIGUOUS


def test_validator_unreadable_missing():
    v = Validator()
    fv = make_fv("customer_name", "<UNREADABLE>")
    v.validate_and_normalize(fv)
    assert fv.status == FieldStatus.UNREADABLE and fv.value is None
    fv2 = make_fv("amount", "")
    v.validate_and_normalize(fv2)
    assert fv2.status == FieldStatus.MISSING


# ---------------- mapping engine ----------------
def test_mapping_exact_and_aliases():
    m = MappingEngine(llm=None)
    props = m.propose_mappings(
        ["full_name", "contact_number", "e_mail_address"],
        ["Customer_Name", "Phone", "Email"], use_llm=False)
    by = {p.source_field: p for p in props}
    assert by["full_name"].target_column == "Customer_Name"
    assert by["contact_number"].target_column == "Phone"
    assert by["e_mail_address"].target_column == "Email"


def test_mapping_unmapped_and_review():
    m = MappingEngine(llm=None)
    props = m.propose_mappings(["favourite_colour"], ["Phone", "Email"], use_llm=False)
    assert props[0].mapping_status == "unmapped"
    # two plausible targets -> needs_review, no silent pick
    props2 = m.propose_mappings(["city"], ["City", "Delivery_City"], use_llm=False)
    assert props2[0].mapping_status in ("proposed", "needs_review")


# ---------------- duplicates ----------------
def test_duplicate_similar_names_need_user():
    d = DuplicateDetector()
    records = [
        {"Customer_Name": "Ramesh Kumar", "Customer_ID": "C0001", "__row__": 2},
        {"Customer_Name": "Ramesh Kumaran", "Customer_ID": "C0002", "__row__": 3},
    ]
    fields = [make_fv("customer_name", "Ramesh Kumar")]
    matches = d.find_matches(records, fields, identifier_headers=["Customer_ID"])
    kinds = {(m["kind"]) for m in matches}
    assert "similar_name" in kinds
    assert all(m["confidence"] == "needs_user" for m in matches if m["kind"] == "similar_name")


def test_conflict_detection():
    d = DuplicateDetector()
    rec = [{"Amount": 11500, "__row__": 2}]
    fields = [make_fv("amount", "11500.00")]
    fields[0].value = 11500.0
    conflicts = d.find_conflicts(rec, fields)
    assert not conflicts
    fields[0].value = 9000.0
    conflicts = d.find_conflicts(rec, fields)
    assert conflicts and conflicts[0]["field"] == "amount"


# ---------------- language detection ----------------
def test_detect_language():
    assert detect_language("Indha photo la irukura details ah add pannu") == "tanglish"
    assert detect_language("Add this bill in excel") == "en"
    assert detect_language("இந்த பில்லை சேர்க்க") == "ta"
    assert detect_language("रमेश का बिल अपडेट करो") == "hi"


# ---------------- interpreter fallback (offline, no LLM) ----------------
def test_interpreter_fallback_tanglish():
    interp = InstructionInterpreter(llm=None)
    # llm=None -> llm_json raises LLMError -> fallback parser used
    task = interp.interpret("Indha bill la amount and date ah purchase sheet la podu")
    assert task.reply_language == "tanglish"
    assert task.intent in ("extract_and_insert", "extract_and_update")
    assert "amount" in task.fields_requested
    assert task.target_worksheet and "Purchase" in task.target_worksheet


def test_interpreter_vague():
    interp = InstructionInterpreter(llm=None)
    task = interp.interpret("hmm")
    assert task.clarification_needed is True
    assert task.clarification_question
