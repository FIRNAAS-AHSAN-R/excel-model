"""InstructionInterpreter: user text/speech -> InternalTask (pipeline step 6).

Never trusted blindly: output is validated field-by-field; anything the model
fails to fill deterministically becomes clarification_needed. Multilingual:
the reply language follows the user's language. The model only interprets the
INSTRUCTION, never the document data.
"""
from __future__ import annotations

import re
from typing import Optional

from app.core_schemas import DocumentType, Intent, InternalTask
from app.document_intelligence.engine import INJECTION_GUARD
from app.providers.llm import LLMError, get_llm, llm_json
from app.providers.speech import detect_language

SYSTEM = (
    "You convert a user's spoken/written instruction about Excel data entry into "
    "a STRICT JSON task. Users may use imperfect English, Tamil, Hinglish, Tanglish "
    "(Tamil written in Latin script) or Hindi. "
    "Reply ONLY with JSON: "
    '{"intent": "extract_and_insert|extract_and_update|answer_question|find_records|'
    'compare_document_vs_workbook|clarification|unknown", '
    '"document_type": one of invoice|receipt|purchase_order|sales_order|customer_registration|'
    'employee_form|attendance_sheet|inventory_record|expense_statement|tabular_document|general_document|null, '
    '"fields_requested": ["..."], '
    '"target_worksheet": string|null, '
    '"mode": "add|update|compare|null", '
    '"identifiers": {"field": "value from the instruction"}, '
    '"confidence": 0-1, '
    '"clarification_needed": boolean, '
    '"clarification_question": string|null, '
    '"reply_language": "en|ta|hi|tanglish|hi-en", '
    '"notes": ["..."]} . '
    "RULES: identifiers may only contain values literally present in the instruction. "
    "target_worksheet must come from the user's words ONLY (they may name a sheet "
    "like 'purchase sheet' or 'customer excel'); set null if not stated. "
    "If the instruction is too vague to act on, set clarification_needed=true with a "
    "short question IN THE USER'S LANGUAGE. " + INJECTION_GUARD
)


class InstructionInterpreter:
    def __init__(self, llm=None):
        self.llm = llm or get_llm()

    def interpret(self, text: str, transcript_source: str = "text") -> InternalTask:
        text = (text or "").strip()
        lang = detect_language(text)
        task = InternalTask(original_text=text, transcript_source=transcript_source,
                            reply_language=lang)
        try:
            out = llm_json(SYSTEM, text)
            if not isinstance(out, dict):
                raise LLMError("bad shape")
            task.intent = (Intent(out["intent"])
                           if out.get("intent") in Intent._value2member_map_ else Intent.UNKNOWN)
            if out.get("document_type") in DocumentType._value2member_map_:
                task.document_type = DocumentType(out["document_type"])
            task.fields_requested = [f for f in (out.get("fields_requested") or []) if isinstance(f, str)]
            tw = out.get("target_worksheet")
            if isinstance(tw, str) and tw.strip():
                tw = self._clean_sheet_name(tw)
            else:
                tw = None
            task.target_worksheet = tw
            mode = out.get("mode")
            task.mode = mode if mode in ("add", "update", "compare") else None
            idents = out.get("identifiers")
            task.identifiers = {str(k): str(v) for k, v in idents.items()} if isinstance(idents, dict) else {}
            try:
                task.confidence = max(0.0, min(1.0, float(out.get("confidence") or 0)))
            except Exception:
                task.confidence = 0.0
            task.clarification_needed = bool(out.get("clarification_needed"))
            task.clarification_question = out.get("clarification_question")
            rl = out.get("reply_language")
            if rl in ("en", "ta", "hi", "tanglish", "hi-en"):
                task.reply_language = rl
            # low confidence -> clarification, not guessing
            if task.confidence < 0.35 and task.intent in (Intent.UNKNOWN, Intent.CLARIFICATION):
                task.clarification_needed = True
                task.clarification_question = task.clarification_question or \
                    self._default_question(lang)
        except LLMError:
            task = self._fallback_parse(text, lang, transcript_source)
        return task

    @staticmethod
    def _default_question(lang: str) -> str:
        return {
            "ta": "மன்னிக்கவும், என்ன செய்ய வேண்டும் என்பதை மேலும் தெளிவாகச் சொல்லுங்கள்.",
            "hi": "कृपया थोड़ा स्पष्ट करें कि क्या करना है।",
            "tanglish": "Konjam clear-a solliyaa? Enna panna vendum?",
            "hi-en": "Thoda clear kar do, kya karna hai?",
        }.get(lang, "Could you rephrase that? What should I do with the data?")

    # ---- sheet name cleaning: the model often echoes instruction fragments ----
    SHEET_STOP = {"add", "this", "the", "in", "excel", "sheet", "please", "put", "podu",
                 "pannu", "panra", "update", "la", "ah", "ku", "and", "details",
                 "irukura", "irukka", "irundha", "all", "make", "bill", "into", "to",
                 "indha", "idhu", "anna", "da", "di", "va", "from", "of", "with",
                 "number", "old", "row", "already", "sheet", "excel", "workbook"}
    SHEET_VALID = {"customer", "customers", "invoice", "invoices", "purchase", "expenses",
                   "expense", "sales", "inventory", "stock", "attendance", "employees",
                   "staff", "orders", "payments", "receipts", "ledger", "data"}

    @classmethod
    def _clean_sheet_name(cls, raw: str) -> Optional[str]:
        """Strip instruction words the LLM echoed; keep a plausible sheet name.

        'La Irukura Details Ah Customer' -> 'Customer';
        'Purchase' stays; 'Add This Bill In' -> None (no sheet named).
        """
        words = re.findall(r"[A-Za-z\u0900-\u097f\u0b80-\u0bff]+", raw)
        keep = [w for w in words if w.lower() not in cls.SHEET_STOP]
        if not keep:
            return None
        # a sheet name is 1-2 words; longer = instruction fragment
        if len(keep) > 2:
            # keep the trailing noun-ish words only if they look like a sheet
            tail = [w for w in keep if w.lower() in cls.SHEET_VALID]
            if tail:
                keep = tail[-2:]
            else:
                return None
        name = " ".join(keep).title()
        return name or None

    # ---------- deterministic fallback (keeps core usable without the LLM) ----------
    ADD_RE = re.compile(r"\b(add|insert|put|new|create|podu|pannu|daalo|jodo|append|register|சேர்க்க|पोड़ू)\b", re.I)
    UPDATE_RE = re.compile(r"\b(update|modify|change|edit|update pannu|update panra|புதுப்பி|अपडेट)\b", re.I)
    FIND_RE = re.compile(r"\b(find|search|look|irukka\?|already|இருக்க|है\s*\?)", re.I)
    SHEET_RE = re.compile(r"\b([a-z][a-z0-9 _-]{2,30}?)\s*(sheet|excel|workbook|ஷீட்)\b", re.I)

    def _fallback_parse(self, text: str, lang: str, transcript_source: str) -> InternalTask:
        task = InternalTask(original_text=text, transcript_source=transcript_source,
                            reply_language=lang, confidence=0.4)
        low = text.lower()
        if self.UPDATE_RE.search(low):
            task.intent = Intent.EXTRACT_AND_UPDATE
            task.mode = "update"
        elif self.ADD_RE.search(low):
            task.intent = Intent.EXTRACT_AND_INSERT
            task.mode = "add"
        elif self.FIND_RE.search(low):
            task.intent = Intent.FIND_RECORDS
        else:
            task.intent = Intent.UNKNOWN
            task.clarification_needed = True
            task.clarification_question = self._default_question(lang)
        m = self.SHEET_RE.search(text)
        if m:
            raw = m.group(1).strip()
            task.target_worksheet = self._clean_sheet_name(raw)
        # fields by keywords
        for kw, field in (("amount", "amount"), ("date", "invoice_date"), ("phone", "phone"),
                          ("name", "customer_name"), ("email", "email"), ("bill", "invoice_number")):
            if kw in low:
                task.fields_requested.append(field)
        return task
