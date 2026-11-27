"""Pipeline orchestrator: the 17-step extraction & validation flow (spec section 9).

Steps (no extraction/mapping/validation stage may be bypassed):
 1 receive input -> 2 input-kind detection -> 3 extract text/tables/fields
 4 preserve raw results + evidence -> 5 missing/ambiguous/unreadable flags
 6 interpret instruction -> 7 identify destination -> 8 map fields
 9 deterministic validation -> 10 duplicates & conflicts -> 11 prepare ops
 12 build preview with evidence -> 13 request approval (return to UI)
 [user approves in the review UI]
 14 execute -> 15 read back -> 16 verify -> 17 audit history.
"""
from __future__ import annotations

import re
from typing import Any, Optional

from app import db
from app.core_schemas import (DocumentType, ExtractedDocument, FieldStatus,
                              FieldValue, Intent, InternalTask, MappingProposal,
                              OperationType, PreviewBundle, ProposedOperation,
                              RecordDraft, SourceEvidence, new_id)
from app.document_intelligence.engine import DocumentIntelligence
from app.mapping.engine import MappingEngine, canonicalize
from app.matching.duplicates import DuplicateDetector
from app.validation.validator import UNREADABLE_TOKEN, Validator

UNREADABLE_TOKEN = "<UNREADABLE>"
KV_RE = re.compile(r"^\s*([^\s:][^:]{0,60}?)\s*[:：]\s*(.+?)\s*$")


def _field_name(key: str) -> str:
    """Canonical-ish field name from a document label.

    Keeps Tamil/Hindi letters so non-Latin labels do not collapse to an
    empty string; the alias table maps them to canonical names.
    """
    k = re.sub(r"[^\w\u0b80-\u0bff\u0900-\u097f]+", "_", key.lower(), flags=re.UNICODE)
    return k.strip("_") or "field"


def fields_from_kv_pairs(kv_pairs: list[dict], doc: ExtractedDocument, file_name: str) -> list[FieldValue]:
    """Turn OCR kv pairs into FieldValues carrying source evidence."""
    out = []
    for kv in kv_pairs:
        key = (kv.get("key") or "").strip()
        raw = (kv.get("value") or "").strip()
        if not key or not raw:
            continue
        name = _field_name(key)
        ev = SourceEvidence(file_name=file_name, page=kv.get("page", 1),
                            source_text=f"{key}: {raw}")
        out.append(FieldValue(name=name, raw_text=raw, evidence=ev))
    return out


def fields_from_lines(lines: list[dict], file_name: str) -> list[FieldValue]:
    """Fallback: parse 'Key: Value' patterns from plain OCR lines."""
    out = []
    for ln in lines:
        t = ln.get("text", "") if isinstance(ln, dict) else getattr(ln, "text", "")
        if not t:
            continue
        m = KV_RE.match(t)
        if m:
            key, val = m.group(1).strip(), m.group(2).strip()
            name = _field_name(key)
            page = ln.get("page", 1) if isinstance(ln, dict) else getattr(ln, "page", 1)
            ev = SourceEvidence(file_name=file_name, page=page, source_text=t)
            out.append(FieldValue(name=name, raw_text=val, evidence=ev))
    return out


def merge_field_lists(*lists: list[FieldValue]) -> list[FieldValue]:
    """Merge by canonical-ish name: kv-pair fields win over line-parsed ones."""
    merged: dict[str, FieldValue] = {}
    for lst in lists:
        for fv in lst:
            key = fv.name
            if key in merged:
                # disagreement between sources of the SAME doc -> CONFLICT for review
                if merged[key].raw_text != fv.raw_text:
                    merged[key].status = FieldStatus.CONFLICT
                    merged[key].note = f"multiple readings: '{merged[key].raw_text}' vs '{fv.raw_text}'"
                continue
            merged[key] = fv
    return list(merged.values())


class Pipeline:
    def __init__(self, doc_engine: Optional[DocumentIntelligence] = None,
                 mapper: Optional[MappingEngine] = None,
                 validator: Optional[Validator] = None,
                 detector: Optional[DuplicateDetector] = None):
        self.doc_engine = doc_engine or DocumentIntelligence()
        self.mapper = mapper or MappingEngine()
        self.validator = validator or Validator()
        self.detector = detector or DuplicateDetector()

    # ---------- destination resolution (step 7) ----------
    def resolve_destination(self, task: InternalTask, workbook_summary: dict) -> tuple[Optional[str], list[str]]:
        """Find the worksheet the task refers to; never assume existence."""
        notes = []
        sheets = [s["name"] for s in workbook_summary.get("sheets", [])]
        if not sheets:
            return None, ["workbook has no sheets"]
        want = (task.target_worksheet or "").strip().lower()
        if want:
            exact = [s for s in sheets if s.lower() == want]
            if exact:
                return exact[0], notes
            contains = [s for s in sheets if want in s.lower() or s.lower() in want]
            if len(contains) == 1:
                notes.append(f"'{want}' matched worksheet '{contains[0]}'")
                return contains[0], notes
            notes.append(f"worksheet '{want}' not found exactly; candidates: {contains or sheets}")
        # infer from document type
        dt = task.document_type
        dt_hints = {
            DocumentType.INVOICE: ["invoice", "invoices", "purchase", "sales"],
            DocumentType.RECEIPT: ["receipt", "expense", "purchase"],
            DocumentType.PURCHASE_ORDER: ["purchase", "order", "po"],
            DocumentType.SALES_ORDER: ["sales", "order"],
            DocumentType.CUSTOMER_REGISTRATION: ["customer", "customers", "clients"],
            DocumentType.EMPLOYEE_FORM: ["employee", "employees", "staff"],
            DocumentType.ATTENDANCE_SHEET: ["attendance"],
            DocumentType.INVENTORY_RECORD: ["inventory", "stock", "items"],
            DocumentType.EXPENSE_STATEMENT: ["expense", "expenses"],
        }
        for sheet in sheets:
            for hint in dt_hints.get(dt, []):
                if hint in sheet.lower():
                    notes.append(f"inferred worksheet '{sheet}' from document type {dt.value}")
                    return sheet, notes
        return None, notes + [f"could not resolve destination sheet (available: {sheets}); "
                              f"worksheet named in the task '{want}' does not exist — "
                              "not assumed to exist"]

    # ---------- field preparation (steps 3-5, 8-9) ----------
    def prepare_fields(self, doc: ExtractedDocument, file_name: str) -> list[FieldValue]:
        kv_fields = fields_from_kv_pairs(doc.kv_pairs, doc, file_name)
        line_fields = fields_from_lines(doc.lines, file_name)
        fields = merge_field_lists(kv_fields, line_fields)
        for fv in fields:
            fv.name = canonicalize(fv.name)   # Tamil/Hindi labels -> canonical names
            self.validator.validate_and_normalize(fv)
        return fields

    def map_to_columns(self, fields: list[FieldValue], target_columns: list[str]) -> list[MappingProposal]:
        return self.mapper.propose_mappings([f.name for f in fields], target_columns, use_llm=False)

    # ---------- full run through step 13 ----------
    def run(self, task: InternalTask, docs: list[ExtractedDocument],
            workbook_path: str, workbook_summary: dict) -> PreviewBundle:
        task_id = new_id("task")
        warnings: list[str] = []

        # 7: destination
        sheet, dest_notes = self.resolve_destination(task, workbook_summary)
        warnings += dest_notes

        fields_by_doc: dict[str, list[FieldValue]] = {}
        for doc in docs:
            fields_by_doc[doc.doc_id] = self.prepare_fields(doc, file_name=doc.doc_id)

        drafts: list[RecordDraft] = []
        if sheet:
            from app.workbook.inspector import WorkbookInspector
            insp = WorkbookInspector(workbook_path)
            try:
                columns = [c["header"] for c in insp.columns_of(sheet)]
                records = insp.records(sheet)
                id_headers = insp.identifier_columns(sheet)
            finally:
                insp.close()

            for doc_id, fields in fields_by_doc.items():
                mappings = self.map_to_columns(fields, columns)
                # validation issues (step 9 done per-field in prepare_fields)
                issues = [f"{f.name}: {f.status.value} ({f.note or ''})".strip()
                          for f in fields if f.status not in (FieldStatus.EXTRACTED, FieldStatus.NORMALIZED)]
                dups = self.detector.find_matches(records, fields, id_headers)
                conflicts = self.detector.find_conflicts(
                    [r for r in records if any(d.get("row") == r.get("__row__") for d in dups
                                                if d.get("confidence") == "high")], fields) if dups else []
                review = bool(issues or dups or conflicts) or any(
                    m.mapping_status != "proposed" for m in mappings)
                drafts.append(RecordDraft(record_key=f"{doc_id}:{sheet}",
                                          fields=fields, mappings=mappings,
                                          validation_issues=issues, duplicate_refs=dups,
                                          conflict_refs=conflicts, review_required=review))

        bundle = PreviewBundle(task_id=task_id, task=task,
                                documents=[d.doc_id for d in docs],
                                drafts=drafts, warnings=warnings,
                                summary={"destination_sheet": sheet,
                                        "n_docs": len(docs),
                                        "n_needing_review": sum(1 for d in drafts if d.review_required)})
        db.save_task(task_id, task.original_text, task.model_dump(mode="json"), status="preview_created")
        db.audit("pipeline_run_to_preview", task_id, detail={
            "intent": task.intent.value, "sheet": sheet, "n_docs": len(docs),
            "n_drafts": len(drafts), "warnings": warnings})
        return bundle
