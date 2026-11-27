"""Core domain schemas.

The FieldValue / FieldStatus model is the heart of the "zero unsupported data"
requirement: every piece of data flowing through the pipeline carries a status
and full provenance (source file, page, text snippet, bounding box, OCR
confidence when the provider supplies one). Only EXTRACTED values (and
user-approved NORMALIZED / DERIVED ones) may ever reach the workbook.

FieldStatus meanings (spec section 2):
  EXTRACTED   - directly visible in the source document
  NORMALIZED  - deterministic reformat of an extracted value (original kept)
  DERIVED     - computed from known source values; the calculation is stored
  MISSING     - not present in the source
  AMBIGUOUS   - multiple plausible interpretations
  UNREADABLE  - OCR could not read it reliably
  CONFLICT    - two or more sources disagree
  USER_CORRECTED - the human edited it in review; counts as approved
"""
from __future__ import annotations

import re
import uuid
from datetime import datetime, timezone
from enum import Enum
from typing import Any, Optional

from pydantic import BaseModel, Field


def utcnow() -> datetime:
    return datetime.now(timezone.utc)


def new_id(prefix: str) -> str:
    return f"{prefix}_{uuid.uuid4().hex[:12]}"


class FieldStatus(str, Enum):
    EXTRACTED = "extracted"
    NORMALIZED = "normalized"
    DERIVED = "derived"
    MISSING = "missing"
    AMBIGUOUS = "ambiguous"
    UNREADABLE = "unreadable"
    CONFLICT = "conflict"
    USER_CORRECTED = "user_corrected"


#: Statuses that may be written to the workbook without further review.
WRITABLE_STATUSES = {
    FieldStatus.EXTRACTED,
    FieldStatus.NORMALIZED,
    FieldStatus.DERIVED,
    FieldStatus.USER_CORRECTED,
}


class SourceEvidence(BaseModel):
    """Where a value came from. Kept for every field, always."""
    file_name: str
    page: int = 1
    source_text: Optional[str] = None          # surrounding line/phrase from the document
    bounding_box: Optional[list[float]] = None  # provider format, illustrative
    ocr_confidence: Optional[float] = None      # only when the provider supplied one
    ocr_provider: Optional[str] = None


class FieldValue(BaseModel):
    name: str                                   # canonical field name, e.g. customer_name
    raw_text: Optional[str] = None              # exactly what the source shows
    value: Optional[Any] = None                 # value proposed for the workbook
    status: FieldStatus = FieldStatus.MISSING
    evidence: Optional[SourceEvidence] = None
    normalizer: Optional[str] = None            # deterministic rule id applied
    derivation: Optional[str] = None            # e.g. "qty * unit_price"
    note: Optional[str] = None                 # e.g. why AMBIGUOUS / CONFLICT


class DocumentType(str, Enum):
    INVOICE = "invoice"
    RECEIPT = "receipt"
    PURCHASE_ORDER = "purchase_order"
    SALES_ORDER = "sales_order"
    CUSTOMER_REGISTRATION = "customer_registration"
    EMPLOYEE_FORM = "employee_form"
    ATTENDANCE_SHEET = "attendance_sheet"
    INVENTORY_RECORD = "inventory_record"
    EXPENSE_STATEMENT = "expense_statement"
    TABULAR_DOCUMENT = "tabular_document"
    GENERAL_DOCUMENT = "general_document"


class UploadedDocument(BaseModel):
    doc_id: str
    file_name: str
    stored_path: str
    mime: str
    pages: int = 1
    created_at: datetime = Field(default_factory=utcnow)


class ExtractedDocument(BaseModel):
    """Full raw extraction result with evidence preserved (pipeline step 4)."""
    doc_id: str
    document_type: Optional[DocumentType] = None
    language: Optional[str] = None
    script: Optional[str] = None
    ocr_provider: Optional[str] = None
    text: str = ""                                   # plain text (page-separated by \f)
    lines: list[dict] = Field(default_factory=list)  # [{"text","page","line_no", bbox?, conf?}]
    tables: list[dict] = Field(default_factory=list)  # provider-normalised table structs
    kv_pairs: list[dict] = Field(default_factory=list)  # [{"key","value","page","bbox","conf"}]
    checkboxes: list[dict] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)
    raw_provider_json: dict[str, Any] = Field(default_factory=dict)


class Intent(str, Enum):
    EXTRACT_AND_INSERT = "extract_and_insert"
    EXTRACT_AND_UPDATE = "extract_and_update"
    ANSWER_QUESTION = "answer_question"
    FIND_RECORDS = "find_records"
    COMPARE_DOCUMENT_VS_WORKBOOK = "compare_document_vs_workbook"
    CLARIFICATION = "clarification"
    UNKNOWN = "unknown"


class InternalTask(BaseModel):
    """Structured representation of a user instruction (pipeline step 6)."""
    intent: Intent = Intent.UNKNOWN
    document_type: Optional[DocumentType] = None
    fields_requested: list[str] = Field(default_factory=list)
    target_worksheet: Optional[str] = None
    target_workbook: Optional[str] = None
    identifiers: dict[str, str] = Field(default_factory=dict)   # e.g. {"customer_name": "Ramesh Kumar"}
    mode: Optional[str] = None                                  # add | update | compare
    confidence: float = 0.0
    clarification_needed: bool = False
    clarification_question: Optional[str] = None
    reply_language: Optional[str] = None
    original_text: str = ""
    transcript_source: Optional[str] = None                      # "text" | "asr:<provider>"
    notes: list[str] = Field(default_factory=list)


class MappingProposal(BaseModel):
    source_field: str
    target_column: Optional[str] = None
    mapping_status: str = "proposed"          # proposed | needs_review | unmapped
    reason: str = ""
    score: float = 0.0


class RecordDraft(BaseModel):
    """A fully resolved row proposal: field value + column mapping + validation."""
    record_key: str
    fields: list[FieldValue] = Field(default_factory=list)
    mappings: list[MappingProposal] = Field(default_factory=list)
    validation_issues: list[str] = Field(default_factory=list)
    duplicate_refs: list[dict] = Field(default_factory=list)   # matches in the workbook
    conflict_refs: list[dict] = Field(default_factory=list)   # disagreeing existing values
    review_required: bool = True


class OperationType(str, Enum):
    APPEND_ROW = "append_row"
    UPDATE_ROW = "update_row"
    CREATE_WORKSHEET = "create_worksheet"
    WRITE_VALUES = "write_values"
    WRITE_FORMULA = "write_formula"   # only with explicit approval
    # ---- sheet tools (feature set 2): all preview->approve->verify ----
    FILL_SERIES = "fill_series"        # extend a detected series (fill handle)
    SORT_ROWS = "sort_rows"            # reorder whole rows by a column
    CALCULATE = "calculate"            # write =SUM/=AVERAGE... (explicit approval)
    WHAT_IF = "what_if"                # scenario change of selected cells
    CELL_COMMENT = "cell_comment"      # attach a note to a cell
    FORMAT_CELLS = "format_cells"      # fill / font colour / bold
    INSERT_IMAGE = "insert_image"      # embed a picture at an anchor
    CREATE_CHART = "create_chart"      # bar / line / pie chart in the sheet
    COPY_RANGE = "copy_range"          # copy cells to another sheet
    NOOP = "noop"


class ProposedOperation(BaseModel):
    op_id: str
    op_type: OperationType
    worksheet: Optional[str] = None
    table_name: Optional[str] = None
    row: Optional[int] = None                      # 1-based sheet row for updates
    columns: list[str] = Field(default_factory=list)
    values: list[FieldValue] = Field(default_factory=list)   # aligned with columns
    # ---- sheet-tools payload (kept as plain data; executed deterministically) ----
    params: dict[str, Any] = Field(default_factory=dict)
    note: Optional[str] = None

    def preview_dict(self) -> dict:
        return {
            "op_id": self.op_id,
            "op_type": self.op_type.value,
            "worksheet": self.worksheet,
            "table_name": self.table_name,
            "row": self.row,
            "columns": self.columns,
            "values": [
                {
                    "name": v.name,
                    "raw_text": v.raw_text,
                    "value": v.value,
                    "status": v.status.value,
                    "source_file": v.evidence.file_name if v.evidence else None,
                    "source_text": v.evidence.source_text if v.evidence else None,
                    "ocr_confidence": v.evidence.ocr_confidence if v.evidence else None,
                }
                for v in self.values
            ],
            "params": self.params,
            "note": self.note,
        }


class PreviewBundle(BaseModel):
    """Immutable proposal shown to the user (pipeline step 13)."""
    task_id: str
    created_at: datetime = Field(default_factory=utcnow)
    status: str = "pending_approval"               # pending_approval|approved|executed|rejected|stale
    task: Optional[InternalTask] = None
    documents: list[str] = Field(default_factory=list)   # doc_ids
    drafts: list[RecordDraft] = Field(default_factory=list)
    operations: list[ProposedOperation] = Field(default_factory=list)
    warnings: list[str] = Field(default_factory=list)
    summary: dict[str, Any] = Field(default_factory=dict)
    workbook_fingerprint: Optional[str] = None       # guards "workbook changed after preview"
    approval_token: str = ""                         # one-time secret bound to this bundle
    user_edits: dict[str, dict] = Field(default_factory=dict)   # field overrides from review


class ExecutionResult(BaseModel):
    task_id: str
    success: bool = False
    executed_ops: list[str] = Field(default_factory=list)
    failed_ops: list[dict] = Field(default_factory=list)
    verification: dict[str, Any] = Field(default_factory=dict)
    backup_path: Optional[str] = None
    rolled_back: bool = False
    message: str = ""


#: Leading characters that make Excel treat a cell as a formula.
FORMULA_PREFIX_RE = re.compile(r"^\s*[=+\-@\t\r]")


def looks_like_formula(value: Any) -> bool:
    """True if writing `value` as text would be interpreted as a formula by Excel."""
    if not isinstance(value, str):
        return False
    return bool(FORMULA_PREFIX_RE.match(value))


def sanitize_for_literal_write(value: str) -> str:
    """Neutralise formula interpretation while preserving the visible text.

    Excel treats a leading apostrophe as a text marker but does not show it.
    This is the industry-standard defence for CSV/formula injection.
    """
    if looks_like_formula(value):
        return "'" + value
    return value
