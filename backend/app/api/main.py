"""FastAPI app: REST API used by the web UI and the Excel add-in taskpane.

Endpoint families:
  /api/chat      - interpret instructions (text) and run the pipeline to preview
  /api/voice     - upload recording -> transcript + interpreted task
  /api/documents - upload, extract, classify (read-only analysis)
  /api/workbook  - upload workbook, inspect, read
  /api/preview   - build preview from docs+instruction; approve/reject
  /api/history   - tasks, audit, transcripts
  /api/tts       - speak a clarification/reply
  /api/tools     - tool catalog (schemas) for transparency
"""
from __future__ import annotations

import json
import re
import shutil
import uuid
from pathlib import Path
from typing import Optional

from fastapi import FastAPI, File, Form, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles

from app import db
from app.config import settings
from app.core_schemas import (DocumentType, ExtractedDocument, FieldStatus,
                               FieldValue, Intent, InternalTask, OperationType,
                               PreviewBundle, ProposedOperation, SourceEvidence,
                               UploadedDocument, new_id)
from app.document_intelligence.engine import DocumentIntelligence
from app.execution.engine import ExecutionEngine
from app.providers.llm import LLMError
from app.providers.speech import ASRError, TTSError, get_asr, get_tts, detect_language
from app.agent.interpreter import InstructionInterpreter
from app.agent.pipeline import Pipeline
from app.agent.tools import TOOL_CATALOG
from app.sheet_tools import (cell_detail, edit_cell, execute_tool_preview,
                             export_chart_png, list_custom_lists,
                             make_tool_preview, read_grid,
                             save_custom_list_from_range, apply_format_direct,
                             set_comment_direct)
from app.sheet_tool_router import build_tool_ops, parse_tool_instruction
from app.workbook.inspector import WorkbookInspector

app = FastAPI(title="AI Excel Employee", version="0.1.0",
              description="Multimodal, multilingual AI assistant for Excel data entry")

ALLOWED_IMAGE = {".jpg", ".jpeg", ".png", ".webp", ".tif", ".tiff", ".bmp"}
ALLOWED_DOC = {".pdf", ".csv", ".txt", ".docx"}
ALLOWED_AUDIO = {".wav", ".mp3", ".m4a", ".ogg", ".webm", ".flac"}


def _store_upload(file: UploadFile, category: str) -> tuple[Path, str]:
    ext = Path(file.filename or "").suffix.lower()
    safe = re.sub(r"[^A-Za-z0-9_.-]", "_", file.filename or "upload")
    if ext in ALLOWED_IMAGE:
        dest_dir = settings.UPLOAD_DIR
    elif ext in ALLOWED_DOC:
        dest_dir = settings.UPLOAD_DIR
    elif ext in ALLOWED_AUDIO:
        dest_dir = settings.UPLOAD_DIR
    else:
        raise HTTPException(400, f"unsupported file type '{ext}'")
    stored = dest_dir / f"{uuid.uuid4().hex[:8]}_{safe}"
    with open(stored, "wb") as f:
        shutil.copyfileobj(file.file, f)
    return stored, ext

interpreter = InstructionInterpreter()
pipeline = Pipeline()
doc_engine = DocumentIntelligence()

# active workbook for the session (MVP: single active workbook)
ACTIVE_WORKBOOK: dict[str, str] = {}


@app.get("/api/health")
def health():
    return {"ok": True, "llm_provider": settings.LLM_PROVIDER,
            "ocr_provider": settings.OCR_PROVIDER}


# ---------- documents ----------
@app.post("/api/documents/upload")
async def upload_document(file: UploadFile = File(...)):
    stored, ext = _store_upload(file, "doc")
    pages = 1
    if ext == ".pdf":
        pages = DocumentIntelligence.pdf_pages(str(stored))
    doc = UploadedDocument(doc_id=new_id("doc"), file_name=file.filename,
                           stored_path=str(stored), mime=file.content_type or "",
                           pages=pages)
    db.save_document(doc.doc_id, doc.file_name, doc.stored_path, doc.mime, doc.pages)
    db.audit("document_uploaded", detail={"doc_id": doc.doc_id, "file": doc.file_name, "pages": pages})
    return {"doc_id": doc.doc_id, "file_name": doc.file_name, "pages": doc.pages}


@app.post("/api/documents/{doc_id}/extract")
def extract_document(doc_id: str, language_hint: Optional[str] = Query(None)):
    row = _load_doc_row(doc_id)
    doc = UploadedDocument(doc_id=doc_id, file_name=row["file_name"],
                           stored_path=row["stored_path"], mime=row["mime"],
                           pages=row["pages"])
    ext = doc_engine.extract(doc, language_hint)
    db.save_extraction(doc_id, ext.model_dump(mode="json"))
    db.audit("document_extracted", detail={"doc_id": doc_id,
                                            "ocr_provider": ext.ocr_provider,
                                            "document_type": ext.document_type.value if ext.document_type else None})
    return ext.model_dump(mode="json")


@app.get("/api/documents/{doc_id}")
def get_document(doc_id: str):
    data = db.load_extraction(doc_id)
    if not data:
        raise HTTPException(404, "extraction not found; call /extract first")
    return data


def _load_doc_row(doc_id: str):
    import sqlite3
    conn = sqlite3.connect(settings.DATABASE_PATH)
    conn.row_factory = sqlite3.Row
    try:
        row = conn.execute("SELECT * FROM documents WHERE doc_id=?", (doc_id,)).fetchone()
        if not row:
            raise HTTPException(404, f"document {doc_id} not found")
        return row
    finally:
        conn.close()


@app.get("/api/documents/{doc_id}/image")
def document_image(doc_id: str, page: int = 1):
    row = _load_doc_row(doc_id)
    p = Path(row["stored_path"])
    if p.suffix.lower() in ALLOWED_IMAGE:
        return FileResponse(str(p))
    raise HTTPException(400, "original is not an image; PDFs render page images on demand")


# ---------- workbook ----------
@app.post("/api/workbook/upload")
async def upload_workbook(file: UploadFile = File(...)):
    ext = Path(file.filename or "").suffix.lower()
    if ext not in {".xlsx"}:
        raise HTTPException(400, "only .xlsx workbooks are supported in this MVP")
    safe = re.sub(r"[^A-Za-z0-9_.-]", "_", file.filename or "workbook.xlsx")
    stored = settings.WORKBOOK_DIR / f"{uuid.uuid4().hex[:8]}_{safe}"
    with open(stored, "wb") as f:
        shutil.copyfileobj(file.file, f)
    wb_id = new_id("wb")
    ACTIVE_WORKBOOK["current"] = str(stored)
    ACTIVE_WORKBOOK[wb_id] = str(stored)
    insp = WorkbookInspector(str(stored))
    try:
        summary = insp.inspect_summary()
    finally:
        insp.close()
    db.audit("workbook_uploaded", detail={"wb_id": wb_id, "file": safe})
    return {"wb_id": wb_id, "path": str(stored), "summary": summary}


@app.get("/api/workbook/inspect")
def inspect_workbook(wb_id: Optional[str] = None):
    path = ACTIVE_WORKBOOK.get(wb_id or "current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    insp = WorkbookInspector(path)
    try:
        return insp.inspect_summary()
    finally:
        insp.close()


def _sole_workbook() -> Optional[str]:
    files = sorted(settings.WORKBOOK_DIR.glob("*.xlsx"))
    return str(files[-1]) if files else None


@app.get("/api/workbook/records")
def read_records(sheet: str, limit: int = 50, wb_id: Optional[str] = None):
    path = ACTIVE_WORKBOOK.get(wb_id or "current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    insp = WorkbookInspector(path)
    try:
        return {"sheet": sheet, "records": insp.records(sheet, limit=limit)}
    finally:
        insp.close()


# ---------- sheet viewer + direct editing (in-app sheet) ----------
@app.get("/api/sheet/grid")
def sheet_grid(sheet: Optional[str] = Query(None)):
    """Full viewer state: cells (value/format/comment), sheet list, merges."""
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    return read_grid(path, sheet)


@app.get("/api/sheet/cell")
def sheet_cell(sheet: str, ref: str):
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    try:
        return cell_detail(path, sheet, ref)
    except (ValueError, KeyError) as e:
        raise HTTPException(400, f"bad cell request: {e}")


@app.post("/api/sheet/cell")
async def sheet_cell_write(sheet: str = Form(...), ref: str = Form(...),
                           value: str = Form(...)):
    """Click-to-edit a cell. Instant, but backed-up + audited + verified."""
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    try:
        res = edit_cell(path, sheet, ref, value if value != "" else None)
        return res
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.post("/api/sheet/format")
async def sheet_format(sheet: str = Form(...), refs: str = Form(...),
                       bold: Optional[str] = Form(None),
                       fill: Optional[str] = Form(None),
                       font_color: Optional[str] = Form(None)):
    """Formatting toolbar: colour / bold on a selection, immediately."""
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    ref_list = [r.strip().upper() for r in refs.split(",") if r.strip()]
    if not ref_list:
        raise HTTPException(400, "no cells given")
    b = None if bold in (None, "", "null") else bold.lower() == "true"
    try:
        return apply_format_direct(path, sheet, ref_list, bold=b,
                                  fill=fill or None, font_color=font_color or None)
    except ValueError as e:
        raise HTTPException(400, str(e))


@app.post("/api/sheet/comment")
async def sheet_comment(sheet: str = Form(...), ref: str = Form(...),
                        text: str = Form(...), author: str = Form("user")):
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    try:
        return set_comment_direct(path, sheet, ref, text, author)
    except ValueError as e:
        raise HTTPException(400, str(e))


# ---------- the 10 Excel feature tools (preview -> approve) ----------
@app.post("/api/sheet/tools/run")
async def sheet_tools_run(message: str = Form(...),
                          sheet: Optional[str] = Form(None),
                          refs: str = Form(""),
                          range_: str = Form("", alias="range")):
    """Chat-style entry: natural language (any language) + optional grid
    selection -> tool proposals -> preview bundle."""
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    selection = {"sheet": sheet, "refs": [r for r in refs.split(",") if r],
                 "range": range_ or None}
    try:
        parsed = parse_tool_instruction(path, message)
        ops, meta = build_tool_ops(path, parsed, selection, message=message)
    except ValueError as e:
        return {"type": "clarification", "question": str(e),
                "language": parsed.get("reply_language", "en") if isinstance(parsed, dict) else "en"}
    if not ops:                      # what-if returns a scenario preview
        if isinstance(meta, dict) and meta.get("type") == "whatif_preview":
            return {"type": "whatif", "scenario": meta}
        return {"type": "clarification", "question": "nothing to do"}
    bundle = make_tool_preview(path, ops, explanation=message[:200])
    return {"type": "tool_preview", "task_id": bundle.task_id,
            "tool": parsed.get("tool"),
            "preview": {
                "task_id": bundle.task_id, "status": bundle.status,
                "summary": bundle.summary,
                "operations": [op.preview_dict() for op in bundle.operations]},
            "approval_token": bundle.approval_token}


@app.post("/api/sheet/tools/direct")
async def sheet_tools_direct(tool: str = Form(...), sheet: str = Form(...),
                              params: str = Form("{}")):
    """Button-driven entry: the UI sends the exact tool + params (from the
    dialog forms); same preview machinery as the chat route."""
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    import json as _json
    try:
        p = _json.loads(params or "{}")
    except _json.JSONDecodeError:
        raise HTTPException(400, "params must be JSON")
    parsed = {"tool": tool, "sheet": sheet, **p}
    try:
        ops, meta = build_tool_ops(path, parsed, selection=None)
    except ValueError as e:
        raise HTTPException(400, str(e))
    if not ops:
        raise HTTPException(400, "tool produced no operations")
    bundle = make_tool_preview(path, ops, explanation=f"button: {tool}")
    return {"type": "tool_preview", "task_id": bundle.task_id,
            "tool": tool,
            "preview": {
                "task_id": bundle.task_id, "status": bundle.status,
                "summary": bundle.summary,
                "operations": [op.preview_dict() for op in bundle.operations]},
            "approval_token": bundle.approval_token}


@app.post("/api/sheet/tools/{task_id}/approve")
def sheet_tools_approve(task_id: str, token: str = Form(...)):
    data = db.load_preview(task_id)
    if not data:
        raise HTTPException(404, "preview not found")
    from app.core_schemas import PreviewBundle as _PB
    bundle = _PB(**data["bundle"])
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook active")
    res = execute_tool_preview(path, bundle, token)
    return res


@app.post("/api/sheet/tools/{task_id}/reject")
def sheet_tools_reject(task_id: str):
    db.update_preview_status(task_id, "rejected", "user rejected (tools)")
    db.audit("tool_preview_rejected", task_id, actor="user")
    return {"task_id": task_id, "status": "rejected"}


# ---------- custom lists (feature 2) ----------
@app.get("/api/sheet/customlists")
def get_custom_lists():
    return {"lists": list_custom_lists()}


@app.post("/api/sheet/customlists")
async def create_custom_list(sheet: str = Form(...), range_: str = Form(..., alias="range"),
                             name: str = Form(...)):
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    try:
        return save_custom_list_from_range(path, sheet, range_, name)
    except ValueError as e:
        raise HTTPException(400, str(e))


# ---------- chart PNG export (feature 6) ----------
@app.post("/api/sheet/chart/export")
def chart_export(sheet: str = Form(...), chart_index: int = Form(0)):
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook uploaded yet")
    out = settings.UPLOAD_DIR / f"chart_{uuid.uuid4().hex[:8]}.png"
    try:
        export_chart_png(path, sheet, chart_index, str(out))
    except ValueError as e:
        raise HTTPException(400, str(e))
    db.audit("chart_exported", detail={"sheet": sheet, "index": chart_index,
                                       "png": str(out)})
    return FileResponse(str(out), media_type="image/png")


# ---------- chat / instruction ----------
@app.post("/api/chat")
async def chat(message: str = Form(...), doc_ids: str = Form(""),
               run: bool = Form(True)):
    """Interpret an instruction; optionally run the pipeline to preview."""
    task = interpreter.interpret(message)
    db.audit("chat_instruction", detail={
        "text": message[:200], "intent": task.intent.value,
        "language": task.reply_language, "docs": doc_ids})
    if task.clarification_needed or task.intent in (Intent.UNKNOWN, Intent.CLARIFICATION):
        return {"type": "clarification",
                "question": task.clarification_question,
                "language": task.reply_language,
                "task": task.model_dump(mode="json")}
    if not run or not doc_ids:
        return {"type": "task", "task": task.model_dump(mode="json")}

    workbook_path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not workbook_path:
        return {"type": "clarification",
                "question": "Upload the Excel workbook first, then tell me where to put the data.",
                "language": task.reply_language, "task": task.model_dump(mode="json")}

    docs: list[ExtractedDocument] = []
    for doc_id in [d.strip() for d in doc_ids.split(",") if d.strip()]:
        data = db.load_extraction(doc_id)
        if not data:
            row = _load_doc_row(doc_id)
            d = UploadedDocument(doc_id=doc_id, file_name=row["file_name"],
                                 stored_path=row["stored_path"], mime=row["mime"],
                                 pages=row["pages"])
            data = doc_engine.extract(d).model_dump(mode="json")
            db.save_extraction(doc_id, data)
        docs.append(ExtractedDocument(**data))

    insp = WorkbookInspector(workbook_path)
    try:
        summary = insp.inspect_summary()
    finally:
        insp.close()

    bundle = pipeline.run(task, docs, workbook_path, summary)

    # build operations for writable drafts only when destination resolved
    eng = ExecutionEngine(workbook_path)
    if bundle.summary.get("destination_sheet"):
        bundle = _append_operations(bundle, workbook_path)
    bundle = eng.make_preview(bundle)
    db.save_preview(bundle.task_id, bundle.model_dump(mode="json"))

    return {"type": "preview", "task_id": bundle.task_id,
            "preview": _preview_payload(bundle)}


def _append_operations(bundle: PreviewBundle, workbook_path: str) -> PreviewBundle:
    """Convert drafts into APPEND_ROW proposals (add mode) with mapped columns."""
    from app.workbook.inspector import WorkbookInspector
    insp = WorkbookInspector(workbook_path)
    try:
        sheet = bundle.summary.get("destination_sheet")
        columns = [c["header"] for c in insp.columns_of(sheet)]
    finally:
        insp.close()
    ops = []
    for i, draft in enumerate(bundle.drafts):
        mapped = {m.source_field: m.target_column for m in draft.mappings
                  if m.target_column and m.mapping_status in ("proposed", "confirmed")}
        if not mapped:
            continue
        cols, vals = [], []
        for fv in draft.fields:
            col = mapped.get(fv.name)
            if not col or fv.status not in (FieldStatus.EXTRACTED, FieldStatus.NORMALIZED):
                continue   # unmapped or needs-review fields stay out of the write set
            cols.append(col)
            vals.append(fv)
        if cols:
            ops.append(ProposedOperation(
                op_id=f"op_{i+1}", op_type=OperationType.APPEND_ROW,
                worksheet=sheet, columns=cols, values=vals,
                note=f"from {draft.record_key}"))
    bundle.operations = ops
    return bundle


def _preview_payload(bundle: PreviewBundle) -> dict:
    return {
        "task_id": bundle.task_id,
        "status": bundle.status,
        "summary": bundle.summary,
        "warnings": bundle.warnings,
        "approval_token": bundle.approval_token,
        "documents": [
            {
                "doc_id": d,
                "drafts": [draft.model_dump(mode="json") for draft in bundle.drafts
                           if draft.record_key.startswith(d)]
            } for d in bundle.documents
        ],
        "operations": [op.preview_dict() for op in bundle.operations],
    }


# ---------- approval ----------
@app.post("/api/preview/{task_id}/approve")
def approve(task_id: str, token: str = Form(...)):
    data = db.load_preview(task_id)
    if not data:
        raise HTTPException(404, "preview not found")
    bundle = PreviewBundle(**data["bundle"])
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook active")
    eng = ExecutionEngine(path)
    result = eng.execute(bundle, token)
    return result.model_dump(mode="json")


@app.post("/api/preview/{task_id}/reject")
def reject(task_id: str):
    db.update_preview_status(task_id, "rejected", "user rejected")
    db.audit("preview_rejected", task_id, actor="user")
    return {"task_id": task_id, "status": "rejected"}


@app.get("/api/preview/{task_id}")
def get_preview(task_id: str):
    data = db.load_preview(task_id)
    if not data:
        raise HTTPException(404, "not found")
    bundle = PreviewBundle(**data["bundle"])
    return {"status": data["status"], **_preview_payload(bundle)}


@app.get("/api/previews")
def list_previews():
    return db.list_previews()


# ---------- voice ----------
@app.post("/api/voice/transcribe")
async def voice_transcribe(file: UploadFile = File(...)):
    stored, ext = _store_upload(file, "audio")
    try:
        asr = get_asr()
        result = asr.transcribe(str(stored))
    except ASRError as e:
        raise HTTPException(422, f"transcription failed: {e}")
    task = interpreter.interpret(result.transcript, transcript_source=f"asr:{result.provider}")
    tid = db.save_transcript(result.provider, result.detected_language,
                             result.transcript, task.model_dump(mode="json"))
    db.audit("voice_transcribed", detail={"transcript_id": tid,
                                           "provider": result.provider,
                                           "language": result.detected_language})
    return {"transcript_id": tid, "transcript": result.transcript,
            "detected_language": result.detected_language,
            "task": task.model_dump(mode="json")}


@app.post("/api/tts")
def tts(text: str = Form(...), language: Optional[str] = Form(None)):
    out = settings.UPLOAD_DIR / f"tts_{uuid.uuid4().hex[:8]}.wav"
    try:
        get_tts().synthesize(text, str(out), language)
    except TTSError as e:
        # provider unavailable (e.g. z-ai CLI not installed): 503 with a clear reason,
        # so the UI can skip voice reply instead of showing a hard error
        raise HTTPException(503, f"tts unavailable: {e}")
    except Exception as e:
        raise HTTPException(500, f"tts failed: {e}")
    return FileResponse(str(out), media_type="audio/wav")


# ---------- history & transparency ----------
@app.get("/api/history/tasks")
def history_tasks():
    import sqlite3
    conn = sqlite3.connect(settings.DATABASE_PATH)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute("SELECT task_id, created_at, status, original_text FROM tasks ORDER BY rowid DESC LIMIT 100").fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


@app.get("/api/history/audit")
def history_audit():
    return db.audit_log()


@app.get("/api/history/transcripts")
def history_transcripts():
    import sqlite3
    conn = sqlite3.connect(settings.DATABASE_PATH)
    conn.row_factory = sqlite3.Row
    try:
        rows = conn.execute("SELECT id, ts, provider, detected_language, transcript FROM transcripts ORDER BY id DESC LIMIT 50").fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


@app.get("/api/tools")
def tools_catalog():
    return {"tools": TOOL_CATALOG}


@app.get("/api/download/workbook")
def download_workbook():
    path = ACTIVE_WORKBOOK.get("current") or _sole_workbook()
    if not path:
        raise HTTPException(404, "no workbook")
    return FileResponse(path, filename=Path(path).name)


# ---------- static UI ----------
web_dir = Path(__file__).resolve().parent.parent.parent.parent / "web"
app.mount("/", StaticFiles(directory=str(web_dir), html=True), name="web")
