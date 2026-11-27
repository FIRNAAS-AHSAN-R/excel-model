"""Agent tool registry (spec section 13).

Every tool: explicit JSON schema, an authorization policy, and a predictable
return format. The model may REQUEST tools; the application decides whether
they can execute. There is NO arbitrary model-generated code execution.

Authorization model (single-tenant MVP):
  read     - free: analysis never needs approval
  propose  - allowed during analysis; produces proposals only
  write    - NEVER granted to the model. Writes happen only through the
             ExecutionEngine with a user's approval token.
"""
from __future__ import annotations

import json
from typing import Any, Callable

from app import db
from app.core_schemas import FieldStatus, FieldValue, SourceEvidence


class ToolPermissionError(Exception):
    pass


TOOL_CATALOG: dict[str, dict] = {
    # ---- documents ----
    "upload_document":       {"category": "documents", "permission": "read",
                              "input": {"file_path": "string", "mime": "string"},
                              "output": {"doc_id": "string", "pages": "int"}},
    "classify_document":     {"category": "documents", "permission": "read",
                              "input": {"doc_id": "string"},
                              "output": {"document_type": "string", "language": "string"}},
    "extract_document_text": {"category": "documents", "permission": "read",
                              "input": {"doc_id": "string"},
                              "output": {"text": "string", "lines": "array"}},
    "extract_document_tables": {"category": "documents", "permission": "read",
                                "input": {"doc_id": "string"},
                                "output": {"tables": "array"}},
    "extract_form_fields":   {"category": "documents", "permission": "read",
                              "input": {"doc_id": "string"},
                              "output": {"kv_pairs": "array"}},
    "extract_checkbox_states": {"category": "documents", "permission": "read",
                                 "input": {"doc_id": "string"},
                                 "output": {"checkboxes": "array"}},
    "retrieve_source_evidence": {"category": "documents", "permission": "read",
                                 "input": {"doc_id": "string", "raw_text": "string"},
                                 "output": {"text": "string", "page": "int"}},
    "inspect_ocr_confidence": {"category": "documents", "permission": "read",
                               "input": {"doc_id": "string"},
                               "output": {"confidences": "array"}},
    # ---- language ----
    "detect_language":       {"category": "language", "permission": "read",
                              "input": {"text": "string"},
                              "output": {"language": "string"}},
    "transcribe_audio":      {"category": "language", "permission": "read",
                              "input": {"audio_path": "string"},
                              "output": {"transcript": "string"}},
    "interpret_instruction": {"category": "language", "permission": "read",
                              "input": {"text": "string"},
                              "output": {"task": "object"}},
    "generate_clarification": {"category": "language", "permission": "read",
                               "input": {"task": "object"},
                               "output": {"question": "string"}},
    # ---- workbook ----
    "inspect_workbook":      {"category": "workbook", "permission": "read",
                              "input": {"workbook_path": "string"},
                              "output": {"sheets": "array", "fingerprint": "string"}},
    "inspect_worksheet":     {"category": "workbook", "permission": "read",
                              "input": {"workbook_path": "string", "sheet": "string"},
                              "output": {"columns": "array", "record_count": "int"}},
    "inspect_table":         {"category": "workbook", "permission": "read",
                              "input": {"workbook_path": "string", "sheet": "string", "table": "string"},
                              "output": {"table": "object"}},
    "read_range":            {"category": "workbook", "permission": "read",
                              "input": {"workbook_path": "string", "range": "string"},
                              "output": {"values": "array"}},
    "find_matching_records": {"category": "workbook", "permission": "read",
                               "input": {"workbook_path": "string", "sheet": "string", "query": "object"},
                               "output": {"matches": "array"}},
    "identify_columns":      {"category": "workbook", "permission": "read",
                              "input": {"workbook_path": "string", "sheet": "string"},
                              "output": {"columns": "array"}},
    # ---- data ----
    "map_fields":           {"category": "data", "permission": "propose",
                            "input": {"source_fields": "array", "target_columns": "array"},
                            "output": {"mapping": "array"}},
    "validate_fields":      {"category": "data", "permission": "propose",
                            "input": {"fields": "array"},
                            "output": {"validated": "array"}},
    "detect_duplicates":    {"category": "data", "permission": "propose",
                            "input": {"workbook_path": "string", "sheet": "string", "fields": "array"},
                            "output": {"duplicates": "array"}},
    "detect_conflicts":     {"category": "data", "permission": "propose",
                            "input": {"workbook_path": "string", "sheet": "string", "fields": "array"},
                            "output": {"conflicts": "array"}},
    "normalise_values":     {"category": "data", "permission": "propose",
                            "input": {"fields": "array"},
                            "output": {"normalised": "array"}},
    "prepare_new_records":  {"category": "data", "permission": "propose",
                            "input": {"workbook_path": "string", "sheet": "string", "fields": "array"},
                            "output": {"drafts": "array"}},
    "prepare_updates":      {"category": "data", "permission": "propose",
                            "input": {"workbook_path": "string", "sheet": "string", "row": "int", "fields": "array"},
                            "output": {"drafts": "array"}},
    # ---- execution ----
    "preview_changes":      {"category": "execution", "permission": "propose",
                            "input": {"operations": "array"},
                            "output": {"preview": "object", "approval_token": "string"}},
    "create_worksheet":     {"category": "execution", "permission": "write",
                            "input": {"workbook_path": "string", "sheet": "string", "columns": "array"},
                            "output": {"created": "boolean"}},
    "append_records":       {"category": "execution", "permission": "write",
                            "input": {"workbook_path": "string", "sheet": "string", "rows": "array"},
                            "output": {"rows_written": "int"}},
    "update_records":       {"category": "execution", "permission": "write",
                            "input": {"workbook_path": "string", "sheet": "string", "row": "int", "fields": "array"},
                            "output": {"cells_updated": "int"}},
    "write_values":         {"category": "execution", "permission": "write",
                            "input": {"workbook_path": "string", "cells": "array"},
                            "output": {"cells_written": "int"}},
    "write_formulas":       {"category": "execution", "permission": "write",
                            "input": {"workbook_path": "string", "cells": "array"},
                            "output": {"cells_written": "int"}},
    "verify_changes":       {"category": "execution", "permission": "read",
                            "input": {"task_id": "string"},
                            "output": {"verification": "object"}},
    "rollback_changes":     {"category": "execution", "permission": "write",
                            "input": {"task_id": "string"},
                            "output": {"rolled_back": "boolean"}},
}


class ToolRegistry:
    """Model-callable tool surface. Write tools raise ToolPermissionError when
    invoked by the model; only the user-approval path (API layer) may call them."""

    WRITE_TOOLS = {"create_worksheet", "append_records", "update_records",
                   "write_values", "write_formulas", "rollback_changes"}

    def __init__(self, caller: str = "model"):
        self.caller = caller
        self._handlers: dict[str, Callable] = {}

    def register(self, name: str, fn: Callable) -> None:
        self._handlers[name] = fn

    def available_tools(self) -> list[dict]:
        out = []
        for name, spec in TOOL_CATALOG.items():
            if self.caller == "model" and spec["permission"] == "write":
                continue   # the model never even sees write tools
            out.append({"tool": name, **{k: v for k, v in spec.items() if k != "tool"}})
        return out

    def call(self, name: str, arguments: dict) -> Any:
        spec = TOOL_CATALOG.get(name)
        if not spec:
            raise ToolPermissionError(f"unknown tool {name}")
        if spec["permission"] == "write":
            if self.caller == "model":
                db.audit("tool_denied_model_write", detail={"tool": name, "args": str(arguments)[:200]})
                raise ToolPermissionError(
                    f"tool '{name}' writes to the workbook; the model cannot invoke it. "
                    "Propose operations instead; the user approves them in the review UI.")
        if name not in self._handlers:
            raise ToolPermissionError(f"tool '{name}' has no implementation bound in this session")
        return self._handlers[name](**arguments)


def tool_catalog_json() -> str:
    return json.dumps(TOOL_CATALOG, indent=2)
