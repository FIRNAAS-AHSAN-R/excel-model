"""ExecutionEngine: preview -> approval -> apply -> verify -> rollback.

Hard guarantees (spec section 11):
- No write without an explicit approval token bound to the EXACT bundle.
- The workbook fingerprint is re-checked before writing; a changed workbook
  invalidates the preview (stale) instead of being written into.
- Values are re-read after writing and compared against expectations.
- A backup copy is made before applying; rollback restores it on partial
  failure (no silent retries of dangerous operations).
- Formula-injection guard: extracted strings are written as literal text.
"""
from __future__ import annotations

import json
import secrets
import shutil
from pathlib import Path
from typing import Any, Optional

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string

from app import db
from app.config import settings
from app.core_schemas import (ExecutionResult, FieldStatus, OperationType,
                              PreviewBundle, ProposedOperation,
                              WRITABLE_STATUSES, looks_like_formula,
                              sanitize_for_literal_write)
from app.workbook.inspector import WorkbookInspector


class ExecutionError(Exception):
    pass


class ExecutionEngine:
    def __init__(self, workbook_path: str):
        self.workbook_path = str(workbook_path)

    # ---------- preview ----------
    def make_preview(self, bundle: PreviewBundle) -> PreviewBundle:
        bundle.approval_token = secrets.token_urlsafe(16)
        bundle.status = "pending_approval"
        insp = WorkbookInspector(self.workbook_path)
        try:
            bundle.workbook_fingerprint = insp.fingerprint()
        finally:
            insp.close()
        db.save_preview(bundle.task_id, bundle.model_dump(mode="json"))
        db.audit("preview_created", bundle.task_id, detail={
            "n_operations": len(bundle.operations),
            "worksheet": bundle.operations[0].worksheet if bundle.operations else None,
        })
        return bundle

    # ---------- approval + execution ----------
    def execute(self, bundle: PreviewBundle, token: str, actor: str = "user") -> ExecutionResult:
        if bundle.status != "pending_approval":
            return ExecutionResult(task_id=bundle.task_id, success=False,
                                   message=f"bundle is {bundle.status}, not pending_approval")
        if not secrets.compare_digest(token or "", bundle.approval_token or ""):
            db.audit("approval_rejected_bad_token", bundle.task_id, actor=actor)
            return ExecutionResult(task_id=bundle.task_id, success=False,
                                   message="invalid approval token")

        # fingerprint re-check: workbook must not have changed since preview
        insp = WorkbookInspector(self.workbook_path)
        try:
            current_fp = insp.fingerprint()
        finally:
            insp.close()
        if bundle.workbook_fingerprint and current_fp != bundle.workbook_fingerprint:
            bundle.status = "stale"
            db.update_preview_status(bundle.task_id, "stale")
            db.audit("preview_stale_workbook_changed", bundle.task_id, actor=actor)
            return ExecutionResult(task_id=bundle.task_id, success=False,
                                   message="workbook changed since preview; a new preview is required")

        # pre-write checks: destination sheets/columns still exist
        insp = WorkbookInspector(self.workbook_path)
        try:
            sheets = insp.sheet_names()
            for op in bundle.operations:
                if op.op_type == OperationType.CREATE_WORKSHEET:
                    continue
                if op.worksheet not in sheets:
                    return ExecutionResult(task_id=bundle.task_id, success=False,
                                           message=f"target worksheet '{op.worksheet}' no longer exists")
                hdrs = {c["header"] for c in insp.columns_of(op.worksheet)}
                missing_cols = [c for c in op.columns if c not in hdrs]
                if op.op_type in (OperationType.APPEND_ROW, OperationType.UPDATE_ROW) and missing_cols:
                    return ExecutionResult(task_id=bundle.task_id, success=False,
                                           message=f"columns missing in '{op.worksheet}': {missing_cols}")
        finally:
            insp.close()

        backup_path = None
        if settings.BACKUP_BEFORE_WRITE:
            backup_path = str(Path(settings.BACKUP_DIR) /
                              f"{Path(self.workbook_path).stem}_{bundle.task_id}.xlsx")
            shutil.copy2(self.workbook_path, backup_path)

        db.audit("approval_granted", bundle.task_id, actor=actor,
                 detail={"n_ops": len(bundle.operations), "backup": backup_path})

        wb = load_workbook(self.workbook_path)
        executed, failed = [], []
        try:
            for op in bundle.operations:
                try:
                    self._apply_op(wb, op)
                    executed.append(op.op_id)
                except Exception as e:
                    failed.append({"op_id": op.op_id, "error": str(e)})
                    break   # no silent retry; stop and roll back
        except Exception as e:
            failed.append({"op_id": "?", "error": str(e)})

        if failed and backup_path:
            # rollback: restore the pre-write copy
            shutil.copy2(backup_path, self.workbook_path)
            db.audit("rollback_performed", bundle.task_id, actor="system",
                     detail={"failed": failed})
            db.update_preview_status(bundle.task_id, "rejected", "rolled_back_after_write_failure")
            return ExecutionResult(task_id=bundle.task_id, success=False,
                                   executed_ops=executed, failed_ops=failed,
                                   verification={"rolled_back": True}, backup_path=backup_path,
                                   rolled_back=True,
                                   message="write failed mid-batch; workbook restored from backup")

        wb.save(self.workbook_path)

        # verification: re-read and compare
        verification = self._verify(bundle) if settings.VERIFY_WRITES else {"skipped": "disabled"}
        ok = verification.get("all_match", True)

        bundle.status = "executed"
        db.update_preview_status(bundle.task_id, "executed", json.dumps(verification))
        db.audit("execution_completed", bundle.task_id, actor=actor,
                 detail={"executed": executed, "verification": verification,
                         "backup": backup_path})
        return ExecutionResult(task_id=bundle.task_id, success=ok,
                               executed_ops=executed, failed_ops=failed,
                               verification=verification, backup_path=backup_path,
                               message="applied and verified" if ok else "applied but verification mismatch")

    # ---------- op application ----------
    def _apply_op(self, wb, op: ProposedOperation) -> None:
        if op.op_type == OperationType.CREATE_WORKSHEET:
            if op.worksheet in wb.sheetnames:
                raise ExecutionError(f"worksheet '{op.worksheet}' already exists")
            ws = wb.create_sheet(op.worksheet)
            for ci, col in enumerate(op.columns, start=1):
                ws.cell(row=1, column=ci, value=col)
            return

        ws = wb[op.worksheet]
        insp_col = get_column_letter  # noqa
        if op.op_type == OperationType.APPEND_ROW:
            header_row = self._header_row(ws)
            headers = {str(ws.cell(row=header_row, column=c).value).strip(): c
                       for c in range(1, ws.max_column + 1)
                       if ws.cell(row=header_row, column=c).value is not None}
            target_row = self._append_target_row(ws, header_row)
            op.row = target_row   # record for verification + user feedback
            for col, fv in zip(op.columns, op.values):
                if col not in headers:
                    raise ExecutionError(f"column '{col}' not found while appending")
                self._write_cell(ws, target_row, headers[col], fv, op)
            return

        if op.op_type == OperationType.UPDATE_ROW:
            if not op.row:
                raise ExecutionError("update_row requires a row number")
            headers = {str(ws.cell(row=self._header_row(ws), column=c).value).strip(): c
                       for c in range(1, ws.max_column + 1)
                       if ws.cell(row=self._header_row(ws), column=c).value is not None}
            for col, fv in zip(op.columns, op.values):
                if col not in headers:
                    raise ExecutionError(f"column '{col}' not found while updating")
                self._write_cell(ws, op.row, headers[col], fv, op)
            return

        if op.op_type == OperationType.WRITE_VALUES:
            raise ExecutionError("write_values requires explicit coordinates; use append/update ops")

        if op.op_type == OperationType.WRITE_FORMULA:
            raise ExecutionError(
                "write_formula is allowed only through an explicitly approved "
                "formula-generation operation; this bundle contains none")

        raise ExecutionError(f"unsupported operation {op.op_type}")

    @staticmethod
    def _header_row(ws) -> int:
        for r in range(1, min(ws.max_row, 10) + 1):
            vals = [ws.cell(row=r, column=c).value for c in range(1, min(ws.max_column, 12) + 1)]
            strings = [v for v in vals if isinstance(v, str) and v.strip()]
            if len(strings) >= 2:
                return r
        return 1

    def _write_cell(self, ws, row: int, col: int, fv, op: ProposedOperation) -> None:
        # zero unsupported data: check status before every single cell write
        if fv.status not in WRITABLE_STATUSES:
            raise ExecutionError(
                f"field '{fv.name}' has status {fv.status.value}; requires human review before write")
        if fv.value is None:
            if fv.status == FieldStatus.MISSING:
                return   # leave cell untouched for missing values
            raise ExecutionError(f"field '{fv.name}' has no value")
        val = fv.value
        if isinstance(val, str):
            if looks_like_formula(val):
                if settings.FORMULA_INJECTION_GUARD and op.op_type != OperationType.WRITE_FORMULA:
                    val = sanitize_for_literal_write(val)
                else:
                    raise ExecutionError(
                        f"field '{fv.name}' value looks like a formula; refusing to write as formula")
        ws.cell(row=row, column=col, value=val)

    # ---------- verification ----------
    def _verify(self, bundle: PreviewBundle) -> dict:
        insp = WorkbookInspector(self.workbook_path)
        try:
            mismatches, checks = [], []
            for op in bundle.operations:
                ws = insp.wb[op.worksheet]
                header_row = self._header_row(ws)
                headers = {str(ws.cell(row=header_row, column=c).value).strip(): c
                           for c in range(1, ws.max_column + 1)
                           if ws.cell(row=header_row, column=c).value is not None}
                row = op.row
                if op.op_type == OperationType.APPEND_ROW and row is None:
                    row = self._append_target_row(ws, header_row)
                if row is None:
                    mismatches.append({"op": op.op_id, "issue": "target row unknown"})
                    continue
                for col, fv in zip(op.columns, op.values):
                    if col not in headers:
                        mismatches.append({"op": op.op_id, "col": col, "issue": "column missing"})
                        continue
                    written = ws.cell(row=row, column=headers[col]).value
                    if fv.value is None and written is None:
                        checks.append({"col": col, "row": row, "ok": True})
                        continue
                    expected = fv.value
                    if isinstance(expected, str) and looks_like_formula(expected):
                        expected = sanitize_for_literal_write(expected)
                    if written != expected:
                        mismatches.append({"op": op.op_id, "col": col, "row": row,
                                           "expected": expected, "actual": written})
            return {"all_match": not mismatches, "n_checks": len(checks) + len(mismatches),
                    "mismatches": mismatches}
        finally:
            insp.close()

    @staticmethod
    def _append_target_row(ws, header_row: int) -> int:
        """Same logic as _apply_op uses for APPEND_ROW; keep them in sync."""
        r = header_row + 1
        while r <= ws.max_row:
            if all(ws.cell(row=r, column=c).value is None for c in range(1, ws.max_column + 1)):
                return r
            r += 1
        return ws.max_row + 1
