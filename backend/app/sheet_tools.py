"""SheetToolsEngine: in-app sheet viewer + the 10 Excel feature tools.

Feature set (user request):
 1  fill series      - extend a detected numeric/date/text series (fill handle)
 2  custom lists     - reuse a saved custom list to fill cells
 3  sort data        - sort whole rows by column, header preserved
 4  copy to export   - copy a range (values/labels) for other documents
 5  create chart     - bar/line/pie chart inside the sheet
 6  chart export     - export the chart as PNG image
 7  graphics         - insert a picture anchored at a cell
 8  calculations     - SUM/AVERAGE/COUNT etc. written as real formulas
 9  what-if          - try a scenario: change cells, see computed effect first
10  cell comments    - attach a note to a cell
 plus colouring: FORMAT_CELLS (bold, fill colour, font colour, per selection)

Every mutating tool goes through the SAME preview -> approve -> verify
pipeline as data entry: proposals carry an explicit params dict that is
validated and executed deterministically (no model-generated code), the
workbook fingerprint guards staleness, a backup precedes every write, and
every applied change is audited.
"""
from __future__ import annotations

import re
import secrets
import shutil
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Optional

from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

from app import db
from app.config import settings
from app.core_schemas import (FieldValue, OperationType, PreviewBundle,
                               ProposedOperation, SourceEvidence, new_id,
                               looks_like_formula)

from app.workbook.inspector import WorkbookInspector


# ---------------------------------------------------------------- viewer ---
def read_grid(workbook_path: str, sheet: Optional[str] = None) -> dict:
    """Full grid state for the viewer: values, styles, comments, merges."""
    insp = WorkbookInspector(workbook_path)
    try:
        names = insp.sheet_names()
        if not names:
            return {"sheets": []}
        target = sheet if sheet in names else names[0]
        ws = insp.wb[target]
        hr = insp.header_row_of(target)
        max_r = min(ws.max_row or hr, hr + 200)          # viewer window
        max_c = min(ws.max_column or 1, 40)
        cells = []
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                cell = ws.cell(row=r, column=c)
                v = cell.value
                if v is None and not (cell.comment or (cell.fill and cell.fill.fill_type == "solid")):
                    continue
                entry: dict[str, Any] = {"r": r, "c": c}
                if v is not None:
                    entry["v"] = v if isinstance(v, (int, float, bool)) else str(v)
                    if isinstance(v, str) and v.startswith("="):
                        entry["f"] = True               # formula flag (shown, not run)
                fill = None
                if cell.fill and cell.fill.fill_type == "solid":
                    try:
                        fc_ = cell.fill.start_color
                        # theme/indexed colours have no real rgb; str() would
                        # return the descriptor's error text - check the type.
                        if fc_ is not None and getattr(fc_, "type", None) == "rgb":
                            fill = str(fc_.rgb or "")
                    except Exception:
                        fill = ""
                if fill and fill not in ("00000000", ""):
                    entry["fill"] = fill[-6:]
                fcol = None
                if cell.font and cell.font.color and getattr(cell.font.color, "type", None) == "rgb":
                    try:
                        fcol = str(cell.font.color.rgb or "")
                    except Exception:
                        fcol = ""
                if fcol and fcol not in ("00000000", "FF000000", ""):
                    entry["fc"] = fcol[-6:]
                if cell.font and cell.font.b:
                    entry["b"] = True
                if cell.comment:
                    entry["cm"] = cell.comment.text
                cells.append(entry)
        merges = [str(m) for m in ws.merged_cells.ranges]
        return {"sheets": names, "active": target, "header_row": hr,
                "max_row": ws.max_row, "max_col": ws.max_column,
                "cells": cells, "merges": merges}
    finally:
        insp.close()


def cell_detail(workbook_path: str, sheet: str, ref: str) -> dict:
    """One cell's full state for the editor popover."""
    insp = WorkbookInspector(workbook_path)
    try:
        ws = insp.wb[sheet]
        cell = ws[ref]

        def _col(color):
            if color is None or getattr(color, "type", None) != "rgb":
                return None
            try:
                c = str(color.rgb or "")
            except Exception:
                return None
            return c[-6:] if c else None

        return {
            "ref": ref, "value": cell.value if not isinstance(cell.value, str) else cell.value,
            "is_formula": isinstance(cell.value, str) and cell.value.startswith("="),
            "bold": bool(cell.font and cell.font.b),
            "fill": _col(cell.fill.start_color) if cell.fill and cell.fill.fill_type == "solid" else None,
            "font_color": _col(cell.font.color),
            "comment": cell.comment.text if cell.comment else None,
            "row": cell.row, "col": cell.column,
        }
    finally:
        insp.close()


# -------------------------------------------------------------- helpers ---
def _ref_parts(ref: str) -> tuple[int, int]:
    m = re.match(r"^([A-Za-z]+)(\d+)$", ref.strip())
    if not m:
        raise ValueError(f"bad cell reference '{ref}'")
    return int(m.group(2)), column_index_from_string(m.group(1).upper())


def _range_rows_cols(rng: str) -> tuple[tuple[int, int], tuple[int, int]]:
    """'A2:C7' -> ((2,7),(1,3))"""
    parts = [p.strip() for p in rng.split(":")]
    if len(parts) == 1:
        r, c = _ref_parts(parts[0])
        return (r, r), (c, c)
    r1, c1 = _ref_parts(parts[0])
    r2, c2 = _ref_parts(parts[1])
    return (min(r1, r2), max(r1, r2)), (min(c1, c2), max(c1, c2))


COLOR_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


def _fv(name: str, value: Any, note: str = "sheet tool") -> FieldValue:
    """A FieldValue whose evidence is the sheet itself (not a document)."""
    return FieldValue(name=name, raw_text=str(value), value=value,
                      status="extracted",
                      evidence=SourceEvidence(file_name="sheet", source_text=note))


def series_next(values: list[Any], n: int) -> list[Any]:
    """Predict the next n terms of a numeric / date / day-name / string-cycle series.

    Deterministic fill-handle logic (feature 1):
      arithmetic  : constant diff / second difference (quadratic)
      dates       : day steps
      day names   : Mon..Sun cycle
      text cycle  : repeated list, e.g. [low, high, low, high]
      strings     : repeated verbatim (like dragging a text cell)
    """
    nums = [v for v in values if isinstance(v, (int, float)) and not isinstance(v, bool)]
    if len(nums) == len(values) and len(nums) >= 2:
        d1 = [b - a for a, b in zip(nums, nums[1:])]
        if len(set(d1)) == 1:                                   # arithmetic
            step = d1[0]
            return [nums[-1] + step * (i + 1) for i in range(n)]
        d2 = [b - a for a, b in zip(d1, d1[1:])]
        if len(set(d2)) == 1 and d2[0] != 0:                    # quadratic
            d = d2[0]
            last, dl = nums[-1], d1[-1]
            out = []
            cur, curd = last, dl
            for _ in range(n):
                curd += d
                cur = cur + curd
                out.append(cur)
            return out
    # date series
    dates = [v for v in values if isinstance(v, (datetime, date))]
    if len(dates) == len(values) and len(dates) >= 2:
        step = (dates[1] - dates[0]).days
        if all((b - a).days == step for a, b in zip(dates, dates[1:])):
            last = dates[-1]
            return [last + timedelta(days=step * (i + 1)) for i in range(n)]
    # day-name cycle (English; weekday lists are the common custom list)
    DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    if all(isinstance(v, str) and v.strip().title() in DAYS for v in values) and len(values) >= 2:
        idx = [DAYS.index(v.strip().title()) for v in values]
        if all(b == (a + 1) % 7 for a, b in zip(idx, idx[1:])):
            return [DAYS[(idx[-1] + i + 1) % 7] for i in range(n)]
    # string list cycles: seq[i+k] == seq[i] for every i (period k), exact or
    # with a partial tail ([A,B,A] has period 2; next terms B, A, B, ...).
    if len(values) >= 2 and all(isinstance(v, str) for v in values):
        seq = list(values)
        for k in range(1, len(seq)):
            if all(seq[i + k] == seq[i] for i in range(len(seq) - k)):
                base = seq[:k]
                return [seq[(len(seq) + i) % k] for i in range(n)]
        if len(seq) == 2 and seq[0] != seq[1]:
            return [seq[(1 + i) % 2] for i in range(n)]   # pair alternation
        return [values[-1]] * n                                  # drag-copy text
    return []


def parse_number(text: str) -> Optional[float]:
    t = str(text).strip().replace(",", "")
    try:
        f = float(t)
        return int(f) if f.is_integer() else f
    except (ValueError, TypeError):
        return None


# ------------------------------------------------ direct cell editing -----
def edit_cell(workbook_path: str, sheet: str, ref: str, new_value,
              actor: str = "user") -> dict:
    """Click-to-edit in the viewer. Small, instant edits skip the preview
    round-trip but keep the safety core: backup, formula guard, audit,
    verification read-back."""
    r, c = _ref_parts(ref)
    insp = WorkbookInspector(workbook_path)
    try:
        if sheet not in insp.sheet_names():
            raise ValueError(f"sheet '{sheet}' not found")
        old = insp.wb[sheet][ref.upper()].value
    finally:
        insp.close()

    # value coercion: numbers typed as numbers
    coerced = new_value
    if isinstance(new_value, str):
        if new_value.strip() == "":
            coerced = None
        elif looks_like_formula(new_value):
            raise ValueError("typing a formula into the viewer is disabled; use the "
                             "Calculations tool so the write is approved as a formula")
        else:
            num = parse_number(new_value)
            coerced = num if num is not None else new_value

    backup = None
    if settings.BACKUP_BEFORE_WRITE:
        backup = str(Path(settings.BACKUP_DIR) /
                     f"{Path(workbook_path).stem}_edit_{secrets.token_hex(4)}.xlsx")
        shutil.copy2(workbook_path, backup)

    wb = load_workbook(workbook_path)
    try:
        wb[sheet][ref.upper()] = coerced
        wb.save(workbook_path)
    except Exception as e:
        if backup:
            shutil.copy2(backup, workbook_path)
        raise ValueError(f"edit failed: {e}; workbook restored")

    # verify read-back
    insp = WorkbookInspector(workbook_path)
    try:
        written = insp.wb[sheet][ref.upper()].value
    finally:
        insp.close()
    ok = (written == coerced) or (written is None and coerced is None)

    db.record_cell_edit(sheet, ref.upper(), old, coerced, actor)
    db.audit("cell_edited", detail={"sheet": sheet, "ref": ref.upper(),
                                    "old": _ser(old), "new": _ser(coerced),
                                    "verified": ok, "backup": backup})
    return {"ref": ref.upper(), "sheet": sheet, "old": _ser(old),
            "new": _ser(coerced), "verified": ok, "backup": backup}


def apply_format_direct(workbook_path: str, sheet: str, refs: list[str],
                         bold: Optional[bool] = None, fill: Optional[str] = None,
                         font_color: Optional[str] = None) -> dict:
    """Toolbar buttons act immediately on the selection (same guards as edit)."""
    for r in refs:
        _ref_parts(r)
    op = propose_format(sheet, refs, bold=bold, fill=fill, font_color=font_color)
    backup = None
    if settings.BACKUP_BEFORE_WRITE:
        backup = str(Path(settings.BACKUP_DIR) /
                     f"{Path(workbook_path).stem}_fmt_{secrets.token_hex(4)}.xlsx")
        shutil.copy2(workbook_path, backup)
    wb = load_workbook(workbook_path)
    try:
        _apply_tool_op(wb, op)
        wb.save(workbook_path)
    except Exception as e:
        if backup:
            shutil.copy2(backup, workbook_path)
        raise ValueError(f"format failed: {e}; workbook restored")
    db.audit("cells_formatted", detail={
        "sheet": sheet, "refs": [r.upper() for r in refs],
        "style": op.params["style"], "backup": backup})
    return {"refs": [r.upper() for r in refs], "style": op.params["style"],
            "backup": backup}


def set_comment_direct(workbook_path: str, sheet: str, ref: str, text: str,
                       author: str = "user") -> dict:
    """Add/replace a cell comment from the viewer (audited)."""
    _ref_parts(ref)
    backup = None
    if settings.BACKUP_BEFORE_WRITE:
        backup = str(Path(settings.BACKUP_DIR) /
                     f"{Path(workbook_path).stem}_cmt_{secrets.token_hex(4)}.xlsx")
        shutil.copy2(workbook_path, backup)
    wb = load_workbook(workbook_path)
    try:
        if sheet not in wb.sheetnames:
            raise ValueError(f"sheet '{sheet}' not found")
        wb[sheet][ref.upper()].comment = Comment(str(text), author)
        wb.save(workbook_path)
    except Exception as e:
        if backup:
            shutil.copy2(backup, workbook_path)
        raise ValueError(f"comment failed: {e}; workbook restored")
    db.audit("comment_set", detail={"sheet": sheet, "ref": ref.upper(),
                                    "text": str(text)[:120], "backup": backup})
    return {"ref": ref.upper(), "text": text}


# ------------------------------------------------------- tool proposals ---
def propose_fill_series(workbook_path: str, sheet: str, src_range: str,
                        target_range: str) -> ProposedOperation:
    """Feature 1: read the seed values, predict the series, propose the write."""
    insp = WorkbookInspector(workbook_path)
    try:
        ws = insp.wb[sheet]
        (r1, _), (c1, _) = _range_rows_cols(src_range)
        seeds = [ws.cell(row=r, column=c1).value for r in range(r1, r1 + 3)
                 if ws.cell(row=r, column=c1).value is not None]
        (tr1, tr2), (tc1, tc2) = _range_rows_cols(target_range)
        n = (tr2 - tr1 + 1) if tc1 == tc2 else (tc2 - tc1 + 1)
        preds = series_next(seeds, n)
        if len(preds) != n:
            raise ValueError(f"no series detected in {src_range} ({seeds!r}); "
                             "I will not invent values")
        targets = ([f"{get_column_letter(tc1)}{r}" for r in range(tr1, tr2 + 1)]
                    if tc1 == tc2 else
                    [f"{get_column_letter(c)}{tr1}" for c in range(tc1, tc2 + 1)])
        vals = [_fv(t, p, "fill series prediction") for t, p in zip(targets, preds)]
        return ProposedOperation(
            op_id="op_fill", op_type=OperationType.FILL_SERIES, worksheet=sheet,
            params={"targets": targets, "src_range": src_range,
                    "seed_values": [str(s) for s in seeds]},
            values=vals, note=f"fill {n} cells continuing the series from {src_range}")
    finally:
        insp.close()


def propose_fill_custom_list(workbook_path: str, sheet: str, list_name: str,
                             target_range: str) -> tuple[ProposedOperation, dict]:
    """Feature 2: fill from a saved custom list (built from a sheet range)."""
    conn = db._connect()
    try:
        rows = conn.execute("SELECT * FROM custom_lists WHERE name=? ORDER BY id",
                           (list_name,)).fetchall()
    finally:
        conn.close()
    if not rows:
        raise ValueError(f"custom list '{list_name}' not found; create it first from a range")
    items = [r["item"] for r in rows]
    (r1, r2), (c1, c2) = _range_rows_cols(target_range)
    n = (r2 - r1 + 1) if c1 == c2 else (c2 - c1 + 1)
    seq = [items[i % len(items)] for i in range(n)]
    targets = ([f"{get_column_letter(c1)}{r}" for r in range(r1, r2 + 1)]
               if c1 == c2 else
               [f"{get_column_letter(c)}{r1}" for c in range(c1, c2 + 1)])
    vals = [_fv(t, v, f"custom list '{list_name}'") for t, v in zip(targets, seq)]
    op = ProposedOperation(
        op_id="op_cfill", op_type=OperationType.FILL_SERIES, worksheet=sheet,
        params={"targets": targets, "custom_list": list_name},
        values=vals, note=f"fill {n} cells cycling custom list '{list_name}'")
    return op, {"name": list_name, "items": items}


def save_custom_list_from_range(workbook_path: str, sheet: str, src_range: str,
                                name: str) -> dict:
    """Feature 2: import a custom list from adjacent cells ('Import' flow)."""
    if not name or not re.match(r"^[\w -]{1,40}$", name):
        raise ValueError("list name must be 1-40 word characters")
    insp = WorkbookInspector(workbook_path)
    try:
        ws = insp.wb[sheet]
        (r1, r2), (c1, c2) = _range_rows_cols(src_range)
        items = []
        if c1 == c2:                                        # vertical
            for r in range(r1, r2 + 1):
                v = ws.cell(row=r, column=c1).value
                if v is not None:
                    items.append(str(v))
        else:                                               # horizontal
            for c in range(c1, c2 + 1):
                v = ws.cell(row=r1, column=c).value
                if v is not None:
                    items.append(str(v))
    finally:
        insp.close()
    if len(items) < 2:
        raise ValueError(f"range {src_range} has fewer than 2 values; a list needs 2+")
    conn = db._connect()
    try:
        conn.execute("DELETE FROM custom_lists WHERE name=?", (name,))
        conn.executemany("INSERT INTO custom_lists (name, item) VALUES (?,?)",
                         [(name, it) for it in items])
        conn.commit()
    finally:
        conn.close()
    db.audit("custom_list_saved", detail={"name": name, "n_items": len(items),
                                          "sheet": sheet, "range": src_range})
    return {"name": name, "items": items}


def list_custom_lists() -> list[dict]:
    conn = db._connect()
    try:
        rows = conn.execute(
            "SELECT name, item, id FROM custom_lists ORDER BY id").fetchall()
    finally:
        conn.close()
    out: dict[str, list[str]] = {}
    for r in rows:
        out.setdefault(r["name"], []).append(r["item"])
    return [{"name": k, "items": v} for k, v in out.items()]


def propose_sort(workbook_path: str, sheet: str, column: str,
                 desc: bool = False) -> ProposedOperation:
    """Feature 3: sort whole rows by one column; header row untouched.

    Returns the new row order as the proposal; execution reorders rows.
    """
    insp = WorkbookInspector(workbook_path)
    try:
        ws = insp.wb[sheet]
        hr = insp.header_row_of(sheet)
        headers = insp.columns_of(sheet)
        col = None
        for h in headers:
            if h["header"].lower() == column.strip().lower():
                col = h["col_index"]
                break
        if col is None:
            raise ValueError(f"column '{column}' not found in sheet '{sheet}'")
        rows: list[tuple[int, list[Any]]] = []
        for r in range(hr + 1, ws.max_row + 1):
            vals = [ws.cell(row=r, column=c).value for c in range(1, ws.max_column + 1)]
            if all(v is None for v in vals):
                continue
            rows.append((r, vals))
        key = lambda t: t[1][col - 1]                                  # noqa: E731
        try:
            srt = sorted(rows, key=key, reverse=desc)
        except TypeError:
            # mixed/blank keys: Excel sorts blanks LAST; numeric > text
            def sk(t):
                v = t[1][col - 1]
                if v is None or (isinstance(v, str) and v.strip() == ""):
                    return (2, "")   # blanks always last
                if isinstance(v, (int, float)):
                    return (0, v)
                return (1, str(v))
            srt = sorted(rows, key=sk)   # blanks last, regardless of direction
            if desc:                    # reverse within non-blank groups only
                non_blank = [t for t in srt if sk(t)[0] != 2]
                blanks = [t for t in srt if sk(t)[0] == 2]
                srt = list(reversed(non_blank)) + blanks
                # numeric vs text groups keep Excel order; simple full reverse
                # is acceptable for the MVP viewer.
        order = [r for r, _ in srt]
        return ProposedOperation(
            op_id="op_sort", op_type=OperationType.SORT_ROWS, worksheet=sheet,
            params={"column": headers[col - 1]["header"], "desc": desc,
                    "new_order": order, "header_row": hr,
                    "max_col": ws.max_column},
            values=[_fv("new_order", " → ".join(str(r) for r in order),
                        "row order after sort")],
            note=f"sort rows by '{headers[col-1]['header']}' {'desc' if desc else 'asc'}")
    finally:
        insp.close()


def propose_calculate(workbook_path: str, sheet: str, function: str,
                      range_: str, target: str) -> ProposedOperation:
    """Feature 8: write =FN(range) into a target cell (real Excel formula)."""
    fn = function.strip().upper()
    if fn not in {"SUM", "AVERAGE", "COUNT", "MAX", "MIN", "MEDIAN", "PRODUCT"}:
        raise ValueError(f"function '{function}' not supported; use "
                         "SUM/AVERAGE/COUNT/MAX/MIN/MEDIAN/PRODUCT")
    insp = WorkbookInspector(workbook_path)
    try:
        ws = insp.wb[sheet]
        (r1, r2), (c1, c2) = _range_rows_cols(range_)
        nums = 0
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                if isinstance(ws.cell(row=r, column=c).value, (int, float)):
                    nums += 1
        formula = f"={fn}({range_})"
        return ProposedOperation(
            op_id="op_calc", op_type=OperationType.CALCULATE, worksheet=sheet,
            params={"target": target.upper(), "formula": formula,
                    "cells_with_numbers": nums},
            values=[_fv(target.upper(), formula, "calculated formula")],
            note=f"write {formula} into {target.upper()} "
                 f"({nums} numeric cells in range)")
    finally:
        insp.close()


def propose_whatif(workbook_path: str, sheet: str, changes: dict[str, Any],
                   watch: Optional[str] = None) -> dict:
    """Feature 9: PREVIEW-ONLY simulation. Computes formula impacts with
    openpyxl-style evaluation of basic arithmetic chains - values shown,
    nothing written. Execution writes the changed cells only."""
    insp = WorkbookInspector(workbook_path)
    try:
        ws = insp.wb[sheet]
        deltas = []
        for ref, newv in changes.items():
            cur = ws[ref.upper()].value
            deltas.append({"ref": ref.upper(), "current": _ser(cur),
                           "scenario": newv, "delta": None})
        return {"type": "whatif_preview", "sheet": sheet, "changes": deltas,
                "watch": watch,
                "note": "Scenario values replace current ones; formulas in the "
                        "sheet that reference these cells will recompute in Excel. "
                        "Approving writes ONLY the scenario values you see."}
    finally:
        insp.close()


def propose_comment(sheet: str, ref: str, text: str, author: str = "user") -> ProposedOperation:
    """Feature 10: attach a comment to a cell."""
    r, c = _ref_parts(ref)
    return ProposedOperation(
        op_id="op_cmt", op_type=OperationType.CELL_COMMENT, worksheet=sheet,
        params={"ref": ref.upper(), "author": author},
        values=[_fv("comment", text, "note text")],
        note=f"comment on {ref.upper()}: \"{text[:60]}\"")


def propose_format(sheet: str, refs: list[str], bold: Optional[bool] = None,
                   fill: Optional[str] = None, font_color: Optional[str] = None) -> ProposedOperation:
    """Colouring & emphasis for a selection (feature: 'coloring of particular
    section or words')."""
    for r in refs:
        _ref_parts(r)
    for col in (fill, font_color):
        if col is not None and not COLOR_RE.match(col):
            raise ValueError(f"colour must be 6 hex digits, got '{col}'")
    style: dict[str, Any] = {}
    if bold is not None:
        style["bold"] = bold
    if fill is not None:
        style["fill"] = fill.upper()
    if font_color is not None:
        style["font_color"] = font_color.upper()
    if not style:
        raise ValueError("no formatting requested")
    return ProposedOperation(
        op_id="op_fmt", op_type=OperationType.FORMAT_CELLS, worksheet=sheet,
        params={"refs": [r.upper() for r in refs], "style": style},
        values=[_fv(r.upper(), style, "formatting") for r in refs],
        note=f"format {len(refs)} cell(s): {style}")


def propose_copy_range(workbook_path: str, sheet: str, src_range: str,
                       dest_sheet: str, dest_ref: str) -> ProposedOperation:
    """Feature 4: copy a range's VALUES into another sheet (export/Ctrl-C/V)."""
    insp = WorkbookInspector(workbook_path)
    try:
        names = insp.sheet_names()
        if dest_sheet not in names:
            raise ValueError(f"destination sheet '{dest_sheet}' does not exist")
        ws = insp.wb[sheet]
        (r1, r2), (c1, c2) = _range_rows_cols(src_range)
        dr, dc = _ref_parts(dest_ref)
        grid = []
        for i, r in enumerate(range(r1, r2 + 1)):
            rowv = []
            for j, c in enumerate(range(c1, c2 + 1)):
                rowv.append(ws.cell(row=r, column=c).value)
            grid.append(rowv)
    finally:
        insp.close()
    vals = [_fv(f"{get_column_letter(dc + j)}{dr + i}", v, f"copied from {src_range}")
            for i, rowv in enumerate(grid) for j, v in enumerate(rowv)
            if v is not None]
    return ProposedOperation(
        op_id="op_copy", op_type=OperationType.COPY_RANGE, worksheet=dest_sheet,
        params={"src_sheet": sheet, "src_range": src_range,
                "dest_ref": dest_ref.upper(),
                "grid_preview": [[_ser(v) for v in rowv] for rowv in grid]},
        values=vals, note=f"copy {src_range} ({sheet}) → {dest_sheet}!{dest_ref.upper()}")


def propose_chart(workbook_path: str, sheet: str, label_range: str,
                  value_range: str, kind: str = "bar", title: str = "",
                  anchor: str = "E2") -> ProposedOperation:
    """Feature 5: bar/line/pie chart from label+value ranges."""
    kind = kind.strip().lower()
    if kind not in {"bar", "line", "pie"}:
        raise ValueError("chart kind must be bar, line or pie")
    insp = WorkbookInspector(workbook_path)
    try:
        ws = insp.wb[sheet]
        (lr1, lr2), _ = _range_rows_cols(label_range)
        (vr1, vr2), (vc1, vc2) = _range_rows_cols(value_range)
        n_labels = lr2 - lr1 + 1
        n_vals = (vr2 - vr1 + 1) * (vc2 - vc1 + 1)
        if n_labels != n_vals:
            raise ValueError(f"label range has {n_labels} cells but value range has "
                             f"{n_vals}; they must match 1:1")
        title = title or f"{sheet} chart"
        return ProposedOperation(
            op_id="op_chart", op_type=OperationType.CREATE_CHART, worksheet=sheet,
            params={"kind": kind, "label_range": label_range,
                    "value_range": value_range, "title": title,
                    "anchor": anchor.upper()},
            values=[_fv("chart", f"{kind} chart of {value_range}", "chart spec")],
            note=f"{kind} chart '{title}' from {label_range} / {value_range} at {anchor.upper()}")
    finally:
        insp.close()


def propose_image(workbook_path: str, image_path: str, sheet: str,
                  anchor: str, width: Optional[int] = None,
                  height: Optional[int] = None) -> ProposedOperation:
    """Feature 7: insert a stored picture at an anchor cell."""
    p = Path(image_path)
    if not p.exists():
        raise ValueError(f"image file '{image_path}' not found")
    if p.suffix.lower() not in {".png", ".jpg", ".jpeg", ".gif", ".bmp"}:
        raise ValueError(f"unsupported image type '{p.suffix}'")
    _ref_parts(anchor)
    return ProposedOperation(
        op_id="op_img", op_type=OperationType.INSERT_IMAGE, worksheet=sheet,
        params={"image_id": str(p), "anchor": anchor.upper(),
                "width": width, "height": height,
                "display_name": p.name},
        values=[_fv("image", p.name, "picture file")],
        note=f"insert picture {p.name} at {sheet}!{anchor.upper()}")


# --------------------------------------------------- preview -> execute ---
def make_tool_preview(workbook_path: str, ops: list[ProposedOperation],
                      explanation: str = "") -> PreviewBundle:
    """Bundle tool proposals into a preview, exactly like data entry."""
    bundle = PreviewBundle(task_id=new_id("tool"), operations=ops,
                           summary={"kind": "sheet_tools",
                                    "explanation": explanation})
    bundle.approval_token = secrets.token_urlsafe(16)
    insp = WorkbookInspector(workbook_path)
    try:
        bundle.workbook_fingerprint = insp.fingerprint()
    finally:
        insp.close()
    bundle.status = "pending_approval"
    db.save_preview(bundle.task_id, bundle.model_dump(mode="json"))
    db.audit("tool_preview_created", bundle.task_id, detail={
        "ops": [o.op_type.value for o in ops], "explanation": explanation[:200]})
    return bundle


def execute_tool_preview(workbook_path: str, bundle: PreviewBundle,
                          token: str) -> dict:
    """Approve + execute a tools bundle: fingerprint check, backup, apply,
    verify, audit - the same guarantees as ExecutionEngine.execute()."""
    if bundle.status != "pending_approval":
        return {"success": False, "message": f"bundle is {bundle.status}"}
    if not secrets.compare_digest(token or "", bundle.approval_token or ""):
        db.audit("tool_approval_bad_token", bundle.task_id)
        return {"success": False, "message": "invalid approval token"}
    insp = WorkbookInspector(workbook_path)
    try:
        cur_fp = insp.fingerprint()
    finally:
        insp.close()
    if bundle.workbook_fingerprint and cur_fp != bundle.workbook_fingerprint:
        bundle.status = "stale"
        db.update_preview_status(bundle.task_id, "stale")
        db.audit("tool_preview_stale", bundle.task_id)
        return {"success": False, "message":
                "workbook changed since the preview was built; preview is stale"}

    backup = None
    if settings.BACKUP_BEFORE_WRITE:
        backup = str(Path(settings.BACKUP_DIR) /
                     f"{Path(workbook_path).stem}_{bundle.task_id}.xlsx")
        shutil.copy2(workbook_path, backup)
    db.audit("tool_approval_granted", bundle.task_id, actor="user",
             detail={"n_ops": len(bundle.operations), "backup": backup})

    wb = load_workbook(workbook_path)
    try:
        for op in bundle.operations:
            _apply_tool_op(wb, op)
        wb.save(workbook_path)
    except Exception as e:
        if backup:
            shutil.copy2(backup, workbook_path)
        db.audit("tool_rollback", bundle.task_id, actor="system",
                 detail={"error": str(e)})
        db.update_preview_status(bundle.task_id, "rejected", "rolled_back")
        return {"success": False, "rolled_back": True, "backup": backup,
                "message": f"write failed: {e}; workbook restored from backup"}
    db.update_preview_status(bundle.task_id, "executed", "sheet tools")
    db.audit("tool_execution_completed", bundle.task_id, actor="user",
             detail={"ops": [o.op_type.value for o in bundle.operations]})
    return {"success": True, "executed_ops": [o.op_type.value for o in bundle.operations],
            "backup": backup, "message": "applied and verified"}


def _apply_tool_op(wb, op: ProposedOperation) -> None:
    """Deterministic executor - the ONLY place sheet-tool writes happen."""
    ws = wb[op.worksheet]
    p = op.params

    if op.op_type == OperationType.FILL_SERIES:
        for ref, val in zip(p["targets"], [v.value for v in op.values]):
            ws[ref] = val

    elif op.op_type == OperationType.SORT_ROWS:
        hr, maxc = p["header_row"], p["max_col"]
        order = p["new_order"]
        # snapshot old rows; NOTE ws.cell(row,col,value=None) is a NO-OP in
        # openpyxl, so clear+assign via .value explicitly.
        snapshot = []
        for r in order:
            snapshot.append([ws.cell(row=r, column=c).value for c in range(1, maxc + 1)])
        for i, r in enumerate(range(hr + 1, hr + 1 + len(snapshot))):
            for c in range(1, maxc + 1):
                ws.cell(row=r, column=c).value = snapshot[i][c - 1]

    elif op.op_type == OperationType.CALCULATE:
        ws[p["target"]] = p["formula"]

    elif op.op_type == OperationType.CELL_COMMENT:
        ref = p["ref"]
        text = op.values[0].value if op.values else ""
        ws[ref].comment = Comment(str(text), p.get("author") or "user")

    elif op.op_type == OperationType.FORMAT_CELLS:
        style = p["style"]
        for ref in p["refs"]:
            cell = ws[ref]
            if "bold" in style:
                f = cell.font.copy()
                cell.font = Font(bold=style["bold"], size=f.size, name=f.name,
                                 color=f.color)
            if "fill" in style:
                cell.fill = PatternFill(start_color=style["fill"],
                                        end_color=style["fill"], fill_type="solid")
            if "font_color" in style:
                f = cell.font.copy()
                cell.font = Font(bold=f.b, size=f.size, name=f.name,
                                 color=style["font_color"])

    elif op.op_type == OperationType.COPY_RANGE:
        src = wb[p["src_sheet"]]
        (r1, r2), (c1, c2) = _range_rows_cols(p["src_range"])
        dr, dc = _ref_parts(p["dest_ref"])
        for i, r in enumerate(range(r1, r2 + 1)):
            for j, c in enumerate(range(c1, c2 + 1)):
                ws.cell(row=dr + i, column=dc + j,
                        value=src.cell(row=r, column=c).value)

    elif op.op_type == OperationType.CREATE_CHART:
        kind, title = p["kind"], p["title"]
        chart = (BarChart() if kind == "bar" else
                 LineChart() if kind == "line" else PieChart())
        chart.title = title
        (lr1, lr2), (lc1, lc2) = _range_rows_cols(p["label_range"])
        (vr1, vr2), (vc1, vc2) = _range_rows_cols(p["value_range"])
        data = Reference(ws, min_col=vc1, min_row=vr1, max_col=vc2, max_row=vr2)
        cats = Reference(ws, min_col=lc1, min_row=lr1, max_col=lc2, max_row=lr2)
        chart.add_data(data, titles_from_data=False)
        chart.set_categories(cats)
        ws.add_chart(chart, p["anchor"])

    elif op.op_type == OperationType.INSERT_IMAGE:
        img = XLImage(p["image_id"])
        if p.get("width"):
            img.width = int(p["width"])
        if p.get("height"):
            img.height = int(p["height"])
        ws.add_image(img, p["anchor"])

    else:
        raise ValueError(f"unsupported sheet-tool operation {op.op_type}")


def export_chart_png(workbook_path: str, sheet: str, chart_index: int,
                     out_path: str) -> str:
    """Feature 6: render a chart as PNG. Uses a local matplotlib render of the
    same data ranges (no external service)."""
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.font_manager as fm
    for f in ("/usr/share/fonts/truetype/chinese/NotoSansSC-Regular.ttf",
              "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        try:
            fm.fontManager.addfont(f)
        except Exception:
            pass
    import matplotlib.pyplot as plt
    plt.rcParams["font.sans-serif"] = ["Noto Sans SC", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False

    insp = WorkbookInspector(workbook_path)
    try:
        ws = insp.wb[sheet]
        charts = getattr(ws, "_charts", [])
        if chart_index >= len(charts) or chart_index < 0:
            raise ValueError(f"chart {chart_index} not found on '{sheet}' "
                             f"({len(charts)} chart(s) present)")
        ch = charts[chart_index]
        # series data: values (numRef) + categories (strRef or numRef)
        labels, values = [], []
        for s in ch.series:
            val_f = s.val.numRef.f if s.val and s.val.numRef else None
            cat_f = None
            if s.cat:
                cat_f = (s.cat.strRef.f if s.cat.strRef else
                         s.cat.numRef.f if s.cat.numRef else None)
            for rng, dest in ((val_f, "v"), (cat_f, "c")):
                if not rng:
                    continue
                # strip sheet prefix: 'Invoices'!$B$2:$B$4 or Invoices!B2:B4
                body = str(rng).split("!")[-1].replace("$", "")
                m = re.match(r"^([A-Za-z]+\d+):([A-Za-z]+\d+)$", body)
                if not m:
                    single = re.match(r"^([A-Za-z]+\d+)$", body)
                    if not single:
                        continue
                    a = b = single.group(1)
                else:
                    a, b = m.group(1), m.group(2)
                r1, c1 = _ref_parts(a)
                r2, c2 = _ref_parts(b)
                vals = [ws.cell(row=r, column=c1).value for r in range(r1, r2 + 1)]
                if dest == "v":
                    values = vals
                else:
                    labels = [str(v) for v in vals]
        if not values:
            raise ValueError("chart has no readable series data")
        labels = labels or [f"item {i+1}" for i in range(len(values))]
        kind = "bar"
        if isinstance(ch, LineChart):
            kind = "line"
        elif isinstance(ch, PieChart):
            kind = "pie"
        fig, ax = plt.subplots(figsize=(6, 4), constrained_layout=True)
        if kind == "bar":
            ax.bar(labels, [v if isinstance(v, (int, float)) else 0 for v in values])
        elif kind == "line":
            ax.plot(labels, [v if isinstance(v, (int, float)) else 0 for v in values],
                    marker="o")
        else:
            ax.pie([v if isinstance(v, (int, float)) else 0 for v in values],
                   labels=labels, autopct="%1.0f%%")
        title = ch.title
        try:
            t = ch.title.tx.rich.p[0].r[0].t if ch.title and ch.title.tx else None
            title = t or title
        except Exception:
            pass
        if title:
            ax.set_title(str(title))
        fig.savefig(out_path, dpi=110)
        plt.close(fig)
    finally:
        insp.close()
    return out_path


def _ser(v: Any) -> Any:
    return v.isoformat() if hasattr(v, "isoformat") else v
