"""Natural-language sheet-tool intent: chat text -> tool proposal bundle.

The LLM classifies WHICH tool + parameters (multilingual, like the interpreter);
deterministic fallback regex covers the common cases. The tool engine then
builds the preview; execution needs approval as always. The model proposes
tool + params only - execution stays deterministic.
"""
from __future__ import annotations

import re
from typing import Any, Optional

from app.core_schemas import OperationType, PreviewBundle, ProposedOperation
from app.providers.llm import LLMError, get_llm, llm_json
from app.providers.speech import detect_language
from app.sheet_tools import (list_custom_lists, propose_calculate,
                             propose_chart, propose_comment,
                             propose_copy_range, propose_fill_series,
                             propose_format, propose_sort)

from app.workbook.inspector import WorkbookInspector

TOOLS_SYSTEM = (
    "You pick ONE Excel sheet tool for the user's instruction and extract its "
    "parameters. Users may write imperfect English, Tanglish, Hinglish or Hindi. "
    "Reply ONLY with JSON: "
    '{"tool": "fill_series|custom_list|sort|copy|chart|chart_export|graphics|'
    'calculate|what_if|comment|color|none", '
    '"sheet": string|null (exact sheet name if stated), '
    '"range": string|null like "A2:A9", '
    '"column": string|null (header name for sort), '
    '"desc": boolean, '
    '"function": string|null (SUM/AVERAGE/COUNT/MAX/MIN/MEDIAN/PRODUCT), '
    '"target": string|null cell ref for the result, '
    '"kind": string|null (bar|line|pie for charts), '
    '"title": string|null (chart title), '
    '"color": string|null 6-hex like "FFD966" or a basic name, '
    '"text": string|null (comment text or note), '
    '"cells": object|null (what_if scenario {ref: new value}), '
    '"notes": string}. '
    "RULES: cell refs and ranges must be in A1 notation if present. "
    "If the instruction matches NO tool, use tool=none. Never invent ranges."
)


# -- colour name map (English + Tamil/Hindi romanised words users mix in) --
COLOR_NAMES = {
    "red": "FF0000", "green": "00B050", "blue": "4472C4", "yellow": "FFD966",
    "orange": "ED7D31", "purple": "7030A0", "pink": "FFC0CB", "grey": "A6A6A6",
    "gray": "A6A6A6", "black": "000000", "white": "FFFFFF", "cyan": "00B0F0",
    "brown": "843C0C", "dark red": "C00000", "dark blue": "002060",
    "light green": "C6EFCE", "light yellow": "FFF2CC", "light red": "FFC7CE",
    # romanised Tamil / Hindi colour words
    "chivappu": "FF0000", "sivappu": "FF0000", "pachai": "00B050",
    "manjal": "FFD966", "neelam": "4472C4", "vellai": "FFFFFF",
    "karuppu": "000000", "laal": "FF0000", "hara": "00B050", "peela": "FFD966",
    "neela": "4472C4", "kaala": "000000", "safed": "FFFFFF",
}


def resolve_color(c: Optional[str]) -> Optional[str]:
    if not c:
        return None
    c = str(c).strip().lower()
    if c in COLOR_NAMES:
        return COLOR_NAMES[c]
    if re.match(r"^[0-9a-f]{6}$", c):
        return c.upper()
    return None


def parse_tool_instruction(workbook_path: str, text: str) -> dict:
    """LLM classification with deterministic regex fallback."""
    lang = detect_language(text)
    out = None
    try:
        out = llm_json(TOOLS_SYSTEM, text)
        if not isinstance(out, dict):
            out = None
    except LLMError:
        out = None
    if out is None:
        out = fallback_tool_parse(text)
    out.setdefault("tool", "none")
    out["reply_language"] = lang
    out["sheet"] = out.get("sheet") or _active_sheet_name(workbook_path)
    return out


def fallback_tool_parse(text: str) -> dict:
    low = text.lower()
    d: dict[str, Any] = {"tool": "none"}
    if re.search(r"\b(sort|arrange|vazhi|sari|сортир)\b", low):
        d["tool"] = "sort"
        d["desc"] = bool(re.search(r"\b(desc|descending|high.*low|perusu|odissa|utari|राजेश)\b", low))
        m = re.search(r"\b(?:by|column|col)\s+([a-z_ ]{2,30})", low)
        if m:
            d["column"] = m.group(1).strip()
    elif re.search(r"\b(fill|series|handle|continue|niruthi vittu)\b", low) and re.search(r"\b(fill|series)\b", low):
        d["tool"] = "fill_series"
    elif re.search(r"\b(chart|graph|konam|konai|graphe|alari|வரைபட)\w*", low):
        d["tool"] = "chart"
        if re.search(r"\bpie\b", low):
            d["kind"] = "pie"
        elif re.search(r"\bline\b", low):
            d["kind"] = "line"
    elif re.search(r"\b(sum|total|average|avg|count|max|min|median|calculate|jusai)\b", low):
        d["tool"] = "calculate"
        for fn in ("sum", "average", "avg", "count", "max", "min", "median"):
            if re.search(rf"\b{fn}\b", low):
                d["function"] = "AVERAGE" if fn == "avg" else fn.upper()
                break
        rng = re.search(r"\b([a-j]\d+)\s*(?:to|-|:)\s*([a-j]\d+)", low)
        if rng:
            d["range"] = f"{rng.group(1).upper()}:{rng.group(2).upper()}"
    elif re.search(r"\b(comment|note|remark|kurippu|नोट)\b", low):
        d["tool"] = "comment"
    elif re.search(r"\b(colou?r|highlight|color|mark|niurai|sivappu|வண்ண)\b", low):
        d["tool"] = "color"
        for name in COLOR_NAMES:
            if name in low:
                d["color"] = name
                break
    elif re.search(r"\b(what.?if|scenario|padila|ennena nadakum)\b", low):
        d["tool"] = "what_if"
    elif re.search(r"\b(copy|duplicate|kopi|प्रतिलिपि)\b", low):
        d["tool"] = "copy"
    return d


def _active_sheet_name(workbook_path: str) -> Optional[str]:
    try:
        insp = WorkbookInspector(workbook_path)
        try:
            names = insp.sheet_names()
            return names[0] if names else None
        finally:
            insp.close()
    except Exception:
        return None


def build_tool_ops(workbook_path: str, parsed: dict,
                   selection: Optional[dict] = None,
                   message: str = "") -> tuple[list[ProposedOperation], dict]:
    """Turn a parsed tool instruction into proposal ops.

    `selection` (from the viewer UI): {sheet, refs: ["A2","A3"], anchor, range}
    supplies defaults for any parameter the instruction did not give.
    """
    sel = selection or {}
    sel_sheet = sel.get("sheet")
    # the sheet the user is VIEWING wins over the model's guess: the grid
    # context is ground truth for "where am I acting".
    sheet = sel_sheet or parsed.get("sheet")
    if not sheet:
        raise ValueError("no sheet available; upload a workbook first")
    refs = [r for r in (sel.get("refs") or []) if r]
    rng = parsed.get("range") or sel.get("range")
    tool = (parsed.get("tool") or "none").lower()
    meta: dict[str, Any] = {}

    if tool == "fill_series":
        if not rng and len(refs) >= 2:
            rng = f"{refs[0]}:{refs[-1]}"
        if not rng:
            raise ValueError("fill series needs a source range; select the seed cells "
                             "in the grid or write e.g. 'fill A2:A5 down to A10'")
        src = rng.strip()
        # target range: continue the column with the same length as the seed
        m = re.match(r"^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$", src)
        if not m:
            raise ValueError(f"bad range '{rng}'")
        col_letter, start_row = m.group(1), int(m.group(2))
        n_seed = (int(m.group(4)) - start_row + 1) if m.group(4) else 1
        end_row = start_row + n_seed * 2 - 1
        tgt = f"{col_letter}{start_row + n_seed}:{col_letter}{end_row}"
        op = propose_fill_series(workbook_path, sheet, src, tgt)
        return [op], meta

    if tool == "custom_list":
        name = parsed.get("title") or parsed.get("text")
        if not name:
            raise ValueError("which custom list? say e.g. 'fill custom list Days'")
        if not rng and refs:
            rng = f"{refs[0]}:{refs[-1]}"
        op, lst = propose_fill_custom_list(workbook_path, sheet, name, rng or refs[0])
        return [op], lst

    if tool == "sort":
        column = parsed.get("column")
        if column:
            # strip direction words the model attaches to the column name
            column = re.sub(r"\b(ascending|descending|asc|desc|high to low|low to high)\b",
                            "", str(column), flags=re.I).strip().rstrip(",")
        if not column and refs:
            column = _header_at(workbook_path, sheet, refs[0])
        if not column:
            raise ValueError("sort needs a column; select a cell in the column "
                             "or name it, e.g. 'sort by Amount'")
        op = propose_sort(workbook_path, sheet, column,
                          desc=bool(parsed.get("desc")))
        return [op], meta

    if tool == "copy":
        dest_sheet = parsed.get("sheet") or sheet
        if not rng and refs:
            rng = f"{refs[0]}:{refs[-1]}"
        if not rng:
            raise ValueError("copy needs a range; select cells or write 'copy A2:B4'")
        op = propose_copy_range(workbook_path, sheet, rng,
                                parsed.get("dest_sheet") or sheet,
                                parsed.get("target") or "A1")
        return [op], meta

    if tool == "chart":
        if not rng and refs:
            rng = f"{refs[0]}:{refs[-1]}"
        if not rng:
            raise ValueError("chart needs the value range; select the cells "
                             "(labels in the column to their left)")
        label_rng, value_rng = _split_label_value(workbook_path, sheet, rng)
        op = propose_chart(workbook_path, sheet, label_rng, value_rng,
                           kind=(parsed.get("kind") or "bar"),
                           title=parsed.get("title") or "",
                           anchor=parsed.get("target") or "E2")
        return [op], meta

    if tool == "calculate":
        fn = (parsed.get("function") or "SUM").upper()
        if not rng and refs:
            rng = f"{refs[0]}:{refs[-1]}"
        if not rng:
            # "sum of Amount column" -> the whole data column
            col = _column_from_words(parsed, text_hint=message)
            rng = _column_data_range(workbook_path, sheet, col) if col else None
            if not rng:
                raise ValueError("calculation needs a range; select the cells or write "
                                 "'sum of B2:B10'")
        target = parsed.get("target") or _next_free_cell(workbook_path, sheet, rng)
        op = propose_calculate(workbook_path, sheet, fn, rng, target)
        return [op], meta

    if tool == "what_if":
        cells = parsed.get("cells") or {}
        if isinstance(cells, dict):
            cells = {str(k).upper(): v for k, v in cells.items()
                     if re.match(r"^[A-Za-z]+\d+$", str(k)) and v is not None}
        else:
            cells = {}
        # deterministic fallback: "what if D2 was/were 20000" (possibly comma lists)
        if not cells:
            for m in re.finditer(r"\b([A-Za-z]+\d+)\s+(?:was|were|is|becomes?|ஆக)\s+([0-9.,]+)",
                                 str(parsed.get("notes") or "") + " " + (message or "") +
                                 " " + str(parsed.get("text") or ""), re.I):
                ref, val = m.group(1).upper(), m.group(2).replace(",", "")
                try:
                    cells[ref] = float(val) if "." in val else int(val)
                except ValueError:
                    pass
        if not cells and refs:
            # selection with a value hint in the message
            for m in re.finditer(r"([0-9][0-9.,]*)", str(message or "")):
                if refs:
                    try:
                        v = float(m.group(1).replace(",", ""))
                        cells[refs[0]] = int(v) if v.is_integer() else v
                    except ValueError:
                        pass
                break
        if not cells:
            raise ValueError("what-if needs a scenario; e.g. 'what if B2 were 20000'")
        from app.sheet_tools import propose_whatif
        return [], propose_whatif(workbook_path, sheet, cells,
                                  parsed.get("target"))

    if tool == "comment":
        text = parsed.get("text") or parsed.get("title")
        ref = parsed.get("target") or (refs[0] if refs else None)
        if not ref:
            raise ValueError("comment needs a cell; select one in the grid")
        if not text:
            raise ValueError("comment needs text")
        op = propose_comment(sheet, ref, text)
        return [op], meta

    if tool == "color":
        color = resolve_color(parsed.get("color"))
        if refs:
            targets = refs
        elif rng:
            targets = _expand_range(rng)
        else:
            raise ValueError("coloring needs cells; select them in the grid")
        bold = True if re.search(r"\bbold\b", str(parsed.get("notes") or "") + " " +
                                 str(parsed.get("text") or ""), re.I) else None
        op = propose_format(sheet, targets, bold=bold, fill=color)
        return [op], meta

    raise ValueError(f"no sheet tool matched; parsed tool={tool}")


def _column_from_words(parsed: dict, text_hint: Optional[str]) -> Optional[str]:
    """Find a column named by the instruction ('sum of Amount column')."""
    hint = (parsed.get("column") or parsed.get("notes") or text_hint or "")
    return str(hint).strip() or None


def _column_data_range(workbook_path: str, sheet: str, column: Optional[str]) -> Optional[str]:
    """'Amount' + sheet -> 'D2:D4' (data rows of that column)."""
    if not column:
        return None
    insp = WorkbookInspector(workbook_path)
    try:
        for h in insp.columns_of(sheet):
            if h["header"].lower() in column.lower() or column.lower() in h["header"].lower():
                hr = insp.header_row_of(sheet)
                last = hr + insp.record_count(sheet)
                from openpyxl.utils import get_column_letter
                L = get_column_letter(h["col_index"])
                return f"{L}{hr + 1}:{L}{last}"
    finally:
        insp.close()
    return None


def _header_at(workbook_path: str, sheet: str, ref: str) -> Optional[str]:
    insp = WorkbookInspector(workbook_path)
    try:
        m = re.match(r"([A-Za-z]+)(\d+)", ref)
        col = insp.wb[sheet][ref]
        hr = insp.header_row_of(sheet)
        return str(insp.wb[sheet].cell(row=hr, column=col.column).value or "") or None
    finally:
        insp.close()


def _expand_range(rng: str) -> list[str]:
    m = re.match(r"^([A-Za-z]+\d+):([A-Za-z]+\d+)$", rng.strip())
    if not m:
        return [rng]
    from openpyxl.utils import get_column_letter
    from app.sheet_tools import _ref_parts
    a = _ref_parts(m.group(1))
    b = _ref_parts(m.group(2))
    out = []
    for r in range(a[0], b[0] + 1):
        for c in range(a[1], b[1] + 1):
            out.append(f"{get_column_letter(c)}{r}")
    return out


def _split_label_value(workbook_path: str, sheet: str, rng: str) -> tuple[str, str]:
    """Value range + the column immediately left of it as labels."""
    from app.sheet_tools import _range_rows_cols
    (r1, r2), (c1, c2) = _range_rows_cols(rng)
    from openpyxl.utils import get_column_letter
    if c1 > 1:
        label = f"{get_column_letter(c1 - 1)}{r1}:{get_column_letter(c1 - 1)}{r2}"
    else:
        label = f"A{r1}:A{r2}"
    value = f"{get_column_letter(c1)}{r1}:{get_column_letter(c2)}{r2}"
    return label, value


def _next_free_cell(workbook_path: str, sheet: str, rng: str) -> str:
    """A free cell below the range for a calculation result."""
    from openpyxl.utils import get_column_letter
    from app.sheet_tools import _range_rows_cols
    (r1, r2), (c1, _) = _range_rows_cols(rng)
    return f"{get_column_letter(c1)}{r2 + 2}"
