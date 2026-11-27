"""WorkbookInspector: structural understanding of an existing workbook.

Inspect (spec section 6): worksheets, tables, headers, column dtypes, data
ranges, formulas, records, named ranges, identifiers, relationships. Only
metadata + targeted reads go to the LLM — never the whole workbook.
"""
from __future__ import annotations

import hashlib
import re
from pathlib import Path
from typing import Any, Optional

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from app.core_schemas import looks_like_formula, sanitize_for_literal_write


class WorkbookInspector:
    def __init__(self, path: str, read_only: bool = False):
        self.path = str(path)
        self.wb = load_workbook(self.path, data_only=False, read_only=read_only)

    # ---------- structural fingerprint (guards "workbook changed after preview") ----------
    def fingerprint(self) -> str:
        m = hashlib.sha256()
        for ws in self.wb.worksheets:
            m.update(ws.title.encode())
            m.update(str(ws.max_row).encode())
            m.update(str(ws.max_column).encode())
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 50),
                                    max_col=min(ws.max_column, 30)):
                for c in row:
                    if c.value is not None:
                        m.update(str(c.coordinate).encode())
                        m.update(str(c.value)[:64].encode())
        return m.hexdigest()[:32]

    # ---------- sheets, headers, dtypes ----------
    def sheet_names(self) -> list[str]:
        return self.wb.sheetnames

    def header_row_of(self, sheet: str) -> int:
        """Heuristic: first row with >=2 non-empty adjacent string cells."""
        ws = self.wb[sheet]
        for r in range(1, min(ws.max_row, 10) + 1):
            vals = [ws.cell(row=r, column=c).value for c in range(1, min(ws.max_column, 12) + 1)]
            strings = [v for v in vals if isinstance(v, str) and v.strip()]
            if len(strings) >= 2:
                return r
        return 1

    def columns_of(self, sheet: str) -> list[dict]:
        header_row = self.header_row_of(sheet)
        ws = self.wb[sheet]
        headers = []
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=header_row, column=c).value
            if v is None or (isinstance(v, str) and not v.strip()):
                continue
            headers.append({"col_index": c, "col_letter": get_column_letter(c),
                            "header": str(v).strip()})
        return headers

    def column_dtypes(self, sheet: str) -> dict[str, str]:
        """Infer per-column dtype from the first 100 data rows."""
        ws = self.wb[sheet]
        hr = self.header_row_of(sheet)
        types: dict[str, list[str]] = {}
        for row in ws.iter_rows(min_row=hr + 1, max_row=min(ws.max_row, hr + 100)):
            for c in row:
                if c.value is None:
                    continue
                h = ws.cell(row=hr, column=c.column).value
                if h is None:
                    continue
                t = type(c.value).__name__
                types.setdefault(str(h).strip(), []).append(t)
        out = {}
        for h, lst in types.items():
            out[h] = max(set(lst), key=lst.count)
        return out

    def data_range_of(self, sheet: str) -> dict:
        ws = self.wb[sheet]
        hr = self.header_row_of(sheet)
        return {"header_row": hr, "first_data_row": hr + 1, "max_row": ws.max_row,
                "max_column": ws.max_column}

    def record_count(self, sheet: str) -> int:
        ws = self.wb[sheet]
        hr = self.header_row_of(sheet)
        n = 0
        for r in range(hr + 1, ws.max_row + 1):
            if any(ws.cell(row=r, column=c).value is not None for c in range(1, ws.max_column + 1)):
                n += 1
        return n

    # ---------- records ----------
    def records(self, sheet: str, limit: int = 5000) -> list[dict]:
        ws = self.wb[sheet]
        hr = self.header_row_of(sheet)
        cols = self.columns_of(sheet)
        out = []
        for r in range(hr + 1, ws.max_row + 1):
            row_has = any(ws.cell(row=r, column=c).value is not None for c in range(1, ws.max_column + 1))
            if not row_has:
                continue
            rec = {}
            for col in cols:
                v = ws.cell(row=r, column=col["col_index"]).value
                rec[col["header"]] = v
            rec["__row__"] = r
            out.append(rec)
            if len(out) >= limit:
                break
        return out

    def find_by_column_value(self, sheet: str, column_header: str, value) -> list[dict]:
        recs = self.records(sheet)
        return [r for r in recs if str(r.get(column_header, "")).strip().lower() == str(value).strip().lower()]

    # ---------- formulas & tables ----------
    def formulas_in(self, sheet: str) -> list[str]:
        ws = self.wb[sheet]
        out = []
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    out.append(f"{c.coordinate}: {c.value[:80]}")
        return out[:200]

    def tables_in(self, sheet: str) -> list[str]:
        ws = self.wb[sheet]
        try:
            return list(getattr(ws, "tables", {}).keys())
        except Exception:
            return []

    def named_ranges(self) -> list[str]:
        try:
            return list(self.wb.defined_names.keys())
        except Exception:
            return []

    def inspect_summary(self) -> dict:
        out = {"file": self.path, "sheets": []}
        for name in self.sheet_names():
            try:
                cols = self.columns_of(name)
                out["sheets"].append({
                    "name": name,
                    "columns": [c["header"] for c in cols],
                    "column_dtypes": self.column_dtypes(name),
                    "record_count": self.record_count(name),
                    "data_range": self.data_range_of(name),
                    "tables": self.tables_in(name),
                    "formula_count": len(self.formulas_in(name)),
                })
            except Exception as e:
                out["sheets"].append({"name": name, "error": str(e)})
        out["named_ranges"] = self.named_ranges()
        out["fingerprint"] = self.fingerprint()
        return out

    # ---------- candidate identifiers / relationships ----------
    ID_HEADER_RE = re.compile(r"(id|no|number|code|key)", re.I)

    def identifier_columns(self, sheet: str) -> list[str]:
        return [c["header"] for c in self.columns_of(sheet) if self.ID_HEADER_RE.search(c["header"])]

    def relationship_hints(self) -> list[dict]:
        """Sheets whose identifier column names appear in other sheets' headers."""
        sheets = self.sheet_names()
        ids = {s: self.identifier_columns(s) for s in sheets}
        hints = []
        for s in sheets:
            for idc in ids[s]:
                stem = re.sub(r"[^a-z0-9]", "", idc.lower())
                for other in sheets:
                    if other == s:
                        continue
                    for col in self.columns_of(other):
                        other_stem = re.sub(r"[^a-z0-9]", "", col["header"].lower())
                        if stem and (stem in other_stem or other_stem in stem) and stem != other_stem:
                            hints.append({"from_sheet": s, "id_column": idc,
                                          "to_sheet": other, "column": col["header"]})
        return hints[:20]

    def close(self):
        try:
            self.wb.close()
        except Exception:
            pass
