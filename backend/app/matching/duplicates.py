"""Duplicate detection & record matching (spec section 8, step 10).

Conservative by design:
- exact identifier matches are confident
- name matches are NEVER auto-linked: they come back as "similar_name" for
  the user to pick the right customer (or supply a unique identifier).
"""
from __future__ import annotations

import re
from difflib import SequenceMatcher

from app.core_schemas import FieldValue


def _norm(s: str) -> str:
    return re.sub(r"\s+", " ", str(s or "").strip().lower())


def _digits(s: str) -> str:
    return re.sub(r"\D", "", str(s or ""))


class DuplicateDetector:
    def find_matches(self, records: list[dict], fields: list[FieldValue],
                     identifier_headers: list[str]) -> list[dict]:
        """Return candidate duplicate references for the given field set."""
        matches: list[dict] = []
        fvm = {f.name: f for f in fields}

        # 1) identifier-based exact match
        for hdr in identifier_headers:
            fv = None
            for f in fields:
                if f.value is not None and (f.name in hdr.lower() or hdr.lower() in f.name):
                    fv = f
                    break
            if fv is None or fv.value is None:
                continue
            for rec in records:
                if _norm(rec.get(hdr, "")) == _norm(str(fv.value)):
                    matches.append({"kind": "identifier", "column": hdr, "row": rec.get("__row__"),
                                    "value": rec.get(hdr), "confidence": "high"})

        # 2) name similarity — review only, never auto-link
        name_fv = None
        for key in ("customer_name", "full_name", "name", "vendor_name", "employee_name"):
            if fvm.get(key) and fvm[key].value:
                name_fv = fvm[key]
                break
        if name_fv and name_fv.value:
            name_col = None
            for rec_header in (records[0].keys() if records else []):
                hl = rec_header.lower()
                if hl.endswith("_name") or hl in ("name", "customer_name", "full_name"):
                    name_col = rec_header
                    break
            if name_col:
                target = _norm(name_fv.value)
                for rec in records:
                    rv = _norm(rec.get(name_col, ""))
                    if not rv:
                        continue
                    ratio = SequenceMatcher(None, target, rv).ratio()
                    if ratio >= 0.85:
                        matches.append({"kind": "similar_name", "column": name_col,
                                        "row": rec.get("__row__"), "value": rec.get(name_col),
                                        "similarity": round(ratio, 2), "confidence": "needs_user"})
        return matches

    def find_conflicts(self, records: list[dict], fields: list[FieldValue]) -> list[dict]:
        """Disagreements between the document and an existing matched record.

        Called with the user-confirmed target record rows.
        """
        conflicts = []
        for rec in records:
            for f in fields:
                if f.value is None:
                    continue
                # match field -> record key by normalized name
                for k, v in rec.items():
                    if k.startswith("__"):
                        continue
                    fk = _norm(k.replace("_", " "))
                    if fk in (f.name.replace("_", " ")):
                        if isinstance(v, (int, float)) and isinstance(f.value, (int, float)):
                            if abs(v - float(f.value)) > 1e-9:
                                conflicts.append({"field": f.name, "existing": v, "new": f.value,
                                                  "row": rec.get("__row__")})
                        elif str(v).strip() != str(f.value).strip():
                            conflicts.append({"field": f.name, "existing": v, "new": f.value,
                                              "row": rec.get("__row__")})
                        break
        return conflicts
