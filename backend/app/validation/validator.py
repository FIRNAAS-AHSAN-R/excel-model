"""Deterministic field validation + normalization (pipeline steps 9 & spec 2).

Every normalization keeps the original raw text; the FieldValue switches to
NORMALIZED with `normalizer` recording the deterministic rule applied.
Nothing here invents data: UNPARSEABLE date/currency stays EXTRACTED-unverified
or becomes AMBIGUOUS / UNREADABLE for human review.
"""
from __future__ import annotations

import re
from datetime import datetime
from typing import Optional

from app.core_schemas import FieldStatus, FieldValue, SourceEvidence

UNREADABLE_TOKEN = "<UNREADABLE>"


class Validator:
    # ---- type coercion helpers (never guess; return None on failure) ----
    @staticmethod
    def try_number(text: str) -> Optional[float]:
        t = str(text)
        for tok in ("₹", "Rs.", "Rs", "INR", "Re.", "inr", "ரூ.", "ரூ", "रु.", "रु", "Rs."):
            t = t.replace(tok, " ")
        t = t.replace(",", "").strip()
        m = re.fullmatch(r"-?\d+(?:\.\d+)?", t)
        if m:
            return float(t)
        return None

    @staticmethod
    def try_date(text: str) -> Optional[datetime]:
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d %b %Y", "%d %B %Y",
                    "%m/%d/%Y", "%Y/%m/%d", "%d.%m.%Y", "%d-%b-%Y"):
            try:
                return datetime.strptime(str(text).strip(), fmt)
            except ValueError:
                continue
        return None

    ISO_FMTS = ("%Y-%m-%d",)

    def validate_and_normalize(self, fv: FieldValue) -> FieldValue:
        """Deterministic validation for well-known field kinds."""
        raw = (fv.raw_text or "").strip()
        name = fv.name

        if raw == UNREADABLE_TOKEN or UNREADABLE_TOKEN in raw:
            fv.status = FieldStatus.UNREADABLE
            fv.note = "OCR marked this text unreadable"
            fv.value = None
            return fv

        if not raw:
            fv.status = FieldStatus.MISSING
            fv.value = None
            return fv

        # amounts: keep digits, mark unparseable as AMBIGUOUS for review
        if name in ("amount", "unit_price", "total", "balance", "price"):
            n = self.try_number(raw)
            if n is not None:
                fv.value = n
                if str(n) != raw:
                    fv.status = FieldStatus.NORMALIZED
                    fv.normalizer = "strip_currency_and_thousands_sep"
                else:
                    fv.status = FieldStatus.EXTRACTED
                return fv
            fv.status = FieldStatus.AMBIGUOUS
            fv.note = f"could not parse amount from '{raw}'"
            fv.value = None
            return fv

        if "date" in name or name in ("invoice_date", "dob"):
            d = self.try_date(raw)
            if d is not None:
                iso = d.strftime("%Y-%m-%d")
                fv.value = iso
                if iso != raw:
                    fv.status = FieldStatus.NORMALIZED
                    fv.normalizer = "iso_date"
                else:
                    fv.status = FieldStatus.EXTRACTED
                return fv
            fv.status = FieldStatus.AMBIGUOUS
            fv.note = f"unrecognised date format '{raw}'"
            fv.value = None
            return fv

        # phone: digits only normalized, keep original
        if "phone" in name or "mobile" in name or "contact" in name:
            digits = re.sub(r"\D", "", raw)
            if 7 <= len(digits) <= 15:
                fv.value = digits
                if digits != raw:
                    fv.status = FieldStatus.NORMALIZED
                    fv.normalizer = "digits_only"
                else:
                    fv.status = FieldStatus.EXTRACTED
                return fv
            fv.status = FieldStatus.AMBIGUOUS
            fv.note = f"phone has {len(digits)} digits"
            fv.value = None
            return fv

        if "email" in name:
            e = raw.strip().lower()
            if re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", e):
                fv.value = e
                if e != raw:
                    fv.status = FieldStatus.NORMALIZED
                    fv.normalizer = "lowercase_trim"
                else:
                    fv.status = FieldStatus.EXTRACTED
                return fv
            fv.status = FieldStatus.AMBIGUOUS
            fv.note = f"not a valid email: '{raw}'"
            fv.value = None
            return fv

        # identifiers & names: trim whitespace only (never "fix" spelling)
        v = re.sub(r"\s+", " ", raw)
        fv.value = v
        fv.status = FieldStatus.EXTRACTED if v == raw else FieldStatus.NORMALIZED
        if fv.status == FieldStatus.NORMALIZED:
            fv.normalizer = "collapse_whitespace"
        return fv

    # quantity / stock are numeric too
    FIELD_NUMBERS = {"quantity", "qty", "stock", "count", "rate"}

    def validate_quantity(self, fv: FieldValue) -> FieldValue:
        raw = (fv.raw_text or "").strip()
        if not raw:
            fv.status = FieldStatus.MISSING
            return fv
        if UNREADABLE_TOKEN in raw:
            fv.status = FieldStatus.UNREADABLE
            return fv
        n = self.try_number(raw)
        if n is None:
            fv.status = FieldStatus.AMBIGUOUS
            fv.note = f"could not parse quantity '{raw}'"
            fv.value = None
            return fv
        fv.value = n
        fv.status = FieldStatus.EXTRACTED
        return fv
