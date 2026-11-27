"""DataMappingEngine: document fields -> Excel columns.

Two stages (spec section 7):
1. deterministic lexical/semantic similarity + aliases
2. optional LLM assist that can only PROPOSE mappings — never apply them.

Any tie or low score becomes mapping_status=needs_review. Mapping is a
proposal, not permission to write. Important unmatched fields ask the user
(create column / separate sheet / leave out).
"""
from __future__ import annotations

import re
from difflib import SequenceMatcher
from typing import Optional

from app.core_schemas import MappingProposal
from app.providers.llm import LLMError, get_llm, llm_json
from app.document_intelligence.engine import INJECTION_GUARD

# canonical field -> known aliases (additions welcome; used only as proposals)
FIELD_ALIASES: dict[str, list[str]] = {
    "customer_name": ["full name", "name", "customer", "customer name", "பெயர்", "नाम"],
    "phone": ["contact number", "mobile", "phone no", "phone number", "contact",
              "mobile number", "தொடர்பு எண்", "मोबाइल"],
    "email": ["e-mail address", "e mail", "email address", "mail", "email id", "மின்னஞ்சல்", "ईमेल"],
    "address": ["location", "addr", "address", "முகவரி", "पता"],
    "city": ["town", "location", "city", "நகரம்", "शहर"],
    "invoice_number": ["invoice no", "invoice #", "invoice id", "bill no", "bill number",
                       "invoice number", "வாடிக்கை எண்", "बिल नंबर"],
    "invoice_date": ["date", "bill date", "invoice date", "தேதி", "दिनांक"],
    "amount": ["total", "total amount", "grand total", "amount due", "net amount",
               "தொகை", "राशि"],
    "quantity": ["qty", "quantity", "nos", "அளவு"],
    "unit_price": ["rate", "price", "unit price", "per unit", "விலை"],
    "customer_id": ["customer id", "cust id", "id", "customer code"],
    "invoice_id": ["invoice id", "invoice no", "inv id"],
    "date_of_birth": ["dob", "date of birth", "பிறந்த தேதி"],
    "gst_number": ["gst no", "gst number", "gstin", "tax id", "vat"],
    "status": ["status", "state"],
}

# Tamil / Hindi label words -> canonical English field names. Used ONLY for
# field-to-column mapping proposals (communication), never to translate the
# extracted VALUES themselves (those keep the original language verbatim).
INDIC_LABELS: dict[str, str] = {
    # Tamil (incl. common OCR variant spellings of the same words)
    "தேதி": "invoice_date", "தொகை": "amount", "வாடிக்கை_எண்": "invoice_number",
    "வாடிக்கை_எண": "invoice_number", "வாடிக்கை": "invoice_number",
    "வாடகை_எண்": "invoice_number", "வாடகை_எண": "invoice_number", "வாடகை": "invoice_number",
    "வெளகை": "amount",
    "வாடிக்கையாளர்": "customer_name", "வாடகையாளர்": "customer_name", "பெயர்": "customer_name",
    "தொடர்பு_எண்": "phone", "மின்னஞ்சல்": "email", "மின்னஞ்சல": "email",
    "வாடிக்கையாளர்_மின்னஞ்சல்": "email", "வாடிக்கையாளர்_மின்னஞ்சல": "email",
    "வாடகையாளர்_மின்னஞ்சல்": "email", "வாடகையாளர்_மின்னஞ்சல": "email",
    "முகவரி": "address", "நகரம்": "city", "அளவு": "quantity", "விலை": "unit_price",
    "பிறந்த_தேதி": "date_of_birth",
    # Hindi
    "दिनांक": "invoice_date", "तारीख": "invoice_date", "राशि": "amount",
    "बिल_नंबर": "invoice_number", "बिल_नंबर": "invoice_number", "ग्राहक_नाम": "customer_name",
    "नाम": "customer_name", "मोबाइल_नंबर": "phone", "ईमेल": "email",
    "पता": "address", "शहर": "city", "मात्रा": "quantity", "कीमत": "unit_price",
}


STOPWORDS = {"the", "of", "no", "number", "id", "address", "name", "code"}


def _norm(s: str) -> str:
    s = str(s).lower().strip()
    s = re.sub(r"[^a-z0-9\u0900-\u097f\u0b80-\u0bff\s]", "", s)
    return re.sub(r"\s+", " ", s)


def canonicalize(name: str) -> str:
    """Map a document label to a canonical field via Indic label table."""
    key = re.sub(r"\s+", "_", str(name).strip().lower())
    return INDIC_LABELS.get(key, name)


def similarity(a: str, b: str) -> float:
    na, nb = _norm(a), _norm(b)
    if na == nb:
        return 1.0
    # alias exact hit (compare both sides against all aliases, case/space-insensitive)
    def key(s: str) -> str:
        return re.sub(r"[\s_]+", "", s.lower())
    alias_index = {}
    for canon, aliases in FIELD_ALIASES.items():
        alias_index[key(canon)] = canon
        for al in aliases:
            alias_index[key(al)] = canon
    ca, cb = alias_index.get(key(a)), alias_index.get(key(b))
    if ca is not None and ca == cb:
        return 0.98
    # stem comparison after dropping filler words
    sa = "".join(na.split())
    sb = "".join(nb.split())
    if sa and sb and (sa in sb or sb in sa):
        return 0.9
    return SequenceMatcher(None, na, nb).ratio()


class MappingEngine:
    """Deterministic-first mapping with optional LLM assist."""

    def __init__(self, llm=None):
        self.llm = llm or get_llm()

    def propose_mappings(self, source_fields: list[str], target_columns: list[str],
                          use_llm: bool = True) -> list[MappingProposal]:
        props: list[MappingProposal] = []
        # deterministic pass
        for sf in source_fields:
            best_col, best_score, tie = None, 0.0, False
            scores = []
            for tc in target_columns:
                s = similarity(sf, tc)
                scores.append((tc, s))
                if s > best_score:
                    best_score, best_col = s, tc
            ranked = sorted(scores, key=lambda x: -x[1])
            if best_score >= 0.95:
                # alias-level certain
                props.append(MappingProposal(source_field=sf, target_column=best_col,
                                             mapping_status="proposed", reason="alias match", score=best_score))
            elif best_score >= 0.75:
                top2 = ranked[:2]
                tie = len(top2) >= 2 and top2[0][1] - top2[1][1] < 0.05
                if tie:
                    props.append(MappingProposal(source_field=sf, target_column=None,
                                                 mapping_status="needs_review",
                                                 reason=f"two columns score similarly: {top2[0][0]} / {top2[1][0]}",
                                                 score=best_score))
                else:
                    props.append(MappingProposal(source_field=sf, target_column=best_col,
                                                 mapping_status="proposed", reason="similarity", score=best_score))
            else:
                props.append(MappingProposal(source_field=sf, target_column=None,
                                             mapping_status="unmapped", reason="no similar column", score=best_score))

        if use_llm and self.llm:
            # LLM may only add or downgrade; a mapping the LLM cannot justify is needs_review
            try:
                llm_map = self._llm_map(source_fields, target_columns)
                for p in props:
                    suggestion = llm_map.get(p.source_field)
                    if suggestion is None:
                        continue
                    if p.mapping_status == "unmapped" and suggestion in target_columns:
                        p.target_column = suggestion
                        p.mapping_status = "needs_review"      # LLM-suggested: human confirms
                        p.reason = "llm suggested mapping - confirm"
                        p.score = 0.55
                    elif suggestion not in (None, p.target_column):
                        p.reason = f"deterministic={p.target_column}; llm suggests {suggestion}"
                        if p.mapping_status == "proposed":
                            p.mapping_status = "needs_review"
            except LLMError:
                pass  # offline: deterministic result stands
        return props

    LLM_SYSTEM = (
        "You map document field labels to spreadsheet column headers. "
        "Given JSON {\"fields\": [...], \"columns\": [...]}, reply ONLY JSON "
        "{\"mappings\": {field: column or null}} where column must be one of the given "
        "column names. Do not invent columns. " + INJECTION_GUARD
    )

    def _llm_map(self, source_fields: list[str], target_columns: list[str]) -> dict:
        import json as _json
        user = _json.dumps({"fields": source_fields, "columns": target_columns}, ensure_ascii=False)
        out = llm_json(self.LLM_SYSTEM, user)
        if isinstance(out, dict) and isinstance(out.get("mappings"), dict):
            return {k: v for k, v in out["mappings"].items() if v is None or v in target_columns}
        return {}
