"""Language & script capability matrix.

Honesty over advertising: only capability combos VERIFIED in this environment
are marked supported. Providers can be swapped; re-verify when swapping.

Verified on 2026-11-24 (probe transcripts in tests/live):
  - z-ai vision (glm multimodal): printed Tamil, printed Hindi,
    handwriting-style Latin (LXGW WenKai font samples), printed English.
  - tesseract 5 (tessdata eng+osd ONLY): printed English. Tamil/Hindi NOT
    available locally — non-Latin scripts route to the vision provider.
  - z-ai ASR: English TTS->ASR round trip verified; multilingual speech and
    code-switching depend on the upstream service, NOT separately verified
    here. Route real-world audio through the review UI regardless.

When adding a language: add real sample documents, run the live probe, record
the result here and in docs/LANGUAGE_MATRIX.md. Do not just flip a flag.
"""

# script -> {provider: "verified" | "unverified" | "unsupported"}
LANGUAGE_CAPABILITY: dict[str, dict[str, str]] = {
    "latin-printed-en": {"tesseract": "verified", "zai-vision": "verified"},
    "latin-handwritten": {"tesseract": "unverified", "zai-vision": "partial-verified"},
    "tamil-printed": {"tesseract": "unsupported", "zai-vision": "verified"},
    "tamil-handwritten": {"tesseract": "unsupported", "zai-vision": "unverified"},
    "hindi-printed": {"tesseract": "unsupported", "zai-vision": "verified"},
    "hindi-handwritten": {"tesseract": "unsupported", "zai-vision": "unverified"},
}

# internal language tag -> preferred OCR provider
PREFERRED_OCR = {
    "en": "tesseract-first",
    "tanglish": "tesseract-first",     # Tamil in Latin script is Latin text
    "ta": "zai-vision",
    "hi": "zai-vision",
    "hi-en": "zai-vision",
}


def route_for_script(script_tag: str) -> str:
    return PREFERRED_OCR.get(script_tag, "zai-vision")
