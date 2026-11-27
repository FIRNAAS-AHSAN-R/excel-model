# Language & Script Capability Matrix

Only capability combinations **verified with real sample documents in this environment** are marked supported. Swapping a provider requires re-running the probes below and updating this file.

Verified: 2026-11-24

| Script / content | tesseract 5 (eng+osd only) | z-ai vision (glm multimodal) |
|---|---|---|
| Printed Latin (English) | ✅ verified | ✅ verified |
| Handwriting-style Latin | ❌ not supported by eng data | 🟡 partial — verified on LXGW WenKai-style samples; not measured on real free-form handwriting at scale |
| Printed Tamil | ❌ eng-only tessdata (reads Latin fragments only — content silently dropped; do NOT use) | ✅ verified |
| Printed Hindi (Devanagari) | ❌ same as above | ✅ verified |
| Handwritten Tamil / Hindi | ❌ | ❓ unverified — route to human review |
| Mixed Tamil+Latin documents | ❌ | ✅ verified (வாடகை / INVOICE read together) |

## OCR routing rule (app/providers/ocr.py: MixedOCR)

- Caller asserts Latin (`en`, `tanglish`) → tesseract first (fast, offline, deterministic), vision fallback on poor yield.
- Unknown or non-Latin → vision model first (verified multilingual); tesseract only as last resort when vision fails.
- Rationale: tesseract's Latin fragments of a Tamil document (e.g. only "INVOICE" and "INV-2024-0091" out of a fully Tamil invoice) pass naive length checks while silently dropping the actual content. The router prevents exactly this failure mode, which would violate the zero-unsupported-data rule.

## Observed transcription variance (vision OCR)

The same Tamil word can come back in variant spellings run-to-run (தொகை "amount" also read as வெளகை; வாடிக்கை "invoice" also வாடகை). The mapping layer carries variant alias tables (`INDIC_LABELS` in app/mapping/engine.py); unrecognised Indic labels become `needs_review` rather than guesses.

## Speech (ASR)

- English TTS→ASR round trip: ✅ verified.
- Tanglish audio (synthetic via TTS): transcribed with code-switching preserved; transcript kept verbatim, interpretation runs separately.
- Real multilingual/coded-switched human speech: ❓ not measured here — depends on the upstream provider. All ASR output is treated as an instruction candidate only; writes still require explicit approval, and ambiguous transcripts surface a clarification in the user's language.

## How to re-verify when swapping providers

1. Add real sample documents for the language you claim.
2. Run the probe (`scripts/probe_scripts/probe_vision_langs.py` pattern) and the live tests under `tests/live/`.
3. Record field-level accuracy (extracted vs ground truth) — not just "the model accepted the image".
4. Update `app/providers/language_matrix.py` and this file. Never flip a flag without measured evidence.
