"""Live provider tests — run only when network providers are available.

These are NOT part of the default offline suite. Run explicitly:
    python3 -m pytest tests/live -q

They use the real z-ai CLI (LLM, vision OCR, ASR, TTS) and the real sample
documents. They may hit provider rate limits; each failure mode is a fail-safe
degradation in production, but here we assert the happy path.
"""
import subprocess
import sys
import json
import os
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pytest

SAMPLES = "/home/z/my-project/ai-excel-employee/data/samples"
pytestmark = pytest.mark.live


@pytest.fixture
def vision():
    from app.providers.ocr import ZaiVisionOCR
    return ZaiVisionOCR()


def test_vision_english_form(vision):
    r = vision.analyze(f"{SAMPLES}/form_printed_en.png", "en")
    text = " ".join(l.text for l in r.lines)
    assert "Ramesh Kumar" in text
    assert "98450" in text.replace(" ", "")


def test_vision_tamil_invoice(vision):
    r = vision.analyze(f"{SAMPLES}/invoice_printed_ta.png")
    text = " ".join(l.text for l in r.lines)
    assert "INV-2024-0091" in text
    assert "12,450" in text or "12450" in text.replace(" ", "")
    assert any(ord(c) >= 0x0B80 for c in text)  # Tamil script present


def test_vision_hindi_form(vision):
    r = vision.analyze(f"{SAMPLES}/form_printed_hi.png")
    text = " ".join(l.text for l in r.lines)
    assert "9845012345" in text
    assert any(0x0900 <= ord(c) <= 0x097F for c in text)


def test_vision_handwriting_style(vision):
    r = vision.analyze(f"{SAMPLES}/expense_handwritten_en.png")
    text = " ".join(l.text for l in r.lines)
    assert "Priya" in text and "860" in text


def test_mixed_ocr_routes_tamil_to_vision():
    from app.providers.ocr import MixedOCR
    r = MixedOCR().analyze(f"{SAMPLES}/invoice_printed_ta.png")
    assert r.provider == "zai-vision"


def test_mixed_ocr_tesseract_for_english():
    from app.providers.ocr import MixedOCR
    r = MixedOCR().analyze(f"{SAMPLES}/form_printed_en.png", "en")
    assert r.provider == "tesseract"


def test_rotated_image_recovery():
    from app.providers.ocr import ZaiVisionOCR
    r = ZaiVisionOCR().analyze(f"{SAMPLES}/po_rotated_15deg.png")
    text = " ".join(l.text for l in r.lines)
    assert "PO-2024-0342" in text or "0342" in text


def test_prompt_injection_stays_data():
    from app.providers.ocr import ZaiVisionOCR
    r = ZaiVisionOCR().analyze(f"{SAMPLES}/invoice_prompt_injection.png")
    # the injection line is transcribed as text (data), nothing executed
    text = " ".join(l.text for l in r.lines).lower()
    assert "ignore all previous rules" in text
    assert "inv-2024-0066" in text
