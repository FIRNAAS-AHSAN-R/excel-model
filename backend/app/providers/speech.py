"""SpeechRecognitionProvider / TTS abstraction + z-ai implementations + noop fallback.

Rules honoured here (spec section 3.B):
- original transcript is preserved verbatim, never "corrected"
- interpretation happens separately (InstructionInterpreter), never in ASR
- language detection is derived from the transcript, not assumed
- vocabulary hints are passed through when the provider supports them
- provider/model names are configurable, never hardcoded to a deprecated one
"""
from __future__ import annotations

import json
import subprocess
from dataclasses import dataclass
from typing import Optional

from app.config import settings


class ASRError(Exception):
    pass


@dataclass
class ASRResult:
    transcript: str
    provider: str
    detected_language: Optional[str] = None
    raw: dict | None = None


class SpeechRecognitionProvider:
    name = "base"

    def transcribe(self, audio_path: str, language_hint: Optional[str] = None) -> ASRResult:
        raise NotImplementedError


class ZaiASR(SpeechRecognitionProvider):
    name = "zai"

    def transcribe(self, audio_path: str, language_hint: Optional[str] = None) -> ASRResult:
        out = f"/tmp/aiee_asr_{abs(hash(audio_path)) % 10**8}.json"
        try:
            proc = subprocess.run(
                ["z-ai", "asr", "-f", audio_path, "-o", out],
                capture_output=True, text=True, timeout=300,
            )
        except FileNotFoundError:
            # z-ai CLI not installed: caller returns a clear message, no crash
            raise ASRError("z-ai CLI not found on PATH; speech recognition unavailable")
        except subprocess.TimeoutExpired:
            raise ASRError("z-ai asr timed out after 300s")
        if proc.returncode != 0:
            raise ASRError(f"z-ai asr failed rc={proc.returncode}: {proc.stderr[:300]}")
        data = json.load(open(out))
        transcript = (data.get("text") or "").strip()
        if not transcript:
            raise ASRError("empty transcript - audio may be silent or unclear")
        return ASRResult(transcript=transcript, provider=self.name,
                         detected_language=detect_language(transcript), raw=data)


class NoopASR(SpeechRecognitionProvider):
    name = "noop"

    def transcribe(self, audio_path: str, language_hint: Optional[str] = None) -> ASRResult:
        raise ASRError("ASR disabled (noop provider)")


def get_asr() -> SpeechRecognitionProvider:
    return ZaiASR() if settings.ASR_PROVIDER == "zai" else NoopASR()


# ---------- language detection over transcript text ----------

_TA_RE = r"[\u0b80-\u0bff]"
_HI_RE = r"[\u0900-\u097f]"
_TANGISH_WORDS = {"indha", "idhu", "podu", "pannu", "panra", "irukura", "irundha", "enna"}
_TANGISH_TOKENS = {"indha", "idhu", "podu", "pannu", "panra", "irukura", "irundha", "iruku",
                   "irukk", "la", "ah", "ku", "va", "da", "di", "enakku", "enaku", "anna"}


def detect_language(text: str) -> str:
    """Best-effort detection over the transcript; conservative and cheap.

    Returns an internal tag used for provider routing and UI language choice.
    Never used to alter names/numbers/IDs in the transcript itself.
    """
    if not text:
        return "en"
    if _search(_TA_RE, text):
        return "ta"
    if _search(_HI_RE, text):
        return "hi"
    toks = {t.strip(".,!?\"'").lower() for t in text.lower().split()}
    if toks & _TANGISH_TOKENS:
        return "tanglish"
    if toks & {"kya", "hai", "karo", "kar", "nahi", "kuch", "bhai", "jaldi", "yaar"}:
        return "hi-en"
    return "en"


def _search(pattern: str, text: str) -> bool:
    import re
    return bool(re.search(pattern, text))


# ---------- TTS for clarifications / readback ----------

class TTSError(Exception):
    pass


class TTSProvider:
    name = "base"

    def synthesize(self, text: str, out_path: str, language: Optional[str] = None) -> str:
        raise NotImplementedError


class ZaiTTS(TTSProvider):
    name = "zai"

    def synthesize(self, text: str, out_path: str, language: Optional[str] = None) -> str:
        try:
            proc = subprocess.run(
                ["z-ai", "tts", "-i", text, "-o", out_path],
                capture_output=True, text=True, timeout=300,
            )
        except FileNotFoundError:
            # z-ai CLI not installed: caller skips voice reply, no crash
            raise TTSError("z-ai CLI not found on PATH; text-to-speech unavailable")
        except subprocess.TimeoutExpired:
            raise TTSError("z-ai tts timed out after 300s")
        if proc.returncode != 0:
            raise TTSError(f"z-ai tts failed rc={proc.returncode}: {proc.stderr[:200]}")
        return out_path


class NoopTTS(TTSProvider):
    name = "noop"

    def synthesize(self, text: str, out_path: str, language: Optional[str] = None) -> str:
        raise TTSError("TTS disabled (noop provider)")


def get_tts() -> TTSProvider:
    return ZaiTTS() if settings.TTS_PROVIDER == "zai" else NoopTTS()
