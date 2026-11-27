"""LLMProvider abstraction + Z-AI implementation + deterministic offline fallback.

Never trust the model blindly: every response is parsed defensively and any
model output that cannot be validated falls back to a safe mode (noop / rule
based). The model proposes; the application decides.
"""
from __future__ import annotations

import json
import re
import subprocess
from typing import Any, Optional

from app.config import settings


class LLMError(Exception):
    pass


class LLMProvider:
    """Complete prompt -> assistant text."""
    name = "base"

    def complete(self, system: str, user: str, temperature: float = 0.0) -> str:
        raise NotImplementedError


class ZaiLLM(LLMProvider):
    name = "zai"

    def complete(self, system: str, user: str, temperature: float = 0.0) -> str:
        # temperature is not exposed by the CLI; deterministic prompts compensate.
        out = f"/tmp/aiee_llm_{abs(hash(user)) % 10**8}.json"
        args = ["-p", user, "-s", system, "-o", out]
        try:
            proc = subprocess.run(["z-ai", *args], capture_output=True, text=True, timeout=120)
        except FileNotFoundError:
            # z-ai CLI not installed: surface as provider error so callers
            # fall back to the deterministic interpreter (no guessing, no crash)
            raise LLMError("z-ai CLI not found on PATH; LLM unavailable — using deterministic fallback")
        except subprocess.TimeoutExpired:
            raise LLMError("z-ai chat timed out after 120s")
        if proc.returncode != 0:
            raise LLMError(f"z-ai chat failed rc={proc.returncode}: {proc.stderr[:300]}")
        try:
            data = json.load(open(out))
            return data["choices"][0]["message"]["content"]
        except Exception as e:
            raise LLMError(f"z-ai chat parse error: {e}")


class NoopLLM(LLMProvider):
    """Offline fallback: never called for real work; logs intent only."""
    name = "noop"

    def complete(self, system: str, user: str, temperature: float = 0.0) -> str:
        raise LLMError("LLM disabled (noop provider)")


def get_llm() -> LLMProvider:
    if settings.LLM_PROVIDER == "zai":
        return ZaiLLM()
    return NoopLLM()


_JSON_RE = re.compile(r"```(?:json)?\s*(.*?)```", re.S)


def parse_json_block(text: str) -> Any:
    """Extract first JSON object/array from model output (handles ```json fences)."""
    m = _JSON_RE.search(text)
    if m:
        text = m.group(1).strip()
    else:
        text = text.strip()
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        # try to locate the first {...} or [...]
        for pat, kind in ((r"\{.*\}", "obj"), (r"\[.*\]", "arr")):
            m = re.search(pat, text, re.S)
            if m:
                try:
                    return json.loads(m.group(0))
                except json.JSONDecodeError:
                    continue
        raise LLMError("model returned non-JSON output")


def llm_json(system: str, user: str, llm: Optional[LLMProvider] = None) -> Any:
    """complete + parse + validate as JSON."""
    raw = (llm or get_llm()).complete(system, user)
    return parse_json_block(raw)
