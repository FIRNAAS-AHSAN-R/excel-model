"""Application configuration loaded from backend/.env (falls back to defaults)."""
import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent  # backend/

# Load .env if present (no extra dependency required)
_env_file = BASE_DIR / ".env"
if _env_file.exists():
    for _line in _env_file.read_text().splitlines():
        _line = _line.strip()
        if _line and not _line.startswith("#") and "=" in _line:
            _k, _v = _line.split("=", 1)
            _v = _v.split("#", 1)[0].strip()   # drop inline comments
            os.environ.setdefault(_k.strip(), _v)


def _env(key: str, default: str) -> str:
    return os.environ.get(key, default).strip()


def _bool(key: str, default: bool) -> bool:
    return _env(key, str(default)).lower() in ("1", "true", "yes")


class Settings:
    DATABASE_PATH = (BASE_DIR / _env("DATABASE_PATH", "data/app.sqlite3")).resolve()
    UPLOAD_DIR = (BASE_DIR / _env("UPLOAD_DIR", "data/uploads")).resolve()
    WORKBOOK_DIR = (BASE_DIR / _env("WORKBOOK_DIR", "data/workbooks")).resolve()
    BACKUP_DIR = (BASE_DIR / _env("BACKUP_DIR", "data/backups")).resolve()

    LLM_PROVIDER = _env("LLM_PROVIDER", "zai")
    OCR_PROVIDER = _env("OCR_PROVIDER", "mixed")
    ASR_PROVIDER = _env("ASR_PROVIDER", "zai")
    TTS_PROVIDER = _env("TTS_PROVIDER", "zai")
    ZAI_EXTRA_ARGS = _env("ZAI_EXTRA_ARGS", "")

    ASR_VOCAB_HINTS = [h.strip() for h in _env("ASR_VOCAB_HINTS", "").split(",") if h.strip()]

    MAX_PREVIEW_ITEMS = int(_env("MAX_PREVIEW_ITEMS", "500"))
    FORMULA_INJECTION_GUARD = _bool("FORMULA_INJECTION_GUARD", True)
    VERIFY_WRITES = _bool("VERIFY_WRITES", True)
    BACKUP_BEFORE_WRITE = _bool("BACKUP_BEFORE_WRITE", True)
    MAX_WRITE_RETRIES = int(_env("MAX_WRITE_RETRIES", "0"))

    API_HOST = _env("API_HOST", "0.0.0.0")
    API_PORT = int(_env("API_PORT", "8100"))

    SUPPORTED_LANGUAGES = [x.strip() for x in _env("SUPPORTED_LANGUAGES", "en,ta,hi,hi-en,tanglish").split(",") if x.strip()]

    # Session-scoped demo auth: single tenant. Real deployments replace with SSO.
    API_KEY = os.environ.get("AIEE_API_KEY", "")


settings = Settings()

for _d in (settings.UPLOAD_DIR, settings.WORKBOOK_DIR, settings.BACKUP_DIR, settings.DATABASE_PATH.parent):
    _d.mkdir(parents=True, exist_ok=True)
