# INSTALL — AI Excel Employee

Everything you need to get the app running on any machine, and what to install
when you want the full multimodal experience. The app **runs with none of the
optional tools installed** — see "What works without anything installed".

---

## 1. Required (the app itself)

**Python 3.10 or newer** (tested on 3.12). Check with `python3 --version`.

```bash
cd backend
python3 -m venv .venv
source .venv/bin/activate          # Windows: .venv\Scripts\activate
pip install -r requirements.txt
uvicorn app.api.main:app --port 8100
```

Open http://localhost:8100/ — done. (`requirements.txt` is pure Python
packages: fastapi, uvicorn, pydantic, openpyxl, Pillow, pypdf, pytest, httpx.
No compilers, no npm/Node — nothing from the JavaScript ecosystem is needed.)

Optional config: `cp .env.example .env` — defaults work with no keys.

## 2. Optional — the AI engines

The app calls two external command-line tools through its pluggable providers.
Neither is required; each missing one degrades safely (see table below).

### tesseract — offline OCR (printed English)

| OS | Command |
|---|---|
| Ubuntu/Debian | `sudo apt install tesseract-ocr` |
| Fedora | `sudo dnf install tesseract-tools` |
| macOS | `brew install tesseract` |
| Windows | Install the UB-Mannheim build (`tesseract-ocr` on GitHub releases), then add its folder to your PATH |

Verify: `tesseract --version`.

### z-ai CLI — full multimodal (vision OCR, LLM, speech, TTS)

Install per the z-ai CLI instructions for your platform, then verify with
`z-ai --help`. With it installed you get: multilingual OCR (Tamil, Hindi,
handwriting), natural-language instruction understanding (Tanglish works),
voice input, and spoken replies.

## 3. What works with what installed

| Capability | Nothing installed | + tesseract | + z-ai |
|---|---|---|---|
| Web UI, workbook upload, live sheet grid | ✅ | ✅ | ✅ |
| All 10 Excel tools (fill, sort, charts, calculate, what-if, comments…) | ✅ | ✅ | ✅ |
| Deterministic validation / mapping / duplicate detection | ✅ | ✅ | ✅ |
| Offline tests (`pytest tests/`) | ✅ (62 pass) | ✅ | ✅ |
| OCR printed English | ❌ flagged unreadable | ✅ | ✅ |
| OCR Tamil / Hindi / handwriting | ❌ flagged unreadable | ❌ | ✅ |
| Natural-language instructions (LLM) | fallback parser only | fallback parser only | ✅ |
| Voice input / spoken replies | ❌ unavailable | ❌ | ✅ |

**The safety rule:** when an engine is missing, nothing crashes and nothing is
guessed. Documents come back flagged `unreadable`, instructions fall to the
deterministic fallback parser (which asks a clarification question instead of
guessing), and voice features report "unavailable". Missing engines are
reported in the API response warnings — never as a 500.

## 4. Run the tests

```bash
cd backend
python3 -m pytest tests/            # 62 offline tests, ~1 minute, no network
```

## 5. Troubleshooting

- **`uvicorn: command not found`** — the venv isn't activated. Run
  `source .venv/bin/activate` again (you should see `(.venv)` in your prompt).
- **Port already in use** — `uvicorn app.api.main:app --port 8200` and open
  `http://localhost:8200/`.
- **OCR returns "unavailable" warnings** — tesseract/z-ai not on PATH for the
  *shell that started uvicorn*. Restart the server from a shell where
  `tesseract --version` works.
- **`backend/data/` appeared after first run** — normal; that's runtime state
  (SQLite, uploads, backups). Never commit it (already in `.gitignore`).
