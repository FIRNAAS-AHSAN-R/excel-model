# AI Excel Employee

**A multimodal, multilingual AI assistant for Excel data entry that never writes a single cell without human approval.**

Users type, speak, or photograph documents. They can write in imperfect English, Tamil, Hinglish, or Tanglish. The system reads the document (printed, handwritten, multilingual), understands the existing workbook, and proposes precise row additions/updates — every field traceable to its source text on the original document. Nothing reaches the workbook until a human approves it; every write is then verified by read-back and fully audited.

**New:** a live in-app sheet viewer — see and edit the workbook inside the app — plus 10 classic Excel features (fill series, custom lists, sort, copy, charts + PNG export, pictures, calculations, what-if, comments) as clickable tools and natural-language commands, all behind the same preview → approve → verify pipeline.

| | |
|---|---|
| **Type** | FastAPI backend + single-file web UI (+ Office.js Excel add-in) |
| **Language** | Python 3.10+ (backend), vanilla JS/HTML (frontend) |
| **Tests** | 62 offline, deterministic tests (no network needed) |
| **Providers** | Pluggable LLM / OCR / ASR / TTS (z-ai default, tesseract + noop fallbacks) |
| **Demo** | `docs/assets/*.mp4` — recorded from the real running app |

---


## Non-negotiables (implemented, not promised)

| Rule | Where enforced |
|---|---|
| No workbook write without approval bound to the exact proposal | `app/execution/engine.py` (approval token + status check) |
| Preview invalidated if the workbook changed since preview | fingerprint re-check in `execute()` |
| Values re-read after writing and compared against expectations | `_verify()` |
| Partial write failure → automatic rollback from backup, no silent retry | `execute()` rollback path |
| Extracted strings written as literal text, never formulas | `sanitize_for_literal_write` + `_write_cell` |
| Uncertain fields (missing/ambiguous/unreadable/conflict) never enter the write set | `WRITABLE_STATUSES` in `core_schemas.py` |
| Document text is untrusted data, never instructions (prompt injection) | `INJECTION_GUARD` on every doc-carrying prompt; model output parsed as data |
| Names/IDs/amounts are never translated or auto-corrected | only deterministic normalization with original preserved |
| Sheet-tool writes (sort, fill, format, charts…) go through the same approval pipeline | `app/sheet_tools.py` + `app/sheet_tool_router.py` |

Field statuses: `extracted` · `normalized` · `derived` · `missing` · `ambiguous` · `unreadable` · `conflict` · `user_corrected` — only the first three plus user-corrected may be written.

## Architecture

```
excel-ai-agent/
│
├── backend/
│   │
│   ├── app/
│   │   ├── __init__.py
│   │   ├── main.py                     # FastAPI application entry point
│   │   │
│   │   ├── core/                       # Shared application foundations
│   │   │   ├── __init__.py
│   │   │   ├── config.py               # Environment/configuration
│   │   │   ├── schemas.py              # FieldValue, Status, Evidence,
│   │   │   │                           # Operation, OperationBundle
│   │   │   ├── enums.py                # Shared enums and status values
│   │   │   └── exceptions.py           # Application exceptions
│   │   │
│   │   ├── providers/                  # Pluggable AI/service providers
│   │   │   ├── __init__.py
│   │   │   ├── interfaces.py           # Provider contracts / protocols
│   │   │   ├── llm.py                  # Z-AI CLI, NoopLLM
│   │   │   ├── ocr.py                  # TesseractOCR, ZaiVisionOCR,
│   │   │   │                           # MixedOCR
│   │   │   ├── speech.py               # Speech recognition and TTS
│   │   │   └── registry.py             # Provider selection and registration
│   │   │
│   │   ├── capabilities/               # Verified capability definitions
│   │   │   ├── __init__.py
│   │   │   └── language_matrix.py      # Language/script support matrix
│   │   │
│   │   ├── document_intelligence/      # Document understanding pipeline
│   │   │   ├── __init__.py
│   │   │   ├── detector.py             # Input type detection
│   │   │   ├── preprocessing.py        # Image/document preprocessing
│   │   │   ├── pdf_handler.py          # PDF extraction and handling
│   │   │   ├── classifier.py           # Document classification
│   │   │   ├── extractor.py            # Structured data extraction
│   │   │   └── evidence.py             # Source evidence and traceability
│   │   │
│   │   ├── workbook/                   # Excel workbook understanding
│   │   │   ├── __init__.py
│   │   │   ├── inspector.py            # Sheets, columns, dtypes, records
│   │   │   ├── identifiers.py         # Identifier detection
│   │   │   ├── relationships.py        # Relationship hints
│   │   │   └── fingerprint.py          # Workbook fingerprints
│   │   │
│   │   ├── mapping/                    # Intelligent field-to-column mapping
│   │   │   ├── __init__.py
│   │   │   ├── engine.py               # Deterministic mapping engine
│   │   │   ├── aliases.py              # Canonical alias lookup
│   │   │   └── languages/
│   │   │       ├── english.py
│   │   │       ├── tamil.py
│   │   │       └── hindi.py
│   │   │
│   │   ├── validation/                 # Deterministic data validation
│   │   │   ├── __init__.py
│   │   │   ├── validator.py
│   │   │   └── normalizers/
│   │   │       ├── dates.py
│   │   │       ├── amounts.py          # ₹, Rs., ரூ. normalization
│   │   │       ├── phones.py
│   │   │       ├── emails.py
│   │   │       └── text.py
│   │   │
│   │   ├── matching/                   # Duplicate and conflict detection
│   │   │   ├── __init__.py
│   │   │   ├── duplicates.py           # Exact identifier matching
│   │   │   ├── similarity.py           # Similar-name matching
│   │   │   └── conflicts.py            # Conflicting field detection
│   │   │
│   │   ├── execution/                  # Controlled workbook execution
│   │   │   ├── __init__.py
│   │   │   ├── engine.py               # Execution orchestrator
│   │   │   ├── preview.py              # Preview proposed changes
│   │   │   ├── approval.py             # User approval handling
│   │   │   ├── apply.py                # Apply approved operations
│   │   │   ├── verify.py               # Verify applied operations
│   │   │   ├── rollback.py             # Undo / restoration
│   │   │   └── audit.py                # Execution audit records
│   │   │
│   │   ├── agent/                      # AI agent orchestration
│   │   │   ├── __init__.py
│   │   │   ├── interpreter.py          # Natural language → InternalTask
│   │   │   ├── pipeline.py             # 17-step pipeline orchestrator
│   │   │   ├── tools.py                # Tool registry, schemas, permissions
│   │   │   └── task.py                 # InternalTask definitions
│   │   │
│   │   ├── excel/                      # Excel feature implementation
│   │   │   ├── __init__.py
│   │   │   ├── sheet_tools.py          # 10 Excel feature tools
│   │   │   ├── tool_router.py          # Natural language → tool proposals
│   │   │   ├── viewer.py               # Spreadsheet viewer grid
│   │   │   └── direct_edits.py         # Direct edit operations
│   │   │
│   │   ├── api/                        # REST API layer
│   │   │   ├── __init__.py
│   │   │   ├── router.py               # Main API router
│   │   │   ├── dependencies.py          # Shared API dependencies
│   │   │   └── routes/
│   │   │       ├── health.py
│   │   │       ├── documents.py
│   │   │       ├── workbooks.py
│   │   │       ├── tasks.py
│   │   │       ├── tools.py
│   │   │       ├── operations.py
│   │   │       ├── history.py
│   │   │       └── audit.py
│   │   │
│   │   ├── services/                   # Cross-module business workflows
│   │   │   ├── __init__.py
│   │   │   ├── document_service.py
│   │   │   ├── workbook_service.py
│   │   │   └── task_service.py
│   │   │
│   │   └── repositories/               # Persistence and data access
│   │       ├── __init__.py
│   │       ├── workbook_repository.py
│   │       ├── task_repository.py
│   │       └── audit_repository.py
│   │
│   ├── tests/
│   │   ├── unit/
│   │   │   ├── test_mapping.py
│   │   │   ├── test_validation.py
│   │   │   ├── test_matching.py
│   │   │   ├── test_workbook_inspector.py
│   │   │   └── test_document_intelligence.py
│   │   │
│   │   ├── integration/
│   │   │   ├── test_pipeline.py
│   │   │   ├── test_execution.py
│   │   │   └── test_api.py
│   │   │
│   │   └── evaluation/
│   │       ├── test_language_support.py
│   │       ├── test_extraction_accuracy.py
│   │       └── test_mapping_accuracy.py
│   │
│   ├── requirements.txt
│   ├── pyproject.toml
│   └── .env.example
│
├── web/                                # Browser-based review interface
│   ├── index.html
│   ├── assets/
│   │   ├── css/
│   │   ├── js/
│   │   ├── images/
│   │   └── icons/
│   │
│   └── README.md
│
├── excel-addin/                        # Microsoft Excel integration
│   ├── src/
│   │   ├── taskpane/
│   │   │   ├── taskpane.html
│   │   │   ├── taskpane.ts
│   │   │   └── taskpane.css
│   │   │
│   │   ├── services/
│   │   │   └── api-client.ts
│   │   │
│   │   └── commands/
│   │       └── commands.ts
│   │
│   ├── manifest.xml
│   ├── package.json
│   └── README.md
│
├── data/                               # Evaluation and sample datasets
│   └── samples/
│       ├── documents/
│       │   ├── english/
│       │   ├── tamil/
│       │   └── hindi/
│       │
│       ├── workbooks/
│       │   ├── simple/
│       │   ├── complex/
│       │   └── multilingual/
│       │
│       ├── expected/
│       │   ├── extraction/
│       │   ├── mapping/
│       │   └── validation/
│       │
│       └── dataset_manifest.json
│
├── docs/                               # Project documentation
│   ├── ARCHITECTURE.md
│   ├── API.md
│   ├── LANGUAGE_MATRIX.md
│   ├── PIPELINE.md
│   ├── PROVIDERS.md
│   ├── EXECUTION_SAFETY.md
│   ├── EVALUATION.md
│   ├── screenshots/
│   └── videos/
│
├── scripts/
│   ├── run_server.py
│   ├── run_evaluation.py
│   ├── prepare_samples.py
│   └── benchmark.py
│
├── storage/                            # Runtime files (not committed)
│   ├── uploads/
│   ├── processed/
│   ├── temporary/
│   └── backups/
│
├── .gitignore
├── README.md
├── LICENSE
└── docker-compose.yml
```

## The 17-step pipeline

1 receive input · 2 detect input kind · 3 extract text/tables/fields · 4 preserve evidence · 5 flag missing/ambiguous/unreadable · 6 interpret instruction (multilingual) · 7 resolve destination sheet (never assumed) · 8 map fields to columns (proposals) · 9 deterministic validation · 10 duplicate/conflict detection · 11 prepare operations · 12 build preview with evidence · 13 request approval → **[human approves in the review UI]** · 14 execute approved ops · 15 read back · 16 verify · 17 audit history.

No extraction, mapping, or validation stage can be silently bypassed — they are composed in `Pipeline.run()` in that exact order.

## In-app sheet viewer + the 10 Excel feature tools

The middle panel of the web UI is a **live spreadsheet view** of the uploaded workbook:

- **Sheet tabs** — switch sheets; grid shows values, colours, bold, formula flags, and comment markers (💬 corner triangle, hover to read).
- **Click to select, shift-click for ranges, double-click to edit** — edits are verified by read-back, backed up first, and audited; typing formulas in the grid is refused (formulas enter only through the approved Calculations tool).
- **Formatting toolbar** — bold, fill colour, text colour on the current selection; 🎨 palette and 💬 note buttons.

The 10 feature tools (left panel buttons **and** natural language, in any supported language):

| # | Tool | What it does |
|---|---|---|
| 1 | Fill series | Detects the pattern in selected cells (2,4→6,8 · Mon,Tue→Wed · Paid,Pending cycle) and proposes the continuation |
| 2 | Custom list | Saves a list once from a range, then fills it anywhere |
| 3 | Sort | Sorts whole rows by a column (row integrity kept, headers untouched) |
| 4 | Copy range | Copies a range into another sheet (values + labels) |
| 5 | Chart | Bar / line / pie chart embedded in the sheet |
| 6 | Export PNG | Renders an embedded chart to a downloadable PNG |
| 7 | Insert picture | Anchors an image file at a cell |
| 8 | Calculate | Writes a real Excel formula (=SUM/=AVERAGE/…) into a target cell |
| 9 | What-if | Shows the scenario (current → trial value) before anything is written |
| 10 | Comment | Attaches a note to any cell |

Natural-language examples that work: `sort by Amount descending` · `sum of Amount column` · `manjal colour for the selection` (Tamil for yellow) · `what if D2 was 20000` · `make a bar chart of D2:D10`.

Every tool runs through the same **preview → approve → verify** machinery as data entry: approval is bound to the exact proposal, the workbook is backed up before the write, writes are verified by read-back, a changed-since-preview workbook blocks the write as stale, and everything lands in the audit log.

## Setup

See [INSTALL.md](INSTALL.md) for full per-OS instructions (including optional OCR/voice engines and a capability matrix). The short version:

```bash
cd backend
python3 -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
uvicorn app.api.main:app --port 8100
# UI: http://localhost:8100/   API docs: http://localhost:8100/docs
```

No npm/Node needed anywhere — the frontend is one dependency-free HTML file.

The z-ai CLI provides LLM/vision/ASR/TTS and tesseract provides offline printed-English OCR. Without either, the system degrades safely: the sheet grid and all 10 Excel tools still work, deterministic interpretation/mapping/validation still work, and every engine-dependent step fails safe with a clear warning (clarification, needs_review, or `unreadable`) — never a crash, never a guess.

## Run the tests

```bash
cd backend
python3 -m pytest tests/ -q          # 62 tests, offline, deterministic
python3 -m pytest tests/unit -q       # schemas, validator, mapping, sheet tools, language
python3 -m pytest tests/integration   # the critical scenarios (see below)
```

## Evaluation dataset & critical scenarios

`data/samples/` (generated by `scripts/generate_samples.py`): printed EN/TA/HI forms, handwriting-style Latin, 15°-rotated PO, smudged-date invoice, multi-page PDF, prompt-injection doc, formula-looking value doc, sample workbook (Customers/Invoices/Expenses).

Offline integration tests cover: unreadable name not written · missing date not invented · existing customer duplicate flagged · similar names both returned for user choice · ambiguous mapping needs review · workbook-changed-after-preview blocked · rejection writes nothing · partial-write rollback · prompt injection stays inert data · formula-looking value written as literal text · invalid approval token rejected · tesseract real-image extraction · PDF text layer.

Unit tests additionally cover the sheet tools: series prediction (arithmetic/quadratic/day-names/cycles/refusal), fill/custom-list/sort/calculate/comment/copy/chart execution with verification, what-if preview-only, direct-edit guards (formula blocked, empty clears, read-back verified), stale-preview and bad-token blocking, rollback on a bad op.

Live end-to-end (this environment, real providers): Tamil invoice image → vision OCR → Tanglish instruction "Indha bill la irukura amount and date ah Invoices sheet la podu" → sheet resolved → fields mapped (தேதி→Date, வெளகை/தொகை→Amount) → preview with source evidence → approve → row written with read-back verification matching.

## Language capability matrix

See `docs/LANGUAGE_MATRIX.md`. Verified in this environment:
- printed Tamil, printed Hindi, handwriting-style Latin, printed English — vision OCR (`zai-vision`)
- printed English — tesseract (eng only)
- multilingual speech support depends on the ASR provider; English round-trip verified, code-switched speech not separately measured — always surfaced for human review anyway (writes need approval).

## Provider swaps

Each provider is an interface (`LLMProvider`, `OCRProvider`, `SpeechRecognitionProvider`, `TTSProvider`). Set `LLM_PROVIDER` / `OCR_PROVIDER` / `ASR_PROVIDER` / `TTS_PROVIDER` in `.env`. When swapping an OCR provider, re-verify with real sample documents and update `language_matrix.py` + docs before advertising capabilities.

## Known limitations (honest list)

- Excel add-in source is provided (manifest + Office.js taskpane) but not sideload-tested in desktop Excel here (no Excel in this sandbox); the same REST API is fully exercised by the web UI and tests.
- Live vision OCR shows real transcription variance (e.g. தொகை vs வெளகை); variant alias tables handle observed forms, and unmapped Indic fields fall to needs_review instead of guessing.
- LLM quota (429) during heavy demo loops: the system fails safe — deterministic fallbacks take over and clarification questions are asked rather than guessed writes.
- UPDATE flow resolves target records and displays old/new values with conflicts; full disambiguation UI (pick from multiple matches) is marked as the next increment.
- Single active workbook per session in this MVP.

## License

MIT — see [LICENSE](LICENSE).
