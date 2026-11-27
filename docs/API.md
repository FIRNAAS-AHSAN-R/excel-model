# API reference (summary)

Interactive docs: `http://localhost:8100/docs` (FastAPI/OpenAPI).

## Core flow
| Method & path | Body | Returns |
|---|---|---|
| POST `/api/workbook/upload` | multipart file (.xlsx) | wb_id + full inspection summary (sheets, columns, dtypes, counts, fingerprint) |
| POST `/api/documents/upload` | multipart file | doc_id, pages |
| POST `/api/documents/{doc_id}/extract?language_hint=` | — | full extraction: text, lines (page, bbox, confidence when provider supplies), tables, kv_pairs, checkboxes, warnings, document_type, language |
| POST `/api/chat` | form: message, doc_ids, run | `{type: preview}` with task_id, operations (field/value/status/evidence), approval_token; or `{type: clarification}` with a question in the user's language |
| POST `/api/preview/{task_id}/approve` | form: token | ExecutionResult: executed ops, verification (read-back match), backup path, rollback flag |
| POST `/api/preview/{task_id}/reject` | — | rejected (nothing written) |
| GET `/api/preview/{task_id}` | — | preview bundle |
| GET `/api/previews` | — | preview history |

## Voice
| POST `/api/voice/transcribe` | multipart audio | verbatim transcript, detected language, interpreted task |
| POST `/api/tts` | form: text, language | audio/wav (for clarifications & read-back) |

## Read-only analysis
| GET `/api/workbook/inspect` · `/api/workbook/records?sheet=` | | structure & records |
| GET `/api/documents/{doc_id}` · `/api/documents/{doc_id}/image` | | stored extraction · original image for side-by-side review |
| GET `/api/tools` | | full tool catalog with schemas & permissions |

## History & audit
| GET `/api/history/tasks` · `/api/history/audit` · `/api/history/transcripts` | | task list, append-only audit log, voice transcripts |
| GET `/api/download/workbook` | | current workbook file |

## Errors
- 400 unsupported file type / not an image
- 404 unknown doc/preview/workbook
- 422 ASR failure (unclear or silent audio)
- 500 TTS failure

Every write is audited (`approval_granted`, `execution_completed` or `rollback_performed`) with the exact op set and backup path. The approval token is bound to the exact preview bundle; a changed workbook invalidates it (stale) rather than being written into.
