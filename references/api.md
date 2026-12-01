# API reference

The whole feature set is HTTP on a local FastAPI app (default `http://127.0.0.1:8090`). Interactive docs are served at `/api/docs-ui`. Read this when you call pptmo programmatically or need an exact request/response shape; read `operations.md` for the individual edit operations you send to `/apply`.

Conventions used everywhere:

- `slide_index` is **0-based**. Page *selectors* (`pages`) are **1-based** (`"2-5"`, `"1,3,5"`, `"all"`); so is `pages` on merge.
- Object ids come from `objects.json`: shapes `s{n}_id{m}` (n = slide index, m = shape id), table cells `s{n}_id{m}_c{r}_{c}`, SmartArt nodes `s{n}_id{m}_n{k}`.
- Writes take `base_version` (optimistic locking; a stale value returns 409 and the operations stay staged).
- Errors are `{"detail": "<Chinese message>"}`. Server paths never appear in responses.
- A password-protected document needs `X-Doc-Password` on every request (401 without it). A document containing `vbaProject.bin` is read-only (403 on writes).

## Contents

1. Documents: upload, read, delete
2. Editing: chat, apply, versions
3. AI copy tools: rewrite, consistency
4. Creating decks from an outline
5. Exports and delivery
6. Quality: lint, health, vision self-check
7. Live views: watch, presenter
8. Sharing, password, audit
9. Health and sessions

## 1. Documents

| Request | Notes |
| --- | --- |
| `POST /api/docs/upload` | multipart `file` (`.pptx`, ≤ `MAX_UPLOAD_MB`). Parses, renders v0, returns the doc payload (`doc_id`, `title`, `objects`, …). `.ppt/.pptm/.pps` → 400 with a "save as .pptx" hint |
| `GET /api/docs/{id}` | full payload: meta + `objects` + `elements` + `tables` + `notes` + recent messages |
| `GET /api/docs/{id}/objects` | light list: objects only (what read tools see) |
| `GET /api/docs/{id}/layouts` | master layouts: name, placeholders, slides using each |
| `GET /api/docs/{id}/sections` | `{"sections": [{"name", "slides": [0-based]}]}` (PowerPoint sections; empty list when none) |
| `PATCH /api/docs/{id}` | `{"title": …}` rename |
| `DELETE /api/docs/{id}` | deletes the session and all its files |
| `GET /api/docs/{id}/messages` | conversation log |
| `GET /api/docs/{id}/download` | the current editable `.pptx` |

## 2. Editing

### `POST /api/docs/{id}/chat` — conversational edit (SSE)

```json
{"message": "把第4页的项目总投资改成190万，保留格式", "scope": "current", "slide_index": 3, "base_version": 0, "auto_apply": false}
```

`scope` is `"current"` or `"deck"`. Saying “第 N 页” / “首页” / "page N" in the message scopes the request to that slide automatically (400 when out of range). The response is an SSE stream of `event:`/`data:` lines:

| Event | Meaning |
| --- | --- |
| `start` | turn started |
| `plan` | step list for a complex instruction |
| `step`, `thought`, `tool_call`, `tool_result` | ReAct trace (read tools, `propose_operations`, `rewrite_text`, `consistency_check`, `vision_check`, `inspect_xml`, …) |
| `token` | streamed reply text |
| `retry` | a transient model error is being retried (does not consume a step) |
| `operations` | proposed operations, also available to clients that do not render the trace |
| `summary`, `done` | final message; `done` holds `message_id`, `operations`, `trace`, and `applied_version_id` when auto-applied |

Limits: `AI_MAX_STEPS`, `AI_MAX_OPS` per turn, `AI_CONCURRENCY` simultaneous chats (429 beyond), one in-flight chat per document.

### `POST /api/docs/{id}/apply` — apply operations

```json
{"patches": [{"action": "edit", "shape_id": "s0_id2", "after": "改过的第一页"}], "label": "AI 改稿", "base_version": 0, "assistant_message_id": "…"}
```

`label` starting with `AI 改稿`, or an `assistant_message_id`, marks that chat message as applied. Operations can carry their fields at the top level or under `payload` (`payload` wins). Up to 100 patches per request. The response carries the new `version_id`, `touched_slides`, `lint` issues, a `health` summary and a `vision_check_url`; a degraded render adds `render_partial: true`.

| History | Notes |
| --- | --- |
| `GET /api/docs/{id}/versions` | list |
| `POST /api/docs/{id}/versions/{v}/restore` | optional `base_version` → 409 on drift; restore itself creates a version |
| `POST /api/docs/{id}/undo` | roll back the last applied round (⌘Z in the UI) |
| `GET /api/docs/{id}/versions/{a}/compare/{b}` | text diff plus `struct`: object-level added/removed/geometry/style changes |

## 3. AI copy tools

Both return ordinary operations that the UI shows as review cards and that `/apply` accepts as-is. Nothing is written until the user applies.

### `POST /api/docs/{id}/rewrite`

```json
{"mode": "translate", "slides": [0, 2, 3], "target_lang": "英文", "tone": "更正式"}
```

| Field | Meaning |
| --- | --- |
| `mode` | `translate` / `polish` / `condense` / `expand` / `proofread` / `notes` (speaker script) |
| `slides`, `shape_ids` | optional targeting; omit both for the whole deck (`notes` accepts `slides` only) |
| `target_lang` | required for `translate` |
| `tone` | free text, applied to every text mode |
| `total_minutes` | `notes` only: spreads a speaking-time budget across the targeted slides |

Response: `{"mode", "label", "operations", "skipped": [{"id", "reason"}], "stats", "base_version", "truncated", "apply_hint"}`. Operations are `edit` patches (text modes) or `edit_notes` patches (`notes`). Results that would change numbers, URLs/emails, `{placeholder}` tokens or the paragraph count, or that stray too far in `proofread`, are never emitted — they are listed under `skipped` with the reason. More than 100 operations are truncated with `stats.remaining`. Errors: 400 (bad mode, missing `target_lang`, no eligible text), 502 (model failure, including no API key configured).

Protected objects (page numbers, footers, logos) are excluded automatically.

### `GET /api/docs/{id}/consistency`

No model involved. Returns `{"issues", "stats", "score", "patches", "objects_fixed", "base_version"}`. Each issue has `kind`, `severity` (`warn`/`info`), `title`, `variants` (`text`, `count`, `objects`), `suggested`, `suggestion`, `objects`, `samples`. Kinds: `term_case`, `punctuation_width`, `number_format`, `date_format`, `spacing_cjk_latin`, `duplicate_punct`, `space_before_punct`, `quote_style`, `edge_whitespace`, `ellipsis`, `leftover_placeholder` (【待补】/TODO/TBD …). `patches` holds at most one `edit` per object for everything that can be fixed mechanically; number and date formats only get a suggestion.

## 4. Creating decks from an outline

### `POST /api/docs/create-from-outline`

multipart: `outline` (Markdown, required), `title` (optional), and one optional template source — `template` (a `.pptx` file) or `template_doc_id` (use that document's current file as the template without touching it). No template → a blank 16:9 deck.

Outline grammar: `#`/`##`/`###` start slides; the first slide is the cover when it has no bullets (leading plain text = subtitle); `- `/`* ` bullets nest by two spaces; `1. ` items stay on one level; `> ` lines become speaker notes; GFM tables become native tables; `---` forces a new untitled slide; `**`, `*`, `` ` ``, `~~` are stripped.

Slides reuse the template's layouts (cover, title + content, title-only, blank — in that order of preference), so fonts and colours follow the template and every element stays editable. The response has the same shape as `/upload` plus `outline: {pages, layouts_used, warnings}`. Errors: 400 (empty outline, both template sources given, unparseable template), 404 (unknown `template_doc_id`), 413 (oversize).

To add outline pages to an existing deck instead, send the `add_outline_slides` operation to `/apply`.

## 5. Exports and delivery

All exports skip hidden slides unless `?include_hidden=1`.

| Request | Result |
| --- | --- |
| `GET /api/docs/{id}/export/pdf` | PDF of the current version |
| `GET /api/docs/{id}/export/images.zip` | `slide-NNN.png` for every page |
| `GET /api/docs/{id}/export/pdf-notes` | handout: slide + notes per page |
| `GET /api/docs/{id}/export/outline` | plain-text outline |
| `GET /api/docs/{id}/export/html` | one self-contained HTML slideshow (pages embedded as base64 PNG; ←/→/space, `N` notes, `F` fullscreen, `T` thumbnail grid, `#p=n` routing); served inline |
| `GET /api/docs/{id}/export/long-image.png?columns=1&gap=24` | all pages stitched vertically (or in a grid, `columns` 1–6, `gap` 0–200) |
| `GET /api/docs/{id}/export/markdown` | headings, bullets, tables, picture/chart placeholders and speaker notes per slide |

| Other | Notes |
| --- | --- |
| `POST /api/docs/import-images` | multipart images → one picture per page; `ocr=1` (default on macOS) rebuilds recognised text as editable text boxes |
| `POST /api/docs/{id}/duplicate` | copy the document into a fresh session |
| `POST /api/docs/{id}/merge` | multipart `file` + `pages` (1-based selector, empty = all) + `position` (0-based insert index); layouts, masters and images are re-homed |
| `GET /api/docs/{id}/slides/{n}/image` | rendered page or thumbnail |

## 6. Quality

| Request | Notes |
| --- | --- |
| `GET /api/docs/{id}/lint` | geometry and design checks (overflow, font size, off-canvas, overlap, font hierarchy, contrast, image distortion), each with a `suggestion`; `fix_issues` repairs the deterministic ones |
| `GET /api/docs/{id}/health` | 0–100 score, A–D grade, explainable deductions |
| `GET /api/docs/{id}/vision-check?slides=0,2` | rendered pages sent to a multimodal model (`VISION_MODEL`); returns overflow / garbled / layout / contrast findings and suggestions |
| `POST /api/docs/{id}/theme-preview` | apply `theme_rebrand` / `recolor` on a copy and return before/after page images; the real document is untouched until you `/apply` |

## 7. Live views

| Request | Notes |
| --- | --- |
| `GET /api/docs/{id}/watch` | split-pane live preview page |
| `GET /api/docs/{id}/events` | SSE: `hello`, then `changed` (`version`, `touched_slides`) on every commit |
| `GET /api/docs/{id}/present` | full-screen presenter page with speaker view and rehearsal timer |

## 8. Sharing, password, audit

| Request | Notes |
| --- | --- |
| `POST /api/docs/{id}/share` | create a read-only token; `GET …/shares` lists, `DELETE …/share/{token}` revokes |
| `GET /share/{token}` (+ `/data`, `/slides/{n}/image`, `/download`) | the shared view |
| `POST /api/docs/{id}/password`, `POST /api/docs/{id}/unlock` | set / clear a document password (hashed in `meta.json`) |
| `GET /api/audit` | the most recent 50 apply records (`data/audit.jsonl`) |

## 9. Health and sessions

`GET /api/health` → `{"ok", "service": "ppt-light", "version", "ai_configured", "ai_model", "libreoffice", "docs", "max_upload_mb"}`. Poll it before anything else: `ai_configured: false` explains every chat 502, and `version` tells you which release you are talking to. `GET /api/sessions` and `GET /api/docs` list documents (newest first).
