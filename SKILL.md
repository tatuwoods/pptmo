---
name: pptmo
description: Deploy and drive PPT Light (pptmo), a local conversational AI PPTX editor with high-fidelity preview, versioning, and precise agent-driven edits written back to a real editable .pptx. Use it whenever the user wants to edit, revise, polish, rebrand or translate an existing PowerPoint deck through conversation or an API; asks to set up, start, upgrade or troubleshoot the ppt-light service; wants AI to read a deck and make exact text, paragraph, shape, picture, table, chart or slide-structure changes; needs a Markdown outline turned into an editable deck on a template; wants a consistency or leftover-placeholder check before delivery; needs a deck exported as PDF, images, HTML, a long image, Markdown or a handout; or wants the local service exposed via Tailscale. Also use it for "PPT 改稿", "对话改 PPT", uploading a .pptx for AI editing, recovering or rolling back PPT versions, pptmo or ppt-light — even if the user only says "帮我改一下这个 PPT".
---

# pptmo — Conversational AI PPTX Editor (PPT Light)

A self-hosted web app: upload a `.pptx`, get a high-fidelity render, then edit it by hand (double-click text, drag boxes) or by chatting with an AI agent that reads the deck and proposes **validated, reviewable operations**. Applying them writes a real editable PPTX with `python-pptx` and creates a restorable version.

The one rule that explains most of the design: **the AI never writes the file.** It reads through tools, proposes operations, and a person approves them (or turns on 「自动执行」). Every operation is checked against real object ids and current text before it can touch anything, and every apply creates a version. Prefer operations over scripts that edit OOXML yourself — you get the guards, the preview and the undo for free.

Stack: FastAPI + python-pptx + LibreOffice → PDF → PyMuPDF PNG; vanilla JS frontend; any OpenAI-compatible chat API for the agent.

## Layout of this skill

```
SKILL.md                    # this file: mental model, what to reach for, how to drive it
references/
  operations.md             # every edit operation with its exact fields — read before composing patches
  api.md                    # every endpoint with request/response shapes — read before calling the HTTP API
  deployment.md             # install, run as a service, rendering pipeline, env knobs, Tailscale, troubleshooting
app/                        # the application (backend/ web/ samples/demo.pptx)
scripts/setup.sh            # one-shot bootstrap (copies source, creates venv, writes launchd templates)
scripts/smoke_test_v07.sh   # live smoke against a running server (all v0.7 features)
CHANGELOG.md                # release history
```

Read `deployment.md` when you install, run as a service, expose remotely, change limits or debug a deployment. Read `operations.md` when you compose patches or need a field name. Read `api.md` when you call endpoints other than the four in the loop below.

## Quick start

```bash
bash <skill-dir>/scripts/setup.sh <target-dir>          # copies app source, creates venv, installs deps
cd <target-dir>/backend
.venv/bin/python -m uvicorn main:app --host 127.0.0.1 --port 8090
curl -s http://127.0.0.1:8090/api/health                # {"ok": true, "version": "0.7.0", "ai_configured": …}
```

Open http://127.0.0.1:8090. Without an AI key everything works except the chat pane and the AI copy tools. Prerequisites: Python 3.10+ (tested on 3.12 and 3.14) and LibreOffice. Rendering hands work to a small worker (`services/render-worker.sh`) that `setup.sh` packages as a launchd template; when no worker is running the app falls back to calling LibreOffice itself, so the quick start works on a fresh machine — see `deployment.md` §3–4 for why the worker is still recommended on macOS.

If a server is already up, start from `/api/health`: it tells you the version, whether AI is configured, and which model answers.

## AI configuration

`backend/.env` (chmod 600, never committed):

```dotenv
DEEPSEEK_API_KEY=<key>
DEEPSEEK_API_BASE=<base-url-ending-in-/v1>
DEEPSEEK_MODEL=<model>
RENDER_SCALE=2
```

The names say `DEEPSEEK`; any OpenAI-compatible endpoint works (DeepSeek, Zhipu/bigmodel, Kimi, a local gateway). Leave the key empty rather than fake — a placeholder makes the badge green and every chat return 502. The client adapts to picky models on its own: it retries without `response_format` when a provider rejects it, and without `temperature` when the model only accepts its default (kimi-k2.6 answers "only 1 is allowed"). To pin the value instead, set `AI_TEMPERATURE` (and `AI_MAX_TOKENS`) in `.env`; a malformed value is ignored. If chats still fail, the 502 body carries the provider's message verbatim.

## How editing works

1. The agent calls read tools — `outline`, `read_slides` (≤ 4 pages), `search_text`, `read_table`, `inspect_shapes`, `read_notes`, `inspect_xml` (raw OOXML of one shape) — then proposes operations with `propose_operations` (≤ 6 per call, ≤ 24 per turn).
2. For copy work it has two higher-level tools that produce reviewable operations: `rewrite_text` (translate / polish / condense / expand / proofread / speaker script) and `consistency_check`.
3. Review mode is the default: operations appear as cards and are applied only when the user clicks apply. 「自动执行」 applies after each turn; `clear`, `delete_textbox` and `delete_slide` always wait for a person.
4. Guards you can rely on: ids must exist; `before` (when given) must match the current text; page numbers, footers and logos are protected unless the instruction names them; one text operation per object per batch.
5. Optimistic locking: requests carry `base_version`; if the deck changed meanwhile the server answers 409 and the operations stay staged.
6. Every apply, restore and undo creates a version; history is never lost. Slides the operation did not touch are written back byte-for-byte, so animations and third-party extensions elsewhere in the deck survive.

## What to reach for

| The user wants to… | Use |
| --- | --- |
| change wording, keep formatting | `edit`, `replace_text`, `highlight_text`, `set_hyperlink` |
| translate, polish, condense, expand, proofread, or write speaker notes | `POST /api/docs/{id}/rewrite` or the agent tool `rewrite_text` |
| fix line spacing, bullets, indentation, text that overflows or sits wrong in its box | `paragraph_format`, `set_text_fit`, `fix_issues` |
| recolour, outline, shadow, round or rotate a shape / text box / picture | `set_shape_style`, `edit_picture` |
| draw a block, arrow or line; group or ungroup; align; reorder | `add_shape`, `add_line`, `add_textbox`, `group_objects`, `ungroup`, `align_objects`, `z_order` |
| restyle a table, or turn a table into a real chart | `table_style`, `table_mod`, `chart_from_table`, `add_chart`, `edit_chart` |
| swap a logo or any repeated picture | `replace_image` with `all_occurrences: true` |
| add, copy, delete, reorder, hide pages; give a page a layout | `add_slide`, `duplicate_slide`, `delete_slide`, `move_slide`, `batch_slide_ops`, `hide_slide`, `apply_layout` |
| add pages from an outline, or start a new deck from an outline on a template | `add_outline_slides`, `POST /api/docs/create-from-outline` |
| re-brand a template deck | `theme_rebrand` + `recolor`, previewed with `POST /theme-preview` |
| change fonts everywhere | `font_unify`, `font_scale` |
| transitions, sections, backgrounds, page numbers, document properties | `set_transition`, `set_sections`, `slide_background`, `add_page_numbers`, `edit_props` |
| know what is still wrong before delivery | `GET /lint`, `GET /health`, `GET /vision-check`, `GET /consistency` |
| export | `/export/pdf`, `/images.zip`, `/pdf-notes`, `/html`, `/long-image.png`, `/markdown`, `POST /merge`, `POST /share` |
| present | `GET /api/docs/{id}/present` (speaker view + rehearsal timer) |
| go back | versions, `POST /versions/{v}/restore`, `POST /undo`, `/compare/{a}/{b}` |

Exact fields live in `operations.md`; endpoint shapes in `api.md`.

## Driving it programmatically

```bash
# 1. upload
DOC=$(curl -s -X POST http://127.0.0.1:8090/api/docs/upload -F "file=@deck.pptx" \
  | python3 -c 'import json,sys;print(json.load(sys.stdin)["doc_id"])')

# 2. read what is on the deck (objects with ids; elements incl. shapes without text)
curl -s http://127.0.0.1:8090/api/docs/$DOC > doc.json

# 3. apply operations (fields top-level or under "payload"; page numbers are 0-based)
curl -s -X POST http://127.0.0.1:8090/api/docs/$DOC/apply -H 'Content-Type: application/json' \
  -d '{"patches":[{"action":"edit","shape_id":"s0_id2","after":"新的标题"},
                  {"action":"set_shape_style","shape_id":"s0_id5","fill":"1A1A2E","corner_radius":0.1}],
       "label":"脚本改稿","base_version":0}'

# 4. AI copy edits come back as operations too — review, then apply them the same way
curl -s -X POST http://127.0.0.1:8090/api/docs/$DOC/rewrite \
  -H 'Content-Type: application/json' -d '{"mode":"translate","target_lang":"英文"}' > rewrite.json

# 5. download the real pptx
curl -sO http://127.0.0.1:8090/api/docs/$DOC/download
```

For conversational edits use `POST /api/docs/{id}/chat` (SSE: `start`, `step`, `thought`, `tool_call`, `tool_result`, `operations`, `summary`, `done`; the `done` payload holds the operations and, when auto-applied, `applied_version_id`). Say 「第 N 页」 in the message to scope the turn to that slide; `scope: "deck"` widens it.

## Workflows that work well

- **Re-brand a template deck**: `theme_rebrand` for theme colours and fonts → `recolor` for hard-coded hex fills → `replace_image {all_occurrences: true}` for the logo. Run `POST /theme-preview` on the first pages before applying for real.
- **Translate a deck**: `POST /rewrite {"mode":"translate","target_lang":"…"}` on the whole deck. It returns one `edit` per object with numbers, URLs and `{placeholders}` preserved; apply them in one batch, then `GET /consistency` for leftovers.
- **Outline → first draft → refine**: `POST /api/docs/create-from-outline` with a Markdown outline and the company template (`template` file or `template_doc_id`), then keep editing by chat. The pages are native placeholders, so fonts and colours follow the template and everything stays editable.
- **Fix a crowded page**: `GET /lint` and `GET /vision-check?slides=N` say what is wrong (overflow, contrast, distorted pictures); `set_text_fit {autofit:"shrink"}`, `paragraph_format`, `set_shape_style` and `fix_issues` are the usual fixes.
- **A table that should be a chart**: `chart_from_table {table_shape_id, chart_type, position:"right"}` — data comes straight from the cells, and the chart is a real chart object.
- **Before delivery**: `GET /consistency` (term capitalisation, full/half-width punctuation, number and date formats, leftover 【待补】/TODO), `GET /health` for the score, `/export/html` or `/export/long-image.png` for a quick share.

## Things that surprise people

- `slide_index` is 0-based everywhere; page *selectors* (`pages` in `hide_slide`, `set_transition`, `set_sections`, `batch_slide_ops`, merge) are 1-based.
- Object ids are `s{slide}_id{n}`; table cells append `_c{row}_{col}`, SmartArt nodes `_n{k}`. A slide-level operation renumbers every id — after `add_slide` / `duplicate_slide` / `add_outline_slides`, re-read before editing the new pages.
- Shapes without text (colour blocks, arrows, lines) are objects with `kind: "shape"` and `text: ""`; find them under `visuals` in `read_slides` or in the doc payload's `elements`. `edit` with an `after` puts text on them.
- `delete_textbox` deletes shapes and lines too, not only text boxes — and it is review-gated.
- Whitespace-only fixes cannot come from the agent (the store treats them as no-ops); they arrive through `GET /consistency` → `/apply`.
- `set_sections` records the page order as it is before the batch; keep it out of a batch that adds, deletes or moves pages.
- `POST /apply` takes at most 100 patches; a deck-wide `rewrite` that exceeds that is truncated with `stats.remaining`.
- Export endpoints skip hidden pages unless you pass `?include_hidden=1`.
- The preview is LibreOffice, so it can differ slightly from PowerPoint/WPS; the downloaded file is the source of truth.

## Known limits

Text in table cells can be changed and styled, but cells cannot be moved or resized individually. SmartArt text is editable, its structure is not. Media, 3-D and effects beyond fill/line/shadow/corner radius are preserved but not authored. Animations are preserved on untouched slides but cannot be added yet (no PowerPoint-generated reference on hand to validate the XML against). Image import with OCR needs macOS Vision; elsewhere images come in as plain pictures. There is no authentication — keep the service on loopback or behind a private tailnet (`deployment.md` §6, §8).

## Before you hand a deck back

`GET /api/health` on the document gives a 0–100 score with explainable deductions, `GET /lint` lists concrete issues, and `GET /consistency` catches copy-level slips. A quick `GET /vision-check?slides=…` on the pages you changed catches what rules cannot see. When something looks off, `POST /undo` or restore an earlier version — nothing is ever lost.
