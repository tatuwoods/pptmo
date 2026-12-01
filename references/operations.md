# Operations reference

Every change to a deck is an **operation** (a "patch"): a JSON object with an `action`. Operations reach the file through two doors:

- `POST /api/docs/{id}/apply` — you send `{"patches": [...], "label": "...", "base_version": n}` yourself;
- the agent's `propose_operations` tool — the model proposes them during a chat, the user reviews cards, then the UI applies them.

Both doors run the same validation and the same writer, so everything below applies to both unless marked **agent-only** or **API-only**. Read this when you compose patches by hand or need an exact field name; `SKILL.md` tells you which operation to reach for.

## Contents

1. Rules that apply to every operation
2. Text: edit, style, clear, replace, highlight, links
3. Paragraphs and text fitting
4. Shapes and pictures
5. Drawing and organising: add, group, align, z-order
6. Tables and charts
7. Slides and structure
8. Deck-wide look and metadata
9. AI copy tools (not patches): rewrite, consistency
10. Destructive operations and review

## 1. Rules that apply to every operation

- **Ids come from the deck.** `shape_id` must be an object id from `objects.json` / a read tool: shapes `s{n}_id{m}` (n = slide index, m = shape id), table cells `s{n}_id{m}_c{r}_{c}`, SmartArt nodes `s{n}_id{m}_n{k}`, groups by their own `s{n}_id{m}`. Ids made up by hand are rejected.
- **Shapes without text are objects too** (since v0.7): colour blocks, arrows, connectors and empty text boxes appear with `kind: "shape"`, `text: ""`, a `prst` geometry name and `has_text_frame`. Read tools list them under `visuals`; they can be styled, grouped, moved, deleted, and given text with `edit`. Empty placeholders are not listed (they do not show in playback or exports).
- **`slide_index` is 0-based**; page *selectors* (`pages`) are 1-based. When both `shape_id` and `slide_index` are given they must agree.
- **Fields go at the top level or under `payload`** (`{"action": "x", "payload": {...}}`); `payload` wins on conflict.
- **One text operation per object per batch.** The second one is dropped as a duplicate.
- **`before` is optional.** If given it must match the current text (whitespace-insensitive, or ≥ 90 % similar) — that is what stops an edit from landing on the wrong line. `after` equal to the original (ignoring whitespace) is rejected as a no-op, so whitespace-only fixes must go through `/apply`.
- **Slide-level operations renumber everything.** In a mixed batch, shape edits resolve against the pre-batch numbering; slide operations then run in submission order; after apply every `s{n}_id{m}` is renumbered. "Copy a page, then edit the copy" is therefore two rounds: duplicate → apply → re-read → edit.
- **Deck-wide operations need deck scope** in a chat (the instruction says 「全局/整份/所有页」 or the scope selector is on 「整份文稿」); through `/apply` there is no scope.
- **Untouched slides are written back byte-for-byte** (OOXML passthrough), so an edit on page 4 cannot disturb animations or third-party extensions on page 7. Operations must report every slide they change; all operations here do.
- Limits: 100 patches per `/apply`; 6 per `propose_operations` call and `AI_MAX_OPS` (default 24) per chat turn; strings ≤ 20 000 characters.

## 2. Text

```json
{"action": "edit", "shape_id": "s0_id2", "after": "新文本", "before": "可选原文",
 "style": {"font_size_pt": 18, "font_name": "微软雅黑", "bold": true, "italic": false,
           "color": "RRGGBB", "alignment": "LEFT"}}
{"action": "style", "shape_id": "s0_id2", "style": {"font_size_pt": 20, "bold": true}}
{"action": "clear", "shape_id": "s0_id2"}
{"action": "replace_text", "find": "旧词", "replace": "新词"}
{"action": "highlight_text", "find": "关键词", "color": "FFFF00", "slide_index": 0}
{"action": "set_hyperlink", "shape_id": "s0_id2", "url": "https://…", "text": "可选局部文字"}
{"action": "remove_hyperlink", "shape_id": "s0_id2"}
```

- `edit` keeps the run formatting; `after` with `\n` becomes new paragraphs; an empty `after` clears. Works on ordinary text, table cells, group children and SmartArt nodes (SmartArt text only — its structure cannot be rebuilt). On a `shape` object that has a text frame (`has_text_frame: true`) it adds the text — the way to put a label on a drawn block or arrow; connectors have no text frame and are refused.
- `style` changes font size / name / bold / italic / colour / alignment without touching the text.
- `replace_text` replaces across the whole deck; search first (`search_text`); zero matches is an error. A needle inside one run rewrites that run only, one spanning runs rebuilds that paragraph.
- Page numbers, footers and logos are protected: edits to them are refused unless the instruction names them.
- Links: `http`, `https`, `mailto` only.

## 3. Paragraphs and text fitting

```json
{"action": "paragraph_format", "shape_id": "s0_id3", "paragraphs": [0, 2],
 "line_spacing": 1.2, "space_before_pt": 6, "space_after_pt": 4,
 "bullet": "on", "bullet_char": "•", "indent_level": 1}
{"action": "paragraph_format", "shape_id": "s0_id3", "line_spacing_pt": 18}
{"action": "set_text_fit", "shape_id": "s0_id3", "autofit": "shrink",
 "word_wrap": true, "anchor": "middle", "margins_pt": {"left": 7, "top": 3}}
```

- `paragraphs`: 0-based paragraph indices, omitted = all. `line_spacing` (0.5–5 ×) and `line_spacing_pt` (1–400) are mutually exclusive; spacing 0–400 pt; `bullet` `on`/`off`; `indent_level` 0–8. Table cells accepted (`s3_id4_c0_1`).
- `set_text_fit`: `autofit` `none` / `shrink` (shrink text on overflow) / `resize` (resize shape to fit text), `anchor` `top` / `middle` / `bottom`, `margins_pt` with any of `left/top/right/bottom`. Ordinary text shapes only — not table cells (their anchor and margins live elsewhere in the XML).
- Both need at least one formatting argument; a no-op apply is allowed and reported as unchanged.

## 4. Shapes and pictures

```json
{"action": "set_shape_style", "shape_id": "s0_id5",
 "fill": {"type": "solid", "color": "1A1A2E", "alpha": 0.8},
 "line": {"color": "CBD5E1", "width_pt": 1.5, "dash": "dash"},
 "shadow": {"on": true, "blur_pt": 6, "distance_pt": 3, "direction_deg": 90},
 "corner_radius": 0.1, "rotation": 15, "flip_h": true}
{"action": "set_shape_style", "shape_id": "s0_id5",
 "fill": {"type": "gradient", "angle": 90, "stops": [{"color": "0F172A"}, {"color": "2563EB"}]}}
{"action": "set_shape_style", "shape_id": "s0_id5", "fill": "none", "shadow": {"on": false}}
{"action": "edit_picture", "shape_id": "s0_id7", "crop": {"left": 0.1, "right": 0.1},
 "rounded": 0.08, "border": {"color": "FFFFFF", "width_pt": 3}}
{"action": "edit_picture", "shape_id": "s0_id7", "reset": true}
{"action": "replace_image", "shape_id": "s0_id7", "image_base64": "…", "all_occurrences": true}
{"action": "set_alt_text", "shape_id": "s0_id7", "alt_text": "图说"}
```

- `set_shape_style` works on autoshapes, text boxes, pictures (no `fill`), connectors (no `fill`) and group members. Not on groups (target members) or tables (use `table_style`). The agent also accepts shorthand: a bare `"RRGGBB"` for a solid fill, `"none"`, `shadow: true`.
  - `fill`: solid (with `alpha` 0–1), linear `gradient` (2–6 stops), `none`, or `{"type": "scheme", "value": "accent1"}` for a theme colour.
  - `line`: colour (+ `alpha`), `width_pt` 0–100, `dash` (`solid|dash|dot|dashDot|lgDash|lgDashDot|lgDashDotDot|sysDash|sysDot|sysDashDot|sysDashDotDot`; `dashDotDot` is accepted as an alias of `lgDashDotDot`), or `{"none": true}`.
  - `shadow`: `{"on": false}` writes an explicit empty effect list, which also switches off a shadow inherited from the theme.
  - `corner_radius` 0–0.5 of the shorter side (rectangles only); `rotation` 0–360; `flip_h` / `flip_v`.
- `edit_picture`: `crop` fractions of the original image (each 0–0.95, left+right and top+bottom < 0.98), `rounded` 0–0.5, `border`; `reset` undoes all three. The frame's position and size never change.
- `replace_image` swaps picture content (base64 or a server-readable path; png/jpg). With `all_occurrences: true` every picture built from the same image — on slides, layouts and masters — is swapped in one go: the logo-change operation for a template deck.
- `set_alt_text`: accessibility text; pictures expose `alt_text` in `objects` so you can read before writing.

## 5. Drawing and organising

```json
{"action": "add_shape", "slide_index": 0, "kind": "right_arrow",
 "bbox_emu": {"x": 600000, "y": 4200000, "w": 1800000, "h": 800000}, "text": "箭头",
 "fill": "2563EB", "line": {"none": true}}
{"action": "add_shape", "slide_index": 0, "kind": "rectangle", "bbox_frac": {"x": 0.1, "y": 0.2, "w": 0.3, "h": 0.15}}
{"action": "add_line", "slide_index": 0, "x1_emu": 600000, "y1_emu": 5600000,
 "x2_emu": 4200000, "y2_emu": 5600000, "color": "595959", "width_pt": 2, "tail": "triangle"}
{"action": "add_textbox", "slide_index": 3, "after": "文本", "bbox_emu": {"x": 0, "y": 0, "w": 100, "h": 100},
 "font_size_pt": 18, "color": "1F4E79", "alignment": "LEFT"}
{"action": "group_objects", "slide_index": 0, "shape_ids": ["s0_id2", "s0_id3"]}
{"action": "ungroup", "shape_id": "s0_id9"}
{"action": "align_objects", "shape_ids": ["s0_id2", "s0_id3"], "align": "left"}
{"action": "duplicate_object", "shape_id": "s0_id2", "offset_emu": {"x": 300000, "y": 300000}}
{"action": "z_order", "shape_id": "s0_id2", "mode": "front"}
{"action": "geometry", "shape_id": "s0_id2", "bbox_emu": {"x": 0, "y": 0, "w": 100, "h": 100}}
{"action": "delete_textbox", "shape_id": "s0_id2"}
```

- 1 cm = 360000 EMU. `add_shape` takes exactly one of `bbox_emu` (integers) or `bbox_frac` (fractions of the slide), `kind` from rectangle / rounded_rectangle / ellipse / triangle / right_arrow / chevron / pentagon / hexagon / diamond / star / callout / plus (Chinese aliases work), optional `text`, `name`, and the `set_shape_style` keys to style the new shape in the same operation. The new id comes back in the operation's `meta.shape_id`; it stays valid until the next slide-level operation.
- `add_line`: a straight connector; `head` / `tail` in `none|triangle|stealth|arrow`.
- `group_objects`: 2–50 top-level objects of one slide, placeholders excluded. `ungroup` takes the group's id and frees its members (a rotated or flipped *scaled* group is refused rather than guessed). After either, re-read the page: member ids are re-resolved.
- `align_objects`: `left|right|top|bottom|hcenter|vcenter|distribute_h|distribute_v` (distribute needs ≥ 3). `z_order`: `front|back|forward|backward`.
- `geometry` moves/resizes non-grouped shapes and elements; never table cells.
- `delete_textbox` removes any non-grouped text box, shape or line (despite the name). Pictures, charts, tables, media and objects inside a group are refused; deleting is review-gated (section 10).

## 6. Tables and charts

```json
{"action": "table_mod", "shape_id": "s3_id5", "op": "add_row", "index": 2}
{"action": "table_mod", "shape_id": "s3_id5", "op": "merge_cells", "row": 0, "col": 0, "row2": 0, "col2": 1}
{"action": "table_style", "shape_id": "s3_id5", "preset": "header_band"}
{"action": "table_style", "shape_id": "s3_id5", "header_fill": "1F2937", "header_text_color": "FFFFFF",
 "band": true, "band_fill": "F3F4F6", "bold_header": true, "border": {"color": "E5E7EB", "width_pt": 0.5}}
{"action": "add_chart", "slide_index": 0, "chart_type": "column", "categories": ["Q1", "Q2"],
 "series": [{"name": "营收", "values": [10, 20]}], "title": "可选", "bbox_emu": {"x": 0, "y": 0, "w": 100, "h": 100}}
{"action": "edit_chart", "shape_id": "s0_id6", "categories": ["Q1", "Q2"], "series": [{"name": "营收", "values": [11, 22]}]}
{"action": "chart_from_table", "slide_index": 1, "table_shape_id": "s1_id2", "chart_type": "column", "position": "below"}
```

- `table_mod` ops: `add_row|add_col|delete_row|delete_col|merge_cells|split_cells`. Merging keeps every cell's text; the origin is always the top-left cell.
- `table_style`: a preset (`header_band`, `header_only`, `plain_grid`, `zebra`, `minimal`, `dark_header`) as the baseline, then any explicit key overrides it. Colours are `RRGGBB`, `"none"` (remove) or `{"type": "scheme", "value": "accent1"}`. Styles are written explicitly, so the preview matches what PowerPoint shows. Target the table's frame id or any of its cell ids.
- `add_chart` builds a real chart part (editable data in PowerPoint): `column|bar|bar_h|line|pie|area|doughnut`; `len(values)` must equal `len(categories)`; pie and doughnut take one series. Charts appear in `objects` as `kind: "chart"` for `edit_chart`.
- `chart_from_table` turns a table already on the page into a chart: data comes straight from the cells (`1,200`, `12%`, `1.2万`, `3.5亿`, `5k` all parse), `categories_from` `auto|first_col|first_row|no_header`, `position` `right|below|replace` (replace = the chart takes the table's place; **agent-only:** the separate `replace_table: true` flag is refused), optional `bbox_emu`, `title`, `gap_emu`, `width_emu`, `height_emu`.

## 7. Slides and structure

```json
{"action": "duplicate_slide", "source_slide": 0, "position": 1}
{"action": "add_slide", "after_slide": 3, "layout_name": "标题和内容"}
{"action": "delete_slide", "slide": 2}
{"action": "move_slide", "slide": 4, "to": 0}
{"action": "batch_slide_ops", "op": "duplicate_slide", "pages": "2-5"}
{"action": "apply_layout", "slide_index": 0, "layout": "two_column"}
{"action": "insert_summary", "title": "目录", "items": ["一、…", "二、…"], "position": 1}
{"action": "add_outline_slides", "outline": "# 标题\n- 要点\n- 要点", "after_slide": 1, "cover": false}
{"action": "hide_slide", "pages": "3-5"}
{"action": "show_slide", "pages": "3-5"}
{"action": "set_transition", "effect": "fade", "speed": "slow", "direction": "l", "advance_after": 5, "pages": "all"}
{"action": "set_sections", "sections": [{"name": "背景", "pages": "1-3"}, {"name": "数据", "pages": "4"}, {"name": "其余", "pages": "all"}]}
```

- `duplicate_slide` is a full-fidelity copy (text, styles, pictures, tables, groups, background, notes). `add_slide` takes `layout_name` (Chinese or English, fuzzy) or `layout_index`; with neither it uses the deck's most-used layout. The last slide cannot be deleted.
- `batch_slide_ops`: `duplicate_slide|delete_slide` over a 1-based selector (`"2-5"`, `"1,3,5"`) or a list of page numbers.
- `apply_layout` re-flows an existing page into `title|two_column|image_text|data` without adding or removing objects. `insert_summary` builds a table-of-contents / summary slide (`outline` the deck first to write the items).
- `add_outline_slides` appends pages from a Markdown outline using the deck's own layouts (grammar in `api.md` §4): `after_slide` is the 0-based insertion point (`null` = end), `cover` adds a cover page from the first heading. Every slide index shifts afterwards.
- `hide_slide` / `show_slide`: playback and exports skip hidden pages; content stays. Not all pages can be hidden.
- `set_transition`: 21 effects, `speed` `slow|med|fast`, `direction` `l|r|u|d` (some effects), `advance_on_click`, `advance_after` seconds; one page (`slide_index`), several (`pages`) or the whole deck; `effect: "none"` removes.
- `set_sections`: PowerPoint outline sections. `pages` are 1-based selectors or lists and must cover every slide exactly once, contiguously; the last one may be `"all"`; `[]` removes all sections. `GET /api/docs/{id}/sections` reads them back. Do not combine it with slide add/delete/move in one batch — sections record the page order as it was before the batch.
- `slide_background`: `{"slide_index": 0, "color": "1F4E79"}` or `{"gradient": {"from": "0F172A", "to": "2563EB", "angle": 45}}`.

## 8. Deck-wide look and metadata

```json
{"action": "theme_rebrand", "palette": {"accent1": "1A1A2E", "accent2": "16213E"}, "fonts": {"major": "Source Han Sans", "minor": "Source Han Sans"}}
{"action": "recolor", "mapping": {"FF0000": "0066CC", "000000": "222222"}}
{"action": "font_unify", "font_name": "微软雅黑"}
{"action": "font_scale", "delta_pt": -2}
{"action": "add_page_numbers", "skip_first": true, "position": "bottom-right"}
{"action": "edit_props", "props": {"title": "Q3 复盘", "author": "张三", "keywords": "销售,复盘"}}
{"action": "edit_notes", "slide_index": 0, "text": "讲稿"}
{"action": "fix_issues", "kinds": ["text_overflow", "shape_off_canvas"], "pages": "all"}
```

- `theme_rebrand` rewrites theme colours and major/minor fonts, so shapes that reference `accent1` follow; `recolor` remaps hard-coded fills (including gradient stops, layouts and masters) through an exact hex map. Use both to re-brand a template deck, and preview first with `POST /theme-preview`. Palette slots: `dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink`.
- `font_unify` / `font_scale` work per slide (`slide_index`) or deck-wide (omit it); symbol fonts are left alone.
- `edit_props` takes a `props` object (title, author, subject, keywords, comments, category); `edit_notes` writes a slide's speaker notes (`text: ""` clears).
- `fix_issues` repairs what lint can fix deterministically: shrink text to fit, pull fonts back into 8–96 pt, pull objects back on canvas (`kinds`, `pages`).

## 9. AI copy tools (not patches)

These produce patches rather than being patches; the user still reviews and applies.

- `POST /api/docs/{id}/rewrite` / agent tool `rewrite_text` — `translate`, `polish`, `condense`, `expand`, `proofread`, `notes` over the whole deck, selected slides or selected objects. Emits `edit` patches (or `edit_notes` for a speaker script) that keep paragraph breaks, numbers, URLs and `{placeholders}`; anything the model would change beyond that is skipped with a reason. See `api.md` §3.
- `GET /api/docs/{id}/consistency` / agent tool `consistency_check` — rule-based pass for term capitalisation, full/half-width punctuation, number and date formats, CJK–Latin spacing, doubled punctuation, quote style, edge whitespace, ellipsis style and leftover placeholders (【待补】, TODO …). Mechanical fixes come back as one `edit` per object.

## 10. Destructive operations and review

`clear`, `delete_textbox` and `delete_slide` (and `batch_slide_ops` with `delete_slide`) are held for manual confirmation even when 「自动执行」 is on, unless `AUTO_APPLY_DESTRUCTIVE=1`. Everything else can be auto-applied. Nothing is ever lost: every apply, restore and undo creates a new version.
