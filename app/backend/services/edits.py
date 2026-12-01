from __future__ import annotations

import copy
import difflib
import re
import uuid
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu, Pt


class PatchError(ValueError):
    pass


class PatchConflict(PatchError):
    pass


CELL_ID_RE = re.compile(r"^(s\d+_id\d+)_c(\d+)_(\d+)$")


def normalize_text(value: Any) -> str:
    return re.sub(r"\s+", "", str(value or ""))


def parse_shape_id(shape_id: str) -> Optional[Tuple[int, str, int]]:
    match = re.fullmatch(r"s(\d+)_id(\d+)", str(shape_id or ""))
    if match:
        return int(match.group(1)), "id", int(match.group(2))
    match = re.fullmatch(r"s(\d+)_sh(\d+)", str(shape_id or ""))
    if match:
        return int(match.group(1)), "index", int(match.group(2))
    return None


def parse_cell_id(shape_id: str) -> Optional[Tuple[str, int, int]]:
    match = CELL_ID_RE.fullmatch(str(shape_id or ""))
    if match:
        return match.group(1), int(match.group(2)), int(match.group(3))
    return None


def _iter_shapes(shapes):
    for shape in shapes:
        yield shape
        try:
            if getattr(shape, "shape_type", None) == 6:
                yield from _iter_shapes(shape.shapes)
        except Exception:
            continue


def find_shape(slide, shape_id: str):
    parsed = parse_shape_id(shape_id)
    if not parsed:
        return None
    _, kind, value = parsed
    if kind == "index":
        shapes = list(slide.shapes)
        if 0 <= value < len(shapes):
            return shapes[value]
        return None
    for shape in _iter_shapes(slide.shapes):
        try:
            if int(getattr(shape, "shape_id", -1)) == value:
                return shape
        except (TypeError, ValueError):
            continue
    return None


def find_table_cell(slide, shape_id: str):
    parsed = parse_cell_id(shape_id)
    if not parsed:
        return None
    table_shape_id, row, col = parsed
    table_shape = find_shape(slide, table_shape_id)
    if table_shape is None or not getattr(table_shape, "has_table", False):
        return None
    try:
        table = table_shape.table
        if row < 0 or row >= len(table.rows) or col < 0 or col >= len(table.columns):
            return None
        return table.cell(row, col)
    except Exception:
        return None


def _font_style(shape) -> Dict[str, Any]:
    style: Dict[str, Any] = {}
    try:
        tf = shape.text_frame
        paragraph = tf.paragraphs[0]
        font = paragraph.runs[0].font if paragraph.runs else paragraph.font
        style["name"] = font.name
        style["size"] = font.size
        style["bold"] = font.bold
        style["italic"] = font.italic
        try:
            if font.color is not None and font.color.rgb is not None:
                style["rgb"] = font.color.rgb
        except Exception:
            pass
    except Exception:
        pass
    return style


def _apply_run_style(run, style: Dict[str, Any]) -> None:
    try:
        font = run.font
        if style.get("name"):
            font.name = style["name"]
        if style.get("size"):
            font.size = style["size"]
        if style.get("bold") is not None:
            font.bold = style["bold"]
        if style.get("italic") is not None:
            font.italic = style["italic"]
        if style.get("rgb") is not None:
            font.color.rgb = style["rgb"]
    except Exception:
        pass


def set_text_preserving_style(shape_or_cell, text: Any) -> None:
    """Replace text while keeping the first paragraph/run formatting.

    Limitation: mixed formatting inside one paragraph collapses to the first run.
    """
    value = str(text if text is not None else "").replace("\r\n", "\n").replace("\v", "\n")
    lines = value.split("\n")
    tf = shape_or_cell.text_frame
    paragraphs = list(tf.paragraphs)
    first = paragraphs[0]

    p_pr = copy.deepcopy(first._p.pPr) if first._p.pPr is not None else None
    end_pr = copy.deepcopy(first._p.endParaRPr) if first._p.endParaRPr is not None else None
    first_run = first.runs[0] if first.runs else None
    r_pr = copy.deepcopy(first_run._r.rPr) if first_run is not None and first_run._r.rPr is not None else None
    fallback = _font_style(shape_or_cell)

    for paragraph in paragraphs[1:]:
        parent = paragraph._p.getparent()
        if parent is not None:
            parent.remove(paragraph._p)

    for child in list(first._p):
        first._p.remove(child)
    if p_pr is not None:
        first._p.append(p_pr)

    last_paragraph = first
    for index, line in enumerate(lines):
        if index > 0:
            last_paragraph = tf.add_paragraph()
            if p_pr is not None:
                last_paragraph._p.insert(0, copy.deepcopy(p_pr))
        run = last_paragraph.add_run()
        run.text = line
        if r_pr is not None:
            run._r.insert(0, copy.deepcopy(r_pr))
        else:
            _apply_run_style(run, fallback)
        if index == 0 and end_pr is not None:
            last_paragraph._p.append(end_pr)


def _set_paragraph_text_preserving_style(paragraph, text: Any) -> None:
    """Rewrite one paragraph's text on its first run's formatting.

    Paragraph-scoped sibling of set_text_preserving_style, so the other
    paragraphs of the text frame keep their own formatting. Same limitation:
    mixed formatting inside the paragraph collapses to the first run.
    """
    value = str(text if text is not None else "").replace("\r\n", "\n").replace("\v", "\n")
    lines = value.split("\n")
    p = paragraph._p
    p_pr = copy.deepcopy(p.pPr) if p.pPr is not None else None
    end_pr = copy.deepcopy(p.endParaRPr) if p.endParaRPr is not None else None
    first_run = paragraph.runs[0] if paragraph.runs else None
    r_pr = copy.deepcopy(first_run._r.rPr) if first_run is not None and first_run._r.rPr is not None else None

    for child in list(p):
        p.remove(child)
    if p_pr is not None:
        p.append(p_pr)
    for index, line in enumerate(lines):
        if index > 0:
            paragraph.add_line_break()
        run = paragraph.add_run()
        run.text = line
        if r_pr is not None:
            run._r.insert(0, copy.deepcopy(r_pr))
    if end_pr is not None:
        p.append(end_pr)


def apply_text_style(shape_or_cell, payload: Dict[str, Any]) -> None:
    """Apply explicit character/paragraph style to all runs in a text frame."""
    tf = getattr(shape_or_cell, "text_frame", None)
    if tf is None:
        return
    alignment = str(payload.get("alignment") or "").upper()
    align_value = None
    if alignment:
        if alignment in PP_ALIGN.__members__:
            align_value = PP_ALIGN[alignment]
        elif alignment == "CENTER":
            align_value = PP_ALIGN.CENTER
    for paragraph in tf.paragraphs:
        if align_value is not None:
            try:
                paragraph.alignment = align_value
            except Exception:
                pass
        runs = list(paragraph.runs)
        if not runs:
            runs = []
        for run in runs:
            try:
                font = run.font
                if payload.get("font_name"):
                    font.name = str(payload["font_name"])
                if payload.get("font_size_pt") is not None:
                    font.size = Pt(float(payload["font_size_pt"]))
                if payload.get("bold") is not None:
                    font.bold = bool(payload["bold"])
                if payload.get("italic") is not None:
                    font.italic = bool(payload["italic"])
                if payload.get("color"):
                    font.color.rgb = RGBColor.from_string(str(payload["color"]).lstrip("#").upper())
            except Exception:
                continue


def _clamp_bbox(bbox: Dict[str, Any], slide_w: int, slide_h: int) -> Dict[str, int]:
    def value(*names: str) -> Optional[int]:
        for name in names:
            if bbox.get(name) is not None:
                try:
                    return int(round(float(bbox[name])))
                except (TypeError, ValueError):
                    return None
        return None

    x = value("x", "left")
    y = value("y", "top")
    w = value("w", "width")
    h = value("h", "height")
    # defaults only for ABSENT values; an explicit 0/negative w/h used to be
    # silently replaced by 70%/10% of the slide instead of being rejected
    if w is not None and w <= 0:
        raise PatchError("bbox width must be positive")
    if h is not None and h <= 0:
        raise PatchError("bbox height must be positive")
    x = 0 if x is None else x
    y = 0 if y is None else y
    w = int(slide_w * 0.7) if w is None else w
    h = int(slide_h * 0.1) if h is None else h
    w = max(1, w)
    h = max(1, h)
    x = max(0, min(x, slide_w - 1))
    y = max(0, min(y, slide_h - 1))
    w = max(1, min(w, slide_w - x))
    h = max(1, min(h, slide_h - y))
    return {"x": x, "y": y, "w": w, "h": h}


def _slide_body_style(slide) -> Dict[str, Any]:
    best = None
    best_len = -1
    for shape in slide.shapes:
        try:
            if not getattr(shape, "has_text_frame", False) or not shape.text.strip():
                continue
            length = len(shape.text)
            if length > best_len:
                best = shape
                best_len = length
        except Exception:
            continue
    return _font_style(best) if best is not None else {}


def _style_from_payload(payload: Dict[str, Any], slide) -> Dict[str, Any]:
    style = _slide_body_style(slide)
    if payload.get("font_name"):
        style["name"] = str(payload["font_name"])
    if payload.get("font_size_pt") is not None:
        try:
            style["size"] = Pt(float(payload["font_size_pt"]))
        except (TypeError, ValueError):
            pass
    if payload.get("bold") is not None:
        style["bold"] = bool(payload["bold"])
    if payload.get("italic") is not None:
        style["italic"] = bool(payload["italic"])
    if payload.get("color"):
        try:
            style["rgb"] = RGBColor.from_string(str(payload["color"]).lstrip("#").upper())
        except Exception:
            pass
    return style


def _add_textbox(slide, slide_w: int, slide_h: int, patch: Dict[str, Any]) -> Any:
    payload = patch.get("payload") or {}
    merged = {**patch, **payload}
    bbox = _clamp_bbox(merged.get("bbox_emu") or {}, slide_w, slide_h)
    text = patch.get("after")
    if text is None:
        text = payload.get("text", "")
    shape = slide.shapes.add_textbox(
        Emu(bbox["x"]), Emu(bbox["y"]), Emu(bbox["w"]), Emu(bbox["h"])
    )
    tf = shape.text_frame
    tf.word_wrap = True
    try:
        tf.auto_size = None
    except Exception:
        pass
    tf.text = ""
    first = tf.paragraphs[0]
    alignment = str(merged.get("alignment") or "").upper()
    try:
        if alignment in PP_ALIGN.__members__:
            first.alignment = PP_ALIGN[alignment]
    except Exception:
        pass
    style = _style_from_payload(merged, slide)
    if style.get("size") is None:
        style["size"] = Pt(18)
    last = first
    for index, line in enumerate(str(text or "").split("\n")):
        if index > 0:
            last = tf.add_paragraph()
        run = last.add_run()
        run.text = line
        _apply_run_style(run, style)
    return shape


def _remove_shape(shape) -> None:
    element = shape.element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


# ---------- v0.4：批量页操作 / 版式库 / 摘要页 / 图表 / SmartArt / 备注 / 链接 / 高亮 ----------

BATCH_SLIDE_OP_NAMES = {"duplicate_slide", "delete_slide", "move_slide"}

_PAGE_RANGE_RE = re.compile(r"^(\d+)\s*[-\u2013\u2014]\s*(\d+)$")


def parse_slide_spec(pages: Any, total_slides: int) -> List[int]:
    """页码选择器（1-based 页码）→ 去重升序的 0-based 索引。

    支持 "2-5"、"1,3,5"、"1-2,4" 与整数列表 [2, 3]；区间闭包含端点。
    与用户口中的「第 2-5 页」一致；内部再换算成 slide_index。
    """
    numbers: List[int] = []
    if isinstance(pages, str):
        for token in pages.split(","):
            token = token.strip()
            if not token:
                continue
            match = _PAGE_RANGE_RE.fullmatch(token)
            if match:
                low, high = int(match.group(1)), int(match.group(2))
                if low > high:
                    raise PatchError(f"页码区间起止颠倒：{token}")
                numbers.extend(range(low, high + 1))
            elif token.isdigit():
                numbers.append(int(token))
            else:
                raise PatchError(f"页码格式无效：{token!r}（支持 2-5 / 1,3,5）")
    elif isinstance(pages, (list, tuple)):
        for value in pages:
            if isinstance(value, bool):
                raise PatchError(f"页码无效：{value!r}")
            if isinstance(value, int):
                number = value
            elif isinstance(value, str) and value.strip().isdigit():
                number = int(value.strip())
            else:
                raise PatchError(f"页码无效：{value!r}")
            numbers.append(number)
    else:
        raise PatchError(f"pages 格式无效：{pages!r}（支持 '2-5' / '1,3,5' / [2,3]）")
    if not numbers:
        raise PatchError("pages 为空")
    unique = sorted(set(numbers))
    for number in unique:
        if number < 1 or number > total_slides:
            raise PatchError(f"页码超出范围：第 {number} 页（文稿共 {total_slides} 页）")
    return [number - 1 for number in unique]


LAYOUT_PRESETS = {"title", "two_col", "image_text", "data"}

LAYOUT_ALIASES = {
    "title": "title",
    "title_page": "title",
    "title_slide": "title",
    "cover": "title",
    "标题页": "title",
    "封面": "title",
    "two_col": "two_col",
    "two_column": "two_col",
    "twocolumn": "two_col",
    "two-column": "two_col",
    "comparison": "two_col",
    "两栏": "two_col",
    "双栏": "two_col",
    "对比页": "two_col",
    "image_text": "image_text",
    "image-text": "image_text",
    "imagetext": "image_text",
    "picture_text": "image_text",
    "图文": "image_text",
    "图片文字": "image_text",
    "图文页": "image_text",
    "data": "data",
    "metrics": "data",
    "数据页": "data",
    "数据": "data",
    "指标页": "data",
}


def canonical_layout(value: Any) -> Optional[str]:
    key = str(value or "").strip().lower()
    if not key:
        return None
    return LAYOUT_ALIASES.get(key)


_LAYOUT_CONTENT_KEYS = ("subtitle", "left", "right", "data", "image_base64")


def _add_layout_textbox(slide, slide_w: int, slide_h: int, x: float, y: float,
                        w: float, h: float, text: str, size_pt: float,
                        bold: bool = False, align: Optional[str] = None) -> Any:
    """按比例坐标（0..1）加一个版式文本框。"""
    box = slide.shapes.add_textbox(
        Emu(int(slide_w * x)), Emu(int(slide_h * y)),
        Emu(int(slide_w * w)), Emu(int(slide_h * h)),
    )
    tf = box.text_frame
    tf.word_wrap = True
    try:
        tf.auto_size = None
    except Exception:
        pass
    last = tf.paragraphs[0]
    for index, line in enumerate(str(text or "").split("\n")):
        if index > 0:
            last = tf.add_paragraph()
        if align in PP_ALIGN.__members__:
            last.alignment = PP_ALIGN[align]
        run = last.add_run()
        run.text = line
        run.font.size = Pt(size_pt)
        run.font.bold = bold
    return box


def _pick_title_shape(slide, merged: Dict[str, Any]):
    """版式重排时的标题对象：显式 shape_id 优先，否则最大字号/最靠上的文本。"""
    shape_id = str(merged.get("shape_id") or "").strip()
    if shape_id:
        shape = find_shape(slide, shape_id)
        if shape is None:
            raise PatchConflict(f"shape not found: {shape_id}")
        return shape
    best = None
    best_score = None
    for shape in _iter_shapes(slide.shapes):
        if not getattr(shape, "has_text_frame", False):
            continue
        try:
            text = shape.text or ""
        except Exception:
            continue
        if not text.strip():
            continue
        style = _font_style(shape)
        size = float(style["size"].pt) if style.get("size") else 0.0
        top = float(shape.top or 0)
        score = (-size, top)
        if best_score is None or score < best_score:
            best, best_score = shape, score
    return best


def _layout_content_shapes(slide, title_shape) -> List[Any]:
    """非标题的顶层文本形状（重排用）。"""
    out = []
    # python-pptx rebuilds shape proxies on every iteration — identity must be
    # checked on the underlying XML elements, never on the wrapper objects
    title_element = title_shape._element if title_shape is not None else None
    for shape in slide.shapes:
        if title_element is not None and shape._element is title_element:
            continue
        if getattr(shape, "has_text_frame", False):
            try:
                text = shape.text or ""
            except Exception:
                text = ""
            if text.strip():
                out.append(shape)
    return out


def _apply_layout_preset(slide, merged: Dict[str, Any], slide_w: int, slide_h: int) -> None:
    preset = canonical_layout(merged.get("layout") or merged.get("preset"))
    if preset is None:
        raise PatchError(
            f"未知版式：{merged.get('layout')!r}（支持 {'/'.join(sorted(LAYOUT_PRESETS))} 及其中文名）"
        )
    has_content = str(merged.get("title") or "").strip() != "" or any(
        merged.get(key) is not None for key in _LAYOUT_CONTENT_KEYS
    )
    if has_content:
        _layout_add_content(slide, preset, merged, slide_w, slide_h)
    else:
        _layout_rearrange(slide, preset, merged, slide_w, slide_h)


def _layout_add_content(slide, preset: str, merged: Dict[str, Any],
                        slide_w: int, slide_h: int) -> None:
    """内容模式：按版式新增标题/内容框（不动现有对象）。"""
    title = str(merged.get("title") or "").strip()
    if preset == "title":
        subtitle = merged.get("subtitle")
        if title:
            _add_layout_textbox(slide, slide_w, slide_h, 0.08, 0.30, 0.84, 0.16,
                                title, 32, bold=True, align="CENTER")
        if subtitle is not None:
            _add_layout_textbox(slide, slide_w, slide_h, 0.12, 0.48, 0.76, 0.10,
                                str(subtitle), 18, align="CENTER")
        return
    if preset == "two_col":
        if title:
            _add_layout_textbox(slide, slide_w, slide_h, 0.06, 0.06, 0.88, 0.12, title, 28, bold=True)
        left = merged.get("left")
        right = merged.get("right")
        if left is not None:
            _add_layout_textbox(slide, slide_w, slide_h, 0.06, 0.24, 0.40, 0.64, str(left), 16)
        if right is not None:
            _add_layout_textbox(slide, slide_w, slide_h, 0.54, 0.24, 0.40, 0.64, str(right), 16)
        return
    if preset == "image_text":
        if title:
            _add_layout_textbox(slide, slide_w, slide_h, 0.06, 0.06, 0.88, 0.12, title, 28, bold=True)
        text = merged.get("text")
        if text is not None:
            _add_layout_textbox(slide, slide_w, slide_h, 0.06, 0.24, 0.40, 0.64, str(text), 16)
        if merged.get("image_base64"):
            import io

            data = _decode_image_payload(merged)
            slide.shapes.add_picture(
                io.BytesIO(data),
                Emu(int(slide_w * 0.54)), Emu(int(slide_h * 0.22)),
                Emu(int(slide_w * 0.40)),
            )
        return
    # data 指标瓦片
    if title:
        _add_layout_textbox(slide, slide_w, slide_h, 0.06, 0.06, 0.88, 0.12, title, 28, bold=True)
    rows = merged.get("data")
    if isinstance(rows, list) and rows:
        tiles = [row for row in rows if isinstance(row, (list, tuple)) and len(row) >= 2][:6]
        if tiles:
            columns = max(1, min(3, 2 if len(tiles) > 2 else len(tiles)))
            per_col = (len(tiles) + columns - 1) // columns
            col_w = 0.88 / columns
            for index, row in enumerate(tiles):
                col = index // per_col
                row_i = index % per_col
                x = 0.06 + col * col_w
                y = 0.24 + row_i * (0.68 / max(1, per_col))
                _add_layout_textbox(slide, slide_w, slide_h, x + 0.01, y + 0.02,
                                    col_w - 0.06, 0.10, str(row[0]), 14)
                _add_layout_textbox(slide, slide_w, slide_h, x + 0.01, y + 0.14,
                                    col_w - 0.06, 0.16, str(row[1]), 26, bold=True)


def _layout_rearrange(slide, preset: str, merged: Dict[str, Any],
                      slide_w: int, slide_h: int) -> None:
    """重排模式：把现有对象按版式归位（不增删对象、不改文字）。"""
    title_shape = _pick_title_shape(slide, merged)
    if preset == "title":
        # 标题页：全部文本水平居中（标题最显眼，正文作为副题同样居中）
        moved = False
        for shape in _iter_shapes(slide.shapes):
            if not getattr(shape, "has_text_frame", False):
                continue
            try:
                text = shape.text or ""
            except Exception:
                continue
            if not text.strip():
                continue
            _pin_inherited_box(shape)
            shape.left = Emu(max(0, (slide_w - int(shape.width or 0)) // 2))
            moved = True
        if not moved:
            raise PatchError("页面上没有可作为标题的文本对象")
        if title_shape is not None:
            _pin_inherited_box(title_shape)
            title_shape.top = Emu(int(slide_h * 0.08))
        return
    if preset == "two_col":
        if title_shape is not None:
            _pin_inherited_box(title_shape)
            title_shape.left = Emu(int(slide_w * 0.06))
            title_shape.top = Emu(int(slide_h * 0.06))
            title_shape.width = Emu(int(slide_w * 0.88))
        bodies = _layout_content_shapes(slide, title_shape)
        for index, shape in enumerate(bodies[:2]):
            _pin_inherited_box(shape)
            col = 0 if index == 0 else 1
            shape.left = Emu(int(slide_w * (0.06 if col == 0 else 0.54)))
            shape.top = Emu(int(slide_h * 0.24))
            shape.width = Emu(int(slide_w * 0.40))
        return
    if preset == "image_text":
        pictures = [s for s in slide.shapes if str(getattr(s, "shape_type", "")) == "PICTURE (13)"]
        for shape in pictures:
            _pin_inherited_box(shape)
            new_w = int(slide_w * 0.40)
            old_w = int(shape.width or 0)
            old_h = int(shape.height or 0)
            shape.width = Emu(new_w)
            if old_w > 0 and old_h > 0:
                shape.height = Emu(int(old_h * new_w / old_w))
            shape.left = Emu(int(slide_w * 0.54))
            shape.top = Emu(int(slide_h * 0.22))
        if title_shape is not None:
            _pin_inherited_box(title_shape)
            title_shape.left = Emu(int(slide_w * 0.06))
            title_shape.top = Emu(int(slide_h * 0.06))
            title_shape.width = Emu(int(slide_w * 0.42))
        for shape in _layout_content_shapes(slide, title_shape)[:1]:
            _pin_inherited_box(shape)
            shape.left = Emu(int(slide_w * 0.06))
            shape.top = Emu(int(slide_h * 0.24))
            shape.width = Emu(int(slide_w * 0.42))
        return
    # data：居中主要数据对象（表格/图表，否则最大文本框）
    target = None
    for shape in slide.shapes:
        if getattr(shape, "has_table", False) or getattr(shape, "has_chart", False):
            target = shape
            break
    if target is None:
        bodies = _layout_content_shapes(slide, None)
        target = bodies[0] if bodies else None
    if target is None and title_shape is not None:
        target = title_shape
    if target is None:
        raise PatchError("页面上没有可居中的内容对象")
    _pin_inherited_box(target)
    target.left = Emu(max(0, (slide_w - int(target.width or 0)) // 2))


def _deck_slide_titles(prs, n_orig: int) -> List[str]:
    """每页的标题候选（最大字号/最靠上的非空文本），用于自动目录。"""
    titles: List[str] = []
    for index in range(n_orig):
        title_shape = _pick_title_shape(prs.slides[index], {})
        text = ""
        if title_shape is not None:
            text = str(title_shape.text or "").strip().split("\n", 1)[0][:60]
        titles.append(text or f"第 {index + 1} 页")
    return titles


def _build_summary_slide(prs, title: str, items: List[str]) -> Any:
    """创建目录/摘要页（追加到末尾，由调用方移动到位）。"""
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    slide = prs.slides.add_slide(
        prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[0]
    )
    _dedupe_slide_partname(slide)
    _add_layout_textbox(slide, slide_w, slide_h, 0.08, 0.08, 0.84, 0.14,
                        title, 30, bold=True, align="CENTER")
    lines = []
    for index, item in enumerate(items, start=1):
        text = str(item).strip()
        if not text:
            continue
        numbered = text if re.match(r"^[0-9一二三四五六七八九十]+[、.．]", text) else f"{index}. {text}"
        lines.append(numbered)
    _add_layout_textbox(slide, slide_w, slide_h, 0.12, 0.28, 0.76, 0.62, "\n".join(lines), 18)
    return slide


def _set_slide_notes(slide, text: str) -> None:
    slide.notes_slide.notes_text_frame.text = str(text or "")


# ---------- v0.6 #6：原生图表创建 ----------

# add_chart 支持的类型（含中文别名）——全部是 PowerPoint 原生 chart part，
# 双击可改数据（对标 ppt-master「真图表，不是贴图」）
_CHART_TYPE_ALIASES = {
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar_chart": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "柱状图": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "柱形图": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar_h": XL_CHART_TYPE.BAR_CLUSTERED,
    "bar_horizontal": XL_CHART_TYPE.BAR_CLUSTERED,
    "horizontal_bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "条形图": XL_CHART_TYPE.BAR_CLUSTERED,
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "line_chart": XL_CHART_TYPE.LINE_MARKERS,
    "折线图": XL_CHART_TYPE.LINE_MARKERS,
    "pie": XL_CHART_TYPE.PIE,
    "pie_chart": XL_CHART_TYPE.PIE,
    "饼图": XL_CHART_TYPE.PIE,
    "area": XL_CHART_TYPE.AREA,
    "area_chart": XL_CHART_TYPE.AREA,
    "面积图": XL_CHART_TYPE.AREA,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
    "donut": XL_CHART_TYPE.DOUGHNUT,
    "环形图": XL_CHART_TYPE.DOUGHNUT,
    "圆环图": XL_CHART_TYPE.DOUGHNUT,
}
MAX_CHART_SERIES = 12
MAX_CHART_POINTS = 500


def _add_native_chart(slide, merged: Dict[str, Any], slide_w: int, slide_h: int) -> Any:
    """在页面上加一个原生图表 graphicFrame（PowerPoint 可双击改数据的 chart part）。"""
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_LEGEND_POSITION

    raw_type = str(merged.get("chart_type") or merged.get("kind") or merged.get("type") or "").strip().lower()
    chart_type = _CHART_TYPE_ALIASES.get(raw_type)
    if chart_type is None:
        raise PatchError(
            f"chart_type 不支持：{raw_type or '空'}（可选 column/bar/bar_h/line/pie/area/doughnut，即柱状/条形/折线/饼/面积/环形图）"
        )
    series_spec = merged.get("series")
    if not isinstance(series_spec, list) or not series_spec:
        raise PatchError("add_chart 需要 series 列表（如 [{'name':'营收','values':[1,2]}]）")
    if len(series_spec) > MAX_CHART_SERIES:
        raise PatchError(f"series 过多（最多 {MAX_CHART_SERIES} 个）")
    pie_restricted = chart_type in (XL_CHART_TYPE.PIE, XL_CHART_TYPE.DOUGHNUT)
    if pie_restricted and len(series_spec) > 1:
        raise PatchError("饼图/环形图只支持一个 series（多余系列不会被渲染）")
    categories_raw = merged.get("categories")
    if categories_raw is None:
        categories_raw = []
    if not isinstance(categories_raw, list):
        raise PatchError("categories 必须是列表")
    if len(categories_raw) > MAX_CHART_POINTS:
        raise PatchError(f"categories 过多（最多 {MAX_CHART_POINTS} 个）")

    data = CategoryChartData()
    data.categories = [str(value) for value in categories_raw]
    for position, entry in enumerate(series_spec, start=1):
        if not isinstance(entry, dict):
            raise PatchError("series 每项需要是对象（name/values）")
        raw_values = entry.get("values")
        if not isinstance(raw_values, list) or not raw_values:
            raise PatchError(f"series '{entry.get('name', '')}' 缺少 values 数值列表")
        if len(raw_values) > MAX_CHART_POINTS:
            raise PatchError(f"series '{entry.get('name', '')}' 数据点过多（最多 {MAX_CHART_POINTS}）")
        try:
            values = [float(value) for value in raw_values]
        except (TypeError, ValueError):
            raise PatchError(f"series '{entry.get('name', '')}' 的 values 必须是数值列表") from None
        if len(values) != len(categories_raw):
            raise PatchError(
                f"系列「{entry.get('name', '')}」的值数量（{len(values)}）"
                f"与类目数量（{len(categories_raw)}）不一致"
            )
        data.add_series(str(entry.get("name") or f"系列{position}"), values)

    # bbox 缺省：横向居中 70% × 上部留白后的 60%（标题区以下）
    bbox = dict(merged.get("bbox_emu") or {})
    for key, ratio in (("x", 0.15), ("y", 0.2), ("w", 0.7), ("h", 0.6)):
        if bbox.get(key) is None:
            bbox[key] = int(slide_w * ratio) if key in ("x", "w") else int(slide_h * ratio)
    box = _clamp_bbox(bbox, slide_w, slide_h)
    frame = slide.shapes.add_chart(
        chart_type, Emu(box["x"]), Emu(box["y"]), Emu(box["w"]), Emu(box["h"]), data
    )
    chart = frame.chart
    title = str(merged.get("title") or "").strip()
    if title:
        chart.has_title = True
        chart.chart_title.text_frame.text = title
    else:
        chart.has_title = False
    legend = merged.get("legend")
    if legend is None:
        legend = len(series_spec) > 1  # 多系列缺省显示图例，单系列省空间
    chart.has_legend = bool(legend)
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    return frame


# ---------- 图表数据编辑 ----------

def _apply_edit_chart(chart, merged: Dict[str, Any]) -> None:
    from pptx.chart.data import CategoryChartData

    categories = merged.get("categories")
    series_spec = merged.get("series")
    if not isinstance(series_spec, list) or not series_spec:
        raise PatchError("edit_chart 需要 series 列表（如 [{'name':'营收','values':[1,2]}]）")
    try:
        current_categories = [str(value) for value in chart.plots[0].categories]
    except Exception:
        current_categories = []
    current: List[Dict[str, Any]] = []
    for series in chart.series:
        try:
            values = [float(value) for value in series.values]
        except (TypeError, ValueError):
            values = []
        current.append({"name": str(series.name or ""), "values": values})
    # categories 一并给出 = 重写整张数据表（系列全量替换）；只给 series = 按名合并
    full_replace = isinstance(categories, list) and bool(categories)
    new_categories = [str(value) for value in categories] if full_replace else current_categories
    result: List[Dict[str, Any]] = [] if full_replace else [dict(entry) for entry in current]
    for position, entry in enumerate(series_spec):
        if not isinstance(entry, dict):
            raise PatchError("series 每项需要是对象")
        # name 可省略：按提交位置更新对应系列的数值
        name = str(entry.get("name") or "").strip()
        raw_values = entry.get("values")
        if raw_values is None:
            values = None
        else:
            if not isinstance(raw_values, list):
                raise PatchError(f"series '{name}' 的 values 必须是列表")
            try:
                values = [float(value) for value in raw_values]
            except (TypeError, ValueError):
                raise PatchError(f"series '{name}' 的 values 含非数值")
        target = next((i for i, item in enumerate(result) if name and item["name"] == name), None)
        if target is None and position < len(result):
            target = position  # 同名找不到时按提交顺序对位（改名/换数据）
        if target is None:
            if not name:
                raise PatchError(f"series[{position}] 需要 name（或对位到已有系列）")
            result.append({"name": name, "values": values or []})
        else:
            if name:
                result[target]["name"] = name
            if values is not None:
                result[target]["values"] = values
    for item in result:
        if len(item["values"]) != len(new_categories):
            raise PatchError(
                f"系列「{item['name']}」的值数量（{len(item['values'])}）"
                f"与类目数量（{len(new_categories)}）不一致"
            )
    data = CategoryChartData()
    data.categories = new_categories
    for item in result:
        data.add_series(item["name"], tuple(item["values"]))
    try:
        chart.replace_data(data)
    except Exception as exc:  # 外部数据源 / XY 等不支持重写的图表
        raise PatchError(f"图表数据写入失败（不支持的数据源或图表类型）：{exc}") from exc


# ---------- SmartArt 编辑 ----------

SMARTART_NODE_ID_RE = re.compile(r"^(s(\d+)_id\d+)_n(\d+)$")


def _apply_smartart_edit(prs, patch: Dict[str, Any], match, shape_id: str) -> int:
    from services import smartart as smartart_mod

    frame_id, slide_index, node_index = match.group(1), int(match.group(2)), int(match.group(3))
    if slide_index < 0 or slide_index >= len(prs.slides):
        raise PatchError(f"slide_index out of range: {slide_index}")
    slide = prs.slides[slide_index]
    shape = find_shape(slide, frame_id)
    if shape is None:
        raise PatchConflict(f"shape not found: {frame_id}")
    info = smartart_mod.find_frame_data(shape, slide)
    if info is None or info.get("data_part") is None:
        raise PatchError(f"对象不是 SmartArt：{frame_id}")
    payload = patch.get("payload") or {}
    after = patch.get("after")
    if after is None:
        after = payload.get("text")
    if after is None:
        raise PatchError("编辑 SmartArt 节点需要 after 新文本")
    text = str(after)
    if len(text) > MAX_PATCH_TEXT_CHARS:
        raise PatchError(f"after too long (max {MAX_PATCH_TEXT_CHARS} chars)")
    data_part = info["data_part"]
    old_texts = smartart_mod.node_texts(data_part.blob)
    if node_index < 0 or node_index >= len(old_texts):
        raise PatchError(f"SmartArt 节点不存在：{shape_id}（共 {len(old_texts)} 个文本节点）")
    old_text = old_texts[node_index]
    _validate_before(patch, old_text, shape_id)
    new_blob = smartart_mod.set_node_text(data_part.blob, node_index, text)
    if new_blob is None:
        raise PatchError("SmartArt 节点写入失败")
    smartart_mod.write_part(data_part, new_blob)
    drawing_part = info.get("drawing_part")
    if drawing_part is not None and old_text and old_text != text:
        drawn, _count = smartart_mod.replace_text(drawing_part.blob, old_text, text)
        if drawn is not None:
            smartart_mod.write_part(drawing_part, drawn)
    return slide_index


def _apply_smartart_find_replace(slide, shape, merged: Dict[str, Any]) -> int:
    from services import smartart as smartart_mod

    info = smartart_mod.find_frame_data(shape, slide)
    if info is None or info.get("data_part") is None:
        raise PatchError(f"对象不是 SmartArt：{merged.get('shape_id')}")
    find = str(merged.get("find") or "")
    replace = str(merged.get("replace") if merged.get("replace") is not None else "")
    if not find:
        raise PatchError("edit_smartart 需要 find")
    if len(find) > 500 or len(replace) > 2000:
        raise PatchError("find/replace 过长")
    data_part = info["data_part"]
    new_blob, count = smartart_mod.replace_text(data_part.blob, find, replace)
    if count == 0:
        raise PatchError(f"SmartArt 中未找到要替换的文字：「{find}」")
    smartart_mod.write_part(data_part, new_blob)
    drawing_part = info.get("drawing_part")
    if drawing_part is not None:
        drawn, _drawn_count = smartart_mod.replace_text(drawing_part.blob, find, replace)
        if drawn is not None:
            smartart_mod.write_part(drawing_part, drawn)
    return count


# ---------- 超链接 ----------

HYPERLINK_SCHEMES = ("http://", "https://", "mailto:")


def _normalize_url(url: Any) -> str:
    text = str(url or "").strip()
    if not text:
        raise PatchError("url 不能为空")
    if not text.lower().startswith(HYPERLINK_SCHEMES):
        raise PatchError("仅支持 http/https/mailto 超链接")
    if len(text) > 2000:
        raise PatchError("url 过长（最多 2000 字符）")
    return text


def _iter_runs(shape):
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            yield run


def _apply_set_hyperlink(shape, merged: Dict[str, Any]) -> None:
    if not getattr(shape, "has_text_frame", False):
        raise PatchError(f"shape 没有文本：{merged.get('shape_id')}")
    url = _normalize_url(merged.get("url"))
    needle = merged.get("text")
    if needle is None:
        needle = merged.get("find")
    needle_text = str(needle) if needle is not None else None
    linked = 0
    for run in _iter_runs(shape):
        if needle_text is not None and needle_text not in (run.text or ""):
            continue
        try:
            run.hyperlink.address = url
            linked += 1
        except Exception:
            continue
    if linked == 0:
        if needle_text is not None:
            raise PatchError(f"未找到要加链接的文字：「{needle_text}」")
        raise PatchError("对象上没有可加链接的文字")


def _apply_remove_hyperlink(shape) -> None:
    if not getattr(shape, "has_text_frame", False):
        raise PatchError("shape 没有文本，无法清除链接")
    cleared = 0
    for run in _iter_runs(shape):
        try:
            if run.hyperlink.address:
                run.hyperlink.address = None
                cleared += 1
        except Exception:
            continue
    if cleared == 0:
        raise PatchError("对象上没有超链接")


# ---------- 查找高亮 ----------

_HIGHLIGHT_TAIL_TAGS = tuple(
    qn(tag) for tag in (
        "a:latin", "a:ea", "a:cs", "a:sym", "a:hlinkClick",
        "a:hlinkMouseOver", "a:rtl", "a:extLst",
    )
)


def _set_run_highlight(rPr, color: str) -> None:
    """a:rPr/a:highlight/a:srgbClr；按 schema 放在字体/链接声明之前。"""
    highlight = rPr.find(qn("a:highlight"))
    if highlight is None:
        highlight = rPr.makeelement(qn("a:highlight"), {})
        srgb = rPr.makeelement(qn("a:srgbClr"), {"val": color})
        highlight.append(srgb)
        anchor_index = len(rPr)
        for index, child in enumerate(rPr):
            if child.tag in _HIGHLIGHT_TAIL_TAGS:
                anchor_index = index
                break
        rPr.insert(anchor_index, highlight)
    else:
        srgb = highlight.find(qn("a:srgbClr"))
        if srgb is None:
            srgb = highlight.makeelement(qn("a:srgbClr"), {})
            highlight.append(srgb)
        srgb.set("val", color)


def _split_run_with_highlight(paragraph, run, find: str, color: str) -> int:
    """把 run 按 find 切分，命中段加高亮；返回命中次数。前后片段保留原样式。"""
    text = run.text or ""
    if find not in text:
        return 0
    r = run._r
    parent = r.getparent()
    if parent is None:
        return 0
    segments = []
    rest = text
    while find in rest:
        head, rest = rest.split(find, 1)
        if head:
            segments.append((head, False))
        segments.append((find, True))
    if rest:
        segments.append((rest, False))
    anchor = r
    hits = 0
    for seg_text, highlighted in segments:
        new_r = copy.deepcopy(r)
        rPr = new_r.find(qn("a:rPr"))
        if rPr is None:
            rPr = new_r.makeelement(qn("a:rPr"), {})
            new_r.insert(0, rPr)
        if highlighted:
            _set_run_highlight(rPr, color)
            hits += 1
        t = new_r.find(qn("a:t"))
        if t is None:
            t = new_r.makeelement(qn("a:t"), {})
            new_r.append(t)
        t.text = seg_text
        anchor.addnext(new_r)
        anchor = new_r
    parent.remove(r)
    return hits


def _op_highlight_text(prs, merged: Dict[str, Any], n_orig: int) -> Set[int]:
    find = str(merged.get("find") or "")
    color = _bg_color(merged.get("color") or "FFFF00", "color")
    shape_id = str(merged.get("shape_id") or "").strip()
    if not find and not shape_id:
        raise PatchError("highlight_text 需要 find（或 shape_id 高亮整个对象）")
    all_slides = list(prs.slides)
    containers = []  # (slide_index, text 目标)
    if shape_id:
        parsed = parse_shape_id(shape_id)
        if not parsed:
            raise PatchError(f"invalid shape_id: {shape_id!r}")
        slide_index = parsed[0]
        if slide_index < 0 or slide_index >= n_orig:
            raise PatchError(f"slide_index out of range: {slide_index}")
        shape = find_shape(prs.slides[slide_index], shape_id)
        if shape is None:
            raise PatchConflict(f"shape not found: {shape_id}")
        if not getattr(shape, "has_text_frame", False):
            raise PatchError(f"shape 没有文本：{shape_id}")
        containers.append((slide_index, shape))
    else:
        slides = _resolve_bulk_slides(prs, merged, n_orig)
        for slide in slides:
            index = all_slides.index(slide)
            for target in _iter_text_targets(slide):
                containers.append((index, target))
    total = 0
    touched: Set[int] = set()
    for index, target in containers:
        changed = 0
        for paragraph in target.text_frame.paragraphs:
            if find:
                for run in list(paragraph.runs):
                    changed += _split_run_with_highlight(paragraph, run, find, color)
            else:
                for run in paragraph.runs:
                    if run.text:
                        _set_run_highlight(run._r.get_or_add_rPr(), color)
                        changed += 1
        if changed:
            touched.add(index)
        total += changed
    if total == 0:
        raise PatchError(f"未找到要高亮的文字：「{find}」" if find else "对象上没有文字可高亮")
    return touched


def _expand_batch_slide_ops(patch: Dict[str, Any], n_orig: int) -> List[Dict[str, Any]]:
    """batch_slide_ops → 逐页的基础页级操作（0-based、副本紧随原页）。

    op 可为字符串（duplicate_slide/delete_slide）或带 $page 占位符的模板。
    """
    payload = patch.get("payload") or {}
    merged = {**patch, **payload}
    op_spec = merged.get("op")
    if isinstance(op_spec, str):
        inner = _canonical_action({"action": op_spec})
        template: Dict[str, Any] = {}
    elif isinstance(op_spec, dict):
        template = dict(op_spec)
        inner = _canonical_action(template)
    else:
        raise PatchError("batch_slide_ops 需要 op（duplicate_slide / delete_slide）")
    if inner not in BATCH_SLIDE_OP_NAMES:
        raise PatchError(f"batch_slide_ops 暂不支持 {inner}（仅 duplicate_slide/delete_slide/move_slide）")
    pages = merged.get("pages", merged.get("slides"))
    indices = parse_slide_spec(pages, n_orig)
    expanded: List[Dict[str, Any]] = []
    for index in indices:
        sub = dict(template)
        for key, value in list(sub.items()):
            if isinstance(value, str) and value.strip() == "$page":
                sub[key] = index
        if inner == "duplicate_slide":
            sub.setdefault("source_slide", index)
            sub.setdefault("position", index + 1)
        elif inner == "delete_slide":
            sub.setdefault("slide", index)
        else:  # move_slide：按相对位移平移（0 基页码，夹在有效范围内）
            shift = merged.get("shift", sub.get("shift"))
            if shift is None:
                raise PatchError("batch move_slide 需要 shift（相对位移，如 1 或 -1）")
            try:
                shift = int(shift)
            except (TypeError, ValueError):
                raise PatchError("shift 必须是整数")
            target = max(0, min(n_orig - 1, index + shift))
            if target == index:
                continue  # 位移为零：无操作
            sub.setdefault("slide", index)
            sub["to"] = target
        sub["action"] = inner
        expanded.append(sub)
    return expanded


MAX_PATCH_TEXT_CHARS = 20000
MAX_PATCH_IMAGE_B64_CHARS = 41 * 1024 * 1024  # ≈30 MB binary after base64
FUZZY_BEFORE_MAX_CHARS = 10000


def _validate_patch_sizes(patch: Dict[str, Any]) -> None:
    """Direct /apply uploads bypass the agent's own caps; bound the strings so a
    hostile patch list can't force quadratic CPU or huge text into the PPTX."""
    def _check(value: Any, label: str) -> None:
        if not isinstance(value, str):
            return
        if label.endswith("image_base64"):
            if len(value) > MAX_PATCH_IMAGE_B64_CHARS:
                raise PatchError("payload.image_base64 too large (max ~30 MB)")
            return
        if len(value) > MAX_PATCH_TEXT_CHARS:
            raise PatchError(f"{label} too long (max {MAX_PATCH_TEXT_CHARS} chars)")

    for key in ("before", "after", "text", "find", "replace", "url"):
        _check(patch.get(key), key)
    payload = patch.get("payload")
    if isinstance(payload, dict):
        for key, value in payload.items():
            _check(value, f"payload.{key}")


def _validate_before(patch: Dict[str, Any], current_text: str, shape_id: str) -> None:
    before = patch.get("before")
    if before is None or not str(before).strip():
        return
    if normalize_text(before) == normalize_text(current_text):
        return
    # SequenceMatcher is quadratic; only worth it for realistically-sized texts
    if len(before) <= FUZZY_BEFORE_MAX_CHARS:
        ratio = difflib.SequenceMatcher(None, normalize_text(before), normalize_text(current_text)).ratio()
        if ratio < 0.9:
            raise PatchConflict(
                f"shape {shape_id} changed on the server; refresh and retry"
                f"（对象 {shape_id} 的原文已变化，请刷新后重试）"
            )
    else:
        raise PatchConflict(
            f"shape {shape_id} changed on the server; refresh and retry"
            f"（对象 {shape_id} 的原文已变化，请刷新后重试）"
        )


def _own_xfrm(element):
    """The shape's own `a:xfrm`; None when its box is inherited from the layout."""
    for container_tag in ("p:spPr", "p:grpSpPr"):
        container = element.find(qn(container_tag))
        if container is not None:
            xfrm = container.find(qn("a:xfrm"))
            if xfrm is not None:
                return xfrm
    return element.find(qn("p:xfrm"))  # graphicFrame


def _pin_inherited_box(shape) -> None:
    """Write a shape's inherited box as an explicit a:xfrm before a coordinate is set.

    Placeholders usually carry no a:xfrm and inherit position and size from
    their layout. python-pptx resolves those for reads, but assigning e.g.
    `.left` creates an a:xfrm holding just that value, so the shape snaps to
    y=0 (or x=0). Writing all four resolved values first keeps the axes that
    are not being edited where they render.
    """
    xfrm = _own_xfrm(shape._element)
    if xfrm is not None and xfrm.find(qn("a:off")) is not None and xfrm.find(qn("a:ext")) is not None:
        return
    left, top, width, height = shape.left, shape.top, shape.width, shape.height
    if None in (left, top, width, height):
        return
    box = (Emu(int(left)), Emu(int(top)), Emu(int(width)), Emu(int(height)))
    shape.left, shape.top, shape.width, shape.height = box


def _apply_geometry(shape, bbox: Dict[str, Any], slide_w: int, slide_h: int) -> None:
    # a placeholder inherits its box; pin it before the first coordinate write
    _pin_inherited_box(shape)
    clamped = _clamp_bbox(bbox, slide_w, slide_h)
    if any(bbox.get(k) is not None for k in ("x", "left")):
        shape.left = Emu(clamped["x"])
    if any(bbox.get(k) is not None for k in ("y", "top")):
        shape.top = Emu(clamped["y"])
    if any(bbox.get(k) is not None for k in ("w", "width")):
        shape.width = Emu(clamped["w"])
    if any(bbox.get(k) is not None for k in ("h", "height")):
        shape.height = Emu(clamped["h"])


def _apply_one(prs, patch: Dict[str, Any], seen: Set[str]) -> int:
    action = _canonical_action(patch)

    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    payload = patch.get("payload") or {}
    merged = {**patch, **payload}

    if action == "add_textbox":
        try:
            slide_index = int(patch.get("slide_index"))
        except (TypeError, ValueError):
            raise PatchError("slide_index is required for add_textbox")
        if slide_index < 0 or slide_index >= len(prs.slides):
            raise PatchError(f"slide_index out of range: {slide_index}")
        _add_textbox(prs.slides[slide_index], slide_w, slide_h, patch)
        return slide_index

    if action == "add_chart":
        try:
            slide_index = int(merged.get("slide_index"))
        except (TypeError, ValueError):
            raise PatchError("slide_index is required for add_chart")
        if slide_index < 0 or slide_index >= len(prs.slides):
            raise PatchError(f"slide_index out of range: {slide_index}")
        _add_native_chart(prs.slides[slide_index], merged, slide_w, slide_h)
        return slide_index

    if action in ("add_shape", "add_line", "group_objects", "chart_from_table"):
        # v0.7 #1：按页定位的新增类操作（不依赖 shape_id；新对象的 id 记进 patch.meta，
        # 调用方下一轮可拿着它继续编辑——页级操作之后 id 才会重编号）
        try:
            slide_index = int(merged.get("slide_index"))
        except (TypeError, ValueError):
            raise PatchError(f"{action} 需要 slide_index（0-based 页码）")
        if slide_index < 0 or slide_index >= len(prs.slides):
            raise PatchError(f"slide_index out of range: {slide_index}")
        slide = prs.slides[slide_index]
        if action == "add_shape":
            _apply_add_shape(patch, merged, slide, slide_index)
        elif action == "add_line":
            _apply_add_line(patch, merged, slide, slide_index)
        elif action == "group_objects":
            _apply_group_objects(patch, merged, slide, slide_index)
        else:
            _apply_chart_from_table(patch, merged, slide, slide_index)
        return slide_index

    if action == "slide_background":
        payload = patch.get("payload") or {}
        merged = {**patch, **payload}
        try:
            slide_index = int(merged.get("slide_index"))
        except (TypeError, ValueError):
            raise PatchError("slide_background requires slide_index")
        if slide_index < 0 or slide_index >= len(prs.slides):
            raise PatchError(f"slide_index out of range: {slide_index}")
        _apply_slide_background(prs.slides[slide_index], merged)
        return slide_index

    if action == "apply_layout":
        try:
            slide_index = int(merged.get("slide_index"))
        except (TypeError, ValueError):
            raise PatchError("apply_layout requires slide_index")
        if slide_index < 0 or slide_index >= len(prs.slides):
            raise PatchError(f"slide_index out of range: {slide_index}")
        _apply_layout_preset(prs.slides[slide_index], merged, slide_w, slide_h)
        return slide_index

    if action == "edit_notes":
        items = merged.get("items")
        if not isinstance(items, list):
            notes_list = merged.get("notes")
            if isinstance(notes_list, list):
                items = notes_list
        if isinstance(items, list) and items:
            touched_indices: Set[int] = set()
            for entry in items:
                if not isinstance(entry, dict):
                    raise PatchError("edit_notes.items 每项需要 {slide_index, text}")
                try:
                    item_index = int(entry.get("slide_index"))
                except (TypeError, ValueError):
                    raise PatchError("edit_notes.items[].slide_index 无效")
                if item_index < 0 or item_index >= len(prs.slides):
                    raise PatchError(f"edit_notes slide_index out of range: {item_index}")
                text = entry.get("text")
                if text is None:
                    text = entry.get("after")
                _set_slide_notes(prs.slides[item_index], "" if text is None else str(text))
                touched_indices.add(item_index)
            # v0.6 #2：返回整组触达页（此前只回最后一页，passthrough 会把
            # 其余页的 notes 用原字节还原掉——批量备注静默丢失）
            return touched_indices
        try:
            slide_index = int(merged.get("slide_index"))
        except (TypeError, ValueError):
            raise PatchError("edit_notes requires slide_index")
        if slide_index < 0 or slide_index >= len(prs.slides):
            raise PatchError(f"slide_index out of range: {slide_index}")
        text = merged.get("text")
        if text is None:
            text = patch.get("after")
        _set_slide_notes(prs.slides[slide_index], "" if text is None else str(text))
        return slide_index

    shape_id = str(patch.get("shape_id") or "")
    sa_match = SMARTART_NODE_ID_RE.fullmatch(shape_id)
    if sa_match:
        if action in ("paragraph_format", "set_text_fit"):
            # SmartArt 文本在 diagram data part 里，没有可直接排版的 TextFrame
            raise PatchError(f"{action} 不支持 SmartArt 节点：{shape_id} 没有可直接排版的文本框")
        return _apply_smartart_edit(prs, patch, sa_match, shape_id)
    cell_ref = parse_cell_id(shape_id)
    parsed = parse_shape_id(shape_id)
    if cell_ref:
        parsed = parse_shape_id(cell_ref[0])
    if not parsed:
        raise PatchError(f"invalid shape_id: {shape_id!r}")
    slide_index = parsed[0]
    if slide_index < 0 or slide_index >= len(prs.slides):
        raise PatchError(f"slide_index out of range: {slide_index}")
    payload_slide = patch.get("slide_index")
    try:
        payload_num = int(payload_slide) if payload_slide is not None else None
    except (TypeError, ValueError):
        payload_num = None
    if payload_num is not None and payload_num != slide_index:
        # PatchError subclasses ValueError — the comparison must live outside
        # the int-parse try/except or it would swallow itself
        raise PatchError(
            f"slide_index {payload_slide} does not match shape_id target slide {slide_index}"
        )
    text_action = action in ("edit", "clear", "delete_textbox")
    if text_action and shape_id in seen:
        raise PatchError(f"duplicate patch for {shape_id}")
    if text_action:
        seen.add(shape_id)

    slide = prs.slides[slide_index]
    style_payload = merged.get("style") if isinstance(merged.get("style"), dict) else merged

    if cell_ref:
        cell = find_table_cell(slide, shape_id)
        if cell is None:
            raise PatchConflict(f"table cell not found: {shape_id}")
        current = cell.text or ""
        if action == "clear":
            _validate_before(patch, current, shape_id)
            set_text_preserving_style(cell, "")
            return slide_index
        if action == "paragraph_format":
            # v0.7 #2：段落属性（a:pPr）对表格单元格同样生效
            _apply_paragraph_format(patch, merged, cell.text_frame)
            return slide_index
        if action == "set_text_fit":
            # 引擎虽接受 cell.text_frame，但表格的垂直对齐/内边距由 a:tcPr 决定，
            # 往单元格 txBody 的 bodyPr 写 anchor/内边距 PowerPoint 不认——明确拒绝
            raise PatchError(
                f"set_text_fit 不支持表格单元格：{shape_id}"
                "（表格的垂直对齐/内边距由单元格属性 a:tcPr 决定，bodyPr 不生效）"
            )
        if action in ("set_shape_style", "edit_picture", "ungroup"):
            # v0.7：单元格 id 落到这里时给一句人话，而不是 'unsupported action for table cell'
            hint = "；表格样式请用 table_style" if action == "set_shape_style" else "；请确认 shape_id 指向的对象类型"
            raise PatchError(f"{action} 不支持表格单元格：{shape_id}{hint}")
        if action == "table_style":
            # v0.7：表格样式作用于整表，单元格 id 也接受——解析到它所在的表格
            _apply_table_style(patch, merged, find_shape(slide, cell_ref[0]), cell_ref[0])
            return slide_index
        if action not in ("edit", "style"):
            raise PatchError(f"unsupported action for table cell: {action}")
        _validate_before(patch, current, shape_id)
        text = patch.get("after")
        if text is None:
            text = payload.get("text")
        if text is not None:
            set_text_preserving_style(cell, text)
        apply_text_style(cell, style_payload)
        return slide_index

    shape = find_shape(slide, shape_id)
    if shape is None:
        raise PatchConflict(f"shape not found: {shape_id}")
    grouped = bool(getattr(shape, "shape_type", None) == 6)
    if action == "edit_chart":
        if not getattr(shape, "has_chart", False):
            raise PatchError(f"shape 不是图表对象：{shape_id}")
        _apply_edit_chart(shape.chart, merged)
        return slide_index
    if action == "edit_smartart":
        _apply_smartart_find_replace(slide, shape, merged)
        return slide_index
    if action == "set_hyperlink":
        _apply_set_hyperlink(shape, merged)
        return slide_index
    if action == "set_alt_text":
        _apply_set_alt_text(shape, merged)
        return slide_index
    if action == "remove_hyperlink":
        _apply_remove_hyperlink(shape)
        return slide_index
    if action == "replace_image":
        flag = merged.get("all_occurrences")
        if isinstance(flag, str):
            flag = flag.strip().lower() in ("1", "true", "yes", "y", "是")
        if flag:
            # v0.7 #4：全稿同一张图片（含版式/母版）一并替换 → 整组触达页
            return _apply_replace_image_all(prs, slide, shape, merged, patch)
        _apply_replace_image(slide, shape, merged)
        return slide_index
    if action in ("paragraph_format", "set_text_fit"):
        # v0.7 #2：text_layout 引擎接线；目标解析与 edit 一致（普通文本形状/组内子形状，
        # 单元格在上方 cell_ref 分支处理；SmartArt 节点已拒绝）
        if not getattr(shape, "has_text_frame", False):
            raise PatchError(f"shape has no text frame: {shape_id}")
        if action == "paragraph_format":
            _apply_paragraph_format(patch, merged, shape.text_frame)
        else:
            _apply_text_fit(patch, merged, shape)
        return slide_index
    if action == "table_mod":
        if not getattr(shape, "has_table", False):
            raise PatchError(f"shape is not a table: {shape_id}")
        _apply_table_mod(shape.table, merged)
        return slide_index
    if action == "duplicate_object":
        _apply_duplicate_object(slide, shape, merged.get("offset_emu"), slide_w, slide_h)
        return slide_index
    if action == "z_order":
        _apply_z_order(slide, shape, merged.get("mode"))
        return slide_index
    if action == "set_shape_style":
        # v0.7 #1：shape_style 引擎接线；目标与 edit 同一套解析（普通形状/文本框/图片/连接符/组内子形状）
        _apply_shape_style(patch, merged, shape, shape_id)
        return slide_index
    if action == "edit_picture":
        _apply_edit_picture(patch, merged, shape, shape_id)
        return slide_index
    if action == "table_style":
        _apply_table_style(patch, merged, shape, shape_id)
        return slide_index
    if action == "ungroup":
        _apply_ungroup(patch, shape, shape_id, slide_index)
        return slide_index
    # A nested shape is found recursively; moving nested shapes in group coordinate
    # space is unsafe, so only text/style actions are allowed for groups.
    is_grouped = False
    try:
        parent = shape._element.getparent()
        is_grouped = parent is not None and parent.tag.endswith("grpSp")
    except Exception:
        pass
    if action == "clear":
        if not getattr(shape, "has_text_frame", False):
            raise PatchError(f"shape has no text frame: {shape_id}")
        _validate_before(patch, shape.text or "", shape_id)
        if is_grouped:
            raise PatchError("cannot clear text inside a group")
        set_text_preserving_style(shape, "")
        return slide_index
    if action == "delete_textbox":
        # v0.7：也允许删除没有文字的普通形状与线条（色块、箭头、连接线），否则画出来的东西删不掉。
        # 图片、嵌入对象、媒体不在此列：它们的 XML 标签不是 sp / cxnSp。
        local = str(getattr(getattr(shape, "_element", None), "tag", "")).rsplit("}", 1)[-1]
        if local not in ("sp", "cxnSp"):
            raise PatchError(f"只能删除文本框、形状或线条，不能删除该对象: {shape_id}")
        if is_grouped:
            raise PatchError("cannot delete a shape inside a group")
        if getattr(shape, "has_text_frame", False):
            _validate_before(patch, shape.text or "", shape_id)
        _remove_shape(shape)
        return slide_index
    if action not in ("edit", "style", "geometry"):
        raise PatchError(f"unsupported action: {action}")

    has_text = getattr(shape, "has_text_frame", False)
    if action in ("edit", "style") and not has_text:
        raise PatchError(f"shape has no text frame: {shape_id}")
    if has_text:
        _validate_before(patch, shape.text or "", shape_id)
    if action == "geometry" and is_grouped:
        raise PatchError("cannot move or resize a shape inside a group")
    if not has_text and action != "geometry":
        raise PatchError(f"shape has no text frame: {shape_id}")

    if action in ("edit", "style"):
        text = patch.get("after")
        if text is None:
            text = payload.get("text")
        if text is not None:
            set_text_preserving_style(shape, text)
        apply_text_style(shape, style_payload)
    bbox = merged.get("bbox_emu")
    if isinstance(bbox, dict) and bbox:
        _apply_geometry(shape, bbox, slide_w, slide_h)
    return slide_index


# ---------- slide-level operations (v0.2) ----------
# python-pptx has no duplicate/delete/move API, so these work directly on the
# sldIdLst element and the OPC relationship graph.

SLIDE_ACTIONS = {"duplicate_slide", "add_slide", "delete_slide", "move_slide",
                 "batch_slide_ops", "insert_summary", "generate_summary",
                 "add_outline_slides"}

# deck-wide bulk ops (v0.3): run after shape patches but BEFORE slide-level ops
# so slide_index parameters still refer to the base deck the caller read
DECK_ACTIONS = {"font_unify", "replace_text", "font_scale", "add_page_numbers",
                 "highlight_text", "theme_rebrand", "recolor", "set_transition",
                 "hide_slide", "show_slide", "edit_props", "fix_issues",
                 "set_sections"}

_ACTION_ALIASES = {
    "update": "edit",
    "rewrite": "edit",
    "replace": "edit",
    "edit_text": "edit",
    "set_text": "edit",
    "move": "geometry",
    "resize": "geometry",
    "layout": "geometry",
    "set_geometry": "geometry",
    "format": "style",
    "format_text": "style",
    "clear_text": "clear",
    "delete_cell_text": "clear",
    "duplicate": "duplicate_slide",
    "copy_slide": "duplicate_slide",
    "clone_slide": "duplicate_slide",
    "new_slide": "add_slide",
    "insert_slide": "add_slide",
    "remove_slide": "delete_slide",
    "reorder_slide": "move_slide",
    "unify_font": "font_unify",
    "font_unify": "font_unify",
    "unify_fonts": "font_unify",
    "replace_text": "replace_text",
    "global_replace": "replace_text",
    "replace_all": "replace_text",
    "font_scale": "font_scale",
    "scale_font": "font_scale",
    "page_numbers": "add_page_numbers",
    "add_page_number": "add_page_numbers",
    "add_page_numbers": "add_page_numbers",
    "align_objects": "align_objects",
    "align_shapes": "align_objects",
    "distribute": "align_objects",
    "distribute_objects": "align_objects",
    "duplicate_object": "duplicate_object",
    "copy_object": "duplicate_object",
    "clone_object": "duplicate_object",
    "z_order": "z_order",
    "zorder": "z_order",
    "reorder_z": "z_order",
    "layer": "z_order",
    "table_mod": "table_mod",
    "modify_table": "table_mod",
    "table_row": "table_mod",
    "table_col": "table_mod",
    "replace_image": "replace_image",
    "swap_image": "replace_image",
    "change_image": "replace_image",
    "slide_background": "slide_background",
    "background": "slide_background",
    "set_background": "slide_background",
    # v0.4 批量/版式/摘要/图表/SmartArt/备注/链接/高亮
    "batch_slide_ops": "batch_slide_ops",
    "batch_slides": "batch_slide_ops",
    "slide_batch": "batch_slide_ops",
    "apply_layout": "apply_layout",
    "layout_preset": "apply_layout",
    "rearrange": "apply_layout",
    "insert_summary": "insert_summary",
    "add_toc_slide": "insert_summary",
    "generate_summary": "generate_summary",
    "summary_page": "generate_summary",
    "edit_chart": "edit_chart",
    "chart_data": "edit_chart",
    # v0.6 #6 原生图表创建
    "add_chart": "add_chart",
    "new_chart": "add_chart",
    "create_chart": "add_chart",
    "insert_chart": "add_chart",
    "edit_smartart": "edit_smartart",
    "smartart_edit": "edit_smartart",
    "edit_notes": "edit_notes",
    "set_notes": "edit_notes",
    "notes": "edit_notes",
    "set_hyperlink": "set_hyperlink",
    "add_hyperlink": "set_hyperlink",
    "hyperlink": "set_hyperlink",
    "remove_hyperlink": "remove_hyperlink",
    "clear_hyperlink": "remove_hyperlink",
    "highlight_text": "highlight_text",
    "highlight": "highlight_text",
    # v0.5 #1 整套重主题 / #2 调色板映射
    "theme_rebrand": "theme_rebrand",
    "set_theme": "theme_rebrand",
    "rebrand": "theme_rebrand",
    "recolor": "recolor",
    "replace_color": "recolor",
    "color_mapping": "recolor",
    # v0.5 #4 页面切换动画
    "set_transition": "set_transition",
    "transition": "set_transition",
    "slide_transition": "set_transition",
    # v0.5 #5 隐藏页
    "hide_slide": "hide_slide",
    "hide": "hide_slide",
    "hide_slides": "hide_slide",
    "hide_page": "hide_slide",
    "show_slide": "show_slide",
    "show": "show_slide",
    "unhide": "show_slide",
    "unhide_slide": "show_slide",
    "show_page": "show_slide",
    # v0.5 #6 文档元数据 / 替代文本
    "edit_props": "edit_props",
    "set_props": "edit_props",
    "props": "edit_props",
    "edit_metadata": "edit_props",
    "set_metadata": "edit_props",
    "set_alt_text": "set_alt_text",
    "alt_text": "set_alt_text",
    "set_alttext": "set_alt_text",
    "alttext": "set_alt_text",
    # v0.5 #7 lint 自修
    "fix_issues": "fix_issues",
    "fix": "fix_issues",
    "auto_fix": "fix_issues",
    "autofix": "fix_issues",
    "lint_fix": "fix_issues",
    # v0.7 #2 段落排版 / 文本框自适应；#3 分节
    "paragraph_format": "paragraph_format",
    "format_paragraphs": "paragraph_format",
    "set_text_fit": "set_text_fit",
    "text_fit": "set_text_fit",
    "set_sections": "set_sections",
    "sections": "set_sections",
    # v0.7 #1 形状样式 / 图片编辑 / 表格样式 / 画形状与线条 / 组合 / 表格转图表 / 大纲生成页面
    "set_shape_style": "set_shape_style",
    "shape_style": "set_shape_style",
    "style_shape": "set_shape_style",
    "edit_picture": "edit_picture",
    "picture_edit": "edit_picture",
    "crop_picture": "edit_picture",
    "table_style": "table_style",
    "style_table": "table_style",
    "add_shape": "add_shape",
    "insert_shape": "add_shape",
    "draw_shape": "add_shape",
    "add_line": "add_line",
    "insert_line": "add_line",
    "add_connector": "add_line",
    "group_objects": "group_objects",
    "group_shapes": "group_objects",
    "ungroup": "ungroup",
    "ungroup_objects": "ungroup",
    "ungroup_shapes": "ungroup",
    "chart_from_table": "chart_from_table",
    "table_to_chart": "chart_from_table",
    "table_chart": "chart_from_table",
    "add_outline_slides": "add_outline_slides",
    "outline_slides": "add_outline_slides",
    "from_outline": "add_outline_slides",
}


def _canonical_action(patch: Dict[str, Any]) -> str:
    action = str(patch.get("action") or patch.get("type") or "edit").strip().lower()
    return _ACTION_ALIASES.get(action, action)


_UNSET = object()


def _get_slide_param(patch: Dict[str, Any], names: Tuple[str, ...], label: str, default: Any = _UNSET) -> Optional[int]:
    for name in names:
        value = patch.get(name)
        if value is None:
            continue
        if isinstance(value, bool):
            raise PatchError(f"{label} must be an integer: {value!r}")
        try:
            return int(value)
        except (TypeError, ValueError):
            raise PatchError(f"{label} must be an integer: {value!r}")
    if default is not _UNSET:
        return default
    raise PatchError(f"{label} is required")


def _remap_rids(element, remap: Dict[str, str]) -> None:
    """Rewrite rId references inside copied slide XML (r:embed / r:id / r:link ...).
    Two-phase via unique tokens so remaps like rId2→rId3 + rId3→rId2 can't collide."""
    tokens = {old: f"@@rmap{index}@@" for index, old in enumerate(remap)}
    for node in element.iter():
        for attr, value in list(node.attrib.items()):
            if value in tokens:
                node.set(attr, tokens[value])
    reverse = {token: remap[old] for old, token in tokens.items()}
    for node in element.iter():
        for attr, value in list(node.attrib.items()):
            if value in reverse:
                node.set(attr, reverse[value])


def _clone_slide(prs, source) -> Any:
    """Deep-copy a slide into a new part reusing its layout: shapes, background,
    relationships (images/charts/... re-bound to the same target parts) and notes."""
    dest = prs.slides.add_slide(source.slide_layout)
    _dedupe_slide_partname(dest)
    # add_slide clones layout placeholders; the source's own shapes replace them
    for shape in list(dest.shapes):
        _remove_shape(shape)
    dst_tree = dest.shapes._spTree
    for child in source.shapes._spTree:
        if child.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
            continue
        copied = copy.deepcopy(child)
        _renew_field_ids(copied)
        dst_tree.append(copied)
    src_cSld = source._element.cSld
    dst_cSld = dest._element.cSld
    src_bg = src_cSld.find(qn("p:bg"))
    if src_bg is not None:
        dst_bg = dst_cSld.find(qn("p:bg"))
        if dst_bg is not None:
            dst_cSld.remove(dst_bg)
        dst_cSld.insert(0, copy.deepcopy(src_bg))
    # transition / timing live on the sld root after clrMapOvr
    for tag in ("p:transition", "p:timing"):
        src_el = source._element.find(qn(tag))
        if src_el is not None:
            dest._element.append(copy.deepcopy(src_el))
    remap: Dict[str, str] = {}
    for rId, rel in list(source.part.rels.items()):
        if rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
            continue  # layout already bound by add_slide; notes are 1:1, copied below
        if rel.is_external:
            new_rId = dest.part.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
        else:
            new_rId = dest.part.relate_to(rel.target_part, rel.reltype)
        remap[rId] = new_rId
    if remap:
        _remap_rids(dest._element, remap)
    if source.has_notes_slide:
        try:
            dest.notes_slide.notes_text_frame.text = source.notes_slide.notes_text_frame.text
        except Exception:
            pass
    return dest


def _sld_ids(prs) -> List[Any]:
    return list(prs.slides._sldIdLst)


def _dedupe_slide_partname(slide) -> None:
    """python-pptx derives new slide partnames from len(sldIdLst)+1, so after a
    delete (or in decks with non-contiguous numbering) the next add/copy can
    collide with a live part; the package then saves with duplicate zip entries
    and PowerPoint reads the wrong content for one of the two slides. Renaming
    the fresh part to a free slot is safe: rels reference parts as objects and
    [Content_Types].xml is rebuilt from partnames at save time."""
    part = slide.part
    others = {
        str(p.partname) for p in part.package.iter_parts() if p is not part
    }
    name = str(part.partname)
    if name not in others:
        return
    index = 1
    while f"/ppt/slides/slide{index}.xml" in others:
        index += 1
    part._partname = PackURI(f"/ppt/slides/slide{index}.xml")


def _move_sld_id(prs, from_index: int, to_index: int) -> None:
    sldIdLst = prs.slides._sldIdLst
    element = _sld_ids(prs)[from_index]
    sldIdLst.remove(element)
    sldIdLst.insert(to_index, element)


def _require_range(value: int, low: int, high: int, label: str) -> None:
    if value < low or value > high:
        raise PatchError(f"{label} out of range: {value} (valid {low}..{high})")


# ---------- v0.6 #7：母版版式读取与套用 ----------

# PowerPoint 中英文标准版式名等价表（中文 Office 模板 vs python-pptx 默认模板）
_LAYOUT_EQUIV = {
    "title slide": "标题幻灯片", "标题幻灯片": "标题幻灯片",
    "title and content": "标题和内容", "标题和内容": "标题和内容", "标题与内容": "标题和内容",
    "section header": "节标题", "节标题": "节标题",
    "two content": "两栏内容", "两栏内容": "两栏内容", "两项内容": "两栏内容",
    "comparison": "比较", "比较": "比较",
    "title only": "仅标题", "仅标题": "仅标题",
    "blank": "空白", "空白": "空白",
    "content with caption": "内容与标题", "内容与标题": "内容与标题",
    "picture with caption": "图片与标题", "图片与标题": "图片与标题",
}


def _layout_key(name: Any) -> str:
    token = re.sub(r"\s+", " ", str(name or "").strip().lower())
    return _LAYOUT_EQUIV.get(token, token)


def _all_layouts(prs) -> List[Any]:
    """全部母版的版式扁平列表（多母版文档 layout_index 只看第一家，名字可跨家匹配）。"""
    layouts: List[Any] = []
    for master in prs.slide_masters:
        layouts.extend(master.slide_layouts)
    return layouts


def _find_layout_by_name(prs, wanted: str):
    target = _layout_key(wanted)
    if not target:
        raise PatchError("layout_name 不能为空")
    layouts = _all_layouts(prs)
    for layout in layouts:  # 先精确（经中英等价归一）
        if _layout_key(layout.name) == target:
            return layout
    for layout in layouts:  # 再子串包含（大小写/空白不敏感）
        if target in _layout_key(layout.name):
            return layout
    available = "、".join(sorted({str(l.name or "") for l in layouts}))[:200]
    raise PatchError(f"layout_name 找不到版式：{wanted}（可用：{available}）")


def _pick_default_layout(prs):
    """新增页缺省版式：全稿最常用版式优先（品牌一致），无页时退回空白/第一个。

    按版式 part 名计数——slide.slide_layout 每次访问返回新代理对象，不能按身份比。"""
    usage: Dict[str, int] = {}
    by_part: Dict[str, Any] = {}
    for slide in prs.slides:
        layout = slide.slide_layout
        key = str(layout.part.partname)
        usage[key] = usage.get(key, 0) + 1
        by_part[key] = layout
    best: Optional[Any] = None
    best_count = 0
    for key, count in usage.items():
        if count > best_count:
            best, best_count = by_part[key], count
    if best is not None:
        return best
    layouts = prs.slide_layouts
    return layouts[6] if len(layouts) > 6 else layouts[0]


def _resolve_slide_layout(prs, patch: Dict[str, Any]):
    """add_slide 的版式决策：显式 layout_index > layout_name 按名 > 全稿最常用。"""
    layout_index = _get_slide_param(
        patch, ("layout_index", "layout"), "layout_index", default=None
    )
    if layout_index is not None:
        layouts = prs.slide_layouts
        if layout_index < 0 or layout_index >= len(layouts):
            raise PatchError(
                f"layout_index out of range: {layout_index} (deck has {len(layouts)} layouts)"
            )
        return layouts[layout_index]
    payload = patch.get("payload") or {}
    layout_name = str(patch.get("layout_name") or payload.get("layout_name") or "").strip()
    if layout_name:
        return _find_layout_by_name(prs, layout_name)
    return _pick_default_layout(prs)


def _add_slide_with_layout(prs, layout, new_index: int) -> None:
    prs.slides.add_slide(layout)
    _dedupe_slide_partname(prs.slides[len(prs.slides) - 1])
    last = len(prs.slides) - 1  # appended at the end first
    if new_index != last:
        _move_sld_id(prs, last, new_index)


def _delete_slide_at(prs, index: int) -> None:
    if len(prs.slides) <= 1:
        raise PatchError("cannot delete the only slide in the deck")
    element = _sld_ids(prs)[index]
    prs.part.drop_rel(element.get(qn("r:id")))
    prs.slides._sldIdLst.remove(element)


def _apply_slide_patches(
    prs, patches: List[Dict[str, Any]], n_orig: int
) -> Set[int]:
    """Apply slide-level patches in submission order.

    Every slide number in the batch refers to the BASE deck — the state the
    caller read, matching objects.json and the shape patches above. An anchor
    list tracks where each original slide currently lives: entries are current
    deck order, values are original coordinates, and inserted/moved slides take
    ``position - 0.5`` so later ops still address base positions unambiguously.
    """
    anchors: List[float] = [float(i) for i in range(n_orig)]
    touched: Set[int] = set()

    def current_index(orig: int, label: str) -> int:
        try:
            return anchors.index(float(orig))
        except ValueError:
            raise PatchError(
                f"{label} {orig} already deleted earlier in this batch"
                f"（该页已在本批操作中删除）"
            ) from None

    def insertion_index(position: int) -> int:
        return sum(1 for anchor in anchors if anchor < float(position))

    expanded: List[Dict[str, Any]] = []
    for patch in patches:
        if _canonical_action(patch) == "batch_slide_ops":
            expanded.extend(_expand_batch_slide_ops(patch, n_orig))
        else:
            expanded.append(patch)
    patches = expanded

    for patch in patches:
        action = _canonical_action(patch)
        if action == "duplicate_slide":
            source = _get_slide_param(
                patch, ("source_slide", "source", "slide_index", "slide"), "source_slide"
            )
            position = _get_slide_param(
                patch, ("position", "to", "insert_at"), "position", default=source + 1
            )
            _require_range(source, 0, n_orig - 1, "source_slide")
            _require_range(position, 0, n_orig, "position")
            source_index = current_index(source, "source_slide")
            _clone_slide(prs, prs.slides[source_index])
            new_index = insertion_index(position)
            _move_sld_id(prs, len(anchors), new_index)  # clone was appended at the end
            anchors.insert(new_index, position - 0.5)
            touched.update({source_index, new_index})
        elif action == "add_slide":
            after = _get_slide_param(patch, ("after_slide",), "after_slide", default=None)
            position = _get_slide_param(
                patch, ("position", "insert_at"), "position", default=None
            )
            # v0.6 #7：显式 layout_index > layout_name 按名 > 全稿最常用版式
            layout = _resolve_slide_layout(prs, patch)
            if after is not None:
                _require_range(after, 0, n_orig - 1, "after_slide")
                if position is None:
                    position = after + 1
            if position is None:
                position = n_orig
            _require_range(position, 0, n_orig, "position")
            new_index = insertion_index(position)
            _add_slide_with_layout(prs, layout, new_index)
            anchors.insert(new_index, position - 0.5)
            touched.add(new_index)
        elif action == "delete_slide":
            slide = _get_slide_param(patch, ("slide", "slide_index", "source_slide"), "slide")
            _require_range(slide, 0, n_orig - 1, "slide")
            if len(anchors) <= 1:
                raise PatchError("cannot delete the only slide（不能删除唯一一页）")
            index = current_index(slide, "slide")
            _delete_slide_at(prs, index)
            anchors.pop(index)
            touched.add(min(index, len(anchors) - 1))
        elif action == "move_slide":
            slide = _get_slide_param(
                patch, ("slide", "slide_index", "from", "source_slide"), "slide"
            )
            to = _get_slide_param(patch, ("to", "to_index", "position"), "to")
            _require_range(slide, 0, n_orig - 1, "slide")
            _require_range(to, 0, n_orig - 1, "to")
            from_index = current_index(slide, "slide")
            _move_sld_id(prs, from_index, to)  # remove-then-insert → lands at `to`
            anchors.pop(from_index)
            anchors.insert(to, float(to) - 0.5)
            touched.update({from_index, to})
        elif action in ("insert_summary", "generate_summary"):
            payload = patch.get("payload") or {}
            merged = {**patch, **payload}
            strict = action == "insert_summary"
            title_raw = merged.get("title")
            if str(title_raw or "").strip() == "" and strict:
                raise PatchError("insert_summary 需要 title 与 items")
            items_raw = merged.get("items")
            mode = str(merged.get("mode") or "").strip().lower()
            if items_raw is not None:
                items = [str(item).strip() for item in items_raw if str(item).strip()]
                if len(items) < 2:
                    raise PatchError("insert_summary/generate_summary 需要 items（至少 2 条要点）")
                title = str(title_raw).strip() or "摘要"
            elif strict:
                raise PatchError("insert_summary 需要 title 与 items")
            else:
                items = _deck_slide_titles(prs, n_orig)
                title = str(title_raw).strip() or ("摘要" if mode == "summary" else "目录")
            try:
                position = int(merged.get("position", 1))
            except (TypeError, ValueError):
                raise PatchError("position 必须是整数")
            if position < 0 or position > n_orig:
                raise PatchError(f"position 必须在 0..{n_orig}")
            _build_summary_slide(prs, title, items)
            new_index = insertion_index(position)
            _move_sld_id(prs, len(anchors), new_index)  # 新页追加在末尾，先建后移
            anchors.insert(new_index, position - 0.5)
            touched.add(new_index)
        elif action == "add_outline_slides":
            # v0.7：按 Markdown 大纲批量建页（沿用文稿的版式与主题）。大纲与参数先校验，
            # 非法时文稿还没动；新页整块插到 after_slide 之后（None = 追加到末尾）
            spec, after, cover = _outline_plan(patch, n_orig)
            current_after = None if after is None else current_index(after, "after_slide")
            _append_outline_slides(prs, spec, current_after, cover)
            insert_at = n_orig if after is None else after + 1
            new_index = insertion_index(insert_at)
            for offset in range(len(spec)):
                anchors.insert(new_index + offset, insert_at - 0.5)
            # 其后页序整体后移、新页的 part 名可能落在旧槽位：全部页索引都算触达，
            # 不让 passthrough 按原字节回填任何一页
            touched.update(range(len(prs.slides)))
        else:
            raise PatchError(f"unsupported slide action: {action}")
    return touched


# ---------- multi-shape operations (v0.3) ----------

ALIGN_MODES = {
    "left", "right", "top", "bottom",
    "hcenter", "vcenter", "center_h", "center_v",
    "distribute_h", "distribute_v",
}
_ALIGN_ALIASES = {"center": "hcenter", "middle": "vcenter", "center_x": "hcenter", "center_y": "vcenter"}


_SHAPE_TAGS = ("}sp", "}pic", "}graphicFrame", "}grpSp", "}cxnSp")


def _is_shape_element(element) -> bool:
    return any(element.tag.endswith(suffix) for suffix in _SHAPE_TAGS)


def _max_shape_id(slide) -> int:
    """Largest cNvPr id anywhere in the slide tree (groups included)."""
    best = 1
    for node in slide.shapes._spTree.iter():
        if node.tag.endswith("}cNvPr"):
            try:
                best = max(best, int(node.get("id")))
            except (TypeError, ValueError):
                continue
    return best


def _apply_duplicate_object(slide, shape, offset_raw: Any, slide_w: int, slide_h: int) -> None:
    if shape._element.getparent() is None:
        raise PatchError("shape has no parent")
    offset = offset_raw if isinstance(offset_raw, dict) else {}
    try:
        dx = int(round(float(offset.get("x", 304800))))
        dy = int(round(float(offset.get("y", 304800))))
    except (TypeError, ValueError):
        raise PatchError("offset_emu.x/y must be numbers")
    if dx < 0 or dy < 0 or dx > slide_w or dy > slide_h:
        raise PatchError("offset_emu 超出画布范围")
    new_el = copy.deepcopy(shape._element)
    next_id = _max_shape_id(slide) + 1
    for node in new_el.iter():
        if node.tag.endswith("}cNvPr"):
            node.set("id", str(next_id))
            next_id += 1
    # shift the copy before insertion: works the same at top level and inside
    # groups (offsets live in the parent's coordinate space either way)
    new_left = max(0, int(shape.left or 0) + dx)
    new_top = max(0, int(shape.top or 0) + dy)
    off = next(new_el.iter(qn("a:off")), None)
    if off is not None:
        off.set("x", str(new_left))
        off.set("y", str(new_top))
    else:
        # the source inherits its box (placeholder without a:xfrm): a copy
        # without one of its own stacks exactly under the original
        width, height = shape.width, shape.height
        sp_pr = new_el.find(qn("p:spPr"))
        if None in (width, height) or sp_pr is None:
            raise PatchError("shape has no box of its own to copy")
        xfrm = parse_xml(
            f'<a:xfrm {nsdecls("a")}><a:off x="{new_left}" y="{new_top}"/>'
            f'<a:ext cx="{int(width)}" cy="{int(height)}"/></a:xfrm>'
        )
        sp_pr.insert(0, xfrm)
    _renew_field_ids(new_el)
    shape._element.addnext(new_el)
    # same slide part → copied rId references stay valid; no rel rebinding needed


_Z_ORDER_MODES = {"front", "back", "forward", "backward"}
_Z_MODE_ALIASES = {
    "bring_to_front": "front",
    "bring_front": "front",
    "top": "front",
    "置顶": "front",
    "send_to_back": "back",
    "send_back": "back",
    "bottom": "back",
    "置底": "back",
    "up": "forward",
    "上移": "forward",
    "down": "backward",
    "下移": "backward",
}


def _apply_z_order(slide, shape, mode_raw: Any) -> None:  # noqa: ARG001 (slide kept for symmetry)
    mode = str(mode_raw or "").strip().lower()
    mode = _Z_MODE_ALIASES.get(mode, mode)
    if mode not in _Z_ORDER_MODES:
        raise PatchError(
            f"unsupported z_order mode: {mode_raw!r} (支持 front/back/forward/backward)"
        )
    element = shape._element
    parent = element.getparent()
    if parent is None:
        raise PatchError("shape has no parent")
    children = list(parent)
    if mode == "front":
        parent.remove(element)
        # p:extLst closes spTree / grpSp; a shape after it breaks the sequence
        ext_lst = next((c for c in parent if c.tag == qn("p:extLst")), None)
        if ext_lst is None:
            parent.append(element)
        else:
            ext_lst.addprevious(element)
    elif mode == "back":
        parent.remove(element)
        insert_at = 0
        for index, child in enumerate(children):
            if _is_shape_element(child):
                insert_at = index
                break
        else:
            insert_at = len(children)
        # insert where the first shape was (children captured before removal)
        parent.insert(insert_at, element)
    elif mode == "forward":
        idx = children.index(element)
        nxt = next((c for c in children[idx + 1:] if _is_shape_element(c)), None)
        if nxt is not None:
            parent.remove(element)
            nxt.addnext(element)
    else:  # backward
        idx = children.index(element)
        prev = next((c for c in reversed(children[:idx]) if _is_shape_element(c)), None)
        if prev is not None:
            parent.remove(element)
            prev.addprevious(element)


# ---------- table row/col/merge operations (v0.3) ----------

TABLE_MOD_OPS = {"add_row", "add_col", "delete_row", "delete_col", "merge_cells", "split_cells"}
TABLE_MAX_ROWS = 60
TABLE_MAX_COLS = 30


def _tc_attr(tc, name: str) -> int:
    try:
        return int(tc.get(name) or 1)
    except (TypeError, ValueError):
        return 1


def _strip_merge_flags(tr) -> None:
    """Make a cloned row a plain row: drop merge attrs so the copy can't
    dangle references to merges that don't span it."""
    for tc in tr.findall(qn("a:tc")):
        for attr in ("rowSpan", "gridSpan", "hMerge", "vMerge"):
            if tc.get(attr) is not None:
                del tc.attrib[attr]


def _clear_tr_text(tr) -> None:
    """Empty every cell of a cloned row, keeping pPr/tcPr (styling) intact."""
    for tc in tr.findall(qn("a:tc")):
        _clear_tc_text(tc)


def _clear_tc_text(tc) -> None:
    txBody = tc.find(qn("a:txBody"))
    if txBody is None:
        return
    paragraphs = txBody.findall(qn("a:p"))
    for paragraph in paragraphs[1:]:
        txBody.remove(paragraph)
    if paragraphs:
        for child in list(paragraphs[0]):
            if child.tag != qn("a:pPr"):
                paragraphs[0].remove(child)


def _merge_origins(tbl) -> List[Tuple[int, int, int, int]]:
    """(origin_row, origin_col, rowSpan, gridSpan) for every merged range."""
    origins = []
    for r, tr in enumerate(tbl.tr_lst):
        for c, tc in enumerate(tr.findall(qn("a:tc"))):
            row_span = _tc_attr(tc, "rowSpan")
            grid_span = _tc_attr(tc, "gridSpan")
            if row_span > 1 or grid_span > 1:
                origins.append((r, c, row_span, grid_span))
    return origins


def _require_index(value: Any, high: int, label: str) -> int:
    if value is None:
        raise PatchError(f"table_mod.{label} is required")
    try:
        index = int(value)
    except (TypeError, ValueError):
        raise PatchError(f"table_mod.{label} must be an integer: {value!r}")
    if index < 0 or index >= high:
        raise PatchError(f"table_mod.{label} out of range: {index} (0..{high - 1})")
    return index


def _sync_frame_ext(table) -> None:
    """Keep the graphicFrame size equal to the grid after add/delete row/col.

    python-pptx only touches tblGrid and tr@h, so the frame keeps its old ext.
    LibreOffice still lays the table out by the grid, but parse._table_cells
    scales column widths to the frame width — every cell hit-box and the
    bbox_cm handed to the agent end up misplaced."""
    tbl = table._tbl
    grid = tbl.find(qn("a:tblGrid"))
    widths = [int(gc.get("w") or 0) for gc in grid.findall(qn("a:gridCol"))] if grid is not None else []
    if not widths:
        return
    heights = [int(tr.get("h") or 0) for tr in tbl.tr_lst]
    frame = tbl.getparent().getparent().getparent()  # a:tbl → a:graphicData → a:graphic → p:graphicFrame
    xfrm = frame.find(qn("p:xfrm")) if frame is not None else None
    ext = xfrm.find(qn("a:ext")) if xfrm is not None else None
    if ext is None:
        return
    ext.set("cx", str(sum(widths)))
    ext.set("cy", str(sum(heights)))


def _apply_table_mod(table, merged: Dict[str, Any]) -> None:
    op = str(merged.get("op") or merged.get("table_op") or "").strip().lower()
    if op not in TABLE_MOD_OPS:
        raise PatchError(f"unsupported table_mod op: {op!r} (支持 {'/'.join(sorted(TABLE_MOD_OPS))})")
    tbl = table._tbl
    rows = len(table.rows)
    cols = len(table.columns)

    if op == "add_row":
        if rows >= TABLE_MAX_ROWS:
            raise PatchError(f"表格行数已达上限（{TABLE_MAX_ROWS}）")
        tr_new = copy.deepcopy(tbl.tr_lst[-1])
        _strip_merge_flags(tr_new)
        _clear_tr_text(tr_new)
        tbl.append(tr_new)
        _sync_frame_ext(table)
        return
    if op == "add_col":
        if cols >= TABLE_MAX_COLS:
            raise PatchError(f"表格列数已达上限（{TABLE_MAX_COLS}）")
        grid = tbl.find(qn("a:tblGrid"))
        if grid is None:
            raise PatchError("table grid not found")
        widths = [int(gc.get("w") or 0) for gc in grid.findall(qn("a:gridCol"))]
        width = max(360000, int(sum(widths) / max(1, len(widths))) if widths else 720000)
        grid.append(grid.makeelement(qn("a:gridCol"), {"w": str(width)}))
        for tr in tbl.tr_lst:
            tcs = tr.findall(qn("a:tc"))
            template = tcs[-1] if tcs else None
            if template is None:
                raise PatchError("table row has no cells")
            tc_new = copy.deepcopy(template)
            # strip merge attrs on the CLONE only — the copy is a plain cell
            for attr in ("rowSpan", "gridSpan", "hMerge", "vMerge"):
                if tc_new.get(attr) is not None:
                    del tc_new.attrib[attr]
            _clear_tc_text(tc_new)
            tr.append(tc_new)
        _sync_frame_ext(table)
        return
    if op == "delete_row":
        index = _require_index(merged.get("index") if merged.get("index") is not None else merged.get("row"), rows, "index")
        for r0, c0, row_span, grid_span in _merge_origins(tbl):
            if r0 <= index < r0 + max(1, row_span):
                raise PatchError(
                    f"第 {index} 行与合并单元格（起点 R{r0 + 1}C{c0 + 1}）相交，请先拆分再删除"
                )
        tbl.remove(tbl.tr_lst[index])
        _sync_frame_ext(table)
        return
    if op == "delete_col":
        index = _require_index(merged.get("index") if merged.get("index") is not None else merged.get("col"), cols, "index")
        for r0, c0, row_span, grid_span in _merge_origins(tbl):
            if c0 <= index < c0 + max(1, grid_span):
                raise PatchError(
                    f"第 {index} 列与合并单元格（起点 R{r0 + 1}C{c0 + 1}）相交，请先拆分再删除"
                )
        grid = tbl.find(qn("a:tblGrid"))
        grid.remove(grid.findall(qn("a:gridCol"))[index])
        for tr in tbl.tr_lst:
            tcs = tr.findall(qn("a:tc"))
            tr.remove(tcs[index])
        _sync_frame_ext(table)
        return
    if op == "merge_cells":
        row = _require_index(merged.get("row"), rows, "row")
        col = _require_index(merged.get("col"), cols, "col")
        row2 = _require_index(merged.get("row2"), rows, "row2")
        col2 = _require_index(merged.get("col2"), cols, "col2")
        # either corner may come first; the region is the same and its origin
        # is the top-left cell. python-pptx moves every cell's text into the
        # origin as paragraphs, like PowerPoint's own merge — nothing is lost
        top, bottom = min(row, row2), max(row, row2)
        left, right = min(col, col2), max(col, col2)
        try:
            table.cell(top, left).merge(table.cell(bottom, right))
        except ValueError as exc:
            raise PatchError(f"merge_cells 失败：{exc}") from exc
        return
    # split_cells
    row = _require_index(merged.get("row"), rows, "row")
    col = _require_index(merged.get("col"), cols, "col")
    cell = table.cell(row, col)
    if not cell.is_merge_origin:
        raise PatchError(f"R{row + 1}C{col + 1} 不是合并单元格的起始格，无法拆分")
    try:
        cell.split()
    except ValueError as exc:
        raise PatchError(f"split_cells 失败：{exc}") from exc


def _apply_align_objects(prs, patch: Dict[str, Any]) -> int:
    payload = patch.get("payload") or {}
    merged = {**patch, **payload}
    raw_ids = merged.get("shape_ids")
    if not isinstance(raw_ids, list) or len(raw_ids) < 2:
        raise PatchError("align_objects 需要至少 2 个 shape_ids")
    if len(raw_ids) > 12:
        raise PatchError("align_objects 单次最多 12 个对象")
    align = str(merged.get("align") or merged.get("mode") or "").strip().lower()
    align = _ALIGN_ALIASES.get(align, align)
    if align not in ALIGN_MODES:
        raise PatchError(
            f"unsupported align mode: {align!r} (支持 {'/'.join(sorted(ALIGN_MODES))})"
        )
    parsed = [parse_shape_id(str(sid)) for sid in raw_ids]
    if any(p is None for p in parsed):
        raise PatchError("align_objects 的 shape_ids 含无效 ID")
    slides = {p[0] for p in parsed}
    if len(slides) != 1:
        raise PatchError("align_objects 只支持同一页内的对象")
    slide_index = slides.pop()
    if slide_index < 0 or slide_index >= len(prs.slides):
        raise PatchError(f"slide_index out of range: {slide_index}")
    slide = prs.slides[slide_index]
    shapes = []
    for sid in raw_ids:
        shape = find_shape(slide, str(sid))
        if shape is None:
            raise PatchConflict(f"shape not found: {sid}")
        parent = shape._element.getparent()
        if parent is not None and parent.tag.endswith("grpSp"):
            raise PatchError(f"对象 {sid} 在分组内，不能参与对齐/分布")
        if shape not in shapes:
            shapes.append(shape)
    if len(shapes) < 2:
        raise PatchError("align_objects 需要至少 2 个不同对象")
    # a placeholder inherits its box; pin it before the first coordinate write
    for shape in shapes:
        _pin_inherited_box(shape)

    rects = [
        (int(s.left or 0), int(s.top or 0), int(s.width or 0), int(s.height or 0))
        for s in shapes
    ]
    if align == "left":
        target = min(r[0] for r in rects)
        for s in shapes:
            s.left = target
    elif align == "right":
        target = max(r[0] + r[2] for r in rects)
        for s in shapes:
            s.left = target - int(s.width or 0)
    elif align == "top":
        target = min(r[1] for r in rects)
        for s in shapes:
            s.top = target
    elif align == "bottom":
        target = max(r[1] + r[3] for r in rects)
        for s in shapes:
            s.top = target - int(s.height or 0)
    elif align in ("hcenter", "center_h"):
        target = round(sum(r[0] + r[2] / 2 for r in rects) / len(rects))
        for s in shapes:
            s.left = round(target - int(s.width or 0) / 2)
    elif align in ("vcenter", "center_v"):
        target = round(sum(r[1] + r[3] / 2 for r in rects) / len(rects))
        for s in shapes:
            s.top = round(target - int(s.height or 0) / 2)
    elif align in ("distribute_h", "distribute_v"):
        if len(shapes) < 3:
            raise PatchError("distribute_h/distribute_v 需要至少 3 个对象")
        # first and last stay fixed; middle shapes get equal gaps
        order = sorted(range(len(shapes)), key=lambda i: rects[i][0] if align == "distribute_h" else rects[i][1])
        if len(order) > 2:
            if align == "distribute_h":
                start = rects[order[0]][0]
                end = rects[order[-1]][0] + rects[order[-1]][2]
                total_w = sum(rects[i][2] for i in order)
                gap = (end - start - total_w) / (len(order) - 1)
                cursor = start
                for i in order:
                    shapes[i].left = round(cursor)
                    cursor += rects[i][2] + gap
            else:
                start = rects[order[0]][1]
                end = rects[order[-1]][1] + rects[order[-1]][3]
                total_h = sum(rects[i][3] for i in order)
                gap = (end - start - total_h) / (len(order) - 1)
                cursor = start
                for i in order:
                    shapes[i].top = round(cursor)
                    cursor += rects[i][3] + gap
    return slide_index





def _iter_text_targets(container):
    """Yield every text-bearing shape / table cell on a slide (groups included)."""
    def walk(shapes):
        for shape in shapes:
            try:
                if getattr(shape, "shape_type", None) == 6:
                    yield from walk(shape.shapes)
                    continue
            except Exception:
                pass
            if getattr(shape, "has_table", False):
                try:
                    for row in shape.table.rows:
                        for cell in row.cells:
                            yield cell
                    continue
                except Exception:
                    continue
            if getattr(shape, "has_text_frame", False):
                yield shape

    try:
        yield from walk(container.shapes)
    except AttributeError:
        yield container  # a bare cell from a previous walk level


def _set_typefaces_on(rPr, name: str, create: bool = True) -> bool:
    """Set latin+ea+cs typefaces on an rPr-like element (rPr/defRPr/endParaRPr).

    With create=False only pre-existing latin declarations are rewritten —
    used for paragraph defaults, where inventing new defRPr nodes would be noise."""
    latin = rPr.find(qn("a:latin"))
    if latin is None:
        if not create:
            return False
        latin = rPr.makeelement(qn("a:latin"), {})
        rPr.append(latin)
    latin.set("typeface", name)
    anchor = latin
    for tag in ("a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            if not create:
                continue
            el = rPr.makeelement(qn(tag), {})
            anchor.addnext(el)
        el.set("typeface", name)
        anchor = el
    return True


def _set_run_font_name(run, name: str) -> None:
    """Set latin + east-asian + complex-script typefaces (font.name only writes latin)."""
    run.font.name = name
    _set_typefaces_on(run._r.get_or_add_rPr(), name)


# Symbol/icon fonts must survive font_unify: their glyphs (check marks, arrows,
# PUA icons) render as garbage letters under a normal text face.
SYMBOL_FONT_NAMES = {
    "wingdings", "wingdings 2", "wingdings 3", "webdings", "symbol",
    "bookshelf symbol 7", "segoe mdl2 assets", "segoe fluent icons",
    "segoe ui symbol", "segoe ui emoji", "outlook", "marlett",
}


def _is_icon_text(text: str) -> bool:
    """True when every char lives in the Unicode private-use/icon planes."""
    stripped = (text or "").replace(" ", "").replace("\u00a0", "")
    if not stripped:
        return False
    for ch in stripped:
        code = ord(ch)
        if not (0xE000 <= code <= 0xF8FF or 0xF0000 <= code <= 0x1FFFFD):
            return False
    return True


def _run_uses_symbol_font(run) -> bool:
    rPr = run._r.find(qn("a:rPr"))
    latin = rPr.find(qn("a:latin")) if rPr is not None else None
    if latin is not None and str(latin.get("typeface") or "").strip().lower() in SYMBOL_FONT_NAMES:
        return True
    return _is_icon_text(run.text or "")


def _resolve_bulk_slides(prs, merged: Dict[str, Any], n_orig: int) -> List[Any]:
    """Resolve the target slide list for a bulk op against base numbering.

    An explicit scope=deck wins over slide_index (agents attach a card-locator
    slide_index to deck-wide ops — the anchor must not narrow the blast radius);
    scope must be "deck" or "slide"; the default for bulk ops is the whole deck."""
    scope = str(merged.get("scope") or "").strip().lower()
    slide_index = merged.get("slide_index")
    if scope in ("deck", "all", "document", "whole"):
        return list(prs.slides)
    if slide_index is not None:
        try:
            index = int(slide_index)
        except (TypeError, ValueError):
            raise PatchError(f"slide_index must be an integer: {slide_index!r}")
        if index < 0 or index >= n_orig:
            raise PatchError(f"slide_index out of range: {index} (deck has {n_orig})")
        return [prs.slides[index]]
    if scope in ("slide", "current", "page"):
        raise PatchError("scope=slide 需要 slide_index")
    if scope:
        raise PatchError(f"invalid scope: {scope}")
    return list(prs.slides)


def _unify_paragraph_defaults(text_frame, font_name: str) -> bool:
    """Rewrite fonts declared at paragraph/lstStyle level (defRPr / endParaRPr).

    Without this, text typed after a unified run still comes out in the old
    face — the defaults keep steering new runs."""
    changed = False
    tx_body = text_frame._txBody
    lst_style = tx_body.find(qn("a:lstStyle"))
    if lst_style is not None:
        for def_rpr in lst_style.iter(qn("a:defRPr")):
            changed |= _set_typefaces_on(def_rpr, font_name, create=False)
    for paragraph in text_frame.paragraphs:
        p = paragraph._p
        pPr = p.find(qn("a:pPr"))
        if pPr is not None:
            def_rpr = pPr.find(qn("a:defRPr"))
            if def_rpr is not None:
                changed |= _set_typefaces_on(def_rpr, font_name, create=False)
        end_para = p.find(qn("a:endParaRPr"))
        if end_para is not None:
            changed |= _set_typefaces_on(end_para, font_name, create=False)
    return changed


def _unify_master_tx_styles(prs, font_name: str) -> None:
    """Deck scope also covers master/layout text: shapes plus the master's
    titleStyle/bodyStyle/otherStyle declarations (footers, master titles)."""
    containers = list(prs.slide_masters)
    for master in prs.slide_masters:
        containers.extend(master.slide_layouts)
    for container in containers:
        for target in _iter_text_targets(container):
            for paragraph in target.text_frame.paragraphs:
                for run in paragraph.runs:
                    if not _run_uses_symbol_font(run):
                        _set_run_font_name(run, font_name)
            _unify_paragraph_defaults(target.text_frame, font_name)
    for master in prs.slide_masters:
        tx_styles = master._element.find(qn("p:txStyles"))
        if tx_styles is None:
            continue
        for style_tag in ("p:titleStyle", "p:bodyStyle", "p:otherStyle"):
            style = tx_styles.find(qn(style_tag))
            if style is None:
                continue
            for def_rpr in style.iter(qn("a:defRPr")):
                _set_typefaces_on(def_rpr, font_name, create=True)


def _op_font_unify(prs, merged: Dict[str, Any], n_orig: int) -> Set[int]:
    font_name = str(merged.get("font_name") or merged.get("font") or "").strip()
    if not font_name:
        raise PatchError("font_unify requires font_name")
    if len(font_name) > 100:
        raise PatchError("font_name too long (max 100 chars)")
    slides = _resolve_bulk_slides(prs, merged, n_orig)
    deck_wide = len(slides) >= n_orig
    touched: Set[int] = set()
    all_slides = list(prs.slides)
    for slide in slides:
        changed = False
        for target in _iter_text_targets(slide):
            for paragraph in target.text_frame.paragraphs:
                for run in paragraph.runs:
                    if _run_uses_symbol_font(run):
                        continue
                    _set_run_font_name(run, font_name)
                    changed = True
            changed |= _unify_paragraph_defaults(target.text_frame, font_name)
        if changed:
            touched.add(all_slides.index(slide))
    if deck_wide:
        _unify_master_tx_styles(prs, font_name)
    return touched


def _replace_in_paragraph(paragraph, find: str, replace: str) -> bool:
    """Replace every `find` in one paragraph; True when the paragraph changed.

    Occurrences that sit inside a single run are rewritten in that run, so the
    paragraph's other runs keep their own style. As soon as one occurrence
    spans run boundaries the whole paragraph is rebuilt from its original text
    on the first run's style — never from the already-rewritten text, which
    replaced twice whenever the replacement contained the needle (10 → 100
    came out as 1000).
    """
    text = paragraph.text
    if find not in text:
        return False
    run_hits = sum((run.text or "").count(find) for run in paragraph.runs)
    if text.count(find) > run_hits:
        _set_paragraph_text_preserving_style(paragraph, text.replace(find, replace))
        return True
    changed = False
    for run in paragraph.runs:
        if find in (run.text or ""):
            run.text = run.text.replace(find, replace)
            changed = True
    return changed


def _op_replace_text(prs, merged: Dict[str, Any], n_orig: int) -> Set[int]:
    find = str(merged.get("find") or "").strip()
    replace = str(merged.get("replace") if merged.get("replace") is not None else "")
    if not find:
        raise PatchError("replace_text requires a non-empty find")
    if len(find) > 500:
        raise PatchError("find too long (max 500 chars)")
    if len(replace) > 5000:
        raise PatchError("replace too long (max 5000 chars)")
    slides = _resolve_bulk_slides(prs, merged, n_orig)
    all_slides = list(prs.slides)
    touched: Set[int] = set()
    total_replaced = 0
    for slide in slides:
        changed = False
        for target in _iter_text_targets(slide):
            for paragraph in target.text_frame.paragraphs:
                if _replace_in_paragraph(paragraph, find, replace):
                    total_replaced += 1
                    changed = True
        if changed:
            touched.add(all_slides.index(slide))
    if total_replaced == 0:
        raise PatchError(f"未找到要替换的内容：「{find}」（请先 search_text 确认原文）")
    return touched


def _para_default_size_pt(paragraph) -> Optional[float]:
    """Paragraph-level default size (a:pPr/a:defRPr or a:endParaRPr @sz)."""
    pPr = paragraph._p.find(qn("a:pPr"))
    if pPr is not None:
        defRPr = pPr.find(qn("a:defRPr"))
        if defRPr is not None and defRPr.get("sz"):
            try:
                value = int(defRPr.get("sz")) / 100.0
                if value > 0:
                    return value
            except (TypeError, ValueError):
                pass
    end = paragraph._p.find(qn("a:endParaRPr"))
    if end is not None and end.get("sz"):
        try:
            value = int(end.get("sz")) / 100.0
            if value > 0:
                return value
        except (TypeError, ValueError):
            pass
    return None


def _sz_pt(rpr) -> Optional[float]:
    """`sz` of an rPr-like element (rPr/defRPr/endParaRPr) in points; None when absent."""
    if rpr is None or not rpr.get("sz"):
        return None
    try:
        value = int(rpr.get("sz")) / 100.0
    except (TypeError, ValueError):
        return None
    return value if value > 0 else None


def _lst_style_size_pt(tx_body, level: int) -> Optional[float]:
    """Size declared for a paragraph level (0-based) in a text body's a:lstStyle."""
    lst_style = tx_body.find(qn("a:lstStyle")) if tx_body is not None else None
    if lst_style is None:
        return None
    lvl = lst_style.find(qn(f"a:lvl{level + 1}pPr"))
    return _sz_pt(lvl.find(qn("a:defRPr"))) if lvl is not None else None


_TITLE_PH_TYPES = frozenset({PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE})
_BODY_PH_TYPES = frozenset({PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.SUBTITLE})


def _placeholder_size_pt(shape, level: int) -> Optional[float]:
    """Size a placeholder run inherits: the layout placeholder's list style, the
    master placeholder's, then the master text style for the placeholder type."""
    try:
        fmt = shape.placeholder_format
        layout = shape.part.slide_layout
        master = layout.slide_master
        layout_base = layout.placeholders.get(idx=fmt.idx)
    except (AttributeError, KeyError, ValueError):
        return None
    try:
        master_base = master.placeholders.get(fmt.type)  # keyed by type, not idx
    except Exception:
        master_base = None
    for base in (layout_base, master_base):
        if base is not None:
            size = _lst_style_size_pt(base._element.find(qn("p:txBody")), level)
            if size is not None:
                return size
    if fmt.type in _TITLE_PH_TYPES:
        style_tag = "p:titleStyle"
    elif fmt.type in _BODY_PH_TYPES:
        style_tag = "p:bodyStyle"
    else:
        style_tag = "p:otherStyle"
    tx_styles = master._element.find(qn("p:txStyles"))
    style = tx_styles.find(qn(style_tag)) if tx_styles is not None else None
    lvl = style.find(qn(f"a:lvl{level + 1}pPr")) if style is not None else None
    return _sz_pt(lvl.find(qn("a:defRPr"))) if lvl is not None else None


def _inherited_size_pt(shape, paragraph, level: int) -> Optional[float]:
    """Size stated below the run level: paragraph defaults, the shape's list
    style, then — for placeholders — `_placeholder_size_pt`."""
    size = _para_default_size_pt(paragraph)
    if size is None:
        size = _lst_style_size_pt(shape.text_frame._txBody, level)
    if size is None and getattr(shape, "is_placeholder", False):
        size = _placeholder_size_pt(shape, level)
    return size


def _effective_size_pt(shape, paragraph, run) -> float:
    """Font size a run renders at, following where PowerPoint inherits it from:
    the run, the paragraph defaults, the shape's list style, then — for
    placeholders — `_placeholder_size_pt`. 18pt when nothing declares one."""
    if run.font.size is not None:
        return run.font.size.pt
    size = _inherited_size_pt(shape, paragraph, int(paragraph.level or 0))
    return size if size is not None else 18.0


def _clamp_font_pt(size: float) -> float:
    return max(6.0, min(400.0, size))


def _shift_paragraph_default_sizes(paragraph, delta: float) -> bool:
    """Move the sizes a paragraph states itself (a:pPr/a:defRPr, a:endParaRPr)
    by `delta`, so text typed at the paragraph end afterwards matches the scaled
    runs. Nothing is invented where no size is stated."""
    p = paragraph._p
    p_pr = p.find(qn("a:pPr"))
    holders = [p_pr.find(qn("a:defRPr"))] if p_pr is not None else []
    holders.append(p.find(qn("a:endParaRPr")))
    changed = False
    for holder in holders:
        size = _sz_pt(holder)
        if size is not None:
            holder.set("sz", str(int(round(_clamp_font_pt(size + delta) * 100))))
            changed = True
    return changed


def _shift_field_size(shape, paragraph, fld, delta: float) -> bool:
    """Move a page-number/date `a:fld` with the text around it: resolve the size
    the field renders at (its own rPr, else the same inheritance chain as runs)
    and pin it explicitly so the field can't stay behind at the old size."""
    size = _sz_pt(fld.find(qn("a:rPr")))
    if size is None:
        size = _inherited_size_pt(shape, paragraph, int(paragraph.level or 0))
    base = size if size is not None else 18.0
    rpr = fld.find(qn("a:rPr"))
    if rpr is None:
        rpr = fld.makeelement(qn("a:rPr"), {})
        fld.insert(0, rpr)
    rpr.set("sz", str(int(round(_clamp_font_pt(base + delta) * 100))))
    return True


def _op_font_scale(prs, merged: Dict[str, Any], n_orig: int) -> Set[int]:
    raw_delta = merged.get("delta_pt", merged.get("delta", merged.get("by")))
    try:
        delta = float(raw_delta)
    except (TypeError, ValueError):
        raise PatchError("font_scale requires a numeric delta_pt")
    if not (-50 <= delta <= 50):
        raise PatchError("delta_pt must be within ±50 pt")
    slides = _resolve_bulk_slides(prs, merged, n_orig)
    all_slides = list(prs.slides)
    touched: Set[int] = set()
    for slide in slides:
        changed = False
        for target in _iter_text_targets(slide):
            for paragraph in target.text_frame.paragraphs:
                for run in paragraph.runs:
                    base = _effective_size_pt(target, paragraph, run)
                    run.font.size = Pt(_clamp_font_pt(base + delta))
                    changed = True
                for fld in paragraph._p.findall(qn("a:fld")):
                    changed |= _shift_field_size(target, paragraph, fld, delta)
                changed |= _shift_paragraph_default_sizes(paragraph, delta)
        if changed:
            touched.add(all_slides.index(slide))
    return touched


PAGE_NUMBER_POSITIONS = {"bottom-left", "bottom-center", "bottom-right"}
# name stamped on the boxes add_page_numbers creates; the repeat guard keys on it
PAGE_NUMBER_NAME_PREFIX = "页码 "


def _field_id() -> str:
    return "{%s}" % str(uuid.uuid4()).upper()


def _renew_field_ids(element) -> None:
    """Give every a:fld in a copied element a fresh id — field ids are meant to
    be unique, and a copied slide or shape would otherwise share them."""
    for fld in element.iter(qn("a:fld")):
        fld.set("id", _field_id())


def _op_add_page_numbers(prs, merged: Dict[str, Any]) -> Set[int]:
    skip_first = bool(merged.get("skip_first") or merged.get("skip_cover") or False)
    position = str(merged.get("position") or "bottom-right").strip().lower()
    if position not in PAGE_NUMBER_POSITIONS:
        raise PatchError(f"position must be one of {'/'.join(sorted(PAGE_NUMBER_POSITIONS))}")
    presentation = prs.part._element
    explicit_start = merged.get("start")
    try:
        # without `start`, keep numbering from where the deck already does
        start = int(explicit_start) if explicit_start is not None else int(presentation.get("firstSlideNum") or 1)
    except (TypeError, ValueError):
        raise PatchError("start must be an integer")
    if not (0 <= start <= 9999):
        raise PatchError("start out of range (0..9999)")
    # A slidenum field is live but ignores the deck's "number slides from" in
    # LibreOffice — the renderer behind the preview and the PDF export — so a
    # start other than 1 can only be shown the same way everywhere as plain
    # digits (which then don't follow pages that are added, removed or moved).
    live_fields = start == 1
    try:
        size = float(merged.get("font_size_pt", 12))
    except (TypeError, ValueError):
        raise PatchError("font_size_pt must be numeric")
    if not (6 <= size <= 72):
        raise PatchError("font_size_pt out of range (6..72)")
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)
    box_w = min(1200000, slide_w // 8)
    box_h = min(420000, slide_h // 12)
    margin = min(300000, slide_w // 40)
    touched: Set[int] = set()
    for index, slide in enumerate(prs.slides):
        # idempotency guard: a second run over an already numbered deck is a
        # user error (duplicate numbers), not a silent no-op
        for shape in slide.shapes:
            # a slidenum field from a template numbers the deck just as well
            if any(fld.get("type") == "slidenum" for fld in shape._element.iter(qn("a:fld"))):
                raise PatchError(f"第 {index + 1} 页已有页码；如需重加请先删除旧页码")
            # keyed on the name this op stamps on its own boxes: matching on
            # "text equals the page number" also caught unrelated number tiles
            if str(getattr(shape, "name", "") or "").startswith(PAGE_NUMBER_NAME_PREFIX):
                raise PatchError(f"第 {index + 1} 页似乎已有页码；如需重加请先删除旧页码")
        if skip_first and index == 0:
            continue
        number = str(index + start)
        if position == "bottom-left":
            x, align = margin, PP_ALIGN.LEFT
        elif position == "bottom-center":
            x, align = (slide_w - box_w) // 2, PP_ALIGN.CENTER
        else:
            x, align = slide_w - box_w - margin, PP_ALIGN.RIGHT
        box = slide.shapes.add_textbox(Emu(x), Emu(slide_h - box_h - margin), Emu(box_w), Emu(box_h))
        box.name = f"{PAGE_NUMBER_NAME_PREFIX}{number}"
        tf = box.text_frame
        tf.word_wrap = False
        try:
            tf.auto_size = None
        except Exception:
            pass
        paragraph = tf.paragraphs[0]
        paragraph.alignment = align
        run = paragraph.add_run()
        run.text = number
        run.font.size = Pt(size)
        if live_fields:
            # a real slide-number field rather than the digit itself, so the
            # number follows its page when slides are added, removed or reordered
            fld = parse_xml(f'<a:fld {nsdecls("a")} id="{_field_id()}" type="slidenum"/>')
            for tag in ("a:rPr", "a:t"):
                child = run._r.find(qn(tag))
                if child is not None:
                    fld.append(child)
            paragraph._p.replace(run._r, fld)
        touched.add(index)
    return touched


_IMAGE_MAGIC_PNG = b"\x89PNG\r\n\x1a\n"


def _decode_image_payload(merged: Dict[str, Any]) -> bytes:
    b64 = merged.get("image_base64")
    path = merged.get("image_path")
    if b64:
        import base64
        import binascii

        if not isinstance(b64, str):
            raise PatchError("image_base64 must be a base64 string")
        try:
            data = base64.b64decode(b64, validate=True)
        except (binascii.Error, ValueError):
            raise PatchError("image_base64 解码失败：不是合法的 base64")
    elif path:
        source = Path(str(path))
        if not source.is_file():
            raise PatchError(f"image_path 不存在或不可读：{source.name}")
        if source.stat().st_size > 30 * 1024 * 1024:
            raise PatchError("图片超过 30 MB 限制")
        data = source.read_bytes()
    else:
        raise PatchError("replace_image 需要 image_base64 或 image_path")
    if len(data) > 30 * 1024 * 1024:
        raise PatchError("图片超过 30 MB 限制")
    if not (data.startswith(_IMAGE_MAGIC_PNG) or data.startswith(b"\xff\xd8\xff")):
        raise PatchError("只支持 png / jpg 图片（检测到其他格式）")
    return data


def _apply_replace_image(slide, shape, merged: Dict[str, Any]) -> None:
    import io

    if str(getattr(shape, "shape_type", "")).find("PICTURE") < 0:
        # shape_type for pictures renders as "PICTURE (13)"
        raise PatchError(f"shape 不是图片对象：{merged.get('shape_id')}")
    data = _decode_image_payload(merged)
    image_part, rId = slide.part.get_or_add_image_part(io.BytesIO(data))
    blip = shape._element.blipFill.blip
    blip.set(qn("r:embed"), rId)


def _blips_by_image_part(part) -> Dict[str, List[Any]]:
    """part（页/版式/母版）内全部 a:blip 按 rEmbed 归组：{rId: [blip, ...]}。

    r:link 外链图没有 image part，跳过；rId 解析不到目标 part 的也跳过。
    """
    groups: Dict[str, List[Any]] = {}
    for blip in part._element.iter(qn("a:blip")):
        rid = blip.get(qn("r:embed"))
        if not rid:
            continue
        try:
            related = part.related_part(rid)
        except Exception:  # noqa: BLE001 — 悬空 rId 等同没有 image part
            continue
        if getattr(related, "sha1", None) is None:
            continue
        groups.setdefault(rid, []).append(blip)
    return groups


def _apply_replace_image_all(
    prs, slide, shape, merged: Dict[str, Any], patch: Dict[str, Any]
) -> Set[int]:
    """v0.7 #4：换 logo——全稿同一张图片一并替换（all_occurrences=true）。

    以源图片 image part 的 SHA-1 为「同一张图」的判据：同一包内 python-pptx 按
    内容去重 image part，所以同一张图在所有页/版式/母版上共享同一个 part。
    每个受影响的 part 各自 get_or_add_image_part（同样按内容去重）拿到自己的
    rId，再把匹配的 a:blip/@rEmbed 改指过去；帧的位置尺寸不动。版式/母版的改动
    不计入 slide 触达（passthrough 只还原 slide part）。返回 XML 变化的页索引。
    """
    import io

    if str(getattr(shape, "shape_type", "")).find("PICTURE") < 0:
        raise PatchError(f"shape 不是图片对象：{merged.get('shape_id')}")
    data = _decode_image_payload(merged)
    source_blip = shape._element.blipFill.blip
    source_rid = source_blip.get(qn("r:embed"))
    if not source_rid:
        raise PatchError("源图片是外部链接图（r:link），无法按内容匹配全稿替换")
    try:
        source_sha1 = slide.part.related_part(source_rid).sha1
    except Exception as exc:  # noqa: BLE001
        raise PatchError("源图片缺少 image part，无法按内容匹配全稿替换") from exc

    containers = [(page.part, index) for index, page in enumerate(prs.slides)]
    for master in prs.slide_masters:
        containers.append((master.part, None))
        for layout in master.slide_layouts:
            containers.append((layout.part, None))

    touched: Set[int] = set()
    replaced = 0
    for part, slide_index in containers:
        matching = {
            rid: blips for rid, blips in _blips_by_image_part(part).items()
            if part.related_part(rid).sha1 == source_sha1
        }
        if not matching:
            continue
        image_part, new_rid = part.get_or_add_image_part(io.BytesIO(data))
        for rid, blips in matching.items():
            for blip in blips:
                blip.set(qn("r:embed"), new_rid)
                replaced += 1
            try:
                # 换指后该 rId 已无引用：删掉旧关系，旧图不再进包
                part.drop_rel(rid)
            except Exception:  # noqa: BLE001 — 残留关系不影响结果
                pass
        if slide_index is not None:
            touched.add(slide_index)

    meta = patch.get("meta")
    if not isinstance(meta, dict):
        meta = {}
        patch["meta"] = meta
    meta["replaced"] = replaced
    meta["slides"] = sorted(touched)
    return touched


_COLOR_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


def _bg_color(value: Any, label: str) -> str:
    text = str(value or "").strip().lstrip("#")
    if not _COLOR_RE.fullmatch(text):
        raise PatchError(f"{label} must be a 6-digit hex color (RRGGBB)")
    return text.upper()


def _apply_slide_background(slide, merged: Dict[str, Any]) -> None:
    gradient = merged.get("gradient")
    cSld = slide._element.cSld
    old_bg = cSld.find(qn("p:bg"))
    if old_bg is not None:
        cSld.remove(old_bg)
    if isinstance(gradient, dict):
        start = _bg_color(gradient.get("from", gradient.get("start")), "gradient.from")
        end = _bg_color(gradient.get("to", gradient.get("end")), "gradient.to")
        try:
            angle = float(gradient.get("angle", 90))
        except (TypeError, ValueError):
            angle = 90.0
        angle = max(0.0, min(359.9, angle))
        fill_xml = (
            f'<a:gradFill {nsdecls("a")} rotWithShape="1"><a:gsLst>'
            f'<a:gs pos="0"><a:srgbClr val="{start}"/></a:gs>'
            f'<a:gs pos="100000"><a:srgbClr val="{end}"/></a:gs>'
            f'</a:gsLst><a:lin ang="{int(angle * 60000)}" scaled="1"/></a:gradFill>'
        )
    else:
        color = _bg_color(merged.get("color"), "color")
        fill_xml = f'<a:solidFill {nsdecls("a")}><a:srgbClr val="{color}"/></a:solidFill>'
    bg = parse_xml(f'<p:bg {nsdecls("p", "a")}><p:bgPr>{fill_xml}<a:effectLst/></p:bgPr></p:bg>')
    cSld.insert(0, bg)


# ---------- v0.5 #1: theme_rebrand 整套重主题 ----------
# theme part 是 python-pptx 未注册的 OPC part（blob 载荷），直接改 XML 后写回 _blob。
THEME_SLOTS = (
    "dk1", "lt1", "dk2", "lt2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink",
)
# PowerPoint UI 名称（Text 1 / Background 1 …）→ theme 槽位
_THEME_SLOT_LOOKUP = {
    **{slot.lower(): slot for slot in THEME_SLOTS},
    "text1": "dk1", "background1": "lt1",
    "text2": "dk2", "background2": "lt2",
    "hyperlink": "hlink", "followedhyperlink": "folHlink", "followed_hyperlink": "folHlink",
}


def _iter_theme_parts(prs):
    seen = set()
    for master in prs.slide_masters:
        try:
            theme = master.part.part_related_by(RT.THEME)
        except KeyError:
            continue
        if theme.partname in seen:
            continue
        seen.add(theme.partname)
        yield theme


def _theme_hex(value: Any, slot: str) -> str:
    text = str(value or "").strip().lstrip("#").upper()
    if not _COLOR_RE.fullmatch(text):
        raise PatchError(f"palette[{slot}] 需要 6-digit hex（如 1A1A2E）：{value!r}")
    return text


def _rewrite_theme(root, palette: Dict[str, str], fonts: Dict[str, str]) -> None:
    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    scheme = root.find(f".//{ns}clrScheme")
    if scheme is not None:
        for slot, hexval in palette.items():
            slot_el = scheme.find(f"{ns}{slot}")
            if slot_el is None:
                raise PatchError(f"theme 缺少 {slot} 槽位")
            for child in list(slot_el):
                slot_el.remove(child)
            srgb = slot_el.makeelement(f"{ns}srgbClr", {"val": hexval})
            slot_el.append(srgb)
    if fonts:
        font_scheme = root.find(f".//{ns}fontScheme")
        if font_scheme is not None:
            for which in ("major", "minor"):
                name = fonts.get(which)
                if not name:
                    continue
                container = font_scheme.find(f"{ns}{which}Font")
                if container is None:
                    raise PatchError(f"theme 缺少 {which}Font")
                # latin/ea/cs 都要写：CJK 文字走 ea 槽，只写 latin 换不动中文
                anchor = None
                for tag in ("latin", "ea", "cs"):
                    el = container.find(f"{ns}{tag}")
                    if el is None:
                        el = container.makeelement(f"{ns}{tag}", {})
                        if anchor is None:
                            container.insert(0, el)
                        else:
                            anchor.addnext(el)
                    el.set("typeface", str(name))
                    anchor = el


def _op_theme_rebrand(prs, merged: Dict[str, Any], n_orig: int) -> Set[int]:
    raw_palette = merged.get("palette") or merged.get("colors") or {}
    raw_fonts = merged.get("fonts") or {}
    if not isinstance(raw_palette, dict) or not isinstance(raw_fonts, dict):
        raise PatchError("theme_rebrand 需要 palette/fonts 对象")
    palette: Dict[str, str] = {}
    for key, value in raw_palette.items():
        slot = _THEME_SLOT_LOOKUP.get(str(key).strip().lower())
        if slot is None:
            raise PatchError(
                f"未知主题槽位 {key}（支持：{', '.join(THEME_SLOTS)}）"
            )
        palette[slot] = _theme_hex(value, slot)
    fonts: Dict[str, str] = {}
    for key in ("major", "minor"):
        name = raw_fonts.get(key)
        if name is not None and str(name).strip():
            fonts[key] = str(name).strip()
    for key in raw_fonts:
        if str(key).strip().lower() not in ("major", "minor"):
            raise PatchError(f"未知字体槽位 {key}（支持：major, minor）")
    if not palette and not fonts:
        raise PatchError("theme_rebrand 需要 palette 或 fonts 至少一项")

    themes = list(_iter_theme_parts(prs))
    if not themes:
        raise PatchError("文稿没有 theme part，无法重主题")
    for theme in themes:
        root = parse_xml(theme.blob)
        _rewrite_theme(root, palette, fonts)
        theme._blob = etree_bytes(root)
    return set(range(n_orig))


def etree_bytes(root) -> bytes:
    """OPC part 的 XML 序列化：声明 + UTF-8（与 python-pptx 保存格式一致）。"""
    from lxml import etree as _etree

    return _etree.tostring(
        root, xml_declaration=True, encoding="UTF-8", standalone=True
    )


# ---------- v0.5 #2: recolor 硬编码颜色映射 ----------
# 与 theme_rebrand 互补：theme 管主题引用色，recolor 扫全稿（页面+版式+母版）
# 的 a:srgbClr（solidFill/渐变 stop/线条色/文字色）按映射替换。


def _op_recolor(prs, merged: Dict[str, Any], n_orig: int) -> Set[int]:
    raw = merged.get("mapping") or {}
    if not isinstance(raw, dict) or not raw:
        raise PatchError('recolor 需要非空 mapping（如 {"FF0000":"0066CC"}）')
    mapping: Dict[str, str] = {}
    for key, value in raw.items():
        source = str(key or "").strip().lstrip("#").upper()
        target = _bg_color(value, f"mapping[{key}]")
        if not _COLOR_RE.fullmatch(source):
            raise PatchError(f"mapping 源颜色需要 6-digit hex：{key!r}")
        mapping[source] = target

    containers: List[Any] = list(prs.slides)
    for master in prs.slide_masters:
        containers.append(master)
        containers.extend(master.slide_layouts)
    slide_index_of = {id(slide): index for index, slide in enumerate(prs.slides)}
    touched: Set[int] = set()
    replaced = 0
    for container in containers:
        changed = 0
        for node in container._element.iter(qn("a:srgbClr")):
            value = str(node.get("val") or "").strip().upper()
            if value in mapping:
                node.set("val", mapping[value])
                changed += 1
        replaced += changed
        if changed and id(container) in slide_index_of:
            touched.add(slide_index_of[id(container)])
    if replaced == 0:
        raise PatchError(f"未找到要替换的颜色：{', '.join(sorted(mapping))}")
    return touched


# ---------- v0.5 #4: set_transition 页面切换动画 ----------
# python-pptx 无切换 API，手工组 <p:transition>（CT_Slide 序列位：
# cSld → clrMapOvr → transition → timing → extLst，插错位 PowerPoint 会拒开）。

# effect → 允许的 dir 取值（空集 = 该效果无 dir 属性；不传 dir 则省略用 OOXML 默认）
_TRANSITION_DIRS = {
    "fade": frozenset(),
    "cut": frozenset(),
    "dissolve": frozenset(),
    "random": frozenset(),
    "circle": frozenset(),
    "diamond": frozenset(),
    "plus": frozenset(),
    "newsflash": frozenset(),
    "wedge": frozenset(),
    "wheel": frozenset(),
    "push": frozenset({"l", "r", "u", "d"}),
    "wipe": frozenset({"l", "r", "u", "d"}),
    "pull": frozenset({"l", "r", "u", "d", "ld", "lu", "rd", "ru"}),
    "cover": frozenset({"l", "r", "u", "d", "ld", "lu", "rd", "ru"}),
    "zoom": frozenset({"in", "out"}),
    "blinds": frozenset({"horz", "vert"}),
    "checker": frozenset({"horz", "vert"}),
    "comb": frozenset({"horz", "vert"}),
    "randomBar": frozenset({"horz", "vert"}),
    "split": frozenset({"horz", "vert"}),
    "strips": frozenset({"ld", "ru"}),
}

_TRANSITION_ALIASES = {
    "randombar": "randomBar",
    "random_bar": "randomBar",
    "淡入": "fade",
    "淡出": "fade",
    "淡化": "fade",
    "推入": "push",
    "推送": "push",
    "擦除": "wipe",
    "切割": "cut",
    "溶解": "dissolve",
    "覆盖": "cover",
    "随机": "random",
    "缩放": "zoom",
    "百叶窗": "blinds",
    "棋盘": "checker",
    "梳理": "comb",
    "分割": "split",
    "条纹": "strips",
    "楔形": "wedge",
    "轮辐": "wheel",
    "圆形": "circle",
    "菱形": "diamond",
    "十字": "plus",
    "新闻纸": "newsflash",
}

_TRANSITION_SPEEDS = {"slow": "slow", "慢": "slow", "med": "med", "medium": "med",
                      "中": "med", "normal": "med", "fast": "fast", "快": "fast"}

_TRANSITION_NONE = {"none", "off", "remove", "无", "移除", "删除"}


def _transition_effect(merged: Dict[str, Any]) -> str:
    raw = merged.get("effect")
    if raw is None:
        raw = merged.get("transition")
    if raw is None:
        raise PatchError("set_transition 需要 effect（如 fade/push/wipe；none 为移除切换）")
    name = str(raw).strip()
    lowered = name.lower()
    if lowered in _TRANSITION_NONE:
        return "none"
    canonical = _TRANSITION_ALIASES.get(name) or _TRANSITION_ALIASES.get(lowered, lowered)
    if canonical not in _TRANSITION_DIRS:
        raise PatchError(
            f"未知切换效果 {name!r}（支持：{'/'.join(sorted(_TRANSITION_DIRS))}）"
        )
    return canonical


def _remove_transition(sld) -> None:
    for node in sld.findall(qn("p:transition")):
        sld.remove(node)


def _build_transition(effect: str, merged: Dict[str, Any]):
    attrs = ""
    speed = merged.get("speed")
    if speed is not None:
        canonical = _TRANSITION_SPEEDS.get(str(speed).strip().lower())
        if canonical is None:
            raise PatchError(f"speed 无效：{speed!r}（支持 slow/med/fast）")
        attrs += f' spd="{canonical}"'
    adv_click = merged.get("advance_on_click", merged.get("adv_click"))
    if adv_click is not None:
        if not isinstance(adv_click, bool):
            raise PatchError(f"advance_on_click 需要 bool：{adv_click!r}")
        attrs += f' advClick="{"1" if adv_click else "0"}"'
    adv_after = merged.get("advance_after", merged.get("advance_after_seconds"))
    if adv_after is not None:
        try:
            seconds = float(adv_after)
        except (TypeError, ValueError):
            raise PatchError(f"advance_after 需要秒数：{adv_after!r}")
        if seconds <= 0 or seconds > 3600:
            raise PatchError(f"advance_after 超出范围（0-3600 秒）：{adv_after!r}")
        attrs += f' advTm="{int(round(seconds * 1000))}"'

    inner_attrs = ""
    if _TRANSITION_DIRS[effect]:
        direction = merged.get("direction") or merged.get("dir")
        if direction is not None:
            direction = str(direction).strip()
            if direction not in _TRANSITION_DIRS[effect]:
                allowed = "/".join(sorted(_TRANSITION_DIRS[effect]))
                raise PatchError(f"效果 {effect} 不支持方向 {direction!r}（允许 {allowed}）")
            inner_attrs = f' dir="{direction}"'
    return parse_xml(
        f'<p:transition{attrs} xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        f"<p:{effect}{inner_attrs}/></p:transition>"
    )


def _set_transition(sld, effect: str, merged: Dict[str, Any]) -> None:
    _remove_transition(sld)
    if effect == "none":
        return
    transition = _build_transition(effect, merged)
    # CT_Slide 序列：transition 排在 timing/extLst 之前、cSld/clrMapOvr 之后
    anchor = None
    for tag in ("p:timing", "p:extLst"):
        node = sld.find(qn(tag))
        if node is not None:
            anchor = node
            break
    if anchor is not None:
        anchor.addprevious(transition)
    else:
        sld.append(transition)


def _op_set_transition(prs, merged: Dict[str, Any], n_orig: int) -> Set[int]:
    effect = _transition_effect(merged)
    if merged.get("slide_index") is not None:
        index = _get_slide_param(merged, ("slide_index",), "slide_index")
        if index is None or not (0 <= index < n_orig):
            raise PatchError(f"slide_index 超出范围：{merged.get('slide_index')!r}（0..{n_orig - 1}）")
        targets = [index]
    elif merged.get("pages") is not None:
        # pages:"all"（含 全部/*）与 hide_slide 同语义 = 整套页；其余走 1-based 页码选择器
        pages = merged.get("pages")
        if pages in ("", "all", "ALL", "全部", "*"):
            targets = list(range(n_orig))
        else:
            targets = parse_slide_spec(pages, n_orig)
    else:
        targets = list(range(n_orig))
    for index in targets:
        _set_transition(prs.slides[index]._element, effect, merged)
    return set(targets)


# ---------- v0.5 #5: hide_slide / show_slide 隐藏页 ----------
# show 属性挂在 presentation.xml 的 <p:sldId show="0"/>：播放、导 PDF、打印
# 都会跳过隐藏页，但页码/对象结构不动（不同于删页）。

def _op_slide_visibility(prs, merged: Dict[str, Any], n_orig: int, hide: bool) -> Set[int]:
    pages = merged.get("pages")
    if pages in (None, "", "all", "ALL", "全部", "*"):
        targets = list(range(n_orig))
    else:
        targets = parse_slide_spec(pages, n_orig)
    sld_ids = _sld_ids(prs)
    for index in targets:
        element = sld_ids[index]
        if hide:
            element.set("show", "0")
        elif element.get("show") is not None:
            # 缺省即可见；清掉属性而不是写 show="1"，保持与 PowerPoint 存盘一致
            del element.attrib["show"]
    return set(targets)


# ---------- v0.5 #7: fix_issues 确定性自修 ----------
# 判定与 services/lint.py 共用同一套几何启发式，修什么由 lint 报什么决定；
# 重叠（shape_overlap）没有确定性答案，只告警不修。

def _fix_font_bounds(shape, min_pt: float, max_pt: float) -> bool:
    if not getattr(shape, "has_text_frame", False):
        return False
    changed = False
    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if run.font.size is None:
                continue
            pt = float(run.font.size.pt)
            clamped = min(max(pt, min_pt), max_pt)
            if clamped != pt:
                run.font.size = Pt(clamped)
                changed = True
    return changed


def _fix_text_overflow(shape, min_pt: float) -> bool:
    """缩字号直到装下：显式字号缺省时先落一个默认值再缩。"""
    from services import lint as lint_mod

    if not getattr(shape, "has_text_frame", False):
        return False
    text = str(shape.text or "")
    if not text.strip():
        return False
    changed = False
    if not lint_mod._run_sizes(shape):
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(lint_mod.DEFAULT_FONT_PT)
                changed = True
    # 局部 bbox（组内子形状的坐标缩放通常 ≈1，溢出估算够用）
    bbox = (_int_or0(shape.left), _int_or0(shape.top), _int_or0(shape.width), _int_or0(shape.height))
    for _ in range(int(lint_mod.DEFAULT_FONT_PT) + 8):
        if lint_mod.text_fits(shape, bbox):
            break
        shrunk = False
        for paragraph in shape.text_frame.paragraphs:
            for run in paragraph.runs:
                if run.font.size is None:
                    continue
                pt = float(run.font.size.pt)
                if pt > min_pt:
                    run.font.size = Pt(max(min_pt, pt - 1.0))
                    shrunk = True
                    changed = True
        if not shrunk:
            break  # 全部到下限仍装不下：保住下限，剩余问题留给 lint 再报
    return changed


def _int_or0(value) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return 0


def _fix_into_canvas(shape, slide_w: int, slide_h: int) -> bool:
    """收回画布：先裁超宽高，再平移到界内。"""
    if shape.width is None or shape.height is None:
        return False
    changed = False
    width, height = _int_or0(shape.width), _int_or0(shape.height)
    if width > slide_w:
        shape.width = slide_w
        width = slide_w
        changed = True
    if height > slide_h:
        shape.height = slide_h
        height = slide_h
        changed = True
    left, top = _int_or0(shape.left), _int_or0(shape.top)
    new_left = min(max(left, 0), slide_w - width)
    new_top = min(max(top, 0), slide_h - height)
    if new_left != left:
        shape.left = new_left
        changed = True
    if new_top != top:
        shape.top = new_top
        changed = True
    return changed


def _op_fix_issues(prs, merged: Dict[str, Any], n_orig: int) -> Set[int]:
    from services import lint as lint_mod

    kinds = merged.get("kinds")
    if isinstance(kinds, str):
        kinds = [kinds]
    kinds = set(kinds) if kinds else set(lint_mod.FIXABLE_KINDS)
    unknown = kinds - set(lint_mod.FIXABLE_KINDS)
    if unknown:
        raise PatchError(f"fix_issues 不支持的问题类型：{sorted(unknown)}")
    pages = merged.get("pages")
    if pages in (None, "", "all", "ALL", "全部", "*"):
        targets = list(range(n_orig))
    else:
        targets = parse_slide_spec(pages, n_orig)
    slide_w, slide_h = _int_or0(prs.slide_width), _int_or0(prs.slide_height)
    touched: Set[int] = set()
    for index in targets:
        changed = False
        for shape, _bbox, _is_group in lint_mod._iter_shapes(prs.slides[index].shapes):
            if "font_size_out_of_range" in kinds:
                changed |= _fix_font_bounds(shape, lint_mod.MIN_FONT_PT, lint_mod.MAX_FONT_PT)
            if "text_overflow" in kinds and not lint_mod.text_fits(shape, _bbox):
                changed |= _fix_text_overflow(shape, lint_mod.MIN_FONT_PT)
            if "shape_off_canvas" in kinds:
                changed |= _fix_into_canvas(shape, slide_w, slide_h)
        if changed:
            touched.add(index)
    return touched


# ---------- v0.5 #6: edit_props 文档元数据 / set_alt_text 替代文本 ----------

# docProps/core.xml 里可写的常用槽位（python-pptx core_properties 同名属性）
_PROPS_FIELDS = ("title", "author", "subject", "keywords", "comments", "category")
_PROPS_FIELD_ALIASES = {
    "title": "title", "标题": "title",
    "author": "author", "作者": "author", "creator": "author",
    "subject": "subject", "主题": "subject", "topic": "subject",
    "keywords": "keywords", "关键词": "keywords", "tags": "keywords",
    "comments": "comments", "备注": "comments", "comment": "comments",
    "description": "comments",
    "category": "category", "分类": "category",
}

MAX_ALT_TEXT_CHARS = 1000

# agent 的操作对象自带这些元数据（UI / auto_apply 把整份 op 原样交给 /apply）：
# 它们不是文档属性——尤其 description，别当成 comments 的别名写进 core.xml
_PROPS_META_KEYS = frozenset((
    "action", "payload", "label", "slide_index", "shape_id", "pages",
    "id", "source", "type", "meta", "before", "description", "reason", "note", "scope",
))


def _op_edit_props(prs, merged: Dict[str, Any], n_orig: int) -> Set[int]:
    core = prs.core_properties
    nested = merged.get("props")
    if isinstance(nested, dict) and nested:
        # v0.7：字段也可以收在 props 对象里（{"action":"edit_props","props":{"title":"…"}}）
        merged = {**{key: value for key, value in merged.items() if key != "props"}, **nested}
    updates: Dict[str, Any] = {}
    for key, value in merged.items():
        if key in _PROPS_META_KEYS:
            continue
        field = _PROPS_FIELD_ALIASES.get(str(key).strip().lower()) or \
            _PROPS_FIELD_ALIASES.get(str(key).strip())
        if field is None:
            raise PatchError(
                f"未知属性 {key}（支持：{', '.join(_PROPS_FIELDS)}）"
            )
        if value is None:
            continue
        if isinstance(value, (list, tuple)):
            value = ", ".join(str(item) for item in value)
        updates[field] = str(value)
    if not updates:
        raise PatchError(
            f"edit_props 需要至少一个字段（{', '.join(_PROPS_FIELDS)}）"
        )
    for field, value in updates.items():
        setattr(core, field, value)
    return set()  # 元数据不属于任何一页


def _shape_cnvpr(shape):
    """形状自己的 p:cNvPr（id/name/descr 挂这里）。nv*Pr 块是元素首子节点，
    取第一个 cNvPr 后代即命中；图片/表格/组合/连线容器名不同但结构一致。"""
    from lxml import etree as _etree

    for node in shape._element.iter():
        if isinstance(node.tag, str) and _etree.QName(node).localname == "cNvPr":
            return node
    return None


def _apply_set_alt_text(shape, merged: Dict[str, Any]) -> None:
    text = merged.get("alt_text")
    if text is None:
        text = merged.get("descr")
    if text is None:
        raise PatchError("set_alt_text 需要 alt_text（空字符串清除）")
    text = str(text)
    if len(text) > MAX_ALT_TEXT_CHARS:
        raise PatchError(f"alt_text too long (max {MAX_ALT_TEXT_CHARS} chars)")
    node = _shape_cnvpr(shape)
    if node is None:
        raise PatchError("对象缺少 cNvPr，无法设置替代文本")
    if text:
        node.set("descr", text)
    else:
        node.attrib.pop("descr", None)  # 清除而不是留空串


# ---------- v0.5 #3: merge 从另一 deck 拉页（跨包克隆） ----------
# 源与目标属于不同 OPC 包：slide XML 深拷贝之外，版式/母版/主题/图片/图表等
# 关系目标按源 part 树递归复制进目标包（partname 挪到空闲槽位），rId 重映射。

_PARTNAME_PREFIX_RE = re.compile(r"^[^\d]+")


def _next_partname(taken: Set[str], directory: str, prefix: str, ext: str) -> PackURI:
    index = 1
    while f"{directory}/{prefix}{index}{ext}" in taken:
        index += 1
    name = f"{directory}/{prefix}{index}{ext}"
    taken.add(name)
    return PackURI(name)


def _copy_part_tree(src_part, dst_package, cache: Dict[str, Any], taken: Set[str]):
    """把另一个包里的 part（含其关系闭包）复制到目标包；同一次合并内按源
    partname 去重（多页共享同一版式/图片时只复制一份）。"""
    key = str(src_part.partname)
    if key in cache:
        return cache[key]
    from pptx.opc.package import Part as _OpcPart

    name = str(src_part.partname)
    directory, filename = name.rsplit("/", 1)
    stem, dot, ext = filename.rpartition(".")
    match = _PARTNAME_PREFIX_RE.match(stem)
    prefix = match.group(0) if match else stem
    new_part = _OpcPart(
        _next_partname(taken, directory, prefix, f".{ext}" if dot else ""),
        src_part.content_type,
        dst_package,
        src_part.blob,
    )
    cache[key] = new_part
    for rel in src_part.rels.values():
        if rel.is_external:
            new_part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            child = _copy_part_tree(rel.target_part, dst_package, cache, taken)
            new_part.relate_to(child, rel.reltype)
    return new_part


def _merge_foreign_slide(dst_prs, src_slide, cache: Dict[str, Any], taken: Set[str]):
    """单页跨包克隆：内容/背景/切换全量复制，版式链与资源 rels 重新家园化。"""
    blank = dst_prs.slide_layouts[6] if len(dst_prs.slide_layouts) > 6 else dst_prs.slide_layouts[0]
    new_slide = dst_prs.slides.add_slide(blank)
    _dedupe_slide_partname(new_slide)
    taken.add(str(new_slide.part.partname))
    for shape in list(new_slide.shapes):
        _remove_shape(shape)
    dst_tree = new_slide.shapes._spTree
    for child in src_slide.shapes._spTree:
        if child.tag in (qn("p:nvGrpSpPr"), qn("p:grpSpPr")):
            continue
        copied = copy.deepcopy(child)
        _renew_field_ids(copied)
        dst_tree.append(copied)
    src_cSld = src_slide._element.cSld
    dst_cSld = new_slide._element.cSld
    src_bg = src_cSld.find(qn("p:bg"))
    if src_bg is not None:
        dst_bg = dst_cSld.find(qn("p:bg"))
        if dst_bg is not None:
            dst_cSld.remove(dst_bg)
        dst_cSld.insert(0, copy.deepcopy(src_bg))
    for tag in ("p:transition", "p:timing"):
        src_el = src_slide._element.find(qn(tag))
        if src_el is not None:
            new_slide._element.append(copy.deepcopy(src_el))
    # 版式随页搬迁（连带母版/主题），保证占位符继承与背景不丢
    layout_copy = _copy_part_tree(
        src_slide.slide_layout.part, dst_prs.part.package, cache, taken
    )
    for rId, rel in list(new_slide.part.rels.items()):
        if rel.reltype == RT.SLIDE_LAYOUT:
            new_slide.part.drop_rel(rId)
    new_slide.part.relate_to(layout_copy, RT.SLIDE_LAYOUT)
    remap: Dict[str, str] = {}
    for rId, rel in list(src_slide.part.rels.items()):
        if rel.reltype in (RT.SLIDE_LAYOUT, RT.NOTES_SLIDE):
            continue
        if rel.is_external:
            new_rId = new_slide.part.relate_to(rel.target_ref, rel.reltype, is_external=True)
        else:
            child = _copy_part_tree(rel.target_part, dst_prs.part.package, cache, taken)
            new_rId = new_slide.part.relate_to(child, rel.reltype)
        remap[rId] = new_rId
    if remap:
        _remap_rids(new_slide._element, remap)
    if src_slide.has_notes_slide:
        try:
            new_slide.notes_slide.notes_text_frame.text = (
                src_slide.notes_slide.notes_text_frame.text
            )
        except Exception:
            pass
    return new_slide


def merge_slides_from_file(
    dst_path: Path, src_path: Path, out_path: Path, pages: Any, position: Any
) -> Tuple[int, Set[int]]:
    """把 src 的指定页（1-based 选择器，空=all）克隆进 dst，插到 position。

    返回 (合并页数, 新页占用的 0-based 索引集合)；out_path 由调用方负责清理。
    """
    dst_prs = Presentation(str(dst_path))
    src_prs = Presentation(str(src_path))
    n_src = len(src_prs.slides)
    if pages in (None, "", "all", "ALL", "全部", "*"):
        page_indexes = list(range(n_src))
    else:
        page_indexes = parse_slide_spec(pages, n_src)
    n_dst = len(dst_prs.slides)
    if position is None:
        position = n_dst
    try:
        position = int(position)
    except (TypeError, ValueError):
        raise PatchError(f"position 必须是整数：{position!r}")
    if position < 0 or position > n_dst:
        raise PatchError(f"position 超出范围：{position}（当前文稿 0..{n_dst}）")
    from services.parse import _cap

    max_slides = _cap("PARSE_MAX_SLIDES", 500)
    if n_dst + len(page_indexes) > max_slides:
        raise PatchError(f"合并后页数超过上限（{max_slides} 页）")

    cache: Dict[str, Any] = {}
    taken = {str(part.partname) for part in dst_prs.part.package.iter_parts()}
    for page_index in page_indexes:
        _merge_foreign_slide(dst_prs, src_prs.slides[page_index], cache, taken)
    # 合并页追加在尾部 [n_dst, n_dst+k)：position 即末尾时已就位不动；否则逐个
    # 前移。每挪一页，剩余合并页整体左移一位但相对次序不变 → 第 i 页总在
    # n_dst + i（remove-then-insert 语义下 from 先于 to 计算即可）
    if position < n_dst:
        for offset in range(len(page_indexes)):
            _move_sld_id(dst_prs, n_dst + offset, position + offset)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    dst_prs.save(str(out_path))
    # v0.6 #2：merge 只动 sldIdLst 和新增 part，既有页未触碰 → 原字节回填
    # （外来页 part 名不在 dst 原页序里，不会被还原）
    from . import passthrough

    if passthrough.passthrough_enabled():
        try:
            passthrough.preserve_untouched_slides(dst_path, out_path, touched=set())
        except Exception:  # noqa: BLE001 — 保真失败不阻塞正常保存
            pass
    return len(page_indexes), set(range(position, position + len(page_indexes)))


# ---------- v0.7 #2：段落排版 / 文本框自适应（接 text_layout 引擎） ----------
# 引擎（services/text_layout.py）只管 TextFrame/bodyPr，不碰文件、不解析 shape_id；
# 这里负责目标解析（与 edit 同一套 find_shape/find_table_cell）、参数挑选、
# ValueError → PatchError（中文说明原样保留，/apply 回 4xx）与 meta 记录。

_PARAGRAPH_FORMAT_KEYS = ("paragraphs", "line_spacing", "line_spacing_pt", "space_before_pt",
                          "space_after_pt", "bullet", "bullet_char", "indent_level")
_TEXT_FIT_KEYS = ("autofit", "word_wrap", "anchor", "margins_pt")


def _engine_kwargs(merged: Dict[str, Any], keys: Tuple[str, ...]) -> Dict[str, Any]:
    """从 patch（已合并 payload）里挑出引擎参数；None 一律不传（引擎把缺省当「不动」）。"""
    return {key: merged.get(key) for key in keys if merged.get(key) is not None}


def _record_meta(patch: Dict[str, Any], extra: Dict[str, Any]) -> None:
    meta = patch.get("meta")
    if not isinstance(meta, dict):
        meta = {}
        patch["meta"] = meta
    meta.update(extra)


def _layout_meta(result: Dict[str, Any]) -> Dict[str, Any]:
    """引擎返回的 before/after/changed/summary 原样记进 op meta（apply 调用方可读）。"""
    return {key: result[key] for key in ("changed", "summary", "before", "after")}


def _apply_paragraph_format(patch: Dict[str, Any], merged: Dict[str, Any], frame) -> None:
    """行距/段前段后/项目符号/缩进级别；frame 必须是 TextFrame（形状或表格单元格）。

    changed == [] 是合法的 no-op（与当前排版一致），页面仍算触达（保真透传不回填）。
    """
    from .text_layout import format_paragraphs

    try:
        result = format_paragraphs(frame, **_engine_kwargs(merged, _PARAGRAPH_FORMAT_KEYS))
    except ValueError as exc:  # 引擎的 ValueError → PatchError（4xx），中文说明原样透出
        raise PatchError(str(exc)) from exc
    _record_meta(patch, _layout_meta(result))


def _apply_text_fit(patch: Dict[str, Any], merged: Dict[str, Any], shape) -> None:
    """自动适应 / 换行 / 锚点 / 内边距（bodyPr 层）。只接普通文本形状，表格单元格在
    _apply_one 的 cell_ref 分支已拒绝（表格的对齐/内边距由 a:tcPr 决定）。"""
    from .text_layout import set_text_fit

    try:
        result = set_text_fit(shape, **_engine_kwargs(merged, _TEXT_FIT_KEYS))
    except ValueError as exc:
        raise PatchError(str(exc)) from exc
    _record_meta(patch, _layout_meta(result))


# ---------- v0.7 #3：分节（PowerPoint sections → presentation.xml 的 p14:sectionLst） ----------
# p:extLst 必须是 p:presentation 的最后一个子元素；分节挂在
# p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}" 下的 p14:sectionLst 里，
# 每个 p14:section 带唯一 GUID 的 id 和 p14:sldIdLst（引用 p:sldId/@id）。

SECTION_EXT_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
_P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
MAX_SECTION_NAME_CHARS = 80
MAX_SECTIONS = 60


def _p14(tag: str) -> str:
    return "{%s}%s" % (_P14_NS, tag)


def _normalize_sections(sections: Any, total_slides: int) -> List[Tuple[str, List[int]]]:
    """校验分节定义 → [(name, 0-based 页索引列表)]；sections=[] 表示删除全部分节。

    分节必须连续覆盖全部页面且顺序一致：第 1 节从第 1 页开始，每节紧接上一节。
    pages 走 parse_slide_spec（1-based："1-3" / "1,3,5" / [4,5]），"all" 表示从当前
    位置到末尾的全部页面；名称非空、≤80 字符且唯一。
    """
    if not isinstance(sections, list):
        raise PatchError(f"set_sections 需要 sections 列表（收到 {type(sections).__name__}）")
    if len(sections) > MAX_SECTIONS:
        raise PatchError(f"分节过多（最多 {MAX_SECTIONS} 节）")
    if not sections:
        return []  # 取消全部分节：任何页数都合法
    normalized: List[Tuple[str, List[int]]] = []
    names: Set[str] = set()
    position = 0
    for ordinal, entry in enumerate(sections, start=1):
        if not isinstance(entry, dict):
            raise PatchError(f"第 {ordinal} 节需要是对象 {{name, pages}}")
        name = str(entry.get("name") or "").strip()
        if not name:
            raise PatchError(f"第 {ordinal} 节缺少 name")
        if len(name) > MAX_SECTION_NAME_CHARS:
            raise PatchError(
                f"第 {ordinal} 节名称过长（最多 {MAX_SECTION_NAME_CHARS} 字符）：{name[:20]}…"
            )
        if name in names:
            raise PatchError(f"分节名称重复：{name}")
        names.add(name)
        pages = entry.get("pages")
        if isinstance(pages, str) and pages.strip().lower() == "all":
            indices = list(range(position, total_slides))
        elif pages is None:
            raise PatchError(
                f'第 {ordinal} 节「{name}」缺少 pages（如 "1-3"、[4,5] 或 "all"）'
            )
        else:
            try:
                indices = parse_slide_spec(pages, total_slides)
            except PatchError as exc:
                raise PatchError(f"第 {ordinal} 节「{name}」的 pages 无效：{exc}") from exc
        if not indices:
            raise PatchError(
                f'第 {ordinal} 节「{name}」没有页面（pages={pages!r}；"all" 需前面还有未分配的页）'
            )
        if indices[0] != position:
            raise PatchError(
                f"分节必须连续覆盖全部 {total_slides} 页：第 {ordinal} 节应从第 {position + 1} 页开始"
                f"（「{name}」收到第 {indices[0] + 1} 页）"
            )
        if indices != list(range(position, position + len(indices))):
            raise PatchError(f"第 {ordinal} 节「{name}」的页码不连续（分节内页码必须连续）")
        normalized.append((name, indices))
        position += len(indices)
    if position != total_slides:
        raise PatchError(
            f"分节必须连续覆盖全部 {total_slides} 页：第 {position + 1}–{total_slides} 页未分配"
            '（最后一节可用 pages="all"）'
        )
    return normalized


def _op_set_sections(prs, merged: Dict[str, Any]) -> Set[int]:
    """写入/替换/清除全部分节；只改 presentation.xml，不触碰任何一页。"""
    from lxml import etree

    slide_ids = [str(sld_id.get("id")) for sld_id in prs.slides._sldIdLst]
    sections = _normalize_sections(merged.get("sections"), len(slide_ids))
    presentation = prs._element
    ext_lst = presentation.find(qn("p:extLst"))
    if ext_lst is not None:
        for existing in ext_lst.findall(qn("p:ext")):
            if existing.get("uri") == SECTION_EXT_URI:
                ext_lst.remove(existing)  # 同 uri 只保留一份：先清旧再写新
    if not sections:
        if ext_lst is not None and len(ext_lst) == 0:
            presentation.remove(ext_lst)  # 空的 extLst 没必要留
        return set()
    if ext_lst is None:
        ext_lst = etree.SubElement(presentation, qn("p:extLst"))
    else:
        presentation.remove(ext_lst)
        presentation.append(ext_lst)  # extLst 必须是 p:presentation 的最后一个子元素
    ext = etree.SubElement(ext_lst, qn("p:ext"))
    ext.set("uri", SECTION_EXT_URI)
    section_lst = etree.SubElement(ext, _p14("sectionLst"), nsmap={"p14": _P14_NS})
    for name, indices in sections:
        node = etree.SubElement(section_lst, _p14("section"))
        node.set("name", name)
        node.set("id", "{%s}" % str(uuid.uuid4()).upper())
        id_lst = etree.SubElement(node, _p14("sldIdLst"))
        for index in indices:
            etree.SubElement(id_lst, _p14("sldId")).set("id", slide_ids[index])
    return set()  # 元数据不属于任何一页


def read_sections(prs) -> List[Dict[str, Any]]:
    """读取 PowerPoint 分节 → [{"name": str, "slides": [0-based 页索引]}]。

    没有分节返回 []。按 p:sldId/@id 对回页序；不在任何分节里的页不出现。
    """
    order = {str(sld_id.get("id")): index for index, sld_id in enumerate(prs.slides._sldIdLst)}
    sections: List[Dict[str, Any]] = []
    for ext in prs._element.iter(qn("p:ext")):
        if ext.get("uri") != SECTION_EXT_URI:
            continue
        for node in ext.iter(_p14("section")):
            slides: List[int] = []
            for sld_id in node.iter(_p14("sldId")):
                index = order.get(str(sld_id.get("id")))
                if index is not None and index not in slides:
                    slides.append(index)
            sections.append({"name": str(node.get("name") or ""), "slides": slides})
    return sections


# ---------- v0.7 #1：形状样式 / 图片编辑 / 表格样式 / 画形状与线条 / 组合 / 表格转图表 / 大纲建页 ----------
# 引擎（shape_style / picture_edit / table_style / shapes_draw / chart_build / outline）只管
# python-pptx 对象与 OOXML，不碰文件、不解析 shape_id；这里负责目标解析（与 edit 同一套
# find_shape / find_table_cell）、参数挑选、ValueError → PatchError（引擎的中文说明原样
# 保留，/apply 回 4xx）与 meta 记录。新对象的 id 记成 s{n}_id{m}（与 parser 同一套命名），
# 调用方下一轮可直接拿它继续编辑。

_SHAPE_STYLE_KEYS = ("fill", "line", "shadow", "corner_radius", "rotation", "flip_h", "flip_v")
_PICTURE_EDIT_KEYS = ("crop", "rounded", "border", "reset")
_TABLE_STYLE_KEYS = ("preset", "header_fill", "header_text_color", "body_fill", "band_fill", "band",
                     "bold_header", "border", "first_col")
MAX_GROUP_MEMBERS = 50
MAX_OUTLINE_CHARS = 20000
MAX_OUTLINE_SLIDES = 100


def _object_id(slide_index: int, shape_id: Any) -> str:
    return f"s{int(slide_index)}_id{int(shape_id)}"


def _run_engine(patch: Dict[str, Any], function, meta_keys: Tuple[str, ...], **kwargs) -> Any:
    """调 v0.7 引擎：ValueError → PatchError（中文说明原样保留），返回值里 meta_keys 记进 patch.meta。"""
    try:
        result = function(**kwargs)
    except ValueError as exc:
        raise PatchError(str(exc)) from exc
    if isinstance(result, dict):
        _record_meta(patch, {key: result[key] for key in meta_keys if key in result})
    return result


def _graphic_kind(shape) -> Optional[str]:
    """表格 / 图表 / SmartArt / 组合：这几类没有可写样式的 spPr（graphicFrame、grpSp）。"""
    if getattr(shape, "has_table", False):
        return "table"
    if getattr(shape, "has_chart", False):
        return "chart"
    tag = str(getattr(getattr(shape, "_element", None), "tag", "")).rsplit("}", 1)[-1]
    if tag == "grpSp":
        return "group"
    if tag == "graphicFrame":
        diagram_rel_ids = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds"
        is_smartart = getattr(shape, "_element", None).find(".//" + diagram_rel_ids) is not None
        return "smartart" if is_smartart else "frame"
    return None


# 样式参数里「无填充 / 无描边」的简写（引擎只认 {"type": "none"} / {"none": true} 对象写法）
_NO_STYLE_WORDS = ("none", "no_fill", "nofill", "no_line", "transparent", "无填充", "无描边")
_SHADOW_WORDS = {"on": True, "true": True, "1": True, "yes": True, "off": False, "false": False, "0": False, "no": False}


def _is_scheme_color(value: str) -> bool:
    from . import shape_style

    return bool(shape_style._SCHEME_LOOKUP.get(re.sub(r"[\s_-]+", "", value).lower()))


def _style_shorthand(name: str, value: Any) -> Any:
    """样式参数的简写归一（引擎只认对象写法；agent 侧与 /apply 直通共用同一套）：
    shadow: true → {"on": true}；fill: "none" → {"type": "none"}；line / border: false 或 "none" →
    {"none": true}；fill: "accent1" → 主题色。纯色字符串（"1A1A2E"）引擎自己认，原样交回。"""
    if name == "shadow":
        if isinstance(value, bool):
            return {"on": value}
        if isinstance(value, str) and value.strip().lower() in _SHADOW_WORDS:
            return {"on": _SHADOW_WORDS[value.strip().lower()]}
        return value
    if isinstance(value, str) and value.strip().lower() in _NO_STYLE_WORDS:
        return {"type": "none"} if name == "fill" else {"none": True}
    if name != "fill" and value is False:
        return {"none": True}
    if name == "fill" and isinstance(value, str) and _is_scheme_color(value):
        return {"type": "scheme", "value": value.strip()}
    return value


def _colour_shorthand(value: Any) -> Any:
    """表格颜色简写："accent1" 这类主题色名 → {"type": "scheme", "value": …}；其余原样交回。"""
    if isinstance(value, str) and _is_scheme_color(value):
        return {"type": "scheme", "value": value.strip()}
    return value


def _style_kwargs(merged: Dict[str, Any], keys: Tuple[str, ...]) -> Dict[str, Any]:
    """样式参数挑选 + 简写归一（fill / line / shadow 与表格颜色）。"""
    kwargs = _engine_kwargs(merged, keys)
    for name in ("fill", "line", "shadow"):
        if name in kwargs:
            kwargs[name] = _style_shorthand(name, kwargs[name])
    for name in ("header_fill", "header_text_color", "body_fill", "band_fill"):
        if name in kwargs:
            kwargs[name] = _colour_shorthand(kwargs[name])
    return kwargs


def _apply_shape_style(patch: Dict[str, Any], merged: Dict[str, Any], shape, shape_id: str) -> None:
    from . import shape_style

    kind = _graphic_kind(shape)
    if kind == "group":
        raise PatchError(
            f"set_shape_style 不支持组合对象：{shape_id}；请对组内成员逐个设置（read_slides 可取组内 shape_id）"
        )
    if kind == "table":
        raise PatchError(f"set_shape_style 不支持表格：{shape_id}；表格样式请用 table_style")
    if kind == "chart":
        raise PatchError(f"set_shape_style 不支持图表对象：{shape_id}")
    if kind is not None:
        raise PatchError(f"set_shape_style 不支持该图形框对象（SmartArt / OLE 等）：{shape_id}")
    _run_engine(
        patch, shape_style.set_shape_style, ("before", "after", "changed"),
        shape=shape, **_style_kwargs(merged, _SHAPE_STYLE_KEYS),
    )


def _apply_edit_picture(patch: Dict[str, Any], merged: Dict[str, Any], shape, shape_id: str) -> None:
    from pptx.shapes.picture import Picture

    from . import picture_edit

    if not isinstance(shape, Picture):
        raise PatchError(
            f"edit_picture 只能作用于图片对象：{shape_id} 不是图片；请用 inspect_shapes 确认 shape_id"
        )
    kwargs = _engine_kwargs(merged, _PICTURE_EDIT_KEYS)
    if "border" in kwargs:
        kwargs["border"] = _style_shorthand("border", kwargs["border"])
    _run_engine(patch, picture_edit.edit_picture, ("before", "after", "changed"), shape=shape, **kwargs)


def _apply_table_style(patch: Dict[str, Any], merged: Dict[str, Any], frame, shape_id: str) -> None:
    from . import table_style

    if frame is None or not getattr(frame, "has_table", False):
        raise PatchError(
            f"table_style 需要表格对象：{shape_id} 不是表格；"
            "请用 read_slides / read_table 找到表格 shape_id（如 s3_id5，单元格 id 也可以）"
        )
    kwargs = _style_kwargs(merged, _TABLE_STYLE_KEYS)
    if not kwargs:
        raise PatchError(
            "table_style 至少提供一个参数（preset 或 header_fill / header_text_color / body_fill / "
            "band_fill / band / bold_header / border / first_col）"
        )
    _run_engine(patch, table_style.style_table, ("before", "after", "changed", "cells_styled"),
                table=frame.table, **kwargs)


def _apply_add_shape(patch: Dict[str, Any], merged: Dict[str, Any], slide, slide_index: int) -> None:
    from . import shape_style, shapes_draw

    if merged.get("kind") is None:
        raise PatchError("add_shape 需要 kind（如 rectangle / rounded_rectangle / ellipse / right_arrow，中文别名亦可）")
    shape, info = _run_engine(
        patch, shapes_draw.add_shape, (), slide=slide,
        **_engine_kwargs(merged, ("kind", "bbox_emu", "bbox_frac", "text", "name")),
    )
    style = _style_kwargs(merged, ("fill", "line", "shadow", "corner_radius"))
    if style:
        # 可选样式键：建完立刻套上；样式非法时整次 apply 作废（文件还没写）
        _run_engine(patch, shape_style.set_shape_style, (), shape=shape, **style)
    _record_meta(patch, {
        "shape_id": _object_id(slide_index, info["shape_id"]),
        "name": info["name"],
        "bbox_emu": dict(info["bbox_emu"]),
    })


def _apply_add_line(patch: Dict[str, Any], merged: Dict[str, Any], slide, slide_index: int) -> None:
    from . import shapes_draw

    endpoints = {key: merged.get(key) for key in ("x1_emu", "y1_emu", "x2_emu", "y2_emu")}
    bbox = merged.get("bbox_emu")
    if not any(value is not None for value in endpoints.values()) and isinstance(bbox, dict):
        # 没给端点、给了外框：按左上 → 右下的对角线画（与前端卡片对 add_line 的读法一致）
        endpoints = {
            "x1_emu": bbox.get("x"), "y1_emu": bbox.get("y"),
            "x2_emu": None if bbox.get("x") is None or bbox.get("w") is None else bbox["x"] + bbox["w"],
            "y2_emu": None if bbox.get("y") is None or bbox.get("h") is None else bbox["y"] + bbox["h"],
        }
    _conn, info = _run_engine(
        patch, shapes_draw.add_line, (), slide=slide, **endpoints,
        **_engine_kwargs(merged, ("color", "width_pt", "dash", "head", "tail")),
    )
    _record_meta(patch, {"shape_id": _object_id(slide_index, info["shape_id"]), "name": info["name"]})


def _apply_group_objects(patch: Dict[str, Any], merged: Dict[str, Any], slide, slide_index: int) -> None:
    from . import shapes_draw

    raw_ids = merged.get("shape_ids")
    if isinstance(raw_ids, (str, bytes)) or not isinstance(raw_ids, (list, tuple)):
        raise PatchError(f"group_objects 需要 shape_ids 列表（本页顶层对象 id，2–{MAX_GROUP_MEMBERS} 个）")
    ids: List[str] = []
    for value in raw_ids:
        sid = str(value or "").strip()
        if not sid:
            raise PatchError("group_objects 的 shape_ids 含空 id")
        if sid not in ids:
            ids.append(sid)
    if not 2 <= len(ids) <= MAX_GROUP_MEMBERS:
        raise PatchError(f"group_objects 需要 2–{MAX_GROUP_MEMBERS} 个对象（收到 {len(ids)} 个）")
    shapes = []
    for sid in ids:
        target = find_shape(slide, sid)
        if target is None:
            raise PatchConflict(f"shape not found: {sid}")
        shapes.append(target)
    _group, info = _run_engine(
        patch, shapes_draw.group_shapes, (), slide=slide, shapes=shapes,
        **_engine_kwargs(merged, ("name",)),
    )
    _record_meta(patch, {"group_id": _object_id(slide_index, info["group_id"]), "members": ids})


def _apply_ungroup(patch: Dict[str, Any], shape, shape_id: str, slide_index: int) -> None:
    from pptx.shapes.group import GroupShape

    from . import shapes_draw

    if not isinstance(shape, GroupShape):
        raise PatchError(
            f"ungroup 需要组合对象：{shape_id} 不是组合；请用 inspect_shapes 确认 kind=group 的 shape_id"
        )
    _freed, info = _run_engine(patch, shapes_draw.ungroup, (), group=shape)
    _record_meta(patch, {
        "freed": [_object_id(slide_index, member) for member in info["freed"]],
        "scaled": info["scaled"],
    })


def _apply_chart_from_table(patch: Dict[str, Any], merged: Dict[str, Any], slide, slide_index: int) -> None:
    from . import chart_build

    table_id = str(merged.get("table_shape_id") or merged.get("shape_id") or "").strip()
    cell_ref = parse_cell_id(table_id)
    frame_id = cell_ref[0] if cell_ref else table_id
    parsed = parse_shape_id(frame_id)
    if parsed and parsed[0] != slide_index:
        raise PatchError(
            f"table_shape_id 与 slide_index 不一致：{frame_id} 在第 {parsed[0]} 页（0-based），"
            f"收到 slide_index={slide_index}"
        )
    frame = find_shape(slide, frame_id)
    if frame is None or not getattr(frame, "has_table", False):
        raise PatchError(
            "chart_from_table 需要表格对象：table_shape_id 不是本页表格（如 s3_id5；给该表的单元格 id 也可以）"
        )
    result = _run_engine(
        patch, chart_build.chart_from_table, (), slide=slide, table=frame.table,
        build_chart=chart_build.adapt_native_chart(_add_native_chart),
        chart_type=merged.get("chart_type"),
        **_engine_kwargs(merged, ("bbox_emu", "position", "gap_emu", "width_emu", "height_emu",
                                  "title", "categories_from", "replace_table")),
    )
    _record_meta(patch, {
        "chart_shape_id": _object_id(slide_index, result["chart_shape_id"]),
        "categories": result["categories"],
        "series": result["series"],
        "position": result["position"],
        "warnings": list(result["warnings"]),
    })


def _patch_flag(raw: Any, label: str, default: bool) -> bool:
    """布尔参数：缺省取 default；接受 bool、0/1 与 true/false 字符串。"""
    if raw is None:
        return default
    if isinstance(raw, bool):
        return raw
    if isinstance(raw, (int, float)) and raw in (0, 1):
        return bool(raw)
    if isinstance(raw, str):
        text = raw.strip().lower()
        if text in ("true", "1", "yes", "on", "是"):
            return True
        if text in ("false", "0", "no", "off", "否"):
            return False
    raise PatchError(f"{label} 必须是布尔值（true/false）")


def _outline_plan(patch: Dict[str, Any], n_orig: int) -> Tuple[List[Dict[str, Any]], Optional[int], bool]:
    """add_outline_slides 的参数校验 → (逐页规格, after_slide, cover)；不改文稿。

    大纲用 outline.parse_outline 解析：空大纲 / 非法 Markdown 在这里就报 PatchError，
    调用方据此保证「坏大纲不动文稿」。
    """
    from . import outline as outline_mod

    payload = patch.get("payload") if isinstance(patch.get("payload"), dict) else {}
    merged = {**patch, **payload}
    markdown = merged.get("outline")
    if markdown is None:
        markdown = merged.get("markdown")
    if not isinstance(markdown, str) or not markdown.strip():
        raise PatchError("add_outline_slides 需要 outline（Markdown 大纲：# / ## / ### 标题各起一页）")
    if len(markdown) > MAX_OUTLINE_CHARS:
        raise PatchError(f"outline 过长（最多 {MAX_OUTLINE_CHARS} 字符，收到 {len(markdown)}）")
    try:
        spec = outline_mod.parse_outline(markdown)
    except ValueError as exc:
        raise PatchError(str(exc)) from exc
    if len(spec) > MAX_OUTLINE_SLIDES:
        raise PatchError(
            f"outline 页数过多（最多 {MAX_OUTLINE_SLIDES} 页，收到 {len(spec)} 页），请拆分后分批生成"
        )
    raw_after = merged.get("after_slide")
    after: Optional[int] = None
    if raw_after is not None and not (isinstance(raw_after, str) and not raw_after.strip()):
        if isinstance(raw_after, bool) or (isinstance(raw_after, float) and not raw_after.is_integer()):
            raise PatchError("after_slide 必须是 0-based 整数页码，或 null（追加到末尾）")
        try:
            after = int(raw_after)
        except (TypeError, ValueError):
            raise PatchError("after_slide 必须是 0-based 整数页码，或 null（追加到末尾）") from None
        if after < 0 or after >= n_orig:
            raise PatchError(f"after_slide 超出范围：{after}（文稿共 {n_orig} 页，0-based）")
    return spec, after, _patch_flag(merged.get("cover"), "cover", True)


def _append_outline_slides(prs, spec: List[Dict[str, Any]], after_slide: Optional[int], cover: bool) -> None:
    from . import outline as outline_mod

    try:
        outline_mod.append_outline_slides(prs, spec, after_slide=after_slide, cover=cover)
    except ValueError as exc:
        raise PatchError(str(exc)) from exc


def _apply_deck_patches(
    prs, patches: List[Dict[str, Any]], n_orig: int
) -> Set[int]:
    touched: Set[int] = set()
    for patch in patches:
        action = _canonical_action(patch)
        payload = patch.get("payload") or {}
        merged = {**patch, **payload}
        if action == "font_unify":
            touched.update(_op_font_unify(prs, merged, n_orig))
        elif action == "replace_text":
            touched.update(_op_replace_text(prs, merged, n_orig))
        elif action == "font_scale":
            touched.update(_op_font_scale(prs, merged, n_orig))
        elif action == "add_page_numbers":
            touched.update(_op_add_page_numbers(prs, merged))
        elif action == "highlight_text":
            touched.update(_op_highlight_text(prs, merged, n_orig))
        elif action == "theme_rebrand":
            touched.update(_op_theme_rebrand(prs, merged, n_orig))
        elif action == "recolor":
            touched.update(_op_recolor(prs, merged, n_orig))
        elif action == "set_transition":
            touched.update(_op_set_transition(prs, merged, n_orig))
        elif action == "hide_slide":
            touched.update(_op_slide_visibility(prs, merged, n_orig, hide=True))
        elif action == "show_slide":
            touched.update(_op_slide_visibility(prs, merged, n_orig, hide=False))
        elif action == "edit_props":
            touched.update(_op_edit_props(prs, merged, n_orig))
        elif action == "fix_issues":
            touched.update(_op_fix_issues(prs, merged, n_orig))
        elif action == "set_sections":
            touched.update(_op_set_sections(prs, merged))  # 只改 presentation.xml
        else:
            raise PatchError(f"unsupported bulk action: {action}")
    return touched


def apply_patches_to_file(
    src: Path, dst: Path, patches: List[Dict[str, Any]]
) -> Set[int]:
    if not patches:
        raise PatchError("no patches supplied")
    if len(patches) > 100:
        raise PatchError("too many patches (max 100)")
    prs = Presentation(str(src))
    n_orig = len(prs.slides)
    touched: Set[int] = set()
    seen: Set[str] = set()
    # Mixed batches: shape-level ops resolve against the ORIGINAL numbering the
    # caller saw (matching objects.json), then slide-level ops mutate the deck
    # in submission order. Editing content on a just-inserted slide must wait
    # for the next round, after objects are re-parsed.
    shape_patches: List[Dict[str, Any]] = []
    slide_patches: List[Dict[str, Any]] = []
    deck_patches: List[Dict[str, Any]] = []
    for patch in patches:
        if not isinstance(patch, dict):
            raise PatchError("patch must be an object")
        _validate_patch_sizes(patch)
        action = _canonical_action(patch)
        if action == "add_outline_slides":
            # 大纲先校验（空 / 非法 / 页数超限）：任何补丁都还没应用，源文件原样不动
            _outline_plan(patch, n_orig)
        if action in SLIDE_ACTIONS:
            slide_patches.append(patch)
        elif action in DECK_ACTIONS:
            deck_patches.append(patch)
        else:
            shape_patches.append(patch)
    for patch in shape_patches:
        if _canonical_action(patch) == "align_objects":
            touched.add(_apply_align_objects(prs, patch))
        else:
            result = _apply_one(prs, patch, seen)
            if isinstance(result, set):
                # v0.6 #2：批量项（edit_notes.items 等）返回整组触达页，
                # passthrough 按此判定哪些 part 不能原字节还原
                touched.update(result)
            else:
                touched.add(result)
    if deck_patches:
        # deck ops still resolve against base numbering → must run before
        # slide-level ops mutate the deck
        touched.update(_apply_deck_patches(prs, deck_patches, n_orig))
    if slide_patches:
        touched.update(_apply_slide_patches(prs, slide_patches, n_orig))
    dst.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(dst))
    # v0.6 #2：未触碰页的 slide part 原字节写回（动画/自定义 XML 保真）。
    # touched 为原始页索引，按 part 名映射；重排/增删页不影响还原目标。
    from . import passthrough

    if passthrough.passthrough_enabled():
        try:
            passthrough.preserve_untouched_slides(src, dst, touched)
        except Exception:  # noqa: BLE001 — 保真失败不阻塞正常保存
            pass
    return touched
