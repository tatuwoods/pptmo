"""v0.7：Markdown 大纲 → 原生可编辑幻灯片（复用模板母版/版式）。

把一份 Markdown 大纲解析成逐页规格（标题 / 副标题 / 要点层级 / 段落 / 表格 / 备注），
再按模板自带的版式生成页面：封面走「标题幻灯片」版式，内容页走「标题和内容」版式，
文字只写进占位符，字体、颜色、字号全部继承母版——用户随后在对话里继续精修。

- parse_outline：宽松 Markdown → 逐页规格（纯数据，JSON 可序列化）
- pick_layouts：按占位符类型给模板版式分类（cover / content / title_only / section / blank）
- strip_slides：清空页面，母版 / 版式 / 主题 / 备注母版原样保留
- append_outline_slides：按规格建页（partname 去重 + sldIdLst 调序，与 edits.py 同一套 OPC 做法）
- build_from_outline：清空 + 解析 + 建页一步到位

纯函数，只改传入的 python-pptx 对象；不读写文件、不联网，保存交给调用方。
"""
from __future__ import annotations

import math
import re
from typing import Any, Dict, List, Optional, Sequence, Tuple

from lxml import etree
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.opc.packuri import PackURI
from pptx.util import Emu, Inches, Pt

MAX_LEVEL = 7                      # 要点层级上限（a:pPr/@lvl 允许 0..8，留一级给用户手动加）
ROW_HEIGHT = Inches(0.4)           # 表格行高，PowerPoint 会按内容自动撑高
MIN_ROW_HEIGHT = Inches(0.25)
FALLBACK_LEFT = Inches(0.6)        # 没有正文占位符时，文本框 / 表格的默认位置
FALLBACK_TOP = Inches(1.8)
FALLBACK_BOTTOM = Inches(0.4)
FALLBACK_MIN_WIDTH = Inches(1)
TITLE_BOX_TOP = Inches(0.45)
TITLE_BOX_HEIGHT = Inches(0.9)
BODY_FONT_PT = Pt(20)              # 文本框兜底字号
TITLE_FONT_PT = Pt(32)
BODY_TABLE_GAP = Inches(0.2)       # 同页「要点 + 表格」时正文区与表格的间距
MIN_BODY_HEIGHT = Inches(1.0)
TEXTBOX_INDENT = Inches(0.3)       # 文本框里模拟项目符号的悬挂缩进

# 日期 / 页脚 / 页码占位符不会被克隆到页面上（python-pptx 视为 latent），归类时忽略
_FOOTER_TYPES = frozenset({PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER})
_TITLE_TYPES = frozenset({PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE})
_BODY_TYPES = frozenset({PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT})

_P14_NS = "http://schemas.microsoft.com/office/powerpoint/2010/main"
_P14_SLID_TAG = "{%s}sldId" % _P14_NS
_BULLET_TAGS = (
    "a:buClrTx", "a:buClr", "a:buSzTx", "a:buSzPct", "a:buSzPts", "a:buFontTx",
    "a:buFont", "a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip",
)
_BULLET_CHARS = ("\u2022", "\u2013", "\u00b7")   # 文本框兜底：• – ·

_HEADING_RE = re.compile(r"^[ \t]*(#{1,6})(?:[ \t]+(.*?))?[ \t]*$")   # 井号后须有空格：#hashtag 不是标题
_CLOSING_HASHES_RE = re.compile(r"[ \t]+#+$")
_BULLET_RE = re.compile(r"^[ \t]*[-*+][ \t]+(.*?)[ \t]*$")
_NUMBERED_RE = re.compile(r"^[ \t]*(\d{1,3})([.)\u3001\uff0e])[ \t]+(.*?)[ \t]*$")
_QUOTE_RE = re.compile(r"^[ \t]*>[ \t]?(.*?)$")
_HR_RE = re.compile(r"^[ \t]*([-*_])(?:[ \t]*\1){2,}[ \t]*$")
_FENCE_RE = re.compile(r"^[ \t]*(?:`{3,}|~{3,})")
_COMMENT_RE = re.compile(r"<!--.*?-->", re.S)
_TABLE_SEP_RE = re.compile(r":?-{1,}:?")
_CONTROL_RE = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\u200b\ufeff]"   # lxml 不收的码点 + 零宽字符
)
_PAIRED_EMPHASIS = (
    (re.compile(r"\*\*(.+?)\*\*"), r"\1"),
    (re.compile(r"(?<!\*)\*(?![\s*])(.+?)(?<![\s*])\*(?!\*)"), r"\1"),
    (re.compile(r"`([^`\n]*)`"), r"\1"),
    (re.compile(r"~~(.+?)~~"), r"\1"),
)
_MULTIPLY_RE = re.compile(r"(\s\*\s)")          # 「5 * 3」的乘号不是强调标记；捕获组保留分隔符
_LEFTOVER_RE = re.compile(r"\*\*|~~|`|\*")
_MARKER_RE = re.compile(r"^\s*(\d+)\s*([.)\u3001\uff0e])?\s*$")


def _to_int(value: Any) -> int:
    try:
        return int(value)
    except (TypeError, ValueError):
        return -1


def _text(value: Any) -> str:
    return "" if value is None else str(value).strip()


def _clean(value: Any) -> str:
    """去控制字符 / 零宽字符，去掉行内 Markdown 强调标记，折叠空白。"""
    text = _CONTROL_RE.sub("", _text(value)).replace("\t", " ")
    for pattern, replacement in _PAIRED_EMPHASIS:
        text = pattern.sub(replacement, text)
    parts = _MULTIPLY_RE.split(text)
    for index in range(0, len(parts), 2):       # 偶数段里的残留标记才是没配对的
        parts[index] = _LEFTOVER_RE.sub("", parts[index])
    return " ".join("".join(parts).split())


def _sanitize(value: Any) -> str:
    """写进 XML 前再去一遍控制字符（lxml 拒绝非法码点）。"""
    return _CONTROL_RE.sub("", "" if value is None else str(value))


# ---------- parse_outline：宽松 Markdown ----------

def _indent_width(line: str) -> int:
    width = 0
    for char in line:
        if char == " ":
            width += 1
        elif char == "\t":
            width += 4
        else:
            break
    return width


def _split_table_row(line: str) -> List[str]:
    """按未转义的竖线切单元格，转义的竖线还原成 `|`，首尾空单元格（外侧竖线）丢弃。"""
    cells: List[str] = []
    buffer: List[str] = []
    index = 0
    while index < len(line):
        char = line[index]
        if char == "\\" and index + 1 < len(line) and line[index + 1] in "|\\":
            buffer.append(line[index + 1])
            index += 2
            continue
        if char == "|":
            cells.append("".join(buffer))
            buffer = []
        else:
            buffer.append(char)
        index += 1
    cells.append("".join(buffer))
    if len(cells) > 1 and not cells[0].strip():
        cells = cells[1:]
    if len(cells) > 1 and not cells[-1].strip():
        cells = cells[:-1]
    return [cell.strip() for cell in cells]


def _is_separator_row(line: str) -> bool:
    if "|" not in line:
        return False
    cells = _split_table_row(line)
    return bool(cells) and all(_TABLE_SEP_RE.fullmatch(cell) for cell in cells)


def _starts_block(line: str) -> bool:
    return bool(
        _HEADING_RE.match(line) or _QUOTE_RE.match(line) or _HR_RE.match(line)
        or _BULLET_RE.match(line) or _NUMBERED_RE.match(line) or _FENCE_RE.match(line)
    )


def _build_table(header: List[str], rows: List[List[str]]) -> Dict[str, Any]:
    cols = max(1, len(header))
    head = [_clean(cell) for cell in header[:cols]] + [""] * (cols - len(header))
    body: List[List[str]] = []
    for row in rows:
        cells = [_clean(cell) for cell in row[:cols]]
        cells += [""] * (cols - len(cells))
        if any(cells):
            body.append(cells)
    return {"header": head, "rows": body}


def parse_outline(markdown: str) -> List[Dict[str, Any]]:
    """宽松 Markdown 大纲 → 逐页规格。

    语法：`#`/`##`/`###` 标题各起一页（标题即页标题，四级以上降为普通段落）；首页紧随
    标题的普通段落是副标题；`- `/`* ` 要点按 2 空格一级缩进（Tab 算 4 空格）；
    `1. `/`1) ` 编号项是 0 级要点并保留编号；`> ` 是演讲备注；GFM 管道表格成
    {"header", "rows"}；`---` 强制后续内容另起一页无标题页；行内 `**`/`*`/`` ` ``/`~~`
    标记会被去掉，HTML 注释忽略。既无标题又无内容的页会被丢弃。

    返回 [{"title", "subtitle", "bullets": [{"text", "level"[, "numbered"]}],
    "paragraphs": [str], "table": {"header", "rows"} | None, "notes": str | None,
    "blocks": 按原文顺序排列的 bullets / paragraphs 混合列表}]。
    """
    if not isinstance(markdown, str):
        raise ValueError("parse_outline: markdown 必须是字符串")
    text = markdown.replace("\r\n", "\n").replace("\r", "\n").lstrip("\ufeff")
    text = _COMMENT_RE.sub("", text)
    if "<!--" in text:                          # 没闭合的注释：一路注释到文末
        text = text.split("<!--", 1)[0]
    lines = text.split("\n")
    slides: List[Dict[str, Any]] = []
    current: Optional[Dict[str, Any]] = None
    leading = True                              # 仍在标题正下方（首页：可作副标题）

    def new_slide(title: str) -> Dict[str, Any]:
        slide = {
            "title": title, "subtitle": None, "bullets": [], "paragraphs": [],
            "table": None, "notes": None, "blocks": [], "_sub": [], "_note": [],
        }
        slides.append(slide)
        return slide

    def ensure_slide() -> Dict[str, Any]:
        nonlocal current, leading
        if current is None:
            current = new_slide("")
            leading = False
        return current

    def add_item(slide: Dict[str, Any], item: Dict[str, Any]) -> None:
        slide["bullets"].append(item)
        slide["blocks"].append({"kind": "bullet", **item})

    index = 0
    while index < len(lines):
        line = lines[index].rstrip()
        index += 1
        if not line.strip() or _FENCE_RE.match(line):
            continue
        if "|" in line and index < len(lines) and _is_separator_row(lines[index]):
            header = _split_table_row(line)
            index += 1                           # 吃掉 |---| 分隔行
            rows: List[List[str]] = []
            while index < len(lines):
                nxt = lines[index].rstrip()
                if "|" not in nxt or not nxt.strip() or _starts_block(nxt):
                    break
                rows.append(_split_table_row(nxt))
                index += 1
            if current is None or current["table"] is not None:
                current = new_slide("")          # --- 之后或本页已有表格：表格另起一页
                leading = False
            current["table"] = _build_table(header, rows)
            continue
        heading = _HEADING_RE.match(line)
        if heading:
            body = heading.group(2) or ""
            if len(heading.group(1)) <= 3:
                current = new_slide(_clean(_CLOSING_HASHES_RE.sub("", body)))
                leading = True
                continue
            line = body.strip()                  # 四级以上标题不当新页，降为普通段落
        if _HR_RE.match(line):
            current = None                       # 下一段内容另起无标题页；空页收尾时丢弃
            continue
        quote = _QUOTE_RE.match(line)
        if quote:
            note = _clean(quote.group(1))
            if note:
                ensure_slide()["_note"].append(note)
            continue
        bullet = _BULLET_RE.match(line)
        if bullet:
            item_text = _clean(bullet.group(1))
            if item_text:
                level = min(_indent_width(line) // 2, MAX_LEVEL)
                add_item(ensure_slide(), {"text": item_text, "level": level})
                leading = False
            continue
        numbered = _NUMBERED_RE.match(line)
        if numbered:
            item_text = _clean(numbered.group(3))
            if item_text:
                closing = ")" if numbered.group(2) == ")" else "."
                add_item(ensure_slide(), {
                    "text": item_text, "level": 0,
                    "numbered": numbered.group(1) + closing,
                })
                leading = False
            continue
        item_text = _clean(line.strip())
        if not item_text:
            continue
        slide = ensure_slide()
        if leading and len(slides) == 1:
            slide["_sub"].append(item_text)      # 首页标题正下方的段落 → 副标题
        else:
            slide["paragraphs"].append(item_text)
            slide["blocks"].append({"kind": "paragraph", "text": item_text})

    result: List[Dict[str, Any]] = []
    for slide in slides:
        subtitles = slide.pop("_sub")
        notes = slide.pop("_note")
        slide["subtitle"] = "\n".join(subtitles) if subtitles else None
        slide["notes"] = "\n".join(notes) if notes else None
        if not (slide["title"] or slide["subtitle"] or slide["bullets"]
                or slide["paragraphs"] or slide["table"]):
            continue
        result.append(slide)
    if not result:
        raise ValueError("parse_outline: 大纲为空")
    return result


# ---------- pick_layouts：版式分类 ----------

def _masters(prs, function: str) -> List[Any]:
    try:
        return list(prs.slide_masters)
    except (AttributeError, TypeError):
        raise ValueError(f"{function}: prs 必须是 python-pptx 的 Presentation 对象") from None


def _all_layouts(prs) -> List[Any]:
    layouts: List[Any] = []
    for master in prs.slide_masters:
        layouts.extend(master.slide_layouts)
    return layouts


def _layout_name(layout, index: int) -> str:
    return str(layout.name or "").strip() or f"版式{index + 1}"


def _is_vertical(ph) -> bool:
    element = ph._element
    ph_el = element.find(qn("p:nvSpPr") + "/" + qn("p:nvPr") + "/" + qn("p:ph"))
    if ph_el is not None and ph_el.get("orient") == "vert":
        return True
    body_pr = element.find(qn("p:txBody") + "/" + qn("a:bodyPr"))
    vert = body_pr.get("vert") if body_pr is not None else None
    return vert not in (None, "horz")


def _layout_profile(layout) -> Dict[str, Any]:
    types = set()
    vertical_types = set()
    body_count = 0
    try:
        placeholders = list(layout.placeholders)
    except Exception:
        placeholders = []
    for ph in placeholders:
        try:
            ph_type = ph.placeholder_format.type
        except Exception:
            continue
        if ph_type in _FOOTER_TYPES:
            continue
        types.add(ph_type)
        if ph_type in _BODY_TYPES:
            body_count += 1
        if _is_vertical(ph):
            vertical_types.add(ph_type)
    return {"types": types, "vertical_types": vertical_types, "body_count": body_count}


def _classify(profiles: List[Tuple[int, Dict[str, Any]]]) -> Dict[str, Optional[int]]:
    def has_title(profile: Dict[str, Any]) -> bool:
        return bool(profile["types"] & _TITLE_TYPES)

    def is_vertical(profile: Dict[str, Any]) -> bool:
        return bool(profile["vertical_types"])

    def first(match, rank=None) -> Optional[int]:
        hits = [(index, profile) for index, profile in profiles if match(profile)]
        if not hits:
            return None
        if rank is not None:                     # 竖排版式排后面，免得整稿文字变成竖排
            hits.sort(key=lambda entry: (rank(entry[1]), entry[0]))
        return hits[0][0]

    content = first(
        lambda p: has_title(p) and bool(p["types"] & _BODY_TYPES),
        lambda p: (p["body_count"] != 1, is_vertical(p)),   # 单正文栏优先（避开两栏 / 对比版式）
    )
    cover = first(
        lambda p: has_title(p) and PP_PLACEHOLDER.SUBTITLE in p["types"], is_vertical
    )
    title_only = first(lambda p: bool(p["types"]) and p["types"] <= _TITLE_TYPES, is_vertical)
    section = first(lambda p: has_title(p) and PP_PLACEHOLDER.BODY in p["vertical_types"])
    if section is None:
        section = first(
            lambda p: has_title(p) and PP_PLACEHOLDER.BODY in p["types"]
            and PP_PLACEHOLDER.OBJECT not in p["types"],
            is_vertical,
        )
    blank = first(lambda p: not p["types"])
    if blank is None and profiles:
        blank = profiles[-1][0]
    return {"cover": cover, "content": content, "title_only": title_only,
            "section": section, "blank": blank}


def pick_layouts(prs) -> Dict[str, Any]:
    """按占位符类型给模板版式分类，序号是跨母版扁平列表里的位置。

    cover = 标题 + 副标题；content = 标题 + (正文 | 对象)；title_only = 只有标题；
    section = 标题 + 竖排正文（没有则退到「标题 + 正文、无对象」的节标题类版式）；
    blank = 没有占位符（页脚类除外）的版式，没有则取最后一个。同类有多个时优先正文栏
    只有一个、非竖排的。多母版时以第一个能给出 content 的母版为准（source_master）。
    """
    masters = _masters(prs, "pick_layouts")
    layouts: List[Dict[str, str]] = []
    classified: List[Tuple[str, Dict[str, Optional[int]]]] = []
    for master_index, master in enumerate(masters):
        master_name = str(master.name or "").strip() or f"母版{master_index + 1}"
        profiles: List[Tuple[int, Dict[str, Any]]] = []
        for layout in master.slide_layouts:
            index = len(layouts)
            layouts.append({"index": index, "name": _layout_name(layout, index), "master": master_name})
            profiles.append((index, _layout_profile(layout)))
        classified.append((master_name, _classify(profiles)))
    source = next((entry for entry in classified if entry[1]["content"] is not None),
                  classified[0] if classified else None)
    picks: Dict[str, Optional[int]] = {"cover": None, "content": None, "title_only": None,
                                       "section": None, "blank": None}
    if source is not None:
        picks.update(source[1])
    return {**picks, "source_master": source[0] if source is not None else "", "layouts": layouts}


# ---------- strip_slides：清空页面 ----------

def _prune_slide_refs(root, entries: Sequence[Any]) -> None:
    """清掉自定义放映 / 分节里指向已删页面的引用。

    悬空的 r:id / sldId 会让 PowerPoint 打开时报「需要修复」；python-pptx 自己不校验，所以
    得在这里主动清。
    """
    r_ids = {entry.get(qn("r:id")) for entry in entries}
    sld_ids = {_to_int(entry.get("id")) for entry in entries}
    sld_ids.discard(-1)
    for show_lst in list(root.iter(qn("p:custShowLst"))):
        for show in list(show_lst):
            sld_lst = show.find(qn("p:sldLst"))
            if sld_lst is None:
                continue
            for sld in list(sld_lst):
                if sld.get(qn("r:id")) in r_ids:
                    sld_lst.remove(sld)
            if not len(sld_lst):
                show_lst.remove(show)
        if not len(show_lst) and show_lst.getparent() is not None:
            show_lst.getparent().remove(show_lst)
    section_lsts = []
    for node in list(root.iter()):
        if not isinstance(node.tag, str):
            continue
        qname = etree.QName(node)
        if qname.namespace != _P14_NS:
            continue
        if qname.localname == "sldId" and _to_int(node.get("id")) in sld_ids:
            node.getparent().remove(node)
        elif qname.localname == "sectionLst":
            section_lsts.append(node)
    for section_lst in section_lsts:             # 分节里一页不剩：连所在的 p:ext 一起摘掉
        if any(True for _ in section_lst.iter(_P14_SLID_TAG)):
            continue
        ext = section_lst
        while ext is not None and ext.tag != qn("p:ext"):
            ext = ext.getparent()
        if ext is None:
            continue
        ext_lst = ext.getparent()
        ext_lst.remove(ext)
        if not len(ext_lst) and ext_lst.getparent() is not None:
            ext_lst.getparent().remove(ext_lst)


def strip_slides(prs) -> int:
    """删除全部页面（sldIdLst 条目 + 丢关系），母版 / 版式 / 主题 / 备注母版原样保留。

    被删页面及其备注、图片只剩内存里的孤儿 part，save 时不会写进包里。返回删除的页数。
    """
    _masters(prs, "strip_slides")
    sld_id_lst = prs.slides._sldIdLst
    entries = list(sld_id_lst) if sld_id_lst is not None else []
    if entries:
        _prune_slide_refs(prs._element, entries)
        for entry in entries:
            prs.part.drop_rel(entry.get(qn("r:id")))
            sld_id_lst.remove(entry)
    return len(entries)


# ---------- append_outline_slides：按规格建页 ----------

def _as_index(value: Any) -> int:
    if isinstance(value, bool):
        raise ValueError("append_outline_slides: after_slide 必须是整数或 None")
    try:
        number = int(value)
    except (TypeError, ValueError):
        raise ValueError("append_outline_slides: after_slide 必须是整数或 None") from None
    if isinstance(value, float) and value != number:
        raise ValueError("append_outline_slides: after_slide 必须是整数或 None")
    return number


def _as_list(value: Any, name: str) -> List[Any]:
    if value is None:
        return []
    if isinstance(value, (list, tuple)):
        return list(value)
    raise ValueError(f"{name} 必须是列表")


def _level(value: Any) -> int:
    try:
        return max(0, min(int(value), MAX_LEVEL))
    except (TypeError, ValueError):
        return 0


def _marker(value: Any) -> Optional[str]:
    if value is None or value is False:
        return None
    if value is True:
        return "1."
    match = _MARKER_RE.match(str(value))
    if match is None:
        return None
    return match.group(1) + (")" if match.group(2) == ")" else ".")


def _normalize_table(value: Any) -> Optional[Dict[str, Any]]:
    if value is None:
        return None
    if not isinstance(value, dict):
        raise ValueError("table 必须是 {header, rows} 字典")
    rows = [[_text(cell) for cell in _as_list(row, "table.rows 的某一行")]
            for row in _as_list(value.get("rows"), "table.rows")]
    header_raw = value.get("header")
    if header_raw is None:
        if not rows:
            raise ValueError("table 至少需要表头一行")
        header_raw, rows = rows[0], rows[1:]
    header = [_text(cell) for cell in _as_list(header_raw, "table.header")]
    if not header:
        raise ValueError("table 至少需要一列")
    cols = len(header)
    return {"header": header, "rows": [row[:cols] + [""] * (cols - len(row)) for row in rows]}


def _normalize_item(raw: Dict[str, Any]) -> Dict[str, Any]:
    blocks = raw.get("blocks")
    if not isinstance(blocks, (list, tuple)):
        blocks = []
        for entry in _as_list(raw.get("bullets"), "bullets"):
            if isinstance(entry, str):
                entry = {"text": entry, "level": 0}
            if not isinstance(entry, dict):
                raise ValueError("bullets 元素必须是字符串或 {text, level} 字典")
            blocks.append({"kind": "bullet", **entry})
        blocks.extend(
            {"kind": "paragraph", "text": _text(entry)}
            for entry in _as_list(raw.get("paragraphs"), "paragraphs")
        )
    items: List[Dict[str, Any]] = []
    bullets: List[Dict[str, Any]] = []
    paragraphs: List[str] = []
    for entry in blocks:
        if not isinstance(entry, dict):
            raise ValueError("blocks 元素必须是字典")
        item_text = _text(entry.get("text"))
        if not item_text:
            continue
        if entry.get("kind") == "paragraph" or ("kind" not in entry and "level" not in entry):
            items.append({"kind": "paragraph", "text": item_text, "level": 0, "numbered": None})
            paragraphs.append(item_text)
            continue
        level = _level(entry.get("level"))
        marker = _marker(entry.get("numbered"))
        items.append({"kind": "bullet", "text": item_text, "level": level, "numbered": marker})
        bullets.append({"text": item_text, "level": level, **({"numbered": marker} if marker else {})})
    subtitle = _text(raw.get("subtitle"))
    return {
        "title": _text(raw.get("title")),
        "subtitle": subtitle or None,
        "cover_subtitle": subtitle or ("\n".join(paragraphs) or None),
        "items": items,
        "bullets": bullets,
        "paragraphs": paragraphs,
        "table": _normalize_table(raw.get("table")),
        "notes": _text(raw.get("notes")) or None,
    }


def _normalize_spec(slides_spec: Any) -> List[Dict[str, Any]]:
    if not isinstance(slides_spec, (list, tuple)):
        raise ValueError("append_outline_slides: slides_spec 必须是列表")
    if not slides_spec:
        raise ValueError("append_outline_slides: slides_spec 为空，没有可生成的页面")
    specs: List[Dict[str, Any]] = []
    for position, raw in enumerate(slides_spec):
        if not isinstance(raw, dict):
            kind = type(raw).__name__
            raise ValueError(f"append_outline_slides: 第 {position + 1} 项不是字典（{kind}）")
        try:
            specs.append(_normalize_item(raw))
        except ValueError as exc:
            raise ValueError(f"append_outline_slides: 第 {position + 1} 项格式不正确：{exc}") from None
    return specs


def _dedupe_partname(slide) -> None:
    """python-pptx 按 len(sldIdLst)+1 起新页 partname；页码不连续（删过页）的文档里会撞上
    现存 part，保存后 zip 里出现重名条目、PowerPoint 读错页。改名到空位是安全的：rels
    按 part 对象引用，[Content_Types].xml 保存时按 partname 重建。"""
    part = slide.part
    others = {str(p.partname) for p in part.package.iter_parts() if p is not part}
    name = str(part.partname)
    if name not in others:
        return
    index = 1
    while f"/ppt/slides/slide{index}.xml" in others:
        index += 1
    part._partname = PackURI(f"/ppt/slides/slide{index}.xml")


def _new_slide(prs, layout):
    slide = prs.slides.add_slide(layout)
    _dedupe_partname(slide)
    return slide


def _remove_shape(shape) -> None:
    element = shape._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def _slide_size(prs) -> Tuple[int, int]:
    try:
        width, height = int(prs.slide_width or 0), int(prs.slide_height or 0)
    except (TypeError, ValueError):
        width = height = 0
    return (width, height) if width > 0 and height > 0 else (Inches(10), Inches(7.5))


def _clamp_frame(prs, left: int, top: int, width: int, height: int) -> Dict[str, int]:
    """几何兜底：缺值给默认位置，越出画布的部分截掉；版式自己的边距不动。"""
    slide_w, slide_h = _slide_size(prs)
    left = max(0, int(left or 0))
    top = max(0, int(top or 0))
    width = int(width or 0)
    height = int(height or 0)
    if width <= 0:
        width = slide_w - left - 2 * FALLBACK_LEFT
    if height <= 0:
        height = slide_h - top - FALLBACK_BOTTOM
    width = max(FALLBACK_MIN_WIDTH, min(width, slide_w - left))
    height = max(MIN_BODY_HEIGHT, min(height, slide_h - top))
    return {"left": left, "top": top, "width": int(width), "height": int(height)}


def _default_frame(prs) -> Dict[str, int]:
    slide_w, _ = _slide_size(prs)
    return _clamp_frame(prs, FALLBACK_LEFT, FALLBACK_TOP, slide_w - 2 * FALLBACK_LEFT, 0)


def _placeholder_frame(shape, prs) -> Dict[str, int]:
    """占位符的有效几何：页面上没写就从版式 / 母版继承（placeholder.left 已做这层回退）。"""
    try:
        left, top, width, height = shape.left, shape.top, shape.width, shape.height
    except Exception:
        left = top = width = height = None
    return _clamp_frame(
        prs,
        FALLBACK_LEFT if left is None else left,
        FALLBACK_TOP if top is None else top,
        0 if width is None else width,
        0 if height is None else height,
    )


def _title_placeholder(slide):
    for ph in slide.placeholders:
        try:
            if ph.placeholder_format.type in _TITLE_TYPES:
                return ph
        except Exception:
            continue
    try:
        return slide.placeholders[0]
    except KeyError:
        return None


def _subtitle_placeholder(slide):
    for ph in slide.placeholders:
        try:
            if ph.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE:
                return ph
        except Exception:
            continue
    return None


def _body_placeholder(slide):
    """正文占位符：多个（两栏 / 对比版式）时取面积最大的那个。"""
    best = None
    best_area = -1
    for ph in slide.placeholders:
        try:
            if ph.placeholder_format.type not in _BODY_TYPES:
                continue
            area = int(ph.width or 0) * int(ph.height or 0)
        except Exception:
            continue
        if area > best_area:
            best, best_area = ph, area
    return best


def _strip_placeholders(slide) -> None:
    for shape in list(slide.shapes):
        if getattr(shape, "is_placeholder", False):
            _remove_shape(shape)


def _insert_pPr_child(p_pr, tag: str, attrs: Dict[str, Any]) -> None:
    decl = nsdecls("a")
    attrs_xml = " ".join(f'{key}="{value}"' for key, value in attrs.items())
    p_pr.insert_element_before(
        parse_xml(f"<{tag} {decl} {attrs_xml}/>"), "a:tabLst", "a:defRPr", "a:extLst"
    )


def _apply_list_style(paragraph, item: Dict[str, Any], placeholder: bool) -> None:
    """段落级列表属性：普通段落去项目符号；编号项用 buAutoNum 还原原编号。

    占位符里的要点沿用版式 / 母版的符号与缩进（不写任何显式属性）；文本框没有继承
    来源，才补 buChar + 悬挂缩进。
    """
    p_pr = paragraph._p.get_or_add_pPr()
    for tag in _BULLET_TAGS:
        p_pr.remove_all(tag)
    level = int(item.get("level") or 0)
    if item.get("kind") == "paragraph":
        p_pr.set("marL", "0")
        p_pr.set("indent", "0")
        _insert_pPr_child(p_pr, "a:buNone", {})
        return
    if not placeholder:
        p_pr.set("marL", str(int(TEXTBOX_INDENT) * (level + 1)))
        p_pr.set("indent", str(-int(TEXTBOX_INDENT)))
    match = _MARKER_RE.match(str(item["numbered"])) if item.get("numbered") else None
    if match is not None:
        auto_type = "arabicParenR" if match.group(2) == ")" else "arabicPeriod"
        _insert_pPr_child(p_pr, "a:buFont", {"typeface": "Arial"})
        _insert_pPr_child(p_pr, "a:buAutoNum", {"type": auto_type, "startAt": match.group(1)})
    elif not placeholder:
        _insert_pPr_child(p_pr, "a:buFont", {"typeface": "Arial"})
        _insert_pPr_child(p_pr, "a:buChar", {"char": _BULLET_CHARS[min(level, 2)]})


def _fill_body(shape, items: List[Dict[str, Any]], placeholder: bool, explicit_pt: Any) -> None:
    tf = shape.text_frame
    first = True
    for item in items:
        text = _sanitize(item["text"])
        if not text:
            continue
        paragraph = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        paragraph.text = text                    # 文本里的换行 → <a:br/>（软换行），不另起段落
        if explicit_pt is not None:
            for run in paragraph.runs:
                run.font.size = explicit_pt
        paragraph.level = min(int(item.get("level") or 0), MAX_LEVEL)
        _apply_list_style(paragraph, item, placeholder)
    if not placeholder:
        tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE   # <a:normAutofit/>：放不下时缩字而不是溢出


def _add_title_textbox(slide, prs, title: str):
    if not title:
        return None
    slide_w, _ = _slide_size(prs)
    box = slide.shapes.add_textbox(
        Emu(FALLBACK_LEFT), Emu(TITLE_BOX_TOP), Emu(slide_w - 2 * FALLBACK_LEFT), Emu(TITLE_BOX_HEIGHT)
    )
    box.name = "Outline Title"
    tf = box.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = _sanitize(title)
    run.font.size = TITLE_FONT_PT
    run.font.bold = True
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    return box


def _add_body_textbox(slide, frame: Dict[str, int]):
    box = slide.shapes.add_textbox(
        Emu(frame["left"]), Emu(frame["top"]), Emu(frame["width"]), Emu(frame["height"])
    )
    box.name = "Outline Body"
    return box


def _fill_title(slide, prs, title: str) -> None:
    title_ph = _title_placeholder(slide)
    if not title:
        if title_ph is not None:
            _remove_shape(title_ph)
        return
    if title_ph is not None:
        title_ph.text_frame.text = _sanitize(title)
    else:
        _add_title_textbox(slide, prs, title)


def _display_width(text: str) -> int:
    return sum(2 if ord(char) > 0x2E80 else 1 for char in text)


def _column_widths(header: List[str], rows: List[List[str]], total: int) -> List[int]:
    """列宽按内容长度分配（CJK 算两个字符宽），权重夹在 6..28 之间，窄列不会被挤没。"""
    weights = []
    for col in range(len(header)):
        longest = max([_display_width(header[col])] + [_display_width(row[col]) for row in rows])
        weights.append(min(28, max(6, longest)))
    weight_sum = sum(weights)
    widths = [int(total) * weight // weight_sum for weight in weights]
    widths[-1] += int(total) - sum(widths)      # 除法余数给最后一列，总宽精确等于 width
    return widths


def _inherited_size_pt(shape, level: int) -> float:
    """占位符某一级的正文字号：版式占位符 lstStyle → 母版 txStyles → 18pt 兜底。

    与 lint.py / edits.py 走同一条继承链，只用于估高，不写回任何显式字号。
    """
    tag = f"a:lvl{level + 1}pPr"

    def size_in(parent) -> Optional[float]:
        lvl = parent.find(qn(tag)) if parent is not None else None
        r_pr = lvl.find(qn("a:defRPr")) if lvl is not None else None
        if r_pr is None or not r_pr.get("sz"):
            return None
        return float(int(r_pr.get("sz"))) / 100.0

    size: Optional[float] = None
    try:
        layout_ph = shape.part.slide_layout.placeholders.get(idx=shape.placeholder_format.idx)
        tx_body = layout_ph._element.find(qn("p:txBody"))
        size = size_in(tx_body.find(qn("a:lstStyle")) if tx_body is not None else None)
    except Exception:
        size = None
    if size is None:
        try:
            style_tag = "p:bodyStyle" if shape.placeholder_format.type in _BODY_TYPES else "p:otherStyle"
            styles = shape.part.slide_layout.slide_master._element.find(qn("p:txStyles"))
            size = size_in(styles.find(qn(style_tag)) if styles is not None else None)
        except Exception:
            size = None
    return size or 18.0


def _estimate_text_height(shape, items: List[Dict[str, Any]], width: int, size_pt: Any = None) -> int:
    """要点区自然高度估算（无渲染回流）：按全角字符数折行，行高 = 字号 × 1.2。"""
    height = Inches(0.1)                          # 上下内边距
    width_in = int(width) / 914400.0
    for item in items:
        level = int(item.get("level") or 0)
        size = float(size_pt) if size_pt else _inherited_size_pt(shape, level)
        per_line = max(4.0, (width_in / (size / 72.0)) * (1 - 0.12 * min(level, 3)))
        lines = max(1, math.ceil(_display_width(item["text"]) / 2.0 / per_line))
        height += int(lines * size * 1.2 / 72.0 * 914400)
    return int(height)


def _add_table(slide, table: Dict[str, Any], left: int, top: int, width: int, max_height: int) -> None:
    """add_table + 干净样式：首行加粗（run 级）、首行 / 隔行底纹开关、列宽按内容分配。

    行高放不下标准 0.4in 时按比例压行高并给单元格写字号（表格文字不继承版式，这是唯一
    会写字号的地方）；不压字号的话 PowerPoint / LibreOffice 会把行再撑回去。
    """
    header, rows = table["header"], table["rows"]
    count = len(rows) + 1
    row_height = min(ROW_HEIGHT, max(MIN_ROW_HEIGHT, int(max_height) // count))
    cell_pt = None if row_height >= ROW_HEIGHT else max(
        10, min(18, int(row_height / 914400.0 * 72 * 0.62))
    )
    graphic = slide.shapes.add_table(
        count, len(header), Emu(left), Emu(top), Emu(width), Emu(row_height * count)
    )
    tbl = graphic.table
    tbl.first_row = True
    tbl.horz_banding = True
    for column, col_width in zip(tbl.columns, _column_widths(header, rows, width)):
        column.width = Emu(col_width)
    for r, texts in enumerate([header] + rows):
        for c, text in enumerate(texts):
            cell = tbl.cell(r, c)
            cell.text = _sanitize(text)
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    if r == 0:
                        run.font.bold = True
                    if cell_pt is not None:
                        run.font.size = Pt(cell_pt)


def _split_frame(frame: Dict[str, int], rows: int, prs, text_need: int) -> Tuple[int, int, int]:
    """同页「要点 + 表格」：正文区在上、表格在下，返回 (正文高度, 表格 top, 表格可用高度)。

    正文先拿自然高度，表格拿剩下的；两边都放不下时表格最多占一半，正文靠 normAutofit 缩。
    """
    count = rows + 1
    available = frame["height"] - BODY_TABLE_GAP
    table_want, table_min = ROW_HEIGHT * count, MIN_ROW_HEIGHT * count
    if text_need + table_want <= available:
        text_h, table_h = text_need, table_want
    elif text_need + table_min <= available:
        text_h, table_h = text_need, available - text_need
    else:
        table_h = min(table_min, available // 2)
        text_h = max(MIN_BODY_HEIGHT, available - table_h)
    table_top = frame["top"] + text_h + BODY_TABLE_GAP
    _, slide_h = _slide_size(prs)
    room = slide_h - table_top - FALLBACK_BOTTOM
    return text_h, table_top, min(table_h, max(room, MIN_ROW_HEIGHT * count))


def _set_notes(slide, notes: Optional[str], position: int, warnings: List[str]) -> None:
    if not notes:
        return
    tf = slide.notes_slide.notes_text_frame
    if tf is None:
        warnings.append(f"第 {position + 1} 页备注未能写入：备注母版没有正文占位符")
        return
    tf.text = _sanitize(notes)


def _build_cover(prs, layout, spec: Dict[str, Any], position: int, warnings: List[str]) -> None:
    slide = _new_slide(prs, layout)
    _fill_title(slide, prs, spec["title"])
    subtitle_ph = _subtitle_placeholder(slide)
    if subtitle_ph is not None:
        if spec["cover_subtitle"]:
            subtitle_ph.text_frame.text = _sanitize(spec["cover_subtitle"])
        else:
            _remove_shape(subtitle_ph)           # 没副标题就不留空占位符
    _set_notes(slide, spec["notes"], position, warnings)


def _build_content_slide(
    prs, spec: Dict[str, Any], mode: str, layout, position: int, warnings: List[str]
) -> None:
    items: List[Dict[str, Any]] = []
    for line in (spec["subtitle"] or "").split("\n"):   # 非封面页上的副标题：降为正文首段（逐行一段）
        if line.strip():
            items.append({"kind": "paragraph", "text": line, "level": 0, "numbered": None})
    items.extend(spec["items"])
    has_items = bool(items)
    slide = _new_slide(prs, layout)
    frame = _default_frame(prs)
    body = None
    placeholder = False
    if mode != "blank":
        _fill_title(slide, prs, spec["title"])
    if mode == "content":
        body = _body_placeholder(slide)
        if body is None:                         # 归类为 content 但页面上没克隆出正文占位符
            warnings.append(f"第 {position + 1} 页：版式没有正文占位符，正文改用文本框")
        else:
            placeholder, frame = True, _placeholder_frame(body, prs)
    elif mode == "blank":
        _strip_placeholders(slide)   # 兜底版式可能是「最后一个版式」，清掉它带出来的占位符
        _add_title_textbox(slide, prs, spec["title"])
    if has_items:
        if body is None:
            body = _add_body_textbox(slide, frame)
        _fill_body(body, items, placeholder, None if placeholder else BODY_FONT_PT)
    if spec["table"] is not None:
        table = spec["table"]
        if has_items:
            text_need = _estimate_text_height(body, items, frame["width"], None if placeholder else BODY_FONT_PT)
            text_h, table_top, table_h = _split_frame(frame, len(table["rows"]), prs, text_need)
            if text_need > text_h + BODY_TABLE_GAP // 2:
                warnings.append(f"第 {position + 1} 页要点较多且带表格，正文会自动缩字，建议拆成两页")
            # 要点 + 表格同页：唯一要显式压缩占位符的场景。四个值必须一起写——只写 height
            # 会生成没有 a:off、cx=0 的残缺 xfrm，占位符直接塌掉
            body.left, body.top = Emu(frame["left"]), Emu(frame["top"])
            body.width, body.height = Emu(frame["width"]), Emu(text_h)
            _add_table(slide, table, frame["left"], table_top, frame["width"], table_h)
        else:
            if placeholder:
                _remove_shape(body)               # 表格接管正文区，不留空占位符
            _add_table(slide, table, frame["left"], frame["top"], frame["width"], frame["height"])
    elif not has_items and placeholder:
        _remove_shape(body)                       # 纯标题页：去掉空正文占位符
    _set_notes(slide, spec["notes"], position, warnings)


def append_outline_slides(prs, slides_spec, *, after_slide=None, cover=True) -> Dict[str, Any]:
    """按 parse_outline 的规格在文档末尾建页（可整体挪到 after_slide 之后）。

    - cover=True 且第一项有标题、无要点 / 表格 → 封面版式（标题 + 副标题占位符）；
    - 其余为内容页：标题占位符 ← title（空标题则移除占位符），正文占位符 ← 要点 / 段落；
      有表格时表格落在正文区，没有要点就移除正文占位符；
    - 模板缺版式时逐级兜底：content → title_only + 20pt 文本框 → blank + 32pt 标题框 + 正文框；
    - after_slide（0-based）给出时，新页整块插到该页之后（None = 留在末尾）。
    返回 {"added": 最终 0-based 页序, "layouts_used": 每页所用版式名, "warnings": [str],
    "summary": 一句话中文, "cover": 首页是否按封面生成}。
    """
    specs = _normalize_spec(slides_spec)
    _masters(prs, "append_outline_slides")
    picks = pick_layouts(prs)
    layouts = _all_layouts(prs)
    if not layouts:
        raise ValueError("append_outline_slides: 文档没有任何版式，无法生成页面")
    existing = len(prs.slides)
    after_index: Optional[int] = None
    if after_slide is not None:
        after_slide = _as_index(after_slide)
        if after_slide < 0 or after_slide >= existing:
            total = existing
            raise ValueError(
                f"append_outline_slides: after_slide 超出范围：{after_slide}（文档共 {total} 页，0-based）"
            )
        after_index = after_slide + 1

    warnings: List[str] = []
    if picks["content"] is None and picks["title_only"] is not None:
        warnings.append("模板没有「标题 + 正文」的版式，正文改用文本框")
    elif picks["content"] is None:
        warnings.append("模板没有带标题的版式，标题和正文都改用文本框")
    first = specs[0]
    wants_cover = bool(cover) and bool(first["title"]) and not first["bullets"] and first["table"] is None
    if wants_cover and picks["cover"] is None:
        warnings.append("模板没有「标题 + 副标题」的封面版式，首页按内容页生成")

    layouts_used: List[str] = []
    cover_count = 0
    for position, spec in enumerate(specs):
        if position == 0 and wants_cover and picks["cover"] is not None:
            index, mode = picks["cover"], "cover"
        elif picks["content"] is not None:
            index, mode = picks["content"], "content"
        elif picks["title_only"] is not None:
            index, mode = picks["title_only"], "title_only"
        else:
            index, mode = picks["blank"], "blank"
        layout = layouts[index]
        if mode == "cover":
            _build_cover(prs, layout, spec, position, warnings)
            cover_count += 1
        else:
            _build_content_slide(prs, spec, mode, layout, position, warnings)
        layouts_used.append(picks["layouts"][index]["name"])

    added = list(range(existing, len(prs.slides)))
    if after_index is not None:                  # 与 edits.py move_slide 同一套：sldIdLst 上 remove + insert
        sld_id_lst = prs.slides._sldIdLst
        moved = [sld_id_lst[idx] for idx in added]
        for element in moved:
            sld_id_lst.remove(element)
        for offset, element in enumerate(moved):
            sld_id_lst.insert(after_index + offset, element)
        added = [after_index + offset for offset in range(len(moved))]

    names = "、".join(dict.fromkeys(layouts_used))
    summary = (
        f"已按大纲生成 {len(specs)} 页（封面 {cover_count} 页、内容页 {len(specs) - cover_count} 页），"
        f"使用版式：{names}"
    )
    return {
        "added": added,
        "layouts_used": layouts_used,
        "warnings": warnings,
        "summary": summary,
        "cover": cover_count > 0,
    }


def build_from_outline(prs, markdown, *, cover=True) -> Dict[str, Any]:
    """清空现有页面 + 解析大纲 + 建页；返回 append_outline_slides 的结果，另加 removed / spec。

    先解析再清空：大纲非法时抛 ValueError，文档原样不动。
    """
    specs = parse_outline(markdown)
    removed = strip_slides(prs)
    result = append_outline_slides(prs, specs, cover=cover)
    return {**result, "removed": removed, "spec": specs}
