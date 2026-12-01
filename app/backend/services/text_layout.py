"""v0.7：文本排版引擎 —— 段落格式 / 文本框自适应 / 排版元信息（纯函数）。

v0.6 为止的 edits 只能整段替换文字；行距、段距、项目符号、缩进级别、自动适应
这些「排版微调」没有抓手，AI 只能重写字或换模板。本模块把它们收成三个不碰
文件、不依赖 LibreOffice 的纯函数，edits.py / agent.py 负责解析形状、落盘和
消息流：

- format_paragraphs：对任意 TextFrame（形状、表格单元格、组内子形状）批量设置
  行距 / 段前段后 / 项目符号 / 缩进级别；
- set_text_fit：bodyPr 层的自动适应 / 换行 / 锚点 / 内边距；
- get_text_layout：读「元素上显式写了什么」，没写即 inherited / None，作为
  before/after meta 喂给 AI。

OOXML 顺序约束（PowerPoint 校验严格，顺序错了会被静默修复甚至报错）：
- a:pPr 子元素：lnSpc → spcBef → spcAft → buClr(Tx) → buSz(Tx/Pct/Pts) →
  buFont(Tx) → buNone|buAutoNum|buChar|buBlip → tabLst → defRPr → extLst；
- a:bodyPr 子元素：prstTxWarp → noAutofit|normAutofit|spAutoFit → scene3d →
  sp3d → flatTx → extLst。
行距/段距与自动适应交给 python-pptx 自带的插入器（已处理顺序）；项目符号是
0.6.23 没覆盖的，手工按顺序插。另注意 OptionalAttribute 赋默认值会删属性
（p.level = 0 会移掉 lvl），所以 lvl / marL / indent / lIns 一律用 lxml set()。
"""
from __future__ import annotations

import math
from collections.abc import Iterable
from typing import Any, Dict, List, Optional, Sequence

from pptx.enum.text import MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.text.text import TextFrame
from pptx.util import Pt

__all__ = ["format_paragraphs", "set_text_fit", "get_text_layout"]

EMU_PER_PT = 12700
MIN_LINE_SPACING = 0.5
MAX_LINE_SPACING = 5.0
MIN_LINE_SPACING_PT = 1.0
MAX_SPACING_PT = 400.0
MAX_INDENT_LEVEL = 8
BULLET_HANGING_EMU = 342900        # 项目符号悬挂缩进：首行回退量（≈0.375 英寸）
BULLET_LEVEL_STEP_EMU = 457200     # 每深一级 marL 的增量（≈0.5 英寸）
BULLET_FONT = "Arial"
DEFAULT_BULLET_CHAR = "•"
TEXT_PREVIEW_CHARS = 40

# a:pPr 里项目符号类元素四选一；写入前先清掉同类，再插到第一个后继元素之前
_BULLET_KINDS = ("a:buNone", "a:buAutoNum", "a:buChar", "a:buBlip")
_BULLET_SUCCESSORS = _BULLET_KINDS + ("a:tabLst", "a:defRPr", "a:extLst")
_AUTOFIT_ELEMENTS = {"none": "noAutofit", "shrink": "normAutofit", "resize": "spAutoFit"}
_AUTOFIT_LABELS = {"none": "不自适应", "shrink": "缩小文字适配", "resize": "形状随文字调整"}
_ANCHOR_ENUMS = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}
_ANCHOR_LABELS = {"top": "顶对齐", "middle": "垂直居中", "bottom": "底对齐"}
_ANCHOR_XML = {"t": "top", "ctr": "middle", "b": "bottom"}
_MARGIN_ATTRS = {"left": "lIns", "top": "tIns", "right": "rIns", "bottom": "bIns"}
_MARGIN_LABELS = {"left": "左", "top": "上", "right": "右", "bottom": "下"}
_PARAGRAPH_KEYS = {
    "line_spacing": ("line_spacing", "line_spacing_pt"),
    "line_spacing_pt": ("line_spacing", "line_spacing_pt"),
    "space_before_pt": ("space_before_pt",),
    "space_after_pt": ("space_after_pt",),
    "bullet": ("bullet", "bullet_char"),
    "indent_level": ("level",),
}


# ---------- 校验 ----------


def _check_number(value: Any, low: float, high: float, name: str, fn: str) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"{fn}: {name} 必须是数字（收到 {value!r}）")
    try:
        number = float(value)
    except OverflowError:
        number = math.inf
    if math.isnan(number) or number < low or number > high:
        raise ValueError(f"{fn}: {name} 超出范围 {low:g}–{high:g}（收到 {value!r}）")
    return number


def _check_choice(value: Any, allowed: Sequence[str], name: str, fn: str) -> str:
    normalized = value.strip().lower() if isinstance(value, str) else ""
    if normalized not in allowed:
        options = " / ".join(f'"{option}"' for option in allowed)
        raise ValueError(f"{fn}: {name} 只能是 {options}（收到 {value!r}）")
    return normalized


def _check_margins(margins_pt: Any, fn: str) -> Dict[str, float]:
    if margins_pt is None:
        return {}
    if not isinstance(margins_pt, dict):
        raise ValueError(
            f"{fn}: margins_pt 必须是对象，键为 left/top/right/bottom（收到 {type(margins_pt).__name__}）"
        )
    checked: Dict[str, float] = {}
    for key, value in margins_pt.items():
        if key not in _MARGIN_ATTRS:
            raise ValueError(f"{fn}: margins_pt 含未知键：{key}（只支持 left/top/right/bottom）")
        if value is None:
            continue
        checked[key] = _check_number(value, 0.0, MAX_SPACING_PT, f"margins_pt.{key}", fn)
    if not checked:
        raise ValueError(f"{fn}: margins_pt 为空：至少指定一个方向（left/top/right/bottom）")
    return checked


def _text_frame(target: Any, fn: str) -> TextFrame:
    frame = target.text_frame if hasattr(target, "text_frame") else target
    if not isinstance(frame, TextFrame):
        raise ValueError(f"{fn}: 目标必须是带 text_frame 的形状或 TextFrame 本身（表格请传 cell.text_frame）")
    return frame


# ---------- XML 写入 ----------


def _remove_children(parent: Any, tags: Sequence[str]) -> None:
    for tag in tags:
        for child in parent.findall(qn(tag)):
            parent.remove(child)


def _insert_ordered(parent: Any, tag: str, successors: Sequence[str]) -> Any:
    """新建空元素，插到第一个「schema 里应排在其后」的兄弟之前；没有就追加。"""
    element = parse_xml("<%s %s/>" % (tag, nsdecls("a")))
    later = {qn(name) for name in successors}
    for child in parent:
        if child.tag in later:
            child.addprevious(element)
            return element
    parent.append(element)
    return element


def _read_level(pPr: Any) -> int:
    raw = pPr.get("lvl") if pPr is not None else None
    try:
        level = int(raw) if raw is not None else 0
    except ValueError:
        level = 0
    return max(0, min(MAX_INDENT_LEVEL, level))


def _turn_bullet_on(pPr: Any, char: str) -> None:
    # 字体必须一起换：沿用 Wingdings 之类的旧字体，"•" 会渲染成别的符号
    _remove_children(pPr, ("a:buFontTx", "a:buFont") + _BULLET_KINDS)
    _insert_ordered(pPr, "a:buFont", _BULLET_SUCCESSORS).set("typeface", BULLET_FONT)
    _insert_ordered(pPr, "a:buChar", _BULLET_SUCCESSORS).set("char", char)
    # 只在段落没自己定缩进时给悬挂缩进，否则会覆盖模板/用户已有的缩进
    if pPr.get("marL") is None and pPr.get("indent") is None:
        marL = BULLET_HANGING_EMU + BULLET_LEVEL_STEP_EMU * _read_level(pPr)
        pPr.set("marL", str(marL))
        pPr.set("indent", str(-BULLET_HANGING_EMU))


def _turn_bullet_off(pPr: Any) -> None:
    _remove_children(pPr, _BULLET_KINDS)
    _insert_ordered(pPr, "a:buNone", _BULLET_SUCCESSORS)


# ---------- 读取 ----------


def _emu_to_pt(raw: Optional[str]) -> Optional[float]:
    try:
        return int(raw) / EMU_PER_PT if raw is not None else None
    except ValueError:
        return None


def _centipoints_to_pt(raw: Optional[str]) -> Optional[float]:
    try:
        return int(raw) / 100.0 if raw is not None else None
    except ValueError:
        return None


def _percent_to_lines(raw: Optional[str]) -> Optional[float]:
    try:
        if raw is None:
            return None
        return float(raw[:-1]) / 100.0 if raw.endswith("%") else int(raw) / 100000.0
    except ValueError:
        return None


def _child_attr(parent: Any, tag: str, child_tag: str, attr: str = "val") -> Optional[str]:
    """读 parent/tag/child_tag 的属性，任何一层缺失都返回 None。"""
    child = parent.find(qn(tag))
    if child is None:
        return None
    grandchild = child.find(qn(child_tag))
    return grandchild.get(attr) if grandchild is not None else None


def _paragraph_meta(p: Any, index: int) -> Dict[str, Any]:
    pPr = p.pPr
    meta: Dict[str, Any] = {
        "index": index,
        "level": 0,
        "line_spacing": None,
        "line_spacing_pt": None,
        "space_before_pt": None,
        "space_after_pt": None,
        "bullet": "inherited",
        "bullet_char": None,
        "text": p.text[:TEXT_PREVIEW_CHARS],
    }
    if pPr is None:
        return meta
    meta["level"] = _read_level(pPr)
    meta["line_spacing"] = _percent_to_lines(_child_attr(pPr, "a:lnSpc", "a:spcPct"))
    meta["line_spacing_pt"] = _centipoints_to_pt(_child_attr(pPr, "a:lnSpc", "a:spcPts"))
    meta["space_before_pt"] = _centipoints_to_pt(_child_attr(pPr, "a:spcBef", "a:spcPts"))
    meta["space_after_pt"] = _centipoints_to_pt(_child_attr(pPr, "a:spcAft", "a:spcPts"))
    bullet_char = pPr.find(qn("a:buChar"))
    if bullet_char is not None:
        meta["bullet"], meta["bullet_char"] = "on", bullet_char.get("char")
    elif pPr.find(qn("a:buAutoNum")) is not None or pPr.find(qn("a:buBlip")) is not None:
        meta["bullet"] = "on"
    elif pPr.find(qn("a:buNone")) is not None:
        meta["bullet"] = "off"
    return meta


def _body_meta(frame: TextFrame) -> Dict[str, Any]:
    bodyPr = frame._txBody.bodyPr
    autofit = "inherited"
    for name, element in _AUTOFIT_ELEMENTS.items():
        if bodyPr.find(qn("a:" + element)) is not None:
            autofit = name
            break
    wrap = bodyPr.get("wrap")
    margins = {key: _emu_to_pt(bodyPr.get(attr)) for key, attr in _MARGIN_ATTRS.items()}
    return {
        "autofit": autofit,
        "word_wrap": True if wrap == "square" else False if wrap == "none" else None,
        "anchor": _ANCHOR_XML.get(bodyPr.get("anchor") or ""),
        "margins_pt": margins if any(value is not None for value in margins.values()) else None,
    }


# ---------- 摘要 ----------


def _fmt(value: float) -> str:
    return f"{value:g}"


def _describe_paragraphs(
    targets: List[int], total: int, line_spacing: Optional[float], line_spacing_pt: Optional[float],
    space_before_pt: Optional[float], space_after_pt: Optional[float], bullet: Optional[str],
    char: str, indent_level: Optional[int],
) -> str:
    parts: List[str] = []
    if line_spacing is not None:
        parts.append(f"行距 {_fmt(line_spacing)} 倍")
    if line_spacing_pt is not None:
        parts.append(f"固定行距 {_fmt(line_spacing_pt)}pt")
    if space_before_pt is not None:
        parts.append(f"段前 {_fmt(space_before_pt)}pt")
    if space_after_pt is not None:
        parts.append(f"段后 {_fmt(space_after_pt)}pt")
    if bullet == "on":
        parts.append(f"项目符号「{char}」开")
    elif bullet == "off":
        parts.append("项目符号关")
    if indent_level is not None:
        parts.append(f"缩进 {indent_level} 级")
    if len(targets) == total:
        target = f"全部 {total} 段"
    else:
        target = "段落 " + "、".join(str(index) for index in targets) + " "
    return f"已对{target}设置：" + "、".join(parts)


def _describe_text_fit(
    autofit: Optional[str], word_wrap: Optional[bool], anchor: Optional[str], margins: Dict[str, float]
) -> str:
    parts: List[str] = []
    if autofit is not None:
        parts.append(_AUTOFIT_LABELS[autofit])
    if word_wrap is not None:
        parts.append("自动换行开" if word_wrap else "自动换行关")
    if anchor is not None:
        parts.append(_ANCHOR_LABELS[anchor])
    if margins:
        parts.append("内边距 " + " ".join(f"{_MARGIN_LABELS[key]} {_fmt(value)}pt" for key, value in margins.items()))
    return "已设置文本框：" + "、".join(parts)


def _finish(summary: str, changed: List[str]) -> Dict[str, Any]:
    if not changed:
        summary += "（与当前一致，无实际变化）"
    return {"changed": changed, "summary": summary}


# ---------- 公开 API ----------


def format_paragraphs(
    text_frame: TextFrame,
    *,
    paragraphs: Optional[Sequence[int]] = None,
    line_spacing: Optional[float] = None,
    line_spacing_pt: Optional[float] = None,
    space_before_pt: Optional[float] = None,
    space_after_pt: Optional[float] = None,
    bullet: Optional[str] = None,
    bullet_char: Optional[str] = None,
    indent_level: Optional[int] = None,
) -> Dict[str, Any]:
    """批量设置段落格式，返回 {"before", "after", "changed", "summary"}。

    paragraphs 为 0-based 段落序号列表，None 表示全部；line_spacing 是倍数
    （0.5–5），line_spacing_pt 是固定行距（1–400pt），二者互斥；None 的参数
    原样不动。before/after 只含被选中的段落（{"paragraphs": [...]}）。
    """
    fn = "format_paragraphs"
    if not isinstance(text_frame, TextFrame):
        raise ValueError(f"{fn}: text_frame 必须是 python-pptx 的 TextFrame（形状文本框或表格单元格）")
    if bullet is not None:
        bullet = _check_choice(bullet, ("on", "off"), "bullet", fn)
    if bullet_char is not None:
        if bullet != "on":
            raise ValueError(f'{fn}: bullet_char 必须与 bullet="on" 搭配使用')
        if not isinstance(bullet_char, str) or len(bullet_char) != 1 or ord(bullet_char) > 0xFFFF:
            raise ValueError(f"{fn}: bullet_char 必须是单个字符（收到 {bullet_char!r}）")
    given = [
        name for name, value in (
            ("line_spacing", line_spacing), ("line_spacing_pt", line_spacing_pt),
            ("space_before_pt", space_before_pt), ("space_after_pt", space_after_pt),
            ("bullet", bullet), ("indent_level", indent_level),
        ) if value is not None
    ]
    if not given:
        raise ValueError(
            f"{fn}: 至少提供一个格式参数（line_spacing / line_spacing_pt / space_before_pt / "
            "space_after_pt / bullet / indent_level）"
        )
    if line_spacing is not None and line_spacing_pt is not None:
        raise ValueError(f"{fn}: line_spacing 与 line_spacing_pt 只能二选一")
    if line_spacing is not None:
        line_spacing = _check_number(line_spacing, MIN_LINE_SPACING, MAX_LINE_SPACING, "line_spacing", fn)
    if line_spacing_pt is not None:
        line_spacing_pt = _check_number(line_spacing_pt, MIN_LINE_SPACING_PT, MAX_SPACING_PT, "line_spacing_pt", fn)
    if space_before_pt is not None:
        space_before_pt = _check_number(space_before_pt, 0.0, MAX_SPACING_PT, "space_before_pt", fn)
    if space_after_pt is not None:
        space_after_pt = _check_number(space_after_pt, 0.0, MAX_SPACING_PT, "space_after_pt", fn)
    if indent_level is not None and (
            isinstance(indent_level, bool) or not isinstance(indent_level, int)
            or not 0 <= indent_level <= MAX_INDENT_LEVEL):
        raise ValueError(f"{fn}: indent_level 必须是 0–{MAX_INDENT_LEVEL} 的整数（收到 {indent_level!r}）")

    all_paragraphs = text_frame._txBody.p_lst
    total = len(all_paragraphs)
    if paragraphs is None:
        targets = list(range(total))
    else:
        if isinstance(paragraphs, (str, bytes)) or not isinstance(paragraphs, Iterable):
            raise ValueError(f"{fn}: paragraphs 必须是整数列表（收到 {paragraphs!r}）")
        targets = []
        for index in paragraphs:
            if isinstance(index, bool) or not isinstance(index, int):
                raise ValueError(f"{fn}: 段落序号必须是整数（收到 {index!r}）")
            if index < 0 or index >= total:
                valid = f"0–{total - 1}" if total else "无段落"
                raise ValueError(f"{fn}: 段落序号越界：{index}（有效范围 {valid}）")
            if index not in targets:
                targets.append(index)
        if not targets:
            raise ValueError(f"{fn}: paragraphs 为空列表：至少选一段")

    before = [_paragraph_meta(all_paragraphs[index], index) for index in targets]
    char = bullet_char or DEFAULT_BULLET_CHAR
    for index in targets:
        pPr = all_paragraphs[index].get_or_add_pPr()
        if line_spacing is not None:
            pPr.line_spacing = line_spacing
        if line_spacing_pt is not None:
            pPr.line_spacing = Pt(line_spacing_pt)
        if space_before_pt is not None:
            pPr.space_before = Pt(space_before_pt)
        if space_after_pt is not None:
            pPr.space_after = Pt(space_after_pt)
        if indent_level is not None:
            pPr.set("lvl", str(indent_level))
        if bullet == "on":
            _turn_bullet_on(pPr, char)
        elif bullet == "off":
            _turn_bullet_off(pPr)
    after = [_paragraph_meta(all_paragraphs[index], index) for index in targets]

    changed = [
        name for name in _PARAGRAPH_KEYS if name in given
        and any(any(old[key] != new[key] for key in _PARAGRAPH_KEYS[name]) for old, new in zip(before, after))
    ]
    summary = _describe_paragraphs(
        targets, total, line_spacing, line_spacing_pt, space_before_pt, space_after_pt,
        bullet, char, indent_level,
    )
    result: Dict[str, Any] = {"before": {"paragraphs": before}, "after": {"paragraphs": after}}
    result.update(_finish(summary, changed))
    return result


def set_text_fit(
    shape: Any,
    *,
    autofit: Optional[str] = None,
    word_wrap: Optional[bool] = None,
    anchor: Optional[str] = None,
    margins_pt: Optional[Dict[str, Optional[float]]] = None,
) -> Dict[str, Any]:
    """设置文本框的自动适应 / 换行 / 锚点 / 内边距，返回 {"before", "after", "changed", "summary"}。

    shape 可以是带 text_frame 的形状，也可以直接传 TextFrame（表格单元格）。
    before/after 是 bodyPr 层的四个键（autofit / word_wrap / anchor / margins_pt）。
    """
    fn = "set_text_fit"
    frame = _text_frame(shape, fn)
    given = [
        name for name, value in (
            ("autofit", autofit), ("word_wrap", word_wrap), ("anchor", anchor), ("margins_pt", margins_pt),
        ) if value is not None
    ]
    if not given:
        raise ValueError(f"{fn}: 至少提供一个参数（autofit / word_wrap / anchor / margins_pt）")
    if autofit is not None:
        autofit = _check_choice(autofit, tuple(_AUTOFIT_ELEMENTS), "autofit", fn)
    if word_wrap is not None and not isinstance(word_wrap, bool):
        raise ValueError(f"{fn}: word_wrap 必须是布尔值（收到 {word_wrap!r}）")
    if anchor is not None:
        anchor = _check_choice(anchor, tuple(_ANCHOR_ENUMS), "anchor", fn)
    margins = _check_margins(margins_pt, fn)

    before = _body_meta(frame)
    bodyPr = frame._txBody.bodyPr
    if autofit is not None:
        getattr(bodyPr, "get_or_change_to_" + _AUTOFIT_ELEMENTS[autofit])()
    if word_wrap is not None:
        frame.word_wrap = word_wrap
    if anchor is not None:
        frame.vertical_anchor = _ANCHOR_ENUMS[anchor]
    for key, value in margins.items():
        bodyPr.set(_MARGIN_ATTRS[key], str(int(round(value * EMU_PER_PT))))
    after = _body_meta(frame)

    changed: List[str] = []
    for name in ("autofit", "word_wrap", "anchor", "margins_pt"):
        if name not in given:
            continue
        if name == "margins_pt":
            if any(before["margins_pt"] is None or before["margins_pt"].get(key) != value
                   for key, value in margins.items()):
                changed.append(name)
        elif before[name] != after[name]:
            changed.append(name)
    result: Dict[str, Any] = {"before": before, "after": after}
    result.update(_finish(_describe_text_fit(autofit, word_wrap, anchor, margins), changed))
    return result


def get_text_layout(shape: Any) -> Dict[str, Any]:
    """读取文本框排版：bodyPr 四项 + 每段的 level/行距/段距/项目符号/前 40 字。

    没在元素上显式写出的值记为 "inherited"（autofit/bullet）或 None。
    """
    frame = _text_frame(shape, "get_text_layout")
    layout = _body_meta(frame)
    layout["paragraphs"] = [_paragraph_meta(p, index) for index, p in enumerate(frame._txBody.p_lst)]
    return layout
