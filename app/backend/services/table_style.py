"""v0.7：表格样式引擎——预设 + 显式参数 → 单元格级 OOXML。

为什么逐格写显式格式而不是只切 tableStyleId：内置样式 id 在 PowerPoint / LibreOffice /
WPS 里渲染不一致，python-pptx 又没有单元格边框 API；把填充、四边线和文字属性显式写出，
三个渲染器结果一致，get_table_style 也能把「当前生效的样式」读回来给 AI 做前后对照。

OOXML 硬约束（错了 PowerPoint 会报「需要修复」）：
- a:tcPr 子元素顺序固定：lnL、lnR、lnT、lnB、lnTlToBr、lnBlToTr、cell3D、填充、headers、
  extLst——线元素一律插在填充之前；
- a:tblPr 只有属性和 a:tableStyleId，firstRow/bandRow/firstCol 是「套用内置样式哪部分
  条件格式」的开关，不写子元素；
- 合并单元格只有原点 a:tc 参与渲染，被 span 覆盖的格子跳过。

参数语义：preset 给基线，显式关键字覆盖基线；None = 不动；"none" / {"none": true} = 移除
（填充写 a:noFill，边框在 a:lnX 里写 a:noFill，文字颜色则删掉显式颜色）。
minimal 预设用到仅预设可带的 header_bottom_border 键（表头下边线），显式传 border 会覆盖它。
只给 band_fill 不给 band 时视为开启斑马纹。

契约：table 必须是 python-pptx Table；参数非法抛 ValueError（消息以函数名开头）；所有校验
先于写入，非法输入不会留下半套样式；返回值都是可 JSON 序列化的 dict，不碰文件系统。
"""
from __future__ import annotations

import re
from typing import Any, Dict, Optional, Tuple

from lxml import etree
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.table import Table

EMU_PER_PT = 12700
DEFAULT_BORDER_PT = 0.75
MAX_BORDER_PT = 12.0

# a:tcPr 子元素顺序（ECMA-376 CT_TableCellProperties）
_TCPR_SEQ = (
    "a:lnL", "a:lnR", "a:lnT", "a:lnB", "a:lnTlToBr", "a:lnBlToTr", "a:cell3D",
    "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill",
    "a:headers", "a:extLst",
)
_FILL_TAGS = frozenset(qn(tag) for tag in _TCPR_SEQ[7:13])
_TCPR_TAIL = (qn("a:headers"), qn("a:extLst"))
# (tcPr 线元素, get_table_style 里的键)
_CELL_SIDES = (("a:lnL", "left"), ("a:lnR", "right"), ("a:lnT", "top"), ("a:lnB", "bottom"))
# a:rPr 里填充元素之后才允许出现的子元素（文字描边 a:ln 排在填充之前）
_RPR_AFTER_FILL = tuple(qn(tag) for tag in (
    "a:effectLst", "a:effectDag", "a:scene3d", "a:sp3d", "a:highlight", "a:uLnTx", "a:uLn",
    "a:uFillTx", "a:uFill", "a:latin", "a:ea", "a:cs", "a:sym", "a:hlinkClick",
    "a:hlinkMouseOver", "a:rtl", "a:extLst",
))

_HEX_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
# a:schemeClr 允许的主题色名（ECMA-376 ST_SchemeColorVal），不区分大小写
SCHEME_COLORS = frozenset((
    "bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink", "phclr", "dk1", "lt1", "dk2", "lt2",
))

TABLE_PRESETS: Dict[str, Dict[str, Any]] = {
    "header_band": {
        "header_fill": {"type": "scheme", "value": "accent1"},
        "header_text_color": "FFFFFF",
        "bold_header": True,
        "band": True,
        "band_fill": {"type": "scheme", "value": "accent1", "tint": 0.88},
        "border": {"none": True},
    },
    "header_only": {
        "header_fill": {"type": "scheme", "value": "accent1"},
        "header_text_color": "FFFFFF",
        "bold_header": True,
    },
    "plain_grid": {
        "border": {"color": "BFBFBF", "width_pt": 0.75},
    },
    "zebra": {
        "header_fill": "1F2937",
        "header_text_color": "FFFFFF",
        "bold_header": True,
        "band": True,
        "band_fill": "F3F4F6",
        "border": {"color": "E5E7EB", "width_pt": 0.5},
    },
    "minimal": {
        "header_fill": "none",
        "body_fill": "none",
        "band": False,
        "bold_header": True,
        "border": {"none": True},
        "header_bottom_border": {"color": {"type": "scheme", "value": "accent1"}, "width_pt": 1.5},
    },
    "dark_header": {
        "header_fill": "1A1A2E",
        "header_text_color": "FFFFFF",
        "bold_header": True,
        "body_fill": "FFFFFF",
        "band": True,
        "band_fill": "F3F4F6",
        "border": {"color": "E5E7EB", "width_pt": 0.5},
    },
}

_PRESET_LABELS = {
    "header_band": "强调色表头 + 浅色斑马纹",
    "header_only": "仅强调色表头",
    "plain_grid": "灰色网格线",
    "zebra": "深色表头 + 斑马纹",
    "minimal": "极简，仅表头下边线",
    "dark_header": "深色表头 + 白色表体",
}

STYLE_KEYS = ("header_fill", "header_text_color", "body_fill", "band_fill", "band",
              "bold_header", "border", "first_row", "first_col")
_KNOB_LABELS = {
    "header_fill": "表头填充", "header_text_color": "表头文字颜色", "body_fill": "表体填充",
    "band_fill": "斑马纹填充", "band": "斑马纹开关", "bold_header": "表头加粗", "border": "边框",
    "header_bottom_border": "表头下边线",
}

_COLOR_HINT = "（需要 6 位十六进制如 1F2937、{\"type\": \"scheme\", \"value\": \"accent1\"} 或 \"none\"）"
_BORDER_HINT = "（需要 {\"color\": .., \"width_pt\": ..} 或 {\"none\": true}）"


# ---------- 参数解析 ----------


def _short(value: Any) -> str:
    text = repr(value)
    return text if len(text) <= 40 else text[:37] + "..."


def _transforms(spec: Dict[str, Any], label: str, out: Dict[str, Any]) -> None:
    for key in ("tint", "alpha"):
        raw = spec.get(key)
        if raw is None:
            continue
        if isinstance(raw, bool) or not isinstance(raw, (int, float)) or not 0 <= raw <= 1:
            raise ValueError(f"style_table: {label}.{key} 必须是 0~1 之间的数字，收到 {_short(raw)}")
        out[key] = float(raw)


def _parse_color(value: Any, label: str) -> Dict[str, Any]:
    """颜色参数 → 规范化 dict：{"type": rgb|scheme, "value": .., ["tint"/"alpha"]} 或 {"type": "none"}。"""
    if isinstance(value, str):
        text = value.strip()
        if text.lower() == "none":
            return {"type": "none"}
        hex_text = text[1:] if text.startswith("#") else text
        if _HEX_RE.match(hex_text):
            return {"type": "rgb", "value": hex_text.upper()}
    elif isinstance(value, dict):
        if value.get("none") is True and "color" not in value:
            return {"type": "none"}
        kind = str(value.get("type") or "").strip().lower()
        if kind in ("scheme", "rgb"):
            name = str(value.get("value") or "").strip()
            if kind == "scheme":
                name = name.lower()
                if name not in SCHEME_COLORS:
                    raise ValueError(
                        f"style_table: {label} 的主题色名不支持：{name or '空'}"
                        "（可选 accent1~accent6、bg1/tx1/bg2/tx2、hlink/folHlink）"
                    )
            else:
                name = name[1:] if name.startswith("#") else name
                if not _HEX_RE.match(name):
                    raise ValueError(f"style_table: {label} 的 RGB 值必须是 6 位十六进制，收到 {_short(value.get('value'))}")
                name = name.upper()
            out = {"type": kind, "value": name}
            _transforms(value, label, out)
            return out
        raise ValueError(f"style_table: {label} 的颜色类型不支持：{kind or '空'}（可选 scheme/rgb）")
    raise ValueError(f"style_table: {label} 颜色格式错误：{_short(value)}" + _COLOR_HINT)


def _parse_border(value: Any, label: str) -> Dict[str, Any]:
    """边框参数 → {"none": True} 或 {"color": 规范化颜色, "width_pt": 磅}。"""
    if isinstance(value, str) and value.strip().lower() == "none":
        return {"none": True}
    if not isinstance(value, dict):
        raise ValueError(f"style_table: {label} 边框格式错误：{_short(value)}" + _BORDER_HINT)
    if value.get("none") is True and "color" not in value:
        return {"none": True}
    if "color" not in value:
        raise ValueError(f"style_table: {label} 边框缺少 color：{_short(value)}" + _BORDER_HINT)
    color = _parse_color(value.get("color"), f"{label}.color")
    if color["type"] == "none":
        return {"none": True}
    raw_width = value.get("width_pt", DEFAULT_BORDER_PT)
    if (isinstance(raw_width, bool) or not isinstance(raw_width, (int, float))
            or not 0 < raw_width <= MAX_BORDER_PT):
        raise ValueError(
            f"style_table: {label}.width_pt 必须是大于 0 且不超过 {MAX_BORDER_PT:g} 的磅数，收到 {_short(raw_width)}"
        )
    return {"color": color, "width_pt": float(raw_width)}


def _parse_bool(value: Any, label: str) -> Optional[bool]:
    if value is None or isinstance(value, bool):
        return value
    raise ValueError(f"style_table: {label} 必须是布尔值 true/false，收到 {_short(value)}")


# ---------- OOXML 写入 ----------


def _new(tag: str, attrs: Optional[Dict[str, str]] = None) -> etree._Element:
    elm = OxmlElement(tag)
    for name, value in (attrs or {}).items():
        elm.set(name, value)
    return elm


def _pct(value: float) -> str:
    return str(int(round(value * 100000)))


def _color_elm(color: Dict[str, Any]) -> etree._Element:
    tag = "a:schemeClr" if color["type"] == "scheme" else "a:srgbClr"
    elm = _new(tag, {"val": color["value"]})
    for key in ("tint", "alpha"):
        if color.get(key) is not None:
            elm.append(_new("a:" + key, {"val": _pct(color[key])}))
    return elm


def _fill_elm(color: Dict[str, Any]) -> etree._Element:
    if color["type"] == "none":
        return _new("a:noFill")
    fill = _new("a:solidFill")
    fill.append(_color_elm(color))
    return fill


def _insert_before(parent: etree._Element, elm: etree._Element, successors: Tuple[Any, ...]) -> None:
    """把 elm 插到第一个「必须排在它后面」的兄弟之前，没有就追加到末尾。"""
    for child in parent:
        if child.tag in successors:
            child.addprevious(elm)
            return
    parent.append(elm)


def _remove_children(parent: etree._Element, tags: Any) -> None:
    for child in list(parent):
        if child.tag in tags:
            parent.remove(child)


def _set_cell_fill(tc: etree._Element, color: Dict[str, Any]) -> None:
    tcPr = tc.get_or_add_tcPr()
    _remove_children(tcPr, _FILL_TAGS)
    _insert_before(tcPr, _fill_elm(color), _TCPR_TAIL)


def _line_elm(tag: str, spec: Dict[str, Any]) -> etree._Element:
    line = _new(tag)
    if spec.get("none"):
        line.append(_new("a:noFill"))
        return line
    line.set("w", str(int(round(spec["width_pt"] * EMU_PER_PT))))
    line.append(_fill_elm(spec["color"]))
    return line


def _set_cell_lines(tc: etree._Element, lines: Dict[str, Dict[str, Any]]) -> None:
    """lines: {"a:lnL": 边框规格, ...}，只写给出的那几边。"""
    tcPr = tc.get_or_add_tcPr()
    for tag, spec in lines.items():
        index = _TCPR_SEQ.index(tag)
        successors = tuple(qn(later) for later in _TCPR_SEQ[index + 1:])
        _remove_children(tcPr, (qn(tag),))
        _insert_before(tcPr, _line_elm(tag, spec), successors)


def _style_runs(tc: etree._Element, bold: Optional[bool], color: Optional[Dict[str, Any]]) -> bool:
    """只动已有 run；空段落不碰（没有 run 可以承载 rPr）。没有要写的东西就直接返回，不留空 rPr。"""
    if bold is None and color is None:
        return False
    txBody = tc.find(qn("a:txBody"))
    if txBody is None:
        return False
    touched = False
    for paragraph in txBody.findall(qn("a:p")):
        for run in paragraph.findall(qn("a:r")):
            rPr = run.find(qn("a:rPr"))
            if rPr is None:
                rPr = _new("a:rPr")
                run.insert(0, rPr)
            if bold is not None:
                rPr.set("b", "1" if bold else "0")
                touched = True
            if color is not None:
                _remove_children(rPr, _FILL_TAGS)
                if color["type"] != "none":
                    _insert_before(rPr, _fill_elm(color), _RPR_AFTER_FILL)
                touched = True
    return touched


# ---------- 读回 ----------


def _read_color(elm: etree._Element) -> Dict[str, Any]:
    """a:srgbClr / a:schemeClr → 规范化 dict；rgb 且无变换时直接给 6 位十六进制字符串。"""
    if elm.tag == qn("a:srgbClr"):
        out: Dict[str, Any] = {"type": "rgb", "value": (elm.get("val") or "").upper()}
    elif elm.tag == qn("a:schemeClr"):
        out = {"type": "scheme", "value": elm.get("val") or ""}
    else:
        return {"type": etree.QName(elm).localname}
    for key in ("tint", "alpha"):
        child = elm.find(qn("a:" + key))
        if child is not None:
            out[key] = round(int(child.get("val") or 0) / 100000, 4)
    if out["type"] == "rgb" and len(out) == 2:
        return out["value"]
    return out


def _read_fill(parent: Optional[etree._Element]) -> Optional[Any]:
    if parent is None:
        return None
    for tag in _FILL_TAGS:
        child = parent.find(tag)
        if child is not None:
            break
    else:
        return None
    if child.tag == qn("a:noFill"):
        return "none"
    if child.tag != qn("a:solidFill") or len(child) == 0:
        return {"type": etree.QName(child).localname}
    return _read_color(child[0])


def _read_line(tcPr: Optional[etree._Element], tag: str) -> Optional[Dict[str, Any]]:
    line = tcPr.find(qn(tag)) if tcPr is not None else None
    if line is None:
        return None
    if line.find(qn("a:noFill")) is not None:
        return {"none": True}
    color: Any = None
    for fill_tag in _FILL_TAGS:
        fill = line.find(fill_tag)
        if fill is not None and len(fill) > 0:
            color = _read_color(fill[0])
            break
    width = line.get("w")
    return {"color": color, "width_pt": round(int(width) / EMU_PER_PT, 4) if width else None}


def _read_border(tc: Optional[etree._Element]) -> Optional[Dict[str, Any]]:
    tcPr = tc.find(qn("a:tcPr")) if tc is not None else None
    sides = {key: _read_line(tcPr, tag) for tag, key in _CELL_SIDES}
    if all(side is None for side in sides.values()):
        return None
    if all(side == sides["left"] for side in sides.values()):
        return sides["left"]
    return {"mixed": True, **sides}


def _first_run(tc: Optional[etree._Element]) -> Optional[etree._Element]:
    txBody = tc.find(qn("a:txBody")) if tc is not None else None
    if txBody is None:
        return None
    for paragraph in txBody.findall(qn("a:p")):
        runs = paragraph.findall(qn("a:r"))
        if runs:
            return runs[0]
    return None


def _read_bold(tc: Optional[etree._Element]) -> Optional[bool]:
    run = _first_run(tc)
    rPr = run.find(qn("a:rPr")) if run is not None else None
    raw = rPr.get("b") if rPr is not None else None
    if raw in ("1", "true"):
        return True
    if raw in ("0", "false"):
        return False
    return None


def _read_run_color(tc: Optional[etree._Element]) -> Optional[Any]:
    run = _first_run(tc)
    return _read_fill(run.find(qn("a:rPr"))) if run is not None else None


def _probe_cell(table: Table, row_index: int) -> Optional[etree._Element]:
    """该行第一个没被合并覆盖的格子元素（没有则 None）。"""
    if row_index >= len(table.rows):
        return None
    for cell in table.rows[row_index].cells:
        if not cell.is_spanned:
            return cell._tc
    return None


def _probe_fill(table: Table, row_index: int) -> Optional[Any]:
    tc = _probe_cell(table, row_index)
    return None if tc is None else _read_fill(tc.find(qn("a:tcPr")))


def get_table_style(table: Table) -> Dict[str, Any]:
    """读回当前生效的表格样式（表头看 (0,0)，表体看第 1/2 行首个未合并格），供 before/after 对照。

    颜色以 style_table 能直接复用的形式返回：十六进制字符串 / scheme dict / "none"；
    没有显式值时为 None。band_fill 只在 bandRow 开启时读取奇数行。
    """
    if not isinstance(table, Table):
        raise ValueError("get_table_style: 不是表格对象（需要 python-pptx 的 Table）")
    header = _probe_cell(table, 0)
    band = bool(table.horz_banding)
    return {
        "rows": len(table.rows),
        "cols": len(table.columns),
        "header_fill": _probe_fill(table, 0),
        "header_text_color": _read_run_color(header),
        "body_fill": _probe_fill(table, 2 if band else 1),
        "band_fill": _probe_fill(table, 1) if band else None,
        "band": band,
        "bold_header": _read_bold(header),
        "border": _read_border(header),
        "first_row": bool(table.first_row),
        "first_col": bool(table.first_col),
    }


# ---------- 入口 ----------


def style_table(table: Table, *, preset: Optional[str] = None, header_fill: Any = None,
                header_text_color: Any = None, body_fill: Any = None, band_fill: Any = None,
                band: Optional[bool] = None, bold_header: Optional[bool] = None,
                border: Any = None, first_col: Optional[bool] = None) -> Dict[str, Any]:
    """给 python-pptx Table 套样式：preset 打底，显式参数覆盖。

    header_* 作用于第 0 行；band=True 时奇数表体行（1、3、5…）填 band_fill，其余表体行填
    body_fill（band=False 时 body_fill 铺满全部表体行）；border 作用于每个格子四边；
    first_col 置 tblPr@firstCol。套了表头样式就置 firstRow="1"，band 显式给出时同步 bandRow。
    返回 {"before", "after", "changed", "cells_styled", "summary"}。
    """
    if not isinstance(table, Table):
        raise ValueError("style_table: 不是表格对象（需要 python-pptx 的 Table）")
    if preset is not None and (not isinstance(preset, str) or preset not in TABLE_PRESETS):
        raise ValueError(f"style_table: 未知预设：{_short(preset)}（可选 {'/'.join(TABLE_PRESETS)}）")
    base = TABLE_PRESETS.get(preset) or {}

    def pick(explicit: Any, key: str) -> Any:
        return explicit if explicit is not None else base.get(key)

    def color_of(value: Any, label: str) -> Optional[Dict[str, Any]]:
        return None if value is None else _parse_color(value, label)

    header_fill_v = color_of(pick(header_fill, "header_fill"), "header_fill")
    header_text_v = color_of(pick(header_text_color, "header_text_color"), "header_text_color")
    body_fill_v = color_of(pick(body_fill, "body_fill"), "body_fill")
    band_fill_v = color_of(pick(band_fill, "band_fill"), "band_fill")
    border_raw = pick(border, "border")
    border_v = None if border_raw is None else _parse_border(border_raw, "border")
    bottom_v = None
    if border is None and base.get("header_bottom_border") is not None:
        bottom_v = _parse_border(base["header_bottom_border"], "header_bottom_border")
    bold_v = _parse_bool(pick(bold_header, "bold_header"), "bold_header")
    first_col_v = _parse_bool(first_col, "first_col")
    band_v = _parse_bool(band, "band")
    if band_v is None:
        band_v = _parse_bool(base.get("band"), "band")
        if band_v is None and band_fill_v is not None:
            band_v = True

    before = get_table_style(table)
    styled = 0
    seen: Dict[int, etree._Element] = {}
    for row_index, row in enumerate(table.rows):
        for cell in row.cells:
            tc = cell._tc
            # lxml 代理对象可能被回收后 id 复用，seen 的 value 顺便把它钉住
            if id(tc) in seen or cell.is_spanned:
                continue
            seen[id(tc)] = tc
            if row_index == 0:
                fill = header_fill_v
            elif band_v:
                fill = band_fill_v if row_index % 2 else body_fill_v
            else:
                fill = body_fill_v
            touched = False
            if fill is not None:
                _set_cell_fill(tc, fill)
                touched = True
            lines: Dict[str, Dict[str, Any]] = {}
            if border_v is not None:
                lines = {tag: border_v for tag, _key in _CELL_SIDES}
            if row_index == 0 and bottom_v is not None:
                lines["a:lnB"] = bottom_v
            if lines:
                _set_cell_lines(tc, lines)
                touched = True
            if row_index == 0 and _style_runs(tc, bold_v, header_text_v):
                touched = True
            styled += 1 if touched else 0

    if any(value is not None for value in (header_fill_v, header_text_v, bold_v, bottom_v)):
        table.first_row = True
    if band_v is not None:
        table.horz_banding = band_v
    if first_col_v is not None:
        table.first_col = first_col_v

    after = get_table_style(table)
    changed = [key for key in STYLE_KEYS if before[key] != after[key]]
    applied = [key for key, value in (
        ("header_fill", header_fill_v), ("header_text_color", header_text_v), ("body_fill", body_fill_v),
        ("band_fill", band_fill_v), ("band", band_v), ("bold_header", bold_v), ("border", border_v),
        ("header_bottom_border", bottom_v),
    ) if value is not None]
    labels = "、".join(_KNOB_LABELS[key] for key in applied) or "无样式改动"
    shape = f"{after['rows']}×{after['cols']}"
    if preset is None:
        summary = f"已更新 {shape} 表格样式：{labels}，样式化 {styled} 个单元格"
    else:
        summary = f"已为 {shape} 表格应用 {preset} 预设（{_PRESET_LABELS[preset]}）：{labels}，样式化 {styled} 个单元格"
    return {"before": before, "after": after, "changed": changed, "cells_styled": styled, "summary": summary}


__all__ = ["TABLE_PRESETS", "STYLE_KEYS", "SCHEME_COLORS", "style_table", "get_table_style"]
