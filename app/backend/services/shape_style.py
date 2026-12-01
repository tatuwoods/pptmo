"""v0.7：形状样式引擎——填充 / 线条 / 阴影 / 圆角 / 旋转翻转。

对标 AI 设计工具的「选中对象 → 改样式」：AI 产出结构化参数，这里确定性落到 OOXML，
不经过渲染器也不碰文件系统；调用方只负责按 shape_id 找到 python-pptx 形状对象。

OOXML 正确性约束（比功能数量重要）：
- `a:spPr` 子元素顺序固定：xfrm → prstGeom/custGeom → 填充 → ln → effectLst → …，
  每类写入都按这个顺序定位，而不是简单 append；
- 继承几何的占位符（python-pptx add_slide 出来的标题/正文框都没有自己的 a:xfrm）
  绝不凭空加 xfrm；只有显式要求旋转/翻转时才用有效几何（布局 → 母版）物化一个
  完整的 xfrm——python-pptx 的 `shape.rotation = x` 会写出只有 rot、没有 off/ext 的
  空 xfrm，形状位置随之丢失；
- python-pptx 0.6.23 的枚举不认识 `phClr` / `sysDot` 等 schema 合法值，所以属性一律
  走 lxml 原生 set/get，绕开它的类型校验；
- 先校验全部参数、再统一落盘：任一参数非法时形状保持原样。

公开 API：
    set_shape_style(shape, *, fill, line, shadow, corner_radius, rotation, flip_h, flip_v)
    get_shape_style(shape)
非法输入抛 ValueError（中文、以函数名开头），返回值均为可 JSON 序列化的 dict。
"""
from __future__ import annotations

import math
import re
from typing import Any, Dict, Iterator, List, NoReturn, Optional, Tuple

from lxml import etree
from pptx.oxml.xmlchemy import OxmlElement
from pptx.shapes.base import BaseShape

EMU_PER_PT = 12700
ANGLE_UNIT = 60000        # 1° = 60000（a:xfrm@rot / a:lin@ang / a:outerShdw@dir 共用）
FULL_TURN = 360 * ANGLE_UNIT
PERCENT_UNIT = 100000     # 100% = 100000（a:alpha / a:gs@pos / 圆角 adj 共用）
MAX_LINE_PT = 100.0
MAX_GRADIENT_STOPS = 6
ROUND_RECT_DEFAULT_ADJ = 16667   # roundRect 未写 adj 时的 preset 默认值

_FILL_TAGS = ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill")
_AFTER_FILL = ("a:ln", "a:effectLst", "a:effectDag", "a:scene3d", "a:sp3d", "a:extLst")
_AFTER_LN = ("a:effectLst", "a:effectDag", "a:scene3d", "a:sp3d", "a:extLst")
_AFTER_EFFECT = ("a:effectDag", "a:scene3d", "a:sp3d", "a:extLst")
_LINE_FILL_TAGS = ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill")
_FILL_LOCALS = frozenset(tag.split(":", 1)[1] for tag in _FILL_TAGS)
_LINE_FILL_LOCALS = frozenset(tag.split(":", 1)[1] for tag in _LINE_FILL_TAGS)
_COLOR_TAGS = {"srgbClr", "schemeClr", "sysClr", "scrgbClr", "hslClr", "prstClr"}
_RECT_PRSTS = ("rect", "roundRect")

_HEX_COLOR_RE = re.compile(r"^[0-9A-Fa-f]{6}$")

# ST_SchemeColorVal 全集 + PowerPoint UI 名称；phClr 只在主题 fmtScheme 内有意义
_SCHEME_LOOKUP = {name.lower(): name for name in (
    "bg1", "tx1", "bg2", "tx2", "dk1", "dk2", "lt1", "lt2",
    "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
    "hlink", "folHlink", "phClr",
)}
_SCHEME_LOOKUP.update({
    "background1": "bg1", "text1": "tx1", "background2": "bg2", "text2": "tx2",
    "light1": "lt1", "dark1": "dk1", "light2": "lt2", "dark2": "dk2",
    "hyperlink": "hlink", "followedhyperlink": "folHlink",
})

# ST_PresetLineDashVal 全集（python-pptx 枚举缺 sysDot / sysDashDot / sysDashDotDot）
_DASH_STYLES = (
    "solid", "dash", "dot", "dashDot",
    "lgDash", "lgDashDot", "lgDashDotDot", "sysDash", "sysDot", "sysDashDot", "sysDashDotDot",
)
_DASH_LOOKUP = {name.lower(): name for name in _DASH_STYLES}
# dashDotDot 不是 schema 合法取值，按别名接受但写成 lgDashDotDot（与 shapes_draw 一致）
_DASH_LOOKUP["dashdotdot"] = "lgDashDotDot"

_STYLE_LABELS = {
    "fill": "填充", "line": "线条", "shadow": "阴影", "corner_radius": "圆角",
    "rotation": "旋转", "flip_h": "水平翻转", "flip_v": "垂直翻转",
}


# ---------- 参数校验 ----------

def _fail(fn: str, message: str) -> NoReturn:
    raise ValueError(f"{fn}: {message}")


def _number(value: Any, label: str, low: float, high: float, fn: str) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float, str)):
        _fail(fn, f"{label} 须为数字，收到 {value!r}")
    try:
        number = float(value)
    except ValueError:
        _fail(fn, f"{label} 须为数字，收到 {value!r}")
    if math.isnan(number) or number < low or number > high:
        _fail(fn, f"{label} 超出范围（{low:g}..{high:g}）：{value}")
    return number


def _hex_color(value: Any, label: str, fn: str) -> str:
    text = "" if value is None else str(value).strip()
    if text.startswith("#"):
        text = text[1:]
    if not _HEX_COLOR_RE.fullmatch(text):
        _fail(fn, f"{label} 颜色格式无效：{value}（须为 6 位十六进制 RRGGBB，如 1A1A2E）")
    return text.upper()


def _alpha(value: Any, label: str, fn: str) -> Optional[float]:
    if value is None:
        return None
    return _number(value, label, 0.0, 1.0, fn)


def _check_keys(spec: Dict[str, Any], allowed: frozenset, label: str, fn: str) -> None:
    unknown = sorted(str(key) for key in spec if key not in allowed)
    if unknown:
        _fail(fn, f"{label} 含未知字段：{'、'.join(unknown)}")


def _scheme_color(value: Any, fn: str) -> str:
    name = _SCHEME_LOOKUP.get(re.sub(r"[\s_-]+", "", str(value or "")).lower())
    if name is None:
        _fail(fn, f"fill.value 主题色名称无效：{value}（支持 bg1/tx1/bg2/tx2/accent1..6/hlink/folHlink）")
    return name


def _parse_gradient(fill: Dict[str, Any], fn: str) -> Dict[str, Any]:
    stops = fill.get("stops")
    count = len(stops) if isinstance(stops, (list, tuple)) else 0
    if not 2 <= count <= MAX_GRADIENT_STOPS:
        _fail(fn, f"gradient 填充的 stops 须为 2..{MAX_GRADIENT_STOPS} 个对象的列表（收到 {count} 个）")
    last = count - 1
    parsed: List[Dict[str, Any]] = []
    for index, stop in enumerate(stops):
        label = f"fill.stops[{index}]"
        if not isinstance(stop, dict):
            _fail(fn, f"{label} 须为对象")
        _check_keys(stop, frozenset({"color", "position", "alpha"}), label, fn)
        if stop.get("color") is None:
            _fail(fn, f"{label} 缺少 color")
        parsed.append({
            "color": _hex_color(stop["color"], f"{label}.color", fn),
            "position": _number(stop.get("position", index / last), f"{label}.position", 0.0, 1.0, fn),
            "alpha": _alpha(stop.get("alpha"), f"{label}.alpha", fn),
        })
    # 渲染器按升序理解色标；position 缺省时均分
    parsed.sort(key=lambda stop: stop["position"])
    return {
        "type": "gradient",
        "angle": _number(fill.get("angle", 90), "fill.angle", 0.0, 360.0, fn),
        "stops": parsed,
    }


def _parse_fill(fill: Any, fn: str) -> Dict[str, Any]:
    if isinstance(fill, str):
        fill = {"color": fill}
    if not isinstance(fill, dict):
        _fail(fn, "fill 格式无效，须为对象")
    kind = str(fill.get("type") or ("solid" if "color" in fill else "")).strip().lower()
    if kind == "solid":
        _check_keys(fill, frozenset({"type", "color", "alpha"}), "fill", fn)
        if fill.get("color") is None:
            _fail(fn, "solid 填充缺少 color")
        return {
            "type": "solid",
            "color": _hex_color(fill["color"], "fill.color", fn),
            "alpha": _alpha(fill.get("alpha"), "fill.alpha", fn),
        }
    if kind == "scheme":
        _check_keys(fill, frozenset({"type", "value", "alpha"}), "fill", fn)
        return {
            "type": "scheme",
            "value": _scheme_color(fill.get("value"), fn),
            "alpha": _alpha(fill.get("alpha"), "fill.alpha", fn),
        }
    if kind == "none":
        _check_keys(fill, frozenset({"type"}), "fill", fn)
        return {"type": "none"}
    if kind == "gradient":
        _check_keys(fill, frozenset({"type", "angle", "stops"}), "fill", fn)
        return _parse_gradient(fill, fn)
    _fail(fn, f"fill.type 无效：{fill.get('type')}（支持 solid / gradient / none / scheme）")


def _parse_line(spec: Any, label: str, fn: str) -> Dict[str, Any]:
    """线条/边框：只改给出的键（color+alpha / width_pt / dash），或 none=true。"""
    if isinstance(spec, str):
        spec = {"color": spec}
    if not isinstance(spec, dict):
        _fail(fn, f"{label} 格式无效，须为对象")
    if "none" in spec:
        if not isinstance(spec["none"], bool):
            _fail(fn, f"{label}.none 须为布尔值，收到 {spec['none']!r}")
        if spec["none"]:
            return {"none": True}
        spec = {key: value for key, value in spec.items() if key != "none"}
    _check_keys(spec, frozenset({"color", "alpha", "width_pt", "dash"}), label, fn)
    parsed: Dict[str, Any] = {}
    color = spec.get("color")
    if color is not None:
        parsed["color"] = _hex_color(color, f"{label}.color", fn)
        if spec.get("alpha") is not None:
            parsed["alpha"] = _number(spec["alpha"], f"{label}.alpha", 0.0, 1.0, fn)
    elif spec.get("alpha") is not None:
        _fail(fn, f"{label}.alpha 需与 color 一起给出")
    if spec.get("width_pt") is not None:
        parsed["width_pt"] = _number(spec["width_pt"], f"{label}.width_pt", 0.0, MAX_LINE_PT, fn)
    dash = spec.get("dash")
    if dash is not None:
        name = _DASH_LOOKUP.get(str(dash).strip().lower())
        if name is None:
            _fail(fn, f"{label}.dash 虚线样式无效：{dash}（支持 {'/'.join(_DASH_STYLES)}）")
        parsed["dash"] = name
    if not parsed:
        _fail(fn, f"{label} 需至少包含 color / width_pt / dash 之一，或 none=true")
    return parsed


def _parse_shadow(shadow: Any, fn: str) -> Dict[str, Any]:
    if not isinstance(shadow, dict):
        _fail(fn, "shadow 格式无效，须为对象，如 on=false")
    if "on" not in shadow:
        _fail(fn, "shadow 缺少 on 布尔值")
    on = shadow["on"]
    if not isinstance(on, bool):
        _fail(fn, f"shadow.on 须为布尔值，收到 {on!r}")
    if not on:
        _check_keys(shadow, frozenset({"on"}), "shadow", fn)
        return {"on": False}
    _check_keys(shadow, frozenset({"on", "color", "alpha", "blur_pt", "distance_pt", "direction_deg"}), "shadow", fn)

    def option(key: str, default: Any) -> Any:
        return shadow[key] if shadow.get(key) is not None else default

    return {
        "on": True,
        "color": _hex_color(option("color", "000000"), "shadow.color", fn),
        "alpha": _number(option("alpha", 0.4), "shadow.alpha", 0.0, 1.0, fn),
        "blur_pt": _number(option("blur_pt", 4.0), "shadow.blur_pt", 0.0, MAX_LINE_PT, fn),
        "distance_pt": _number(option("distance_pt", 2.0), "shadow.distance_pt", 0.0, MAX_LINE_PT, fn),
        "direction_deg": _number(option("direction_deg", 90.0), "shadow.direction_deg", 0.0, 360.0, fn),
    }


# ---------- OOXML 写入 ----------

def _pct(value: float) -> str:
    return str(int(round(value * PERCENT_UNIT)))


def _angle(value: float) -> int:
    return int(round(value * ANGLE_UNIT)) % FULL_TURN


def _color_element(scheme: bool, value: str, alpha: Optional[float]) -> Any:
    clr = OxmlElement("a:schemeClr" if scheme else "a:srgbClr")
    clr.set("val", value)
    if alpha is not None:
        child = OxmlElement("a:alpha")
        child.set("val", _pct(alpha))
        clr.append(child)
    return clr


def _write_fill(spPr, spec: Dict[str, Any]) -> None:
    kind = spec["type"]
    if kind == "none":
        new_fill = OxmlElement("a:noFill")
    elif kind == "gradient":
        new_fill = OxmlElement("a:gradFill")
        new_fill.set("rotWithShape", "1")
        gsLst = OxmlElement("a:gsLst")
        for stop in spec["stops"]:
            gs = OxmlElement("a:gs")
            gs.set("pos", _pct(stop["position"]))
            gs.append(_color_element(False, stop["color"], stop["alpha"]))
            gsLst.append(gs)
        new_fill.append(gsLst)
        lin = OxmlElement("a:lin")
        lin.set("ang", str(_angle(spec["angle"])))
        lin.set("scaled", "1")
        new_fill.append(lin)
    else:
        new_fill = OxmlElement("a:solidFill")
        new_fill.append(_color_element(kind == "scheme", spec.get("value", spec.get("color")), spec.get("alpha")))
    for tag in _FILL_TAGS:
        spPr.remove_all(tag)
    spPr.insert_element_before(new_fill, *_AFTER_FILL)


def _replace_line_fill(ln, new_fill) -> None:
    for tag in _LINE_FILL_TAGS:
        ln.remove_all(tag)
    ln.insert(0, new_fill)      # a:ln 的填充永远是第一个子元素


def _write_line(spPr, spec: Dict[str, Any]) -> None:
    ln = spPr.get_or_add_ln()   # ZeroOrOne 会把它放在填充之后、effectLst 之前
    if spec.get("none"):
        _replace_line_fill(ln, OxmlElement("a:noFill"))
        return
    if "color" in spec:
        fill = OxmlElement("a:solidFill")
        fill.append(_color_element(False, spec["color"], spec.get("alpha")))
        _replace_line_fill(ln, fill)
    if "width_pt" in spec:
        ln.set("w", str(int(round(spec["width_pt"] * EMU_PER_PT))))
    if "dash" in spec:
        ln.remove_all("a:custDash")
        ln.get_or_add_prstDash().set("val", spec["dash"])


def _write_shadow(spPr, spec: Dict[str, Any]) -> None:
    # effectLst 与 effectDag 互斥；空 effectLst 即「不继承主题阴影」
    for tag in ("a:effectLst", "a:effectDag"):
        spPr.remove_all(tag)
    effectLst = OxmlElement("a:effectLst")
    if spec["on"]:
        shdw = OxmlElement("a:outerShdw")
        shdw.set("blurRad", str(int(round(spec["blur_pt"] * EMU_PER_PT))))
        shdw.set("dist", str(int(round(spec["distance_pt"] * EMU_PER_PT))))
        shdw.set("dir", str(_angle(spec["direction_deg"])))
        shdw.set("algn", "tl")
        shdw.set("rotWithShape", "0")
        shdw.append(_color_element(False, spec["color"], spec["alpha"]))
        effectLst.append(shdw)
    spPr.insert_element_before(effectLst, *_AFTER_EFFECT)


def _geometry_prst(spPr) -> Optional[str]:
    prstGeom = spPr.prstGeom
    return None if prstGeom is None else prstGeom.get("prst")


def _check_rect_like(spPr, fn: str) -> None:
    if spPr.custGeom is not None or _geometry_prst(spPr) not in (None,) + _RECT_PRSTS:
        _fail(fn, "只有矩形类形状可设圆角")


def _ensure_prst_geom(spPr):
    prstGeom = spPr.prstGeom
    if prstGeom is None:
        prstGeom = OxmlElement("a:prstGeom")
        spPr.insert_element_before(prstGeom, *(_FILL_TAGS + _AFTER_FILL))
    return prstGeom


def _set_adj(prstGeom, fraction: float) -> None:
    """rect ↔ roundRect 切换；roundRect 唯一的可调项就是圆角 adj。"""
    prstGeom.set("prst", "roundRect" if fraction > 0 else "rect")
    avLst = prstGeom.avLst
    if avLst is None:
        avLst = OxmlElement("a:avLst")
        prstGeom.append(avLst)
    for gd in list(avLst):
        avLst.remove(gd)
    if fraction > 0:
        gd = OxmlElement("a:gd")
        gd.set("name", "adj")
        gd.set("fmla", "val %d" % round(fraction * PERCENT_UNIT))
        avLst.append(gd)


def _write_corner_radius(spPr, fraction: float) -> None:
    if spPr.prstGeom is None and fraction <= 0:
        return   # 没有几何元素的形状默认就是矩形
    _set_adj(_ensure_prst_geom(spPr), fraction)


def _write_rect(spPr) -> None:
    """强制回到干净的 rect（丢弃 custGeom）；图片没有几何元素就不会显示，所以不能只删不补。"""
    custGeom = spPr.custGeom
    if custGeom is not None:
        spPr.remove(custGeom)
    _set_adj(_ensure_prst_geom(spPr), 0.0)


def _base_placeholder(shape: Any) -> Any:
    try:
        return shape._base_placeholder
    except Exception:   # 母版/备注母版缺失时 python-pptx 抛各种异常，这里只需「找不到」
        return None


def _xfrm_chain(shape: Any) -> Iterator[Any]:
    """自身 xfrm；占位符没有时向上找到版式/母版占位符的 xfrm 为止。"""
    xfrm = shape._element.xfrm
    base = shape
    for _ in range(4):
        if xfrm is not None:
            yield xfrm
            return
        base = _base_placeholder(base)
        if base is None:
            return
        xfrm = base._element.xfrm


def _effective_transform(shape: Any) -> Tuple[float, bool, bool]:
    for xfrm in _xfrm_chain(shape):
        rot = xfrm.get("rot")
        return (
            (int(rot) % FULL_TURN) / ANGLE_UNIT if rot else 0.0,
            xfrm.get("flipH") in ("1", "true"),
            xfrm.get("flipV") in ("1", "true"),
        )
    return 0.0, False, False


def _own_geometry(el) -> List[Optional[int]]:
    xfrm = el.xfrm
    if xfrm is None:
        return [None, None, None, None]
    values: List[Optional[int]] = []
    for parent, name in ((xfrm.off, "x"), (xfrm.off, "y"), (xfrm.ext, "cx"), (xfrm.ext, "cy")):
        text = parent.get(name) if parent is not None else None
        try:
            values.append(int(text) if text is not None else None)
        except ValueError:
            values.append(None)
    return values


def _effective_geometry(shape: Any) -> List[Optional[int]]:
    values = _own_geometry(shape._element)
    base = shape
    for _ in range(4):
        if None not in values:
            break
        base = _base_placeholder(base)
        if base is None:
            break
        inherited = _own_geometry(base._element)
        values = [mine if mine is not None else parent for mine, parent in zip(values, inherited)]
    return values


def _set_rot(xfrm, rotation: float) -> None:
    if rotation % 360 == 0:
        xfrm.attrib.pop("rot", None)
    else:
        xfrm.set("rot", str(_angle(rotation)))


def _set_flip(xfrm, attr: str, flag: bool) -> None:
    if flag:
        xfrm.set(attr, "1")
    else:
        xfrm.attrib.pop(attr, None)


def _complete_xfrm(shape, xfrm) -> None:
    """补齐残缺的自身 xfrm：python-pptx 的 `shape.rotation = x` 会给继承几何的占位符写出只有 rot 的空 xfrm。"""
    if xfrm.off is not None and xfrm.ext is not None:
        return
    left, top, width, height = _effective_geometry(shape)
    if xfrm.off is None:
        off = OxmlElement("a:off")
        off.set("x", str(left or 0))
        off.set("y", str(top or 0))
        xfrm.insert(0, off)
    if xfrm.ext is None:
        ext = OxmlElement("a:ext")
        ext.set("cx", str(width or 0))
        ext.set("cy", str(height or 0))
        xfrm.append(ext)


def _write_transform(shape, plan: Dict[str, Any], flip_h: Optional[bool], flip_v: Optional[bool], fn: str) -> None:
    # 有效值必须在创建 xfrm 之前读取：占位符一旦有了自己的 xfrm，python-pptx 的 left/top 就不再沿版式解析
    rot, cur_h, cur_v = _effective_transform(shape)
    target = (
        plan["rotation"] % 360.0 if "rotation" in plan else rot,   # 360° 与 0° 等价，先归一化再比较
        cur_h if flip_h is None else flip_h,
        cur_v if flip_v is None else flip_v,
    )
    spPr = shape._element.spPr
    xfrm = shape._element.xfrm
    if xfrm is not None:
        _complete_xfrm(shape, xfrm)
        if "rotation" in plan:
            _set_rot(xfrm, target[0])
        if flip_h is not None:
            _set_flip(xfrm, "flipH", target[1])
        if flip_v is not None:
            _set_flip(xfrm, "flipV", target[2])
        return
    if target == (rot, cur_h, cur_v):
        return   # 有效值已是目标，不值得为它物化 xfrm（物化后占位符不再跟随版式）
    left, top, width, height = _effective_geometry(shape)
    if None in (left, top, width, height):
        _fail(fn, "无法确定形状的有效位置，不能设置旋转/翻转")
    xfrm = OxmlElement("a:xfrm")
    off = OxmlElement("a:off")
    off.set("x", str(left))
    off.set("y", str(top))
    ext = OxmlElement("a:ext")
    ext.set("cx", str(width))
    ext.set("cy", str(height))
    xfrm.append(off)
    xfrm.append(ext)
    # 继承来的旋转/翻转一并固化，形状外观不变
    _set_rot(xfrm, target[0])
    _set_flip(xfrm, "flipH", target[1])
    _set_flip(xfrm, "flipV", target[2])
    spPr.insert(0, xfrm)   # xfrm 永远是 spPr 的第一个子元素


# ---------- OOXML 读取 ----------

def _local(el) -> str:
    return etree.QName(el).localname


def _first_child(el, names) -> Optional[Any]:
    for child in el:
        if isinstance(child.tag, str) and _local(child) in names:
            return child
    return None


def _int_attr(el, name: str) -> Optional[int]:
    text = el.get(name) if el is not None else None
    try:
        return int(text) if text is not None else None
    except ValueError:
        return None


def _pct_value(text: Optional[str]) -> Optional[float]:
    if not text:
        return None
    try:
        return float(text.rstrip("%")) / (100.0 if "%" in text else PERCENT_UNIT)
    except ValueError:
        return None


def _read_color(clr) -> Tuple[str, Optional[str], Optional[float]]:
    """(kind, value, alpha)：srgbClr → rgb；schemeClr → scheme（不解析成色值）。"""
    name = _local(clr)
    kind = "scheme" if name == "schemeClr" else "rgb"
    if name == "schemeClr":
        value = clr.get("val")
    elif name == "srgbClr":
        value = str(clr.get("val") or "").upper() or None
    elif name == "sysClr":
        value = clr.get("lastClr")   # 系统色只认最后解析出的 RGB，不认 windowText 这类名字
    else:
        value = None
    alpha = _first_child(clr, {"alpha"})
    return kind, value, _pct_value(alpha.get("val") if alpha is not None else None)


def _read_fill(spPr) -> Optional[Dict[str, Any]]:
    fill = _first_child(spPr, _FILL_LOCALS)
    if fill is None:
        return None
    name = _local(fill)
    if name == "noFill":
        return {"type": "none"}
    if name == "solidFill":
        info: Dict[str, Any] = {"type": "solid"}
        clr = _first_child(fill, _COLOR_TAGS)
        if clr is not None:
            kind, value, alpha = _read_color(clr)
            if kind == "scheme":
                info["type"], info["value"] = "scheme", value
            else:
                info["color"] = value
            if alpha is not None:
                info["alpha"] = alpha
        return info
    if name == "gradFill":
        info = {"type": "gradient", "angle": None, "stops": []}
        lin = _first_child(fill, {"lin"})
        if lin is not None:
            info["angle"] = (_int_attr(lin, "ang") or 0) / ANGLE_UNIT
        gsLst = _first_child(fill, {"gsLst"})
        for gs in gsLst if gsLst is not None else []:
            if _local(gs) != "gs":
                continue
            clr = _first_child(gs, _COLOR_TAGS)
            kind, value, alpha = _read_color(clr) if clr is not None else ("rgb", None, None)
            stop: Dict[str, Any] = {"position": _pct_value(gs.get("pos")) or 0.0}
            stop["scheme" if kind == "scheme" else "color"] = value
            if alpha is not None:
                stop["alpha"] = alpha
            info["stops"].append(stop)
        return info
    return {"type": {"blipFill": "picture", "pattFill": "pattern", "grpFill": "group"}[name]}


def _read_line(ln) -> Optional[Dict[str, Any]]:
    if ln is None:
        return None
    fill = _first_child(ln, _LINE_FILL_LOCALS)
    if fill is not None and _local(fill) == "noFill":
        return {"none": True}
    info: Dict[str, Any] = {}
    clr = _first_child(fill, _COLOR_TAGS) if fill is not None else None
    if clr is not None:
        kind, value, alpha = _read_color(clr)
        info["scheme" if kind == "scheme" else "color"] = value
        if alpha is not None:
            info["alpha"] = alpha
    width = _int_attr(ln, "w")
    if width is not None:
        info["width_pt"] = round(width / EMU_PER_PT, 4)
    dash = _first_child(ln, {"prstDash"})
    if dash is not None and dash.get("val"):
        info["dash"] = dash.get("val")
    return info


def _has_outer_shadow(spPr) -> bool:
    effectLst = spPr.effectLst
    return effectLst is not None and _first_child(effectLst, {"outerShdw"}) is not None


def _effect_signature(spPr) -> Optional[bytes]:
    effectLst = spPr.effectLst
    return None if effectLst is None else etree.tostring(effectLst)


def _read_corner_radius(spPr) -> Optional[float]:
    prstGeom = spPr.prstGeom
    if prstGeom is None:
        return None
    prst = prstGeom.get("prst")
    if prst == "rect":
        return 0.0
    if prst != "roundRect":
        return None
    avLst = prstGeom.avLst
    for gd in avLst if avLst is not None else []:
        fmla = (gd.get("fmla") or "").split()
        if gd.get("name") == "adj" and len(fmla) == 2 and fmla[0] == "val":
            try:
                return int(fmla[1]) / PERCENT_UNIT
            except ValueError:
                break
    return ROUND_RECT_DEFAULT_ADJ / PERCENT_UNIT


# ---------- 形状识别 ----------

def _shape_element(shape: Any, fn: str) -> Any:
    el = getattr(shape, "_element", None)
    if not isinstance(shape, BaseShape) or el is None:
        _fail(fn, "目标不是形状对象")
    return el


def _shape_kind(shape: Any, fn: str) -> str:
    tag = _local(_shape_element(shape, fn))
    if tag == "grpSp":
        _fail(fn, "不支持组合，请对组内形状逐个设置")
    if tag == "graphicFrame":
        _fail(fn, "不支持表格、图表等图形框对象")
    if tag in ("sp", "pic", "cxnSp"):
        return {"sp": "shape", "pic": "picture", "cxnSp": "connector"}[tag]
    _fail(fn, f"不支持的对象类型：{tag}")


def _shape_type_name(el) -> str:
    tag = _local(el)
    if tag == "sp":
        if el.ph is not None:
            return "placeholder"
        if el.has_custom_geometry:
            return "freeform"
        if el.is_textbox:
            return "textbox"
        return "autoshape" if el.prstGeom is not None else "shape"
    if tag == "pic":
        return "movie" if el.xpath("./p:nvPicPr/p:nvPr/a:videoFile") else "picture"
    if tag == "cxnSp":
        return "connector"
    if tag == "grpSp":
        return "group"
    if tag == "graphicFrame":
        if el.xpath("./a:graphic/a:graphicData/a:tbl"):
            return "table"
        if el.xpath("./a:graphic/a:graphicData/c:chart"):
            return "chart"
        return "graphic_frame"
    return tag


# ---------- 公开 API ----------

def get_shape_style(shape) -> Dict[str, Any]:
    """读取形状当前生效的样式，供 before/after 对比。

    返回 {"fill", "line", "shadow", "rotation", "flip_h", "flip_v", "corner_radius", "shape_type"}：
    - fill/line/corner_radius 为形状自身显式写着的值，没写（继承主题/版式）时为 None；
    - shadow 为 True 仅表示形状自身定义了 outerShdw，继承自主题的阴影不算；
    - rotation/flip 为生效值（占位符沿版式 → 母版继承）；角度均为顺时针度数。
    """
    fn = "get_shape_style"
    el = _shape_element(shape, fn)
    style: Dict[str, Any] = {
        "fill": None, "line": None, "shadow": False, "rotation": 0.0, "flip_h": False,
        "flip_v": False, "corner_radius": None, "shape_type": _shape_type_name(el),
    }
    if _local(el) in ("sp", "pic", "cxnSp"):
        spPr = el.spPr
        if spPr is not None:
            style["fill"] = _read_fill(spPr)
            style["line"] = _read_line(spPr.ln)
            style["shadow"] = _has_outer_shadow(spPr)
            style["corner_radius"] = _read_corner_radius(spPr)
        style["rotation"], style["flip_h"], style["flip_v"] = _effective_transform(shape)
    return style


def _summarize(changed: List[str], given: List[str]) -> str:
    if not changed:
        return "样式已是目标值，未发生变化"
    text = "已更新" + "、".join(_STYLE_LABELS[name] for name in changed)
    unchanged = [name for name in given if name not in changed]
    if unchanged:
        text += "；" + "、".join(_STYLE_LABELS[name] for name in unchanged) + "无变化"
    return text


def set_shape_style(
    shape,
    *,
    fill: Optional[Any] = None,
    line: Optional[Any] = None,
    shadow: Optional[Any] = None,
    corner_radius: Optional[float] = None,
    rotation: Optional[float] = None,
    flip_h: Optional[bool] = None,
    flip_v: Optional[bool] = None,
) -> Dict[str, Any]:
    """设置形状样式；参数为 None 表示该项不动，至少给一项。

    fill   {"type":"solid","color":"RRGGBB"[,"alpha":0..1]}（纯色可直接传 "RRGGBB"）/
           {"type":"gradient","angle":0..360[默认 90],"stops":[{"color","position":0..1[,"alpha"]}×2..6]} /
           {"type":"none"} / {"type":"scheme","value":"accent1"[,"alpha"]}；图片、连接符不支持填充
    line   {"color":"RRGGBB"[,"alpha"][,"width_pt":0..100][,"dash":…]}——只改给出的键，箭头等保留；或 {"none": true}
    shadow {"on": false}（空 effectLst，关掉继承阴影）或
           {"on": true[,"color"[默认 000000],"alpha"[0.4],"blur_pt"[4],"distance_pt"[2],"direction_deg"[90]}
    corner_radius  0..0.5（短边占比），仅 rect/roundRect；0 还原为直角
    rotation  0..360 度顺时针；flip_h / flip_v 布尔
    角度约定与 OOXML 一致：渐变 90 = 上→下，阴影 90 = 向下偏移。

    返回 {"before", "after", "changed": [实际变化的参数名], "summary": 中文一句话}。
    组合、表格/图表对象抛 ValueError；参数全部校验通过后才开始改 XML。
    """
    fn = "set_shape_style"
    kind = _shape_kind(shape, fn)
    spPr = shape._element.spPr
    if spPr is None:
        _fail(fn, "形状缺少 spPr，无法设置样式")
    given = [
        name for name, value in (
            ("fill", fill), ("line", line), ("shadow", shadow), ("corner_radius", corner_radius),
            ("rotation", rotation), ("flip_h", flip_h), ("flip_v", flip_v),
        ) if value is not None
    ]
    if not given:
        _fail(fn, "至少提供一个样式参数（fill / line / shadow / corner_radius / rotation / flip_h / flip_v）")

    plan: Dict[str, Any] = {}
    if fill is not None:
        if kind == "picture":
            _fail(fn, "图片不支持填充（可用 line 加边框、corner_radius 改圆角）")
        if kind == "connector":
            _fail(fn, "连接符不支持填充")
        plan["fill"] = _parse_fill(fill, fn)
    if line is not None:
        plan["line"] = _parse_line(line, "line", fn)
    if shadow is not None:
        plan["shadow"] = _parse_shadow(shadow, fn)
    if corner_radius is not None:
        _check_rect_like(spPr, fn)
        plan["corner_radius"] = _number(corner_radius, "corner_radius", 0.0, 0.5, fn)
    if rotation is not None:
        plan["rotation"] = _number(rotation, "rotation", 0.0, 360.0, fn)
    for name, flag in (("flip_h", flip_h), ("flip_v", flip_v)):
        if flag is not None and not isinstance(flag, bool):
            _fail(fn, f"{name} 须为布尔值，收到 {flag!r}")

    before = get_shape_style(shape)
    before_effect = _effect_signature(spPr)
    if "fill" in plan:
        _write_fill(spPr, plan["fill"])
    if "line" in plan:
        _write_line(spPr, plan["line"])
    if "shadow" in plan:
        _write_shadow(spPr, plan["shadow"])
    if "corner_radius" in plan:
        _write_corner_radius(spPr, plan["corner_radius"])
    if "rotation" in plan or flip_h is not None or flip_v is not None:
        _write_transform(shape, plan, flip_h, flip_v, fn)
    after = get_shape_style(shape)
    after_effect = _effect_signature(spPr)

    def _is_changed(name: str) -> bool:
        if name == "shadow":
            return before_effect != after_effect   # 空 effectLst 也要算变化：它切断了主题阴影继承
        return before.get(name) != after.get(name)

    changed = [name for name in given if _is_changed(name)]
    return {"before": before, "after": after, "changed": changed, "summary": _summarize(changed, given)}
