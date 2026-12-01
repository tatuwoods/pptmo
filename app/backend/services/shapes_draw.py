"""v0.7：形状绘制引擎——插入预设形状 / 线条，组合与取消组合。

纯函数，直接操作 python-pptx 对象；只管几何与 OOXML 结构，不套样式（填充、字体等
由调用方在插入后另行处理），不读写文件、不渲染。校验失败一律抛 ValueError，
消息以函数名开头、中文一句话。

OOXML 约定：
- p:grpSp 子元素顺序：nvGrpSpPr(cNvPr / cNvGrpSpPr / nvPr) → grpSpPr/a:xfrm(off, ext, chOff, chExt) → 成员；
- 组合时 chOff = off、chExt = ext，成员坐标原样不动；取消组合时若组合被缩放过，
  按比例改写子元素外框（字号、线宽不动）；
- cNvPr id 在每页内唯一（含嵌套组合），新 id 取当前最大值 +1；
- p:spTree 内的 p:extLst 始终保持在最后。
"""
from __future__ import annotations

import math
from typing import Any, Dict, Iterator, List, NoReturn, Optional, Sequence, Tuple

from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml.ns import qn
from pptx.oxml.shapes.groupshape import CT_GroupShape
from pptx.oxml.xmlchemy import OxmlElement
from pptx.shapes.base import BaseShape
from pptx.shapes.group import GroupShape
from pptx.shapes.shapetree import BaseShapeFactory
from pptx.util import Emu

# (英文名, 中文别名, prst)；SHAPE_KINDS 的键 = 英文名 + 全部中文别名
_KINDS: Tuple[Tuple[str, Tuple[str, ...], str], ...] = (
    ("rectangle", ("矩形",), "rect"),
    ("rounded_rectangle", ("圆角矩形",), "roundRect"),
    ("ellipse", ("椭圆", "圆形"), "ellipse"),
    ("triangle", ("三角形",), "triangle"),
    ("right_arrow", ("箭头", "右箭头"), "rightArrow"),
    ("chevron", ("箭臂",), "chevron"),
    ("pentagon", ("五边形",), "homePlate"),
    ("hexagon", ("六边形",), "hexagon"),
    ("diamond", ("菱形",), "diamond"),
    ("star", ("星形", "五角星"), "star5"),
    ("callout", ("标注气泡",), "wedgeRoundRectCallout"),
    ("plus", ("加号",), "mathPlus"),
)
SHAPE_KINDS: Dict[str, str] = {
    alias: prst for _en, _zh, prst in _KINDS for alias in (_en, *_zh)
}
# prst → 主中文名（默认形状名的前缀）
_ZH_NAME: Dict[str, str] = {prst: zh[0] for _en, zh, prst in _KINDS}
_KIND_MENU: str = "、".join("/".join((en, *zh)) for en, zh, _prst in _KINDS)

# 友好名 → a:prstDash/@val。dashDotDot 不是 ST_PresetLineDashVal 的合法取值，
# 「点划线-点」在 OOXML 里写作 lgDashDotDot；sysDot 等值 python-pptx 枚举里没有，只能直接写 XML。
_DASH_STYLES: Dict[str, str] = {
    "solid": "solid", "dash": "dash", "dot": "dot", "dashDot": "dashDot",
    "dashDotDot": "lgDashDotDot", "lgDash": "lgDash",
    "sysDash": "sysDash", "sysDot": "sysDot",
}
_DASH_LOOKUP: Dict[str, str] = {key.lower(): val for key, val in _DASH_STYLES.items()}
_DASH_MENU: str = "/".join(_DASH_STYLES)
_ARROW_HEADS: Tuple[str, ...] = ("none", "triangle", "stealth", "arrow")
_ARROW_LOOKUP: Dict[str, str] = {key: key for key in _ARROW_HEADS}
_ARROW_MENU: str = "/".join(_ARROW_HEADS)

_PT_EMU = 12700                       # 1 磅 = 12700 EMU
_DEFAULT_LINE_COLOR = "595959"
_FRAC_KEYS = ("x", "y", "w", "h")
_HEX_DIGITS = frozenset("0123456789abcdefABCDEF")


# ---------- 参数校验 ----------

def _fail(fn: str, message: str) -> NoReturn:
    raise ValueError(f"{fn}: {message}")


def _int(value: Any, fn: str, label: str) -> int:
    """整数 EMU：接受 int（含 Length）和整数值的 float，bool 不算。"""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        _fail(fn, f"{label} 需为整数 EMU（收到 {value!r}）")
    if isinstance(value, float):
        if not value.is_integer():
            _fail(fn, f"{label} 需为整数 EMU（收到 {value!r}）")
        value = int(value)
    return int(value)


def _number(value: Any, fn: str, label: str, low: float, high: float) -> float:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        _fail(fn, f"{label} 需为数字（收到 {value!r}）")
    if not math.isfinite(value) or not low <= value <= high:
        _fail(fn, f"{label} 需在 {low:g}~{high:g} 之间（收到 {value!r}）")
    return float(value)


def _lookup(
    value: Any, lookup: Dict[str, str], menu: str, fn: str, label: str, default: Optional[str]
) -> Optional[str]:
    """按不分大小写的友好名查表；None 取 default。"""
    if value is None:
        return default
    hit = lookup.get(str(value).strip().lower()) if isinstance(value, str) else None
    if hit is None:
        _fail(fn, f"{label} 无效：{value!r}（可用：{menu}）")
    return hit


def _hex_color(color: Any, fn: str) -> str:
    if color is None or (isinstance(color, str) and not color.strip()):
        return _DEFAULT_LINE_COLOR
    if not isinstance(color, str):
        _fail(fn, f"color 格式无效：{color!r}（需为 RRGGBB 十六进制，可带 #）")
    digits = color.strip().removeprefix("#")
    if len(digits) != 6 or not set(digits) <= _HEX_DIGITS:
        _fail(fn, f"color 格式无效：{color!r}（需为 RRGGBB 十六进制，可带 #）")
    return digits.upper()


def _given_name(name: Any, fn: str) -> Optional[str]:
    if name is None:
        return None
    if not isinstance(name, str) or not name.strip():
        _fail(fn, "name 需为非空字符串")
    return name.strip()


# ---------- spTree 小工具 ----------

def _cNvPrs(spTree: Any) -> Iterator[Any]:
    # iter 会下钻到嵌套组合里的 cNvPr
    return spTree.iter(qn("p:cNvPr"))


def _next_id(spTree: Any) -> int:
    ids = [int(el.get("id")) for el in _cNvPrs(spTree) if (el.get("id") or "").isdigit()]
    return max(ids, default=1) + 1


def _unique_name(spTree: Any, prefix: str, start: int) -> str:
    used = {el.get("name") for el in _cNvPrs(spTree)}
    n = start
    while f"{prefix} {n}" in used:
        n += 1
    return f"{prefix} {n}"


def _count(spTree: Any, tag: str) -> int:
    return sum(1 for _ in spTree.iter(qn(tag)))


def _root_tree(spTree: Any) -> Any:
    """传入的是组合时向上找到所在页的 p:spTree：id 与名字的唯一性按整页算。"""
    while spTree is not None and spTree.tag == qn("p:grpSp"):
        spTree = spTree.getparent()
    return spTree


def _slide_size(slide: Any) -> Tuple[int, int]:
    # 0.6.23 里 slide.part.package 只是 OpcPackage，页面尺寸要经主文档部件的 presentation 代理取
    part = getattr(slide.part.package, "main_document_part", None)
    presentation = getattr(part, "presentation", None)
    width = getattr(presentation, "slide_width", None)
    height = getattr(presentation, "slide_height", None)
    if width is None or height is None:
        _fail("add_shape", "无法取得幻灯片尺寸")
    return int(width), int(height)


def _bare(tag: str, **attrs: str) -> Any:
    el = OxmlElement(tag)
    for key, value in attrs.items():
        el.set(key, value)
    return el


# ---------- 公共 API ----------

def iter_shapes(slide: Any) -> Iterator[BaseShape]:
    """递归产出页面上的全部形状（含组合内、嵌套组合内的成员）。"""
    for shape in slide.shapes:
        yield shape
        if isinstance(shape, GroupShape):
            yield from iter_shapes(shape)


def find_shape(slide: Any, shape_id: int) -> BaseShape:
    """按 cNvPr id 找形状，会下钻到组合内。"""
    try:
        value = float(str(shape_id).strip())
    except (TypeError, ValueError):
        value = -1.0
    if isinstance(shape_id, bool) or value != int(value) or value < 1:
        _fail("find_shape", f"形状 id 无效：{shape_id!r}")
    wanted = int(value)
    for shape in iter_shapes(slide):
        if shape.shape_id == wanted:
            return shape
    _fail("find_shape", f"找不到形状 {wanted}")


def _resolve_kind(kind: Any) -> Tuple[Any, str]:
    """返回 (MSO_SHAPE 成员, prst)。英文名 / 中文别名不分大小写，也接受 prst 原名。"""
    raw = kind.strip() if isinstance(kind, str) else ""
    if raw:
        prst = SHAPE_KINDS.get(raw.lower().replace("-", "_").replace(" ", "_"))
        if prst is not None:
            return MSO_SHAPE.from_xml(prst), prst
        try:
            return MSO_SHAPE.from_xml(raw), raw
        except KeyError:
            pass
    shown = kind if isinstance(kind, str) else repr(kind)
    _fail("add_shape", f"未知形状类型 {shown}（可用：{_KIND_MENU}）")


def _frac_to_emu(slide: Any, frac: Any) -> Dict[str, int]:
    if not isinstance(frac, dict) or any(k not in frac for k in _FRAC_KEYS):
        _fail("add_shape", "bbox_frac 需为含 x/y/w/h 的对象（0~1 小数）")
    vals = {k: _number(frac[k], "add_shape", f"bbox_frac.{k}", 0, 1) for k in _FRAC_KEYS}
    if vals["w"] <= 0 or vals["h"] <= 0:
        _fail("add_shape", "bbox_frac 的 w/h 必须大于 0")
    if vals["x"] >= 1 or vals["y"] >= 1:
        _fail("add_shape", "bbox_frac 的 x/y 必须小于 1")
    width, height = _slide_size(slide)
    return {
        "x": round(vals["x"] * width), "y": round(vals["y"] * height),
        "w": round(vals["w"] * width), "h": round(vals["h"] * height),
    }


def _check_bbox(slide: Any, bbox: Any) -> Tuple[int, int, int, int]:
    if not isinstance(bbox, dict) or any(k not in bbox for k in _FRAC_KEYS):
        _fail("add_shape", "bbox_emu 需为含 x/y/w/h 的对象（整数 EMU）")
    x, y, w, h = (_int(bbox[k], "add_shape", f"bbox_emu.{k}") for k in _FRAC_KEYS)
    if w <= 0 or h <= 0:
        _fail("add_shape", f"bbox_emu 的 w/h 必须大于 0（收到 w={w}, h={h}）")
    width, height = _slide_size(slide)
    if not 0 <= x < width or not 0 <= y < height:
        _fail(
            "add_shape",
            f"位置需在幻灯片内（0 ≤ x < {width}，0 ≤ y < {height} EMU；收到 x={x}, y={y}）",
        )
    return x, y, w, h


def add_shape(
    slide: Any,
    *,
    kind: str,
    bbox_emu: Optional[Dict[str, Any]] = None,
    bbox_frac: Optional[Dict[str, Any]] = None,
    text: Optional[str] = None,
    name: Optional[str] = None,
) -> Tuple[Any, Dict[str, Any]]:
    """插入预设形状。bbox_emu / bbox_frac 二选一；不套样式，文字可选。"""
    mso, prst = _resolve_kind(kind)
    if (bbox_emu is None) == (bbox_frac is None):
        _fail("add_shape", "bbox_emu 与 bbox_frac 必须且只能提供一个")
    if bbox_frac is not None:
        bbox_emu = _frac_to_emu(slide, bbox_frac)
    x, y, w, h = _check_bbox(slide, bbox_emu)

    page_tree = _root_tree(slide.shapes._element)
    shape_name = _given_name(name, "add_shape") or _unique_name(
        page_tree, _ZH_NAME[prst], len(slide.shapes) + 1
    )
    shape = slide.shapes.add_shape(mso, Emu(x), Emu(y), Emu(w), Emu(h))
    shape.name = shape_name

    label = "" if text is None else (text if isinstance(text, str) else str(text))
    has_text = bool(label.strip())
    if has_text:
        tf = shape.text_frame
        tf.text = label
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE

    summary = f"已添加{_ZH_NAME[prst]}「{shape.name}」"
    if has_text:
        shown = label if len(label) <= 30 else label[:30] + "…"
        summary += f"，文字「{shown}」"
    info = {
        "shape_id": shape.shape_id,
        "name": shape.name,
        "bbox_emu": {"x": x, "y": y, "w": w, "h": h},
        "summary": summary,
    }
    return shape, info


def add_line(
    slide: Any,
    *,
    x1_emu: int,
    y1_emu: int,
    x2_emu: int,
    y2_emu: int,
    color: Optional[str] = None,
    width_pt: Optional[float] = None,
    dash: Optional[str] = None,
    head: Optional[str] = None,
    tail: Optional[str] = None,
) -> Tuple[Any, Dict[str, Any]]:
    """插入直线连接符。坐标可反向（python-pptx 自动写 flipH / flipV）；颜色、线宽、虚线、箭头可选。"""
    fn = "add_line"
    points = (
        _int(v, fn, lbl) for v, lbl in (
            (x1_emu, "x1_emu"), (y1_emu, "y1_emu"), (x2_emu, "x2_emu"), (y2_emu, "y2_emu"),
        )
    )
    x1, y1, x2, y2 = points
    if x1 == x2 and y1 == y2:
        _fail(fn, f"零长度线条无效（起点与终点重合：{x1}, {y1}）")
    hex6 = _hex_color(color, fn)
    width = 1.5 if width_pt is None else _number(width_pt, fn, "width_pt", 0, 100)
    dash_val = _lookup(dash, _DASH_LOOKUP, _DASH_MENU, fn, "dash", "solid")
    head_val = _lookup(head, _ARROW_LOOKUP, _ARROW_MENU, fn, "head", None)
    tail_val = _lookup(tail, _ARROW_LOOKUP, _ARROW_MENU, fn, "tail", None)

    page_tree = _root_tree(slide.shapes._element)
    line_name = _unique_name(page_tree, "线条", _count(page_tree, "p:cxnSp") + 1)
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT, Emu(x1), Emu(y1), Emu(x2), Emu(y2)
    )
    conn.name = line_name

    # a:ln 子元素顺序：fill → prstDash → join → headEnd → tailEnd → extLst
    ln = conn._element.spPr.get_or_add_ln()
    # 直接写属性：python-pptx 的 ln.w 赋成缺省值 0 时会把 w 删掉，发丝线就丢了
    ln.set("w", str(round(width * _PT_EMU)))
    solid_fill = _bare("a:solidFill")
    solid_fill.append(_bare("a:srgbClr", val=hex6))
    after_fill = ("a:prstDash", "a:custDash", "a:round", "a:bevel", "a:miter", "a:headEnd", "a:tailEnd", "a:extLst")
    ln.insert_element_before(solid_fill, *after_fill)
    after_dash = after_fill[2:]
    ln.insert_element_before(_bare("a:prstDash", val=dash_val), *after_dash)
    if head_val is not None:
        ln.insert_element_before(_bare("a:headEnd", type=head_val), "a:tailEnd", "a:extLst")
    if tail_val is not None:
        ln.insert_element_before(_bare("a:tailEnd", type=tail_val), "a:extLst")

    arrows = [zh for zh, val in (("起点", head_val), ("终点", tail_val)) if val not in (None, "none")]
    summary = f"已添加线条「{line_name}」"
    if arrows:
        summary += "，" + "/".join(arrows) + "箭头"
    return conn, {"shape_id": conn.shape_id, "name": line_name, "summary": summary}


def group_shapes(
    slide: Any, shapes: Sequence[BaseShape], *, name: Optional[str] = None
) -> Tuple[Any, Dict[str, Any]]:
    """把本页顶层形状组合为 p:grpSp；chOff = off、chExt = ext，成员坐标不动。"""
    fn = "group_objects"   # 智能体侧的操作名，错误消息前缀与它一致
    container = slide.shapes._element
    page_tree = _root_tree(container)
    try:
        members: List[BaseShape] = list(shapes)
    except TypeError:
        _fail(fn, "shapes 需为形状列表")
    bad = next((s for s in members if not isinstance(s, BaseShape)), None)
    if bad is not None:
        _fail(fn, f"shapes 需为 python-pptx 形状对象（收到 {type(bad).__name__}）")
    if len(members) < 2:
        _fail(fn, f"至少需要 2 个形状（收到 {len(members)} 个）")
    elements = [s._element for s in members]
    if len({id(el) for el in elements}) != len(elements):
        _fail(fn, "形状列表含重复项")
    if any(s.is_placeholder for s in members):
        _fail(fn, "占位符不能参与组合")
    stray = next((s for s in members if s._element.getparent() is not container), None)
    if stray is not None:
        _fail(fn, f"形状「{stray.name}」不是本页顶层形状（可能已在组合内或不属于本页）")

    left = min(int(s.left or 0) for s in members)
    top = min(int(s.top or 0) for s in members)
    right = max(int(s.left or 0) + int(s.width or 0) for s in members)
    bottom = max(int(s.top or 0) + int(s.height or 0) for s in members)
    width, height = right - left, bottom - top

    group_id = _next_id(page_tree)
    group_name = _given_name(name, fn) or _unique_name(
        page_tree, "组合", _count(page_tree, "p:grpSp") + 1
    )

    # new_grpSp 已给出 nvGrpSpPr(cNvPr/cNvGrpSpPr/nvPr) + grpSpPr/a:xfrm(off/ext/chOff/chExt)
    grp = CT_GroupShape.new_grpSp(group_id, "group")
    grp.nvGrpSpPr.cNvPr.name = group_name
    grp.x, grp.y, grp.cx, grp.cy = left, top, width, height
    grp.chOff.x, grp.chOff.y = left, top
    grp.chExt.cx, grp.chExt.cy = width, height

    elements[0].addprevious(grp)
    for el in elements:
        grp.append(el)

    group = next(s for s in slide.shapes if s._element is grp)
    info = {
        "group_id": group_id,
        "name": group_name,
        "members": [s.shape_id for s in members],
        "bbox_emu": {"x": left, "y": top, "w": width, "h": height},
        "summary": f"已将 {len(members)} 个形状组合为「{group_name}」",
    }
    return group, info


def _box(off: Any, ext: Any, fallback: Tuple[int, int, int, int]) -> Tuple[int, int, int, int]:
    """(x, y, cx, cy)；off / ext 任一缺失时对应位取 fallback。"""
    x, y, cx, cy = fallback
    if off is not None:
        x, y = int(off.x), int(off.y)
    if ext is not None:
        cx, cy = int(ext.cx), int(ext.cy)
    return x, y, cx, cy


def _scale(value: int, num: int, den: int) -> int:
    """value * num / den 四舍五入到整数；纯整数运算，避免大数相乘的浮点误差。"""
    q, r = divmod(value * num, den)
    return q + (1 if 2 * r >= den else 0)


def _rescale(child: Any, outer: Tuple[int, int, int, int], inner: Tuple[int, int, int, int]) -> None:
    """子元素外框从组合的子坐标空间换算到页面坐标。

    嵌套组合只改外层 off/ext，chOff/chExt 接手它原来的外框，于是其内部成员无需改动。
    没有 xfrm 的成员（继承位置）在这里按有效值物化出一个 a:xfrm。
    """
    ox, oy, ext_cx, ext_cy = outer
    ch_x, ch_y, ch_cx, ch_cy = inner
    x, y = int(child.x or 0), int(child.y or 0)
    w, h = int(child.cx or 0), int(child.cy or 0)
    child.x = ox + _scale(x - ch_x, ext_cx, ch_cx)
    child.y = oy + _scale(y - ch_y, ext_cy, ch_cy)
    child.cx = _scale(w, ext_cx, ch_cx)
    child.cy = _scale(h, ext_cy, ch_cy)
    if child.tag == qn("p:grpSp"):
        xf = child.get_or_add_xfrm()
        xf.get_or_add_chOff().x, xf.get_or_add_chOff().y = x, y
        xf.get_or_add_chExt().cx, xf.get_or_add_chExt().cy = w, h


def ungroup(group: GroupShape) -> Tuple[List[Any], Dict[str, Any]]:
    """取消组合：成员按原顺序回到组合原来的位置；被缩放过的组合按比例还原成员外框。"""
    fn = "ungroup"
    if not isinstance(group, GroupShape):
        _fail(fn, f"目标不是组合形状（收到 {type(group).__name__}，需传入 GroupShape）")
    grp = group._element
    children = list(grp.iter_shape_elms())
    group_name = group.name
    if not children:
        _fail(fn, f"组合「{group_name}」内没有形状，无需取消组合")

    xfrm = grp.grpSpPr.xfrm
    outer = _box(xfrm.off, xfrm.ext, (0, 0, 0, 0)) if xfrm is not None else (0, 0, 0, 0)
    inner = _box(xfrm.chOff, xfrm.chExt, outer) if xfrm is not None else outer
    scaled = inner != outer
    if scaled:
        rotated = xfrm.rot != 0 or bool(xfrm.flipH) or bool(xfrm.flipV)
        if rotated:
            _fail(fn, "旋转或翻转的缩放组合暂不支持取消组合")
        if inner[2] == 0 or inner[3] == 0:
            _fail(fn, "组合的子坐标范围为零，无法换算成员位置")

    parent = grp.getparent()
    for child in children:
        grp.addprevious(child)
        if scaled:
            _rescale(child, outer, inner)
    parent.remove(grp)

    # 按页面上的真实位置重新取代理：传入的 group 代理可能已因再次被组合而过期
    slide = getattr(getattr(group, "part", None), "slide", None)
    if slide is None:
        freed = [BaseShapeFactory(child, None) for child in children]
    else:
        by_element = {shape._element: shape for shape in iter_shapes(slide)}
        freed = [by_element[child] for child in children]
    summary = f"已取消组合「{group_name}」，释放 {len(children)} 个形状"
    if scaled:
        summary += "，成员外框已按比例还原"
    return freed, {
        "freed": [child.shape_id for child in children],
        "scaled": scaled,
        "summary": summary,
    }
