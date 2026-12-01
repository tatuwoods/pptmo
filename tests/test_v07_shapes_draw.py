"""v0.7：shapes_draw 引擎——插入预设形状 / 线条、组合与取消组合的落盘与校验。

断言都落在 XML 结构与「保存后重开」的结果上，不依赖内部实现。
"""
from __future__ import annotations

import io
import json
from typing import Any, Callable

import pytest
from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.shapes.autoshape import Shape
from pptx.shapes.connector import Connector
from pptx.shapes.graphfrm import GraphicFrame
from pptx.shapes.group import GroupShape
from pptx.shapes.picture import Picture
from pptx.util import Emu, Pt

from services import shapes_draw

Frame = tuple[int, int, int, int]

# PowerPoint 常见的 spTree 级扩展，用来验证 p:extLst 始终排在最后
_SPTREE_EXT = (
    '<p:extLst %s><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}">'
    '<p14:creationId xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" val="42"/>'
    "</p:ext></p:extLst>"
) % nsdecls("p")


def _blank(prs: Presentation | None = None) -> tuple[Presentation, Any]:
    if prs is None:
        prs = Presentation()
    return prs, prs.slides.add_slide(prs.slide_layouts[6])


def _save_and_reopen(prs: Presentation) -> Presentation:
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return Presentation(buf)


def _tiny_png() -> bytes:
    return bytes.fromhex(
        "89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
        "0000000d49444154789c626001000000ffff03000006000557bfabd40000000049454e44ae426082"
    )


def _local(el: Any) -> list[str]:
    return [etree.QName(child).localname for child in el if isinstance(child.tag, str)]


def _frame(shape: Any) -> Frame:
    return int(shape.left), int(shape.top), int(shape.width), int(shape.height)


def _rect(slide: Any, x: int, y: int, w: int = 1000000, h: int = 800000, **kwargs: Any):
    return shapes_draw.add_shape(slide, kind="矩形", bbox_emu={"x": x, "y": y, "w": w, "h": h}, **kwargs)


def _error(prefix: str, call: Callable, *args: Any, **kwargs: Any) -> str:
    """call 必须抛 ValueError 且消息以 prefix 开头；返回完整消息。"""
    with pytest.raises(ValueError) as excinfo:
        call(*args, **kwargs)
    message = str(excinfo.value)
    assert message.startswith(prefix), message
    return message


# ---------- SHAPE_KINDS / add_shape ----------

def test_shape_kind_aliases_map_to_preset_geometry():
    prs, slide = _blank()
    bbox = {"x": 100000, "y": 100000, "w": 500000, "h": 300000}
    expected = {
        "rectangle": "rect", "矩形": "rect",
        "rounded_rectangle": "roundRect", "圆角矩形": "roundRect",
        "ellipse": "ellipse", "椭圆": "ellipse", "圆形": "ellipse",
        "triangle": "triangle", "三角形": "triangle",
        "right_arrow": "rightArrow", "箭头": "rightArrow", "右箭头": "rightArrow",
        "chevron": "chevron", "箭臂": "chevron",
        "pentagon": "homePlate", "五边形": "homePlate",
        "hexagon": "hexagon", "六边形": "hexagon",
        "diamond": "diamond", "菱形": "diamond",
        "star": "star5", "星形": "star5", "五角星": "star5",
        "callout": "wedgeRoundRectCallout", "标注气泡": "wedgeRoundRectCallout",
        "plus": "mathPlus", "加号": "mathPlus",
    }
    assert shapes_draw.SHAPE_KINDS == expected
    # 不分大小写、连字符写法，以及 prst 原名也都认
    extra = {
        "ROUNDED_RECTANGLE": "roundRect", "Rounded-Rectangle": "roundRect", "Ellipse": "ellipse",
        "rect": "rect", "roundRect": "roundRect", "star5": "star5", "homePlate": "homePlate",
        "wedgeRoundRectCallout": "wedgeRoundRectCallout", "mathPlus": "mathPlus",
    }
    for kind, prst in {**expected, **extra}.items():
        shape, _ = shapes_draw.add_shape(slide, kind=kind, bbox_emu=bbox)
        assert shape._element.prstGeom.get("prst") == prst, kind
    reopened = _save_and_reopen(prs)
    assert [s._element.prstGeom.get("prst") for s in reopened.slides[0].shapes] == list({**expected, **extra}.values())


def test_add_shape_emu_text_default_name_roundtrip():
    prs, slide = _blank()
    bbox = {"x": 1000000, "y": 500000, "w": 2000000, "h": 1000000}
    shape, info = shapes_draw.add_shape(slide, kind="矩形", bbox_emu=bbox, text="你好\n第二行")

    assert set(info) == {"shape_id", "name", "bbox_emu", "summary"}
    assert info["shape_id"] == shape.shape_id and isinstance(info["shape_id"], int)
    assert info["name"] == "矩形 1" and info["bbox_emu"] == bbox
    assert info["summary"].startswith("已添加矩形「矩形 1」")
    json.dumps(info)

    reopened = _save_and_reopen(prs)
    found = shapes_draw.find_shape(reopened.slides[0], info["shape_id"])
    assert isinstance(found, Shape) and found.name == "矩形 1"
    assert _frame(found) == (1000000, 500000, 2000000, 1000000)
    assert found.text_frame.text == "你好\n第二行"
    assert found.text_frame.word_wrap is True
    assert found.text_frame.vertical_anchor == MSO_ANCHOR.MIDDLE


def test_add_shape_frac_uses_slide_size_and_keeps_custom_name():
    prs, slide = _blank()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    frac = {"x": 0.5, "y": 0.25, "w": 0.2, "h": 0.1}
    shape, info = shapes_draw.add_shape(slide, kind="callout", bbox_frac=frac, name=" 标注 A ")

    assert info["name"] == "标注 A"
    assert info["bbox_emu"] == {"x": 6096000, "y": 1714500, "w": 2438400, "h": 685800}
    reopened = _save_and_reopen(prs)
    found = shapes_draw.find_shape(reopened.slides[0], info["shape_id"])
    assert found.name == "标注 A" and found._element.prstGeom.get("prst") == "wedgeRoundRectCallout"
    assert _frame(found) == (6096000, 1714500, 2438400, 685800)


def test_add_shape_leaves_python_pptx_default_style_untouched():
    """本模块不套样式：spPr 里没有显式填充/线条，留着 python-pptx 的主题样式引用。"""
    prs, slide = _blank()
    shape, _ = shapes_draw.add_shape(slide, kind="rectangle", bbox_emu={"x": 1, "y": 1, "w": 10, "h": 10})
    sp = shape._element
    assert _local(sp.spPr) == ["xfrm", "prstGeom"]
    style = sp.find(qn("p:style"))
    refs = {etree.QName(child).localname: child.get("idx") for child in style}
    assert refs == {"lnRef": "1", "fillRef": "3", "effectRef": "2", "fontRef": "minor"}
    assert sp.txBody.bodyPr.get("anchor") == "ctr"


def test_add_shape_default_names_count_shapes_and_stay_unique():
    prs, slide = _blank()
    a, _ = _rect(slide, 100000, 100000)
    b, _ = _rect(slide, 300000, 100000)
    c, _ = _rect(slide, 500000, 100000)
    assert [a.name, b.name, c.name] == ["矩形 1", "矩形 2", "矩形 3"]
    c.name = "矩形 4"
    d, _ = _rect(slide, 700000, 100000)
    assert d.name == "矩形 5"                      # 「矩形 4」被占，顺延
    shapes_draw.group_shapes(slide, [a, b])
    b.name = "矩形 6"                              # 组合里的名字也要避让
    e, _ = _rect(slide, 900000, 100000)
    assert e.name == "矩形 7"

    prs.slides.add_slide(prs.slide_layouts[5])    # Title Only：自带 1 个占位符
    f, _ = shapes_draw.add_shape(
        prs.slides[-1], kind="加号", bbox_emu={"x": 1, "y": 1, "w": 10, "h": 10}
    )
    assert f.name == "加号 2"


def test_add_shape_rejects_invalid_input():
    prs, slide = _blank()
    ok = {"x": 1, "y": 1, "w": 10, "h": 10}
    add = shapes_draw.add_shape
    both = "add_shape: bbox_emu 与 bbox_frac 必须且只能提供一个"
    message = _error("add_shape: 未知形状类型 blob（可用：", add, slide, kind="blob", bbox_emu=ok)
    assert "rectangle/矩形" in message and "加号" in message
    _error("add_shape: 未知形状类型 None（可用：", add, slide, kind=None, bbox_emu=ok)
    _error(both, add, slide, kind="rect")
    _error(both, add, slide, kind="rect", bbox_emu=ok, bbox_frac=ok)
    _error("add_shape: bbox_emu 的 w/h 必须大于 0", add, slide, kind="rect", bbox_emu={**ok, "w": 0})
    _error("add_shape: 位置需在幻灯片内", add, slide, kind="rect", bbox_emu={**ok, "x": -1})
    _error("add_shape: 位置需在幻灯片内", add, slide, kind="rect", bbox_emu={**ok, "y": prs.slide_height})
    _error("add_shape: bbox_emu.x 需为整数 EMU", add, slide, kind="rect", bbox_emu={**ok, "x": 1.5})
    _error("add_shape: bbox_emu 需为含 x/y/w/h", add, slide, kind="rect", bbox_emu={"x": 1, "y": 1, "w": 10})
    _error("add_shape: bbox_frac.x 需在 0~1 之间", add, slide, kind="rect", bbox_frac={**ok, "x": 1.5})
    _error("add_shape: bbox_frac 的 w/h 必须大于 0", add, slide, kind="rect", bbox_frac={"x": 0, "y": 0, "w": 0, "h": 0.1})
    _error("add_shape: bbox_frac 的 x/y 必须小于 1", add, slide, kind="rect", bbox_frac={"x": 1, "y": 0, "w": 0.1, "h": 0.1})
    _error("add_shape: name 需为非空字符串", add, slide, kind="rect", bbox_emu=ok, name="   ")
    assert len(slide.shapes) == 0


# ---------- add_line ----------

def test_add_line_defaults_xml_order_and_roundtrip():
    prs, slide = _blank()
    line, info = shapes_draw.add_line(
        slide, x1_emu=1000000, y1_emu=2000000, x2_emu=3000000, y2_emu=2500000
    )
    assert info == {"shape_id": line.shape_id, "name": "线条 1", "summary": "已添加线条「线条 1」"}
    json.dumps(info)

    reopened = _save_and_reopen(prs)
    conn = shapes_draw.find_shape(reopened.slides[0], info["shape_id"])
    assert isinstance(conn, Connector) and conn.shape_type == MSO_SHAPE_TYPE.LINE
    el = conn._element
    assert el.tag == qn("p:cxnSp") and el.xpath("./p:spPr/a:prstGeom/@prst") == ["line"]
    assert _local(el.spPr) == ["xfrm", "prstGeom", "ln"]
    xfrm = el.spPr.xfrm
    assert (xfrm.off.x, xfrm.off.y, xfrm.ext.cx, xfrm.ext.cy) == (1000000, 2000000, 2000000, 500000)
    assert xfrm.get("flipH") is None and xfrm.get("flipV") is None
    ln = el.spPr.ln
    assert _local(ln) == ["solidFill", "prstDash"]
    assert el.xpath("./p:spPr/a:ln/@w") == ["19050"]                       # 1.5 磅
    assert el.xpath("./p:spPr/a:ln/a:solidFill/a:srgbClr/@val") == ["595959"]
    assert el.xpath("./p:spPr/a:ln/a:prstDash/@val") == ["solid"]
    assert not el.xpath("./p:spPr/a:ln/a:headEnd | ./p:spPr/a:ln/a:tailEnd")


def test_add_line_reversed_direction_uses_flip_and_keeps_endpoints():
    prs, slide = _blank()
    a, _ = shapes_draw.add_line(slide, x1_emu=3000000, y1_emu=1500000, x2_emu=1000000, y2_emu=2500000)
    b, _ = shapes_draw.add_line(slide, x1_emu=3000000, y1_emu=2500000, x2_emu=1000000, y2_emu=1500000)
    c, _ = shapes_draw.add_line(slide, x1_emu=5000000, y1_emu=1000000, x2_emu=5000000, y2_emu=3000000)
    assert (a.name, b.name, c.name) == ("线条 1", "线条 2", "线条 3")

    reopened = _save_and_reopen(prs)
    page = reopened.slides[0]
    for shape_id, flip_h, flip_v in ((a.shape_id, "1", None), (b.shape_id, "1", "1")):
        xfrm = shapes_draw.find_shape(page, shape_id)._element.spPr.xfrm
        assert (xfrm.off.x, xfrm.off.y, xfrm.ext.cx, xfrm.ext.cy) == (1000000, 1500000, 2000000, 1000000)
        assert xfrm.get("flipH") == flip_h and xfrm.get("flipV") == flip_v
    vertical = shapes_draw.find_shape(page, c.shape_id)._element.spPr.xfrm
    assert (vertical.off.x, vertical.off.y, vertical.ext.cx, vertical.ext.cy) == (5000000, 1000000, 0, 2000000)
    assert vertical.get("flipH") is None and vertical.get("flipV") is None


def test_add_line_dash_arrow_and_color_options_roundtrip():
    prs, slide = _blank()
    line, info = shapes_draw.add_line(
        slide, x1_emu=0, y1_emu=0, x2_emu=10, y2_emu=0,
        color="#1f6feb", width_pt=3, dash="DashDot", head="stealth", tail="triangle",
    )
    thin, _ = shapes_draw.add_line(slide, x1_emu=0, y1_emu=0, x2_emu=0, y2_emu=10, width_pt=0)
    assert info["summary"] == "已添加线条「线条 1」，起点/终点箭头"

    reopened = _save_and_reopen(prs)
    el = shapes_draw.find_shape(reopened.slides[0], line.shape_id)._element
    ln = el.spPr.ln
    assert _local(ln) == ["solidFill", "prstDash", "headEnd", "tailEnd"]
    assert el.xpath("./p:spPr/a:ln/@w") == ["38100"]
    assert el.xpath("./p:spPr/a:ln/a:solidFill/a:srgbClr/@val") == ["1F6FEB"]
    assert el.xpath("./p:spPr/a:ln/a:prstDash/@val") == ["dashDot"]
    assert el.xpath("./p:spPr/a:ln/a:headEnd/@type") == ["stealth"]
    assert el.xpath("./p:spPr/a:ln/a:tailEnd/@type") == ["triangle"]
    bare = shapes_draw.find_shape(reopened.slides[0], thin.shape_id)._element
    assert bare.xpath("./p:spPr/a:ln/@w") == ["0"]
    assert bare.xpath("./p:spPr/a:ln/a:solidFill/a:srgbClr/@val") == ["595959"]


def test_add_line_accepts_every_dash_style_and_writes_schema_tokens():
    prs, slide = _blank()
    expected = {
        "solid": "solid", "dash": "dash", "dot": "dot", "dashDot": "dashDot",
        # dashDotDot 不是合法的 ST_PresetLineDashVal，落盘写成 lgDashDotDot
        "dashDotDot": "lgDashDotDot", "lgDash": "lgDash", "sysDash": "sysDash", "sysDot": "sysDot",
    }
    ids = []
    for index, dash in enumerate(expected):
        line, _ = shapes_draw.add_line(slide, x1_emu=index * 10, y1_emu=0, x2_emu=index * 10 + 5, y2_emu=5, dash=dash)
        ids.append(line.shape_id)
    plain, info = shapes_draw.add_line(
        slide, x1_emu=0, y1_emu=0, x2_emu=10, y2_emu=0, head="none", tail="none"
    )
    assert info["summary"] == "已添加线条「线条 9」"

    reopened = _save_and_reopen(prs)
    page = reopened.slides[0]
    for shape_id, val in zip(ids, expected.values()):
        el = shapes_draw.find_shape(page, shape_id)._element
        assert el.xpath("./p:spPr/a:ln/a:prstDash/@val") == [val]
        assert el.xpath("./p:spPr/a:ln/a:headEnd") == []
    none_el = shapes_draw.find_shape(page, plain.shape_id)._element
    assert _local(none_el.spPr.ln) == ["solidFill", "prstDash", "headEnd", "tailEnd"]
    assert none_el.xpath("./p:spPr/a:ln/a:headEnd/@type") == ["none"]
    assert none_el.xpath("./p:spPr/a:ln/a:tailEnd/@type") == ["none"]


def test_add_line_rejects_invalid_input():
    prs, slide = _blank()
    line = shapes_draw.add_line
    ok = {"x1_emu": 0, "y1_emu": 0, "x2_emu": 10, "y2_emu": 10}
    _error("add_line: 零长度线条无效", line, slide, x1_emu=5, y1_emu=5, x2_emu=5, y2_emu=5)
    for color in ("12345", "GGGGGG", 123456):
        _error("add_line: color 格式无效", line, slide, **ok, color=color)
    for width in (-0.5, 100.5):
        _error("add_line: width_pt 需在 0~100 之间", line, slide, **ok, width_pt=width)
    _error("add_line: dash 无效：", line, slide, **ok, dash="dotted")
    _error("add_line: head 无效：", line, slide, **ok, head="circle")
    _error("add_line: tail 无效：", line, slide, **ok, tail="block")
    _error("add_line: y2_emu 需为整数 EMU", line, slide, x1_emu=0, y1_emu=0, x2_emu=10, y2_emu="7")
    assert len(slide.shapes) == 0


# ---------- group_shapes / iter_shapes / find_shape ----------

def test_group_shapes_builds_grpSp_and_roundtrips():
    prs, slide = _blank()
    rect, _ = shapes_draw.add_shape(slide, kind="rect", bbox_emu={"x": 1000000, "y": 500000, "w": 2000000, "h": 1000000})
    star, _ = shapes_draw.add_shape(slide, kind="star", bbox_emu={"x": 4000000, "y": 2000000, "w": 1500000, "h": 1500000})
    box = slide.shapes.add_textbox(Emu(2500000), Emu(3000000), Emu(3000000), Emu(800000))
    line, _ = shapes_draw.add_line(slide, x1_emu=500000, y1_emu=400000, x2_emu=2000000, y2_emu=200000)
    member_ids = [line.shape_id, star.shape_id, rect.shape_id, box.shape_id]

    group, info = shapes_draw.group_shapes(slide, [line, star, rect, box], name="流程 A")

    assert isinstance(group, GroupShape) and group._element.getparent() is slide.shapes._element
    grp = group._element
    assert _local(grp) == ["nvGrpSpPr", "grpSpPr", "cxnSp", "sp", "sp", "sp"]     # 按传入顺序
    assert _local(grp.nvGrpSpPr) == ["cNvPr", "cNvGrpSpPr", "nvPr"]
    assert _local(grp.grpSpPr) == ["xfrm"] and _local(grp.xfrm) == ["off", "ext", "chOff", "chExt"]
    bbox = {"x": 500000, "y": 200000, "w": 5000000, "h": 3600000}
    for tag in ("off", "chOff"):
        el = getattr(grp.xfrm, tag)
        assert (el.x, el.y) == (bbox["x"], bbox["y"])
    for tag in ("ext", "chExt"):
        el = getattr(grp.xfrm, tag)
        assert (el.cx, el.cy) == (bbox["w"], bbox["h"])
    assert info == {
        "group_id": max(member_ids) + 1, "name": "流程 A", "members": member_ids,
        "bbox_emu": bbox, "summary": "已将 4 个形状组合为「流程 A」",
    }
    json.dumps(info)
    assert _local(slide.shapes._element) == ["nvGrpSpPr", "grpSpPr", "grpSp"]        # 组合在第一个成员原位，成员不再是顶层
    ids = slide._element.xpath("//p:cNvPr/@id")
    assert len(ids) == len(set(ids))

    reopened = _save_and_reopen(prs)
    page = reopened.slides[0]
    assert len(page.shapes) == 1 and isinstance(page.shapes[0], GroupShape)
    assert page.shapes[0].name == "流程 A"
    assert [s.shape_id for s in page.shapes[0].shapes] == member_ids
    assert _frame(page.shapes[0].shapes[2]) == (1000000, 500000, 2000000, 1000000)   # 成员坐标原样
    assert _frame(page.shapes[0].shapes[1]) == (4000000, 2000000, 1500000, 1500000)


def test_group_shapes_keeps_spTree_extLst_last():
    prs, slide = _blank()
    a, _ = _rect(slide, 100000, 100000)
    b, _ = _rect(slide, 300000, 100000)
    spTree = slide.shapes._element
    spTree.append(parse_xml(_SPTREE_EXT))
    c, _ = _rect(slide, 500000, 100000)                   # python-pptx 自己会插在 extLst 前
    assert _local(spTree)[-1] == "extLst"

    group, _ = shapes_draw.group_shapes(slide, [b, c])
    assert _local(spTree) == ["nvGrpSpPr", "grpSpPr", "sp", "grpSp", "extLst"]
    shapes_draw.ungroup(group)
    assert _local(spTree) == ["nvGrpSpPr", "grpSpPr", "sp", "sp", "sp", "extLst"]
    line, _ = shapes_draw.add_line(slide, x1_emu=0, y1_emu=0, x2_emu=10, y2_emu=10)
    shapes_draw.group_shapes(slide, [a, line])
    assert _local(spTree) == ["nvGrpSpPr", "grpSpPr", "grpSp", "sp", "sp", "extLst"]

    reopened = _save_and_reopen(prs)
    page = reopened.slides[0]
    assert _local(page.shapes._element)[-1] == "extLst"
    shapes_draw.group_shapes(page, [page.shapes[1], page.shapes[2]])
    assert _local(page.shapes._element) == ["nvGrpSpPr", "grpSpPr", "grpSp", "grpSp", "extLst"]


def test_group_shapes_rejects_invalid_members():
    prs, slide = _blank()
    a, _ = _rect(slide, 100000, 100000)
    b, _ = _rect(slide, 300000, 100000)
    c, _ = _rect(slide, 500000, 100000)
    group = shapes_draw.group_shapes
    _error("group_objects: 至少需要 2 个形状（收到 1 个）", group, slide, [a])
    _error("group_objects: 至少需要 2 个形状（收到 0 个）", group, slide, [])
    _error("group_objects: 形状列表含重复项", group, slide, [a, a, b])
    _error("group_objects: shapes 需为 python-pptx 形状对象（收到 str）", group, slide, [a, "b"])
    _error("group_objects: shapes 需为形状列表", group, slide, a)
    _error("group_objects: name 需为非空字符串", group, slide, [a, b], name="")

    prs.slides.add_slide(prs.slide_layouts[5])           # Title Only
    other = prs.slides[-1]
    x, _ = _rect(other, 100000, 100000)
    _error("group_objects: 占位符不能参与组合", group, other, [other.shapes[0], x])
    _error("group_objects: 形状「", group, slide, [a, x])   # 别页的形状
    assert len(slide.shapes) == 3 and len(other.shapes) == 2

    made, _ = group(slide, [a, b])
    _error("group_objects: 形状「矩形 1」不是本页顶层形状", group, slide, [a, c])   # 已在组合里
    assert len(slide.shapes) == 2 and made.name == "组合 1"


def test_group_names_default_to_unique_group_numbers():
    prs, slide = _blank()
    a, _ = _rect(slide, 100000, 100000)
    b, _ = _rect(slide, 300000, 100000)
    c, _ = _rect(slide, 500000, 100000)
    d, _ = _rect(slide, 700000, 100000)
    e, _ = _rect(slide, 900000, 100000)
    first, _ = shapes_draw.group_shapes(slide, [a, b])
    second, _ = shapes_draw.group_shapes(slide, [c, d])
    e.name = "组合 3"                                 # 普通形状占了名字也要避让
    third, _ = shapes_draw.group_shapes(slide, [first, e])
    assert [first.name, second.name, third.name] == ["组合 1", "组合 2", "组合 4"]


def test_iter_shapes_and_find_shape_recurse_into_nested_groups():
    prs, slide = _blank()
    a, _ = _rect(slide, 100000, 100000)
    b, _ = _rect(slide, 300000, 100000)
    c, _ = _rect(slide, 500000, 100000)
    d, _ = _rect(slide, 700000, 100000)
    e, _ = _rect(slide, 900000, 100000)
    _, first = shapes_draw.group_shapes(slide, [a, b])
    _, second = shapes_draw.group_shapes(slide, [c, d])
    _, third = shapes_draw.group_shapes(slide, [slide.shapes[0], e])      # 组合里再套组合
    assert [first["group_id"], second["group_id"], third["group_id"]] == [7, 8, 9]
    ids = slide._element.xpath("//p:cNvPr/@id")
    assert len(ids) == len(set(ids)) == 9

    reopened = _save_and_reopen(prs)
    page = reopened.slides[0]
    assert [s.name for s in shapes_draw.iter_shapes(page)] == [
        "组合 3", "组合 1", "矩形 1", "矩形 2", "矩形 5", "组合 2", "矩形 3", "矩形 4",
    ]
    assert shapes_draw.find_shape(page, d.shape_id).name == "矩形 4"
    assert shapes_draw.find_shape(page, str(d.shape_id)).name == "矩形 4"     # 字符串 / 整数值浮点 id 也认
    assert shapes_draw.find_shape(page, float(d.shape_id)).name == "矩形 4"
    assert shapes_draw.find_shape(page, a.shape_id).name == "矩形 1"
    assert shapes_draw.find_shape(page, second["group_id"]).name == "组合 2"
    _error("find_shape: 找不到形状 999", shapes_draw.find_shape, page, 999)
    _error("find_shape: 找不到形状 1", shapes_draw.find_shape, page, 1)       # 1 是 spTree 自己
    _error("find_shape: 形状 id 无效：", shapes_draw.find_shape, page, "abc")
    _error("find_shape: 形状 id 无效：", shapes_draw.find_shape, page, 4.5)
    _error("find_shape: 形状 id 无效：", shapes_draw.find_shape, page, True)


def test_names_with_xml_special_characters_roundtrip():
    prs, slide = _blank()
    tricky = 'A&B "x" <y>'
    a, _ = _rect(slide, 100000, 100000, name=tricky)
    b, _ = _rect(slide, 300000, 100000)
    group, info = shapes_draw.group_shapes(slide, [a, b], name=f"组合 {tricky}")
    reopened = _save_and_reopen(prs)
    page = reopened.slides[0]
    assert page.shapes[0].name == f"组合 {tricky}" == group.name == info["name"]
    assert shapes_draw.find_shape(page, a.shape_id).name == tricky


# ---------- ungroup ----------

def test_ungroup_returns_members_in_place_when_not_scaled():
    prs, slide = _blank()
    a, _ = _rect(slide, 100000, 100000)
    b, _ = _rect(slide, 300000, 100000)
    c, _ = _rect(slide, 500000, 100000)
    other, _ = _rect(slide, 700000, 100000)
    group, _ = shapes_draw.group_shapes(slide, [a, c])

    freed, result = shapes_draw.ungroup(group)

    assert [type(s) for s in freed] == [Shape, Shape]
    assert all(s.part is slide.part for s in freed)
    assert result == {
        "freed": [a.shape_id, c.shape_id], "scaled": False,
        "summary": "已取消组合「组合 1」，释放 2 个形状",
    }
    json.dumps(result)
    assert _local(slide.shapes._element) == ["nvGrpSpPr", "grpSpPr", "sp", "sp", "sp", "sp"]
    assert [s.shape_id for s in slide.shapes] == [a.shape_id, c.shape_id, b.shape_id, other.shape_id]

    reopened = _save_and_reopen(prs)
    page = reopened.slides[0]
    assert [s.name for s in page.shapes] == ["矩形 1", "矩形 3", "矩形 2", "矩形 4"]
    assert _frame(page.shapes[0]) == (100000, 100000, 1000000, 800000)
    assert _frame(page.shapes[1]) == (500000, 100000, 1000000, 800000)


def test_ungroup_scaled_group_rewrites_frames_but_not_fonts_or_line_widths():
    prs, slide = _blank()
    rect, _ = shapes_draw.add_shape(
        slide, kind="rect", bbox_emu={"x": 1000000, "y": 1000000, "w": 2000000, "h": 1000000}, text="A"
    )
    rect.text_frame.paragraphs[0].runs[0].font.size = Pt(18)
    line, _ = shapes_draw.add_line(
        slide, x1_emu=4000000, y1_emu=2000000, x2_emu=3000000, y2_emu=3000000, width_pt=2
    )
    group, _ = shapes_draw.group_shapes(slide, [rect, line])
    assert group._element.xfrm.chExt.cx == 3000000 and group._element.xfrm.chExt.cy == 2000000
    # 模拟用户把组合缩小并挪位：宽 1/2、高 1/4，chOff / chExt 不动
    group.left, group.top = Emu(200000), Emu(300000)
    group.width, group.height = Emu(1500000), Emu(500000)

    freed, result = shapes_draw.ungroup(group)

    assert result["freed"] == [rect.shape_id, line.shape_id] and result["scaled"] is True
    assert result["summary"].endswith("，成员外框已按比例还原")
    reopened = _save_and_reopen(prs)
    page = reopened.slides[0]
    r = shapes_draw.find_shape(page, rect.shape_id)
    assert _frame(r) == (200000, 300000, 1000000, 250000)
    assert r.text_frame.paragraphs[0].runs[0].font.size == Pt(18)
    conn = shapes_draw.find_shape(page, line.shape_id)._element
    xfrm = conn.spPr.xfrm
    assert (xfrm.off.x, xfrm.off.y, xfrm.ext.cx, xfrm.ext.cy) == (1200000, 550000, 500000, 250000)
    assert xfrm.get("flipH") == "1"                                   # 翻转信息保留
    assert conn.xpath("./p:spPr/a:ln/@w") == ["25400"]
    assert len(page.shapes) == 2 and not any(isinstance(s, GroupShape) for s in page.shapes)


def test_ungroup_scaled_group_handles_nested_table_picture_and_inherited_frame():
    prs, slide = _blank()
    h1, _ = _rect(slide, 1000000, 1000000)
    h2, _ = _rect(slide, 2000000, 1500000)
    inner, _ = shapes_draw.group_shapes(slide, [h1, h2])
    table = slide.shapes.add_table(1, 2, Emu(4000000), Emu(1000000), Emu(1500000), Emu(600000))
    pic = slide.shapes.add_picture(io.BytesIO(_tiny_png()), Emu(1000000), Emu(3000000), Emu(800000), Emu(500000))
    inherited = slide.shapes.add_textbox(Emu(3500000), Emu(3000000), Emu(1500000), Emu(500000))
    outer, _ = shapes_draw.group_shapes(slide, [inner, table, pic, inherited])
    # 文本框的 a:xfrm 没了（继承位置）：有效外框按 0 处理，取消组合时物化出来
    inherited._element.spPr.remove(inherited._element.spPr.xfrm)
    assert inherited._element.x is None

    xfrm = outer._element.xfrm
    ch_off, ch_ext = (xfrm.chOff.x, xfrm.chOff.y), (xfrm.chExt.cx, xfrm.chExt.cy)
    inner_outer = (inner.left, inner.top, inner.width, inner.height)
    before = {table.shape_id: _frame(table), pic.shape_id: _frame(pic)}
    outer.left, outer.top = Emu(outer.left - 100000), Emu(outer.top - 200000)
    outer.width, outer.height = Emu(outer.width * 2), Emu(outer.height * 3)
    off, ext = (outer.left, outer.top), (outer.width, outer.height)

    def moved(frame: Frame) -> Frame:
        x, y, w, h = frame
        return (
            off[0] + (x - ch_off[0]) * ext[0] // ch_ext[0],
            off[1] + (y - ch_off[1]) * ext[1] // ch_ext[1],
            w * ext[0] // ch_ext[0],
            h * ext[1] // ch_ext[1],
        )

    freed, result = shapes_draw.ungroup(outer)
    assert result["scaled"] is True
    assert result["freed"] == [inner.shape_id, table.shape_id, pic.shape_id, inherited.shape_id]
    assert [type(s) for s in freed] == [GroupShape, GraphicFrame, Picture, Shape]
    assert _local(inherited._element.spPr)[:2] == ["xfrm", "prstGeom"]

    reopened = _save_and_reopen(prs)
    page = reopened.slides[0]
    assert [type(s) for s in page.shapes] == [GroupShape, GraphicFrame, Picture, Shape]
    assert _frame(page.shapes[0]) == moved(inner_outer)                 # 嵌套组合：外层被缩放
    nested_xfrm = page.shapes[0]._element.xfrm
    assert (nested_xfrm.chOff.x, nested_xfrm.chOff.y, nested_xfrm.chExt.cx, nested_xfrm.chExt.cy) == inner_outer
    assert [_frame(s) for s in page.shapes[0].shapes] == [_frame(h1), _frame(h2)]   # 其内部成员不动
    assert _frame(page.shapes[1]) == moved(before[table.shape_id])
    assert _frame(page.shapes[2]) == moved(before[pic.shape_id])
    assert _frame(page.shapes[3]) == moved((0, 0, 0, 0))
    ids = page._element.xpath("//p:cNvPr/@id")
    assert len(ids) == len(set(ids))


def test_ungroup_nested_group_moves_members_into_parent_group():
    prs, slide = _blank()
    h1, _ = _rect(slide, 1000000, 1000000)
    h2, _ = _rect(slide, 2000000, 1500000)
    inner, _ = shapes_draw.group_shapes(slide, [h1, h2])
    pic = slide.shapes.add_picture(io.BytesIO(_tiny_png()), Emu(1000000), Emu(3000000), Emu(800000), Emu(500000))
    outer, _ = shapes_draw.group_shapes(slide, [inner, pic])
    outer_box = (outer.left, outer.top, outer.width, outer.height)

    freed, result = shapes_draw.ungroup(inner)

    assert result == {"freed": [h1.shape_id, h2.shape_id], "scaled": False, "summary": "已取消组合「组合 1」，释放 2 个形状"}
    assert all(s.part is slide.part for s in freed)
    assert _local(outer._element) == ["nvGrpSpPr", "grpSpPr", "sp", "sp", "pic"]
    reopened = _save_and_reopen(prs)
    top = reopened.slides[0].shapes[0]
    assert isinstance(top, GroupShape) and top.name == "组合 2"
    assert [s.shape_id for s in top.shapes] == [h1.shape_id, h2.shape_id, pic.shape_id]
    assert _frame(top) == outer_box


def test_ungroup_rejects_scaled_group_that_is_rotated_or_flipped():
    prs, slide = _blank()
    a, _ = _rect(slide, 100000, 100000)
    b, _ = _rect(slide, 300000, 100000)
    rejected = "ungroup: 旋转或翻转的缩放组合暂不支持取消组合"
    group, _ = shapes_draw.group_shapes(slide, [a, b])
    group.rotation = 30                                     # 只旋转、没缩放：允许
    freed, result = shapes_draw.ungroup(group)
    assert result["scaled"] is False and len(freed) == 2

    group, _ = shapes_draw.group_shapes(slide, freed)
    group.width = Emu(group.width * 2)                      # 缩放过的组合
    group._element.xfrm.set("flipH", "1")
    _error(rejected, shapes_draw.ungroup, group)
    group._element.xfrm.attrib.pop("flipH")
    group.rotation = 15
    _error(rejected, shapes_draw.ungroup, group)
    assert len(slide.shapes) == 1                           # 出错时不动文档
    group.rotation = 0
    _, result = shapes_draw.ungroup(group)                  # 不旋转不翻转：可以
    assert result["scaled"] is True and len(slide.shapes) == 2


def test_ungroup_rejects_non_group_and_empty_group():
    prs, slide = _blank()
    a, _ = _rect(slide, 100000, 100000)
    _error("ungroup: 目标不是组合形状（收到 Shape", shapes_draw.ungroup, a)
    _error("ungroup: 目标不是组合形状（收到 NoneType", shapes_draw.ungroup, None)
    _error("ungroup: 目标不是组合形状（收到 int", shapes_draw.ungroup, 7)
    empty = slide.shapes.add_group_shape([])                 # python-pptx 能建空组合
    _error("ungroup: 组合「", shapes_draw.ungroup, empty)
    assert len(slide.shapes) == 2
