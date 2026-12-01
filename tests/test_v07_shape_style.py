"""v0.7：shape_style 引擎——填充 / 线条 / 阴影 / 圆角 / 旋转翻转的落盘与校验。

断言都落在 XML 属性与「保存后重开」的结果上，不依赖内部实现。
"""
from __future__ import annotations

import io
import json
import re

import pytest
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.dml import MSO_COLOR_TYPE, MSO_FILL, MSO_LINE_DASH_STYLE, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Emu, Pt

from services import shape_style

PREFIX = "^set_shape_style: "


def _png() -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (40, 24), (200, 30, 30)).save(buf, format="PNG")
    return buf.getvalue()


def _tags(el) -> list:
    return [etree.QName(child).localname for child in el if isinstance(child.tag, str)]


def _child(el, name: str):
    """按局部名取第一个子元素（a:effectLst 等没有 python-pptx 类，不能走前缀 xpath）。"""
    if el is None:
        return None
    return next((c for c in el if isinstance(c.tag, str) and etree.QName(c).localname == name), None)


def _spPr(shape):
    return shape._element.spPr


def _find(prs, name: str, slide_index: int = 0):
    return next(shape for shape in prs.slides[slide_index].shapes if shape.name == name)


def _reopen(prs, tmp_path, filename: str = "out.pptx"):
    path = tmp_path / filename
    prs.save(str(path))
    return Presentation(str(path))


def _xml(shape) -> bytes:
    return etree.tostring(shape._element)


@pytest.fixture()
def deck():
    """第 0 页：矩形 Box、文本框 Note、椭圆 Dot、连接符 Link、图片 Pic、表格、图表、组合；
    第 1 页用「标题幻灯片」版式，占位符没有自己的 a:xfrm（继承版式几何）。"""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(1000000), Emu(1000000), Emu(2000000), Emu(1000000))
    box.name = "Box"
    note = slide.shapes.add_textbox(Emu(1000000), Emu(2500000), Emu(3000000), Emu(800000))
    note.name = "Note"
    dot = slide.shapes.add_shape(MSO_SHAPE.OVAL, Emu(4000000), Emu(1000000), Emu(1000000), Emu(1000000))
    dot.name = "Dot"
    link = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(1000000), Emu(4000000), Emu(3000000), Emu(4500000))
    link.name = "Link"
    pic = slide.shapes.add_picture(io.BytesIO(_png()), Emu(5000000), Emu(3000000), Emu(1600000), Emu(960000))
    pic.name = "Pic"
    table = slide.shapes.add_table(2, 2, Emu(1000000), Emu(5000000), Emu(4000000), Emu(1000000))
    table.name = "Table"
    chart_data = CategoryChartData()
    chart_data.categories = ["A", "B"]
    chart_data.add_series("S", (1, 2))
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Emu(6000000), Emu(5000000), Emu(4000000), Emu(1500000), chart_data)
    chart.name = "Chart"
    group = slide.shapes.add_group_shape()
    group.name = "Group"
    group.shapes.add_textbox(Emu(1000000), Emu(1000000), Emu(1000000), Emu(500000))
    freeform = slide.shapes.build_freeform(Emu(8000000), Emu(1000000))
    freeform.add_line_segments([(Emu(9000000), Emu(1000000)), (Emu(8500000), Emu(1800000))], close=True)
    freeform.convert_to_shape().name = "Blob"
    prs.slides.add_slide(prs.slide_layouts[0])
    return prs


def _two_stops() -> list:
    return [{"color": "FF0000", "position": 0}, {"color": "0000FF", "position": 1}]


class TestFill:
    def test_solid_fill_with_alpha_lands_after_geometry_and_survives_save(self, deck, tmp_path):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, fill={"type": "solid", "color": "#1a1a2e", "alpha": 0.6})
        spPr = _spPr(box)
        assert _tags(spPr) == ["xfrm", "prstGeom", "solidFill"]
        assert spPr.xpath("./a:solidFill/a:srgbClr/@val") == ["1A1A2E"]
        assert spPr.xpath("./a:solidFill/a:srgbClr/a:alpha/@val") == ["60000"]
        reopened = _find(_reopen(deck, tmp_path), "Box")
        assert reopened.fill.type == MSO_FILL.SOLID
        assert str(reopened.fill.fore_color.rgb) == "1A1A2E"
        assert result["before"]["fill"] is None
        assert result["after"]["fill"] == {"type": "solid", "color": "1A1A2E", "alpha": 0.6}
        assert result["changed"] == ["fill"]
        assert result["summary"] == "已更新填充"

    def test_solid_fill_without_alpha_writes_no_alpha_element(self, deck):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, fill={"type": "solid", "color": "FFFFFF"})
        assert _spPr(box).xpath("./a:solidFill/a:srgbClr/a:alpha") == []
        assert result["after"]["fill"] == {"type": "solid", "color": "FFFFFF"}

    def test_gradient_writes_sorted_stops_and_linear_angle(self, deck, tmp_path):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, fill={
            "type": "gradient", "angle": 90,
            "stops": [
                {"color": "0000FF", "position": 1},
                {"color": "FF0000", "position": 0, "alpha": 0.5},
                {"color": "00FF00", "position": 0.5},
            ],
        })
        grad = _spPr(box).xpath("./a:gradFill")[0]
        assert grad.get("rotWithShape") == "1"
        assert grad.xpath("./a:gsLst/a:gs/@pos") == ["0", "50000", "100000"]
        assert grad.xpath("./a:gsLst/a:gs/a:srgbClr/@val") == ["FF0000", "00FF00", "0000FF"]
        assert grad.xpath("./a:gsLst/a:gs/a:srgbClr/a:alpha/@val") == ["50000"]
        assert grad.xpath("./a:lin/@ang") == ["5400000"]
        assert _tags(grad) == ["gsLst", "lin"]
        reopened = _find(_reopen(deck, tmp_path), "Box")
        assert reopened.fill.type == MSO_FILL.GRADIENT
        assert [str(stop.color.rgb) for stop in reopened.fill.gradient_stops] == ["FF0000", "00FF00", "0000FF"]
        assert result["after"]["fill"] == {
            "type": "gradient", "angle": 90.0,
            "stops": [
                {"position": 0.0, "color": "FF0000", "alpha": 0.5},
                {"position": 0.5, "color": "00FF00"},
                {"position": 1.0, "color": "0000FF"},
            ],
        }

    @pytest.mark.parametrize("angle, expected", [(0, "0"), (45, "2700000"), (180, "10800000"), (270, "16200000"), (360, "0")])
    def test_gradient_angle_written_in_60000ths_of_degree(self, deck, angle, expected):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, fill={"type": "gradient", "angle": angle, "stops": _two_stops()})
        assert _spPr(box).xpath("./a:gradFill/a:lin/@ang") == [expected]

    @pytest.mark.parametrize("count, expected", [(2, ["0", "100000"]), (3, ["0", "50000", "100000"]), (6, ["0", "20000", "40000", "60000", "80000", "100000"])])
    def test_gradient_stop_position_defaults_evenly_spaced(self, deck, count, expected):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, fill={"type": "gradient", "stops": [{"color": "123456"}] * count})
        assert _spPr(box).xpath("./a:gradFill/a:gsLst/a:gs/@pos") == expected

    def test_no_fill_replaces_solid_fill(self, deck, tmp_path):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, fill={"type": "solid", "color": "FF0000"})
        result = shape_style.set_shape_style(box, fill={"type": "none"})
        assert _tags(_spPr(box)) == ["xfrm", "prstGeom", "noFill"]
        assert _find(_reopen(deck, tmp_path), "Box").fill.type == MSO_FILL.BACKGROUND
        assert result["after"]["fill"] == {"type": "none"}
        assert result["changed"] == ["fill"]

    def test_scheme_fill_keeps_scheme_reference(self, deck, tmp_path):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, fill={"type": "scheme", "value": "ACCENT-1", "alpha": 0.3})
        assert _spPr(box).xpath("./a:solidFill/a:schemeClr/@val") == ["accent1"]
        assert _spPr(box).xpath("./a:solidFill/a:schemeClr/a:alpha/@val") == ["30000"]
        reopened = _find(_reopen(deck, tmp_path), "Box")
        assert reopened.fill.fore_color.type == MSO_COLOR_TYPE.SCHEME
        assert reopened.fill.fore_color.theme_color == MSO_THEME_COLOR.ACCENT_1
        assert result["after"]["fill"] == {"type": "scheme", "value": "accent1", "alpha": 0.3}

    @pytest.mark.parametrize("value, expected", [
        ("bg1", "bg1"), ("TX1", "tx1"), ("bg2", "bg2"), ("tx2", "tx2"), ("accent6", "accent6"),
        ("accent-3", "accent3"), ("hlink", "hlink"), ("folHlink", "folHlink"), ("phClr", "phClr"), ("text1", "tx1"),
    ])
    def test_scheme_names_accepted_case_insensitively(self, deck, value, expected):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, fill={"type": "scheme", "value": value})
        assert _spPr(box).xpath("./a:solidFill/a:schemeClr/@val") == [expected]
        assert shape_style.get_shape_style(box)["fill"] == {"type": "scheme", "value": expected}

    def test_bare_hex_string_is_solid_fill_shorthand(self, deck):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, fill="ff0000")
        assert result["after"]["fill"] == {"type": "solid", "color": "FF0000"}

    def test_new_fill_replaces_gradient_without_leaving_both(self, deck):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, fill={"type": "gradient", "stops": _two_stops()})
        shape_style.set_shape_style(box, fill={"type": "solid", "color": "00FF00"})
        assert _tags(_spPr(box)) == ["xfrm", "prstGeom", "solidFill"]

    def test_fill_on_picture_rejected(self, deck):
        with pytest.raises(ValueError, match=PREFIX + "图片不支持填充"):
            shape_style.set_shape_style(_find(deck, "Pic"), fill={"type": "none"})

    def test_fill_on_connector_rejected(self, deck):
        with pytest.raises(ValueError, match=PREFIX + "连接符不支持填充"):
            shape_style.set_shape_style(_find(deck, "Link"), fill="FF0000")

    def test_placeholder_gets_fill_without_pinning_geometry(self, deck, tmp_path):
        title = deck.slides[1].shapes.title
        result = shape_style.set_shape_style(title, fill={"type": "solid", "color": "003366"})
        assert _tags(_spPr(title)) == ["solidFill"]
        assert title._element.xfrm is None
        reopened = _reopen(deck, tmp_path)
        title = reopened.slides[1].shapes.title
        assert title._element.xfrm is None
        assert str(title.fill.fore_color.rgb) == "003366"
        assert title.left == reopened.slide_layouts[0].placeholders[0].left
        assert result["after"]["shape_type"] == "placeholder"


class TestFillValidation:
    @pytest.mark.parametrize("fill, message", [
        (123, "fill 格式无效"),
        (["FF0000"], "fill 格式无效"),
        ({}, "fill.type 无效"),
        ({"type": "sparkle", "color": "FF0000"}, "fill.type 无效"),
        ({"type": "solid"}, "solid 填充缺少 color"),
        ({"type": "solid", "color": "FFF"}, "fill.color 颜色格式无效"),
        ({"type": "solid", "color": "FF000080"}, "fill.color 颜色格式无效"),
        ({"type": "solid", "color": "ZZZZZZ"}, "fill.color 颜色格式无效"),
        ({"type": "solid", "color": "FF0000", "alpha": 1.5}, "fill.alpha 超出范围（0..1）：1.5"),
        ({"type": "solid", "color": "FF0000", "alpha": -0.1}, "fill.alpha 超出范围"),
        ({"type": "solid", "color": "FF0000", "alpha": "abc"}, "fill.alpha 须为数字"),
        ({"type": "solid", "color": "FF0000", "alpha": True}, "fill.alpha 须为数字"),
        ({"type": "solid", "color": "FF0000", "foo": 1}, "fill 含未知字段：foo"),
        ({"type": "gradient", "stops": [{"color": "FF0000"}]}, "gradient 填充的 stops 须为 2..6 个对象的列表（收到 1 个）"),
        ({"type": "gradient", "stops": [{"color": "FF0000"}] * 7}, "gradient 填充的 stops 须为 2..6 个对象的列表（收到 7 个）"),
        ({"type": "gradient", "stops": "FF0000"}, "gradient 填充的 stops 须为 2..6 个对象的列表（收到 0 个）"),
        ({"type": "gradient", "stops": ["FF0000", "00FF00"]}, "fill.stops[0] 须为对象"),
        ({"type": "gradient", "stops": [{"color": "FF0000"}, {"position": 1}]}, "fill.stops[1] 缺少 color"),
        ({"type": "gradient", "stops": [{"color": "FF0000", "position": 1.2}, {"color": "00FF00"}]}, "fill.stops[0].position 超出范围（0..1）：1.2"),
        ({"type": "gradient", "angle": 400, "stops": [{"color": "FF0000"}, {"color": "00FF00"}]}, "fill.angle 超出范围（0..360）：400"),
        ({"type": "scheme", "value": "nope"}, "fill.value 主题色名称无效：nope"),
        ({"type": "scheme"}, "fill.value 主题色名称无效"),
        ({"type": "none", "color": "FF0000"}, "fill 含未知字段：color"),
    ])
    def test_invalid_fill_rejected_before_any_change(self, deck, fill, message):
        box = _find(deck, "Box")
        before = _xml(box)
        with pytest.raises(ValueError, match=PREFIX + re.escape(message)):
            shape_style.set_shape_style(box, fill=fill)
        assert _xml(box) == before


class TestLine:
    def test_color_width_dash_written_after_fill(self, deck, tmp_path):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(
            box, fill={"type": "solid", "color": "FFFFFF"},
            line={"color": "#FF0000", "width_pt": 1.5, "dash": "dash"},
        )
        spPr = _spPr(box)
        assert _tags(spPr) == ["xfrm", "prstGeom", "solidFill", "ln"]
        assert spPr.xpath("./a:ln/@w") == ["19050"]
        assert spPr.xpath("./a:ln/a:solidFill/a:srgbClr/@val") == ["FF0000"]
        assert spPr.xpath("./a:ln/a:prstDash/@val") == ["dash"]
        reopened = _find(_reopen(deck, tmp_path), "Box")
        assert reopened.line.width == Pt(1.5)
        assert reopened.line.dash_style == MSO_LINE_DASH_STYLE.DASH
        assert result["after"]["line"] == {"color": "FF0000", "width_pt": 1.5, "dash": "dash"}
        assert result["changed"] == ["fill", "line"]
        assert result["summary"] == "已更新填充、线条"

    def test_line_stays_before_effect_list(self, deck):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, shadow={"on": True})
        shape_style.set_shape_style(box, line={"color": "FF0000"})
        assert _tags(_spPr(box)) == ["xfrm", "prstGeom", "ln", "effectLst"]
        assert shape_style.get_shape_style(box)["shadow"] is True

    def test_line_alpha(self, deck):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, line={"color": "000000", "alpha": 0.5})
        assert _spPr(box).xpath("./a:ln/a:solidFill/a:srgbClr/a:alpha/@val") == ["50000"]
        assert result["after"]["line"] == {"color": "000000", "alpha": 0.5}

    @pytest.mark.parametrize("dash", [
        "solid", "dash", "dot", "dashDot",
        "lgDash", "lgDashDot", "lgDashDotDot", "sysDash", "sysDot", "sysDashDot", "sysDashDotDot",
    ])
    def test_every_schema_dash_style_written(self, deck, dash):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, line={"color": "FF0000", "dash": dash})
        assert _spPr(box).xpath("./a:ln/a:prstDash/@val") == [dash]
        assert shape_style.get_shape_style(box)["line"]["dash"] == dash

    def test_dashdotdot_alias_normalises_to_schema_token(self, deck):
        # dashDotDot 不是 ST_PresetLineDashVal 的合法取值；按别名接受，但必须写成 lgDashDotDot
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, line={"color": "FF0000", "dash": "dashDotDot"})
        assert _spPr(box).xpath("./a:ln/a:prstDash/@val") == ["lgDashDotDot"]
        assert result["after"]["line"]["dash"] == "lgDashDotDot"

    def test_line_none_writes_no_fill(self, deck, tmp_path):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, line={"color": "FF0000", "width_pt": 2})
        result = shape_style.set_shape_style(box, line={"none": True})
        assert _tags(_spPr(box).xpath("./a:ln")[0]) == ["noFill"]
        reopened = _find(_reopen(deck, tmp_path), "Box")
        assert reopened.line.fill.type == MSO_FILL.BACKGROUND
        assert result["after"]["line"] == {"none": True}
        assert result["changed"] == ["line"]

    def test_only_given_keys_change(self, deck):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, line={"color": "FF0000", "width_pt": 3, "dash": "dot"})
        result = shape_style.set_shape_style(box, line={"color": "00FF00"})
        assert result["after"]["line"] == {"color": "00FF00", "width_pt": 3.0, "dash": "dot"}
        assert _spPr(box).xpath("./a:ln/@w") == ["38100"]
        assert result["changed"] == ["line"]

    def test_width_only_keeps_color(self, deck):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, line={"color": "FF0000"})
        result = shape_style.set_shape_style(box, line={"width_pt": 0})
        assert result["after"]["line"] == {"color": "FF0000", "width_pt": 0.0}
        assert _spPr(box).xpath("./a:ln/@w") == ["0"]

    def test_line_replaces_previous_line_fill(self, deck):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, line={"color": "FF0000", "width_pt": 2})
        shape_style.set_shape_style(box, line={"color": "00FF00"})
        assert _tags(_spPr(box).xpath("./a:ln")[0]) == ["solidFill"]
        assert _spPr(box).xpath("./a:ln/a:solidFill/a:srgbClr/@val") == ["00FF00"]

    def test_arrow_heads_and_join_survive_recolor(self, deck, tmp_path):
        link = _find(deck, "Link")
        ln = link._element.spPr.get_or_add_ln()
        ln.append(parse_xml('<a:round %s/>' % nsdecls("a")))
        ln.append(parse_xml('<a:headEnd %s type="triangle"/>' % nsdecls("a")))
        ln.append(parse_xml('<a:tailEnd %s type="arrow"/>' % nsdecls("a")))
        result = shape_style.set_shape_style(link, line={"color": "00FF00", "width_pt": 2})
        assert _tags(ln) == ["solidFill", "round", "headEnd", "tailEnd"]
        reopened = _find(_reopen(deck, tmp_path), "Link")
        assert reopened._element.spPr.xpath("./a:ln/a:tailEnd/@type") == ["arrow"]
        assert result["after"]["line"] == {"color": "00FF00", "width_pt": 2.0}

    @pytest.mark.parametrize("name", ["Note", "Pic", "Link"])
    def test_line_allowed_on_textbox_picture_connector(self, deck, name):
        shape = _find(deck, name)
        result = shape_style.set_shape_style(shape, line={"color": "0000FF", "width_pt": 0.75})
        assert shape._element.spPr.xpath("./a:ln/@w") == ["9525"]
        assert result["changed"] == ["line"]

    def test_system_color_line_is_read_by_last_rgb(self, deck):
        box = _find(deck, "Box")
        _spPr(box).get_or_add_ln().append(parse_xml(
            '<a:solidFill %s><a:sysClr val="windowText" lastClr="1F2E3D"/></a:solidFill>' % nsdecls("a")
        ))
        assert shape_style.get_shape_style(box)["line"] == {"color": "1F2E3D"}

    def test_scheme_colored_line_written_by_powerpoint_is_read_as_scheme(self, deck):
        box = _find(deck, "Box")
        box.line.color.theme_color = MSO_THEME_COLOR.ACCENT_2
        box.line.width = Pt(2.25)
        assert shape_style.get_shape_style(box)["line"] == {"scheme": "accent2", "width_pt": 2.25}


class TestLineValidation:
    @pytest.mark.parametrize("line, message", [
        (123, "line 格式无效"),
        ("ZZZ", "line.color 颜色格式无效"),
        ({}, "line 需至少包含 color / width_pt / dash 之一"),
        ({"alpha": 0.5}, "line.alpha 需与 color 一起给出"),
        ({"width_pt": 101}, "line.width_pt 超出范围（0..100）：101"),
        ({"width_pt": -1}, "line.width_pt 超出范围"),
        ({"width_pt": "abc"}, "line.width_pt 须为数字"),
        ({"color": "FF0000", "alpha": 2}, "line.alpha 超出范围（0..1）：2"),
        ({"color": "FF0000", "dash": "wavy"}, "line.dash 虚线样式无效：wavy"),
        ({"none": "yes"}, "line.none 须为布尔值"),
        ({"color": "FF0000", "foo": 1}, "line 含未知字段：foo"),
    ])
    def test_invalid_line_rejected_before_any_change(self, deck, line, message):
        box = _find(deck, "Box")
        before = _xml(box)
        with pytest.raises(ValueError, match=PREFIX + re.escape(message)):
            shape_style.set_shape_style(box, line=line)
        assert _xml(box) == before


class TestShadow:
    def test_on_writes_outer_shadow_as_last_child(self, deck, tmp_path):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, shadow={
            "on": True, "color": "112233", "alpha": 0.4, "blur_pt": 4, "distance_pt": 2, "direction_deg": 90,
        })
        assert _tags(_spPr(box)) == ["xfrm", "prstGeom", "effectLst"]
        shdw = _child(_child(_spPr(box), "effectLst"), "outerShdw")
        assert dict(shdw.attrib) == {"blurRad": "50800", "dist": "25400", "dir": "5400000", "algn": "tl", "rotWithShape": "0"}
        clr = _child(shdw, "srgbClr")
        assert clr.get("val") == "112233"
        assert _child(clr, "alpha").get("val") == "40000"
        reopened = _find(_reopen(deck, tmp_path), "Box")
        assert reopened.shadow.inherit is False
        assert reopened._element.spPr.xpath("./a:effectLst/a:outerShdw/@dist") == ["25400"]
        assert result["before"]["shadow"] is False
        assert result["after"]["shadow"] is True
        assert result["summary"] == "已更新阴影"

    def test_defaults_when_only_on_given(self, deck):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, shadow={"on": True})
        shdw = _spPr(box).xpath("./a:effectLst/a:outerShdw")[0]
        assert shdw.get("blurRad") == "50800"
        assert shdw.get("dist") == "25400"
        assert shdw.get("dir") == "5400000"
        clr = _child(shdw, "srgbClr")
        assert clr.get("val") == "000000"
        assert _child(clr, "alpha").get("val") == "40000"

    def test_distance_in_emu_and_direction_in_60000ths(self, deck):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, shadow={"on": True, "blur_pt": 0, "distance_pt": 3.25, "direction_deg": 45})
        shdw = _spPr(box).xpath("./a:effectLst/a:outerShdw")[0]
        assert (shdw.get("blurRad"), shdw.get("dist"), shdw.get("dir")) == ("0", "41275", "2700000")

    def test_off_writes_empty_effect_list_and_disables_inherited_shadow(self, deck, tmp_path):
        box = _find(deck, "Box")
        assert shape_style.set_shape_style(box, shadow={"on": True})["changed"] == ["shadow"]
        result = shape_style.set_shape_style(box, shadow={"on": False})
        assert len(_spPr(box).xpath("./a:effectLst/a:outerShdw")) == 0
        assert len(_spPr(box).xpath("./a:effectLst")[0]) == 0
        reopened = _find(_reopen(deck, tmp_path), "Box")
        assert reopened.shadow.inherit is False
        assert result["after"]["shadow"] is False
        assert result["changed"] == ["shadow"]

    def test_off_on_untouched_shape_still_counts_as_change(self, deck):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, shadow={"on": False})
        assert result["before"]["shadow"] is False and result["after"]["shadow"] is False
        assert result["changed"] == ["shadow"]

    def test_new_shadow_replaces_glow(self, deck):
        box = _find(deck, "Box")
        _spPr(box).append(parse_xml(
            '<a:effectLst %s><a:glow rad="63500"><a:srgbClr val="FF0000"/></a:glow></a:effectLst>' % nsdecls("a")
        ))
        shape_style.set_shape_style(box, shadow={"on": True})
        assert _tags(_spPr(box).xpath("./a:effectLst")[0]) == ["outerShdw"]

    @pytest.mark.parametrize("shadow, message", [
        ("on", "shadow 格式无效"),
        ({}, "shadow 缺少 on 布尔值"),
        ({"on": 1}, "shadow.on 须为布尔值，收到 1"),
        ({"on": False, "color": "FF0000"}, "shadow 含未知字段：color"),
        ({"on": True, "color": "red"}, "shadow.color 颜色格式无效：red"),
        ({"on": True, "alpha": 1.2}, "shadow.alpha 超出范围（0..1）：1.2"),
        ({"on": True, "blur_pt": -1}, "shadow.blur_pt 超出范围（0..100）：-1"),
        ({"on": True, "distance_pt": 101}, "shadow.distance_pt 超出范围（0..100）：101"),
        ({"on": True, "direction_deg": 361}, "shadow.direction_deg 超出范围（0..360）：361"),
        ({"on": True, "blur_pt": "x"}, "shadow.blur_pt 须为数字"),
        ({"on": True, "foo": 1}, "shadow 含未知字段：foo"),
    ])
    def test_invalid_shadow_rejected_before_any_change(self, deck, shadow, message):
        box = _find(deck, "Box")
        before = _xml(box)
        with pytest.raises(ValueError, match=PREFIX + re.escape(message)):
            shape_style.set_shape_style(box, shadow=shadow)
        assert _xml(box) == before


class TestCornerRadius:
    def test_rect_becomes_round_rect_with_adj(self, deck, tmp_path):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, corner_radius=0.25)
        prstGeom = _spPr(box).prstGeom
        assert prstGeom.get("prst") == "roundRect"
        assert prstGeom.xpath("./a:avLst/a:gd/@name") == ["adj"]
        assert prstGeom.xpath("./a:avLst/a:gd/@fmla") == ["val 25000"]
        reopened = _find(_reopen(deck, tmp_path), "Box")
        assert reopened.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
        assert reopened.adjustments[0] == 0.25
        assert (result["before"]["corner_radius"], result["after"]["corner_radius"]) == (0.0, 0.25)
        assert result["summary"] == "已更新圆角"

    @pytest.mark.parametrize("fraction, expected", [(0.1, "val 10000"), (0.5, "val 50000"), (0.333, "val 33300")])
    def test_adj_is_fraction_times_100000(self, deck, fraction, expected):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, corner_radius=fraction)
        assert _spPr(box).xpath("./a:prstGeom/a:avLst/a:gd/@fmla") == [expected]

    def test_zero_reverts_to_rect_and_clears_guides(self, deck, tmp_path):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, corner_radius=0.2)
        result = shape_style.set_shape_style(box, corner_radius=0)
        prstGeom = _spPr(box).prstGeom
        assert prstGeom.get("prst") == "rect"
        assert len(prstGeom.avLst) == 0
        assert _find(_reopen(deck, tmp_path), "Box").auto_shape_type == MSO_SHAPE.RECTANGLE
        assert result["changed"] == ["corner_radius"]

    def test_placeholder_without_geometry_gets_prst_geom_in_schema_order(self, deck, tmp_path):
        title = deck.slides[1].shapes.title
        assert _spPr(title).prstGeom is None
        shape_style.set_shape_style(title, fill={"type": "solid", "color": "FF0000"}, corner_radius=0.1)
        assert _tags(_spPr(title)) == ["prstGeom", "solidFill"]
        assert title._element.xfrm is None
        assert _reopen(deck, tmp_path).slides[1].shapes.title.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE

    def test_picture_geometry_can_be_rounded(self, deck):
        pic = _find(deck, "Pic")
        result = shape_style.set_shape_style(pic, corner_radius=0.3)
        assert pic._element.spPr.xpath("./a:prstGeom/@prst") == ["roundRect"]
        assert result["after"]["corner_radius"] == 0.3

    def test_ellipse_rejected(self, deck):
        with pytest.raises(ValueError, match="^set_shape_style: 只有矩形类形状可设圆角$"):
            shape_style.set_shape_style(_find(deck, "Dot"), corner_radius=0.2)

    def test_freeform_rejected(self, deck):
        with pytest.raises(ValueError, match="^set_shape_style: 只有矩形类形状可设圆角$"):
            shape_style.set_shape_style(_find(deck, "Blob"), corner_radius=0.2)

    @pytest.mark.parametrize("value, message", [
        (0.51, "corner_radius 超出范围（0..0.5）：0.51"),
        (-0.1, "corner_radius 超出范围（0..0.5）：-0.1"),
        ("abc", "corner_radius 须为数字"),
        (True, "corner_radius 须为数字"),
    ])
    def test_invalid_radius_rejected_before_any_change(self, deck, value, message):
        box = _find(deck, "Box")
        before = _xml(box)
        with pytest.raises(ValueError, match=PREFIX + re.escape(message)):
            shape_style.set_shape_style(box, corner_radius=value)
        assert _xml(box) == before


class TestTransform:
    def test_rotation_and_flip_reuse_existing_xfrm(self, deck, tmp_path):
        box = _find(deck, "Box")
        xfrm = _spPr(box).xfrm
        result = shape_style.set_shape_style(box, rotation=45, flip_h=True)
        assert _spPr(box).xfrm is xfrm
        assert (xfrm.get("rot"), xfrm.get("flipH"), xfrm.get("flipV")) == ("2700000", "1", None)
        reopened = _find(_reopen(deck, tmp_path), "Box")
        assert reopened.rotation == 45
        assert (result["after"]["rotation"], result["after"]["flip_h"], result["after"]["flip_v"]) == (45.0, True, False)
        assert result["changed"] == ["rotation", "flip_h"]

    def test_flip_false_removes_attribute(self, deck):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, flip_v=True)
        result = shape_style.set_shape_style(box, flip_v=False)
        assert "flipV" not in _spPr(box).xfrm.attrib
        assert result["after"]["flip_v"] is False

    def test_full_turn_normalises_to_zero(self, deck):
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, rotation=360)
        assert "rot" not in _spPr(box).xfrm.attrib
        assert result["after"]["rotation"] == 0.0
        assert result["changed"] == []

    def test_style_only_never_pins_placeholder_geometry(self, deck, tmp_path):
        title = deck.slides[1].shapes.title
        shape_style.set_shape_style(
            title, fill="FF0000", line={"color": "00FF00"}, shadow={"on": True}, corner_radius=0.15,
        )
        assert _tags(_spPr(title)) == ["prstGeom", "solidFill", "ln", "effectLst"]
        reopened = _reopen(deck, tmp_path)
        title = reopened.slides[1].shapes.title
        assert title._element.xfrm is None
        assert title.left == reopened.slide_layouts[0].placeholders[0].left

    def test_rotation_materialises_full_xfrm_from_layout(self, deck, tmp_path):
        title = deck.slides[1].shapes.title
        layout_title = deck.slide_layouts[0].placeholders[0]
        expected = (layout_title.left, layout_title.top, layout_title.width, layout_title.height)
        result = shape_style.set_shape_style(title, rotation=30)
        xfrm = _spPr(title).xfrm
        assert _tags(_spPr(title))[0] == "xfrm"
        assert (int(xfrm.off.x), int(xfrm.off.y), int(xfrm.ext.cx), int(xfrm.ext.cy)) == expected
        assert xfrm.get("rot") == "1800000"
        reopened = _reopen(deck, tmp_path)
        title = reopened.slides[1].shapes.title
        assert (title.left, title.top, title.width, title.height) == expected
        assert title.rotation == 30
        assert (result["before"]["rotation"], result["after"]["rotation"]) == (0.0, 30.0)

    def test_damaged_placeholder_xfrm_is_completed_from_layout(self, deck, tmp_path):
        """python-pptx 原生 `shape.rotation = x` 会留下只有 rot 的空 xfrm；再设旋转时按版式补齐 off/ext。"""
        title = deck.slides[1].shapes.title
        title.rotation = 30
        assert _spPr(title).xfrm.off is None and _spPr(title).xfrm.get("rot") == "1800000"
        layout_title = deck.slide_layouts[0].placeholders[0]
        expected = (layout_title.left, layout_title.top, layout_title.width, layout_title.height)
        result = shape_style.set_shape_style(title, rotation=60)
        xfrm = _spPr(title).xfrm
        assert _tags(xfrm) == ["off", "ext"]
        assert (int(xfrm.off.x), int(xfrm.off.y), int(xfrm.ext.cx), int(xfrm.ext.cy)) == expected
        assert xfrm.get("rot") == "3600000"
        reopened = _reopen(deck, tmp_path)
        title = reopened.slides[1].shapes.title
        assert (title.left, title.top, title.width, title.height) == expected
        assert title.rotation == 60
        assert (result["before"]["rotation"], result["after"]["rotation"]) == (30.0, 60.0)

    def test_request_matching_effective_value_does_not_pin(self, deck):
        title = deck.slides[1].shapes.title
        for kwargs in ({"rotation": 0}, {"flip_h": False}, {"flip_v": False}, {"rotation": 360, "flip_h": False}):
            result = shape_style.set_shape_style(title, **kwargs)
            assert title._element.xfrm is None
            assert result["changed"] == []

    def test_inherited_rotation_and_flip_are_reported_and_carried_over(self, deck):
        layout_title = deck.slide_layouts[0].placeholders[0]
        layout_xfrm = layout_title._element.spPr.xfrm
        layout_xfrm.set("rot", "1800000")
        layout_xfrm.set("flipV", "1")
        title = deck.slides[1].shapes.title
        style = shape_style.get_shape_style(title)
        assert (style["rotation"], style["flip_h"], style["flip_v"]) == (30.0, False, True)
        result = shape_style.set_shape_style(title, flip_h=True)
        xfrm = _spPr(title).xfrm
        assert (xfrm.get("rot"), xfrm.get("flipH"), xfrm.get("flipV")) == ("1800000", "1", "1")
        assert (int(xfrm.off.x), int(xfrm.off.y)) == (layout_title.left, layout_title.top)
        assert result["changed"] == ["flip_h"]
        assert (result["after"]["rotation"], result["after"]["flip_h"], result["after"]["flip_v"]) == (30.0, True, True)

    @pytest.mark.parametrize("name", ["Pic", "Link", "Note"])
    def test_rotation_allowed_on_picture_connector_textbox(self, deck, name):
        shape = _find(deck, name)
        result = shape_style.set_shape_style(shape, rotation=90)
        assert shape._element.spPr.xfrm.get("rot") == "5400000"
        assert result["after"]["rotation"] == 90.0

    def test_unresolvable_geometry_rejected_without_adding_xfrm(self, deck):
        box = _find(deck, "Box")
        spPr = _spPr(box)
        spPr.remove(spPr.xfrm)
        with pytest.raises(ValueError, match=PREFIX + "无法确定形状的有效位置，不能设置旋转/翻转"):
            shape_style.set_shape_style(box, rotation=30)
        assert spPr.xfrm is None

    @pytest.mark.parametrize("kwargs, message", [
        ({"rotation": 361}, "rotation 超出范围（0..360）：361"),
        ({"rotation": -5}, "rotation 超出范围（0..360）：-5"),
        ({"rotation": "abc"}, "rotation 须为数字"),
        ({"flip_h": 1}, "flip_h 须为布尔值，收到 1"),
        ({"flip_v": "yes"}, "flip_v 须为布尔值，收到 'yes'"),
    ])
    def test_invalid_transform_rejected_before_any_change(self, deck, kwargs, message):
        box = _find(deck, "Box")
        before = _xml(box)
        with pytest.raises(ValueError, match=PREFIX + re.escape(message)):
            shape_style.set_shape_style(box, **kwargs)
        assert _xml(box) == before


class TestDispatch:
    def test_group_rejected(self, deck):
        with pytest.raises(ValueError, match="^set_shape_style: 不支持组合，请对组内形状逐个设置$"):
            shape_style.set_shape_style(_find(deck, "Group"), fill="FF0000")

    @pytest.mark.parametrize("name", ["Table", "Chart"])
    def test_graphic_frames_rejected(self, deck, name):
        with pytest.raises(ValueError, match=PREFIX + "不支持表格、图表等图形框对象"):
            shape_style.set_shape_style(_find(deck, name), fill="FF0000")

    @pytest.mark.parametrize("target", [None, "Box", 42, {"fill": "FF0000"}])
    def test_non_shape_rejected(self, deck, target):
        with pytest.raises(ValueError, match=PREFIX + "目标不是形状对象"):
            shape_style.set_shape_style(target, fill="FF0000")

    def test_raw_xml_element_rejected(self, deck):
        with pytest.raises(ValueError, match=PREFIX + "目标不是形状对象"):
            shape_style.set_shape_style(_find(deck, "Box")._element, fill="FF0000")

    def test_picture_supports_line_shadow_rotation_not_fill(self, deck, tmp_path):
        pic = _find(deck, "Pic")
        result = shape_style.set_shape_style(pic, line={"color": "FFFFFF", "width_pt": 2}, shadow={"on": True}, rotation=15)
        assert result["changed"] == ["line", "shadow", "rotation"]
        assert _tags(_spPr(pic)) == ["xfrm", "prstGeom", "ln", "effectLst"]
        reopened = _find(_reopen(deck, tmp_path), "Pic")
        assert (reopened.rotation, reopened.shadow.inherit, reopened.line.width) == (15, False, Pt(2))

    def test_connector_supports_line_shadow_rotation_not_fill_or_corner(self, deck):
        link = _find(deck, "Link")
        result = shape_style.set_shape_style(link, line={"color": "FF0000"}, shadow={"on": False}, rotation=10)
        assert result["changed"] == ["line", "shadow", "rotation"]
        with pytest.raises(ValueError, match="^set_shape_style: 只有矩形类形状可设圆角$"):
            shape_style.set_shape_style(link, corner_radius=0.1)

    def test_shape_type_names(self, deck):
        expect = {
            "Box": "autoshape", "Note": "textbox", "Dot": "autoshape", "Link": "connector", "Pic": "picture",
            "Group": "group", "Table": "table", "Chart": "chart", "Blob": "freeform",
        }
        for name, kind in expect.items():
            assert shape_style.get_shape_style(_find(deck, name))["shape_type"] == kind
        assert shape_style.get_shape_style(deck.slides[1].shapes.title)["shape_type"] == "placeholder"

    def test_unsupported_kinds_return_skeleton_without_raising(self, deck):
        for name in ("Group", "Table", "Chart"):
            style = shape_style.get_shape_style(_find(deck, name))
            assert style["shape_type"] in ("group", "table", "chart")
            assert (style["fill"], style["line"], style["shadow"], style["corner_radius"]) == (None, None, False, None)


class TestContract:
    def test_no_argument_rejected(self, deck):
        with pytest.raises(ValueError, match=PREFIX + "至少提供一个样式参数"):
            shape_style.set_shape_style(_find(deck, "Box"))

    def test_all_arguments_validated_before_any_change(self, deck):
        box = _find(deck, "Box")
        before = _xml(box)
        with pytest.raises(ValueError, match=PREFIX + "fill.color 颜色格式无效"):
            shape_style.set_shape_style(box, fill={"type": "solid", "color": "oops"}, rotation=45, line={"color": "FF0000"})
        assert _xml(box) == before

    def test_reapplying_same_style_is_idempotent(self, deck, tmp_path):
        box = _find(deck, "Box")
        style = dict(fill="1A1A2E", line={"color": "FF0000", "width_pt": 1.5, "dash": "dash"},
                     shadow={"on": True}, corner_radius=0.2, rotation=20, flip_h=True)
        first = shape_style.set_shape_style(box, **style)
        assert first["changed"] == ["fill", "line", "shadow", "corner_radius", "rotation", "flip_h"]
        snapshot = _xml(box)
        second = shape_style.set_shape_style(box, **style)
        assert second["changed"] == []
        assert second["summary"] == "样式已是目标值，未发生变化"
        assert second["before"] == second["after"] == first["after"]
        assert _xml(box) == snapshot
        prs = _reopen(deck, tmp_path)
        reopened = _find(prs, "Box")
        assert shape_style.set_shape_style(reopened, **style)["changed"] == []

    def test_summary_names_changed_and_unchanged(self, deck):
        box = _find(deck, "Box")
        shape_style.set_shape_style(box, fill="FF0000")
        result = shape_style.set_shape_style(box, fill="FF0000", line={"color": "00FF00"})
        assert result["changed"] == ["line"]
        assert result["summary"] == "已更新线条；填充无变化"

    def test_fresh_style_is_plain_json(self, deck):
        style = shape_style.get_shape_style(_find(deck, "Note"))
        assert style == {
            "fill": {"type": "none"}, "line": None, "shadow": False, "rotation": 0.0, "flip_h": False,
            "flip_v": False, "corner_radius": 0.0, "shape_type": "textbox",   # python-pptx 文本框自带 noFill
        }
        box = _find(deck, "Box")
        result = shape_style.set_shape_style(box, fill={"type": "gradient", "stops": _two_stops()}, shadow={"on": True})
        assert json.loads(json.dumps(result, ensure_ascii=False)) == result

    def test_reads_python_pptx_default_gradient_as_summary(self, deck):
        box = _find(deck, "Box")
        box.fill.gradient()
        fill = shape_style.get_shape_style(box)["fill"]
        assert fill["type"] == "gradient"
        assert fill["stops"] == [
            {"position": 0.0, "scheme": "accent1"}, {"position": 1.0, "scheme": "accent1"},
        ]
