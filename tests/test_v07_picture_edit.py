"""v0.7：picture_edit 引擎——裁剪 / 圆角 / 边框 / 重置。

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
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE, MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.shapes.picture import Picture
from pptx.util import Emu, Pt

from services import picture_edit, shape_style

PREFIX = "^edit_picture: "
FRAME = (Emu(5000000), Emu(3000000), Emu(1600000), Emu(960000))
ZERO_CROP = {"left": 0.0, "top": 0.0, "right": 0.0, "bottom": 0.0}
CUST_GEOM_XML = (
    '<a:custGeom %s><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
    '<a:pathLst><a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo>'
    '<a:lnTo><a:pt x="10" y="10"/></a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>'
) % nsdecls("a")


def _png(width: int = 40, height: int = 24) -> bytes:
    buf = io.BytesIO()
    Image.new("RGB", (width, height), (200, 30, 30)).save(buf, format="PNG")
    return buf.getvalue()


def _tags(el) -> list:
    return [etree.QName(child).localname for child in el if isinstance(child.tag, str)]


def _spPr(shape):
    return shape._element.spPr


def _srcRect(pic):
    return pic._element.blipFill.srcRect


def _frame(shape):
    xfrm = _spPr(shape).xfrm
    return (int(xfrm.off.x), int(xfrm.off.y), int(xfrm.ext.cx), int(xfrm.ext.cy))


def _xml(shape) -> bytes:
    return etree.tostring(shape._element)


def _pic(prs):
    return next(shape for shape in prs.slides[0].shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE)


def _reopen(prs, tmp_path):
    path = tmp_path / "out.pptx"
    prs.save(str(path))
    return Presentation(str(path))


def _mask_as_freeform(pic) -> None:
    spPr = _spPr(pic)
    spPr.remove(spPr.prstGeom)
    spPr.insert(1, parse_xml(CUST_GEOM_XML))


@pytest.fixture()
def deck():
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(io.BytesIO(_png()), *FRAME).name = "Pic"
    slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(1000000), Emu(1000000), Emu(2000000), Emu(1000000)).name = "Box"
    return prs


class TestCrop:
    def test_partial_crop_writes_src_rect_and_keeps_frame(self, deck, tmp_path):
        pic = _pic(deck)
        result = picture_edit.edit_picture(pic, crop={"left": 0.1, "top": 0.2})
        assert dict(_srcRect(pic).attrib) == {"l": "10000", "t": "20000"}
        assert _tags(pic._element.blipFill) == ["blip", "srcRect", "stretch"]
        assert _frame(pic) == FRAME
        assert result["after"]["crop"] == {"left": 0.1, "top": 0.2, "right": 0.0, "bottom": 0.0}
        assert result["changed"] == ["crop"]
        assert result["summary"] == "已更新裁剪"
        reopened = _pic(_reopen(deck, tmp_path))
        assert (reopened.crop_left, reopened.crop_top, reopened.crop_right, reopened.crop_bottom) == (0.1, 0.2, 0.0, 0.0)
        assert _frame(reopened) == FRAME

    def test_omitted_keys_stay_unchanged(self, deck):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, crop={"left": 0.1, "right": 0.2})
        result = picture_edit.edit_picture(pic, crop={"top": 0.05})
        assert result["after"]["crop"] == {"left": 0.1, "top": 0.05, "right": 0.2, "bottom": 0.0}
        assert dict(_srcRect(pic).attrib) == {"l": "10000", "t": "5000", "r": "20000"}

    def test_all_four_sides(self, deck):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, crop={"left": 0.1, "top": 0.2, "right": 0.3, "bottom": 0.4})
        assert dict(_srcRect(pic).attrib) == {"l": "10000", "t": "20000", "r": "30000", "b": "40000"}

    def test_zero_removes_attribute_and_empty_src_rect(self, deck, tmp_path):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, crop={"left": 0.3})
        result = picture_edit.edit_picture(pic, crop={"left": 0})
        assert _srcRect(pic) is None
        assert result["after"]["crop"] == ZERO_CROP
        reopened = _pic(_reopen(deck, tmp_path))
        assert reopened.crop_left == 0.0
        assert _frame(reopened) == FRAME

    def test_same_values_report_no_change(self, deck):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, crop={"left": 0.3})
        result = picture_edit.edit_picture(pic, crop={"left": 0.3, "top": 0})
        assert result["changed"] == []
        assert result["summary"] == "图片已是目标状态，未发生变化"

    def test_sum_is_checked_against_values_already_set(self, deck):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, crop={"left": 0.5})
        with pytest.raises(ValueError, match=PREFIX + re.escape("左右裁剪合计须小于 0.98（当前 0.5 + 0.49）")):
            picture_edit.edit_picture(pic, crop={"right": 0.49})
        assert dict(_srcRect(pic).attrib) == {"l": "50000"}

    @pytest.mark.parametrize("crop, message", [
        ({"left": 0.5, "right": 0.5}, "左右裁剪合计须小于 0.98（当前 0.5 + 0.5）"),
        ({"left": 0.49, "right": 0.49}, "左右裁剪合计须小于 0.98"),
        ({"top": 0.7, "bottom": 0.3}, "上下裁剪合计须小于 0.98（当前 0.7 + 0.3）"),
        (0.5, "crop 格式无效"),
        ([0.1, 0, 0, 0], "crop 格式无效"),
        ({}, "crop 不能为空"),
        ({"foo": 0.1}, "crop 含未知字段：foo"),
        ({"left": 0.96}, "crop.left 超出范围（0..0.95）：0.96"),
        ({"bottom": -0.1}, "crop.bottom 超出范围（0..0.95）：-0.1"),
        ({"top": "abc"}, "crop.top 须为数字"),
        ({"right": True}, "crop.right 须为数字"),
        ({"left": None}, "crop.left 须为数字"),
    ])
    def test_invalid_crop_rejected_before_any_change(self, deck, crop, message):
        pic = _pic(deck)
        before = _xml(pic)
        with pytest.raises(ValueError, match=PREFIX + re.escape(message)):
            picture_edit.edit_picture(pic, crop=crop)
        assert _xml(pic) == before


class TestRounded:
    def test_rounded_sets_round_rect_adj(self, deck, tmp_path):
        pic = _pic(deck)
        result = picture_edit.edit_picture(pic, rounded=0.25)
        prstGeom = _spPr(pic).prstGeom
        assert prstGeom.get("prst") == "roundRect"
        assert prstGeom.xpath("./a:avLst/a:gd/@name") == ["adj"]
        assert prstGeom.xpath("./a:avLst/a:gd/@fmla") == ["val 25000"]
        assert _frame(pic) == FRAME
        assert (result["before"]["rounded"], result["after"]["rounded"]) == (0.0, 0.25)
        reopened = _pic(_reopen(deck, tmp_path))
        assert reopened.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE
        assert reopened._element.spPr.xpath("./a:prstGeom/a:avLst/a:gd/@fmla") == ["val 25000"]

    @pytest.mark.parametrize("fraction, expected", [(0.05, "val 5000"), (0.5, "val 50000"), (0.333, "val 33300")])
    def test_adj_is_fraction_times_100000(self, deck, fraction, expected):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, rounded=fraction)
        assert _spPr(pic).xpath("./a:prstGeom/a:avLst/a:gd/@fmla") == [expected]

    def test_zero_goes_back_to_rect(self, deck, tmp_path):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, rounded=0.2)
        result = picture_edit.edit_picture(pic, rounded=0)
        assert _spPr(pic).prstGeom.get("prst") == "rect"
        assert len(_spPr(pic).prstGeom.avLst) == 0
        assert _pic(_reopen(deck, tmp_path)).auto_shape_type == MSO_SHAPE.RECTANGLE
        assert result["changed"] == ["rounded"]

    @pytest.mark.parametrize("value", [0.2, 0])
    def test_other_preset_masks_rejected(self, deck, value):
        pic = _pic(deck)
        _spPr(pic).prstGeom.set("prst", "ellipse")
        assert picture_edit.get_picture_info(pic)["rounded"] == 0.0
        with pytest.raises(ValueError, match="^edit_picture: 只有矩形类形状可设圆角$"):
            picture_edit.edit_picture(pic, rounded=value)
        assert _spPr(pic).prstGeom.get("prst") == "ellipse"

    def test_freeform_mask_rejected(self, deck):
        pic = _pic(deck)
        _mask_as_freeform(pic)
        assert picture_edit.get_picture_info(pic)["rounded"] is None
        before = _xml(pic)
        with pytest.raises(ValueError, match="^edit_picture: 只有矩形类形状可设圆角$"):
            picture_edit.edit_picture(pic, rounded=0.2)
        assert _xml(pic) == before

    @pytest.mark.parametrize("value, message", [
        (0.51, "rounded 超出范围（0..0.5）：0.51"),
        (-0.1, "rounded 超出范围（0..0.5）：-0.1"),
        ("abc", "rounded 须为数字"),
        (True, "rounded 须为数字"),
    ])
    def test_invalid_radius_rejected_before_any_change(self, deck, value, message):
        pic = _pic(deck)
        before = _xml(pic)
        with pytest.raises(ValueError, match=PREFIX + re.escape(message)):
            picture_edit.edit_picture(pic, rounded=value)
        assert _xml(pic) == before


class TestBorder:
    def test_border_color_width_alpha_after_geometry(self, deck, tmp_path):
        pic = _pic(deck)
        result = picture_edit.edit_picture(pic, border={"color": "#FFFFFF", "width_pt": 2, "alpha": 0.5})
        spPr = _spPr(pic)
        assert _tags(spPr) == ["xfrm", "prstGeom", "ln"]
        assert spPr.xpath("./a:ln/@w") == ["25400"]
        assert spPr.xpath("./a:ln/a:solidFill/a:srgbClr/@val") == ["FFFFFF"]
        assert spPr.xpath("./a:ln/a:solidFill/a:srgbClr/a:alpha/@val") == ["50000"]
        assert _frame(pic) == FRAME
        reopened = _pic(_reopen(deck, tmp_path))
        assert reopened.line.width == Pt(2)
        assert str(reopened.line.color.rgb) == "FFFFFF"
        assert result["after"]["border"] == {"color": "FFFFFF", "width_pt": 2.0, "alpha": 0.5}
        assert result["summary"] == "已更新边框"

    def test_border_dash(self, deck):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, border={"color": "FF0000", "dash": "sysDot"})
        assert _spPr(pic).xpath("./a:ln/a:prstDash/@val") == ["sysDot"]
        assert picture_edit.get_picture_info(pic)["border"]["dash"] == "sysDot"

    def test_border_none_writes_no_fill_line(self, deck, tmp_path):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, border={"color": "FF0000", "width_pt": 3})
        result = picture_edit.edit_picture(pic, border={"none": True})
        assert _tags(_spPr(pic).ln) == ["noFill"]
        assert _pic(_reopen(deck, tmp_path)).line.fill.type == MSO_FILL.BACKGROUND
        assert result["after"]["border"] == {"none": True}
        assert result["changed"] == ["border"]

    def test_border_patch_only_given_keys(self, deck):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, border={"color": "FF0000", "width_pt": 3})
        result = picture_edit.edit_picture(pic, border={"width_pt": 1})
        assert result["after"]["border"] == {"color": "FF0000", "width_pt": 1.0}

    def test_bare_hex_string_is_color_shorthand(self, deck):
        pic = _pic(deck)
        assert picture_edit.edit_picture(pic, border="ff0000")["after"]["border"] == {"color": "FF0000"}

    @pytest.mark.parametrize("border, message", [
        (123, "border 格式无效"),
        ("ZZZ", "border.color 颜色格式无效"),
        ({}, "border 需至少包含 color / width_pt / dash 之一"),
        ({"alpha": 0.5}, "border.alpha 需与 color 一起给出"),
        ({"width_pt": 500}, "border.width_pt 超出范围（0..100）：500"),
        ({"color": "FF0000", "dash": "wavy"}, "border.dash 虚线样式无效：wavy"),
        ({"none": "yes"}, "border.none 须为布尔值"),
        ({"color": "FF0000", "foo": 1}, "border 含未知字段：foo"),
    ])
    def test_invalid_border_rejected_before_any_change(self, deck, border, message):
        pic = _pic(deck)
        before = _xml(pic)
        with pytest.raises(ValueError, match=PREFIX + re.escape(message)):
            picture_edit.edit_picture(pic, border=border)
        assert _xml(pic) == before


class TestReset:
    def test_reset_restores_defaults_and_keeps_frame(self, deck, tmp_path):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, crop={"left": 0.1}, rounded=0.2, border={"color": "FF0000", "width_pt": 3})
        result = picture_edit.edit_picture(pic, reset=True)
        assert _srcRect(pic) is None
        assert _spPr(pic).prstGeom.get("prst") == "rect"
        assert len(_spPr(pic).prstGeom.avLst) == 0
        assert _tags(_spPr(pic).ln) == ["noFill"]
        assert _frame(pic) == FRAME
        assert result["changed"] == ["crop", "rounded", "border"]
        assert result["summary"] == "已重置图片：裁剪、圆角、边框恢复默认"
        reopened = _pic(_reopen(deck, tmp_path))
        assert (reopened.crop_left, reopened.crop_top, reopened.crop_right, reopened.crop_bottom) == (0.0, 0.0, 0.0, 0.0)
        assert reopened.auto_shape_type == MSO_SHAPE.RECTANGLE
        assert reopened.line.fill.type == MSO_FILL.BACKGROUND
        assert _frame(reopened) == FRAME

    def test_reset_ignores_other_arguments(self, deck):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, rounded=0.3)
        result = picture_edit.edit_picture(pic, reset=True, crop={"left": 5}, rounded="bad", border="bad")
        assert result["after"]["crop"] == ZERO_CROP
        assert _spPr(pic).prstGeom.get("prst") == "rect"

    def test_reset_is_idempotent(self, deck, tmp_path):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, crop={"top": 0.1}, border={"color": "00FF00"})
        picture_edit.edit_picture(pic, reset=True)
        snapshot = _xml(pic)
        result = picture_edit.edit_picture(pic, reset=True)
        assert result["changed"] == []
        assert result["summary"] == "图片已是默认状态，未发生变化"
        assert _xml(pic) == snapshot
        assert picture_edit.edit_picture(_pic(_reopen(deck, tmp_path)), reset=True)["changed"] == []

    def test_reset_on_fresh_picture_changes_nothing_visible(self, deck):
        result = picture_edit.edit_picture(_pic(deck), reset=True)
        assert result["changed"] == []
        assert result["after"] == {
            "crop": ZERO_CROP, "rounded": 0.0, "border": {"none": True},
            "width_emu": 1600000, "height_emu": 960000, "image_size_px": [40, 24],
        }

    @pytest.mark.parametrize("mask", ["ellipse", "custGeom"])
    def test_reset_drops_non_rect_masks(self, deck, tmp_path, mask):
        pic = _pic(deck)
        _mask_as_freeform(pic) if mask == "custGeom" else _spPr(pic).prstGeom.set("prst", mask)
        result = picture_edit.edit_picture(pic, reset=True)
        assert _spPr(pic).custGeom is None
        assert _spPr(pic).prstGeom.get("prst") == "rect"
        assert result["changed"] == ["rounded"]
        assert _pic(_reopen(deck, tmp_path)).auto_shape_type == MSO_SHAPE.RECTANGLE

    def test_reset_reports_border_only_when_one_was_visible(self, deck):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, border={"none": True})
        assert "border" not in picture_edit.edit_picture(pic, reset=True)["changed"]
        picture_edit.edit_picture(pic, border={"color": "FF0000"})
        assert picture_edit.edit_picture(pic, reset=True)["changed"] == ["border"]


class TestContract:
    @pytest.mark.parametrize("target", ["Box", None, "Pic", {"crop": {}}])
    def test_non_picture_rejected(self, deck, target):
        with pytest.raises(ValueError, match=PREFIX + "目标不是图片"):
            picture_edit.edit_picture(target, reset=True)

    def test_other_shape_types_rejected(self, deck):
        deck.slides[0].shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Emu(1), Emu(1), Emu(2), Emu(2))
        for shape in deck.slides[0].shapes:
            if shape.shape_type != MSO_SHAPE_TYPE.PICTURE:
                with pytest.raises(ValueError, match=PREFIX + "目标不是图片"):
                    picture_edit.edit_picture(shape, rounded=0.2)
                with pytest.raises(ValueError, match="^get_picture_info: 目标不是图片$"):
                    picture_edit.get_picture_info(shape)

    def test_no_argument_rejected(self, deck):
        with pytest.raises(ValueError, match=PREFIX + "至少提供一个修改参数"):
            picture_edit.edit_picture(_pic(deck))

    def test_all_arguments_validated_before_any_change(self, deck):
        pic = _pic(deck)
        before = _xml(pic)
        with pytest.raises(ValueError, match=PREFIX + "crop.left 超出范围"):
            picture_edit.edit_picture(pic, crop={"left": 2}, rounded=0.3, border={"color": "FF0000"})
        assert _xml(pic) == before

    def test_get_picture_info(self, deck):
        pic = _pic(deck)
        info = picture_edit.get_picture_info(pic)
        assert info == {
            "crop": ZERO_CROP, "rounded": 0.0, "border": None,
            "width_emu": 1600000, "height_emu": 960000, "image_size_px": [40, 24],
        }
        assert json.loads(json.dumps(info)) == info

    def test_image_size_px_follows_embedded_bitmap(self, deck):
        deck.slides[0].shapes.add_picture(io.BytesIO(_png(64, 48)), Emu(1), Emu(1), Emu(100), Emu(100))
        big = next(s for s in deck.slides[0].shapes if s.shape_type == MSO_SHAPE_TYPE.PICTURE and s.width == 100)
        info = picture_edit.get_picture_info(big)
        assert (info["image_size_px"], info["width_emu"], info["height_emu"]) == ([64, 48], 100, 100)

    def test_result_is_plain_json(self, deck):
        result = picture_edit.edit_picture(_pic(deck), crop={"left": 0.1}, rounded=0.2, border={"color": "FF0000"})
        assert result["changed"] == ["crop", "rounded", "border"]
        assert result["summary"] == "已更新裁剪、圆角、边框"
        assert json.loads(json.dumps(result, ensure_ascii=False)) == result

    def test_placeholder_picture_inherits_frame_and_stays_unpinned(self, deck, tmp_path):
        layout = next(
            l for l in deck.slide_layouts
            if any(ph.placeholder_format.type == PP_PLACEHOLDER.PICTURE for ph in l.placeholders)
        )
        slide = deck.slides.add_slide(layout)
        placeholder = next(ph for ph in slide.placeholders if ph.placeholder_format.type == PP_PLACEHOLDER.PICTURE)
        idx = placeholder.placeholder_format.idx
        pic = placeholder.insert_picture(io.BytesIO(_png()))
        assert isinstance(pic, Picture) and pic._element.xfrm is None
        inherited_width = layout.placeholders[idx].width
        assert picture_edit.get_picture_info(pic)["width_emu"] == inherited_width
        result = picture_edit.edit_picture(pic, rounded=0.3, border={"color": "FF0000"}, crop={"left": 0.05})
        assert pic._element.xfrm is None
        assert _tags(_spPr(pic)) == ["prstGeom", "ln"]
        assert result["changed"] == ["crop", "rounded", "border"]
        reopened = next(ph for ph in _reopen(deck, tmp_path).slides[1].placeholders if ph.placeholder_format.idx == idx)
        assert isinstance(reopened, Picture)
        assert (reopened.crop_left, reopened.width, reopened.auto_shape_type) == (0.05, inherited_width, MSO_SHAPE.ROUNDED_RECTANGLE)

    def test_reads_match_shape_style_module(self, deck):
        pic = _pic(deck)
        picture_edit.edit_picture(pic, rounded=0.3, border={"color": "FF0000", "width_pt": 1.5})
        style = shape_style.get_shape_style(pic)
        info = picture_edit.get_picture_info(pic)
        assert style["corner_radius"] == info["rounded"] == 0.3
        assert style["line"] == info["border"] == {"color": "FF0000", "width_pt": 1.5}
