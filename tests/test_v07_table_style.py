"""v0.7 表格样式引擎：预设 / 显式参数 → 单元格级 OOXML。

断言都落在存盘重开后的文件和 XML 上：样式仍在、a:tcPr 子元素顺序合法（PowerPoint 不报修复）、
合并单元格只动原点、重复应用结果稳定、非法输入不留半成品。
"""
from __future__ import annotations

import json

import pytest
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu

from services.table_style import TABLE_PRESETS, get_table_style, style_table

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
# a:tcPr 子元素在 ECMA-376 里的合法先后顺序
TCPR_ORDER = ("lnL", "lnR", "lnT", "lnB", "lnTlToBr", "lnBlToTr", "cell3D", "noFill", "solidFill",
              "gradFill", "blipFill", "pattFill", "grpFill", "headers", "extLst")
ALL_NONE = {side: "none" for side in "LRTB"}


def _deck(rows: int = 4, cols: int = 3, merges=()):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    gfx = slide.shapes.add_table(rows, cols, Emu(1000000), Emu(1000000), Emu(6000000), Emu(3000000))
    table = gfx.table
    for r in range(rows):
        for c in range(cols):
            table.cell(r, c).text = f"R{r}C{c}"
    for (r1, c1), (r2, c2) in merges:
        table.cell(r1, c1).merge(table.cell(r2, c2))
    return prs, table


def _reopen(prs, tmp_path, name: str = "styled.pptx"):
    path = tmp_path / name
    prs.save(str(path))
    return Presentation(str(path)).slides[0].shapes[0].table


def _cell_children(table, r, c):
    """[(localname, element)]：该格 a:tcPr 的直接子元素。"""
    tcPr = table.cell(r, c)._tc.find(A + "tcPr")
    return [(etree.QName(ch).localname, ch) for ch in tcPr] if tcPr is not None else []


def _assert_schema_order(table):
    for row in table.rows:
        for cell in row.cells:
            tcPr = cell._tc.find(A + "tcPr")
            names = [etree.QName(ch).localname for ch in tcPr] if tcPr is not None else []
            indexes = [TCPR_ORDER.index(name) for name in names]
            assert indexes == sorted(indexes), cell._tc.xml


def _color_of(fill):
    """a:solidFill 的颜色："RRGGBB" 或 ("scheme", val, {变换: 值})。"""
    clr = fill[0]
    if clr.tag == A + "srgbClr":
        return clr.get("val")
    mods = {etree.QName(ch).localname: ch.get("val") for ch in clr}
    return ("scheme", clr.get("val"), mods)


def _fill_of(table, r, c):
    """("solidFill", 颜色) / ("noFill", None) / None。"""
    for name, elm in _cell_children(table, r, c):
        if name == "noFill":
            return ("noFill", None)
        if name == "solidFill":
            return ("solidFill", _color_of(elm))
    return None


def _lines_of(table, r, c):
    """{"L": ("9525", 颜色) | "none" | None, "R": .., "T": .., "B": ..}。"""
    out = {}
    for name, elm in _cell_children(table, r, c):
        if name in ("lnL", "lnR", "lnT", "lnB"):
            if elm.find(A + "noFill") is not None:
                out[name[-1]] = "none"
            else:
                out[name[-1]] = (elm.get("w"), _color_of(elm.find(A + "solidFill")))
    return {side: out.get(side) for side in "LRTB"}


def _runs(table, r, c):
    return table.cell(r, c)._tc.find(A + "txBody").findall(".//" + A + "r")


def _tblpr(table):
    return table._tbl.tblPr


# ---------- 预设 ----------


class TestPresets:
    @pytest.mark.parametrize("preset", sorted(TABLE_PRESETS))
    def test_every_preset_reopens_in_schema_order(self, tmp_path, preset):
        prs, table = _deck()
        result = style_table(table, preset=preset)
        reopened = _reopen(prs, tmp_path)
        _assert_schema_order(reopened)
        assert get_table_style(reopened) == result["after"]
        json.dumps(result)

    def test_preset_names(self):
        assert sorted(TABLE_PRESETS) == [
            "dark_header", "header_band", "header_only", "minimal", "plain_grid", "zebra",
        ]

    def test_header_band(self, tmp_path):
        prs, table = _deck()
        style_table(table, preset="header_band")
        t = _reopen(prs, tmp_path)
        assert _fill_of(t, 0, 0) == ("solidFill", ("scheme", "accent1", {}))
        assert _fill_of(t, 1, 0) == ("solidFill", ("scheme", "accent1", {"tint": "88000"}))
        assert _fill_of(t, 3, 2) == _fill_of(t, 1, 0)
        assert _fill_of(t, 2, 1) is None, "偶数表体行不填"
        for r in range(4):
            for c in range(3):
                assert _lines_of(t, r, c) == ALL_NONE
        header_run = _runs(t, 0, 2)[0]
        rPr = header_run.find(A + "rPr")
        assert rPr.get("b") == "1"
        assert rPr.find(A + "solidFill")[0].get("val") == "FFFFFF"
        assert _runs(t, 1, 0)[0].find(A + "rPr") is None, "表体文字不动"
        assert _tblpr(t).get("firstRow") == "1" and _tblpr(t).get("bandRow") == "1"

    def test_header_only_leaves_body_untouched(self, tmp_path):
        prs, table = _deck()
        style_table(table, preset="header_only")
        t = _reopen(prs, tmp_path)
        assert _fill_of(t, 0, 1) == ("solidFill", ("scheme", "accent1", {}))
        for r in range(1, 4):
            for c in range(3):
                assert _fill_of(t, r, c) is None
                assert _lines_of(t, r, c) == {side: None for side in "LRTB"}
                assert _runs(t, r, c)[0].find(A + "rPr") is None
        assert _runs(t, 0, 0)[0].find(A + "rPr").find(A + "solidFill")[0].get("val") == "FFFFFF"

    def test_plain_grid(self, tmp_path):
        prs, table = _deck()
        result = style_table(table, preset="plain_grid")
        t = _reopen(prs, tmp_path)
        for r in range(4):
            for c in range(3):
                assert _lines_of(t, r, c) == {side: ("9525", "BFBFBF") for side in "LRTB"}
                assert _fill_of(t, r, c) is None
        assert result["changed"] == ["border"]
        assert result["cells_styled"] == 12

    def test_zebra(self, tmp_path):
        prs, table = _deck()
        style_table(table, preset="zebra")
        t = _reopen(prs, tmp_path)
        assert _fill_of(t, 0, 0) == ("solidFill", "1F2937")
        assert _fill_of(t, 1, 2) == ("solidFill", "F3F4F6")
        assert _fill_of(t, 3, 0) == ("solidFill", "F3F4F6")
        assert _fill_of(t, 2, 0) is None
        assert _runs(t, 0, 0)[0].find(A + "rPr").find(A + "solidFill")[0].get("val") == "FFFFFF"
        assert _lines_of(t, 2, 1) == {side: ("6350", "E5E7EB") for side in "LRTB"}

    def test_minimal(self, tmp_path):
        prs, table = _deck()
        style_table(table, preset="minimal")
        t = _reopen(prs, tmp_path)
        for r in range(4):
            for c in range(3):
                assert _fill_of(t, r, c) == ("noFill", None)
        assert _lines_of(t, 0, 1) == {"L": "none", "R": "none", "T": "none",
                                      "B": ("19050", ("scheme", "accent1", {}))}
        for c in range(3):
            assert _lines_of(t, 2, c) == ALL_NONE
        assert _tblpr(t).get("bandRow") is None, "显式关闭斑马纹 → bandRow 移除"
        assert _tblpr(t).get("firstRow") == "1"

    def test_dark_header(self, tmp_path):
        prs, table = _deck()
        style_table(table, preset="dark_header")
        t = _reopen(prs, tmp_path)
        assert _fill_of(t, 0, 0) == ("solidFill", "1A1A2E")
        assert _fill_of(t, 1, 1) == ("solidFill", "F3F4F6")
        assert _fill_of(t, 2, 1) == ("solidFill", "FFFFFF")
        assert _lines_of(t, 1, 0) == {side: ("6350", "E5E7EB") for side in "LRTB"}
        assert get_table_style(t)["body_fill"] == "FFFFFF"


# ---------- 显式参数 ----------


class TestExplicitArguments:
    def test_explicit_overrides_preset(self, tmp_path):
        prs, table = _deck()
        style_table(table, preset="zebra", header_fill="#FF0000", band_fill={"none": True})
        t = _reopen(prs, tmp_path)
        assert _fill_of(t, 0, 0) == ("solidFill", "FF0000")
        assert _fill_of(t, 1, 0) == ("noFill", None), "none = 写 a:noFill 而不是跳过"
        assert _lines_of(t, 1, 0) == {side: ("6350", "E5E7EB") for side in "LRTB"}, "预设其余部分保留"

    def test_scheme_color_with_alpha(self, tmp_path):
        prs, table = _deck()
        style_table(table, body_fill={"type": "scheme", "value": "ACCENT2", "alpha": 0.5})
        t = _reopen(prs, tmp_path)
        assert _fill_of(t, 2, 0) == ("solidFill", ("scheme", "accent2", {"alpha": "50000"}))
        assert get_table_style(t)["body_fill"] == {"type": "scheme", "value": "accent2", "alpha": 0.5}

    def test_rgb_dict_color(self, tmp_path):
        prs, table = _deck()
        style_table(table, header_fill={"type": "rgb", "value": "00ff00"})
        assert _fill_of(_reopen(prs, tmp_path), 0, 0) == ("solidFill", "00FF00")

    def test_border_applies_to_every_side_of_every_cell(self, tmp_path):
        prs, table = _deck()
        style_table(table, border={"color": {"type": "scheme", "value": "accent1"}, "width_pt": 2})
        t = _reopen(prs, tmp_path)
        for r in range(4):
            for c in range(3):
                assert _lines_of(t, r, c) == {
                    side: ("25400", ("scheme", "accent1", {})) for side in "LRTB"
                }
        assert get_table_style(t)["border"] == {
            "color": {"type": "scheme", "value": "accent1"}, "width_pt": 2.0,
        }

    def test_border_none_string(self, tmp_path):
        prs, table = _deck(2, 2)
        style_table(table, border="none")
        t = _reopen(prs, tmp_path)
        assert _lines_of(t, 1, 1) == ALL_NONE

    def test_band_false_fills_all_body_rows_and_clears_flag(self, tmp_path):
        prs, table = _deck()
        style_table(table, preset="zebra")
        result = style_table(table, preset="zebra", band=False, body_fill="FFFFFF")
        t = _reopen(prs, tmp_path)
        for r in range(1, 4):
            assert _fill_of(t, r, 0) == ("solidFill", "FFFFFF")
        assert _tblpr(t).get("bandRow") is None
        assert "band" in result["changed"]

    def test_band_fill_implies_banding(self, tmp_path):
        prs, table = _deck()
        result = style_table(table, band_fill="EEEEEE")
        t = _reopen(prs, tmp_path)
        assert _fill_of(t, 1, 0) == ("solidFill", "EEEEEE")
        assert _fill_of(t, 2, 0) is None
        assert result["after"]["band"] is True and _tblpr(t).get("bandRow") == "1"

    def test_body_fill_without_band_covers_body(self, tmp_path):
        prs, table = _deck()
        style_table(table, body_fill="F9FAFB")
        t = _reopen(prs, tmp_path)
        for r in range(1, 4):
            assert _fill_of(t, r, 1) == ("solidFill", "F9FAFB")
        assert _fill_of(t, 0, 1) is None
        assert _runs(t, 0, 0)[0].find(A + "rPr") is None, "没要求表头文字样式就不留空 rPr"

    def test_first_col_flag(self, tmp_path):
        prs, table = _deck()
        style_table(table, first_col=True)
        assert _tblpr(_reopen(prs, tmp_path, "on.pptx")).get("firstCol") == "1"
        style_table(table, first_col=False)
        assert _tblpr(_reopen(prs, tmp_path, "off.pptx")).get("firstCol") is None

    def test_bold_false_and_text_color_none(self, tmp_path):
        prs, table = _deck()
        style_table(table, preset="zebra")
        style_table(table, bold_header=False, header_text_color="none")
        t = _reopen(prs, tmp_path)
        rPr = _runs(t, 0, 0)[0].find(A + "rPr")
        assert rPr.get("b") == "0"
        assert rPr.find(A + "solidFill") is None, "文字颜色 none = 删掉显式颜色（继承），不是 noFill"
        style = get_table_style(t)
        assert style["bold_header"] is False and style["header_text_color"] is None

    def test_header_text_color_only_touches_existing_runs(self, tmp_path):
        prs, table = _deck(2, 2)
        table.cell(0, 1).text = ""          # 空段落：没有 run 可承载
        table.cell(0, 0).text_frame.add_paragraph()  # 第二段为空
        style_table(table, header_text_color="FF0000")
        t = _reopen(prs, tmp_path)
        assert [len(_runs(t, 0, c)) for c in range(2)] == [1, 0]
        assert _runs(t, 0, 0)[0].find(A + "rPr").find(A + "solidFill")[0].get("val") == "FF0000"
        assert len(t.cell(0, 0).text_frame.paragraphs) == 2, "段落结构不变"

    def test_no_arguments_is_a_noop(self):
        prs, table = _deck()
        xml = etree.tostring(table._tbl)
        result = style_table(table)
        assert etree.tostring(table._tbl) == xml
        assert result["changed"] == [] and result["cells_styled"] == 0

    def test_result_shape(self):
        prs, table = _deck()
        result = style_table(table, preset="plain_grid")
        assert set(result) == {"before", "after", "changed", "cells_styled", "summary"}
        assert set(result["after"]) == {
            "rows", "cols", "header_fill", "header_text_color", "body_fill", "band_fill", "band",
            "bold_header", "border", "first_row", "first_col",
        }
        assert result["after"]["rows"] == 4 and result["after"]["cols"] == 3
        assert "plain_grid" in result["summary"] and "12" in result["summary"]
        assert json.dumps(result), "可 JSON 序列化"

    def test_fresh_table_reports_no_explicit_values(self):
        _prs, table = _deck()
        style = get_table_style(table)
        assert style == {
            "rows": 4, "cols": 3, "header_fill": None, "header_text_color": None, "body_fill": None,
            "band_fill": None, "band": True, "bold_header": None, "border": None,
            "first_row": True, "first_col": False,
        }


# ---------- 校验 ----------


class TestValidation:
    @pytest.mark.parametrize("bad", [None, "table", 7, object(), Presentation()])
    def test_rejects_non_table(self, bad):
        with pytest.raises(ValueError, match=r"^style_table: 不是表格"):
            style_table(bad, preset="zebra")
        with pytest.raises(ValueError, match=r"^get_table_style: 不是表格"):
            get_table_style(bad)

    def test_unknown_preset_lists_valid_names(self):
        _prs, table = _deck()
        with pytest.raises(ValueError, match=r"^style_table: 未知预设") as info:
            style_table(table, preset="rainbow")
        for name in TABLE_PRESETS:
            assert name in str(info.value)

    @pytest.mark.parametrize("bad", [
        "FFF", "GGGGGG", "#12345", "red", 123, ["FFFFFF"],
        {"type": "pantone", "value": "x"}, {"type": "scheme", "value": "accent9"},
        {"type": "scheme", "value": "accent1", "tint": 88},
        {"type": "scheme", "value": "accent1", "alpha": -0.5},
        {"type": "scheme", "value": "accent1", "tint": "0.5"},
        {"type": "rgb", "value": "zzzzzz"}, {"none": "yes"},
    ])
    @pytest.mark.parametrize("key", ["header_fill", "body_fill", "band_fill", "header_text_color"])
    def test_bad_color(self, key, bad):
        _prs, table = _deck()
        with pytest.raises(ValueError, match=r"^style_table: " + key):
            style_table(table, **{key: bad})

    @pytest.mark.parametrize("bad", [
        "red", 5, [], {}, {"width_pt": 1}, {"color": "magenta"},
        {"color": "FF0000", "width_pt": 0}, {"color": "FF0000", "width_pt": 13},
        {"color": "FF0000", "width_pt": "1"}, {"color": "FF0000", "width_pt": True}, {"none": False},
    ])
    def test_bad_border(self, bad):
        _prs, table = _deck()
        with pytest.raises(ValueError, match=r"^style_table: border"):
            style_table(table, border=bad)

    @pytest.mark.parametrize("key, value", [
        ("band", "yes"), ("bold_header", 1), ("first_col", "true"), ("band", 0),
    ])
    def test_bad_bool(self, key, value):
        _prs, table = _deck()
        with pytest.raises(ValueError, match=f"^style_table: {key} 必须是布尔值"):
            style_table(table, **{key: value})

    def test_invalid_input_leaves_table_untouched(self):
        _prs, table = _deck()
        before = etree.tostring(table._tbl)
        with pytest.raises(ValueError):
            style_table(table, preset="zebra", border={"color": "FF0000", "width_pt": 99})
        with pytest.raises(ValueError):
            style_table(table, header_fill="1F2937", band="on")
        assert etree.tostring(table._tbl) == before, "校验先于写入，不留半套样式"


# ---------- 合并单元格 ----------


class TestMergedCells:
    def test_only_origin_cells_are_styled(self, tmp_path):
        prs, table = _deck(merges=(((1, 1), (1, 2)), ((0, 0), (1, 0))))
        result = style_table(table, preset="zebra")
        assert result["cells_styled"] == 10, "12 格减去 2 个被覆盖的格子"
        for r, c in ((1, 2), (1, 0)):
            assert _cell_children(table, r, c) == []
        t = _reopen(prs, tmp_path)
        assert _fill_of(t, 1, 1) == ("solidFill", "F3F4F6"), "横向合并原点在奇数行 → 斑马纹"
        assert _fill_of(t, 0, 0) == ("solidFill", "1F2937"), "纵向合并原点在第 0 行 → 表头"
        assert _cell_children(t, 1, 2) == [] and _cell_children(t, 1, 0) == []
        assert _lines_of(t, 1, 1) == {side: ("6350", "E5E7EB") for side in "LRTB"}
        _assert_schema_order(t)
        style = get_table_style(t)
        assert style["band_fill"] == "F3F4F6" and style["header_fill"] == "1F2937"

    def test_merged_block_counts_origin_once(self):
        _prs, table = _deck(4, 4, merges=(((1, 0), (2, 3)),))
        result = style_table(table, preset="plain_grid")
        assert result["cells_styled"] == 16 - 7, "2×4 合并块只算原点一格"
        assert _lines_of(table, 1, 0) == {side: ("9525", "BFBFBF") for side in "LRTB"}
        for r, c in [(1, 1), (1, 2), (1, 3), (2, 0), (2, 1), (2, 2), (2, 3)]:
            assert _cell_children(table, r, c) == []

    def test_demo_fixture_table(self, demo_pptx, tmp_path):
        """conftest 的 3×3 演示表格（(1,1)-(1,2) 合并）：套 dark_header 后重开仍正确。"""
        prs = Presentation(str(demo_pptx))
        table = prs.slides[1].shapes[0].table
        result = style_table(table, preset="dark_header")
        out = tmp_path / "demo-styled.pptx"
        prs.save(str(out))
        t = Presentation(str(out)).slides[1].shapes[0].table
        assert result["cells_styled"] == 8
        assert _fill_of(t, 0, 0) == ("solidFill", "1A1A2E")
        assert _fill_of(t, 1, 0) == ("solidFill", "F3F4F6")
        assert _fill_of(t, 1, 1) == ("solidFill", "F3F4F6")
        assert _fill_of(t, 2, 0) == ("solidFill", "FFFFFF")
        assert _cell_children(t, 1, 2) == []
        assert t.cell(1, 1).text == "200 万" and t.cell(0, 0).text == "项目", "文字内容不变"


# ---------- 稳定性 ----------


class TestStability:
    def test_applying_twice_is_idempotent(self):
        prs, table = _deck()
        first = style_table(table, preset="dark_header")
        xml = etree.tostring(table._tbl)
        second = style_table(table, preset="dark_header")
        assert etree.tostring(table._tbl) == xml
        assert second["changed"] == []
        assert second["before"] == second["after"] == first["after"]

    @pytest.mark.parametrize("preset", sorted(TABLE_PRESETS))
    def test_every_preset_is_idempotent(self, preset):
        _prs, table = _deck(3, 3)
        style_table(table, preset=preset)
        xml = etree.tostring(table._tbl)
        assert style_table(table, preset=preset)["changed"] == []
        assert etree.tostring(table._tbl) == xml

    def test_lines_go_before_preexisting_fill_and_headers(self, tmp_path):
        prs, table = _deck(2, 2)
        cell = table.cell(1, 1)
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0x00, 0x70, 0xC0)      # python-pptx 先写了填充
        tcPr = cell._tc.get_or_add_tcPr()
        headers = etree.SubElement(tcPr, A + "headers")
        etree.SubElement(headers, A + "header")
        style_table(table, preset="plain_grid")
        t = _reopen(prs, tmp_path)
        assert [name for name, _ in _cell_children(t, 1, 1)] == [
            "lnL", "lnR", "lnT", "lnB", "solidFill", "headers",
        ]
        assert _fill_of(t, 1, 1) == ("solidFill", "0070C0"), "plain_grid 不动填充"
        assert t.cell(1, 1)._tc.find(A + "tcPr").find(A + "headers") is not None

    def test_switching_presets(self, tmp_path):
        prs, table = _deck()
        style_table(table, preset="minimal")
        style_table(table, preset="zebra")
        t = _reopen(prs, tmp_path, "zebra.pptx")
        assert _fill_of(t, 1, 0) == ("solidFill", "F3F4F6")
        assert _fill_of(t, 0, 0) == ("solidFill", "1F2937")
        assert _lines_of(t, 0, 0) == {side: ("6350", "E5E7EB") for side in "LRTB"}, "表头下边线被新边框覆盖"
        _assert_schema_order(t)
        style_table(table, preset="minimal")
        t = _reopen(prs, tmp_path, "minimal.pptx")
        assert _fill_of(t, 1, 0) == ("noFill", None)
        assert _lines_of(t, 0, 0) == {"L": "none", "R": "none", "T": "none",
                                      "B": ("19050", ("scheme", "accent1", {}))}

    def test_table_style_id_untouched(self, tmp_path):
        """只写属性，不碰 a:tblPr 的子元素。"""
        prs, table = _deck(2, 2)
        style_id = _tblpr(table).find(A + "tableStyleId").text
        style_table(table, preset="zebra", first_col=True)
        t = _reopen(prs, tmp_path)
        assert [etree.QName(ch).localname for ch in _tblpr(t)] == ["tableStyleId"]
        assert _tblpr(t).find(A + "tableStyleId").text == style_id
        assert dict(_tblpr(t).attrib) == {"firstRow": "1", "bandRow": "1", "firstCol": "1"}
