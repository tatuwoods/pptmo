"""v0.7 表格 → 原生图表：数值解析、方向判定、版面计算、注入式构建器契约。

几何与数据逻辑用假构建器（记录关键字参数 + 放一个文本框占位）验证，断言落在存盘重开的文件上；
另有一个测试直接用 edits._add_native_chart 证明关键字契约与真实构建器一致。
"""
from __future__ import annotations

import json
import math
import types

import pytest
from pptx import Presentation
from pptx.util import Emu

from services.chart_build import (
    CATEGORIES_FROM, DEFAULT_GAP_EMU, MIN_CHART_EMU, adapt_native_chart, chart_from_table,
    extract_series, parse_number,
)

SLIDE_W, SLIDE_H = 12192000, 6858000
LEFT, TOP, WIDTH, HEIGHT = 600000, 600000, 5000000, 2500000
RIGHT_OF_TABLE = {"x": LEFT + WIDTH + DEFAULT_GAP_EMU, "y": TOP, "w": WIDTH, "h": HEIGHT}
BELOW_TABLE = {"x": LEFT, "y": TOP + HEIGHT + DEFAULT_GAP_EMU, "w": WIDTH, "h": HEIGHT}
TABLE_FRAME = {"x": LEFT, "y": TOP, "w": WIDTH, "h": HEIGHT}
SALES = [["产品", "Q1", "Q2"], ["A", 1, 2], ["B", 3, 4]]


def _deck(rows, left=LEFT, top=TOP, width=WIDTH, height=HEIGHT, merges=()):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(SLIDE_W), Emu(SLIDE_H)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    table = slide.shapes.add_table(len(rows), len(rows[0]), Emu(left), Emu(top), Emu(width), Emu(height)).table
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            table.cell(r, c).text = str(value)
    for (r1, c1), (r2, c2) in merges:
        table.cell(r1, c1).merge(table.cell(r2, c2))
    return prs, slide, table


def _data(categories, series, orientation, warnings):
    return {"categories": categories, "series": series, "orientation": orientation, "warnings": warnings}


def _series(name, *values):
    return {"name": name, "values": [float(v) for v in values]}


class _FakeBuilder:
    """记录收到的关键字参数，并放一个文本框占位（有 shape_id / 位置可断言）。"""

    def __init__(self, error=None):
        self.calls = []
        self.error = error

    def __call__(self, slide, **kwargs):
        self.calls.append(kwargs)
        if self.error is not None:
            raise self.error
        box = kwargs["bbox_emu"]
        return slide.shapes.add_textbox(Emu(box["x"]), Emu(box["y"]), Emu(box["w"]), Emu(box["h"]))

    @property
    def last(self):
        return self.calls[-1]


def _shapes(slide):
    return [(str(shape.shape_type).split()[0], int(shape.left), int(shape.top), int(shape.width), int(shape.height))
            for shape in slide.shapes]


# ---------- 数值解析 ----------


class TestParseNumber:
    @pytest.mark.parametrize("text, expected", [
        ("1234", 1234.0), ("1,234.5", 1234.5), ("1,234,567", 1234567.0), ("12%", 12.0), ("12.5％", 12.5),
        ("¥1,200", 1200.0), ("￥1,200", 1200.0), ("$1,200", 1200.0), ("1,200元", 1200.0),
        ("1.2万", 12000.0), ("3.5亿", 350000000.0), ("200 万", 2000000.0), ("1.2万元", 12000.0),
        ("5k", 5000.0), ("5K", 5000.0), ("2M", 2000000.0), (" 42 ", 42.0), ("-1,234", -1234.0),
        ("−5", -5.0), ("１２３", 123.0), ("1 200", 1200.0), (".5", 0.5), ("0", 0.0),
    ])
    def test_supported_formats(self, text, expected):
        assert parse_number(text) == expected

    @pytest.mark.parametrize("text", [
        "abc", "", "  ", None, "Q1", "1.234,5", "12,34", "3m", "10-20", "1/2", "12.5%%", "万", "-", "1.2万万",
    ])
    def test_not_numbers(self, text):
        assert parse_number(text) is None

    def test_no_negative_zero(self):
        assert math.copysign(1.0, parse_number("-0")) == 1.0


# ---------- extract_series ----------


class TestExtractSeries:
    def test_header_row_and_label_column(self):
        _prs, _slide, table = _deck([["产品", "Q1", "Q2"], ["A", 1, 2], ["B", "3,000", "12%"]])
        data = extract_series(table)
        assert data == _data(
            ["A", "B"], [_series("Q1", 1, 3000), _series("Q2", 2, 12)], "columns",
            ["1 个单元格带 %，按百分数数值处理（12% → 12）"],
        )

    def test_units_are_scaled_and_reported(self):
        _prs, _slide, table = _deck([["项目", "营收"], ["甲", "1.2万"], ["乙", "3.5亿"], ["丙", "5k"]])
        data = extract_series(table)
        assert data["series"] == [_series("营收", 12000, 350000000, 5000)]
        assert data["warnings"] == ["3 个单元格带 万/亿/k/M 后缀，已换算成原始数值"]

    def test_numeric_header_cells_become_series_names(self):
        """年份当表头：首行是数字也当系列名，而不是丢掉第一行数据。"""
        _prs, _slide, table = _deck([["产品", "2023", "2024"], ["A", 1, 2], ["B", 3, 4]])
        data = extract_series(table)
        assert data["series"] == [_series("2023", 1, 3), _series("2024", 2, 4)]
        assert data["warnings"] == ["首行是数字，已当作系列名（如年份）；若首行其实是数据请补充表头"]

    def test_numeric_first_column_becomes_categories(self):
        _prs, _slide, table = _deck([["", "Q1", "Q2"], ["2023", 1, 3], ["2024", 2, 4]])
        data = extract_series(table)
        assert data == _data(
            ["2023", "2024"], [_series("Q1", 1, 2), _series("Q2", 3, 4)], "columns",
            ["首列是数字，已当作类目标签"],
        )

    def test_numeric_matrix(self):
        _prs, _slide, table = _deck([["", "2021", "2022"], ["2021", 1, 2], ["2022", 3, 4]])
        data = extract_series(table)
        assert data["categories"] == ["2021", "2022"]
        assert data["series"] == [_series("2021", 1, 3), _series("2022", 2, 4)]
        assert data["warnings"] == ["首行是数字，已当作系列名（如年份）；若首行其实是数据请补充表头", "首列是数字，已当作类目标签"]

    def test_no_header_row_when_corner_is_numeric(self):
        _prs, _slide, table = _deck([["1", 10, 20], ["乙", 30, 40]])
        data = extract_series(table)
        assert data == _data(["1", "乙"], [_series("系列 1", 10, 30), _series("系列 2", 20, 40)], "columns",
                             ["首行没有表头，系列按「系列 1..N」命名"])

    def test_no_header_mode_keeps_every_row(self):
        """首行其实是数据：no_header 明确声明没有表头行，一行都不丢。"""
        _prs, _slide, table = _deck([["甲", 10, 20], ["乙", 30, 40]])
        data = extract_series(table, categories_from="no_header")
        assert data["categories"] == ["甲", "乙"]
        assert data["series"] == [_series("系列 1", 10, 30), _series("系列 2", 20, 40)]

    def test_numeric_corner_with_text_header(self):
        _prs, _slide, table = _deck([["0", "Q1", "Q2"], ["1", 10, 20], ["2", 30, 40]])
        data = extract_series(table)
        assert data == _data(["0", "Q1", "Q2"], [_series("系列 1", 1, 10, 20), _series("系列 2", 2, 30, 40)], "rows",
                             ["首列不是标签，系列按「系列 1..N」命名"])

    def test_all_numeric(self):
        _prs, _slide, table = _deck([[1, 2, 3], [4, 5, 6]])
        data = extract_series(table)
        assert data == _data(["1", "2", "3"], [_series("系列 1", 1, 2, 3), _series("系列 2", 4, 5, 6)], "rows",
                             ["表格没有文本标签，类目按 1..N 编号，系列按「系列 1..N」命名"])

    def test_single_numeric_column(self):
        _prs, _slide, table = _deck([[5], [6], [7]])
        data = extract_series(table)
        assert data["categories"] == ["1", "2", "3"]
        assert data["series"] == [_series("系列 1", 5, 6, 7)] and data["orientation"] == "columns"

    def test_forced_first_row_transposes(self):
        _prs, _slide, table = _deck(SALES)
        data = extract_series(table, categories_from="first_row")
        assert data == _data(["Q1", "Q2"], [_series("A", 1, 2), _series("B", 3, 4)], "rows", [])

    def test_forced_first_row_with_numeric_label_column(self):
        _prs, _slide, table = _deck([["", "Q1", "Q2"], ["2023", 1, 3], ["2024", 2, 4]])
        data = extract_series(table, categories_from="first_row")
        assert data["series"] == [_series("2023", 1, 3), _series("2024", 2, 4)]
        assert data["categories"] == ["Q1", "Q2"] and data["orientation"] == "rows"

    def test_forced_modes_on_all_numeric_table(self):
        _prs, _slide, table = _deck([["1", "2"], ["3", "4"]])
        assert extract_series(table, categories_from="first_row")["categories"] == ["1", "2"]
        assert extract_series(table, categories_from="first_col")["categories"] == ["1", "3"]
        assert extract_series(table, categories_from="first_col")["series"] == [_series("系列 1", 2, 4)]

    def test_merged_header_cell_gets_default_name(self):
        _prs, _slide, table = _deck(SALES, merges=(((0, 1), (0, 2)),))
        table.cell(0, 1).text = "上半年"      # 合并会把两段文字并进原点，这里只留一个名字
        data = extract_series(table)
        assert data["series"][0]["name"] == "上半年" and data["series"][1]["name"] == "系列 2"
        assert data["warnings"] == ["第 2 个系列名为空，已按「系列 2」命名"]

    def test_merged_data_cell_is_an_error(self):
        _prs, _slide, table = _deck(SALES, merges=(((1, 1), (1, 2)),))
        with pytest.raises(ValueError, match=r"^extract_series: 单元格 \(1,2\) 不是数字：（空）"):
            extract_series(table)

    @pytest.mark.parametrize("text", ["x", "N/A", "—"])
    def test_non_numeric_data_cell(self, text):
        _prs, _slide, table = _deck([["产品", "Q1", "Q2"], ["A", 1, text], ["B", 3, 4]])
        with pytest.raises(ValueError, match=r"^extract_series: 单元格 \(1,2\) 不是数字：" + text):
            extract_series(table)

    def test_empty_data_cell_is_an_error(self):
        _prs, _slide, table = _deck([["产品", "Q1", "Q2"], ["A", "", 2], ["B", 3, 4]])
        with pytest.raises(ValueError, match=r"^extract_series: 单元格 \(1,1\) 不是数字：（空）"):
            extract_series(table)

    @pytest.mark.parametrize("rows", [[["产品"]], [["A"], ["B"]], [["A", "B"]], [["产品", "Q1", "Q2"]]])
    def test_nothing_to_plot(self, rows):
        _prs, _slide, table = _deck(rows)
        with pytest.raises(ValueError, match=r"^extract_series: 表格没有可绘制的数据"):
            extract_series(table)

    def test_rejects_non_table(self):
        with pytest.raises(ValueError, match=r"^extract_series: 不是表格对象"):
            extract_series("table")

    def test_rejects_bad_categories_from(self):
        _prs, _slide, table = _deck(SALES)
        assert CATEGORIES_FROM == ("auto", "first_col", "first_row", "no_header")
        with pytest.raises(ValueError, match=r"^extract_series: categories_from 只能是 .*收到 'bogus'"):
            extract_series(table, categories_from="bogus")

    def test_json_serializable(self):
        _prs, _slide, table = _deck(SALES)
        json.dumps(extract_series(table))


# ---------- chart_from_table：假构建器 ----------


class TestChartFromTableGeometry:
    def test_right_of_table(self, tmp_path):
        prs, slide, table = _deck(SALES)
        builder = _FakeBuilder()
        result = chart_from_table(slide, table, build_chart=builder, chart_type="column")
        assert builder.last == {
            "chart_type": "column", "categories": ["A", "B"],
            "series": [_series("Q1", 1, 3), _series("Q2", 2, 4)],
            "title": "图表", "bbox_emu": RIGHT_OF_TABLE,
        }
        placeholder = [sh for sh in slide.shapes if not sh.has_table]
        assert len(placeholder) == 1 and placeholder[0].shape_id == result["chart_shape_id"]
        assert result == {
            "chart_shape_id": placeholder[0].shape_id, "bbox_emu": RIGHT_OF_TABLE, "categories": 2, "series": 2,
            "position": "right", "table_removed": False, "warnings": [],
            "summary": "已从表格提取 2 个系列 × 2 个类目生成图表（表格右侧）",
        }
        path = tmp_path / "right.pptx"
        prs.save(str(path))
        reopened = Presentation(str(path)).slides[0]
        assert _shapes(reopened) == [("TABLE", LEFT, TOP, WIDTH, HEIGHT),
                                     ("TEXT_BOX", RIGHT_OF_TABLE["x"], TOP, WIDTH, HEIGHT)]
        json.dumps(result)

    def test_below_table_with_gap_and_title(self):
        _prs, slide, table = _deck(SALES)
        builder = _FakeBuilder()
        chart_from_table(slide, table, build_chart=builder, chart_type="line", position="below")
        assert builder.last["bbox_emu"] == BELOW_TABLE
        result = chart_from_table(slide, table, build_chart=builder, chart_type="line", position="below",
                                  gap_emu=0, title="季度销量")
        assert builder.last["bbox_emu"] == {"x": LEFT, "y": TOP + HEIGHT, "w": WIDTH, "h": HEIGHT}
        assert builder.last["title"] == "季度销量" and builder.last["chart_type"] == "line"
        assert result["position"] == "below" and "表格下方" in result["summary"]

    def test_replace_takes_table_frame_and_removes_table(self, tmp_path):
        prs, slide, table = _deck(SALES)
        builder = _FakeBuilder()
        result = chart_from_table(slide, table, build_chart=builder, chart_type="bar_h", position="replace")
        assert builder.last["bbox_emu"] == TABLE_FRAME
        assert result["position"] == "replace" and result["table_removed"] is True
        path = tmp_path / "replace.pptx"
        prs.save(str(path))
        assert _shapes(Presentation(str(path)).slides[0]) == [("TEXT_BOX", LEFT, TOP, WIDTH, HEIGHT)]

    def test_replace_table_flag_with_other_positions(self, tmp_path):
        prs, slide, table = _deck(SALES)
        result = chart_from_table(slide, table, build_chart=_FakeBuilder(), chart_type="pie", replace_table=True)
        assert result["table_removed"] is True and result["bbox_emu"] == RIGHT_OF_TABLE
        assert "原表格已移除" in result["summary"]
        path = tmp_path / "flag.pptx"
        prs.save(str(path))
        assert _shapes(Presentation(str(path)).slides[0]) == [("TEXT_BOX", RIGHT_OF_TABLE["x"], TOP, WIDTH, HEIGHT)]

    def test_explicit_bbox_wins(self):
        prs, slide, table = _deck(SALES)
        builder = _FakeBuilder()
        bbox = {"x": 1, "y": 2, "w": 3000000, "h": 2000000}
        result = chart_from_table(slide, table, build_chart=builder, chart_type="column", bbox_emu=bbox)
        assert builder.last["bbox_emu"] == bbox == result["bbox_emu"]
        assert result["position"] == "bbox" and "指定位置" in result["summary"]
        assert len(slide.shapes) == 2, "默认不删表格"

    def test_explicit_bbox_with_replace_still_removes_table(self):
        prs, slide, table = _deck(SALES)
        result = chart_from_table(slide, table, build_chart=_FakeBuilder(), chart_type="column",
                                  position="replace", bbox_emu={"x": 9, "y": 9, "w": 3000000, "h": 2000000})
        assert result["table_removed"] is True and result["position"] == "bbox"
        assert len(slide.shapes) == 1

    def test_size_overrides(self):
        _prs, slide, table = _deck(SALES)
        builder = _FakeBuilder()
        chart_from_table(slide, table, build_chart=builder, chart_type="column",
                         width_emu=3000000, height_emu=2000000)
        assert builder.last["bbox_emu"] == {"x": RIGHT_OF_TABLE["x"], "y": TOP, "w": 3000000, "h": 2000000}

    def test_clamped_to_slide_bounds(self):
        _prs, slide, table = _deck(SALES, width=7000000)
        builder = _FakeBuilder()
        result = chart_from_table(slide, table, build_chart=builder, chart_type="column")
        assert result["bbox_emu"] == {"x": LEFT + 7000000 + DEFAULT_GAP_EMU, "y": TOP,
                                      "w": SLIDE_W - (LEFT + 7000000 + DEFAULT_GAP_EMU), "h": HEIGHT}
        assert result["bbox_emu"]["w"] >= MIN_CHART_EMU

    def test_too_wide_table_has_no_room(self):
        _prs, slide, table = _deck(SALES, width=11000000)
        builder = _FakeBuilder()
        with pytest.raises(ValueError, match=r"^chart_from_table: 画布空间不足，请指定 bbox_emu$"):
            chart_from_table(slide, table, build_chart=builder, chart_type="column")
        assert builder.calls == [] and len(slide.shapes) == 1
        # 挪到下方就放得下
        assert chart_from_table(slide, table, build_chart=builder, chart_type="column", position="below")["bbox_emu"]["w"] == 11000000

    def test_tiny_table_cannot_be_replaced_without_size(self):
        _prs, slide, table = _deck(SALES, height=500000)
        with pytest.raises(ValueError, match=r"^chart_from_table: 画布空间不足"):
            chart_from_table(slide, table, build_chart=_FakeBuilder(), chart_type="column", position="replace")
        result = chart_from_table(slide, table, build_chart=_FakeBuilder(), chart_type="column",
                                  position="replace", height_emu=1500000)
        assert result["bbox_emu"] == {"x": LEFT, "y": TOP, "w": WIDTH, "h": 1500000}

    def test_chart_type_and_categories_from_pass_through(self):
        _prs, slide, table = _deck(SALES)
        builder = _FakeBuilder()
        chart_from_table(slide, table, build_chart=builder, chart_type="三维炫彩", categories_from="first_row")
        assert builder.last["chart_type"] == "三维炫彩", "类型合法性交给构建器"
        assert builder.last["categories"] == ["Q1", "Q2"]

    def test_empty_title_is_passed_through(self):
        _prs, slide, table = _deck(SALES)
        builder = _FakeBuilder()
        chart_from_table(slide, table, build_chart=builder, chart_type="column", title="")
        assert builder.last["title"] == ""

    def test_builder_error_leaves_table_untouched(self):
        _prs, slide, table = _deck(SALES)
        with pytest.raises(RuntimeError, match="chart_type 不支持"):
            chart_from_table(slide, table, build_chart=_FakeBuilder(RuntimeError("chart_type 不支持")),
                             chart_type="nope", position="replace")
        assert len(slide.shapes) == 1 and slide.shapes[0].has_table

    def test_builder_must_return_a_shape(self):
        _prs, slide, table = _deck(SALES)
        with pytest.raises(ValueError, match=r"^chart_from_table: build_chart 没有返回带 shape_id 的图形对象"):
            chart_from_table(slide, table, build_chart=lambda slide, **kw: None, chart_type="column")

    def test_replace_requires_table_on_this_slide(self):
        prs, slide, table = _deck(SALES)
        other = prs.slides.add_slide(prs.slide_layouts[6])
        with pytest.raises(ValueError, match=r"^chart_from_table: 表格不在当前幻灯片上，不能替换"):
            chart_from_table(other, table, build_chart=_FakeBuilder(), chart_type="column", position="replace")
        assert len(slide.shapes) == 1 and len(other.shapes) == 0

    def test_demo_fixture_table(self, demo_pptx, tmp_path):
        """conftest 演示稿第 2 页：(1,1)-(1,2) 合并 → 被覆盖的格子为空，明确报出坐标。"""
        prs = Presentation(str(demo_pptx))
        with pytest.raises(ValueError, match=r"^extract_series: 单元格 \(1,2\) 不是数字：（空）"):
            chart_from_table(prs.slides[1], prs.slides[1].shapes[0].table, build_chart=_FakeBuilder(), chart_type="column")


# ---------- chart_from_table：入参校验 ----------


class TestChartFromTableValidation:
    @pytest.mark.parametrize("kwargs, message", [
        ({"position": "left"}, r"^chart_from_table: position 只能是 right/below/replace，收到 'left'"),
        ({"bbox_emu": {"x": 0, "y": 0}}, r"^chart_from_table: bbox_emu 格式错误"),
        ({"bbox_emu": [1, 2, 3, 4]}, r"^chart_from_table: bbox_emu 格式错误"),
        ({"bbox_emu": {"x": 0, "y": 0, "w": 0, "h": 5}}, r"^chart_from_table: bbox_emu\.w 必须是正整数 EMU"),
        ({"bbox_emu": {"x": 0, "y": 0, "w": 5, "h": -5}}, r"^chart_from_table: bbox_emu\.h 必须是正整数 EMU"),
        ({"bbox_emu": {"x": "0", "y": 0, "w": 5, "h": 5}}, r"^chart_from_table: bbox_emu\.x 必须是整数 EMU"),
        ({"gap_emu": -1}, r"^chart_from_table: gap_emu 必须是非负整数 EMU"),
        ({"gap_emu": "5"}, r"^chart_from_table: gap_emu 必须是整数 EMU"),
        ({"width_emu": "5"}, r"^chart_from_table: width_emu 必须是整数 EMU"),
        ({"height_emu": 0}, r"^chart_from_table: height_emu 必须是正整数 EMU"),
        ({"replace_table": "yes"}, r"^chart_from_table: replace_table 必须是布尔值"),
        ({"title": 5}, r"^chart_from_table: title 必须是字符串"),
        ({"categories_from": "bogus"}, r"^extract_series: categories_from 只能是"),
    ])
    def test_bad_arguments(self, kwargs, message):
        prs, slide, table = _deck(SALES)
        builder = _FakeBuilder()
        with pytest.raises(ValueError, match=message):
            chart_from_table(slide, table, build_chart=builder, chart_type="column", **kwargs)
        assert builder.calls == [] and len(slide.shapes) == 1

    def test_bad_objects(self):
        prs, slide, table = _deck(SALES)
        with pytest.raises(ValueError, match=r"^chart_from_table: build_chart 必须是可调用对象"):
            chart_from_table(slide, table, build_chart=None, chart_type="column")
        with pytest.raises(ValueError, match=r"^chart_from_table: 不是表格对象"):
            chart_from_table(slide, slide.shapes[0], build_chart=_FakeBuilder(), chart_type="column")
        with pytest.raises(ValueError, match=r"^chart_from_table: slide 不是幻灯片对象"):
            chart_from_table("slide", table, build_chart=_FakeBuilder(), chart_type="column")


# ---------- 与 edits.py 真实构建器的契约 ----------


class TestRealBuilderContract:
    def test_real_add_native_chart_builds_the_chart(self, tmp_path):
        from services import edits

        prs, slide, table = _deck(SALES)
        result = chart_from_table(
            slide, table, build_chart=adapt_native_chart(edits._add_native_chart), chart_type="line",
            position="below", title="季度销量",
        )
        path = tmp_path / "real.pptx"
        prs.save(str(path))
        frames = [sh for sh in Presentation(str(path)).slides[0].shapes if getattr(sh, "has_chart", False)]
        assert len(frames) == 1 and int(frames[0].shape_id) == result["chart_shape_id"]
        chart = frames[0].chart
        assert str(chart.chart_type).startswith("LINE_MARKERS")
        assert [str(c) for c in chart.plots[0].categories] == ["A", "B"]
        assert [(s.name, [float(v) for v in s.values]) for s in chart.series] == [("Q1", [1.0, 3.0]), ("Q2", [2.0, 4.0])]
        assert chart.chart_title.text_frame.text == "季度销量"
        assert (int(frames[0].left), int(frames[0].top), int(frames[0].width), int(frames[0].height)) == (
            BELOW_TABLE["x"], BELOW_TABLE["y"], WIDTH, HEIGHT,
        )
        assert slide.shapes[0].has_table, "below 不删表格"

    def test_real_builder_errors_are_value_errors_and_keep_table(self, tmp_path):
        from services import edits

        prs, slide, table = _deck(SALES)
        build = adapt_native_chart(edits._add_native_chart)
        with pytest.raises(ValueError, match="饼图"):
            chart_from_table(slide, table, build_chart=build, chart_type="pie", position="replace")
        with pytest.raises(ValueError, match="chart_type 不支持"):
            chart_from_table(slide, table, build_chart=build, chart_type="三维")
        assert len(slide.shapes) == 1 and slide.shapes[0].has_table

    def test_adapter_signature(self):
        seen = {}

        def add_native_chart(slide, merged, slide_w, slide_h):
            seen.update(merged=merged, slide_w=slide_w, slide_h=slide_h, slide=slide)
            return types.SimpleNamespace(shape_id=7)

        prs, slide, table = _deck(SALES)
        result = chart_from_table(slide, table, build_chart=adapt_native_chart(add_native_chart), chart_type="column",
                                  bbox_emu={"x": 1, "y": 2, "w": 3, "h": 4}, title="t")
        assert result["chart_shape_id"] == 7
        assert seen["slide_w"] == SLIDE_W and seen["slide_h"] == SLIDE_H and seen["slide"] is slide
        assert set(seen["merged"]) == {"chart_type", "categories", "series", "title", "bbox_emu"}
        assert seen["merged"]["bbox_emu"] == {"x": 1, "y": 2, "w": 3, "h": 4}
