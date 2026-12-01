"""v0.7：表格 → 原生图表：数据提取（extract_series）+ 版面计算 + 注入式构建器（chart_from_table）。

build_chart 由调用方注入。edits.py 里真正建图的 _add_native_chart 收的是一个合并 dict
(slide, merged, slide_w, slide_h)，这里约定的是关键字契约：
    build_chart(slide, *, chart_type, categories, series, title, bbox_emu) -> 带 shape_id 的形状
这样本模块不必 import services.edits（避免循环依赖），测试也能注入假构建器只验证数据与几何；
adapt_native_chart 把 edits 风格的函数包成该契约。chart_type 是否合法交给构建器判断（原样透传）。

数值格式：1,234.5 / 12%（→ 12）/ ¥ ￥ $ 等货币符号 / 后缀 万 亿 k K M / 首尾空白；
数据区出现其它文本 → ValueError 指出 (行,列)（从 0 起）。

方向判定（auto）——关键是角格（左上角）：
- 角格不是数字（标题或空白）→ 首行、首列都是标题轴，即使它们是数字（年份、编号）：
  系列在列，类目取首列，系列名取首行；首行首列都是文字标签时无论角格内容也按这种处理；
- 角格是数字：首列非数字 → 没有表头行，类目取整列首列，一行数据都不丢，系列名「系列 1..N」；
  首行非数字 → 系列在行，类目取整行首行，系列名「系列 1..N」；
  全是数字 → 类目按 1..N 编号，每行一个系列（单列表反过来：每行一个数据点）。
categories_from="first_col" / "first_row" 强制类目来源；"no_header" 声明表格没有表头行
（首列当类目、每一行都是数据），给「首行其实是数据」的表留一条明确的出路。

契约：非法入参 / 非数字数据格 / 画布放不下 → ValueError（消息以函数名开头）；返回可 JSON
序列化的 dict；不碰文件系统。
"""
from __future__ import annotations

import re
import unicodedata
from typing import Any, Callable, Dict, List, Optional, Tuple

from lxml import etree
from pptx.oxml.ns import qn
from pptx.table import Table

MIN_CHART_EMU = 1_200_000      # 边长小于它（≈3.3cm）的图表没法看，宁可拒绝
DEFAULT_GAP_EMU = 182880       # 图表与表格的间距（0.2 英寸）
DEFAULT_TITLE = "图表"
POSITIONS = ("right", "below", "replace")
CATEGORIES_FROM = ("auto", "first_col", "first_row", "no_header")

ChartBuilder = Callable[..., Any]

_CURRENCY_RE = re.compile(r"[¥$€£₹₩\s元]")
# 千分位逗号：前面是数字、后面正好三位（欧式小数逗号 1.234,5 不会被误吞）
_THOUSANDS_RE = re.compile(r"(?<=\d),(?=\d{3}(?!\d))")
_NUMBER_RE = re.compile(r"^(?P<sign>[-+−])?(?P<num>\d+(?:\.\d+)?|\.\d+)(?P<unit>%|万|亿|[kK]|M)?$")
_UNIT_MULTIPLIERS = {"万": 1e4, "亿": 1e8, "k": 1e3, "K": 1e3, "M": 1e6}
_BBOX_HINT = "（需要 {\"x\", \"y\", \"w\", \"h\"} 四个整数 EMU，w/h > 0）"
_PLACE_LABELS = {"right": "表格右侧", "below": "表格下方", "replace": "原表格位置", "bbox": "指定位置"}


def _short(value: Any) -> str:
    text = repr(value)
    return text if len(text) <= 40 else text[:37] + "..."


def _default_name(index: int) -> str:
    return f"系列 {index}"


# ---------- 数值解析 ----------


def _parse_detail(text: Any) -> Optional[Tuple[float, str]]:
    """单元格文本 → (数值, 后缀)；不是数字返回 None。"""
    raw = "" if text is None else str(text)
    s = _CURRENCY_RE.sub("", unicodedata.normalize("NFKC", raw).strip())
    s = _THOUSANDS_RE.sub("", s)
    match = _NUMBER_RE.match(s)
    if match is None:
        return None
    value = float(match.group("num"))
    unit = match.group("unit") or ""
    if unit in _UNIT_MULTIPLIERS:
        value *= _UNIT_MULTIPLIERS[unit]
    if match.group("sign") in ("-", "−"):
        value = -value
    return (0.0 if value == 0 else value), unit


def parse_number(text: Any) -> Optional[float]:
    """单元格文本 → 数值；不是数字返回 None（支持的格式见模块 docstring）。"""
    detail = _parse_detail(text)
    return None if detail is None else detail[0]


# ---------- 数据提取 ----------


def _grid(table: Table) -> List[List[str]]:
    """单元格文本矩阵；残缺的短行补空，后续按矩形处理。"""
    grid = [[" ".join(cell.text.split()) for cell in row.cells] for row in table.rows]
    col_count = max((len(row) for row in grid), default=0)
    for row in grid:
        row.extend([""] * (col_count - len(row)))
    return grid


def extract_series(table: Table, *, categories_from: str = "auto") -> Dict[str, Any]:
    """把表格转成图表数据：{"categories", "series", "orientation", "warnings"}。

    series 每项 {"name": str, "values": [float]}；orientation 为 "columns"（一个系列占一列）或
    "rows"（一个系列占一行）；判定规则见模块 docstring。
    """
    if not isinstance(table, Table):
        raise ValueError("extract_series: 不是表格对象（需要 python-pptx 的 Table）")
    if categories_from not in CATEGORIES_FROM:
        raise ValueError(
            f"extract_series: categories_from 只能是 auto/first_col/first_row/no_header，收到 {_short(categories_from)}"
        )
    grid = _grid(table)
    row_count = len(grid)
    col_count = len(grid[0]) if grid else 0
    if row_count == 0 or col_count == 0:
        raise ValueError("extract_series: 表格是空的，没有可提取的数据")
    if row_count == 1 and col_count == 1:
        raise ValueError("extract_series: 表格没有可绘制的数据（只有一个格子）")

    # 首列/首行是不是文字标签：看有没有一个格子不是数字（角格不参与首行判定）
    col_is_label = any(parse_number(grid[r][0]) is None for r in range(1, row_count))
    row_is_label = any(parse_number(grid[0][c]) is None for c in range(1, col_count))
    corner_is_number = parse_number(grid[0][0]) is not None

    # a：首行表头 + 首列类目；b：只有首列类目（没有表头行）；c：只有首行表头；
    # d：全数字；t：强制首行当类目（首列变成系列名）
    if categories_from == "no_header":
        layout = "b"
    elif categories_from == "first_row":
        layout = "t" if (col_is_label or not corner_is_number) else "c"
    elif categories_from == "first_col":
        layout = "a" if (row_is_label or not corner_is_number) else "b"
    elif col_is_label and row_is_label:
        layout = "a"
    elif not corner_is_number:
        layout = "a"      # 角格是标题或空白 → 首行首列都是标题轴，数字也可当标签（年份、编号）
    elif col_is_label:
        layout = "b"
    elif row_is_label:
        layout = "c"
    else:
        layout = "d"

    warnings: List[str] = []
    counters = {"unit": 0, "pct": 0}

    def value_at(r: int, c: int) -> float:
        detail = _parse_detail(grid[r][c])
        if detail is None:
            raise ValueError(f"extract_series: 单元格 ({r},{c}) 不是数字：{grid[r][c][:30] or '（空）'}")
        value, unit = detail
        if unit in _UNIT_MULTIPLIERS:
            counters["unit"] += 1
        elif unit:
            counters["pct"] += 1
        return value

    def named(r: int, c: int, index: int) -> str:
        text = grid[r][c]
        if text:
            return text
        warnings.append(f"第 {index} 个系列名为空，已按「{_default_name(index)}」命名")
        return _default_name(index)

    categories: List[str] = []
    series: List[Dict[str, Any]] = []
    if layout in ("a", "b"):
        orientation = "columns"
        first = 1 if layout == "a" else 0
        categories = [grid[r][0] for r in range(first, row_count)]
        for c in range(1, col_count):
            name = named(0, c, c) if layout == "a" else _default_name(c)
            series.append({"name": name, "values": [value_at(r, c) for r in range(first, row_count)]})
    elif layout == "t":
        orientation = "rows"
        categories = [grid[0][c] for c in range(1, col_count)]
        for r in range(1, row_count):
            series.append({"name": named(r, 0, r), "values": [value_at(r, c) for c in range(1, col_count)]})
    elif layout == "c":
        orientation = "rows"
        categories = [grid[0][c] for c in range(col_count)]
        for r in range(1, row_count):
            series.append({"name": _default_name(r), "values": [value_at(r, c) for c in range(col_count)]})
    elif col_count == 1:
        orientation = "columns"
        categories = [str(r + 1) for r in range(row_count)]
        series.append({"name": _default_name(1), "values": [value_at(r, 0) for r in range(row_count)]})
    else:
        orientation = "rows"
        categories = [str(c + 1) for c in range(col_count)]
        for r in range(row_count):
            series.append({"name": _default_name(r + 1), "values": [value_at(r, c) for c in range(col_count)]})

    if not series or not categories:
        raise ValueError("extract_series: 表格没有可绘制的数据（至少需要两行或两列）")

    if counters["unit"]:
        warnings.append(f"{counters['unit']} 个单元格带 万/亿/k/M 后缀，已换算成原始数值")
    if counters["pct"]:
        warnings.append(f"{counters['pct']} 个单元格带 %，按百分数数值处理（12% → 12）")
    if layout == "a":
        if not row_is_label:
            warnings.append("首行是数字，已当作系列名（如年份）；若首行其实是数据请补充表头")
        if not col_is_label:
            warnings.append("首列是数字，已当作类目标签")
    elif layout == "b":
        warnings.append("首行没有表头，系列按「系列 1..N」命名")
    elif layout == "c":
        warnings.append("首列不是标签，系列按「系列 1..N」命名")
    elif layout == "d":
        warnings.append("表格没有文本标签，类目按 1..N 编号，系列按「系列 1..N」命名")
    if any(not label for label in categories):
        warnings.append("存在空白的类目标签")
    return {
        "categories": categories,
        "series": series,
        "orientation": orientation,
        "warnings": warnings,
    }


# ---------- 版面与构建 ----------


def _slide_size(slide: Any) -> Tuple[int, int]:
    try:
        prs = slide.part.package.presentation_part.presentation
        return int(prs.slide_width), int(prs.slide_height)
    except (AttributeError, TypeError, ValueError):
        raise ValueError("chart_from_table: slide 不是幻灯片对象（需要 python-pptx 的 Slide）") from None


def _graphic_frame(table: Table) -> etree._Element:
    """a:tbl → a:graphicData → a:graphic → p:graphicFrame。"""
    element: Optional[etree._Element] = table._tbl
    for _ in range(3):
        element = element.getparent() if element is not None else None
    if element is None or element.tag != qn("p:graphicFrame"):
        raise ValueError("chart_from_table: 表格不在幻灯片的图形框里，无法定位")
    return element


def _frame_box(frame: etree._Element) -> Tuple[int, int, int, int]:
    xfrm = frame.find(qn("p:xfrm"))
    off = xfrm.find(qn("a:off")) if xfrm is not None else None
    ext = xfrm.find(qn("a:ext")) if xfrm is not None else None
    if off is None or ext is None:
        raise ValueError("chart_from_table: 表格图形框缺少位置信息，无法定位")
    return int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy"))


def _emu(value: Any, label: str, minimum: Optional[int]) -> int:
    """数值 → 整数 EMU；minimum 为 None 时不设下限。"""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"chart_from_table: {label} 必须是整数 EMU，收到 {_short(value)}")
    number = int(round(value))
    if minimum is not None and number < minimum:
        hint = "非负" if minimum == 0 else "正"
        raise ValueError(f"chart_from_table: {label} 必须是{hint}整数 EMU，收到 {_short(value)}")
    return number


def _parse_bbox(value: Any) -> Dict[str, int]:
    if not isinstance(value, dict) or any(key not in value for key in ("x", "y", "w", "h")):
        raise ValueError(f"chart_from_table: bbox_emu 格式错误：{_short(value)}" + _BBOX_HINT)
    box = {key: _emu(value.get(key), f"bbox_emu.{key}", None if key in ("x", "y") else 1) for key in ("x", "y", "w", "h")}
    return box


def _place(frame_box: Tuple[int, int, int, int], slide_w: int, slide_h: int, position: str, gap: int,
           width: int, height: int) -> Dict[str, int]:
    """按表格位置推算图表框，收回画布；剩下的地方放不下最小尺寸就拒绝。"""
    x0, y0, w0, h0 = frame_box
    if position == "right":
        x, y = x0 + w0 + gap, y0
    elif position == "below":
        x, y = x0, y0 + h0 + gap
    else:
        x, y = x0, y0
    x = max(0, min(x, slide_w - 1))
    y = max(0, min(y, slide_h - 1))
    w = min(width, slide_w - x)
    h = min(height, slide_h - y)
    if w < MIN_CHART_EMU or h < MIN_CHART_EMU:
        raise ValueError("chart_from_table: 画布空间不足，请指定 bbox_emu")
    return {"x": x, "y": y, "w": w, "h": h}


def chart_from_table(slide: Any, table: Table, *, build_chart: ChartBuilder, chart_type: Any,
                     bbox_emu: Optional[Dict[str, Any]] = None, position: str = "right",
                     gap_emu: int = DEFAULT_GAP_EMU, width_emu: Optional[int] = None,
                     height_emu: Optional[int] = None, title: Optional[str] = None,
                     categories_from: str = "auto", replace_table: bool = False) -> Dict[str, Any]:
    """从表格提取数据并在页面上放一个原生图表。

    bbox_emu（{x,y,w,h}）优先；否则按表格位置放：right（右侧）/ below（下方）/ replace（顶替表格并
    删掉表格）。尺寸缺省取表格的宽高（width_emu/height_emu 可改），一律收回画布，收回后任一边
    < 1,200,000 EMU 则报画布空间不足。chart_type 原样交给 build_chart 校验。
    返回 {"chart_shape_id", "bbox_emu", "categories": n, "series": n, "position", "table_removed",
    "warnings", "summary"}。
    """
    if not callable(build_chart):
        raise ValueError(f"chart_from_table: build_chart 必须是可调用对象，收到 {_short(build_chart)}")
    if not isinstance(table, Table):
        raise ValueError("chart_from_table: 不是表格对象（需要 python-pptx 的 Table）")
    if position not in POSITIONS:
        raise ValueError(f"chart_from_table: position 只能是 right/below/replace，收到 {_short(position)}")
    if not isinstance(replace_table, bool):
        raise ValueError(f"chart_from_table: replace_table 必须是布尔值，收到 {_short(replace_table)}")
    if title is not None and not isinstance(title, str):
        raise ValueError(f"chart_from_table: title 必须是字符串，收到 {_short(title)}")
    slide_w, slide_h = _slide_size(slide)
    gap = _emu(gap_emu, "gap_emu", 0)
    width = None if width_emu is None else _emu(width_emu, "width_emu", 1)
    height = None if height_emu is None else _emu(height_emu, "height_emu", 1)
    frame = _graphic_frame(table)
    frame_box = _frame_box(frame)
    remove_table = replace_table or position == "replace"
    if remove_table and frame.getparent() is not slide.shapes._spTree:
        raise ValueError("chart_from_table: 表格不在当前幻灯片上，不能替换")

    data = extract_series(table, categories_from=categories_from)
    if bbox_emu is None:
        box = _place(frame_box, slide_w, slide_h, position, gap,
                     frame_box[2] if width is None else width, frame_box[3] if height is None else height)
        placed = position
    else:
        box = _parse_bbox(bbox_emu)
        placed = "bbox"

    shape = build_chart(
        slide, chart_type=chart_type, categories=list(data["categories"]),
        series=[dict(item) for item in data["series"]],
        title=DEFAULT_TITLE if title is None else title, bbox_emu=dict(box),
    )
    if shape is None or not hasattr(shape, "shape_id"):
        raise ValueError("chart_from_table: build_chart 没有返回带 shape_id 的图形对象")
    if remove_table:
        frame.getparent().remove(frame)

    summary = (
        f"已从表格提取 {len(data['series'])} 个系列 × {len(data['categories'])} 个类目"
        f"生成图表（{_PLACE_LABELS[placed]}）"
    )
    if remove_table and placed != "replace":
        summary += "，原表格已移除"
    return {
        "chart_shape_id": int(shape.shape_id),
        "bbox_emu": box,
        "categories": len(data["categories"]),
        "series": len(data["series"]),
        "position": placed,
        "table_removed": remove_table,
        "warnings": data["warnings"],
        "summary": summary,
    }


def adapt_native_chart(add_native_chart: Callable[..., Any]) -> ChartBuilder:
    """把 edits._add_native_chart(slide, merged, slide_w, slide_h) 包成 build_chart 关键字契约。"""
    def build_chart(slide, *, chart_type, categories, series, title, bbox_emu):
        slide_w, slide_h = _slide_size(slide)
        merged = {
            "chart_type": chart_type,
            "categories": list(categories),
            "series": [dict(item) for item in series],
            "title": title,
            "bbox_emu": dict(bbox_emu),
        }
        return add_native_chart(slide, merged, slide_w, slide_h)
    return build_chart


__all__ = [
    "CATEGORIES_FROM", "DEFAULT_GAP_EMU", "DEFAULT_TITLE", "MIN_CHART_EMU", "POSITIONS",
    "adapt_native_chart", "chart_from_table", "extract_series", "parse_number",
]
