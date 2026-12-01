"""v0.7：Markdown 文稿导出的结构抽取 —— python-pptx 单页 → exports.build_markdown 的 blocks。

纯函数：只读幻灯片对象，不改文件、不起进程、不依赖渲染。块类型与
exports.build_markdown 一一对应：

- heading：标题占位符（level=1），有标题时总是该页第一块；
- paragraph / bullet：其余带文本形状的每个段落各出一块——a:pPr 带 buChar /
  buAutoNum / buBlip，或层级 > 0 记为 bullet（level = 段落层级），否则记为 paragraph；
- table：header 取第一行，其余为 rows；被合并覆盖的格位留空，文字只在左上角出现一次；
- picture：alt = 替代文字（cNvPr@descr），没有则形状名；chart：title = 图表标题，
  没有则 None；
- group：children 递归；
- 日期 / 页脚 / 页码占位符、连接符、媒体与其它无文本形状跳过；SmartArt 读得出
  节点文字时按段落输出，读不出则跳过。
"""
from __future__ import annotations

from typing import Any, Dict, List, Optional

from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.oxml.ns import qn

from . import parse

# 版式装饰（日期 / 页脚 / 页码）：不是文稿内容，导出文稿时跳过
_FOOTER_TYPES = frozenset({PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER})
_BULLET_TAGS = ("a:buChar", "a:buAutoNum", "a:buBlip")
# SmartArt 标记：graphicFrame 里的 dgm:relIds（python-pptx 的 qn 不认 dgm 前缀）
_SMARTART_REL_IDS = ".//{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds"


def _text(value: Any) -> str:
    """统一换行（a:br 的 \v、单元格里的 \r），去掉 NUL。"""
    return (
        str(value if value is not None else "")
        .replace("\r\n", "\n")
        .replace("\r", "\n")
        .replace("\x0b", "\n")
        .replace("\x00", "")
    )


def _shape_type(shape) -> Optional[MSO_SHAPE_TYPE]:
    try:
        return shape.shape_type
    except Exception:
        return None


def _is_group(shape) -> bool:
    return _shape_type(shape) == MSO_SHAPE_TYPE.GROUP


def _is_footer_placeholder(shape) -> bool:
    try:
        return bool(shape.is_placeholder) and shape.placeholder_format.type in _FOOTER_TYPES
    except Exception:
        return False


def _is_smartart(shape) -> bool:
    element = getattr(shape, "_element", None)
    return element is not None and element.find(_SMARTART_REL_IDS) is not None


def _is_bullet(paragraph) -> bool:
    if paragraph.level > 0:
        return True
    p_pr = paragraph._p.find(qn("a:pPr"))
    return p_pr is not None and any(p_pr.find(qn(tag)) is not None for tag in _BULLET_TAGS)


def _text_blocks(shape) -> List[Dict[str, Any]]:
    blocks: List[Dict[str, Any]] = []
    for paragraph in shape.text_frame.paragraphs:
        text = _text(paragraph.text)
        if not text.strip():
            continue
        if _is_bullet(paragraph):
            blocks.append({"type": "bullet", "level": int(paragraph.level), "text": text})
        else:
            blocks.append({"type": "paragraph", "text": text})
    return blocks


def _table_block(shape) -> Dict[str, Any]:
    grid: List[List[str]] = []
    for row in shape.table.rows:
        cells: List[str] = []
        for cell in row.cells:
            try:
                text = "" if cell.is_spanned else _text(cell.text)
            except Exception:
                text = ""
            cells.append(text)
        grid.append(cells)
    return {"type": "table", "header": grid[0] if grid else [], "rows": grid[1:]}


def _picture_block(shape) -> Dict[str, Any]:
    alt: Optional[str] = None
    element = getattr(shape, "_element", None)
    if element is not None:
        for node in element.iter(qn("p:cNvPr")):
            alt = str(node.get("descr") or "").strip() or None
            break
    alt = alt or str(getattr(shape, "name", "") or "").strip() or None
    return {"type": "picture", "alt": alt}


def _chart_block(shape) -> Dict[str, Any]:
    title: Optional[str] = None
    try:
        chart = shape.chart
        if chart.has_title:
            title = _text(chart.chart_title.text_frame.text).strip() or None
    except Exception:
        title = None
    return {"type": "chart", "title": title}


def _shape_blocks(shape) -> List[Dict[str, Any]]:
    if _is_group(shape):
        return [{"type": "group", "children": _shapes_blocks(shape.shapes)}]
    if getattr(shape, "has_table", False):
        return [_table_block(shape)]
    if getattr(shape, "has_chart", False):
        return [_chart_block(shape)]
    if _shape_type(shape) == MSO_SHAPE_TYPE.PICTURE:
        return [_picture_block(shape)]
    if _is_smartart(shape):
        # 读 diagram data 部件；包结构异常时 parse 的读取器返回空 → 跳过
        return [{"type": "paragraph", "text": text} for text in parse._smartart_node_texts(shape)]
    if _is_footer_placeholder(shape):
        return []
    if not getattr(shape, "has_text_frame", False):
        return []   # 连接符 / 媒体 / 其它无文本形状
    return _text_blocks(shape)


def _shapes_blocks(shapes) -> List[Dict[str, Any]]:
    blocks: List[Dict[str, Any]] = []
    for shape in shapes:
        try:
            blocks.extend(_shape_blocks(shape))
        except Exception:
            continue   # 单个畸形形状不让整页导出失败
    return blocks


def title_shape(slide):
    """标题占位符（TITLE / CENTER_TITLE）；没有返回 None。"""
    try:
        shape = slide.shapes.title
    except Exception:
        return None
    return shape if getattr(shape, "has_text_frame", False) else None


def slide_title(slide) -> str:
    shape = title_shape(slide)
    if shape is None:
        return ""
    return _text(shape.text_frame.text).strip()


def slide_blocks(slide) -> List[Dict[str, Any]]:
    """单页 → blocks，按 z 序递归抽取。

    标题占位符不进 blocks：build_markdown 已经用 slide["title"] 打出 `## N. 标题`，
    再出一个 heading 会让每页标题重复一行。python-pptx 每次访问都生成新的形状代理对象，
    同一占位符两次取到的是不同对象，所以按底层 XML 元素判同一性。"""
    blocks: List[Dict[str, Any]] = []
    shape = title_shape(slide)
    title_element = getattr(shape, "_element", None) if shape is not None else None
    for other in slide.shapes:
        if title_element is not None and getattr(other, "_element", None) is title_element:
            continue
        try:
            blocks.extend(_shape_blocks(other))
        except Exception:
            continue
    return blocks
