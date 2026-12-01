from __future__ import annotations

import difflib
import json
import math
import os
import re
from datetime import datetime
from typing import Any, Callable, Dict, List, Optional, Tuple

from . import (
    ai, chart_build, consistency, copyedit, edits, lint, outline, picture_edit, shape_style,
    shapes_draw, streaming, table_style,
)

EventEmitter = Callable[[str, Dict[str, Any]], None]

EMU_PER_CM = 360000
MAX_OPS_PER_CALL = 6
MAX_TOOL_RESULT_CHARS = 12000
MAX_XML_CHARS = 4000  # inspect_xml 返回的原始 OOXML 上限（超出截断并标 truncated）
DEFAULT_SLIDE_WIDTH = 12192000
DEFAULT_SLIDE_HEIGHT = 6858000


def _env_int(name: str, default: int, low: int, high: int) -> int:
    try:
        value = int(os.getenv(name, str(default)))
    except (TypeError, ValueError):
        value = default
    return max(low, min(high, value))


MAX_STEPS = _env_int("AI_MAX_STEPS", 10, 2, 16)
MAX_OPS = _env_int("AI_MAX_OPS", 24, 4, 60)


def _hashable(value: Any) -> Any:
    """去重键的每个元素都必须可哈希：pages / sections 这类字段可能是 list 或 dict，
    直接放进 tuple 会在去重集合上抛 TypeError（v0.3 起批量页操作传列表就会崩）。"""
    if isinstance(value, (list, tuple)):
        return tuple(_hashable(item) for item in value)
    if isinstance(value, dict):
        return json.dumps(value, ensure_ascii=False, sort_keys=True)
    return value

STYLE_KEYS = ("font_size_pt", "font_name", "bold", "italic", "color", "alignment")
TEXT_ACTIONS = {"edit", "clear", "delete_textbox"}
ALIGNMENTS = {"LEFT", "CENTER", "RIGHT", "JUSTIFY", "DISTRIBUTE"}
ADD_ALIGNMENTS = {"LEFT", "CENTER", "RIGHT"}

ACTION_ALIASES = {
    "outline": "outline",
    "get_outline": "outline",
    "deck_outline": "outline",
    "read_slides": "read_slides",
    "read_slide": "read_slides",
    "get_slides": "read_slides",
    "get_slide": "read_slides",
    "read_pages": "read_slides",
    "search_text": "search_text",
    "search": "search_text",
    "find_text": "search_text",
    "read_table": "read_table",
    "get_table": "read_table",
    "inspect_shapes": "inspect_shapes",
    "inspect_shape": "inspect_shapes",
    "inspect": "inspect_shapes",
    "get_shape": "inspect_shapes",
    "read_shape": "inspect_shapes",
    "propose_operations": "propose_operations",
    "propose_operation": "propose_operations",
    "propose_ops": "propose_operations",
    "propose": "propose_operations",
    "submit_operations": "propose_operations",
    "submit_ops": "propose_operations",
    "propose_patches": "propose_operations",
    "submit_patches": "propose_operations",
    "finish": "finish",
    "final": "finish",
    "done": "finish",
    "stop": "finish",
    "answer": "finish",
    "ask": "finish",
    "duplicate_slide": "duplicate_slide",
    "copy_slide": "duplicate_slide",
    "clone_slide": "duplicate_slide",
    "duplicate": "duplicate_slide",
    "add_slide": "add_slide",
    "new_slide": "add_slide",
    "insert_slide": "add_slide",
    "delete_slide": "delete_slide",
    "remove_slide": "delete_slide",
    "move_slide": "move_slide",
    "reorder_slide": "move_slide",
    # v0.3 批量/增强编辑操作（与 edits 层别名保持一致）
    "unify_font": "font_unify",
    "unify_fonts": "font_unify",
    "global_replace": "replace_text",
    "replace_all": "replace_text",
    "scale_font": "font_scale",
    "page_numbers": "add_page_numbers",
    "add_page_number": "add_page_numbers",
    "align_shapes": "align_objects",
    "distribute": "align_objects",
    "distribute_objects": "align_objects",
    "copy_object": "duplicate_object",
    "clone_object": "duplicate_object",
    "zorder": "z_order",
    "reorder_z": "z_order",
    "layer": "z_order",
    "modify_table": "table_mod",
    "table_row": "table_mod",
    "table_col": "table_mod",
    "swap_image": "replace_image",
    "change_image": "replace_image",
    "background": "slide_background",
    "set_background": "slide_background",
    # v0.3 C 组：多步规划 / 撤销（工具，不是编辑操作）
    "plan": "plan",
    "make_plan": "plan",
    "plan_steps": "plan",
    "undo_last": "undo_last",
    "undo": "undo_last",
    "revert_last": "undo_last",
    # v0.6：渲染验证闭环（多模态自检）
    "vision_check": "vision_check",
    "render_check": "vision_check",
    "look": "vision_check",
    "self_check": "vision_check",
    # v0.5：重主题 / 调色 / 切换动画 / 隐藏页 / 元数据 / 替代文本 / 自修
    "theme_rebrand": "theme_rebrand",
    "set_theme": "theme_rebrand",
    "rebrand": "theme_rebrand",
    "recolor": "recolor",
    "replace_color": "recolor",
    "color_mapping": "recolor",
    "set_transition": "set_transition",
    "transition": "set_transition",
    "slide_transition": "set_transition",
    "hide_slide": "hide_slide",
    "hide": "hide_slide",
    "show_slide": "show_slide",
    "unhide_slide": "show_slide",
    "edit_props": "edit_props",
    "set_props": "edit_props",
    "doc_props": "edit_props",
    "set_alt_text": "set_alt_text",
    "alt_text": "set_alt_text",
    "fix_issues": "fix_issues",
    "lint_fix": "fix_issues",
    # v0.7：原生图表创建补通（edits 早有实现）/ 段落排版 / 文本框自适应 / 分节 / 原始 XML
    "add_chart": "add_chart",
    "new_chart": "add_chart",
    "create_chart": "add_chart",
    "insert_chart": "add_chart",
    "paragraph_format": "paragraph_format",
    "format_paragraphs": "paragraph_format",
    "set_text_fit": "set_text_fit",
    "text_fit": "set_text_fit",
    "set_sections": "set_sections",
    "sections": "set_sections",
    "inspect_xml": "inspect_xml",
    "read_xml": "inspect_xml",
    "get_xml": "inspect_xml",
    # v0.7：形状样式 / 图片编辑 / 表格样式 / 画形状与线条 / 组合 / 表格转图表 / 大纲生成页面
    "set_shape_style": "set_shape_style",
    "shape_style": "set_shape_style",
    "style_shape": "set_shape_style",
    "edit_picture": "edit_picture",
    "picture_edit": "edit_picture",
    "crop_picture": "edit_picture",
    "table_style": "table_style",
    "style_table": "table_style",
    "add_shape": "add_shape",
    "insert_shape": "add_shape",
    "draw_shape": "add_shape",
    "add_line": "add_line",
    "insert_line": "add_line",
    "add_connector": "add_line",
    "group_objects": "group_objects",
    "group_shapes": "group_objects",
    "ungroup": "ungroup",
    "ungroup_objects": "ungroup",
    "ungroup_shapes": "ungroup",
    "chart_from_table": "chart_from_table",
    "table_to_chart": "chart_from_table",
    "table_chart": "chart_from_table",
    "add_outline_slides": "add_outline_slides",
    "outline_slides": "add_outline_slides",
    "from_outline": "add_outline_slides",
    # v0.7：AI 文案改写 / 一致性检查（工具）
    "rewrite_text": "rewrite_text",
    "rewrite_texts": "rewrite_text",
    "consistency_check": "consistency_check",
    "check_consistency": "consistency_check",
    "consistency": "consistency_check",
}

# slide-level operations submitted through propose_operations like any other op
SLIDE_ACTIONS = {"duplicate_slide", "add_slide", "delete_slide", "move_slide", "add_outline_slides"}

# v0.3 batch / enhanced edit operations routed to edits.apply_patches_to_file
V03_ACTIONS = {
    "font_unify",
    "replace_text",
    "align_objects",
    "duplicate_object",
    "z_order",
    "table_mod",
    "replace_image",
    "slide_background",
    "add_page_numbers",
    "font_scale",
    # v0.4 A
    "batch_slide_ops",
    "apply_layout",
    "insert_summary",
    "edit_chart",
    "edit_notes",
    "highlight_text",
    "set_hyperlink",
    "remove_hyperlink",
    # v0.5：重主题 / 调色板 / 切换动画 / 隐藏页 / 元数据 / 替代文本 / 自修
    "theme_rebrand",
    "recolor",
    "set_transition",
    "hide_slide",
    "show_slide",
    "edit_props",
    "set_alt_text",
    "fix_issues",
    # v0.7：原生图表创建 / 段落排版 / 文本框自适应 / 分节
    "add_chart",
    "paragraph_format",
    "set_text_fit",
    "set_sections",
    # v0.7：形状样式 / 图片编辑 / 表格样式 / 画形状与线条 / 组合 / 表格转图表
    "set_shape_style",
    "edit_picture",
    "table_style",
    "add_shape",
    "add_line",
    "group_objects",
    "ungroup",
    "chart_from_table",
}

TOOL_NAMES = {
    "outline",
    "read_slides",
    "search_text",
    "read_table",
    "inspect_shapes",
    "read_notes",
    "inspect_xml",
    "propose_operations",
    "plan",
    "undo_last",
    "vision_check",
    "rewrite_text",
    "consistency_check",
    "finish",
}

FOOTER_HINT_RE = re.compile(
    r"页脚|頁腳|页码|頁碼|页眉|頁眉|footer|page\s*number|header|版权|版權|copyright|"
    r"logo|标志|標誌|日期",
    re.IGNORECASE,
)
# 指令里明确要求整份生效（全局替换/统一字体等）时，自动把处理范围扩成整份，
# 否则 deck 级批量操作会被范围校验挡下
DECK_INTENT_RE = re.compile(
    r"全局|整份|全文|通篇|整套|所有页|所有幻灯片|所有页面|全部页|全部幻灯片|全部页面|"
    r"每一页|每一页|各页|跨页|全篇|所有文字|全部文字",
)
NUMBER_ONLY_RE = re.compile(r"^\d{1,4}$")
COLOR_RE = re.compile(r"^[0-9A-F]{6}$")
# add_chart 的规范类型名（中文别名在 store 里归一到这些；与 edits._CHART_TYPE_ALIASES 对齐）
_CANONICAL_CHART_TYPES = ("column", "bar_h", "line", "pie", "area", "doughnut")
# 只给走得通的路：指令一旦点名了页面，自动扩范围不会生效，
# 所以不再建议「在指令里写全局/整份后重发」
_DECK_SCOPE_HINT = "该操作作用于整份文稿，需要整份范围；请让用户把范围切到「整份文稿」后重发"
# v0.7：形状的 prst → 规范英文名（SHAPE_KINDS 的键之一；add_shape 的 kind 归一到它）
_SHAPE_PRST_NAMES = {prst: english for english, _zh, prst in shapes_draw._KINDS}
# 线条虚线的 OOXML 取值 → 引擎认的友好名（dashDotDot 写作 lgDashDotDot，回填时要还原成键名）
_LINE_DASH_NAMES = {value: key for key, value in shapes_draw._DASH_STYLES.items()}
# v0.7：rewrite_text / consistency_check 工具
MAX_REPORT_ISSUES = 15      # consistency_check 观察结果里最多列多少条 issue
MAX_REPORT_REASONS = 6      # rewrite_text 观察结果里最多列多少类跳过原因
MAX_PROP_CHARS = 500        # 单个文档属性的长度上限
# stream_chat_json 只认顶层 JSON 对象，而规划器文本模式的提示要的是 JSON 数组：
# 追加这句让模型把数组包进 items 键下（规划器的解析器认这层包装；与 main.REWRITE_WRAP_INSTRUCTION 同文）
REWRITE_WRAP_INSTRUCTION = (
    "\n输出包装：最外层必须是一个 JSON 对象，把结果数组放在 items 键下返回，"
    '形如 {"items": [{"id": "对象 id", "text": "新文本"}]}；数组元素与上述规则完全一致。'
)
# 一致性检查类型的中文名（consistency.KIND_LABELS 只列了可自动修复的那几类）
_CONSISTENCY_KIND_LABELS = {
    "term_case": "术语大小写", "punctuation_width": "标点全半角", "quote_style": "引号样式",
    "ellipsis": "省略号写法", "duplicate_punct": "重复标点", "space_before_punct": "标点前空格",
    "edge_whitespace": "多余空格", "number_format": "数字格式", "date_format": "日期格式",
    "spacing_cjk_latin": "中英文间距", "leftover_placeholder": "残留占位符",
}


def _as_int(value: Any) -> Optional[int]:
    if isinstance(value, bool) or value is None:
        return None
    try:
        return int(round(float(value)))
    except (TypeError, ValueError):
        return None


def _slide_index_of(entry: Dict[str, Any]) -> int:
    """0-based slide_index, -1 when missing. ``or -1`` would also map slide 0
    (the first page) to -1, breaking every operation that targets it."""
    try:
        return int(entry.get("slide_index"))
    except (TypeError, ValueError):
        return -1


def _as_float(value: Any) -> Optional[float]:
    if isinstance(value, bool) or value is None:
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _finite_float(value: Any) -> Optional[float]:
    """_as_float 再排除 NaN/Inf：图表数值 / 排版参数里混进来时按非法处理。"""
    number = _as_float(value)
    return number if number is not None and math.isfinite(number) else None


def _as_bool(value: Any) -> Optional[bool]:
    if isinstance(value, bool):
        return value
    if value is None:
        return None
    if isinstance(value, (int, float)):
        return bool(value)
    text = str(value).strip().lower()
    if text in ("1", "true", "yes", "y", "是", "加粗"):
        return True
    if text in ("0", "false", "no", "n", "否"):
        return False
    return None


def _engine_reason(exc: BaseException, prefix: str) -> str:
    """引擎 ValueError 的中文说明；去掉函数名前缀（如 'set_shape_style: '），与其余操作的理由同一风格。"""
    text = str(exc).strip() or "参数无效"
    marker = prefix + ": "
    return text[len(marker):] if text.startswith(marker) else text


def _tidy(value: Any) -> Any:
    """引擎归一后的参数：去掉 None 值的键，整数值的 float 写成 int（卡片 / 去重键稳定）。"""
    if isinstance(value, dict):
        return {key: _tidy(item) for key, item in value.items() if item is not None}
    if isinstance(value, list):
        return [_tidy(item) for item in value]
    if isinstance(value, float) and value.is_integer():
        return int(value)
    return value


def _json_key(value: Any) -> str:
    return json.dumps(value, ensure_ascii=False, sort_keys=True)


def _emu_int(value: Any) -> Optional[int]:
    """整数 EMU：int（含 Length）与整数值的 float；bool、带小数、字符串都不算（与 shapes_draw._int 一致）。"""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    if isinstance(value, float) and not value.is_integer():
        return None
    return int(value)


def _chart_type_label(chart_type: str) -> str:
    """规范图表类型名 → 中文（取 _CHART_TYPE_ALIASES 里同一枚举的第一个中文别名）。"""
    wanted = edits._CHART_TYPE_ALIASES[chart_type]
    chinese = [alias for alias in edits._CHART_TYPE_ALIASES
               if not alias.isascii() and edits._CHART_TYPE_ALIASES[alias] == wanted]
    return chinese[0] if chinese else chart_type


def _style_target_error(entry: Dict[str, Any], shape_id: str, action: str) -> Optional[str]:
    """set_shape_style 不接的目标：组合 / 表格 / 单元格 / 图表 / SmartArt（引擎只写 sp / pic / cxnSp 的 spPr）。"""
    kind = str(entry.get("kind") or "")
    if kind == "group":
        return f"{action} 不支持组合对象：{shape_id}；请对组内成员逐个设置（read_slides 可取组内 shape_id）"
    if kind in ("table", "table_cell"):
        return f"{action} 不支持表格：{shape_id}；表格样式请用 table_style"
    if kind == "chart":
        return f"{action} 不支持图表对象：{shape_id}"
    if kind in ("smartart", "smartart_node"):
        return f"{action} 不支持 SmartArt 对象：{shape_id}（SmartArt 只能改文字）"
    return None


def _whitespace_only_patch(patch: Dict[str, Any]) -> bool:
    """只差空白的 edit：store 会按「新文本与原文相同」拒掉（这类修正只能走 /apply 直通路径）。"""
    return edits.normalize_text(patch.get("before")) == edits.normalize_text(patch.get("after"))


def _count_reasons(entries: List[Dict[str, Any]]) -> List[Tuple[str, int]]:
    """跳过原因按出现次数降序（平局按字典序）→ [(reason, count)]。"""
    counts: Dict[str, int] = {}
    for entry in entries:
        reason = str((entry or {}).get("reason") or "未知原因")
        counts[reason] = counts.get(reason, 0) + 1
    return sorted(counts.items(), key=lambda item: (-item[1], item[0]))


def _reasons_text(entries: List[Dict[str, Any]]) -> str:
    """'原因甲 ×2、原因乙 ×1'（最多 MAX_REPORT_REASONS 类，其余归为「等」）。"""
    ranked = _count_reasons(entries)
    shown = ranked[:MAX_REPORT_REASONS]
    parts = [f"{reason} ×{count}" for reason, count in shown]
    if len(ranked) > len(shown):
        parts.append(f"等共 {len(ranked)} 类")
    return "、".join(parts)


def _clip(value: Any, limit: int) -> str:
    text = str(value if value is not None else "")
    if len(text) <= limit:
        return text
    return text[: max(0, limit - 1)] + "…"


def _normalize_text(value: Any) -> str:
    return edits.normalize_text(value)


def _alignment_name(value: Any) -> Optional[str]:
    if value is None:
        return None
    text = str(value).strip().upper().replace("PP_ALIGN.", "")
    token = re.split(r"[\s(（]", text, maxsplit=1)[0]
    aliases = {
        "左对齐": "LEFT",
        "居中": "CENTER",
        "右对齐": "RIGHT",
        "两端对齐": "JUSTIFY",
        "分散对齐": "DISTRIBUTE",
    }
    if token in ALIGNMENTS:
        return token
    return aliases.get(str(value).strip())


def _normalize_style(raw: Any) -> Dict[str, Any]:
    if not isinstance(raw, dict):
        return {}
    style: Dict[str, Any] = {}
    size = _as_float(
        raw.get("font_size_pt") if "font_size_pt" in raw else raw.get("font_size", raw.get("size"))
    )
    if size is not None and 1 <= size <= 400:
        style["font_size_pt"] = int(size) if float(size).is_integer() else round(size, 2)
    name = raw.get("font_name", raw.get("font"))
    if isinstance(name, str) and name.strip():
        style["font_name"] = name.strip()[:100]
    for key in ("bold", "italic"):
        if key in raw:
            flag = _as_bool(raw.get(key))
            if flag is not None:
                style[key] = flag
    color = raw.get("color", raw.get("font_color"))
    if isinstance(color, str) and color.strip():
        value = color.strip().lstrip("#").upper()
        if len(value) == 3 and all(ch in "0123456789ABCDEF" for ch in value):
            value = "".join(ch * 2 for ch in value)
        if COLOR_RE.fullmatch(value):
            style["color"] = value
    alignment = _alignment_name(raw.get("alignment", raw.get("align")))
    if alignment:
        style["alignment"] = alignment
    return style


def _has_style_fields(raw: Dict[str, Any]) -> bool:
    return any(key in raw for key in STYLE_KEYS)


def _safe_emit(emit: EventEmitter, event: str, data: Dict[str, Any]) -> None:
    try:
        emit(event, data)
    except Exception:
        pass


def _cm_bbox(value: Any) -> Optional[Dict[str, float]]:
    if not isinstance(value, dict):
        return None
    try:
        return {
            "x": round(float(value.get("x") or 0) / EMU_PER_CM, 2),
            "y": round(float(value.get("y") or 0) / EMU_PER_CM, 2),
            "w": round(float(value.get("w") or 0) / EMU_PER_CM, 2),
            "h": round(float(value.get("h") or 0) / EMU_PER_CM, 2),
        }
    except (TypeError, ValueError):
        return None


def _slide_title(objects: List[Dict[str, Any]]) -> str:
    candidates: List[Tuple[Tuple[Any, ...], str]] = []
    for obj in objects:
        if obj.get("kind") != "text":
            continue
        raw = str(obj.get("text") or "").strip()
        if not raw:
            continue
        first = raw.split("\n", 1)[0].strip()
        if not first or NUMBER_ONLY_RE.fullmatch(first):
            continue
        bbox = obj.get("bbox_emu") or {}
        size = obj.get("slide_size_emu") or {}
        try:
            top_ratio = float(bbox.get("y") or 0) / max(1, int(size.get("height") or 1))
        except (TypeError, ValueError):
            top_ratio = 1.0
        font = _as_float(obj.get("font_size_pt")) or 0.0
        score = (0 if top_ratio < 0.3 else 1, 1 if obj.get("grouped") else 0, -font)
        candidates.append((score, first))
    if not candidates:
        return "（无文本）"
    candidates.sort(key=lambda item: item[0])
    return ai.clean_text(candidates[0][1], 60) or "（无文本）"


def _style_fields(obj: Dict[str, Any]) -> Dict[str, Any]:
    values: Dict[str, Any] = {}
    for key in STYLE_KEYS:
        if obj.get(key) is not None:
            values[key] = obj[key]
    if values.get("alignment") is not None:
        values["alignment"] = _alignment_name(values["alignment"]) or str(values["alignment"])
    return values


def _object_brief(obj: Dict[str, Any]) -> Dict[str, Any]:
    kind = "table_cell" if obj.get("kind") == "table_cell" else str(obj.get("kind") or "shape")
    brief: Dict[str, Any] = {
        "shape_id": obj.get("shape_id"),
        "kind": kind,
        "text": _clip(obj.get("text"), 420),
        "bbox_cm": _cm_bbox(obj.get("bbox_emu")),
        "grouped": bool(obj.get("grouped")),
    }
    if obj.get("shape_name") and kind == "text":
        brief["shape_name"] = _clip(obj.get("shape_name"), 50)
    if obj.get("parent_shape_id"):
        brief["parent_shape_id"] = obj.get("parent_shape_id")
    style = _style_fields(obj)
    if style:
        brief.update(style)
    if kind == "table_cell":
        for key in ("table_shape_id", "row", "col", "row_span", "col_span"):
            if obj.get(key) is not None:
                brief[key] = obj.get(key)
    return brief


def _object_detail(obj: Dict[str, Any]) -> Dict[str, Any]:
    detail = _object_brief(obj)
    detail["text"] = _clip(obj.get("text"), 2000)
    detail["bbox_emu"] = obj.get("bbox_emu")
    detail["deletable"] = bool(obj.get("deletable"))
    detail["movable"] = bool(obj.get("movable"))
    detail["resizable"] = bool(obj.get("resizable"))
    if obj.get("group_path"):
        detail["group_path"] = obj.get("group_path")
    if obj.get("empty_cell"):
        detail["empty_cell"] = True
    return detail


def _table_summary(table: Dict[str, Any]) -> Dict[str, Any]:
    slide_index = (_slide_index_of(table) if table.get("slide_index") is not None else 0)
    return {
        "shape_id": table.get("shape_id"),
        "slide_index": slide_index,
        "page": slide_index + 1,
        "name": _clip(table.get("name"), 50),
        "rows": table.get("rows"),
        "cols": table.get("cols"),
        "bbox_cm": _cm_bbox(table.get("bbox_emu")),
        "cell_count": table.get("cell_count"),
        "editable_cells": table.get("editable_cells"),
        "grouped": bool(table.get("grouped")),
    }


class _DeckView:
    def __init__(
        self,
        objects: List[Dict[str, Any]],
        elements: List[Dict[str, Any]],
        tables: List[Dict[str, Any]],
        total_slides: int,
        scope_slides: List[int],
        slide_size: Optional[Dict[str, Any]],
        notes: Optional[List[Dict[str, Any]]] = None,
        pptx_path: Optional[Any] = None,
    ) -> None:
        self.objects = [obj for obj in objects if obj.get("shape_id") is not None]
        self.notes = [item for item in (notes or []) if isinstance(item, dict)]
        self.elements = [elem for elem in elements if elem.get("shape_id") is not None]
        self.tables = [table for table in tables if table.get("shape_id") is not None]
        # v0.7 inspect_xml：原始 OOXML 只能从文稿文件读；调用方不传时该工具报不可用
        self.pptx_path = pptx_path
        self._xml_prs = None
        self.total_slides = max(0, int(total_slides))
        self.scope_slides = sorted({int(index) for index in scope_slides})
        self.scope_set = set(self.scope_slides)
        self.default_slide = self.scope_slides[0] if len(self.scope_slides) == 1 else None
        size = slide_size if isinstance(slide_size, dict) else {}
        self.slide_w = int(size.get("width") or DEFAULT_SLIDE_WIDTH)
        self.slide_h = int(size.get("height") or DEFAULT_SLIDE_HEIGHT)

        self.object_by_id = {str(obj["shape_id"]): obj for obj in self.objects}
        self.element_by_id = {str(elem["shape_id"]): elem for elem in self.elements}
        self.table_by_id = {str(table["shape_id"]): table for table in self.tables}
        self.objects_by_slide: Dict[int, List[Dict[str, Any]]] = {}
        self.elements_by_slide: Dict[int, List[Dict[str, Any]]] = {}
        self.tables_by_slide: Dict[int, List[Dict[str, Any]]] = {}
        for obj in self.objects:
            try:
                self.objects_by_slide.setdefault(int(obj["slide_index"]), []).append(obj)
            except (KeyError, TypeError, ValueError):
                continue
        for elem in self.elements:
            try:
                self.elements_by_slide.setdefault(int(elem["slide_index"]), []).append(elem)
            except (KeyError, TypeError, ValueError):
                continue
        for table in self.tables:
            try:
                self.tables_by_slide.setdefault(int(table["slide_index"]), []).append(table)
            except (KeyError, TypeError, ValueError):
                continue

        self.child_counts: Dict[str, int] = {}
        for elem in self.elements:
            parent = elem.get("parent_shape_id")
            if parent:
                self.child_counts[str(parent)] = self.child_counts.get(str(parent), 0) + 1

        self.covered: Dict[str, set] = {}
        for obj in self.objects:
            if obj.get("kind") != "table_cell":
                continue
            table_id = str(obj.get("table_shape_id") or "")
            if not table_id:
                continue
            try:
                row = int(obj.get("row") or 0)
                col = int(obj.get("col") or 0)
                row_span = max(1, int(obj.get("row_span") or 1))
                col_span = max(1, int(obj.get("col_span") or 1))
            except (TypeError, ValueError):
                continue
            covered = self.covered.setdefault(table_id, set())
            for rr in range(row, row + row_span):
                for cc in range(col, col + col_span):
                    covered.add((rr, cc))

    def is_scoped(self, slide_index: int) -> bool:
        return int(slide_index) in self.scope_set

    def resolve_text_target(self, shape_id: str) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        cell_ref = edits.parse_cell_id(shape_id)
        if cell_ref:
            table_id, row, col = cell_ref
            table = self.table_by_id.get(table_id)
            if table is None:
                return None, "表格不存在，请先 read_table 确认"
            try:
                slide_index = int(table.get("slide_index"))
                rows = int(table.get("rows") or 0)
                cols = int(table.get("cols") or 0)
            except (TypeError, ValueError):
                return None, "表格元数据异常"
            if not self.is_scoped(slide_index):
                return None, "表格不在当前处理范围"
            if row < 0 or col < 0 or row >= rows or col >= cols:
                return None, "单元格行列超出表格范围"
            obj = self.object_by_id.get(shape_id)
            if obj is not None:
                if not self.is_scoped(_slide_index_of(obj)):
                    return None, "对象不在当前处理范围"
                return obj, None
            if (row, col) in self.covered.get(table_id, set()):
                return None, "该坐标属于合并单元格，请使用合并起始单元格"
            pseudo = {
                "shape_id": shape_id,
                "slide_index": slide_index,
                "kind": "table_cell",
                "text": "",
                "bbox_emu": None,
                "table_shape_id": table_id,
                "row": row,
                "col": col,
                "row_span": 1,
                "col_span": 1,
                "table_rows": rows,
                "table_cols": cols,
                "shape_name": f"{table.get('name') or '表格'} / R{row + 1}C{col + 1}",
                "grouped": bool(table.get("grouped")),
                "deletable": False,
                "movable": False,
                "resizable": False,
                "empty_cell": True,
            }
            return pseudo, None
        obj = self.object_by_id.get(shape_id)
        if obj is None:
            return None, "对象不存在，请先读取页面或使用 search_text 查找"
        if not self.is_scoped(_slide_index_of(obj)):
            return None, "对象不在当前处理范围"
        if obj.get("kind") == "shape" and obj.get("has_text_frame"):
            return obj, None  # v0.7：给没有文字的形状（色块、箭头）加字
        if obj.get("kind") not in ("text", "table_cell", "smartart_node"):
            return None, "该对象没有可编辑文本"
        return obj, None

    def resolve_geometry_target(self, shape_id: str) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        if edits.parse_cell_id(shape_id):
            return None, "表格单元格不支持几何调整"
        obj = self.object_by_id.get(shape_id)
        if obj is not None:
            if not self.is_scoped(_slide_index_of(obj)):
                return None, "对象不在当前处理范围"
            if obj.get("kind") == "table_cell":
                return None, "表格单元格不支持几何调整"
            if obj.get("grouped"):
                return None, "分组内的对象不能移动或缩放"
            return obj, None
        elem = self.element_by_id.get(shape_id)
        if elem is not None:
            if not self.is_scoped(_slide_index_of(elem)):
                return None, "对象不在当前处理范围"
            if elem.get("grouped"):
                return None, "分组内的对象不能移动或缩放"
            return elem, None
        return None, "对象不存在"

    def resolve_delete_target(self, shape_id: str) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        if edits.parse_cell_id(shape_id):
            return None, "表格单元格不能删除"
        obj = self.object_by_id.get(shape_id)
        if obj is not None and obj.get("kind") == "shape" and not obj.get("grouped") and obj.get("deletable"):
            # v0.7：没有文字的形状（色块、箭头、线条）也在 objects 里（kind=shape），同样可删；
            # 仍然只放行普通形状与线条（XML 标签 sp / cxnSp），媒体、嵌入对象不在此列。
            elem = self.element_by_id.get(shape_id)
            if elem is None or elem.get("tag") in ("sp", "cxnSp"):
                if not self.is_scoped(_slide_index_of(obj)):
                    return None, "对象不在当前处理范围"
                return obj, None
        if obj is None:
            # v0.7：没有文字的形状（色块、箭头、线条）只出现在 elements 里。允许删除非组合的
            # 普通形状与线条，否则画出来的东西删不掉；图片、嵌入对象、媒体、表格仍不可删。
            elem = self.element_by_id.get(shape_id)
            if (
                elem is not None
                and elem.get("tag") in ("sp", "cxnSp")
                and not elem.get("grouped")
            ):
                if not self.is_scoped(_slide_index_of(elem)):
                    return None, "对象不在当前处理范围"
                return {
                    "shape_id": shape_id,
                    "shape_name": elem.get("name"),
                    "kind": elem.get("kind"),
                    "slide_index": _slide_index_of(elem),
                    "text": "",
                    "grouped": False,
                    "deletable": True,
                }, None
            return None, "对象不存在"
        if not self.is_scoped(_slide_index_of(obj)):
            return None, "对象不在当前处理范围"
        if obj.get("kind") != "text" or obj.get("grouped") or not obj.get("deletable"):
            return None, "只能删除非分组的普通文本对象、形状或线条"
        return obj, None

    def inspect(self, shape_id: str) -> Dict[str, Any]:
        obj = self.object_by_id.get(shape_id)
        if obj is not None:
            if not self.is_scoped(_slide_index_of(obj)):
                return {"shape_id": shape_id, "error": "对象不在当前处理范围"}
            detail = _object_detail(obj)
            if obj.get("kind") == "table_cell":
                table = self.table_by_id.get(str(obj.get("table_shape_id") or ""))
                if table is not None:
                    detail["table"] = _table_summary(table)
            return detail
        elem = self.element_by_id.get(shape_id)
        if elem is not None:
            if not self.is_scoped(_slide_index_of(elem)):
                return {"shape_id": shape_id, "error": "对象不在当前处理范围"}
            slide_index = (_slide_index_of(elem) if elem.get("slide_index") is not None else 0)
            detail = {
                "shape_id": elem.get("shape_id"),
                "kind": elem.get("kind"),
                "slide_index": slide_index,
                "page": slide_index + 1,
                "name": _clip(elem.get("name"), 60),
                "bbox_emu": elem.get("bbox_emu"),
                "bbox_cm": _cm_bbox(elem.get("bbox_emu")),
                "grouped": bool(elem.get("grouped")),
                "parent_shape_id": elem.get("parent_shape_id"),
                "group_path": elem.get("group_path") or [],
                "child_count": self.child_counts.get(shape_id, 0),
            }
            table = self.table_by_id.get(shape_id)
            if table is not None:
                detail["table"] = _table_summary(table)
                detail["hint"] = "表格内容请用 read_table 读取"
            return detail
        table = self.table_by_id.get(shape_id)
        if table is not None:
            if not self.is_scoped(_slide_index_of(table)):
                return {"shape_id": shape_id, "error": "表格不在当前处理范围"}
            return {"shape_id": shape_id, **_table_summary(table)}
        target, error = self.resolve_text_target(shape_id)
        if target is not None and target.get("empty_cell"):
            return _object_detail(target)
        return {"shape_id": shape_id, "error": error or "对象不存在"}

    def _xml_presentation(self):
        """v0.7 inspect_xml 用：惰性打开文稿文件（仅首次调用）；没传路径或读不了返回 None。"""
        if self._xml_prs is None:
            if not self.pptx_path:
                return None
            try:
                from pptx import Presentation

                self._xml_prs = Presentation(str(self.pptx_path))
            except Exception:  # noqa: BLE001 — 文件缺失/损坏：报不可用，异常文本可能带路径不外露
                self._xml_prs = False
        return self._xml_prs or None

    def inspect_xml(self, args: Dict[str, Any]) -> Dict[str, Any]:
        """v0.7：原始 OOXML 观察（只读）。

        {"shape_id": "s0_id2"} → 该对象的元素 XML：组本身与组内子对象都按 parser 的
        s{n}_id{m} 命名、用 edits.find_shape 递归解析；单元格给 a:tc、表格给 graphicFrame、
        SmartArt 节点给其 graphicFrame；{"slide_index": 3} → 整页 XML。XML 截断到
        MAX_XML_CHARS 并标 truncated；观察结果不含任何文件路径。
        """
        shape_id = str(args.get("shape_id") or args.get("target_id") or args.get("id") or "").strip()
        slide_raw = args.get("slide_index")
        if not shape_id and slide_raw is None:
            return {"error": "inspect_xml 需要 shape_id（看某个对象）或 slide_index（看整页，0-based）"}
        prs = self._xml_presentation()
        if prs is None:
            return {
                "error": "inspect_xml 暂不可用：未接入文稿文件" + ("（文件无法读取）" if self.pptx_path else ""),
                "hint": "请改用 inspect_shapes / read_slides 获取信息，不要重复调用 inspect_xml",
            }
        if not shape_id:
            index = _as_int(slide_raw)
            if index is None or not self.is_scoped(index):
                return {"error": "slide_index 不在当前处理范围", "available": self.scope_slides}
            if index >= len(prs.slides):
                return {"error": "页码超出范围，请重新 read_slides", "total_slides": len(prs.slides)}
            xml = prs.slides[index]._element.xml
            return {
                "slide_index": index,
                "page": index + 1,
                "xml": xml[:MAX_XML_CHARS],
                "truncated": len(xml) > MAX_XML_CHARS,
            }
        detail = self.inspect(shape_id)
        if detail.get("error"):
            return {"shape_id": shape_id, "error": detail["error"]}
        prefix = re.match(r"^s(\d+)_", shape_id)
        slide_index = _as_int(detail.get("slide_index"))
        if slide_index is None and prefix:
            slide_index = int(prefix.group(1))
        if slide_index is None or not self.is_scoped(slide_index):
            return {"shape_id": shape_id, "error": "对象不在当前处理范围"}
        if slide_index >= len(prs.slides):
            return {"shape_id": shape_id, "error": "页码超出范围，请重新 read_slides"}
        slide = prs.slides[slide_index]
        cell_ref = edits.parse_cell_id(shape_id)
        node_match = edits.SMARTART_NODE_ID_RE.fullmatch(shape_id)
        element = None
        if cell_ref:
            cell = edits.find_table_cell(slide, shape_id)
            element = cell._tc if cell is not None else None
        else:
            # find_shape 与 edit 同一套解析：s{n}_id{m} 递归进组，s{n}_sh{k} 按序号
            shape = edits.find_shape(slide, node_match.group(1) if node_match else shape_id)
            element = shape._element if shape is not None else None
        if element is None:
            return {"shape_id": shape_id, "error": "对象不存在，请先 read_slides / inspect_shapes 确认"}
        xml = element.xml
        kind = detail.get("kind") or ("table" if self.table_by_id.get(shape_id) else None)
        return {
            "shape_id": shape_id,
            "slide_index": slide_index,
            "page": slide_index + 1,
            "name": detail.get("shape_name") or detail.get("name"),
            "kind": kind,
            "bbox_emu": detail.get("bbox_emu"),
            "xml": xml[:MAX_XML_CHARS],
            "truncated": len(xml) > MAX_XML_CHARS,
        }


def _tool_outline(view: _DeckView) -> Dict[str, Any]:
    slides: List[Dict[str, Any]] = []
    for index in range(view.total_slides):
        objs = view.objects_by_slide.get(index, [])
        texts = [obj for obj in objs if obj.get("kind") == "text"]
        table_cells = [obj for obj in objs if obj.get("kind") == "table_cell"]
        table_metas = view.tables_by_slide.get(index, [])
        visuals = [
            elem
            for elem in view.elements_by_slide.get(index, [])
            if elem.get("kind") in ("picture", "chart", "group", "shape") and not elem.get("grouped")
        ]
        slides.append(
            {
                "slide_index": index,
                "page": index + 1,
                "title": _slide_title(texts),
                "text_count": len(texts),
                "table_cell_count": len(table_cells),
                "table_count": len(table_metas),
                "visual_count": len(visuals),
                "in_scope": index in view.scope_set,
            }
        )
    return {"total_slides": view.total_slides, "scope_slides": view.scope_slides, "slides": slides}


def _tool_read_notes(view: _DeckView, args: Dict[str, Any]) -> Dict[str, Any]:
    """读取演讲者备注（默认当前范围前 8 页，可按 slide_indices 过滤）。"""
    raw = args.get("slide_indices")
    if raw is None:
        raw = args.get("slide_index")
    if raw is None:
        raw = view.scope_slides[:8]
    if not isinstance(raw, list):
        raw = [raw]
    requested: List[int] = []
    for value in raw:
        index = _as_int(value)
        if index is not None and view.is_scoped(index):
            requested.append(index)
    if not requested:
        requested = view.scope_slides[:8]
    wanted = set(requested)
    notes = []
    for item in view.notes:
        try:
            index = int(item.get("slide_index"))
        except (TypeError, ValueError):
            continue
        if index in wanted:
            notes.append(
                {
                    "slide_index": index,
                    "page": index + 1,
                    "text": str(item.get("text") or ""),
                }
            )
    notes.sort(key=lambda item: item["slide_index"])
    return {
        "notes": notes,
        "hint": "edit_notes 可写备注（空文本清空）；批量生成备注时逐页给简短讲稿要点",
    }


def _tool_read_slides(view: _DeckView, args: Dict[str, Any]) -> Dict[str, Any]:
    raw = args.get("slide_indices")
    if raw is None:
        raw = args.get("slide_index")
    if raw is None:
        raw = args.get("pages")
    if raw is None:
        raw = view.scope_slides[:4]
    if not isinstance(raw, list):
        raw = [raw]
    requested: List[int] = []
    ignored: List[Any] = []
    for value in raw:
        index = _as_int(value)
        if index is None:
            ignored.append(value)
            continue
        if index in view.scope_set:
            if index not in requested:
                requested.append(index)
        else:
            ignored.append(index)
    if not requested:
        return {"error": "slide_indices 不在当前处理范围", "available": view.scope_slides}
    requested = requested[:4]
    budget = MAX_TOOL_RESULT_CHARS
    slides: List[Dict[str, Any]] = []
    omitted = 0
    for index in requested:
        objs = view.objects_by_slide.get(index, [])
        texts = [obj for obj in objs if obj.get("kind") == "text"]
        section: Dict[str, Any] = {
            "slide_index": index,
            "page": index + 1,
            "title": _slide_title(texts),
            "objects": [],
            "tables": [],
            "visuals": [],
        }
        for obj in objs:
            brief = _object_brief(obj)
            cost = len(json.dumps(brief, ensure_ascii=False))
            if budget - cost < 700:
                omitted += 1
                continue
            section["objects"].append(brief)
            budget -= cost
        for table in view.tables_by_slide.get(index, [])[:8]:
            summary = _table_summary(table)
            summary.pop("page", None)
            summary.pop("grouped", None)
            section["tables"].append(summary)
        visuals = [
            elem
            for elem in view.elements_by_slide.get(index, [])
            if elem.get("kind") in ("picture", "chart", "group", "shape") and not elem.get("grouped")
        ]
        for elem in visuals[:12]:
            item = {
                "shape_id": elem.get("shape_id"),
                "kind": elem.get("kind"),
                "name": _clip(elem.get("name"), 40),
                "bbox_cm": _cm_bbox(elem.get("bbox_emu")),
            }
            if elem.get("kind") == "group":
                item["children"] = view.child_counts.get(str(elem.get("shape_id")), 0)
            section["visuals"].append(item)
        slides.append(section)
    result: Dict[str, Any] = {
        "slides": slides,
        "scope_slides": view.scope_slides,
        "ignored_slides": ignored,
    }
    if omitted:
        result["omitted_objects"] = omitted
        result["note"] = "对象过多已截断，可缩小页码范围或用 search_text/inspect_shapes 精查"
    return result


def _tool_search_text(view: _DeckView, args: Dict[str, Any]) -> Dict[str, Any]:
    query = str(args.get("query") or args.get("text") or args.get("keyword") or "").strip()
    if not query:
        return {"error": "query 不能为空"}
    needle = query.casefold()
    compact_needle = _normalize_text(query)
    matches: List[Dict[str, Any]] = []
    total = 0
    for obj in view.objects:
        if not view.is_scoped(_slide_index_of(obj)):
            continue
        text = str(obj.get("text") or "")
        lower = text.casefold()
        compact = _normalize_text(text)
        if needle not in lower and (not compact_needle or compact_needle not in compact):
            continue
        total += 1
        if len(matches) >= 30:
            continue
        item: Dict[str, Any] = {
            "shape_id": obj.get("shape_id"),
            "slide_index": obj.get("slide_index"),
            "page": (_slide_index_of(obj) if obj.get("slide_index") is not None else 0) + 1,
            "kind": "table_cell" if obj.get("kind") == "table_cell" else obj.get("kind"),
            "text": _clip(text, 180),
        }
        if obj.get("table_shape_id"):
            item["table_shape_id"] = obj.get("table_shape_id")
            item["row"] = obj.get("row")
            item["col"] = obj.get("col")
        matches.append(item)
    return {
        "query": query,
        "count": total,
        "matches": matches,
        "truncated": total > len(matches),
    }


def _tool_read_table(view: _DeckView, args: Dict[str, Any]) -> Dict[str, Any]:
    table_id = str(
        args.get("table_shape_id") or args.get("shape_id") or args.get("table_id") or ""
    ).strip()
    if not table_id:
        return {"error": "缺少 table_shape_id"}
    table = view.table_by_id.get(table_id)
    if table is None:
        return {"error": "表格不存在，请先 read_slides 或 outline 确认"}
    if not view.is_scoped(_slide_index_of(table)):
        return {"error": "表格不在当前处理范围"}
    cells = [
        obj
        for obj in view.objects
        if obj.get("kind") == "table_cell" and str(obj.get("table_shape_id") or "") == table_id
    ]
    cells.sort(key=lambda obj: (int(obj.get("row") or 0), int(obj.get("col") or 0)))
    out_cells: List[Dict[str, Any]] = []
    budget = MAX_TOOL_RESULT_CHARS
    for obj in cells:
        item: Dict[str, Any] = {
            "shape_id": obj.get("shape_id"),
            "row": obj.get("row"),
            "col": obj.get("col"),
            "row_span": obj.get("row_span"),
            "col_span": obj.get("col_span"),
            "text": _clip(obj.get("text"), 600),
        }
        for key in ("font_size_pt", "bold", "italic", "alignment", "color"):
            if obj.get(key) is not None:
                item[key] = _alignment_name(obj[key]) if key == "alignment" else obj[key]
        cost = len(json.dumps(item, ensure_ascii=False))
        if budget - cost < 500:
            break
        out_cells.append(item)
        budget -= cost
    summary = _table_summary(table)
    return {
        "table_shape_id": table_id,
        "slide_index": summary["slide_index"],
        "page": summary["page"],
        "name": summary["name"],
        "rows": summary["rows"],
        "cols": summary["cols"],
        "bbox_cm": summary["bbox_cm"],
        "editable_cells": summary["editable_cells"],
        "cells": out_cells,
        "omitted_cells": max(0, len(cells) - len(out_cells)),
        "note": "只列出非空单元格；合并区域用起始单元格 shape_id",
    }


def _tool_inspect_shapes(view: _DeckView, args: Dict[str, Any]) -> Dict[str, Any]:
    raw = args.get("shape_ids")
    if raw is None:
        raw = args.get("shape_id")
    if raw is None:
        raw = args.get("ids")
    if raw is None:
        return {"error": "缺少 shape_ids"}
    if not isinstance(raw, list):
        raw = [raw]
    shape_ids: List[str] = []
    for value in raw:
        shape_id = str(value or "").strip()
        if shape_id and shape_id not in shape_ids:
            shape_ids.append(shape_id)
    if not shape_ids:
        return {"error": "shape_ids 不能为空"}
    truncated = len(shape_ids) > 8
    shapes = [view.inspect(shape_id) for shape_id in shape_ids[:8]]
    result: Dict[str, Any] = {"shapes": shapes}
    if truncated:
        result["truncated"] = True
    return result


def _tool_inspect_xml(view: _DeckView, args: Dict[str, Any]) -> Dict[str, Any]:
    """原始 OOXML（v0.7）：与 inspect_shapes 同一条读工具路径，只多一次惰性开文件。"""
    return view.inspect_xml(args)


def _dispatch_tool(action: str, args: Dict[str, Any], view: _DeckView) -> Dict[str, Any]:
    if action == "outline":
        return _tool_outline(view)
    if action == "read_slides":
        return _tool_read_slides(view, args)
    if action == "search_text":
        return _tool_search_text(view, args)
    if action == "read_table":
        return _tool_read_table(view, args)
    if action == "inspect_shapes":
        return _tool_inspect_shapes(view, args)
    if action == "read_notes":
        return _tool_read_notes(view, args)
    if action == "inspect_xml":
        return _tool_inspect_xml(view, args)
    return {"error": f"未知工具：{action}"}


def _normalize_plan(raw: Any, min_steps: int = 2) -> Tuple[Optional[List[str]], Optional[str]]:
    """Validate a plan step list; returns (steps, error) — exactly one set."""
    if not isinstance(raw, list):
        return None, 'plan 需要 steps 数组，例如 {"action":"plan","args":{"steps":["第一步","第二步"]}}'
    steps = [_clip(str(item or "").strip(), 120) for item in raw]
    steps = [s for s in steps if s]
    if len(steps) < min_steps:
        return None, f"plan 至少需要 {min_steps} 个非空步骤描述（收到 {len(steps)} 个）"
    return steps[:12], None


def _observation_content(detail: Dict[str, Any]) -> str:
    """Observation message for the model; tool errors carry a retry hint so the
    loop self-heals (换参数重试) instead of surfacing the failure to the user."""
    text = "Observation:\n" + json.dumps(detail, ensure_ascii=False)
    if isinstance(detail, dict) and detail.get("error"):
        text += (
            "\n该调用失败：请修正参数后重试（换参数或换一个等价工具），"
            "不要因此结束任务；确实无法完成时再用 finish 说明原因。"
        )
    return text


class _OperationStore:
    def __init__(self, view: _DeckView, instruction: str, limit: int) -> None:
        self.view = view
        self.instruction = instruction
        self.limit = max(1, int(limit))
        self.ops: List[Dict[str, Any]] = []
        self.dropped = 0
        self.text_targets: set = set()
        self.style_targets: set = set()
        self.geometry_targets: set = set()
        self.add_keys: set = set()
        self.slide_keys: set = set()
        self.outline_keys: set = set()   # v0.7 add_outline_slides：(after_slide, cover, outline)
        self.deleted_slides: set = set()
        self.v03_keys: set = set()

    def add_batch(self, raw: Any) -> Dict[str, Any]:
        if not isinstance(raw, list):
            return {"error": "operations 必须是数组"}
        if not raw:
            return {"error": "operations 为空"}
        accepted: List[Dict[str, Any]] = []
        reasons: List[Dict[str, Any]] = []
        batch_dropped = 0
        for index, item in enumerate(raw):
            if index >= MAX_OPS_PER_CALL:
                extra = len(raw) - MAX_OPS_PER_CALL
                batch_dropped += extra
                reasons.append(
                    {"index": index, "reason": f"单次最多 {MAX_OPS_PER_CALL} 条，其余已忽略"}
                )
                break
            if len(self.ops) >= self.limit:
                batch_dropped += 1
                reasons.append({"index": index, "reason": "已达到本次操作总数上限"})
                continue
            try:
                op, reason = self._normalize(item)
            except Exception as exc:
                op, reason = None, f"操作校验失败：{exc}"
            if op is None:
                batch_dropped += 1
                reasons.append({"index": index, "reason": reason or "无效操作"})
                continue
            self.ops.append(op)
            accepted.append(op)
            self._register(op)
        self.dropped += batch_dropped
        return {
            "accepted": len(accepted),
            "dropped": batch_dropped,
            "dropped_total": self.dropped,
            "accepted_operations": [self._op_summary(op) for op in accepted],
            "reasons": reasons[:10],
            "total": len(self.ops),
            "remaining": max(0, self.limit - len(self.ops)),
        }

    def _normalize(self, item: Any) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        if not isinstance(item, dict):
            return None, "操作必须是对象"
        payload = item.get("payload") if isinstance(item.get("payload"), dict) else None
        raw = {**payload, **item} if payload else item
        shape_id = str(
            raw.get("shape_id") or raw.get("target_id") or raw.get("id") or ""
        ).strip()
        action = _canonical_action(raw.get("action") or raw.get("type") or raw.get("op"))
        after = raw.get("after")
        if after is None:
            after = raw.get("text")
        if after is None:
            after = raw.get("new_text")
        if after is None:
            after = raw.get("content")
        if not action:
            if shape_id and after is not None:
                action = "edit"
            elif shape_id and _has_style_fields(raw):
                action = "style"
            elif shape_id and isinstance(raw.get("bbox_emu"), dict):
                action = "geometry"
            elif raw.get("slide_index") is not None and after is not None and isinstance(
                raw.get("bbox_emu"), dict
            ):
                action = "add_textbox"
            else:
                return None, "缺少 action"
        if action in SLIDE_ACTIONS:
            return self._slide_op(raw, action)
        if action in V03_ACTIONS:
            return self._v03_op(raw, action)
        if action in TEXT_ACTIONS or action in ("style", "geometry"):
            if not shape_id:
                return None, "缺少 shape_id"
            if action == "edit":
                return self._edit(raw, shape_id, after)
            if action == "style":
                return self._style(raw, shape_id)
            if action == "clear":
                return self._clear(raw, shape_id)
            if action == "geometry":
                return self._geometry(raw, shape_id)
            if action == "delete_textbox":
                return self._delete(raw, shape_id)
            return None, f"不支持的操作：{action}"
        if action == "add_textbox":
            return self._add(raw, after)
        return None, f"不支持的操作：{action}"

    def _before_ok(self, raw: Dict[str, Any], current: str) -> bool:
        before = raw.get("before")
        if before is None or not str(before).strip():
            return True
        if _normalize_text(before) == _normalize_text(current):
            return True
        ratio = difflib.SequenceMatcher(
            None, _normalize_text(before), _normalize_text(current)
        ).ratio()
        return ratio >= 0.9

    def _footer_requested(self) -> bool:
        return bool(FOOTER_HINT_RE.search(self.instruction))

    def _protected_text(self, obj: Dict[str, Any]) -> bool:
        if self._footer_requested() or obj.get("kind") != "text":
            return False
        text = str(obj.get("text") or "").strip()
        if NUMBER_ONLY_RE.fullmatch(text):
            return True
        if ai.region_of(obj) == "页脚":
            return True
        name = str(obj.get("shape_name") or "").casefold()
        return any(
            token in name
            for token in ("logo", "标志", "標誌", "页脚", "頁腳", "footer", "页码", "頁碼")
        )

    def _protected_visual(self, target: Dict[str, Any]) -> bool:
        if self._footer_requested():
            return False
        name = str(target.get("shape_name") or target.get("name") or "").casefold()
        return any(
            token in name
            for token in ("logo", "标志", "標誌", "页脚", "頁腳", "footer", "页码", "頁碼")
        )

    def _description(self, raw: Dict[str, Any], default: str) -> str:
        value = raw.get("description") or raw.get("reason") or raw.get("note") or default
        return ai.clean_text(value, 200) or default

    def _extract_style(self, raw: Dict[str, Any]) -> Dict[str, Any]:
        style: Dict[str, Any] = {}
        if isinstance(raw.get("style"), dict):
            style.update(_normalize_style(raw.get("style")))
        if _has_style_fields(raw):
            direct = {key: raw.get(key) for key in STYLE_KEYS if key in raw}
            style.update(_normalize_style(direct))
        return style

    def _target_meta(self, obj: Dict[str, Any]) -> Dict[str, Any]:
        meta: Dict[str, Any] = {
            "slide_index": (_slide_index_of(obj) if obj.get("slide_index") is not None else 0),
            "kind": obj.get("kind"),
            "grouped": bool(obj.get("grouped")),
        }
        for key in (
            "bbox_emu",
            "font_name",
            "font_size_pt",
            "bold",
            "italic",
            "color",
            "alignment",
            "table_shape_id",
            "row",
            "col",
            "row_span",
            "col_span",
        ):
            if obj.get(key) is not None:
                meta[key] = obj.get(key)
        if meta.get("alignment") is not None:
            meta["alignment"] = _alignment_name(meta["alignment"]) or str(meta["alignment"])
        if obj.get("empty_cell"):
            meta["empty_cell"] = True
        return meta

    def _build_text_op(
        self,
        action: str,
        obj: Dict[str, Any],
        shape_id: str,
        before: str,
        after: Optional[str],
        style: Dict[str, Any],
        raw: Dict[str, Any],
        default_description: str,
    ) -> Dict[str, Any]:
        op: Dict[str, Any] = {
            "id": f"op{len(self.ops) + 1}",
            "source": "agent",
            "action": action,
            "slide_index": (_slide_index_of(obj) if obj.get("slide_index") is not None else 0),
            "shape_id": shape_id,
            "shape_name": obj.get("shape_name"),
            "kind": obj.get("kind"),
            "before": before,
            "description": self._description(raw, default_description),
            "meta": self._target_meta(obj),
        }
        if after is not None:
            op["after"] = after
        if style:
            op["style"] = style
        if obj.get("kind") == "table_cell":
            op["table_shape_id"] = obj.get("table_shape_id")
            op["row"] = obj.get("row")
            op["col"] = obj.get("col")
        return op

    def _edit(
        self, raw: Dict[str, Any], shape_id: str, after: Any
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        obj, error = self.view.resolve_text_target(shape_id)
        if obj is None:
            return None, error
        if shape_id in self.text_targets:
            return None, "同一对象已有文本修改操作"
        current = str(obj.get("text") or "")
        if not self._before_ok(raw, current):
            return None, "before 与当前原文不一致，请重新读取后再改"
        if self._protected_text(obj):
            return None, "该对象疑似页码/页脚/logo，未获明确授权"
        style = self._extract_style(raw)
        if after is None:
            if style:
                return self._style(raw, shape_id)
            return None, "edit 缺少 after"
        text = str(after)
        if not text.strip():
            if not current.strip():
                return None, "文本已经为空"
            if obj.get("grouped") and obj.get("kind") == "text":
                return None, "分组内文字不能清空；请改写为具体文本"
            return self._build_text_op(
                "clear", obj, shape_id, current, "", {}, raw, "清空文本"
            ), None
        if _normalize_text(text) == _normalize_text(current) and not style:
            return None, "新文本与原文相同"
        if len(text) > max(1200, len(current) * 4):
            return None, "新文本过长，请精简后再提交"
        return self._build_text_op(
            "edit", obj, shape_id, current, text, style, raw, "修改文案"
        ), None

    def _style(
        self, raw: Dict[str, Any], shape_id: str
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        obj, error = self.view.resolve_text_target(shape_id)
        if obj is None:
            return None, error
        if shape_id in self.style_targets:
            return None, "同一对象已有样式修改操作"
        if self._protected_text(obj):
            return None, "该对象疑似页码/页脚/logo，未获明确授权"
        style = self._extract_style(raw)
        if not style:
            return None, "style 缺少有效字段"
        current = str(obj.get("text") or "")
        if not current.strip() and obj.get("kind") == "table_cell":
            return None, "空单元格没有文本，无法调整样式"
        return self._build_text_op(
            "style", obj, shape_id, current, None, style, raw, "调整样式"
        ), None

    def _clear(
        self, raw: Dict[str, Any], shape_id: str
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        obj, error = self.view.resolve_text_target(shape_id)
        if obj is None:
            return None, error
        if shape_id in self.text_targets:
            return None, "同一对象已有文本修改操作"
        current = str(obj.get("text") or "")
        if not self._before_ok(raw, current):
            return None, "before 与当前原文不一致，请重新读取后再改"
        if self._protected_text(obj):
            return None, "该对象疑似页码/页脚/logo，未获明确授权"
        if obj.get("grouped") and obj.get("kind") == "text":
            return None, "分组内文字不能清空；请改写为具体文本"
        if not current.strip():
            return None, "文本已经为空"
        return self._build_text_op(
            "clear", obj, shape_id, current, "", {}, raw, "清空文本"
        ), None

    def _delete(
        self, raw: Dict[str, Any], shape_id: str
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        obj, error = self.view.resolve_delete_target(shape_id)
        if obj is None:
            return None, error
        if shape_id in self.text_targets:
            return None, "同一对象已有文本修改操作"
        if not self._before_ok(raw, str(obj.get("text") or "")):
            return None, "before 与当前原文不一致，请重新读取后再改"
        if self._protected_text(obj):
            return None, "该对象疑似页码/页脚/logo，未获明确授权"
        return self._build_text_op(
            "delete_textbox",
            obj,
            shape_id,
            str(obj.get("text") or ""),
            "",
            {},
            raw,
            "删除文本框",
        ), None

    def _norm_bbox(
        self, raw: Any, current: Optional[Dict[str, Any]]
    ) -> Tuple[Optional[Dict[str, int]], Optional[str]]:
        if not isinstance(raw, dict) or not raw:
            return None, "缺少 bbox_emu"
        pairs = {
            "x": ("x", "left"),
            "y": ("y", "top"),
            "w": ("w", "width"),
            "h": ("h", "height"),
        }
        values: Dict[str, int] = {}
        for key, names in pairs.items():
            value = None
            for name in names:
                if name in raw:
                    value = _as_int(raw.get(name))
                    if value is not None:
                        break
            if value is None and isinstance(current, dict):
                for name in names:
                    if name in current:
                        value = _as_int(current.get(name))
                        if value is not None:
                            break
            if value is None:
                return None, f"bbox_emu 缺少 {key}"
            values[key] = value
        x, y, w, h = values["x"], values["y"], values["w"], values["h"]
        if w <= 0 or h <= 0:
            return None, "bbox_emu 的宽高必须大于 0"
        slide_w = max(1, self.view.slide_w)
        slide_h = max(1, self.view.slide_h)
        x = max(0, min(x, slide_w - 1))
        y = max(0, min(y, slide_h - 1))
        w = max(1, min(w, slide_w - x))
        h = max(1, min(h, slide_h - y))
        return {"x": x, "y": y, "w": w, "h": h}, None

    def _geometry(
        self, raw: Dict[str, Any], shape_id: str
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        target, error = self.view.resolve_geometry_target(shape_id)
        if target is None:
            return None, error
        if shape_id in self.geometry_targets:
            return None, "同一对象已有几何调整操作"
        if self._protected_visual(target):
            return None, "该对象疑似页码/页脚/logo，未获明确授权"
        current_bbox = (
            target.get("bbox_emu") if isinstance(target.get("bbox_emu"), dict) else None
        )
        bbox, bbox_error = self._norm_bbox(
            raw.get("bbox_emu") if raw.get("bbox_emu") is not None else raw.get("bbox"),
            current_bbox,
        )
        if bbox is None:
            return None, bbox_error
        op: Dict[str, Any] = {
            "id": f"op{len(self.ops) + 1}",
            "source": "agent",
            "action": "geometry",
            "slide_index": (_slide_index_of(target) if target.get("slide_index") is not None else 0),
            "shape_id": shape_id,
            "kind": target.get("kind"),
            "name": target.get("name") or target.get("shape_name"),
            "bbox_emu": bbox,
            "description": self._description(raw, "调整位置或大小"),
            "meta": self._target_meta(target),
        }
        return op, None

    def _add(
        self, raw: Dict[str, Any], after: Any
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        if after is None:
            return None, "add_textbox 缺少文本"
        text = str(after)
        if not text.strip():
            return None, "新增文本框的文本不能为空"
        if len(text) > 2000:
            return None, "新增文本过长"
        slide_raw = raw.get("slide_index")
        if slide_raw is None:
            if self.view.default_slide is None:
                return None, "add_textbox 缺少 slide_index"
            slide_index = self.view.default_slide
        else:
            slide_index = _as_int(slide_raw)
            if slide_index is None:
                return None, "slide_index 无效"
        if slide_index not in self.view.scope_set:
            return None, "slide_index 不在当前处理范围"
        bbox, bbox_error = self._norm_bbox(raw.get("bbox_emu"), None)
        if bbox is None:
            return None, bbox_error
        key = (
            slide_index,
            _normalize_text(text),
            bbox["x"],
            bbox["y"],
            bbox["w"],
            bbox["h"],
        )
        if key in self.add_keys:
            return None, "重复的新增文本框操作"
        style = self._extract_style(raw)
        alignment = style.get("alignment")
        if alignment and alignment not in ADD_ALIGNMENTS:
            style.pop("alignment", None)
        op: Dict[str, Any] = {
            "id": f"op{len(self.ops) + 1}",
            "source": "agent",
            "action": "add_textbox",
            "slide_index": slide_index,
            "after": text,
            "bbox_emu": bbox,
            "description": self._description(raw, "新增文本框"),
            "meta": {
                "slide_index": slide_index,
                "kind": "textbox",
                "bbox_emu": bbox,
                **style,
            },
        }
        for key_name, value in style.items():
            op[key_name] = value
        return op, None

    def _slide_op(
        self, raw: Dict[str, Any], action: str
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        total = self.view.total_slides

        def _slide_number(*names: str) -> Optional[int]:
            for name in names:
                if raw.get(name) is not None:
                    return _as_int(raw.get(name))
            return None

        def _deleted_reason(slide: Optional[int]) -> Optional[str]:
            if slide is not None and slide in self.deleted_slides:
                return f"第 {slide + 1} 页已在本批操作中删除（已删除）"
            return None

        if action == "add_outline_slides":
            # v0.7：按 Markdown 大纲批量生成页面（幻灯片级操作：之后对象 id 全量重编号）
            label = "after_slide 必须是 0-based 整数页码，或 null（追加到末尾）"
            after_raw = raw.get("after_slide")
            after: Optional[int] = None
            if after_raw is not None and not (isinstance(after_raw, str) and not after_raw.strip()):
                if isinstance(after_raw, bool) or (isinstance(after_raw, float) and not after_raw.is_integer()):
                    return None, label
                after = _as_int(after_raw)
                if after is None:
                    return None, label
                if after < 0 or after >= total:
                    return None, f"after_slide 必须在 0..{total - 1}（null 表示追加到末尾）"
                if not self.view.is_scoped(after):
                    return None, "after_slide 不在当前处理范围"
                deleted_reason = _deleted_reason(after)
                if deleted_reason:
                    return None, deleted_reason
            cover_raw = raw.get("cover")
            cover = True
            if cover_raw is not None:
                cover = cover_raw if isinstance(cover_raw, bool) else _as_bool(cover_raw)
                if cover is None:
                    return None, "cover 必须是布尔值（true/false：首页是否按封面版式生成）"
            markdown = raw.get("outline")
            if not isinstance(markdown, str) or not markdown.strip():
                return None, (
                    "add_outline_slides 需要 outline（Markdown 大纲：# / ## / ### 标题各起一页，"
                    "- 要点，> 备注）"
                )
            if len(markdown) > edits.MAX_OUTLINE_CHARS:
                return None, f"outline 过长（最多 {edits.MAX_OUTLINE_CHARS} 字符，收到 {len(markdown)}）"
            try:
                # 与 edits 层同一解析器：大纲在这里就不合法时，模型立刻拿到原因
                spec = outline.parse_outline(markdown)
            except ValueError as exc:
                return None, _engine_reason(exc, "parse_outline")
            if len(spec) > edits.MAX_OUTLINE_SLIDES:
                return None, (
                    f"outline 页数过多（最多 {edits.MAX_OUTLINE_SLIDES} 页，收到 {len(spec)} 页），"
                    "请拆分后分批生成"
                )
            key = (after, cover, markdown)
            if key in self.outline_keys:
                return None, "已提交过相同的幻灯片级操作"
            self.outline_keys.add(key)
            where = "追加到末尾" if after is None else f"插在第 {after + 1} 页之后"
            return {
                "id": f"op{len(self.ops) + 1}",
                "source": "agent",
                "action": action,
                # 整份文稿级（与 set_sections 一致不带页码）：其后页序整体后移
                "slide_index": None,
                "after_slide": after,
                "cover": cover,
                "outline": markdown,
                "before": None,
                "description": self._description(raw, f"按大纲生成 {len(spec)} 页（{where}）"),
                "meta": {
                    "slide_index": None, "kind": "outline", "pages": len(spec),
                    "after_slide": after, "cover": cover,
                },
            }, None

        if action == "duplicate_slide":
            source = _slide_number("source_slide", "source", "slide_index", "slide")
            if source is None:
                return None, "duplicate_slide 缺少 source_slide"
            if not self.view.is_scoped(source):
                return None, "source_slide 不在当前处理范围"
            deleted_reason = _deleted_reason(source)
            if deleted_reason:
                return None, deleted_reason
            position = _slide_number("position", "to", "insert_at")
            if position is None:
                position = source + 1
            if position < 0 or position > total:
                return None, f"position 必须在 0..{total}"
            defaults = ("复制页面",)
            op = {
                "action": action,
                "slide_index": source,
                "source_slide": source,
                "position": position,
            }
        elif action == "add_slide":
            after = _slide_number("after_slide")
            if after is not None:
                if after < 0 or after >= total:
                    return None, f"after_slide 必须在 0..{total - 1}"
                if not self.view.is_scoped(after):
                    return None, "after_slide 不在当前处理范围"
                deleted_reason = _deleted_reason(after)
                if deleted_reason:
                    return None, deleted_reason
            position = _slide_number("position", "insert_at")
            if position is not None and (position < 0 or position > total):
                return None, f"position 必须在 0..{total}"
            layout_index = _slide_number("layout_index", "layout")
            if layout_index is not None and layout_index < 0:
                return None, "layout_index 不能为负"
            anchor = after + 1 if after is not None else (position if position is not None else total)
            op = {
                "action": action,
                "slide_index": anchor,
                "after_slide": after,
                "position": position,
                "layout_index": layout_index,
            }
            defaults = ("新增空白页",)
        elif action == "delete_slide":
            slide = _slide_number("slide", "slide_index", "source_slide")
            if slide is None:
                return None, "delete_slide 缺少 slide"
            if not self.view.is_scoped(slide):
                return None, "该页不在当前处理范围"
            if total <= 1:
                return None, "演示文稿只剩唯一一页，不能删除"
            deleted_reason = _deleted_reason(slide)
            if deleted_reason:
                return None, deleted_reason
            op = {"action": action, "slide_index": slide, "slide": slide}
            defaults = ("删除整页",)
        else:  # move_slide
            slide = _slide_number("slide", "slide_index", "from", "source_slide")
            if slide is None:
                return None, "move_slide 缺少 slide"
            if not self.view.is_scoped(slide):
                return None, "该页不在当前处理范围"
            deleted_reason = _deleted_reason(slide)
            if deleted_reason:
                return None, deleted_reason
            to = _slide_number("to", "position", "to_index")
            if to is None:
                return None, "move_slide 缺少 to"
            if to < 0 or to >= total:
                return None, f"to 必须在 0..{total - 1}"
            op = {"action": action, "slide_index": slide, "slide": slide, "to": to}
            defaults = ("调整页序",)

        key = (action, op.get("source_slide"), op.get("position"), op.get("after_slide"),
               op.get("layout_index"), op.get("slide"), op.get("to"))
        if key in self.slide_keys:
            return None, "已提交过相同的幻灯片级操作"
        if action == "delete_slide":
            self.deleted_slides.add(op["slide"])
        op.update(
            {
                "id": f"op{len(self.ops) + 1}",
                "source": "agent",
                "before": None,
                "description": self._description(raw, defaults[0]),
                "meta": {"slide_index": op["slide_index"], "kind": "slide"},
            }
        )
        return op, None

    # ---------- v0.3 批量/增强操作 ----------

    def _v03_merged(self, raw: Dict[str, Any]) -> Dict[str, Any]:
        payload = raw.get("payload") if isinstance(raw.get("payload"), dict) else None
        return {**payload, **raw} if payload else raw

    def _v03_scope(self, merged: Dict[str, Any], deck_only: bool = False):
        """Resolve slide_index / deck eligibility. Returns (slide_index, scope_label, error)."""
        explicit = str(merged.get("scope") or "").strip().lower()
        slide_raw = merged.get("slide_index")
        if slide_raw is not None:
            index = _as_int(slide_raw)
            if index is None:
                return None, None, "slide_index 无效"
            if not self.view.is_scoped(index):
                return None, None, "slide_index 不在当前处理范围"
            if explicit in ("deck", "all", "document", "whole"):
                return None, None, "slide_index 与 scope=deck 冲突，二选一"
            return index, "slide", None
        if explicit in ("slide", "current", "page"):
            if self.view.default_slide is not None:
                return self.view.default_slide, "slide", None
            return None, None, "scope=slide 需要 slide_index"
        if not deck_only and explicit == "" and self.view.default_slide is not None:
            # 当前页范围且指令没写范围：默认只改这一页，全局需明说
            return self.view.default_slide, "slide", None
        if deck_only or explicit in ("deck", "all", "document", "whole"):
            if len(self.view.scope_slides) >= self.view.total_slides:
                return None, "deck", None  # full-deck scope: fine
            return None, None, _DECK_SCOPE_HINT
        if len(self.view.scope_slides) < self.view.total_slides:
            return None, None, _DECK_SCOPE_HINT
        return None, "deck", None

    def _v03_resolve(self, shape_id: str, kinds=None):
        """Find an object/element entry; returns (entry, slide_index, error)."""
        sid = str(shape_id or "").strip()
        if not sid:
            return None, None, "缺少 shape_id"
        for entry in (self.view.object_by_id.get(sid), self.view.element_by_id.get(sid)):
            if entry is None:
                continue
            raw_index = entry.get("slide_index")
            # int(x or -1) turns slide 0 into -1 — the falsy trap
            if raw_index is None:
                return None, None, "对象缺少 slide_index"
            slide_index = int(raw_index)
            if not self.view.is_scoped(slide_index):
                return None, None, "对象不在当前处理范围"
            return entry, slide_index, None
        return None, None, "对象不存在，请先 read_slides / inspect_shapes 确认"

    # ---------- v0.7：段落排版 / 文本框自适应 的参数校验（镜像 text_layout 引擎规则） ----------

    _PARAGRAPH_FORMAT_KEYS = ("line_spacing", "line_spacing_pt", "space_before_pt",
                              "space_after_pt", "bullet", "indent_level")
    _TEXT_FIT_MARGINS = ("left", "top", "right", "bottom")

    def _paragraph_format_args(
        self, merged: Dict[str, Any]
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        args: Dict[str, Any] = {}
        paragraphs = merged.get("paragraphs")
        if paragraphs is not None:
            if not isinstance(paragraphs, list) or not paragraphs:
                return None, "paragraphs 必须是非空整数列表（0-based 段落序号；省略表示全部段落）"
            checked: List[int] = []
            for index in paragraphs:
                if isinstance(index, bool) or not isinstance(index, int) or index < 0:
                    return None, f"paragraphs 的段落序号必须是非负整数（收到 {index!r}）"
                if index not in checked:
                    checked.append(index)
            args["paragraphs"] = checked[:200]
        if merged.get("line_spacing") is not None and merged.get("line_spacing_pt") is not None:
            return None, "line_spacing 与 line_spacing_pt 只能二选一"
        for name, low, high, unit in (
            ("line_spacing", 0.5, 5.0, " 倍"), ("line_spacing_pt", 1, 400, "pt"),
            ("space_before_pt", 0, 400, "pt"), ("space_after_pt", 0, 400, "pt"),
        ):
            if merged.get(name) is None:
                continue
            value = _finite_float(merged.get(name))
            if value is None:
                return None, f"{name} 必须是数字（收到 {merged.get(name)!r}）"
            if value < low or value > high:
                return None, f"{name} 超出范围 {low:g}–{high:g}{unit}（收到 {merged.get(name)!r}）"
            args[name] = int(value) if value.is_integer() else value  # 6.0 → 6，卡片/去重键稳定
        bullet_raw = merged.get("bullet")
        if bullet_raw is not None:
            bullet = str(bullet_raw).strip().lower()
            if bullet not in ("on", "off"):
                return None, 'bullet 只能是 "on" / "off"（开/关项目符号）'
            args["bullet"] = bullet
        char_raw = merged.get("bullet_char")
        if char_raw is not None:
            if args.get("bullet") != "on":
                return None, 'bullet_char 必须与 bullet="on" 搭配使用'
            if not isinstance(char_raw, str) or len(char_raw) != 1 or ord(char_raw) > 0xFFFF:
                return None, f"bullet_char 必须是单个字符（收到 {char_raw!r}）"
            args["bullet_char"] = char_raw
        level_raw = merged.get("indent_level")
        if level_raw is not None:
            if isinstance(level_raw, bool) or not isinstance(level_raw, int):
                text = level_raw.strip() if isinstance(level_raw, str) else ""
                if not text.isdigit():
                    return None, f"indent_level 必须是 0–8 的整数（收到 {level_raw!r}）"
                level_raw = int(text)
            if not 0 <= level_raw <= 8:
                return None, f"indent_level 必须是 0–8 的整数（收到 {level_raw!r}）"
            args["indent_level"] = level_raw
        if not any(key in args for key in self._PARAGRAPH_FORMAT_KEYS):
            return None, (
                "paragraph_format 至少提供一个格式参数（line_spacing / line_spacing_pt / "
                "space_before_pt / space_after_pt / bullet / indent_level）"
            )
        return args, None

    def _text_fit_args(
        self, merged: Dict[str, Any]
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        args: Dict[str, Any] = {}
        if merged.get("autofit") is not None:
            autofit = str(merged.get("autofit")).strip().lower()
            if autofit not in ("none", "shrink", "resize"):
                return None, 'autofit 只能是 "none" / "shrink" / "resize"（不自适应 / 缩小文字适配 / 形状随文字调整）'
            args["autofit"] = autofit
        if merged.get("word_wrap") is not None:
            wrap_raw = merged.get("word_wrap")
            wrap = wrap_raw if isinstance(wrap_raw, bool) else _as_bool(wrap_raw)
            if wrap is None:
                return None, f"word_wrap 必须是布尔值（true/false，收到 {wrap_raw!r}）"
            args["word_wrap"] = wrap
        if merged.get("anchor") is not None:
            anchor = str(merged.get("anchor")).strip().lower()
            if anchor not in ("top", "middle", "bottom"):
                return None, 'anchor 只能是 "top" / "middle" / "bottom"（顶对齐 / 垂直居中 / 底对齐）'
            args["anchor"] = anchor
        margins_raw = merged.get("margins_pt")
        if margins_raw is not None:
            if not isinstance(margins_raw, dict):
                return None, "margins_pt 必须是对象，键为 left/top/right/bottom（单位 pt，0–400）"
            margins: Dict[str, float] = {}
            for key, value in margins_raw.items():
                if key not in self._TEXT_FIT_MARGINS:
                    return None, f"margins_pt 含未知键：{key}（只支持 left/top/right/bottom）"
                if value is None:
                    continue
                number = _finite_float(value)
                if number is None or not 0 <= number <= 400:
                    return None, f"margins_pt.{key} 必须是 0–400 的数字（pt，收到 {value!r}）"
                margins[key] = int(number) if number.is_integer() else number
            if not margins:
                return None, "margins_pt 为空：至少指定一个方向（left/top/right/bottom）"
            args["margins_pt"] = margins
        if not args:
            return None, "set_text_fit 至少提供一个参数（autofit / word_wrap / anchor / margins_pt）"
        return args, None

    # ---------- v0.7：形状样式 / 图片 / 表格 / 画形状 / 组合 / 表格转图表 的参数校验（镜像引擎规则） ----------
    # 嵌套参数（fill / line / shadow / 颜色 / 边框）直接交给引擎自己的解析器：规则零漂移，
    # 归一后的写法引擎能原样读回；标量参数（范围 / 整数 EMU / 布尔）在这里手写校验。

    _SHAPE_STYLE_KEYS = ("fill", "line", "shadow", "corner_radius", "rotation", "flip_h", "flip_v")
    _CROP_KEYS = ("left", "top", "right", "bottom")
    _TABLE_STYLE_KEYS = ("preset", "header_fill", "header_text_color", "body_fill", "band_fill",
                         "band", "bold_header", "border", "first_col")
    _LINE_ENDPOINTS = ("x1_emu", "y1_emu", "x2_emu", "y2_emu")

    def _target_slide(self, merged: Dict[str, Any], action: str) -> Tuple[Optional[int], Optional[str]]:
        """按页定位的操作：slide_index 缺省时单页范围取当前页；必须在处理范围内。"""
        raw = merged.get("slide_index")
        if raw is None:
            if self.view.default_slide is None:
                return None, f"{action} 需要 slide_index（且在当前处理范围内）"
            return self.view.default_slide, None
        index = _as_int(raw)
        if index is None:
            return None, f"{action} 的 slide_index 无效（收到 {raw!r}）"
        if not self.view.is_scoped(index):
            return None, "slide_index 不在当前处理范围"
        return index, None

    def _slide_index_mismatch(self, merged: Dict[str, Any], slide_index: int) -> Optional[str]:
        """按 shape_id 定位的操作：给了 slide_index 就必须与对象所在页一致（edits 层会拒绝不一致）。"""
        raw = merged.get("slide_index")
        if raw is None:
            return None
        index = _as_int(raw)
        if index is None:
            return "slide_index 无效"
        if index != slide_index:
            return f"slide_index 与对象所在页不一致（收到 {index}，对象在第 {slide_index} 页，0-based）"
        return None

    def _emu_bbox(self, raw: Any, label: str) -> Tuple[Optional[Dict[str, int]], Optional[str]]:
        """{x, y, w, h} 整数 EMU（与 shapes_draw._check_bbox 同规则：w/h > 0，起点在页面内）。"""
        if not isinstance(raw, dict) or any(key not in raw for key in ("x", "y", "w", "h")):
            return None, f"{label} 必须是含 x / y / w / h 的对象（整数 EMU）"
        box: Dict[str, int] = {}
        for key in ("x", "y", "w", "h"):
            value = _emu_int(raw.get(key))
            if value is None:
                return None, f"{label}.{key} 必须是整数 EMU（收到 {raw.get(key)!r}）"
            box[key] = value
        if box["w"] <= 0 or box["h"] <= 0:
            return None, f"{label} 的 w / h 必须大于 0（收到 w={box['w']}, h={box['h']}）"
        if not 0 <= box["x"] < self.view.slide_w or not 0 <= box["y"] < self.view.slide_h:
            return None, (
                f"{label} 的起点需在页面内（0 ≤ x < {self.view.slide_w}，0 ≤ y < {self.view.slide_h} EMU；"
                f"收到 x={box['x']}, y={box['y']}）"
            )
        return box, None

    def _frac_bbox(self, raw: Any) -> Tuple[Optional[Dict[str, int]], Optional[str]]:
        """{x, y, w, h} 相对页面的 0–1 小数 → 整数 EMU（与 shapes_draw._frac_to_emu 同一换算）。"""
        if not isinstance(raw, dict) or any(key not in raw for key in ("x", "y", "w", "h")):
            return None, "bbox_frac 必须是含 x / y / w / h 的对象（0–1 小数，相对页面宽高）"
        values: Dict[str, float] = {}
        for key in ("x", "y", "w", "h"):
            number = _finite_float(raw.get(key))
            if number is None or not 0 <= number <= 1:
                return None, f"bbox_frac.{key} 超出范围 0–1（收到 {raw.get(key)!r}）"
            values[key] = number
        if values["w"] <= 0 or values["h"] <= 0:
            return None, "bbox_frac 的 w / h 必须大于 0"
        if values["x"] >= 1 or values["y"] >= 1:
            return None, "bbox_frac 的 x / y 必须小于 1"
        return {
            "x": round(values["x"] * self.view.slide_w),
            "y": round(values["y"] * self.view.slide_h),
            "w": round(values["w"] * self.view.slide_w),
            "h": round(values["h"] * self.view.slide_h),
        }, None

    def _chart_bbox(self, raw: Any) -> Tuple[Optional[Dict[str, int]], Optional[str]]:
        """chart_from_table 的 bbox_emu（与 chart_build._parse_bbox 同规则：x/y 任意整数，w/h ≥ 1）。"""
        if not isinstance(raw, dict) or any(key not in raw for key in ("x", "y", "w", "h")):
            return None, 'bbox_emu 格式错误：需要 {"x", "y", "w", "h"} 四个整数 EMU，w/h > 0'
        box: Dict[str, int] = {}
        for key in ("x", "y", "w", "h"):
            value = _as_int(raw.get(key))
            if value is None:
                return None, f"bbox_emu.{key} 必须是整数 EMU（收到 {raw.get(key)!r}）"
            box[key] = value
        if box["w"] < 1 or box["h"] < 1:
            return None, f"bbox_emu 的 w / h 必须是正整数 EMU（收到 w={box['w']}, h={box['h']}）"
        return box, None

    def _shape_style_args(
        self, merged: Dict[str, Any], keys: Tuple[str, ...] = None
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        """样式参数逐项校验并归一：fill / line / shadow 走 shape_style 的解析器，标量项手写范围校验。"""
        wanted = self._SHAPE_STYLE_KEYS if keys is None else keys
        args: Dict[str, Any] = {}
        for name in ("fill", "line", "shadow"):
            if name not in wanted or merged.get(name) is None:
                continue
            try:
                raw_value = edits._style_shorthand(name, merged.get(name))
                if name == "fill":
                    parsed = shape_style._parse_fill(raw_value, "set_shape_style")
                elif name == "line":
                    parsed = shape_style._parse_line(raw_value, "line", "set_shape_style")
                else:
                    parsed = shape_style._parse_shadow(raw_value, "set_shape_style")
            except ValueError as exc:
                return None, _engine_reason(exc, "set_shape_style")
            args[name] = _tidy(parsed)
        for name, low, high, unit in (
            ("corner_radius", 0.0, 0.5, "，短边占比"), ("rotation", 0.0, 360.0, " 度，顺时针"),
        ):
            if name not in wanted or merged.get(name) is None:
                continue
            number = _finite_float(merged.get(name))
            if number is None:
                return None, f"{name} 必须是数字（收到 {merged.get(name)!r}）"
            if not low <= number <= high:
                return None, f"{name} 超出范围 {low:g}–{high:g}{unit}（收到 {merged.get(name)!r}）"
            args[name] = _tidy(number)
        for name in ("flip_h", "flip_v"):
            if name not in wanted or merged.get(name) is None:
                continue
            flag = merged.get(name) if isinstance(merged.get(name), bool) else _as_bool(merged.get(name))
            if flag is None:
                return None, f"{name} 必须是布尔值（true/false，收到 {merged.get(name)!r}）"
            args[name] = flag
        if not args:
            if wanted == self._SHAPE_STYLE_KEYS:
                return None, (
                    "set_shape_style 至少提供一个样式参数（fill / line / shadow / corner_radius / "
                    "rotation / flip_h / flip_v）"
                )
            return None, None
        return args, None

    def _picture_edit_args(self, merged: Dict[str, Any]) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        args: Dict[str, Any] = {}
        reset = merged.get("reset")
        if reset is not None:
            flag = reset if isinstance(reset, bool) else _as_bool(reset)
            if flag is None:
                return None, f"reset 必须是布尔值（true/false，收到 {reset!r}）"
            if flag:
                args["reset"] = True  # false 是缺省，不写入
        crop = merged.get("crop")
        if crop is not None:
            if not isinstance(crop, dict):
                return None, "crop 必须是对象，键为 left / top / right / bottom（0–0.95，原图被裁掉的比例）"
            values: Dict[str, float] = {}
            for key, value in crop.items():
                if key not in self._CROP_KEYS:
                    return None, f"crop 含未知键：{key}（只支持 left / top / right / bottom）"
                if value is None:
                    continue
                number = _finite_float(value)
                if number is None or not 0 <= number <= picture_edit.MAX_CROP_SIDE:
                    return None, f"crop.{key} 超出范围 0–{picture_edit.MAX_CROP_SIDE:g}（收到 {value!r}）"
                values[key] = number
            if not values:
                return None, "crop 不能为空：至少指定一条边（left / top / right / bottom）"
            for first, second, label in (("left", "right", "左右"), ("top", "bottom", "上下")):
                if first in values and second in values and values[first] + values[second] >= picture_edit.MIN_VISIBLE:
                    return None, (
                        f"{label}裁剪合计须小于 {picture_edit.MIN_VISIBLE:g}"
                        f"（收到 {values[first]:g} + {values[second]:g}）"
                    )
            args["crop"] = _tidy(values)
        rounded = merged.get("rounded")
        if rounded is not None:
            number = _finite_float(rounded)
            if number is None or not 0 <= number <= 0.5:
                return None, f"rounded 超出范围 0–0.5（短边占比的圆角，0 为直角；收到 {rounded!r}）"
            args["rounded"] = _tidy(number)
        border = merged.get("border")
        if border is not None:
            try:
                args["border"] = _tidy(shape_style._parse_line(
                    edits._style_shorthand("border", border), "border", "edit_picture"
                ))
            except ValueError as exc:
                return None, _engine_reason(exc, "edit_picture")
        if not args:
            return None, "edit_picture 至少提供一个修改参数（crop / rounded / border），或 reset=true"
        return args, None

    def _table_style_args(self, merged: Dict[str, Any]) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        args: Dict[str, Any] = {}
        preset = merged.get("preset")
        if preset is not None:
            if not isinstance(preset, str) or preset.strip().lower() not in table_style.TABLE_PRESETS:
                return None, (
                    f"preset 不支持：{preset!r}（可选 {'/'.join(table_style.TABLE_PRESETS)}）"
                )
            args["preset"] = preset.strip().lower()
        for name in ("header_fill", "header_text_color", "body_fill", "band_fill"):
            if merged.get(name) is None:
                continue
            try:
                parsed = table_style._parse_color(edits._colour_shorthand(merged.get(name)), name)
            except ValueError as exc:
                return None, _engine_reason(exc, "style_table")
            # {"type": "none"} 引擎读不回去（它只认字符串 "none" 或 {"none": true}）→ 统一写成 "none"
            args[name] = "none" if parsed == {"type": "none"} else _tidy(parsed)
        if merged.get("border") is not None:
            try:
                args["border"] = _tidy(table_style._parse_border(merged.get("border"), "border"))
            except ValueError as exc:
                return None, _engine_reason(exc, "style_table")
        for name in ("band", "bold_header", "first_col"):
            if merged.get(name) is None:
                continue
            flag = merged.get(name) if isinstance(merged.get(name), bool) else _as_bool(merged.get(name))
            if flag is None:
                return None, f"{name} 必须是布尔值（true/false，收到 {merged.get(name)!r}）"
            args[name] = flag
        if not args:
            return None, (
                "table_style 至少提供一个参数（preset 或 header_fill / header_text_color / body_fill / "
                "band_fill / band / bold_header / border / first_col）"
            )
        return args, None

    def _name_arg(self, merged: Dict[str, Any]) -> Tuple[Optional[str], Optional[str]]:
        """可选的对象名：非空字符串，≤100 字符；返回 (name, error)，缺省 (None, None)。"""
        name = merged.get("name")
        if name is None:
            return None, None
        if not isinstance(name, str) or not name.strip():
            return None, "name 必须是非空字符串"
        if len(name) > 100:
            return None, "name 过长（最多 100 字符）"
        return name.strip(), None

    def _line_args(self, merged: Dict[str, Any]) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        args: Dict[str, Any] = {}
        bbox = merged.get("bbox_emu")
        bbox = bbox if isinstance(bbox, dict) else {}
        for name in self._LINE_ENDPOINTS:
            value = merged.get(name)
            if value is None:
                # 外框写法：没给端点时按左上 → 右下的对角线画（与 edits 层同一约定）
                if name == "x1_emu":
                    value = bbox.get("x")
                elif name == "y1_emu":
                    value = bbox.get("y")
                elif name == "x2_emu":
                    value = None if bbox.get("x") is None or bbox.get("w") is None else bbox["x"] + bbox["w"]
                else:
                    value = None if bbox.get("y") is None or bbox.get("h") is None else bbox["y"] + bbox["h"]
            if value is None:
                return None, (
                    f"add_line 需要 {name}（整数 EMU；四个端点都没给时也可用 bbox_emu "
                    "表示左上 → 右下对角线）"
                )
            integer = _emu_int(value)
            if integer is None:
                return None, f"{name} 必须是整数 EMU（收到 {value!r}）"
            args[name] = integer
        if args["x1_emu"] == args["x2_emu"] and args["y1_emu"] == args["y2_emu"]:
            return None, "零长度线条无效（起点与终点重合）"
        color = merged.get("color")
        if color is not None and not (isinstance(color, str) and not color.strip()):
            if not isinstance(color, str):
                return None, f"color 格式无效：{color!r}（需为 RRGGBB 十六进制，可带 #）"
            try:
                args["color"] = shapes_draw._hex_color(color, "add_line")
            except ValueError as exc:
                return None, _engine_reason(exc, "add_line")
        width = merged.get("width_pt")
        if width is not None:
            number = _finite_float(width)
            if number is None or not 0 <= number <= 100:
                return None, f"width_pt 超出范围 0–100（pt，收到 {width!r}）"
            args["width_pt"] = _tidy(number)
        for name in ("dash", "head", "tail"):
            value = merged.get(name)
            if value is None:
                continue
            if not isinstance(value, str):
                return None, f"{name} 必须是字符串（收到 {value!r}）"
            text = value.strip().lower()
            if name == "dash":
                hit = shapes_draw._DASH_LOOKUP.get(text)
                if hit is None:
                    return None, f"dash 虚线样式无效：{value!r}（可用 {shapes_draw._DASH_MENU}）"
                args["dash"] = _LINE_DASH_NAMES[hit]
            else:
                hit = shapes_draw._ARROW_LOOKUP.get(text)
                if hit is None:
                    return None, f"{name} 箭头样式无效：{value!r}（可用 {shapes_draw._ARROW_MENU}）"
                args[name] = hit
        return args, None

    def _chart_type_arg(self, merged: Dict[str, Any]) -> Tuple[Optional[str], Optional[str]]:
        """chart_type → 规范名（中文别名归一；与 add_chart 同一张表，_add_native_chart 认的就是这些）。"""
        raw_type = str(merged.get("chart_type") or merged.get("type") or "").strip().lower()
        chart_enum = edits._CHART_TYPE_ALIASES.get(raw_type)
        if chart_enum is None:
            return None, (
                f"chart_type 不支持：{raw_type or '空'}"
                "（可选 column/bar/bar_h/line/pie/area/doughnut，即柱状/条形/折线/饼/面积/环形图）"
            )
        return next(
            name for name in _CANONICAL_CHART_TYPES if edits._CHART_TYPE_ALIASES[name] == chart_enum
        ), None

    def _pages_selector(
        self, merged: Dict[str, Any], action: str, *, allow_all: bool = True, default_current: bool = False
    ):
        """pages（1 起始页码选择器）→ (0-based 索引, 写进 op 的值, 错误)。

        写进 op 的值：整份为 "all"，否则是归一后的选择器字符串。all 只在整份范围下允许
        （范围外的页不能改，窄范围下给 all 直接提示需要整份范围）；选中的页都必须在处理范围内。
        """
        pages = merged.get("pages")
        if isinstance(pages, bool):
            return None, None, f"{action} 的 pages 无效（收到 {pages!r}）"
        if pages is None or (isinstance(pages, str) and not pages.strip()):
            if default_current and self.view.default_slide is not None:
                return [self.view.default_slide], str(self.view.default_slide + 1), None
            return None, None, f"{action} 需要 pages（1 起始页码，如 2 / 3-5 / 1,3；全部页面写 all）"
        if isinstance(pages, str) and pages.strip().lower() in ("all", "*", "全部"):
            if not allow_all:
                return None, None, f"{action} 不能作用于全部页面（all）；请用 pages 指定具体页码"
            if len(self.view.scope_slides) < self.view.total_slides:
                return None, None, _DECK_SCOPE_HINT
            return list(range(self.view.total_slides)), "all", None
        if isinstance(pages, int):
            pages = [pages]
        try:
            indices = edits.parse_slide_spec(pages, self.view.total_slides)
        except edits.PatchError as exc:
            return None, None, str(exc)
        out_of_scope = [str(index + 1) for index in indices if not self.view.is_scoped(index)]
        if out_of_scope:
            return None, None, f"页 {', '.join(out_of_scope)} 不在当前处理范围"
        # 列表写法归一成字符串选择器（去重键可哈希，apply 侧 parse_slide_spec 两种都认）
        shown = pages.strip() if isinstance(pages, str) else ",".join(str(number) for number in pages)
        return indices, shown, None

    def _props_args(self, merged: Dict[str, Any]) -> Tuple[Optional[Dict[str, str]], Optional[str]]:
        """文档属性：字段可平铺也可收在 props 对象里；字段名与别名跟 edits._PROPS_FIELD_ALIASES 一致。"""
        nested_raw = merged.get("props")
        if nested_raw is not None and not isinstance(nested_raw, dict):
            return None, 'props 必须是对象（如 {"title": "季度汇报", "author": "张三"}）'
        nested = nested_raw or {}
        if "props" in nested:
            return None, "props 不能再嵌套 props"
        source = {**{key: value for key, value in merged.items() if key != "props"}, **nested}
        props: Dict[str, str] = {}
        for key, value in source.items():
            if key in edits._PROPS_META_KEYS:
                continue
            field = edits._PROPS_FIELD_ALIASES.get(str(key).strip().lower()) or \
                edits._PROPS_FIELD_ALIASES.get(str(key).strip())
            if field is None:
                return None, f"未知属性 {key}（支持：{', '.join(edits._PROPS_FIELDS)}）"
            if value is None:
                continue
            if isinstance(value, (list, tuple)):
                value = ", ".join(str(item).strip() for item in value)
            if isinstance(value, bool) or not isinstance(value, (str, int, float)):
                return None, f"{field} 必须是字符串（收到 {value!r}）"
            text = str(value).strip()
            if len(text) > MAX_PROP_CHARS:
                return None, f"{field} 过长（最多 {MAX_PROP_CHARS} 字符）"
            props[field] = text
        if not props:
            return None, (
                f"edit_props 需要至少一个字段（{', '.join(edits._PROPS_FIELDS)}；字段可平铺也可放在 props 对象里）"
            )
        return props, None

    def _v03_op(
        self, raw: Dict[str, Any], action: str
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        merged = self._v03_merged(raw)
        defaults = {
            "font_unify": "统一字体",
            "replace_text": "全局替换文字",
            "align_objects": "对齐/分布对象",
            "duplicate_object": "复制对象",
            "z_order": "调整层级",
            "table_mod": "修改表格结构",
            "replace_image": "替换图片",
            "slide_background": "设置页面背景",
            "add_page_numbers": "批量添加页码",
            "font_scale": "统一调整字号",
            "batch_slide_ops": "批量页操作",
            "apply_layout": "套用版式",
            "insert_summary": "插入目录/摘要页",
            "edit_chart": "编辑图表数据",
            "edit_notes": "编辑演讲者备注",
            "highlight_text": "高亮文字",
            "set_hyperlink": "添加超链接",
            "remove_hyperlink": "移除超链接",
            "theme_rebrand": "整套重主题",
            "recolor": "调色板映射",
            "set_transition": "设置切换动画",
            "hide_slide": "隐藏页面",
            "show_slide": "取消隐藏",
            "edit_props": "改文档属性",
            "set_alt_text": "设置替代文本",
            "fix_issues": "自动修复问题",
            # v0.7
            "add_chart": "插入原生图表",
            "paragraph_format": "调整段落排版",
            "set_text_fit": "调整文本框自适应",
            "set_sections": "设置分节",
            # v0.7：形状样式 / 图片编辑 / 表格样式 / 画形状与线条 / 组合 / 表格转图表
            "set_shape_style": "设置形状样式",
            "edit_picture": "编辑图片",
            "table_style": "设置表格样式",
            "add_shape": "插入形状",
            "add_line": "插入线条",
            "group_objects": "组合对象",
            "ungroup": "取消组合",
            "chart_from_table": "表格转图表",
        }
        op: Dict[str, Any] = {
            "id": f"op{len(self.ops) + 1}",
            "source": "agent",
            "action": action,
            "before": None,
            "description": self._description(raw, defaults[action]),
        }

        if action == "replace_image":
            shape_id = str(raw.get("shape_id") or raw.get("target_id") or "").strip()
            # source check first: a chat-side replace_image without any image
            # source can never work, so lead with that message regardless of
            # whether the target id resolves
            b64 = merged.get("image_base64")
            path = merged.get("image_path")
            if b64:
                if not isinstance(b64, str) or not b64.strip():
                    return None, "image_base64 必须是非空 base64 字符串"
                if len(b64) > 12_000_000:
                    return None, "image_base64 过大（解码前约 9 MB 上限）"
                op["image_base64"] = b64
            elif path:
                if not isinstance(path, str) or not path.strip():
                    return None, "image_path 必须是非空路径"
                op["image_path"] = path
            else:
                return None, "replace_image 需要 image_base64 或 image_path（服务器本地 png/jpg 路径）"
            entry, slide_index, error = self._v03_resolve(shape_id, kinds=("picture",))
            if error:
                return None, error
            if str(entry.get("kind")) != "picture":
                return None, "replace_image 只能作用于图片对象；请用 inspect_shapes 确认 shape_id"
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            op["meta"] = {"slide_index": slide_index, "kind": "picture"}
            if merged.get("all_occurrences") is not None:
                # v0.7 #4：换 logo——全稿同一张图片（含版式/母版）一并替换；缺省 false 不写入
                flag = _as_bool(merged.get("all_occurrences"))
                if flag is None:
                    return None, "all_occurrences 必须是布尔值（true/false）"
                if flag:
                    op["all_occurrences"] = True
                    op["meta"]["all_occurrences"] = True
            return self._finish_v03_op(
                op, raw, merged, extra=("all_occurrences", bool(op.get("all_occurrences")))
            )

        if action in ("font_unify", "replace_text", "font_scale"):
            slide_index, scope_label, scope_error = self._v03_scope(merged)
            if scope_error:
                return None, scope_error
            op["slide_index"] = slide_index
            op["scope"] = scope_label
            if action == "font_unify":
                font_name = str(merged.get("font_name") or merged.get("font") or "").strip()
                if not font_name:
                    return None, "font_unify 缺少 font_name"
                if len(font_name) > 100:
                    return None, "font_name 过长（最多 100 字符）"
                op["font_name"] = font_name
                op["meta"] = {"kind": "font", "font_name": font_name}
            elif action == "replace_text":
                find = str(merged.get("find") or "").strip()
                replace = merged.get("replace")
                if not find:
                    return None, "replace_text 缺少 find"
                if len(find) > 200:
                    return None, "find 过长（最多 200 字符）"
                if replace is None:
                    return None, "replace_text 缺少 replace"
                replace = str(replace)
                if len(replace) > 2000:
                    return None, "replace 过长（最多 2000 字符）"
                op["find"] = find
                op["replace"] = replace
                op["meta"] = {"kind": "replace", "find": find, "replace": replace}
            else:  # font_scale
                delta = _as_float(
                    merged.get("delta_pt", merged.get("delta", merged.get("by")))
                )
                if delta is None:
                    return None, "font_scale 缺少 delta_pt（±50 以内）"
                if not (-50 <= delta <= 50):
                    return None, "delta_pt 超出 ±50 范围"
                op["delta_pt"] = int(delta) if float(delta).is_integer() else round(delta, 1)
                op["meta"] = {"kind": "font_scale", "delta_pt": op["delta_pt"]}
            return self._finish_v03_op(op, raw, merged)

        if action == "add_page_numbers":
            _slide_index, _scope_label, scope_error = self._v03_scope(merged, deck_only=True)
            if scope_error:
                return None, scope_error
            skip_first = _as_bool(merged.get("skip_first", merged.get("skip_cover")))
            op["skip_first"] = bool(skip_first)  # always explicit; False is meaningful
            position = str(merged.get("position") or "bottom-right").strip().lower()
            if position not in edits.PAGE_NUMBER_POSITIONS:
                return None, "position 仅支持 bottom-left/bottom-center/bottom-right"
            op["position"] = position
            start = _as_int(merged.get("start", 1))
            if start is None or not (0 <= start <= 9999):
                return None, "start 必须是 0..9999 的整数"
            op["start"] = start
            op["meta"] = {"kind": "page_numbers", "position": position, "skip_first": op["skip_first"]}
            return self._finish_v03_op(op, raw, merged)

        if action == "slide_background":
            slide_index, scope_error = self._v03_scope_deck_required(merged)
            if scope_error:
                return None, scope_error
            gradient = merged.get("gradient")
            if isinstance(gradient, dict):
                try:
                    edits._bg_color(gradient.get("from", gradient.get("start")), "gradient.from")
                    edits._bg_color(gradient.get("to", gradient.get("end")), "gradient.to")
                except edits.PatchError as exc:
                    return None, str(exc)
                op["gradient"] = gradient
            else:
                try:
                    color = edits._bg_color(merged.get("color"), "color")
                except edits.PatchError as exc:
                    return None, str(exc)
                op["color"] = color
            op["slide_index"] = slide_index
            op["meta"] = {"slide_index": slide_index, "kind": "background"}
            return self._finish_v03_op(op, raw, merged)

        if action == "align_objects":
            raw_ids = merged.get("shape_ids")
            if not isinstance(raw_ids, list) or len(raw_ids) < 2:
                return None, "align_objects 需要至少 2 个 shape_ids"
            if len(raw_ids) > 12:
                return None, "align_objects 单次最多 12 个对象"
            align = str(merged.get("align") or merged.get("mode") or "").strip().lower()
            align = edits._ALIGN_ALIASES.get(align, align)
            if align not in edits.ALIGN_MODES:
                return None, "align 仅支持 left/right/top/bottom/hcenter/vcenter/distribute_h/distribute_v"
            if align.startswith("distribute") and len(raw_ids) < 3:
                return None, "distribute_h/distribute_v 需要至少 3 个对象"
            slide_indices = set()
            shape_ids: List[str] = []
            for value in raw_ids:
                sid = str(value or "").strip()
                entry, slide_index, error = self._v03_resolve(sid)
                if error:
                    return None, f"{sid}：{error}"
                if entry.get("grouped"):
                    return None, f"{sid} 在分组内，不能参与对齐/分布"
                if entry.get("kind") == "table_cell":
                    return None, "表格单元格不能参与对齐/分布，请使用表格 shape_id"
                slide_indices.add(slide_index)
                shape_ids.append(sid)
            if len(slide_indices) != 1:
                return None, "align_objects 只支持同一页内的对象"
            slide_index = slide_indices.pop()
            op["slide_index"] = slide_index
            op["shape_ids"] = shape_ids
            op["align"] = align
            op["meta"] = {"slide_index": slide_index, "kind": "align", "align": align}
            return self._finish_v03_op(op, raw, merged)

        if action in ("duplicate_object", "z_order"):
            shape_id = str(raw.get("shape_id") or raw.get("target_id") or "").strip()
            entry, slide_index, error = self._v03_resolve(shape_id)
            if error:
                return None, error
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            if action == "duplicate_object":
                offset = merged.get("offset_emu")
                if offset is not None:
                    if not isinstance(offset, dict):
                        return None, "offset_emu 必须是 {x, y} 对象"
                    x = _as_int(offset.get("x", 304800))
                    y = _as_int(offset.get("y", 304800))
                    if x is None or y is None or x < 0 or y < 0:
                        return None, "offset_emu.x/y 必须是非负整数（EMU）"
                    op["offset_emu"] = {"x": x, "y": y}
                op["meta"] = {"slide_index": slide_index, "kind": entry.get("kind")}
            else:
                mode = str(merged.get("mode") or "").strip().lower()
                mode = edits._Z_MODE_ALIASES.get(mode, mode)
                if mode not in edits._Z_ORDER_MODES:
                    return None, "z_order mode 仅支持 front/back/forward/backward（置顶/置底/上移/下移）"
                op["mode"] = mode
                op["meta"] = {"slide_index": slide_index, "kind": "z_order", "mode": mode}
            return self._finish_v03_op(op, raw, merged)

        if action == "table_mod":
            shape_id = str(raw.get("shape_id") or raw.get("table_shape_id") or "").strip()
            table = self.view.table_by_id.get(shape_id)
            if table is None:
                return None, "shape_id 不是表格；请先用 read_slides/read_table 找到表格 shape_id"
            slide_index = _slide_index_of(table)
            if not self.view.is_scoped(slide_index):
                return None, "表格不在当前处理范围"
            op_name = str(merged.get("op") or merged.get("table_op") or "").strip().lower()
            if op_name not in edits.TABLE_MOD_OPS:
                return None, "op 仅支持 add_row/add_col/delete_row/delete_col/merge_cells/split_cells"
            rows = int(table.get("rows") or 0)
            cols = int(table.get("cols") or 0)

            def _cell_index(*names: str, label: str) -> Optional[int]:
                for name in names:
                    if merged.get(name) is not None:
                        value = _as_int(merged.get(name))
                        if value is None:
                            raise edits.PatchError(f"{label} 无效")
                        return value
                return None

            try:
                if op_name == "delete_row":
                    index = _cell_index("index", "row", label="index")
                    if index is None or not (0 <= index < rows):
                        return None, f"index 必须在 0..{rows - 1}"
                    op["index"] = index
                elif op_name == "delete_col":
                    index = _cell_index("index", "col", label="index")
                    if index is None or not (0 <= index < cols):
                        return None, f"index 必须在 0..{cols - 1}"
                    op["index"] = index
                elif op_name == "merge_cells":
                    for name, high in (("row", rows), ("col", cols), ("row2", rows), ("col2", cols)):
                        value = _as_int(merged.get(name))
                        if value is None or not (0 <= value < high):
                            return None, f"{name} 必须在 0..{high - 1}"
                        op[name] = value
                elif op_name == "split_cells":
                    for name, high in (("row", rows), ("col", cols)):
                        value = _as_int(merged.get(name))
                        if value is None or not (0 <= value < high):
                            return None, f"{name} 必须在 0..{high - 1}"
                        op[name] = value
            except edits.PatchError as exc:
                return None, str(exc)
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            op["op"] = op_name
            op["meta"] = {"slide_index": slide_index, "kind": "table_mod", "op": op_name}
            return self._finish_v03_op(op, raw, merged)

        if action == "batch_slide_ops":
            op_name = str(merged.get("op") or merged.get("op_name") or "").strip().lower()
            if op_name not in edits.BATCH_SLIDE_OP_NAMES:
                return None, "batch_slide_ops op 仅支持 duplicate_slide/delete_slide"
            pages = merged.get("pages", merged.get("slides"))
            if pages is None:
                return None, "batch_slide_ops 需要 pages（如 '2-5'、'1,3,5'）"
            try:
                indices = edits.parse_slide_spec(pages, self.view.total_slides)
            except edits.PatchError as exc:
                return None, str(exc)
            out_of_scope = [str(i + 1) for i in indices if not self.view.is_scoped(i)]
            if out_of_scope:
                return None, f"页 {', '.join(out_of_scope)} 不在当前处理范围"
            op["op"] = op_name
            op["pages"] = pages if isinstance(pages, str) else list(pages)
            op["slide_index"] = indices[0]
            op["meta"] = {"kind": "batch", "op": op_name, "count": len(indices)}
            return self._finish_v03_op(op, raw, merged)

        if action == "apply_layout":
            layout = str(merged.get("layout") or merged.get("preset") or "").strip()
            if not layout:
                return None, "apply_layout 需要 layout（title/two_column/image_text/data）"
            preset = edits.LAYOUT_ALIASES.get(layout.lower())
            if preset is None:
                return None, f"未知版式：{layout!r}（支持 title/two_column/image_text/data）"
            slide_raw = _as_int(merged.get("slide_index"))
            if slide_raw is None or not self.view.is_scoped(slide_raw):
                return None, "apply_layout 需要 slide_index（且在当前处理范围内）"
            op["layout"] = preset
            op["slide_index"] = slide_raw
            if merged.get("shape_id"):
                op["shape_id"] = str(merged["shape_id"]).strip()
            op["meta"] = {"slide_index": slide_raw, "kind": "layout", "layout": preset}
            return self._finish_v03_op(op, raw, merged)

        if action == "insert_summary":
            title = str(merged.get("title") or "").strip()
            if not title:
                return None, "insert_summary 需要 title"
            items_raw = merged.get("items")
            if not isinstance(items_raw, list):
                return None, "insert_summary 需要 items 列表"
            items = [str(item).strip() for item in items_raw if str(item).strip()]
            if len(items) < 2:
                return None, "insert_summary 至少需要 2 条 items"
            position = _as_int(merged.get("position", 1))
            if position is None or not (0 <= position <= self.view.total_slides):
                return None, f"position 必须在 0..{self.view.total_slides}"
            op["title"] = ai.clean_text(title, 60)
            op["items"] = [ai.clean_text(item, 80) for item in items][:30]
            op["position"] = position
            op["meta"] = {"kind": "summary", "count": len(op["items"])}
            return self._finish_v03_op(op, raw, merged)

        if action == "edit_chart":
            shape_id = str(raw.get("shape_id") or raw.get("target_id") or "").strip()
            if not shape_id:
                return None, "缺少 shape_id"
            entry = self.view.object_by_id.get(shape_id) or self.view.element_by_id.get(shape_id)
            if entry is None:
                return None, "对象不存在，请先 read_slides / inspect_shapes 确认"
            slide_index = _slide_index_of(entry)
            if not self.view.is_scoped(slide_index):
                return None, "对象不在当前处理范围"
            if entry.get("kind") != "chart":
                return None, "edit_chart 只能作用于图表对象（kind=chart）"
            series_raw = merged.get("series")
            if not isinstance(series_raw, list) or not series_raw:
                return None, 'edit_chart 需要 series 列表（如 [{"name":"营收","values":[1,2]}]）'
            for item in series_raw:
                if not isinstance(item, dict) or not str(item.get("name") or "").strip():
                    return None, "series 每项需要 name"
                values = item.get("values")
                if values is not None and not isinstance(values, list):
                    return None, "series.values 必须是列表"
            categories = merged.get("categories")
            if categories is not None:
                if not isinstance(categories, list) or not categories:
                    return None, "categories 必须是非空列表"
                for item in series_raw:
                    if item.get("values") is None:
                        return None, f"series '{item.get('name')}' 缺少 values"
                    if len(item["values"]) != len(categories):
                        return None, f"series '{item.get('name')}' 的值数量与类目数量不一致"
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            if categories is not None:
                op["categories"] = [str(c) for c in categories]
            op["series"] = [
                {
                    "name": str(item.get("name")).strip(),
                    **({"values": item.get("values")} if item.get("values") is not None else {}),
                }
                for item in series_raw
            ]
            op["meta"] = {"slide_index": slide_index, "kind": "chart"}
            return self._finish_v03_op(op, raw, merged)

        if action == "edit_notes":
            text = merged.get("text")
            if text is None:
                return None, "edit_notes 需要 text（空字符串表示清空备注）"
            slide_raw = _as_int(merged.get("slide_index"))
            if slide_raw is None or not self.view.is_scoped(slide_raw):
                return None, "edit_notes 需要 slide_index（且在当前处理范围内）"
            op["text"] = str(text)[:2000]
            op["slide_index"] = slide_raw
            op["meta"] = {"slide_index": slide_raw, "kind": "notes"}
            return self._finish_v03_op(op, raw, merged)

        if action == "highlight_text":
            find = str(merged.get("find") or "").strip()
            if not find:
                return None, "highlight_text 需要 find"
            if len(find) > 200:
                return None, "find 过长（最多 200 字符）"
            color = None
            if merged.get("color"):
                try:
                    color = edits._bg_color(merged.get("color"), "color")
                except edits.PatchError as exc:
                    return None, str(exc)
            slide_raw = _as_int(merged.get("slide_index"))
            if slide_raw is not None and not self.view.is_scoped(slide_raw):
                return None, "slide_index 不在当前处理范围"
            op["find"] = find
            if color:
                op["color"] = color
            if slide_raw is not None:
                op["slide_index"] = slide_raw
            op["meta"] = {"kind": "highlight", "find": find}
            return self._finish_v03_op(op, raw, merged)

        if action in ("set_hyperlink", "remove_hyperlink"):
            shape_id = str(raw.get("shape_id") or raw.get("target_id") or "").strip()
            if not shape_id:
                return None, "缺少 shape_id"
            entry, slide_index, error = self._v03_resolve(shape_id)
            if error:
                return None, error
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            if action == "set_hyperlink":
                try:
                    op["url"] = edits._normalize_url(merged.get("url"))
                except edits.PatchError as exc:
                    return None, str(exc)
                needle = merged.get("text")
                if needle is not None and str(needle).strip():
                    op["text"] = str(needle)[:200]
            op["meta"] = {"slide_index": slide_index, "kind": "hyperlink"}
            return self._finish_v03_op(op, raw, merged)

        if action in ("theme_rebrand", "recolor"):
            _slide_index, scope_label, scope_error = self._v03_scope(merged, deck_only=True)
            if scope_error:
                return None, scope_error
            op["scope"] = scope_label
            if action == "theme_rebrand":
                palette_raw = merged.get("palette") if isinstance(merged.get("palette"), dict) else {}
                fonts_raw = merged.get("fonts") if isinstance(merged.get("fonts"), dict) else {}
                if not palette_raw and not fonts_raw:
                    return None, "theme_rebrand 需要 palette（accent1..6 等）或 fonts（major/minor）"
                try:
                    for key, value in palette_raw.items():
                        edits._theme_hex(value, str(key))
                        if str(key).strip().lower() not in edits._THEME_SLOT_LOOKUP:
                            raise edits.PatchError(f"未知主题槽位 {key}")
                    for key in fonts_raw:
                        if str(key).strip().lower() not in ("major", "minor"):
                            raise edits.PatchError(f"未知字体槽位 {key}")
                except edits.PatchError as exc:
                    return None, str(exc)
                if palette_raw:
                    op["palette"] = {
                        str(k).strip().lower(): str(v).strip().lstrip("#").upper()
                        for k, v in palette_raw.items()
                    }
                if fonts_raw:
                    op["fonts"] = {str(k).strip().lower(): str(v).strip()[:100] for k, v in fonts_raw.items()}
                op["meta"] = {
                    "kind": "theme",
                    "colors": len(palette_raw),
                    "fonts": sorted(fonts_raw) or None,
                }
            else:  # recolor
                mapping_raw = merged.get("mapping")
                if not isinstance(mapping_raw, dict) or not mapping_raw:
                    return None, 'recolor 需要 mapping（如 {"FF0000":"0066CC"}）'
                try:
                    for key, value in mapping_raw.items():
                        source = str(key or "").strip().lstrip("#").upper()
                        if not edits._COLOR_RE.fullmatch(source):
                            raise edits.PatchError(f"mapping 源颜色需要 6-digit hex：{key!r}")
                        edits._bg_color(value, f"mapping[{key}]")
                except edits.PatchError as exc:
                    return None, str(exc)
                op["mapping"] = {
                    str(k).strip().lstrip("#").upper(): str(v).strip().lstrip("#").upper()
                    for k, v in mapping_raw.items()
                }
                op["meta"] = {"kind": "recolor", "colors": len(op["mapping"])}
            return self._finish_v03_op(op, raw, merged)

        # ---------- v0.7：原生图表创建 / 段落排版 / 文本框自适应 / 分节 ----------

        if action == "add_chart":
            slide_raw = _as_int(merged.get("slide_index"))
            if slide_raw is None or not self.view.is_scoped(slide_raw):
                return None, "add_chart 需要 slide_index（且在当前处理范围内）"
            raw_type = str(merged.get("chart_type") or merged.get("kind") or merged.get("type") or "").strip().lower()
            chart_enum = edits._CHART_TYPE_ALIASES.get(raw_type)
            if chart_enum is None:
                return None, (
                    f"chart_type 不支持：{raw_type or '空'}"
                    "（可选 column/bar/bar_h/line/pie/area/doughnut，即柱状/条形/折线/饼/面积/环形图）"
                )
            # 中文别名归一到规范名，卡片与去重键稳定
            chart_type = next(
                name for name in _CANONICAL_CHART_TYPES if edits._CHART_TYPE_ALIASES[name] == chart_enum
            )
            categories_raw = merged.get("categories")
            if not isinstance(categories_raw, list) or not categories_raw:
                return None, "add_chart 需要 categories 列表（如 ['Q1','Q2']）"
            if len(categories_raw) > edits.MAX_CHART_POINTS:
                return None, f"categories 过多（最多 {edits.MAX_CHART_POINTS} 个）"
            categories = []
            for item in categories_raw:
                if isinstance(item, (dict, list, bool)) or item is None or not str(item).strip():
                    return None, f"categories 每项必须是字符串（类目名，收到 {item!r}）"
                categories.append(str(item).strip())
            series_raw = merged.get("series")
            if not isinstance(series_raw, list) or not series_raw:
                return None, 'add_chart 需要 series 列表（如 [{"name":"营收","values":[1,2]}]）'
            if len(series_raw) > edits.MAX_CHART_SERIES:
                return None, f"series 过多（最多 {edits.MAX_CHART_SERIES} 个）"
            if chart_enum in (edits._CHART_TYPE_ALIASES["pie"], edits._CHART_TYPE_ALIASES["doughnut"]) and len(series_raw) > 1:
                return None, "饼图/环形图只支持一个 series（多余系列不会被渲染）"
            series: List[Dict[str, Any]] = []
            for position, item in enumerate(series_raw, start=1):
                if not isinstance(item, dict):
                    return None, "series 每项需要是对象（name/values）"
                name = str(item.get("name") or "").strip()
                if not name:
                    return None, f"series 第 {position} 项缺少 name"
                values_raw = item.get("values")
                if not isinstance(values_raw, list) or not values_raw:
                    return None, f"series「{name}」缺少 values 数值列表"
                values: List[Any] = []
                for value in values_raw:
                    number = _finite_float(value)
                    if number is None:
                        return None, f"series「{name}」的 values 必须是数值列表（收到 {value!r}）"
                    values.append(int(number) if number.is_integer() else number)
                if len(values) != len(categories):
                    return None, f"series「{name}」的值数量（{len(values)}）与类目数量（{len(categories)}）不一致"
                series.append({"name": name, "values": values})
            title = str(merged.get("title") or "").strip()
            if len(title) > 200:
                return None, "title 过长（最多 200 字符）"
            bbox, bbox_error = (None, None)
            if merged.get("bbox_emu") is not None:
                bbox, bbox_error = self._norm_bbox(merged.get("bbox_emu"), None)
                if bbox is None:
                    return None, bbox_error
            op["slide_index"] = slide_raw
            op["chart_type"] = chart_type
            op["categories"] = categories
            op["series"] = series
            if title:
                op["title"] = title
            if bbox:
                op["bbox_emu"] = bbox
            if merged.get("legend") is not None:
                legend = _as_bool(merged.get("legend"))
                if legend is None:
                    return None, "legend 必须是布尔值（true/false）"
                op["legend"] = legend
            op["meta"] = {
                "slide_index": slide_raw, "kind": "chart", "chart_type": chart_type,
                "series": len(series), "categories": len(categories),
            }
            if bbox:
                op["meta"]["bbox_emu"] = bbox
            return self._finish_v03_op(op, raw, merged, extra=("chart_type", chart_type))

        if action == "paragraph_format":
            shape_id = str(raw.get("shape_id") or raw.get("target_id") or raw.get("id") or "").strip()
            if not shape_id:
                return None, "paragraph_format 缺少 shape_id"
            # 与 edit 同一套解析：普通文本形状 / 组内子形状 / 表格单元格；SmartArt 节点没有 TextFrame
            entry, error = self.view.resolve_text_target(shape_id)
            if entry is None:
                return None, error
            if entry.get("kind") == "smartart_node":
                return None, "paragraph_format 不支持 SmartArt 节点（没有可直接排版的文本框）"
            slide_index = _slide_index_of(entry)
            if not self.view.is_scoped(slide_index):
                return None, "对象不在当前处理范围"
            args, args_error = self._paragraph_format_args(merged)
            if args is None:
                return None, args_error
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            op.update(args)
            op["meta"] = {"slide_index": slide_index, "kind": entry.get("kind"), **args}
            if entry.get("kind") == "table_cell":
                op["table_shape_id"] = entry.get("table_shape_id")
                op["row"] = entry.get("row")
                op["col"] = entry.get("col")
            return self._finish_v03_op(
                op, raw, merged,
                extra=("paragraph_format", json.dumps(args, ensure_ascii=False, sort_keys=True)),
            )

        if action == "set_text_fit":
            shape_id = str(raw.get("shape_id") or raw.get("target_id") or raw.get("id") or "").strip()
            if not shape_id:
                return None, "set_text_fit 缺少 shape_id"
            if edits.parse_cell_id(shape_id):
                return None, (
                    "set_text_fit 不支持表格单元格（表格的垂直对齐/内边距由单元格属性决定）；请对普通文本形状使用"
                )
            # 空文本框（v0.7 起是 kind=shape 的对象）也允许：先定自适应再填字是常见顺序
            entry, slide_index, error = self._v03_resolve(shape_id)
            if error:
                return None, error
            kind = str(entry.get("kind") or "")
            if kind == "shape" and entry.get("has_text_frame"):
                kind = "text"
            if kind != "text":
                return None, "set_text_fit 只能作用于带文本框的形状；请用 inspect_shapes 确认 shape_id"
            args, args_error = self._text_fit_args(merged)
            if args is None:
                return None, args_error
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            op.update(args)
            op["meta"] = {
                "slide_index": slide_index, "kind": "text",
                "shape_name": entry.get("shape_name") or entry.get("name"), **args,
            }
            return self._finish_v03_op(
                op, raw, merged, extra=("text_fit", json.dumps(args, ensure_ascii=False, sort_keys=True))
            )

        if action == "set_sections":
            slide_index, scope_label, scope_error = self._v03_scope(merged, deck_only=True)
            if scope_error:
                return None, scope_error
            op["slide_index"] = slide_index  # 整份范围：None（与 font_unify 等 deck 操作一致）
            op["scope"] = scope_label
            sections_raw = merged.get("sections")
            try:
                normalized = edits._normalize_sections(sections_raw, self.view.total_slides)
            except edits.PatchError as exc:
                return None, str(exc)
            sections_out: List[Dict[str, Any]] = []
            for (name, _indices), entry in zip(normalized, sections_raw):
                pages = entry.get("pages")
                if isinstance(pages, str):
                    pages = pages.strip() if pages.strip().lower() == "all" else pages
                else:
                    pages = list(pages)
                sections_out.append({"name": name, "pages": pages})
            if not sections_out:
                op["description"] = self._description(raw, "取消全部分节")
            op["sections"] = sections_out
            op["meta"] = {
                "kind": "sections", "count": len(sections_out),
                "names": [section["name"] for section in sections_out],
            }
            return self._finish_v03_op(
                op, raw, merged,
                extra=("sections", tuple((name, tuple(indices)) for name, indices in normalized)),
            )

        # ---------- v0.7：形状样式 / 图片编辑 / 表格样式 / 画形状 / 组合 / 表格转图表 ----------

        if action == "set_shape_style":
            shape_id = str(raw.get("shape_id") or raw.get("target_id") or raw.get("id") or "").strip()
            if not shape_id:
                return None, "set_shape_style 缺少 shape_id"
            # 与 edit 同一套解析：普通形状 / 文本框 / 图片 / 连接符 / 组内子形状
            entry, slide_index, error = self._v03_resolve(shape_id)
            if error:
                return None, error
            rejected = _style_target_error(entry, shape_id, action)
            if rejected:
                return None, rejected
            error = self._slide_index_mismatch(merged, slide_index)
            if error:
                return None, error
            args, args_error = self._shape_style_args(merged)
            if args is None:
                return None, args_error
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            op.update(args)
            op["meta"] = {
                "slide_index": slide_index, "kind": entry.get("kind"),
                "shape_name": entry.get("shape_name") or entry.get("name"),
                "changed_keys": list(args),
            }
            return self._finish_v03_op(op, raw, merged, extra=("shape_style", _json_key(args)))

        if action == "edit_picture":
            shape_id = str(raw.get("shape_id") or raw.get("target_id") or raw.get("id") or "").strip()
            if not shape_id:
                return None, "edit_picture 缺少 shape_id"
            entry, slide_index, error = self._v03_resolve(shape_id)
            if error:
                return None, error
            if str(entry.get("kind")) != "picture":
                return None, "edit_picture 只能作用于图片对象；请用 inspect_shapes 确认 shape_id（kind=picture）"
            error = self._slide_index_mismatch(merged, slide_index)
            if error:
                return None, error
            args, args_error = self._picture_edit_args(merged)
            if args is None:
                return None, args_error
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            op.update(args)
            op["meta"] = {
                "slide_index": slide_index, "kind": "picture",
                "shape_name": entry.get("shape_name") or entry.get("name"), **args,
            }
            return self._finish_v03_op(op, raw, merged, extra=("picture_edit", _json_key(args)))

        if action == "table_style":
            shape_id = str(
                raw.get("shape_id") or raw.get("table_shape_id") or raw.get("target_id") or ""
            ).strip()
            if not shape_id:
                return None, "table_style 缺少 shape_id（表格对象 id，如 s3_id5；单元格 id 也可以）"
            cell_ref = edits.parse_cell_id(shape_id)
            table_id = cell_ref[0] if cell_ref else shape_id
            table = self.view.table_by_id.get(table_id)
            if table is None:
                if table_id in self.view.object_by_id or table_id in self.view.element_by_id:
                    return None, "table_style 只能作用于表格对象；请用 read_slides / read_table 找到表格 shape_id"
                return None, "表格不存在，请先 read_slides 或 read_table 确认"
            slide_index = _slide_index_of(table)
            if not self.view.is_scoped(slide_index):
                return None, "表格不在当前处理范围"
            error = self._slide_index_mismatch(merged, slide_index)
            if error:
                return None, error
            args, args_error = self._table_style_args(merged)
            if args is None:
                return None, args_error
            op["shape_id"] = table_id
            op["slide_index"] = slide_index
            op.update(args)
            op["meta"] = {
                "slide_index": slide_index, "kind": "table", "shape_name": table.get("name"), **args,
            }
            return self._finish_v03_op(op, raw, merged, extra=("table_style", _json_key(args)))

        if action == "add_shape":
            slide_index, slide_error = self._target_slide(merged, action)
            if slide_error:
                return None, slide_error
            try:
                _mso, prst = shapes_draw._resolve_kind(merged.get("kind"))
            except ValueError as exc:
                return None, _engine_reason(exc, "add_shape")
            has_emu = merged.get("bbox_emu") is not None
            has_frac = merged.get("bbox_frac") is not None
            if has_emu == has_frac:
                return None, "bbox_emu 与 bbox_frac 必须且只能提供一个（整数 EMU 坐标 / 相对页面的 0–1 小数）"
            if has_frac:
                bbox, bbox_error = self._frac_bbox(merged.get("bbox_frac"))
            else:
                bbox, bbox_error = self._emu_bbox(merged.get("bbox_emu"), "bbox_emu")
            if bbox is None:
                return None, bbox_error
            args: Dict[str, Any] = {
                "kind": _SHAPE_PRST_NAMES.get(prst) or str(merged.get("kind")).strip(),
                "bbox_emu": bbox,
            }
            text = merged.get("text")
            if text is not None and not (isinstance(text, str) and not text.strip()):
                if not isinstance(text, str):
                    return None, f"text 必须是字符串（收到 {text!r}）"
                if len(text) > 2000:
                    return None, "text 过长（最多 2000 字符）"
                args["text"] = text
            name, name_error = self._name_arg(merged)
            if name_error:
                return None, name_error
            if name:
                args["name"] = name
            style, style_error = self._shape_style_args(
                merged, keys=("fill", "line", "shadow", "corner_radius")
            )
            if style_error:
                return None, style_error
            args.update(style or {})
            op["slide_index"] = slide_index
            op.update(args)
            op["description"] = self._description(
                raw, f"插入{shapes_draw._ZH_NAME.get(prst, args['kind'])}"
            )
            op["meta"] = {"slide_index": slide_index, **args}  # meta.kind 即形状类型（rectangle / …）
            return self._finish_v03_op(op, raw, merged, extra=("add_shape", _json_key(args)))

        if action == "add_line":
            slide_index, slide_error = self._target_slide(merged, action)
            if slide_error:
                return None, slide_error
            args, args_error = self._line_args(merged)
            if args is None:
                return None, args_error
            op["slide_index"] = slide_index
            op.update(args)
            op["meta"] = {"slide_index": slide_index, "kind": "line", **args}
            return self._finish_v03_op(op, raw, merged, extra=("add_line", _json_key(args)))

        if action == "group_objects":
            slide_index, slide_error = self._target_slide(merged, action)
            if slide_error:
                return None, slide_error
            raw_ids = merged.get("shape_ids")
            if not isinstance(raw_ids, list):
                return None, (
                    f"group_objects 需要 shape_ids 列表（本页顶层对象 id，2–{edits.MAX_GROUP_MEMBERS} 个）"
                )
            ids: List[str] = []
            for value in raw_ids:
                sid = str(value or "").strip()
                if not sid:
                    return None, "shape_ids 含空 id"
                if sid not in ids:
                    ids.append(sid)
            if not 2 <= len(ids) <= edits.MAX_GROUP_MEMBERS:
                return None, f"group_objects 需要 2–{edits.MAX_GROUP_MEMBERS} 个对象（收到 {len(ids)} 个）"
            for sid in ids:
                if edits.parse_cell_id(sid):
                    return None, f"{sid} 是表格单元格，不能参与组合；表格请用表格对象 id"
                entry, member_slide, error = self._v03_resolve(sid)
                if error:
                    return None, f"{sid}：{error}"
                if member_slide != slide_index:
                    return None, "group_objects 只支持同一页内的对象"
                if entry.get("grouped"):
                    return None, f"{sid} 在分组内，不能再参与组合（如需调整请先 ungroup）"
            name, name_error = self._name_arg(merged)
            if name_error:
                return None, name_error
            op["slide_index"] = slide_index
            op["shape_ids"] = ids
            if name:
                op["name"] = name
            op["description"] = self._description(raw, f"组合 {len(ids)} 个对象")
            op["meta"] = {"slide_index": slide_index, "kind": "group", "count": len(ids), "members": ids}
            if name:
                op["meta"]["name"] = name
            return self._finish_v03_op(op, raw, merged, extra=("group_objects", name))

        if action == "ungroup":
            shape_id = str(raw.get("shape_id") or raw.get("target_id") or raw.get("id") or "").strip()
            if not shape_id:
                return None, "ungroup 缺少 shape_id"
            entry, slide_index, error = self._v03_resolve(shape_id)
            if error:
                return None, error
            if str(entry.get("kind")) != "group":
                return None, "ungroup 需要组合对象（kind=group）；请用 inspect_shapes 确认 shape_id"
            error = self._slide_index_mismatch(merged, slide_index)
            if error:
                return None, error
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            op["meta"] = {
                "slide_index": slide_index, "kind": "group", "shape_name": entry.get("name"),
                "child_count": self.view.child_counts.get(shape_id, 0),
            }
            return self._finish_v03_op(op, raw, merged)

        if action == "chart_from_table":
            table_id = str(
                merged.get("table_shape_id") or raw.get("shape_id") or raw.get("target_id") or ""
            ).strip()
            cell_ref = edits.parse_cell_id(table_id)
            if cell_ref:
                table_id = cell_ref[0]  # 单元格 id → 它所在的表格
            if not table_id:
                return None, "chart_from_table 缺少 table_shape_id（表格对象 id，如 s3_id5；单元格 id 也可以）"
            table = self.view.table_by_id.get(table_id)
            if table is None:
                return None, "table_shape_id 不是表格；请先用 read_slides / read_table 找到表格 shape_id"
            slide_index = _slide_index_of(table)
            if not self.view.is_scoped(slide_index):
                return None, "表格不在当前处理范围"
            error = self._slide_index_mismatch(merged, slide_index)
            if error:
                return None, error
            chart_type, type_error = self._chart_type_arg(merged)
            if chart_type is None:
                return None, type_error
            replace = merged.get("replace_table")
            if replace is not None and (replace if isinstance(replace, bool) else _as_bool(replace)):
                # 对话里不让一个看不见的开关删掉整张表格；要顶替表格走 position=replace（卡片上有显示）
                return None, (
                    "chart_from_table 不接受 replace_table（true 会删除原表格）；"
                    "要顶替表格请写 position=replace（同样会移除原表格，需在 description 里说明）"
                )
            args = {"chart_type": chart_type}
            title = merged.get("title")
            if title is not None:
                title = str(title).strip()
                if len(title) > 200:
                    return None, "title 过长（最多 200 字符）"
                if title:
                    args["title"] = title
            position = str(merged.get("position") or "right").strip().lower()
            if position not in chart_build.POSITIONS:
                return None, f"position 只能是 right / below / replace（收到 {merged.get('position')!r}）"
            args["position"] = position
            if merged.get("bbox_emu") is not None:
                bbox, bbox_error = self._chart_bbox(merged.get("bbox_emu"))
                if bbox is None:
                    return None, bbox_error
                args["bbox_emu"] = bbox
            for name, minimum, unit in (("gap_emu", 0, "非负整数"), ("width_emu", 1, "正整数"),
                                        ("height_emu", 1, "正整数")):
                if merged.get(name) is None:
                    continue
                value = _as_int(merged.get(name))
                if value is None or value < minimum:
                    return None, f"{name} 必须是{unit} EMU（收到 {merged.get(name)!r}）"
                args[name] = value
            categories_from = str(merged.get("categories_from") or "auto").strip().lower()
            if categories_from not in chart_build.CATEGORIES_FROM:
                return None, (
                    f"categories_from 只能是 auto / first_col / first_row / no_header"
                    f"（收到 {merged.get('categories_from')!r}）"
                )
            args["categories_from"] = categories_from
            op["slide_index"] = slide_index
            op["table_shape_id"] = table_id
            op.update(args)
            op["description"] = self._description(raw, f"表格转图表（{_chart_type_label(chart_type)}）")
            op["meta"] = {
                "slide_index": slide_index, "kind": "chart", "table_shape_id": table_id,
                "chart_type": chart_type, "position": position,
            }
            return self._finish_v03_op(
                op, raw, merged, extra=("chart_from_table", table_id, _json_key(args))
            )

        # ---------- v0.5 补通：切换动画 / 隐藏页 / 文档属性 / 替代文本 / lint 自修 ----------

        if action == "set_transition":
            if merged.get("slide_index") is not None and merged.get("pages") not in (None, ""):
                return None, "slide_index 与 pages 只能给一个（单页用 slide_index，多页用 pages）"
            try:
                effect = edits._transition_effect(merged)
                if effect != "none":
                    edits._build_transition(effect, merged)  # 只为校验 speed / advance / direction
            except edits.PatchError as exc:
                return None, str(exc)
            op["effect"] = effect
            if effect != "none":
                if merged.get("speed") is not None:
                    op["speed"] = edits._TRANSITION_SPEEDS.get(str(merged.get("speed")).strip().lower())
                advance_click = merged.get("advance_on_click", merged.get("adv_click"))
                if advance_click is not None:
                    op["advance_on_click"] = bool(advance_click)
                advance_after = merged.get("advance_after", merged.get("advance_after_seconds"))
                if advance_after is not None:
                    seconds = float(advance_after)
                    op["advance_after"] = int(seconds) if seconds.is_integer() else seconds
                if edits._TRANSITION_DIRS[effect]:
                    direction = merged.get("direction") or merged.get("dir")
                    if direction is not None:
                        op["direction"] = str(direction).strip()
            if merged.get("pages") not in (None, ""):
                indices, pages_out, pages_error = self._pages_selector(merged, action)
                if pages_error:
                    return None, pages_error
                op["pages"] = pages_out
                op["slide_index"] = None  # 多页 / 整份：apply 侧以 pages 为准
                targets = len(indices)
            else:
                # 不写 pages：单页范围缺省只改当前页；整份范围才是整套（与 font_scale 同一套范围规则）
                slide_index, _scope_label, scope_error = self._v03_scope(merged)
                if scope_error:
                    return None, scope_error
                op["slide_index"] = slide_index
                targets = 1 if slide_index is not None else self.view.total_slides
                if slide_index is None:
                    op["pages"] = "all"
            op["meta"] = {"kind": "transition", "effect": effect, "pages": targets}
            options = {
                name: op[name]
                for name in ("speed", "advance_on_click", "advance_after", "direction")
                if name in op
            }
            return self._finish_v03_op(op, raw, merged, extra=("transition", effect, _json_key(options)))

        if action in ("hide_slide", "show_slide"):
            hide = action == "hide_slide"
            # pages 必须明说（缺省整份会把所有页一起隐藏 / 显示）；单页范围缺省取当前页
            indices, pages_out, pages_error = self._pages_selector(
                merged, action, allow_all=not hide, default_current=True
            )
            if pages_error:
                return None, pages_error
            op["pages"] = pages_out
            op["slide_index"] = None if pages_out == "all" else indices[0]
            op["hidden"] = hide
            op["meta"] = {
                "kind": "visibility", "hidden": hide, "pages": len(indices),
                "page_numbers": [index + 1 for index in indices[:20]],
            }
            return self._finish_v03_op(op, raw, merged, extra=("visibility", hide))

        if action == "edit_props":
            if merged.get("slide_index") is not None:
                return None, "edit_props 改的是整份文稿的文档属性，不需要 slide_index；请去掉后重试"
            if len(self.view.scope_slides) < self.view.total_slides:
                return None, _DECK_SCOPE_HINT
            props, props_error = self._props_args(merged)
            if props_error:
                return None, props_error
            op["scope"] = "deck"
            op["props"] = props
            op["meta"] = {"kind": "props", "fields": sorted(props)}
            return self._finish_v03_op(op, raw, merged, extra=("props", _json_key(props)))

        if action == "set_alt_text":
            shape_id = str(raw.get("shape_id") or raw.get("target_id") or raw.get("id") or "").strip()
            if not shape_id:
                return None, "set_alt_text 缺少 shape_id"
            if edits.parse_cell_id(shape_id):
                return None, (
                    f"set_alt_text 不支持表格单元格：{shape_id}；请对表格对象本身"
                    "（如 s3_id5）、图片或形状设置"
                )
            if edits.SMARTART_NODE_ID_RE.fullmatch(shape_id):
                return None, (
                    f"set_alt_text 不支持 SmartArt 节点：{shape_id}；请对 SmartArt 整体对象设置"
                )
            entry, slide_index, error = self._v03_resolve(shape_id)
            if error:
                return None, error
            text = merged.get("alt_text")
            if text is None:
                text = merged.get("descr")
            if text is None:
                return None, "set_alt_text 需要 alt_text（空字符串表示清除替代文本）"
            if not isinstance(text, str):
                text = str(text)
            if len(text) > edits.MAX_ALT_TEXT_CHARS:
                return None, f"alt_text 过长（最多 {edits.MAX_ALT_TEXT_CHARS} 字符）"
            error = self._slide_index_mismatch(merged, slide_index)
            if error:
                return None, error
            op["shape_id"] = shape_id
            op["slide_index"] = slide_index
            op["alt_text"] = text
            op["meta"] = {
                "slide_index": slide_index, "kind": entry.get("kind"),
                "shape_name": entry.get("shape_name") or entry.get("name"),
            }
            return self._finish_v03_op(op, raw, merged, extra=("alt_text", text))

        if action == "fix_issues":
            kinds_raw = merged.get("kinds")
            if kinds_raw is None:
                kinds = list(lint.FIXABLE_KINDS)
            elif isinstance(kinds_raw, str):
                kinds = [kinds_raw.strip().lower()]
            elif isinstance(kinds_raw, list):
                kinds = [str(kind).strip().lower() for kind in kinds_raw]
            else:
                return None, "fix_issues 的 kinds 必须是字符串或列表（text_overflow / font_size_out_of_range / shape_off_canvas）"
            if not kinds or any(not kind for kind in kinds):
                return None, "fix_issues 的 kinds 不能为空（text_overflow / font_size_out_of_range / shape_off_canvas）"
            unknown = [kind for kind in kinds if kind not in lint.FIXABLE_KINDS]
            if unknown:
                return None, (
                    f"fix_issues 不支持的问题类型：{unknown}"
                    "（可选 text_overflow / font_size_out_of_range / shape_off_canvas）"
                )
            kinds = list(dict.fromkeys(kinds))
            if merged.get("pages") in (None, "") or (
                isinstance(merged.get("pages"), str) and merged.get("pages").strip().lower() in ("all", "*", "全部")
            ):
                # 缺省整份：需要整份范围（与其它 deck 操作一致）
                if len(self.view.scope_slides) < self.view.total_slides:
                    return None, _DECK_SCOPE_HINT
                op["pages"] = "all"
                targets = self.view.total_slides
            else:
                indices, pages_out, pages_error = self._pages_selector(merged, action)
                if pages_error:
                    return None, pages_error
                op["pages"] = pages_out
                targets = len(indices)
            op["slide_index"] = None  # lint 自修按 pages 选页，不绑单个对象
            op["kinds"] = kinds
            op["meta"] = {"kind": "fix", "kinds": kinds, "pages": targets}
            return self._finish_v03_op(op, raw, merged, extra=("fix", tuple(kinds)))

        return None, f"不支持的操作：{action}"

    def _v03_scope_deck_required(self, merged: Dict[str, Any]):
        """slide_background needs an explicit, in-scope slide_index."""
        slide_raw = merged.get("slide_index")
        index = _as_int(slide_raw)
        if index is None:
            return None, "slide_background 需要 slide_index"
        if not self.view.is_scoped(index):
            return None, "slide_index 不在当前处理范围"
        return index, None

    def _finish_v03_op(
        self, op: Dict[str, Any], raw: Dict[str, Any], merged: Dict[str, Any],
        extra: Optional[tuple] = None,
    ) -> Tuple[Optional[Dict[str, Any]], Optional[str]]:
        """去重登记。extra 追加进去重键：同一对象上不同参数的 v0.7 排版/分节操作是不同操作。"""
        op.setdefault("meta", {})
        if "slide_index" in op:
            op["meta"].setdefault("slide_index", op["slide_index"])
        key = tuple(
            _hashable(part)
            for part in (
                op.get("action"),
                op.get("slide_index"),
                op.get("shape_id"),
                tuple(op.get("shape_ids") or []),
                op.get("font_name"),
                op.get("find"),
                op.get("replace"),
                op.get("delta_pt"),
                op.get("align"),
                op.get("mode"),
                op.get("op"),
                op.get("pages"),
                op.get("layout"),
                op.get("title"),
                op.get("url"),
                json.dumps(op.get("items"), ensure_ascii=False) if op.get("items") else None,
                json.dumps(op.get("series"), ensure_ascii=False) if op.get("series") else None,
                json.dumps(op.get("categories"), ensure_ascii=False) if op.get("categories") else None,
                op.get("position"),
                op.get("color"),
                json.dumps(op.get("gradient"), ensure_ascii=False, sort_keys=True) if op.get("gradient") else None,
                # v0.5：重主题 / 调色板映射（不同 palette 是不同操作）
                json.dumps(op.get("palette"), ensure_ascii=False, sort_keys=True) if op.get("palette") else None,
                json.dumps(op.get("fonts"), ensure_ascii=False, sort_keys=True) if op.get("fonts") else None,
                json.dumps(op.get("mapping"), ensure_ascii=False, sort_keys=True) if op.get("mapping") else None,
                *(extra or ()),
            )
        )
        if key in self.v03_keys:
            return None, "已提交过相同的批量操作"
        self.v03_keys.add(key)
        return op, None

    def _register(self, op: Dict[str, Any]) -> None:
        action = op.get("action")
        shape_id = str(op.get("shape_id") or "")
        if action in TEXT_ACTIONS and shape_id:
            self.text_targets.add(shape_id)
        elif action == "style" and shape_id:
            self.style_targets.add(shape_id)
        elif action == "geometry" and shape_id:
            self.geometry_targets.add(shape_id)
        elif action == "add_textbox":
            bbox = op.get("bbox_emu") or {}
            self.add_keys.add(
                (
                    op.get("slide_index"),
                    _normalize_text(op.get("after")),
                    bbox.get("x"),
                    bbox.get("y"),
                    bbox.get("w"),
                    bbox.get("h"),
                )
            )
        elif action in SLIDE_ACTIONS:
            self.slide_keys.add(
                (
                    action,
                    op.get("source_slide"),
                    op.get("position"),
                    op.get("after_slide"),
                    op.get("layout_index"),
                    op.get("slide"),
                    op.get("to"),
                )
            )

    def _op_summary(self, op: Dict[str, Any]) -> Dict[str, Any]:
        item = {
            "id": op.get("id"),
            "action": op.get("action"),
            "slide_index": op.get("slide_index"),
            "description": op.get("description"),
        }
        if op.get("shape_id"):
            item["shape_id"] = op.get("shape_id")
        if op.get("scope"):
            item["scope"] = op.get("scope")
        if op.get("action") == "add_textbox":
            item["text"] = _clip(op.get("after"), 80)
        if op.get("action") in SLIDE_ACTIONS:
            for key in ("source_slide", "position", "after_slide", "layout_index", "slide", "to"):
                if op.get(key) is not None:
                    item[key] = op.get(key)
            if op.get("action") == "add_outline_slides":
                item["cover"] = op.get("cover")
                item["pages"] = (op.get("meta") or {}).get("pages")
                item["outline"] = _clip(op.get("outline"), 200)
        if op.get("action") in V03_ACTIONS:
            for key in (
                "font_name", "find", "replace", "delta_pt", "align", "mode", "op",
                "shape_ids", "skip_first", "position", "start", "color", "gradient",
                "offset_emu", "pages", "layout", "title", "items", "url", "text",
                "categories", "series", "palette", "fonts", "mapping", "type",
                "duration_ms", "advance_after_ms", "advance_on_click", "props",
                "alt_text", "hidden",
                # v0.7：图表 / 段落排版 / 文本框自适应 / 分节 / 全稿换图
                "chart_type", "legend", "all_occurrences", "paragraphs", "line_spacing",
                "line_spacing_pt", "space_before_pt", "space_after_pt", "bullet", "bullet_char",
                "indent_level", "autofit", "word_wrap", "anchor", "margins_pt", "sections",
                # v0.7：形状样式 / 图片编辑 / 表格样式 / 画形状与线条 / 组合 / 表格转图表
                "kind", "name", "bbox_emu", "bbox_frac", "fill", "line", "shadow", "corner_radius",
                "rotation", "flip_h", "flip_v", "crop", "rounded", "border", "reset", "preset",
                "header_fill", "header_text_color", "body_fill", "band_fill", "band", "bold_header",
                "first_col", "table_shape_id", "gap_emu", "width_emu", "height_emu", "categories_from",
                "x1_emu", "y1_emu", "x2_emu", "y2_emu", "width_pt", "dash", "head", "tail",
                # v0.5：切换动画 / lint 自修
                "effect", "speed", "direction", "advance_after", "kinds",
            ):
                if op.get(key) is not None:
                    item[key] = op.get(key)
        return item

    # ---------- v0.7 工具：rewrite_text（AI 文案改写）/ consistency_check（整稿一致性检查） ----------
    # 两者都把产出推进同一个 store：受本轮操作预算（limit）与单批 ≤ MAX_OPS_PER_CALL 约束，
    # 超出预算的条数如实报给模型（让它缩小范围再调），不悄悄丢。

    def _tool_scope_error(self, slides: Any) -> Optional[str]:
        """工具参数 slides（0-based 页码列表）：省略 = 当前处理范围；给出的页都必须在范围内。"""
        if slides is None:
            return None
        if not isinstance(slides, list) or not slides:
            return "slides 必须是页码列表（0-based，如 [0, 2]）；省略表示当前处理范围"
        for value in slides:
            index = _as_int(value)
            if index is None:
                return f"slides 含无效页码（收到 {value!r}）"
            if not self.view.is_scoped(index):
                return f"第 {index + 1} 页（slide_index={index}）不在当前处理范围"
        return None

    def _fix_protected(self, obj: Dict[str, Any]) -> bool:
        """一致性修复只动处理范围内的非保护对象（检查本身看整份，修复不能越界）。"""
        return not self.view.is_scoped(_slide_index_of(obj)) or self._protected_text(obj)

    def _add_generated(self, patches: List[Dict[str, Any]]) -> Tuple[int, List[Dict[str, Any]], int]:
        """规划器 / 修复器产出的补丁 → 分批（≤ MAX_OPS_PER_CALL）推入 store，且不超本轮预算。

        返回 (加入数, 被 store 拒掉的 [{"id", "reason"}], 因预算未加入的条数)。"""
        budget = max(0, self.limit - len(self.ops))
        queued = patches[:budget]
        added = 0
        rejected: List[Dict[str, Any]] = []
        for start in range(0, len(queued), MAX_OPS_PER_CALL):
            chunk = queued[start:start + MAX_OPS_PER_CALL]
            result = self.add_batch(chunk)
            added += int(result.get("accepted") or 0)
            reasons = {entry.get("index"): entry.get("reason") for entry in result.get("reasons") or []}
            for index, patch in enumerate(chunk):
                if index in reasons:
                    rejected.append({
                        "id": str(patch.get("shape_id") or f"slide:{patch.get('slide_index')}"),
                        "reason": reasons[index],
                    })
        return added, rejected, max(0, len(patches) - len(queued))

    def tool_rewrite_text(self, args: Dict[str, Any]) -> Dict[str, Any]:
        """rewrite_text：整稿翻译 / 润色 / 精简 / 扩写 / 校对 / 讲稿 → 可审阅的 edit / edit_notes 操作。

        模型调用走 copyedit.plan_rewrite（注入 call_llm）；受保护文本（页码 / 页脚 / logo）跳过；
        只差空白的改写 store 会拒，先在这里滤掉；结果按预算分批加入 store。"""
        mode = str(args.get("mode") or "").strip().lower()
        if mode not in copyedit.MODES:
            return {"error": (
                "rewrite_text 需要 mode（translate 翻译 / polish 润色 / condense 精简 / "
                "expand 扩写 / proofread 校对 / notes 讲稿）"
            )}
        slides = args.get("slides")
        error = self._tool_scope_error(slides)
        if error:
            return {"error": error}
        # 不指定页码 = 当前处理范围（范围外的页改不了，store 也会拒）
        if slides is None and len(self.view.scope_slides) < self.view.total_slides:
            slides = list(self.view.scope_slides)
        shape_ids = args.get("shape_ids")
        if shape_ids is not None and (not isinstance(shape_ids, list) or not shape_ids):
            return {"error": 'shape_ids 必须是对象 id 列表（如 ["s0_id2"]）；省略表示不限'}
        title = _slide_title(self.view.objects_by_slide.get(0, []))
        try:
            result = copyedit.plan_rewrite(
                self.view.objects, mode=mode, call_llm=_copyedit_llm(mode),
                slides=slides, shape_ids=shape_ids,
                target_lang=args.get("target_lang"), tone=args.get("tone"),
                is_protected=self._protected_text,
                deck_title=None if title == "（无文本）" else title,
                total_minutes=args.get("total_minutes"),
            )
        except ValueError as exc:
            # 规划器把模型异常与参数错误都包成 ValueError（中文说明）；模型失败时提示模型别编造结果
            detail = _engine_reason(exc, "plan_rewrite")
            if detail.startswith("模型调用失败"):
                return {"error": f"rewrite_text {detail}；请向用户说明原因，不要编造改写结果"}
            return {"error": f"rewrite_text {detail}"}
        stats = result["stats"]
        if not stats["objects"]:
            return {
                "error": "所选范围内没有可读文本，未生成讲稿" if mode == "notes" else "所选范围内没有可改写的文本",
                "hint": "换一组页码（slides）或对象（shape_ids）后再调用，或用 finish 告知用户",
            }
        patches = [
            patch for patch in result["patches"]
            if not (patch.get("action") == "edit" and _whitespace_only_patch(patch))
        ]
        whitespace_only = len(result["patches"]) - len(patches)
        added, rejected, remaining = self._add_generated(patches)
        skipped: List[Dict[str, Any]] = list(result["skipped"]) + rejected
        skipped.extend({"id": None, "reason": "只差空白，无需修改"} for _ in range(whitespace_only))
        summary = f"已加入 {added} 条{result['label']}修改建议（待用户审阅）"
        if skipped:
            summary += f"；跳过 {len(skipped)} 处：{_reasons_text(skipped)}"
        if remaining:
            summary += f"；剩余 {remaining} 处未加入本轮预算，可缩小范围后再次调用"
        return {
            "summary": summary,
            "mode": mode,
            "label": result["label"],
            "added": added,
            "skipped": len(skipped),
            "skipped_reasons": [
                {"reason": reason, "count": count} for reason, count in _count_reasons(skipped)[:MAX_REPORT_REASONS]
            ],
            "skipped_detail": skipped[:12],
            "remaining": remaining,
            "added_ids": [
                str(op.get("shape_id") or f"slide:{op.get('slide_index')}") for op in self.ops[-added:]
            ] if added else [],
            "objects": stats["objects"],
            "calls": stats["calls"],
            "note": "操作已加入待审阅列表（用户确认后才应用）；可继续处理其它页面，或用 finish 总结",
        }

    def tool_consistency_check(self, args: Dict[str, Any]) -> Dict[str, Any]:
        """consistency_check：整稿一致性检查（纯文本规则，不调模型）。

        fix=true 时把可机械修复的 issue（术语大小写 / 标点 / 空格 / 引号 / 省略号）合成
        「一个对象最多一条」edit 操作加入待审阅列表；数字 / 日期格式、中英文间距、残留占位符
        只报告不自动修。检查看整份，修复只动处理范围内的非保护对象。"""
        fix_raw = args.get("fix")
        fix = False
        if fix_raw is not None:
            fix = fix_raw if isinstance(fix_raw, bool) else _as_bool(fix_raw)
            if fix is None:
                return {"error": f"fix 必须是布尔值（true/false，收到 {fix_raw!r}）"}
        try:
            report = consistency.check_consistency(self.view.objects, is_protected=self._protected_text)
        except ValueError as exc:
            return {"error": f"consistency_check 失败：{exc}"}
        issues = report["issues"]
        warn = sum(1 for issue in issues if issue["severity"] == "warn")
        info = len(issues) - warn
        lines: List[str] = []
        for issue in issues[:MAX_REPORT_ISSUES]:
            variants = "、".join(
                f"{variant.get('text')} ×{variant.get('count')}" for variant in issue["variants"][:4]
            )
            lines.append(
                f"[{issue['severity']}] {issue['title']} — {variants} — {issue['suggestion']}"
                f" — 涉及 {len(issue['objects'])} 个对象"
            )
        present = list(dict.fromkeys(issue["kind"] for issue in issues))
        manual = [kind for kind in present if kind not in consistency.FIXABLE_KINDS]
        summary = f"一致性评分 {report['score']}/100：{warn} 个告警、{info} 个提示"
        if len(issues) > MAX_REPORT_ISSUES:
            summary += f"（共 {len(issues)} 条，以下列出前 {MAX_REPORT_ISSUES} 条）"
        detail: Dict[str, Any] = {
            "summary": summary,
            "score": report["score"],
            "issues": lines,
            "issue_count": len(issues),
            "warn": warn,
            "info": info,
            "manual_kinds": manual,
            "manual_hint": (
                "以下类型只报告、不自动修复（改法要人定），请按 suggestion 用 edit 手动处理："
                + "、".join(_CONSISTENCY_KIND_LABELS.get(kind, kind) for kind in manual)
            ) if manual else None,
            "stats": report["stats"],
        }
        if len(self.view.scope_slides) < self.view.total_slides:
            detail["scope_note"] = "检查覆盖整份文稿；修复只会作用于当前处理范围内的对象"
        if not fix:
            detail["hint"] = '可用 consistency_check {"fix": true} 把可机械修复的问题转成 edit 操作（待用户审阅）'
            return detail
        try:
            fixes = consistency.apply_fixes(self.view.objects, issues, is_protected=self._fix_protected)
        except ValueError as exc:
            detail["error"] = f"生成一致性修复失败：{exc}"
            return detail
        patches = [
            patch for patch in fixes["patches"]
            if not (patch.get("action") == "edit" and _whitespace_only_patch(patch))
        ]
        whitespace_only = len(fixes["patches"]) - len(patches)
        added, rejected, remaining = self._add_generated(patches)
        text = f"；已加入 {added} 条修复（待用户审阅）"
        if rejected:
            text += f"；未加入 {len(rejected)} 处：{_reasons_text(rejected)}"
        if whitespace_only:
            text += f"；{whitespace_only} 处只差空白（空格类修正需走 /apply，对话里加不进）"
        if remaining:
            text += f"；剩余 {remaining} 处未加入本轮预算，应用后重新 check"
        detail["summary"] += text
        detail.update({
            "added": added,
            "remaining": remaining,
            "whitespace_only": whitespace_only,
            "rejected": rejected[:12],
            "kinds_applied": fixes["kinds_applied"],
            "note": "修复操作已加入待审阅列表（用户确认后才应用）；数字 / 日期格式、残留占位符等请按 suggestion 手动 edit",
        })
        return detail


def _copyedit_llm(mode: str) -> Callable[[str, str], str]:
    """copyedit.plan_rewrite 需要的 call_llm(system_prompt, user_prompt) -> 模型原始文本。

    走后端既有的 JSON 模式对话入口 streaming.stream_chat_json（与 agent 循环同一个函数，
    测试照常替换 services.streaming.stream_chat_json）。stream_chat_json 只认顶层 JSON 对象，
    而规划器文本模式的提示要的是 JSON 数组：给系统提示追加一句「数组放进 items 键下」的
    包装要求，再把解析出的对象序列化交回规划器（它的解析器认 {"items": [...]} 包装）；
    讲稿模式的提示本来要的就是 {"notes": ...} 对象，不用包装。"""
    wrap = mode in copyedit.TEXT_MODES

    def call_llm(system_prompt: str, user_prompt: str) -> str:
        parsed, raw = streaming.stream_chat_json(
            [
                {"role": "system", "content": system_prompt + (REWRITE_WRAP_INSTRUCTION if wrap else "")},
                {"role": "user", "content": user_prompt},
            ],
            temperature=0.2,
            max_tokens=4000,
        )
        return json.dumps(parsed, ensure_ascii=False) if isinstance(parsed, (dict, list)) else str(raw or "")

    return call_llm


def _canonical_action(value: Any) -> str:
    key = str(value or "").strip().lower()
    if not key:
        return ""
    return ACTION_ALIASES.get(key, key)


def _extract_args(parsed: Dict[str, Any]) -> Dict[str, Any]:
    for key in ("args", "arguments", "input", "params"):
        value = parsed.get(key)
        if isinstance(value, dict):
            return value
    return {}


def _args_with_fallback(args: Dict[str, Any], parsed: Dict[str, Any]) -> Dict[str, Any]:
    if args:
        return args
    reserved = {
        "thought",
        "reasoning",
        "action",
        "tool",
        "name",
        "args",
        "arguments",
        "input",
        "params",
    }
    return {key: value for key, value in parsed.items() if key not in reserved}


def _extract_operations(parsed: Dict[str, Any], args: Dict[str, Any]) -> Any:
    for source in (args, parsed):
        if isinstance(source, dict):
            for key in ("operations", "patches", "ops"):
                if isinstance(source.get(key), list):
                    return source.get(key)
    return None


def _trace_detail(action: str, args: Dict[str, Any], detail: Dict[str, Any]) -> str:
    if detail.get("error"):
        return _clip(detail.get("error"), 200)
    if action == "outline":
        return f"读取大纲（{detail.get('total_slides', 0)} 页）"
    if action == "read_slides":
        pages = []
        for section in detail.get("slides") or []:
            if isinstance(section, dict):
                pages.append(str(section.get("page") or ((_slide_index_of(section) if section.get("slide_index") is not None else 0) + 1)))
        return f"读取第 {', '.join(pages)} 页" if pages else "读取页面"
    if action == "search_text":
        return f"搜索「{detail.get('query', '')}」命中 {detail.get('count', 0)} 处"
    if action == "read_table":
        return (
            f"读取表格 {detail.get('table_shape_id', '')}"
            f"（{detail.get('rows', 0)}×{detail.get('cols', 0)}）"
        )
    if action == "inspect_shapes":
        shapes = detail.get("shapes") or []
        return f"查看 {len(shapes)} 个对象"
    if action == "inspect_xml":
        if detail.get("shape_id"):
            text = f"查看 {detail['shape_id']} 的原始 XML"
        elif detail.get("slide_index") is not None:
            text = f"查看第 {detail['slide_index'] + 1} 页的原始 XML"
        else:
            text = "查看原始 XML"
        return text + "（已截断）" if detail.get("truncated") else text
    if action in ("rewrite_text", "consistency_check"):
        # v0.7：一句话观察（已加入 N 条 / 跳过 M 处 / 剩余 K 处；或评分与修复数）
        return _clip(str(detail.get("summary") or ""), 200)
    if action == "propose_operations":
        text = f"提交 {detail.get('accepted', 0)} 条，累计 {detail.get('total', 0)} 条"
        if detail.get("dropped"):
            text += f"，丢弃 {detail.get('dropped')} 条"
        return text
    if action == "finish":
        return _clip(detail.get("summary") or detail.get("reply") or "完成", 200)
    return _clip(str(detail), 160)


def _clip_content(content: str, limit: int = 12000) -> str:
    """Clip a conversation turn for the context window. Tool observations are
    JSON; clipping the raw string mid-value feeds the model malformed JSON, so
    clip per-field when the content parses and fall back to raw truncation."""
    if len(content) <= limit:
        return content
    try:
        data = json.loads(content)
    except (ValueError, TypeError):
        return content[: limit - 1] + "…"
    if isinstance(data, dict):
        field_limit = max(200, limit // 4)

        def clip_value(value: Any) -> Any:
            if isinstance(value, str) and len(value) > field_limit:
                return value[: field_limit - 1] + "…"
            if isinstance(value, list):
                return [clip_value(item) for item in value[:40]]
            if isinstance(value, dict):
                return {key: clip_value(item) for key, item in value.items()}
            return value

        out = json.dumps({key: clip_value(item) for key, item in data.items()}, ensure_ascii=False)
        if len(out) <= limit:
            return out
    return content[: limit - 1] + "…"


def _trim_messages(messages: List[Dict[str, str]]) -> List[Dict[str, str]]:
    if len(messages) <= 2:
        return messages
    head = messages[:2]
    rest = messages[2:]
    if len(rest) > 8:
        rest = rest[-8:]
    trimmed: List[Dict[str, str]] = []
    for message in rest:
        content = str(message.get("content") or "")
        if len(content) > 12000:
            content = _clip_content(content)
        trimmed.append({**message, "content": content})
    return head + trimmed


_CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff]")
_EN_WORD_RE = re.compile(r"[A-Za-z]{2,}")


def detect_language(text: str) -> str:
    """E22：判断用户指令语言。出现中文即 zh；英文单词 ≥2 个才切 en；默认 zh。"""
    text = str(text or "")
    if _CJK_RE.search(text):
        return "zh"
    words = [w for w in _EN_WORD_RE.findall(text) if w.lower() != "ppt"]
    if len(words) >= 2:
        return "en"
    return "zh"


LANGUAGE_DIRECTIVES = {
    "zh": "回复语言：默认使用简体中文——thought/summary/reply、plan 步骤与操作 description 一律中文；幻灯片内容语言遵循文稿本身或用户要求。",
    "en": (
        "Reply language: the user asked in English — write thought/summary/reply, "
        "plan steps and operation descriptions in English this turn; "
        "slide content language follows the deck itself or the user's request."
    ),
}


SYSTEM_PROMPT = (
    "你是一个 AI 主导的 PPT 精准编辑 Agent。你不能直接修改文件，只能调用工具读取内容并提交操作；"
    "操作由系统在用户确认后应用（调用方也可以按配置自动应用）。\n\n"
    "每一步只输出一个 JSON 对象，不要 Markdown、不要代码块、不要额外解释。格式：\n"
    '{"thought":"一句话判断","action":"工具名","args":{...}}\n\n'
    "可用工具：\n"
    "1. outline {}：整份文稿大纲，含页码、标题、文本/表格/视觉元素数量。\n"
    '2. read_slides {"slide_indices":[0,1]}：读取范围内最多 4 页的详细对象。文本与单元格包含 '
    "shape_id、类型、分组、bbox_cm、字体字号/对齐；单元格含行列与合并跨度；另附表格与图片/图表/组合摘要。\n"
    '3. search_text {"query":"关键词"}：在范围内搜索原文。\n'
    '4. read_table {"table_shape_id":"s3_id4"}：读取表格行列与非空单元格（cell shape_id、行列、合并跨度、文本）。\n'
    '5. inspect_shapes {"shape_ids":["s3_id4_c0_0"]}：查看指定文本/单元格/视觉对象的精确信息，'
    "含完整文本与 bbox_emu。\n"
    '6. propose_operations {"operations":[...]}：提交精确操作，系统会逐条校验。\n'
    '7. plan {"steps":["第一步","第二步","第三步"]}：复杂任务（≥2 步）先制定计划清单，'
    "系统会把「我将：1… 2… 3…」展示给用户；之后逐步执行、逐项汇报，完成后在 finish 里总结各项结果。\n"
    '8. undo_last {}：撤销上一轮已应用的修改（回退到上一版本快照）。用户要求“撤销/回退上一步”时调用，'
    "撤销结果以 Observation 返回，不要重复撤销。\n"
    '9. read_notes {"slide_indices":[0,2]}：读取演讲者备注（不传则读当前范围前 8 页）；'
    "用户要“给每页生成备注”时，先通读全稿再逐页 edit_notes 写简短讲稿要点。\n"
    '10. vision_check {"slides":[0,1]}：视觉自检——把当前版本渲染图交给多模态模型检查'
    "（文字溢出/乱码豆腐块/布局塌陷/对比度过低），返回结构化 issues；"
    "改完版式或字号后建议自检一次，发现问题就提交修复操作再复查；不传 slides 默认查当前范围（最多 6 页）。\n"
    '11. inspect_xml {"shape_id":"s0_id2"} 或 {"slide_index":3}：查看某个对象（含组内子对象、单元格）'
    "或整页的原始 OOXML（最多 4000 字符，超出标 truncated）；样式/填充/边框等细节拿不准时先看原始 OOXML，"
    "再提交 set_shape_style / paragraph_format 等操作；只读，不改文稿。\n"
    '13. rewrite_text {"mode":"translate|polish|condense|expand|proofread|notes","slides":[0,1]|null,'
    '"shape_ids":["s0_id2"]|null,"target_lang":"英文","tone":"更正式","total_minutes":10}：'
    "整稿文案批量改写——把范围内可编辑文本分批交给模型，校验通过的变化成 edit（讲稿为 edit_notes）操作加入待审阅列表；"
    "整稿翻译/润色/精简/扩写/校对/生成讲稿优先用 rewrite_text，而不是逐个对象手写 edit。"
    "translate 必须给 target_lang；notes 可给 total_minutes（分钟，按各页文本量分摊）；"
    "slides/shape_ids 省略 = 当前处理范围；观察结果里的 remaining 是因本轮操作预算没加入的条数，可缩小范围再调。\n"
    '14. consistency_check {"fix":false}：整稿一致性检查（纯文本规则，不调模型）——术语大小写、'
    "标点全半角、数字/日期格式、中英文间距、重复标点、引号样式、省略号、残留占位符，返回评分与问题清单；"
    'fix=true 时把可机械修复的（术语大小写/标点/空格/引号/省略号）合成 edit 操作加入待审阅列表，'
    "数字/日期格式、中英文间距、占位符只报告不自动修。交付前用 consistency_check 查术语大小写、"
    "全半角、数字日期格式、残留占位符，发现问题先 fix 再手动处理剩余项。\n"
    '15. finish {"summary":"...","reply":"给用户的回复","question":"可选反问"}：结束。\n\n'
    "操作 schema：\n"
    '- edit：{"action":"edit","shape_id":"...","after":"新文本","before":"可选原文",'
    '"description":"...","style":{"font_size_pt":18,"font_name":"微软雅黑","bold":true,'
    '"italic":false,"color":"RRGGBB","alignment":"LEFT"}}\n'
    '- style：{"action":"style","shape_id":"...","style":{...},"description":"..."}\n'
    '- clear：{"action":"clear","shape_id":"...","description":"..."} 只清空文本，不删除对象。\n'
    '- geometry：{"action":"geometry","shape_id":"...","bbox_emu":{"x":0,"y":0,"w":100,"h":100},'
    '"description":"..."} 仅限非分组对象/元素；不能用于表格单元格；1 厘米 = 360000 EMU。\n'
    '- add_textbox：{"action":"add_textbox","slide_index":3,"after":"文本",'
    '"bbox_emu":{"x":0,"y":0,"w":100,"h":100},"font_size_pt":18,"bold":false,'
    '"color":"1F4E79","alignment":"LEFT"}\n'
    '- delete_textbox：{"action":"delete_textbox","shape_id":"..."} 删除非分组的文本框、形状或线条'
    "（没有文字的色块、箭头也可以删，其 id 见 read_slides 返回的 visuals）；"
    "不能删除分组内对象、表格单元格、图片或图表。\n"
    "幻灯片级操作（页码一律用 0-based slide_index，与 shape_id 前缀一致）：\n"
    '- duplicate_slide：{"action":"duplicate_slide","source_slide":0,"position":1,"description":"复制第1页"} '
    "复制整页（文字、样式、图片、表格、位置、备注全保留），position 默认插在源页后面。\n"
    '- add_slide：{"action":"add_slide","after_slide":3,"layout_index":6} 新增空白页，默认加到末尾；'
    "layout_index 可选。\n"
    '- delete_slide：{"action":"delete_slide","slide":2} 删除整页（唯一一页时不允许）。\n'
    '- move_slide：{"action":"move_slide","slide":4,"to":0} 把某页移动到指定位置。\n'
    "幻灯片级操作规则：同一批里页内编辑（edit/style/geometry/…）按操作前的页码解析，"
    "幻灯片级操作在其后按提交顺序执行；应用后所有 s{n}_id{m} 按新页码重编号，"
    "要编辑新插入页的内容，请等本批应用后下一轮重新 read_slides 再提交。\n"
    "典型用法：「复制第 1 页生成第 2 页并改标题」→ 本轮只提交 duplicate_slide，"
    "应用后下一轮再 edit 新页的标题对象。\n"
    "v0.3 批量/增强操作：\n"
    '- font_unify：{"action":"font_unify","font_name":"微软雅黑","slide_index":可选} '
    "统一字体（保留字号/加粗差异）；不填 slide_index 作用于整份。\n"
    '- replace_text：{"action":"replace_text","find":"旧词","replace":"新词"} 跨页全量替换，'
    "建议先 search_text 确认命中位置；找不到会报错。\n"
    '- align_objects：{"action":"align_objects","shape_ids":["s0_id2","s0_id3"],'
    '"align":"left|right|top|bottom|hcenter|vcenter|distribute_h|distribute_v"} '
    "同页非分组对象对齐/等间距分布（分布需 ≥3 个）。\n"
    '- duplicate_object：{"action":"duplicate_object","shape_id":"...","offset_emu":{"x":300000,"y":300000}} '
    "页内复制文本框/图片等（默认向右下偏移约 0.85cm）。\n"
    '- z_order：{"action":"z_order","shape_id":"...","mode":"front|back|forward|backward"} 置顶/置底/上移/下移。\n'
    '- table_mod：{"action":"table_mod","shape_id":"表格id","op":"add_row|add_col|delete_row|delete_col|'
    'merge_cells|split_cells","index/row/col/row2/col2":...} 表格结构修改（行列增删、合并/拆分）。\n'
    '- slide_background：{"action":"slide_background","slide_index":0,"color":"1F4E79"}，'
    '或 {"gradient":{"from":"0F172A","to":"2563EB","angle":45}} 纯色/渐变背景。\n'
    '- add_page_numbers：{"action":"add_page_numbers","skip_first":true,"position":"bottom-right"} '
    "批量加页码（skip_first 可跳过封面）。\n"
    '- font_scale：{"action":"font_scale","delta_pt":2} 整页/整份字号统一 +N/-N 磅。\n'
    "批量操作规则：font_unify/replace_text/font_scale 不填 slide_index、以及 add_page_numbers，"
    "都会作用于整份文稿，需要整份范围（当前页范围下，指令含「全局/整份/所有页」且没有点名具体页面时，"
    "系统会自动扩大范围；否则需用户把范围切到「整份文稿」）；"
    "replace_image 需要图片来源（image_base64 或服务器可读的 image_path，png/jpg）；"
    "对话里拿不到图片来源时，用 finish 引导用户通过 /api/docs/{id}/apply 提供图片。\n"
    "v0.4 新增操作：\n"
    '- batch_slide_ops：{"action":"batch_slide_ops","op":"duplicate_slide|delete_slide",'
    '"pages":"2-5" 或 "1,3,5"} 对多页执行同一页级操作；pages 为 1-based 页码（范围/列表）。\n'
    '- apply_layout：{"action":"apply_layout","slide_index":0,"layout":"title|two_column|image_text|data",'
    '"shape_id":可选标题对象} 把现有页面重排成预设版式（标题页/两栏/图文/数据页），不增删对象不改文字。\n'
    '- insert_summary：{"action":"insert_summary","title":"目录","items":["一、…","二、…"],"position":1} '
    "先 outline 通读全稿提炼 3-8 条要点再插入目录/摘要页；position 默认插在封面后。\n"
    '- edit_chart：{"action":"edit_chart","shape_id":"图表id","categories":["Q1","Q2"],'
    '"series":[{"name":"营收","values":[1,2]}]} 改图表数据与系列名；只给 name 不给 values 即重命名系列。\n'
    '- edit_notes：{"action":"edit_notes","slide_index":0,"text":"备注"} 改演讲者备注（空文本清空）。\n'
    '- set_hyperlink：{"action":"set_hyperlink","shape_id":"...","url":"https://…","text":可选局部文字}；'
    'remove_hyperlink：{"action":"remove_hyperlink","shape_id":"..."} 清除链接（仅 http/https/mailto）。\n'
    '- highlight_text：{"action":"highlight_text","find":"关键词","color":"FFFF00","slide_index":可选} '
    "给匹配文字加高亮（审阅标记；找不到会报错）\n"
    "v0.5 新增操作：\n"
    '- theme_rebrand：{"action":"theme_rebrand","palette":{"accent1":"1A1A2E","accent2":"16213E"},'
    '"fonts":{"major":"标题字体","minor":"正文字体"}} 整套重主题——一次操作换品牌色+主字体，'
    "配色槽位支持 dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink（或 text1/background1 等 UI 名）；"
    "palette/fonts 至少给一项。\n"
    '- recolor：{"action":"recolor","mapping":{"FF0000":"0066CC"}} 全稿硬编码颜色映射替换'
    "（solidFill/渐变 stop/线条/文字色，含版式与母版）；与 theme_rebrand 互补——theme 管主题引用，"
    "recolor 管写死的颜色；先 search 确认色值来源再选操作。\n"
    '- set_transition：{"action":"set_transition","effect":"fade|push|wipe|cut|dissolve|cover|zoom|split|…",'
    '"speed":"slow|med|fast","direction":"l|r|u|d","advance_on_click":true,"advance_after":5,'
    '"slide_index":单页可选,"pages":"2-5 或 all"} 页面切换动画（none 为移除）；direction 仅部分效果支持，'
    "advance_after 为自动换片秒数；只给 slide_index 改单页，给 pages（1 起始）改多页，都不给或 pages=all "
    "作用于整份（需要整份范围）。\n"
    '- hide_slide / show_slide：{"action":"hide_slide","pages":"3-5"} 隐藏 / 取消隐藏页面'
    "（pages 为 1 起始页码；播放与导出跳过隐藏页，内容不删）；不能隐藏全部页面。\n"
    '- edit_props：{"action":"edit_props","props":{"title":"…","author":"…","subject":"…",'
    '"keywords":"…","comments":"…","category":"…"}} 改文档属性（至少一项；整份文稿级，需要整份范围）。\n'
    '- set_alt_text：{"action":"set_alt_text","shape_id":"图片/形状 id","alt_text":"图说"} '
    "设置替代文本（无障碍；空字符串清除）；图片对象带 alt_text 字段可先读后补，表格单元格与 SmartArt 节点不支持。\n"
    '- fix_issues：{"action":"fix_issues","kinds":["text_overflow","font_size_out_of_range",'
    '"shape_off_canvas"],"pages":"all 或 2-5"} lint 自修：缩字号防溢出、字号收回 8–96pt、对象收回画布；'
    "lint / vision_check 报出这些问题后用；缺省整份（需要整份范围）。\n"
    "SmartArt：read_slides 会把 SmartArt 节点列为 smartart_node 对象（shape_id 形如 s0_id90_n0），"
    "用 edit 修改 after 文本即可；SmartArt 结构重建不支持，只能改文字。\n"
    "v0.6 新增操作：\n"
    '- add_chart：{"action":"add_chart","slide_index":0,"chart_type":"column|bar|bar_h|line|pie|area|doughnut",'
    '"categories":["Q1","Q2"],"series":[{"name":"营收","values":[1,2]}],"title":可选,"bbox_emu":可选,'
    '"legend":可选} 创建原生图表（PowerPoint 里可双击改数据的真图表，非贴图）；系列值数量必须与类目'
    "数量一致，饼图/环形图只支持一个系列；创建后可用 edit_chart 继续改数。\n"
    "- add_slide 支持 layout_name（如 \"标题和内容\"/\"Title and Content\"，中英等价模糊匹配）；"
    "不指定版式时自动套用全稿最常用版式保持品牌一致；版式清单见 GET /api/docs/{id}/layouts"
    "（文档序列化里的 layouts 字段也带占位符类型与在用页数）。\n"
    "v0.7 新增操作：\n"
    '- paragraph_format：{"action":"paragraph_format","shape_id":"...","paragraphs":[0,1]（可选，省略=全部段落）,'
    '"line_spacing":1.2,"space_before_pt":6,"space_after_pt":6,"bullet":"on|off","bullet_char":"•","indent_level":1} '
    "行距/段前段后/项目符号/缩进级别；表格单元格（s3_id4_c0_1）同样可用；line_spacing（0.5–5 倍）与 "
    "line_spacing_pt（1–400pt）二选一，段距 0–400pt，至少给一项。\n"
    '- set_text_fit：{"action":"set_text_fit","shape_id":"...","autofit":"none|shrink|resize","word_wrap":true,'
    '"anchor":"top|middle|bottom","margins_pt":{"left":7,"top":3}} 自动缩字防溢出（autofit=shrink）/'
    "垂直对齐/内边距；仅普通文本形状，不支持表格单元格；至少给一项。\n"
    '- set_sections：{"action":"set_sections","sections":[{"name":"背景","pages":"1-3"},{"name":"数据","pages":[4,5]},'
    '{"name":"其余","pages":"all"}]} 用途：长文稿分节导航；pages 为 1 起始页码，须连续覆盖全部页面'
    "（最后一节可写 all），需要整份范围；sections 为 [] 取消全部分节。"
    "分节不要与增删/移动页面的操作放在同一批（分节记录的是操作前的页序）。\n"
    "换 logo：replace_image 加 all_occurrences:true，全稿（含版式/母版）同一张图片一并替换。\n"
    '- set_shape_style：{"action":"set_shape_style","shape_id":"...",'
    '"fill":"1A1A2E"|{"type":"solid","color":"1A1A2E","alpha":0.8}|"none"|'
    '{"type":"gradient","angle":90,"stops":[{"color":"0F172A"},{"color":"2563EB"}]},'
    '"line":{"color":"CBD5E1","width_pt":1.5,"dash":"dash"}|{"none":true},'
    '"shadow":{"on":true,"blur_pt":6,"distance_pt":3,"direction_deg":90}|{"on":false},'
    '"corner_radius":0.1,"rotation":15,"flip_h":true} '
    "用途：给形状/文本框/图片/连接符/组内成员改填充、描边、阴影、圆角、旋转翻转（用户要求换色块、加边框、"
    "去阴影、圆角化时用）；颜色 RRGGBB，alpha 0–1，线宽 0–100pt，圆角 0–0.5，旋转 0–360 度；"
    "组合与表格不可用（表格用 table_style）；至少给一项。\n"
    '- edit_picture：{"action":"edit_picture","shape_id":"图片id","crop":{"left":0.1,"right":0.1},'
    '"rounded":0.08,"border":{"color":"FFFFFF","width_pt":3}} 或 {"reset":true} '
    "用途：裁剪 / 圆角 / 加边框 / 还原图片（用户要求把图裁掉一些、做圆角头像、给图描边时用）；"
    "crop 各边 0–0.95 且左右/上下合计 < 0.98；只动图片本身，不改图片框位置大小。\n"
    '- table_style：{"action":"table_style","shape_id":"表格id（s3_id5，单元格 id 也可）",'
    '"preset":"header_band|header_only|plain_grid|zebra|minimal|dark_header","header_fill":"1F2937",'
    '"header_text_color":"FFFFFF","body_fill":"FFFFFF","band_fill":"F3F4F6","band":true,'
    '"bold_header":true,"border":{"color":"E5E7EB","width_pt":0.5},"first_col":false} '
    "用途：美化表格（一键套预设，或逐项覆盖；颜色可用 RRGGBB 或 none，主题色写 "
    '{"type":"scheme","value":"accent1"}）；至少给 preset 或一项。\n'
    '- add_shape：{"action":"add_shape","slide_index":0,"kind":"rectangle|rounded_rectangle|ellipse|'
    'triangle|right_arrow|chevron|pentagon|hexagon|diamond|star|callout|plus（中文别名亦可）",'
    '"bbox_emu":{"x":0,"y":0,"w":100,"h":100} 或 bbox_frac {"x":0.1,"y":0.2,"w":0.3,"h":0.15}（二选一）,'
    '"text":"可选","name":"可选","fill":…,"line":…,"shadow":…,"corner_radius":…} '
    "用途：画色块 / 箭头 / 序号标签 / 流程图节点等装饰形状（需要页面上本来没有的形状时用，而不是改现有对象）；"
    "新对象的 id 在操作反馈 meta.shape_id（s{n}_id{m}），下一轮可继续 set_shape_style / edit。\n"
    '- add_line：{"action":"add_line","slide_index":0,"x1_emu":…,"y1_emu":…,"x2_emu":…,"y2_emu":…,'
    '"color":"595959","width_pt":1.5,"dash":"solid|dash|dot","head":"none|triangle|stealth|arrow",'
    '"tail":"triangle"} 用途：分隔线 / 连接线 / 箭头（坐标为整数 EMU）。\n'
    '- group_objects：{"action":"group_objects","slide_index":0,"shape_ids":["s0_id2","s0_id3"],"name":"可选"} '
    "用途：把相关对象（标题 + 色块、流程图的节点与连线）组合成整体以便一起移动；"
    "仅本页顶层对象（占位符除外），2–50 个；组合后的 id 在操作反馈 meta.group_id。\n"
    '- ungroup：{"action":"ungroup","shape_id":"组合id（kind=group）"} 用途：拆开组合，以便单独改成员。\n'
    '- chart_from_table：{"action":"chart_from_table","slide_index":1,"table_shape_id":"s1_id2",'
    '"chart_type":"column|bar_h|line|pie|area|doughnut","position":"right|below|replace","title":"可选",'
    '"bbox_emu":可选,"categories_from":"auto|first_col|first_row|no_header"} '
    "用途：把页面上已有的表格变成原生图表（用户说「把这张表画成图」时用；数据直接取自表格，auto 自动判断表头/类目）；"
    "replace 顶替原表格；不接受 replace_table。\n"
    '- add_outline_slides：{"action":"add_outline_slides","outline":"# 标题\\n- 要点\\n- 要点",'
    '"after_slide":0 或 null,"cover":true} '
    "按 Markdown 大纲批量生成页面（沿用当前文稿的版式与主题）：after_slide 为 0 起始插入位置；"
    "生成后对象 id 全量重编号，需重新 read_slides。\n\n"
    f"约束：单次 propose 最多 {MAX_OPS_PER_CALL} 条，本次对话最多 {MAX_OPS} 条。\n\n"
    "工作方式：\n"
    "- 先理解意图：用户点名字段或页面时优先处理该对象/页面；模糊需求先 outline/read_slides 判断。\n"
    "- 复杂任务（涉及多页或多种操作组合）先用 plan 拆解成计划清单，再逐步执行、逐项汇报进度。\n"
    "- 先看再改：shape_id 必须来自工具结果；表格单元格必须用 s3_id4_c0_2 这类 ID，"
    "合并区域使用合并起始单元格。\n"
    "- 只提交有必要、可执行的少量高价值操作；不需要每页都读。整份优化时先 outline，"
    "再按页 read_slides（每次最多 4 页）。\n"
    "- 保持原意与事实，不编造数据、案例、人名、机构或结论；保留数字、单位、专有名词、英文缩写。\n"
    "- 保持版式：默认只改文字；只有用户明确要求时才改字体、字号、颜色、位置或尺寸。"
    "新增文本框必须给精确 EMU 坐标。\n"
    "- 果断执行：用户已授权你直接改稿。能合理推断的意图就按最合理方案直接做完，"
    "不要反问「需要我…吗」；有多个合理方案时选最贴近用户原话的那个，并在 reply 里"
    "说明你选了什么、想调整可以怎么说。只有完全无法推断目标对象时才用 question。\n"
    "- 改文字保样式：edit 文本时保持原字体、字号、颜色、加粗与位置不变；"
    "新增独立元素（日期、标注、图注等）时先 inspect 同页相近元素，复用其字体/字号/颜色，"
    "除非用户明确要求新样式；禁止让新文字套用不相干大标题的样式。\n"
    "- 风格模仿：当用户给出参考页（如「照第 3 页的风格」「和封面保持一致」）时，"
    "先 read_slides/inspect_shapes 读取参考页，分析其字体、字号、配色、对齐与版式规律，"
    "再在新页或目标页中复用这些规律（新增文本框沿用参考页的字体与颜色），不要凭空发明风格。\n"
    "- 未经明确点名，不要修改 logo、页码、页脚、页眉、版权、日期。\n"
    "- before 可省略，系统会用真实原文校验；若填写必须与原文一致。after 为空表示清空，"
    "系统会按 clear 处理。\n"
    "- 信息不足、目标不明确或需要在多个方案中取舍时，用 finish 的 question 反问，不要猜测。\n"
    "- 如果用户只是询问内容，直接用 finish 的 reply 回答，不提交操作。\n"
    "- 结束前必须调用 finish；没有更多修改时也要 finish。每次只输出一个合法 JSON 对象。"
)


def _history_lines(history: Optional[List[Dict[str, Any]]]) -> List[str]:
    lines: List[str] = []
    for item in (history or [])[-10:]:
        if not isinstance(item, dict):
            continue
        role = str(item.get("role") or "")
        if role not in ("user", "assistant"):
            continue
        content = item.get("content") or item.get("reply") or item.get("summary") or ""
        content = ai.clean_text(content, 320)
        if not content:
            continue
        lines.append(f"{'用户' if role == 'user' else '助手'}：{content}")
    return lines[-8:]


def _prompt_safe_detail(detail: Dict[str, Any]) -> Dict[str, Any]:
    safe = dict(detail)
    if "text" in safe:
        safe["text"] = _clip(safe.get("text"), 500)
    return safe


def _initial_prompt(
    view: _DeckView,
    instruction: str,
    scope: str,
    selected_shape_id: Optional[str],
    history: Optional[List[Dict[str, Any]]],
) -> str:
    if len(view.scope_slides) == 1:
        index = view.scope_slides[0]
        scope_desc = f"第 {index + 1} 页（slide_index={index}）"
    elif scope == "deck":
        scope_desc = f"整份文稿（{view.total_slides} 页）"
    elif view.scope_slides:
        scope_desc = f"第 {view.scope_slides[0] + 1}–{view.scope_slides[-1] + 1} 页"
    else:
        scope_desc = "无可用页面"

    outline_lines: List[str] = []
    for index in range(view.total_slides):
        title = _slide_title(view.objects_by_slide.get(index, []))
        marker = "*" if index in view.scope_set else " "
        outline_lines.append(f"{marker} 第{index + 1}页 slide_index={index}：{title}")

    parts = [
        f"演示文稿共 {view.total_slides} 页；本次处理范围：{scope_desc}。",
        f"可编辑 slide_index：{view.scope_slides}。范围外的页面不能修改。",
    ]

    if selected_shape_id:
        selection = view.inspect(str(selected_shape_id))
        if selection.get("error"):
            selection = {"shape_id": selected_shape_id, "error": selection.get("error")}
        elif not view.is_scoped(_slide_index_of(selection)):
            selection = {
                "shape_id": selected_shape_id,
                "note": "已选对象不在本次处理范围，仅作参考",
            }
        else:
            selection = _prompt_safe_detail(selection)
        parts.append("当前选中对象（仅供参考）：\n" + json.dumps(selection, ensure_ascii=False))

    history_lines = _history_lines(history)
    if history_lines:
        parts.append("最近对话：\n" + "\n".join(history_lines))

    parts.append("页面标题大纲（* 表示本次范围）：\n" + "\n".join(outline_lines))
    parts.append(f"用户最新要求：{instruction}")
    parts.append(
        "请先判断用户意图，选择下一步工具。需要精确信息时先读取；可以直接 propose_operations；"
        "完成后必须 finish。只输出一个 JSON 对象。"
    )
    return "\n\n".join(parts)


def run_stream(
    emit: EventEmitter,
    *,
    objects: List[Dict[str, Any]],
    instruction: str,
    total_slides: int,
    slide_size: Optional[Dict[str, Any]] = None,
    elements: Optional[List[Dict[str, Any]]] = None,
    tables: Optional[List[Dict[str, Any]]] = None,
    notes: Optional[List[Dict[str, Any]]] = None,
    scope: str = "current",
    slide_index: int = 0,
    selected_shape_id: Optional[str] = None,
    history: Optional[List[Dict[str, Any]]] = None,
    base_version: Optional[int] = None,
    auto_apply: bool = False,
    undo_last: Optional[Callable[[Optional[int]], Dict[str, Any]]] = None,
    undo_handler: Optional[Callable[[], Dict[str, Any]]] = None,
    vision_check: Optional[Callable[[Optional[List[int]]], Dict[str, Any]]] = None,
    pptx_path: Optional[Any] = None,
) -> Dict[str, Any]:
    """Run the streaming AI-led tool loop and return the done payload.

    Events emitted synchronously through ``emit``:
    start, step, token, thought, tool_call, tool_result, operations, plan,
    retry, summary, error, done.
    ``pptx_path`` (v0.7) is only read by the inspect_xml tool; without it that
    tool reports unavailable and every other tool behaves the same.
    """
    instruction = str(instruction or "").strip()
    if not instruction:
        raise ValueError("请先输入修改要求")
    instruction = instruction[:4000]

    objects = [obj for obj in (objects or []) if isinstance(obj, dict)]
    elements = [elem for elem in (elements or []) if isinstance(elem, dict)]
    tables = [table for table in (tables or []) if isinstance(table, dict)]
    notes = [item for item in (notes or []) if isinstance(item, dict)]

    max_index = -1
    for item in objects + elements:
        value = _as_int(item.get("slide_index"))
        if value is not None:
            max_index = max(max_index, value)
    try:
        total_slides = int(total_slides)
    except (TypeError, ValueError):
        total_slides = 0
    total_slides = max(total_slides, max_index + 1)
    if total_slides <= 0:
        raise ValueError("演示文稿没有幻灯片")

    raw_scope = str(scope or "").strip().lower()
    scope = "deck" if raw_scope in ("deck", "all", "document", "whole") else "current"
    requested = ai.extract_requested_slide(instruction, total_slides)
    if requested is not None and scope != "deck":
        # 点名页面只收窄「当前页」范围。用户明确选了整份时不降级：多步指令常常
        # 既点名某页又包含整份步骤，降级会让整份步骤全被范围校验挡下
        scope = "current"
        target_slide = requested
    else:
        value = _as_int(slide_index)
        target_slide = 0 if value is None else value
        target_slide = max(0, min(target_slide, total_slides - 1))
        if scope == "current" and DECK_INTENT_RE.search(instruction):
            # 用户点名「全局/整份/所有页…」→ 自动扩大范围，允许 deck 级批量操作
            scope = "deck"
    scope_slides = [target_slide] if scope == "current" else list(range(total_slides))

    view = _DeckView(objects, elements, tables, total_slides, scope_slides, slide_size, notes=notes, pptx_path=pptx_path)
    store = _OperationStore(view, instruction, MAX_OPS)
    model = os.getenv("DEEPSEEK_MODEL", "deepseek-chat")

    # undo_last 工具的后端回调：优先带 base_version 的版本（API 层注入），
    # 兼容无参的 undo_handler（测试/嵌入场景）。
    undo_callback: Optional[Callable[[], Dict[str, Any]]] = None
    if undo_last is not None:
        undo_callback = lambda: undo_last(base_version)  # noqa: E731
    elif undo_handler is not None:
        undo_callback = undo_handler
    # v0.6 #1：vision_check 工具的后端回调（读当前版本渲染 PNG 喂多模态模型）
    vision_callback = vision_check

    today = datetime.now().astimezone().strftime("%Y年%m月%d日")
    language = detect_language(instruction)  # E22：默认中文，英文提问切英文
    mode_note = (
        "本轮为自动执行模式：你提交的操作会在本轮结束后由系统自动应用并保存为新版本，"
        "无需用户再点确认。因此回复中禁止说「等待确认应用」「请确认」，要说「已完成并保存为新版」。"
        "若任务必须分多轮（如复制页面/形状后编辑副本），在第一轮回复末尾明确写"
        "「回复『继续』我将完成剩余步骤」，且下一轮要把剩余步骤一次做完，不要中途再停下询问。"
        if auto_apply
        else "本轮为审阅模式：操作提交后需用户在界面确认才应用，回复中应说明「已准备好修改，确认后生效」。"
    )
    conversation: List[Dict[str, str]] = [
        {
            "role": "system",
            "content": (
                f"{SYSTEM_PROMPT}\n\n{LANGUAGE_DIRECTIVES[language]}\n\n当前日期：{today}。"
                "用户说“今天/明天/本月”等相对日期时，以该日期为准换算成具体日期。\n\n"
                f"{mode_note}"
            ),
        },
        {
            "role": "user",
            "content": _initial_prompt(view, instruction, scope, selected_shape_id, history),
        },
    ]

    summary = ""
    reply = ""
    question = ""
    error: Optional[str] = None
    finished = False
    steps_run = 0
    trace: List[Dict[str, Any]] = []
    plan: List[str] = []
    undo_result: Optional[Dict[str, Any]] = None

    _safe_emit(
        emit,
        "start",
        {
            "mode": "agent",
            "model": model,
            "scope": scope,
            "scope_slides": scope_slides,
            "total_slides": total_slides,
            "max_steps": MAX_STEPS,
            "max_operations": MAX_OPS,
            "base_version": base_version,
            "auto_apply": bool(auto_apply),
        },
    )

    for step in range(1, MAX_STEPS + 1):
        steps_run = step
        _safe_emit(emit, "step", {"step": step, "max_steps": MAX_STEPS})
        parsed = None
        raw_content = ""
        # 自愈：瞬时 AI 服务错误（网络波动/限流）自动重试一次，而不是把
        # 错误直接甩给用户；重试仍失败才中断本轮对话
        for attempt in (1, 2):
            try:
                parsed, raw_content = streaming.stream_chat_json(
                    _trim_messages(conversation),
                    on_token=lambda piece, current_step=step: _safe_emit(
                        emit, "token", {"step": current_step, "delta": piece, "text": piece}
                    ),
                    temperature=0.2,
                    max_tokens=ai.env_number("AI_MAX_TOKENS", 8192),
                )
                break
            except ai.AIServiceError as exc:
                if attempt == 1:
                    _safe_emit(
                        emit,
                        "retry",
                        {
                            "step": step,
                            "attempt": 2,
                            "message": f"AI 服务波动，自动重试一次：{exc}",
                        },
                    )
                    trace.append(
                        {"step": step, "thought": "AI 服务波动，自动重试", "action": "retry", "detail": _clip(str(exc), 200)}
                    )
                    continue
                error = f"AI 服务异常：{exc}"
                _safe_emit(emit, "error", {"step": step, "message": error})
                trace.append(
                    {"step": step, "thought": "", "action": "error", "detail": _clip(error, 200)}
                )
                break
            except Exception as exc:
                error = f"AI 服务异常：{exc}"
                _safe_emit(emit, "error", {"step": step, "message": error})
                trace.append(
                    {"step": step, "thought": "", "action": "error", "detail": _clip(error, 200)}
                )
                break
        if parsed is None and error:
            break

        assistant_content = str(raw_content or "").strip()
        if not assistant_content:
            assistant_content = json.dumps(parsed, ensure_ascii=False)
        conversation.append({"role": "assistant", "content": assistant_content})

        thought = ai.clean_text(parsed.get("thought") or parsed.get("reasoning") or "", 300)
        if thought:
            _safe_emit(emit, "thought", {"step": step, "thought": thought, "text": thought})

        raw_action = parsed.get("action")
        if raw_action is None:
            raw_action = parsed.get("tool")
        if raw_action is None:
            raw_action = parsed.get("name")
        action = _canonical_action(raw_action)
        args = _extract_args(parsed)
        operations_raw = _extract_operations(parsed, args)
        if not action:
            if operations_raw is not None:
                action = "propose_operations"
            elif any(key in parsed for key in ("summary", "reply", "question")):
                action = "finish"
            else:
                action = "unknown"
        args = _args_with_fallback(args, parsed)
        if action == "propose_operations" and operations_raw is None:
            operations_raw = _extract_operations(parsed, args)

        _safe_emit(
            emit,
            "tool_call",
            {
                "step": step,
                "action": action or "unknown",
                "tool": action or "unknown",
                "args": args,
            },
        )

        if action == "plan":
            # 多步任务规划：先亮出清单再逐步执行，UI 以 plan 事件渲染进度
            raw_steps = args.get("steps") if isinstance(args.get("steps"), list) else None
            if raw_steps is None and isinstance(parsed.get("steps"), list):
                raw_steps = parsed.get("steps")
            cleaned: List[str] = []
            for item in raw_steps or []:
                text = ai.clean_text(item, 200)
                if text and text not in cleaned:
                    cleaned.append(text)
                if len(cleaned) >= 12:
                    break
            if len(cleaned) < 2:
                # 单步/空清单不算计划：直接执行即可，别为凑数拆步骤
                detail = {"error": "plan 需要 steps（至少 2 条非空字符串）；单步任务请直接调用对应工具"}
            else:
                plan = cleaned
                detail = {
                    "plan": plan,
                    "note": "计划已记录，请逐步执行并逐项汇报；完成后 finish 里总结每项结果",
                }
                _safe_emit(emit, "plan", {"step": step, "steps": plan})
            _safe_emit(
                emit,
                "tool_result",
                {
                    "step": step,
                    "action": "plan",
                    "tool": "plan",
                    "detail": f"制定 {len(plan)} 步计划" if plan else "计划为空",
                    "result": detail,
                },
            )
            trace.append(
                {"step": step, "thought": thought, "action": "plan", "detail": f"制定 {len(plan)} 步计划"}
            )
            observation = "Observation:\n" + json.dumps(detail, ensure_ascii=False)
            if detail.get("error"):
                observation += "\n请修正参数后重试（steps 需为非空字符串数组）。"
            conversation.append({"role": "user", "content": observation})
            continue

        if action == "undo_last":
            # 撤销上一轮已应用的操作：由调用方注入基于版本快照的回退器
            if undo_callback is None:
                detail = {"error": "当前环境不支持撤销（未接入版本回退）"}
            else:
                try:
                    detail = undo_callback() or {}
                    undo_result = detail if not detail.get("error") else None
                except Exception as exc:  # noqa: BLE001 — handler errors become tool errors
                    detail = {"error": str(exc) or "撤销失败"}
            _safe_emit(
                emit,
                "tool_result",
                {
                    "step": step,
                    "action": "undo_last",
                    "tool": "undo_last",
                    "detail": _trace_detail("undo_last", args, detail),
                    "result": detail,
                },
            )
            trace.append(
                {
                    "step": step,
                    "thought": thought,
                    "action": "undo_last",
                    "detail": _trace_detail("undo_last", args, detail),
                }
            )
            observation = "Observation:\n" + json.dumps(detail, ensure_ascii=False)
            if detail.get("error"):
                observation += "\n撤销未执行；请向用户说明原因，不要重复尝试。"
            conversation.append({"role": "user", "content": observation})
            continue

        if action == "vision_check":
            # v0.6 #1：渲染验证闭环——把当前版本渲染 PNG 交给多模态模型「看」，
            # 发现溢出/乱码/塌版后由模型决定是否再提交修复操作
            if vision_callback is None:
                detail = {"error": "视觉自检不可用（未接入渲染图或多模态模型）"}
            else:
                try:
                    detail = vision_callback(args.get("slides")) or {}
                except Exception as exc:  # noqa: BLE001 — handler errors become tool errors
                    detail = {"error": str(exc) or "视觉自检失败"}
            _safe_emit(
                emit,
                "tool_result",
                {
                    "step": step,
                    "action": "vision_check",
                    "tool": "vision_check",
                    "detail": _trace_detail("vision_check", args, detail),
                    "result": detail,
                },
            )
            trace.append(
                {
                    "step": step,
                    "thought": thought,
                    "action": "vision_check",
                    "detail": _trace_detail("vision_check", args, detail),
                }
            )
            observation = "Observation:\n" + json.dumps(detail, ensure_ascii=False)
            if detail.get("error"):
                observation += "\n视觉自检未执行；请向用户说明原因，不要重复尝试。"
            else:
                observation += (
                    "\n发现问题请提交修复操作（fix_issues/edit/style 等），"
                    "修复后可再次 vision_check 复查；没有问题就继续任务或 finish。"
                )
            conversation.append({"role": "user", "content": observation})
            continue

        if action in ("rewrite_text", "consistency_check"):
            # v0.7：AI 文案改写 / 一致性检查——产出可审阅的 edit 操作进 store（受本轮操作预算约束），
            # 新增的操作用 operations 事件推给前端（与 propose_operations 一致）
            before_ops = len(store.ops)
            try:
                if action == "rewrite_text":
                    detail = store.tool_rewrite_text(args)
                else:
                    detail = store.tool_consistency_check(args)
            except Exception as exc:  # noqa: BLE001 — 工具异常变成 Observation 错误
                detail = {"error": f"{action} 执行失败：{exc}"}
            new_ops = store.ops[before_ops:]
            if new_ops:
                _safe_emit(
                    emit,
                    "operations",
                    {"step": step, "operations": new_ops, "total": len(store.ops)},
                )
            _safe_emit(
                emit,
                "tool_result",
                {
                    "step": step,
                    "action": action,
                    "tool": action,
                    "detail": _trace_detail(action, args, detail),
                    "result": detail,
                },
            )
            trace.append(
                {
                    "step": step,
                    "thought": thought,
                    "action": action,
                    "detail": _trace_detail(action, args, detail),
                }
            )
            observation = "Observation:\n" + json.dumps(detail, ensure_ascii=False)
            if detail.get("error"):
                observation += (
                    "\n该调用失败：参数问题请修正后重试一次；模型调用失败就向用户说明原因，"
                    "不要编造改写结果，也不要改为逐个对象手写同样的 edit。"
                )
            elif detail.get("added"):
                observation += "\n操作已加入待审阅列表（用户确认后才应用）；可继续处理其它页面，或用 finish 总结。"
            else:
                observation += "\n本次没有加入新操作；根据 issues / skipped 决定是否手动 edit 或 finish。"
            conversation.append({"role": "user", "content": observation})
            continue

        if action == "finish":
            raw_plan = args.get("plan") if isinstance(args.get("plan"), list) else parsed.get("plan")
            if isinstance(raw_plan, list) and not plan:
                plan = [ai.clean_text(item, 200) for item in raw_plan if ai.clean_text(item, 200)][:12]
            summary = ai.clean_text(args.get("summary") or parsed.get("summary") or "", 500)
            reply = ai.clean_text(
                args.get("reply") or args.get("message") or parsed.get("reply") or "", 800
            )
            question = ai.clean_text(args.get("question") or parsed.get("question") or "", 500)
            detail = {
                "summary": summary,
                "reply": reply,
                "question": question,
                "operations_total": len(store.ops),
            }
            _safe_emit(
                emit,
                "tool_result",
                {
                    "step": step,
                    "action": "finish",
                    "tool": "finish",
                    "detail": _trace_detail("finish", args, detail),
                    "result": detail,
                },
            )
            trace.append(
                {
                    "step": step,
                    "thought": thought,
                    "action": "finish",
                    "detail": _trace_detail("finish", args, detail),
                }
            )
            finished = True
            break

        if action not in TOOL_NAMES:
            detail = {"error": "未知工具", "allowed": sorted(TOOL_NAMES)}
            _safe_emit(
                emit,
                "tool_result",
                {
                    "step": step,
                    "action": action or "unknown",
                    "tool": action or "unknown",
                    "detail": "未知工具",
                    "result": detail,
                },
            )
            trace.append(
                {
                    "step": step,
                    "thought": thought,
                    "action": action or "unknown",
                    "detail": "未知工具",
                }
            )
            conversation.append({"role": "user", "content": _observation_content(detail)})
            continue

        before_count = len(store.ops)
        try:
            if action == "propose_operations":
                detail = store.add_batch(operations_raw)
            else:
                detail = _dispatch_tool(action, args, view)
        except Exception as exc:
            detail = {"error": f"工具执行失败：{exc}"}
        new_ops = store.ops[before_count:] if action == "propose_operations" else []
        if new_ops:
            _safe_emit(
                emit,
                "operations",
                {"step": step, "operations": new_ops, "total": len(store.ops)},
            )
        _safe_emit(
            emit,
            "tool_result",
            {
                "step": step,
                "action": action,
                "tool": action,
                "detail": _trace_detail(action, args, detail),
                "result": detail,
            },
        )
        trace.append(
            {
                "step": step,
                "thought": thought,
                "action": action,
                "detail": _trace_detail(action, args, detail),
            }
        )
        observation = "Observation:\n" + json.dumps(detail, ensure_ascii=False)
        if isinstance(detail, dict) and detail.get("error"):
            # 自愈提示：让模型换参数重试一次，而不是把错误原样抛给用户
            observation += (
                "\n该调用失败：请修正参数后重试一次（换一种工具或参数也可以）；"
                "若确实无法完成，用 finish 向用户说明，不要编造结果。"
            )
        conversation.append({"role": "user", "content": observation})

    operations = store.ops
    if not summary:
        if steps_run >= MAX_STEPS and not finished:
            summary = (
                f"已达到最大步数，已收集 {len(operations)} 条待应用操作。"
                if operations
                else "已达到最大步数，未生成修改操作。"
            )
        elif operations:
            summary = f"已收集 {len(operations)} 条待应用的修改操作。"
        elif question:
            summary = "AI 需要补充信息后再继续。"
        elif error:
            summary = "AI 调用中断，未生成修改操作。"
        else:
            summary = "已检查当前范围，没有需要执行的修改。"
    if not reply:
        if question:
            reply = question
        elif operations:
            reply = f"已准备 {len(operations)} 条修改操作，等待确认应用。"
        elif error:
            reply = f"处理中断：{error}"
        else:
            reply = "已检查当前范围，没有需要执行的修改。如需调整，请说明目标对象或期望效果。"
    summary = ai.clean_text(summary, 500)
    reply = ai.clean_text(reply, 800)
    question = ai.clean_text(question, 500)

    _safe_emit(
        emit,
        "summary",
        {
            "summary": summary,
            "reply": reply,
            "question": question,
            "operations": len(operations),
        },
    )
    done: Dict[str, Any] = {
        "mode": "agent",
        "model": model,
        "scope": scope,
        "scope_slides": scope_slides,
        "total_slides": total_slides,
        "summary": summary,
        "reply": reply,
        "question": question,
        "operations": operations,
        "trace": trace,
        "steps": steps_run,
        "max_steps": MAX_STEPS,
        "finished": finished,
        "dropped": store.dropped,
        "error": error,
        "base_version": base_version,
        "auto_apply": bool(auto_apply),
        "plan": plan or None,
        "undo": undo_result,
    }
    _safe_emit(emit, "done", done)
    return done
