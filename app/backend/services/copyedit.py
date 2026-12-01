"""v0.7：文案批量改写规划器 —— 翻译 / 润色 / 精简 / 扩写 / 校对 / 讲稿。

整稿级的文字工作（把 40 页全翻成英文、把啰嗦的正文压掉一半、逐页写讲稿）靠 AI
一条条提 edit 操作既慢又容易漏；而让 AI 直接改文件又违背「AI 只提可审阅操作」的
产品原则。本模块走中间路线：把可编辑文本对象分批交给模型，拿回候选文本后逐条做
确定性校验，通过的才变成 edit / edit_notes 操作草稿——用户照常在操作卡片里审阅、
勾选、apply。

安全契约：
- 纯函数：输入是 parse.py 的对象列表，模型调用是注入的 callable（测试用假实现），
  不联网、不起子进程、不写文件；
- 文本模式硬校验：id 在请求范围内、段落数（换行符数量）不变、数字 / URL / 邮箱 /
  {占位符} 原样保留、校对模式改动幅度 ≤ 原文 30%；不达标进 skipped 并给中文原因；
- 产出的 patch 与 agent._OperationStore 的 edit / edit_notes 校验、edits._apply_one
  的应用逻辑完全兼容（字段名、slide_index、before/after 语义都对齐）。
"""
from __future__ import annotations

import json
import math
import re
import unicodedata
from collections import Counter
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple

LLMCallable = Callable[[str, str], str]
ProtectPredicate = Callable[[Dict[str, Any]], bool]

MODES = ("translate", "polish", "condense", "expand", "proofread", "notes")
TEXT_MODES = ("translate", "polish", "condense", "expand", "proofread")
MODE_LABELS: Dict[str, str] = {
    "translate": "翻译",
    "polish": "润色",
    "condense": "精简",
    "expand": "扩写",
    "proofread": "校对",
    "notes": "讲稿",
}

# parse.py 产出里 edit 操作能改的三类对象（与 agent._DeckView.resolve_text_target
# 一致）：普通文本框 / 分组内文本框（kind 同为 text，grouped=True）、表格单元格
# （s3_id4_c0_1）、SmartArt 节点（s0_id42_n0）。整图文本拼接的聚合对象 kind=smartart
# 不可直接编辑，不在其列。
EDITABLE_KINDS = ("text", "table_cell", "smartart_node")
# 讲稿摘要读取的对象：含 SmartArt 聚合对象（节点文本已在其中，单独再列会重复）
DIGEST_KINDS = ("text", "table_cell", "smartart", "smartart_node")

DEFAULT_MAX_OBJECTS_PER_CALL = 12
DEFAULT_MAX_CHARS_PER_CALL = 6000
# agent._edit 的长度护栏：len(after) <= max(1200, len(before) * 4)，超了会被拒
STORE_AFTER_FLOOR = 1200
STORE_AFTER_RATIO = 4
PROOFREAD_MAX_DISTANCE_RATIO = 0.30   # 校对模式：编辑距离 ≤ 原文长度 30%
PROOFREAD_CHECK_MAX_CHARS = 4000      # 超过此长度的对象不做编辑距离检查
DIGEST_OBJECT_CHARS = 300             # 讲稿摘要：单条文本截断长度
DIGEST_TOTAL_CHARS = 4000             # 讲稿摘要：单页总长上限
NOTES_MAX_CHARS = 2000                # agent._OperationStore 对 edit_notes.text 的截断长度
CJK_CHARS_PER_MINUTE = 220            # 中文口播语速（字/分钟）
LATIN_WORDS_PER_MINUTE = 130          # 英文等拼音文字口播语速（词/分钟）
MAX_UNKNOWN_ID_SKIPS = 20             # 模型乱回 id 时最多记这么多条，免得刷屏

_MODE_TASKS: Dict[str, str] = {
    "translate": "把每条文本准确、自然地翻译成「{lang}」，符合目标语言的表达习惯与 PPT 文案风格；"
                 "品牌、产品名、专有名词保留原文或使用通行译名。",
    "polish": "润色每条文本：语句更通顺、用词更准确、去掉冗余，但不改变事实与要点，"
              "长度与原文相近（上下不超过两成）。",
    "condense": "精简每条文本：压缩到原文约 40%–60% 的长度，保留全部要点、数字与结论。",
    "expand": "扩写每条文本：可补充承接语、解释性说明，让表达更完整连贯；"
              "不得新增事实、数据、数字、案例或结论，长度不超过原文的 3 倍。",
    "proofread": "校对每条文本：只修正错别字、语法错误、明显的标点错误以及全角/半角标点不一致；"
                 "不润色、不改写句式、不增删内容，改动越少越好。",
}
_MODE_DETAILS: Dict[str, str] = {
    "translate": "译为{lang}",
    "polish": "润色语句",
    "condense": "压缩至四到六成",
    "expand": "补充承接说明",
    "proofread": "修正错别字与标点",
}
# 模型没按数组回、而是包了一层对象时，按这些键找数组
_LIST_WRAPPER_KEYS = ("items", "results", "patches", "changes", "edits", "data", "values")
# 模型回条目时 id / 新文本 的常见别名（本产品的 edit 操作就叫 shape_id / after）
_ID_KEYS = ("id", "shape_id")
_TEXT_KEYS = ("text", "after", "new_text")
_NOTES_KEYS = ("notes", "text", "script", "content", "讲稿")

_ID_SLIDE_RE = re.compile(r"^s(\d+)_")
_NUMBER_RE = re.compile(r"\d+(?:[.,]\d+)*")
_EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
_URL_RE = re.compile(r"""(?:https?://|www\.)[^\s<>"'`]+""", re.IGNORECASE)
_PLACEHOLDER_RE = re.compile(r"\{[^{}\s]{1,60}\}")
_SQUASH_WS_RE = re.compile(r"\s+")
_CJK_RE = re.compile(r"[\u4e00-\u9fff\u3000-\u303f]")
_FENCE_HEAD_RE = re.compile(r"^```[a-zA-Z]*[ \t]*\n?")
_FENCE_TAIL_RE = re.compile(r"\n?```\s*$")


# ---------- 小工具 ----------


def _clip(text: str, limit: int) -> str:
    if len(text) <= limit:
        return text
    return text[: max(0, limit - 1)] + "…"


def _one_line(text: str) -> str:
    """多行文本压成一行（段落用 / 分隔），用于描述与摘要。"""
    normalized = text.replace("\r\n", "\n").replace("\r", "\n")
    parts = [part.strip() for part in normalized.split("\n")]
    return " / ".join(part for part in parts if part)


def _squash_ws(text: str) -> str:
    return _SQUASH_WS_RE.sub("", text)


def _slide_index_of(obj: Dict[str, Any]) -> Optional[int]:
    """0-based 页码；缺失 / 非法 / 负数一律 None（这类对象 store 与 apply 都定位不到）。"""
    value = obj.get("slide_index")
    if isinstance(value, bool):
        return None
    try:
        index = int(value)
    except (TypeError, ValueError):
        return None
    return index if index >= 0 else None


def _strip_fences(raw: str) -> str:
    text = (raw or "").strip()
    if text.startswith("```"):
        text = _FENCE_TAIL_RE.sub("", _FENCE_HEAD_RE.sub("", text)).strip()
    return text


def _extract_json(raw: str, open_ch: str, close_ch: str) -> Any:
    """从模型回复里抠出 JSON：先整体解析，再从每个起始括号尝试 raw_decode，
    最后退回「第一个开括号 … 最后一个闭括号」切片。解析不出返回 None。"""
    text = _strip_fences(raw)
    if not text:
        return None
    try:
        return json.loads(text)
    except ValueError:
        pass
    decoder = json.JSONDecoder()
    position = text.find(open_ch)
    for _ in range(24):
        if position < 0:
            break
        try:
            value, _end = decoder.raw_decode(text, position)
            return value
        except ValueError:
            position = text.find(open_ch, position + 1)
    start = text.find(open_ch)
    end = text.rfind(close_ch)
    if start >= 0 and end > start:
        try:
            return json.loads(text[start: end + 1])
        except ValueError:
            return None
    return None


def _first_key(item: Dict[str, Any], keys: Sequence[str]) -> Any:
    for key in keys:
        if item.get(key) is not None:
            return item.get(key)
    return None


def _items_from_list(data: List[Any]) -> List[Tuple[Any, Any]]:
    pairs: List[Tuple[Any, Any]] = []
    for item in data:
        if isinstance(item, dict):
            pairs.append((_first_key(item, _ID_KEYS), _first_key(item, _TEXT_KEYS)))
        else:
            pairs.append((None, item))
    return pairs


def _parse_items(raw: str) -> Optional[List[Tuple[Any, Any]]]:
    """文本模式的回复 → [(id, text), ...]；认不出的结构返回 None。

    除标准的 [{"id", "text"}] 数组外，也认：包了一层的 {"items": [...]}、
    以及 {id: text} 映射（键必须长得像对象 id）——模型偶尔不按数组回，
    没必要整批作废。
    """
    data = _extract_json(raw, "[", "]")
    if isinstance(data, dict):
        wrapper = _first_key(data, _LIST_WRAPPER_KEYS)
        if isinstance(wrapper, list):
            return _items_from_list(wrapper)
        if data and all(isinstance(value, str) and _ID_SLIDE_RE.match(key) for key, value in data.items()):
            return list(data.items())
        return None
    if not isinstance(data, list):
        return None
    return _items_from_list(data)


def _parse_notes(raw: str) -> Optional[str]:
    """讲稿回复 → 讲稿正文；认不出返回 None。

    接受 {"notes": "..."}（也认 text / script / content 键）、JSON 字符串字面量，
    以及完全不带花括号的纯文本（模型偶尔不包 JSON，内容本身就是讲稿）。
    """
    text = _strip_fences(raw)
    if not text:
        return None
    try:
        data: Any = json.loads(text)
    except ValueError:
        data = _extract_json(text, "{", "}") if "{" in text else None
    if isinstance(data, dict):
        value = _first_key(data, _NOTES_KEYS)
        if isinstance(value, str) and value.strip():
            return value
        return None
    if isinstance(data, str) and data.strip():
        return data
    if data is None and "{" not in text:
        return text
    return None


def _fit_notes(text: str) -> str:
    """讲稿整形：统一换行、去首尾空白、超过 2000 字在段落边界截断。"""
    notes = text.replace("\r\n", "\n").replace("\r", "\n").strip()
    if len(notes) <= NOTES_MAX_CHARS:
        return notes
    head = notes[:NOTES_MAX_CHARS]
    cut = head.rfind("\n", NOTES_MAX_CHARS // 2)
    return head[:cut].strip() if cut > 0 else _clip(head, NOTES_MAX_CHARS)


def _levenshtein_within(a: str, b: str, limit: int) -> bool:
    """Levenshtein(a, b) <= limit。两行 DP；行最小值随行单调不减，
    一旦超过 limit 即可提前判 False，改动很大的长文本不会白算到底。

    动 DP 之前先用三个免费的必要条件筛掉明显超限的：长度差、公共前后缀
    （去掉不改变距离）、字符多重集差（每次编辑最多让两侧各差一个字符）。
    """
    if abs(len(a) - len(b)) > limit:
        return False
    if a == b:
        return True
    start = 0
    end_a, end_b = len(a), len(b)
    while start < end_a and start < end_b and a[start] == b[start]:
        start += 1
    while end_a > start and end_b > start and a[end_a - 1] == b[end_b - 1]:
        end_a -= 1
        end_b -= 1
    a, b = a[start:end_a], b[start:end_b]
    if not a or not b:
        return max(len(a), len(b)) <= limit
    count_a, count_b = Counter(a), Counter(b)
    if max(sum((count_a - count_b).values()), sum((count_b - count_a).values())) > limit:
        return False
    previous = list(range(len(b) + 1))
    for i, char_a in enumerate(a, 1):
        current = [i]
        row_min = i
        for j, char_b in enumerate(b, 1):
            if char_a == char_b:
                value = previous[j - 1]      # 相等字符走对角线，无需比较
            else:
                value = min(previous[j] + 1, current[j - 1] + 1, previous[j - 1] + 1)
            current.append(value)
            if value < row_min:
                row_min = value
        if row_min > limit:
            return False
        previous = current
    return previous[-1] <= limit


def _number_tokens(text: str) -> List[str]:
    # NFKC 先把全角数字 / 全角小数点归一，再按「数字（可带千分位或小数点）」切词
    return _NUMBER_RE.findall(unicodedata.normalize("NFKC", text))


def _url_tokens(text: str) -> List[str]:
    urls: List[str] = []
    for match in _URL_RE.finditer(text):
        url = match.group(0).rstrip(".,;:!?)]}，。；：！？）】》”’")
        if url:
            urls.append(url)
    return urls


def _after_limit(original_length: int) -> int:
    return max(STORE_AFTER_FLOOR, original_length * STORE_AFTER_RATIO)


# ---------- 校验 ----------


def _validate_rewrite(original: str, new: Any, mode: str) -> Tuple[str, Optional[str], Optional[str]]:
    """单条改写结果的确定性校验 → (status, text, reason)。

    status: "ok" 可生成 patch（text 为整理后的新文本）/ "unchanged" 与原文相同，
    不出 patch 也不算失败 / "skip" 不达标（reason 为中文原因）。
    """
    if not isinstance(new, str):
        return "skip", None, "模型返回的文本不是字符串"
    text = new.replace("\r\n", "\n").replace("\r", "\n")
    # 原文首尾没有空白时，模型多出来的首尾空白是输出噪声，去掉
    if original == original.strip():
        text = text.strip()
    if not text.strip():
        return "skip", None, "改写结果为空"
    # 只差空白的改动 store 会按「新文本与原文相同」拒掉，这里当作未修改
    if _squash_ws(text) == _squash_ws(original):
        return "unchanged", None, None
    old_breaks = original.count("\n")
    new_breaks = text.count("\n")
    if new_breaks != old_breaks:
        return "skip", None, f"段落数与原文不一致（原文 {old_breaks + 1} 段，改写后 {new_breaks + 1} 段）"
    if Counter(_number_tokens(original)) != Counter(_number_tokens(text)):
        return "skip", None, "数字被改动（数字须原样保留）"
    if (
        Counter(_url_tokens(original)) != Counter(_url_tokens(text))
        or Counter(_EMAIL_RE.findall(original)) != Counter(_EMAIL_RE.findall(text))
    ):
        return "skip", None, "链接或邮箱被改动（URL / 邮箱须原样保留）"
    if Counter(_PLACEHOLDER_RE.findall(original)) != Counter(_PLACEHOLDER_RE.findall(text)):
        return "skip", None, "占位符被改动（形如 {name} 的占位符须原样保留）"
    if len(text) > _after_limit(len(original)):
        return "skip", None, "改写结果过长（超过原文 4 倍且超过 1200 字，操作校验会拒绝）"
    if mode == "proofread" and len(original) <= PROOFREAD_CHECK_MAX_CHARS:
        limit = int(len(original) * PROOFREAD_MAX_DISTANCE_RATIO)
        if not _levenshtein_within(original, text, limit):
            return "skip", None, "改动过大（校对只做最小修改：编辑距离超过原文长度的 30%）"
    return "ok", text, None


# ---------- 提示词 ----------


def _text_system_prompt(mode: str, target_lang: Optional[str], tone: Optional[str]) -> str:
    task = _MODE_TASKS[mode].format(lang=target_lang or "")
    lines = [
        f"你是 PPT 文案编辑。任务：{task}",
        "",
        "硬性规则：",
        '1. 只返回一个 JSON 数组，不要任何解释、前后缀或 Markdown 代码块；'
        '数组元素形如 {"id": "对象 id", "text": "新文本"}。',
        "2. 必须覆盖输入里的每一个 id（顺序不限）；不要新增输入里没有的 id，不要改动 id。",
        "3. 保持段落结构：新文本里的换行符数量必须与原文完全相同（原文有几个换行，新文本就有几个）。",
        "4. 数字、日期、金额、百分比、版本号、URL、邮箱以及形如 {name} 的占位符一律原样保留："
        "不翻译、不改写、不四舍五入、不增删。",
        "5. 不添加原文没有的事实、数据或结论；不删减要点。",
    ]
    if tone:
        if mode == "proofread":
            lines.append(f"6. 用词与标点倾向（仍只做最小修改）：{tone}。")
        else:
            lines.append(f"6. 语气 / 风格要求：{tone}。")
    lines.append("无法处理的条目也要返回，text 填原文。")
    return "\n".join(lines)


def _text_user_prompt(batch: Sequence[Tuple[str, Dict[str, Any]]], deck_title: Optional[str]) -> str:
    items = [
        {"id": shape_id, "kind": str(obj.get("kind") or ""), "text": str(obj.get("text") or "")}
        for shape_id, obj in batch
    ]
    lines: List[str] = []
    if deck_title:
        lines.append(f"文稿标题：{deck_title}")
    lines.append(f"待处理文本共 {len(items)} 条（JSON 数组，id 必须原样返回）：")
    lines.append(json.dumps(items, ensure_ascii=False))
    return "\n".join(lines)


def _fmt_minutes(minutes: float) -> str:
    return "不足 0.1" if minutes < 0.1 else f"{minutes:.1f}"


def _length_hint(minutes: Optional[float], digest: str) -> str:
    if minutes is None:
        return "- 没有时间预算：写 3–6 句要点式讲稿，约 150–300 字。"
    cjk_ratio = len(_CJK_RE.findall(digest)) / max(1, len(digest))
    if cjk_ratio >= 0.3:
        budget = min(NOTES_MAX_CHARS, max(40, int(minutes * CJK_CHARS_PER_MINUTE)))
        unit = "字"
    else:
        budget = min(NOTES_MAX_CHARS // 6, max(20, int(minutes * LATIN_WORDS_PER_MINUTE)))
        unit = "个单词"
    return f"- 时间预算约 {_fmt_minutes(minutes)} 分钟：口播稿约 {budget} {unit}（按语速估算），宁短勿长。"


def _notes_system_prompt(minutes: Optional[float], digest: str) -> str:
    return "\n".join(
        [
            "你是资深演讲教练。根据给出的单页幻灯片内容摘要，写出这一页的口播讲稿。",
            "",
            "硬性规则：",
            '1. 只返回一个 JSON 对象，形如 {"notes": "讲稿正文"}，不要解释、前后缀或 Markdown 代码块。',
            "2. 只能使用摘要里出现的信息；不添加摘要没有的事实、数据、数字、人名或结论。",
            "3. 口语化、能直接照着讲：短句为主，讲清这一页的重点以及和上一页的衔接；不要复述页面上的原文。",
            "4. 讲稿内用换行符 \\n 分段（2–4 段为宜），不要写标题、不要写编号。",
            _length_hint(minutes, digest),
        ]
    )


def _visual_summary(objects: Sequence[Dict[str, Any]]) -> str:
    """页面上的非文字元素概览（图片 / 图表 / 表格），让讲稿知道「这页有图可指」。"""
    pictures = sum(1 for obj in objects if obj.get("kind") == "picture")
    charts = sum(1 for obj in objects if obj.get("kind") == "chart")
    tables: Dict[str, Tuple[Any, Any]] = {}
    for obj in objects:
        if obj.get("kind") == "table_cell" and obj.get("table_shape_id"):
            tables[str(obj["table_shape_id"])] = (obj.get("table_rows"), obj.get("table_cols"))
    parts: List[str] = []
    if pictures:
        parts.append(f"图片×{pictures}")
    if charts:
        parts.append(f"图表×{charts}")
    for rows, cols in tables.values():
        parts.append(f"表格 {rows}×{cols}")
    return "、".join(parts)


def _notes_user_prompt(
    slide_index: int,
    digest: str,
    visuals: str,
    deck_title: Optional[str],
) -> str:
    lines: List[str] = []
    if deck_title:
        lines.append(f"文稿标题：{deck_title}")
    lines.append(f"第 {slide_index + 1} 页（slide_index={slide_index}）内容摘要：")
    if visuals:
        lines.append(f"页面元素：{visuals}")
    lines.append(digest)
    return "\n".join(lines)


# ---------- 摘要与分摊 ----------


def _digest_objects(objects: Sequence[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """讲稿摘要读取的文本对象：DIGEST_KINDS 且非空；SmartArt 节点文本若已在
    同页聚合对象里，就不再重复列出。"""
    aggregates = [
        str(obj.get("text") or "")
        for obj in objects
        if obj.get("kind") == "smartart"
    ]
    picked: List[Dict[str, Any]] = []
    for obj in objects:
        if obj.get("kind") not in DIGEST_KINDS:
            continue
        text = str(obj.get("text") or "")
        if not text.strip():
            continue
        if obj.get("kind") == "smartart_node" and any(_one_line(text) in aggregate for aggregate in aggregates):
            continue
        picked.append(obj)
    return picked


def slide_digest(objects: Sequence[Dict[str, Any]]) -> str:
    """单页文本摘要：每条压成一行并截到 300 字，总计 ≤ 4000 字。"""
    lines: List[str] = []
    used = 0
    for obj in _digest_objects(objects):
        line_text = _one_line(str(obj.get("text") or ""))
        piece = "- " + _clip(line_text, DIGEST_OBJECT_CHARS)
        remaining = DIGEST_TOTAL_CHARS - used - 1
        if remaining < 2:
            break
        if len(piece) > remaining:
            lines.append(_clip(piece, remaining))
            break
        lines.append(piece)
        used += len(piece) + 1
    return "\n".join(lines)


def _spread_minutes(total: float, weights: Sequence[int]) -> List[float]:
    """总时长按各页文本量成比例分摊（保留 1 位小数，总和与总时长一致）。"""
    count = len(weights)
    if not count:
        return []
    weight_sum = float(sum(weights)) or 1.0
    minutes = [round(total * weight / weight_sum, 1) for weight in weights]
    anchor = max(range(count), key=lambda index: weights[index])
    drift = round(round(total, 1) - sum(minutes), 1)
    minutes[anchor] = max(0.0, round(minutes[anchor] + drift, 1))
    return minutes


# ---------- 规划 ----------


def _call_llm(call_llm: LLMCallable, system_prompt: str, user_prompt: str) -> str:
    try:
        raw = call_llm(system_prompt, user_prompt)
    except Exception as exc:
        detail = str(exc).strip() or exc.__class__.__name__
        raise ValueError(f"plan_rewrite: 模型调用失败 — {detail[:120]}") from exc
    if isinstance(raw, str):
        return raw
    return "" if raw is None else str(raw)


def _batch_objects(
    objects: Sequence[Tuple[str, Dict[str, Any]]], max_objects: int, max_chars: int
) -> List[List[Tuple[str, Dict[str, Any]]]]:
    """按对象数与原文字数双上限切批；单个超长对象独占一批（永不拆分对象）。"""
    batches: List[List[Tuple[str, Dict[str, Any]]]] = []
    current: List[Tuple[str, Dict[str, Any]]] = []
    current_chars = 0
    for entry in objects:
        size = len(str(entry[1].get("text") or ""))
        if current and (len(current) >= max_objects or current_chars + size > max_chars):
            batches.append(current)
            current, current_chars = [], 0
        current.append(entry)
        current_chars += size
    if current:
        batches.append(current)
    return batches


def _edit_patch(
    obj: Dict[str, Any], shape_id: str, new_text: str, mode: str, label: str,
    target_lang: Optional[str], tone: Optional[str],
) -> Dict[str, Any]:
    detail = _MODE_DETAILS[mode].format(lang=target_lang or "")
    if tone:
        detail = f"{detail}（{tone}）"
    head = _clip(_one_line(str(obj.get("text") or "")), 40)
    return {
        "action": "edit",
        "shape_id": shape_id,
        "slide_index": _slide_index_of(obj),
        "before": str(obj.get("text") or ""),
        "after": new_text,
        "description": f"{label}：{detail} · {head}",
    }


def _notes_patch(slide_index: int, notes: str, minutes: Optional[float]) -> Dict[str, Any]:
    detail = f"第 {slide_index + 1} 页"
    if minutes is not None:
        detail = f"{detail}，约 {_fmt_minutes(minutes)} 分钟"
    return {
        "action": "edit_notes",
        "slide_index": slide_index,
        "text": notes,
        "description": f"讲稿：{detail}",
    }


def _unknown_id_reason(
    obj: Optional[Dict[str, Any]], wanted_slides: Optional[Set[int]]
) -> str:
    if obj is None:
        return "对象不存在"
    if obj.get("kind") not in EDITABLE_KINDS or not str(obj.get("text") or "").strip():
        return "对象没有可编辑文本"
    if wanted_slides is not None and _slide_index_of(obj) not in wanted_slides:
        return "对象不在所选页面内"
    return "对象不可改写（受保护或缺少页码）"


def _plan_text(
    objects: Sequence[Dict[str, Any]],
    mode: str,
    label: str,
    call_llm: LLMCallable,
    wanted_slides: Optional[Set[int]],
    wanted_ids: Optional[List[str]],
    target_lang: Optional[str],
    tone: Optional[str],
    is_protected: Optional[ProtectPredicate],
    max_objects: int,
    max_chars: int,
    deck_title: Optional[str],
) -> Dict[str, Any]:
    eligible: List[Tuple[str, Dict[str, Any]]] = []
    eligible_ids: Set[str] = set()
    index_of: Dict[str, Dict[str, Any]] = {}
    pre_skips: Dict[str, str] = {}   # 过了筛选但因自身问题不能改的对象 → 原因
    for obj in objects:
        if not isinstance(obj, dict):
            continue
        shape_id = str(obj.get("shape_id") or "").strip()
        if shape_id and shape_id not in index_of:
            index_of[shape_id] = obj
        if obj.get("kind") not in EDITABLE_KINDS:
            continue
        text = obj.get("text")
        if not shape_id or not isinstance(text, str) or not text.strip():
            continue
        slide_index = _slide_index_of(obj)
        if slide_index is None:
            continue
        if wanted_slides is not None and slide_index not in wanted_slides:
            continue
        if wanted_ids is not None and shape_id not in wanted_ids:
            continue
        if is_protected is not None and is_protected(obj):
            continue
        prefix = _ID_SLIDE_RE.match(shape_id)
        if prefix and int(prefix.group(1)) != slide_index:
            pre_skips.setdefault(shape_id, "slide_index 与 shape_id 前缀不一致，无法生成可应用的补丁")
            continue
        if shape_id in eligible_ids:
            pre_skips.setdefault(shape_id, "对象 id 重复，已忽略重复项")
            continue
        eligible_ids.add(shape_id)
        eligible.append((shape_id, obj))

    skipped: List[Dict[str, str]] = []
    if wanted_ids is not None:
        for shape_id in wanted_ids:
            if shape_id not in eligible_ids and shape_id not in pre_skips:
                skipped.append({"id": shape_id, "reason": _unknown_id_reason(index_of.get(shape_id), wanted_slides)})
    skipped.extend({"id": shape_id, "reason": reason} for shape_id, reason in pre_skips.items())

    batches = _batch_objects(eligible, max_objects, max_chars)
    system_prompt = _text_system_prompt(mode, target_lang, tone)
    new_text: Dict[str, str] = {}
    skip_reason: Dict[str, str] = {}
    unknown_id_skips = 0
    for batch in batches:
        raw = _call_llm(call_llm, system_prompt, _text_user_prompt(batch, deck_title))
        batch_ids = {shape_id for shape_id, _obj in batch}
        items = _parse_items(raw)
        if items is None:
            for shape_id in batch_ids:
                skip_reason[shape_id] = "模型返回的不是合法 JSON 数组"
            continue
        by_id = dict(batch)
        handled: Dict[str, str] = {}
        for item_id, item_text in items:
            shape_id = item_id.strip() if isinstance(item_id, str) else ""
            if not shape_id or shape_id not in batch_ids:
                if unknown_id_skips < MAX_UNKNOWN_ID_SKIPS:
                    skipped.append({"id": shape_id, "reason": "模型返回了未请求的对象 id"})
                    unknown_id_skips += 1
                continue
            if handled.get(shape_id) == "ok":
                continue   # 同一 id 以第一条有效结果为准
            status, text, reason = _validate_rewrite(by_id[shape_id]["text"], item_text, mode)
            handled[shape_id] = status
            if status == "ok":
                new_text[shape_id] = text or ""
                skip_reason.pop(shape_id, None)
            elif status == "skip":
                skip_reason[shape_id] = reason or "校验未通过"
            else:
                skip_reason.pop(shape_id, None)
        for shape_id in batch_ids:
            if shape_id not in handled:
                skip_reason[shape_id] = "模型未返回该对象的结果"

    patches = [
        _edit_patch(obj, shape_id, new_text[shape_id], mode, label, target_lang, tone)
        for shape_id, obj in eligible
        if shape_id in new_text
    ]
    skipped.extend(
        {"id": shape_id, "reason": skip_reason[shape_id]}
        for shape_id, _obj in eligible
        if shape_id in skip_reason
    )
    return {
        "mode": mode,
        "label": label,
        "patches": patches,
        "skipped": skipped,
        "stats": {
            "objects": len(eligible),
            "calls": len(batches),
            "changed": len(patches),
            "slides": len({_slide_index_of(obj) for _shape_id, obj in eligible}),
        },
    }


def _plan_notes(
    objects: Sequence[Dict[str, Any]],
    label: str,
    call_llm: LLMCallable,
    wanted_slides: Optional[Set[int]],
    deck_title: Optional[str],
    total_minutes: Optional[float],
    is_protected: Optional[ProtectPredicate],
) -> Dict[str, Any]:
    by_slide: Dict[int, List[Dict[str, Any]]] = {}
    for obj in objects:
        if not isinstance(obj, dict):
            continue
        slide_index = _slide_index_of(obj)
        if slide_index is None:
            continue
        by_slide.setdefault(slide_index, []).append(obj)
    targets = sorted(wanted_slides) if wanted_slides is not None else sorted(by_slide)

    def readable(index: int) -> List[Dict[str, Any]]:
        return [
            obj
            for obj in _digest_objects(by_slide.get(index, []))
            if is_protected is None or not is_protected(obj)
        ]

    weights = [sum(len(str(obj["text"])) for obj in readable(index)) for index in targets]
    minutes_list = (
        _spread_minutes(total_minutes, weights) if total_minutes is not None else [None] * len(targets)
    )

    patches: List[Dict[str, Any]] = []
    skipped: List[Dict[str, str]] = []
    calls = 0
    digest_objects = 0
    for slide_index, minutes in zip(targets, minutes_list):
        slide_objects = by_slide.get(slide_index, [])
        texts = readable(slide_index)
        digest = slide_digest(texts)
        if not digest:
            skipped.append({"id": f"slide:{slide_index}", "reason": "该页没有可读文本，未生成讲稿"})
            continue
        digest_objects += len(texts)
        user_prompt = _notes_user_prompt(slide_index, digest, _visual_summary(slide_objects), deck_title)
        raw = _call_llm(call_llm, _notes_system_prompt(minutes, digest), user_prompt)
        calls += 1
        notes = _parse_notes(raw)
        if notes is None:
            skipped.append(
                {"id": f"slide:{slide_index}", "reason": "模型未返回有效讲稿（需要 JSON 对象，notes 键为讲稿正文）"}
            )
            continue
        patches.append(_notes_patch(slide_index, _fit_notes(notes), minutes))
    return {
        "mode": "notes",
        "label": label,
        "patches": patches,
        "skipped": skipped,
        "stats": {
            "objects": digest_objects,
            "calls": calls,
            "changed": len(patches),
            "slides": len(targets),
        },
    }


def _wanted_slides(slides: Any) -> Optional[Set[int]]:
    if slides is None:
        return None
    if isinstance(slides, (str, bytes)) or not isinstance(slides, (list, tuple, set)):
        raise ValueError("plan_rewrite: slides 必须是非负整数页码列表（0-based）")
    wanted: Set[int] = set()
    for value in slides:
        if isinstance(value, bool) or not isinstance(value, int) or value < 0:
            raise ValueError("plan_rewrite: slides 必须是非负整数页码列表（0-based）")
        wanted.add(value)
    if not wanted:
        raise ValueError("plan_rewrite: slides 为空列表，至少选择一页")
    return wanted


def _wanted_shape_ids(shape_ids: Any) -> List[str]:
    if isinstance(shape_ids, (str, bytes)) or not isinstance(shape_ids, (list, tuple, set)):
        raise ValueError("plan_rewrite: shape_ids 必须是对象 id 字符串列表")
    wanted: List[str] = []
    for value in shape_ids:
        shape_id = str(value or "").strip()
        if shape_id and shape_id not in wanted:
            wanted.append(shape_id)
    if not wanted:
        raise ValueError("plan_rewrite: shape_ids 为空列表")
    return wanted


def _positive_int(value: Any, name: str) -> int:
    if isinstance(value, bool) or not isinstance(value, int) or value < 1:
        raise ValueError(f"plan_rewrite: {name} 必须是 ≥ 1 的整数")
    return value


def plan_rewrite(
    objects: Any,
    *,
    mode: str,
    call_llm: LLMCallable,
    slides: Optional[Sequence[int]] = None,
    shape_ids: Optional[Sequence[str]] = None,
    target_lang: Optional[str] = None,
    tone: Optional[str] = None,
    is_protected: Optional[ProtectPredicate] = None,
    max_objects_per_call: int = DEFAULT_MAX_OBJECTS_PER_CALL,
    max_chars_per_call: int = DEFAULT_MAX_CHARS_PER_CALL,
    deck_title: Optional[str] = None,
    total_minutes: Optional[float] = None,
) -> Dict[str, Any]:
    """把一次文案任务规划成可审阅的操作草稿。

    - objects：parse.py 的对象列表；只有 kind ∈ EDITABLE_KINDS 且文本非空的对象参与；
    - mode：MODES 之一；slides（0-based 页码）/ shape_ids 限定范围，None 表示不限；
      is_protected(obj) 为 True 的对象跳过；
    - call_llm(system_prompt, user_prompt) -> str：注入的模型调用；
    - target_lang：translate 必填；tone：自由文本的语气要求（如「更正式」）；
    - max_objects_per_call / max_chars_per_call：单次调用的对象数与原文字数上限，
      单个超长对象独占一次调用；
    - deck_title：讲稿与翻译的上下文；total_minutes：notes 模式的总时长（分钟），
      按各页文本量成比例分摊。

    返回 {"mode", "label", "patches", "skipped": [{"id", "reason"}],
    "stats": {"objects", "calls", "changed", "slides"}}。patches 是 edit / edit_notes
    操作草稿，照常走 agent 的操作存储或 POST /apply。
    """
    if not isinstance(mode, str) or mode.strip().lower() not in MODES:
        raise ValueError(f"plan_rewrite: 未知模式：{mode}（可选：翻译 / 润色 / 精简 / 扩写 / 校对 / 讲稿）")
    mode = mode.strip().lower()
    if not isinstance(objects, (list, tuple)):
        raise ValueError("plan_rewrite: objects 必须是解析出的对象列表")
    if not callable(call_llm):
        raise ValueError("plan_rewrite: call_llm 必须是可调用对象（system_prompt, user_prompt） -> str")
    if is_protected is not None and not callable(is_protected):
        raise ValueError("plan_rewrite: is_protected 必须是可调用对象 obj -> bool")
    max_objects = _positive_int(max_objects_per_call, "max_objects_per_call")
    max_chars = _positive_int(max_chars_per_call, "max_chars_per_call")
    wanted_slides = _wanted_slides(slides)
    if mode == "notes" and shape_ids is not None:
        raise ValueError("plan_rewrite: notes 模式按页生成讲稿，不接受 shape_ids（请改用 slides）")
    wanted_ids = _wanted_shape_ids(shape_ids) if shape_ids is not None else None
    if total_minutes is not None:
        if (
            isinstance(total_minutes, bool)
            or not isinstance(total_minutes, (int, float))
            or not math.isfinite(total_minutes)
            or total_minutes <= 0
        ):
            raise ValueError("plan_rewrite: total_minutes 必须是正数（单位：分钟）")
        if mode != "notes":
            raise ValueError("plan_rewrite: total_minutes 仅用于 notes（讲稿）模式")
    target_lang = str(target_lang or "").strip()[:40] or None
    if mode == "translate" and not target_lang:
        raise ValueError("plan_rewrite: translate 模式需要 target_lang（目标语言，例如 英文）")
    tone = str(tone or "").strip()[:60] or None
    deck_title = str(deck_title or "").strip()[:120] or None

    if mode == "notes":
        return _plan_notes(
            objects, MODE_LABELS[mode], call_llm, wanted_slides, deck_title, total_minutes, is_protected
        )
    return _plan_text(
        objects,
        mode,
        MODE_LABELS[mode],
        call_llm,
        wanted_slides,
        wanted_ids,
        target_lang,
        tone,
        is_protected,
        max_objects,
        max_chars,
        deck_title,
    )
