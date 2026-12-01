"""v0.7：整稿一致性检查（对标 lark-slides 的 hard-constraint checklist）。

对 parse 出来的 objects 做纯文本层面的「一份稿子里写法要统一」检查：术语大小写、
标点全半角、数字/日期格式、中英文间距、重复标点、标点前空格、引号样式、首尾空白、
省略号，以及交付前必须清掉的残留占位符。全部是确定性的字符规则：无 LLM、无渲染、
不改文件。

每条 issue 带「编辑会怎么改」的一句话 suggestion。能机械修的（术语大小写、标点、
空格、引号、省略号）由 patches_for_issue / apply_fixes 产出 object 级 edit patch；
apply 管线按 before 校验原文、同一批次同对象两条会冲突，所以 apply_fixes 把所有
可修的 issue 合成「一个对象最多一条」。数字/日期格式、中英文间距、占位符不做
自动修复——改法要人定，只在 suggestion 里说明。

判定整体偏保守（要求两种写法都出现、次数达阈值、标点须处在中文语境），
宁可少报不误报。只扫 parse 里可编辑文本的对象类型；超过 MAX_TEXT_CHARS 的对象、
以及整稿文本量超出 MAX_TOTAL_CHARS 后的对象跳过并计入 stats.skipped_long。

路由注意：agent._OperationStore._edit 用 normalize_text（抹掉全部空白）比较新旧文本，
只差空白的 edit（首尾/连续空格、标点前空格）会被按「新文本与原文相同」拒掉；这类
patch 只能走 edits.apply_patches_to_file 直通路径（/apply）。本模块照常产出，
由接线层按 edits.normalize_text(before) == normalize_text(after) 分流。
"""
from __future__ import annotations

import re
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

MAX_TEXT_CHARS = 5000       # 单对象文本超过该长度不扫，计入 skipped_long
MAX_TOTAL_CHARS = 3_000_000 # 整稿待检文本总量上限（超出部分同样计入 skipped_long）
MAX_ISSUES = 200
MAX_SAMPLES = 20            # 每条 issue 最多展示的样例数（objects 列表仍然完整）
MAX_SNIPPET = 60            # samples[].text 含省略号在内的长度上限
MAX_PATCHES = 100           # 与 edits.apply_patches_to_file 的单批上限一致
MAX_TOKEN_CHARS = 64        # 参与术语比对的 token 长度上限
MIN_GROUP_OCCURRENCES = 3   # 术语写法不一致：同组至少出现这么多次才报
SNIPPET_RADIUS = 24         # 样例截取匹配位置前后各 24 字

# 可编辑文本的对象类型（同 agent._DeckView.resolve_text_target）。smartart 聚合对象的
# text 是各节点拼接，算进去会重复计数且不可编辑，故不含。
TEXT_KINDS = ("text", "table_cell", "smartart_node")

SEVERITY: Dict[str, str] = {
    "term_case": "warn",
    "punctuation_width": "warn",
    "number_format": "info",
    "date_format": "info",
    "spacing_cjk_latin": "info",
    "duplicate_punct": "warn",
    "space_before_punct": "warn",
    "quote_style": "warn",
    "edge_whitespace": "warn",
    "ellipsis": "warn",
    "leftover_placeholder": "warn",
}
_SEVERITY_RANK = {"warn": 0, "info": 1}
_SEVERITY_PENALTY = {"warn": 5, "info": 2}

# 可自动修复的检查类型；其余（数字/日期格式、中英文间距、占位符）只报不改
FIXABLE_KINDS = (
    "term_case", "punctuation_width", "quote_style", "ellipsis",
    "duplicate_punct", "space_before_punct", "edge_whitespace",
)
KIND_LABELS: Dict[str, str] = {
    "term_case": "术语大小写",
    "punctuation_width": "标点全半角",
    "quote_style": "引号样式",
    "ellipsis": "省略号写法",
    "duplicate_punct": "重复标点",
    "space_before_punct": "标点前空格",
    "edge_whitespace": "多余空格",
}

Hit = Tuple[int, int, int]   # (items 下标, 起点, 终点)
Spans = List[Tuple[int, int]]
Fix = Callable[[str], str]


# ---------- 字符基础 ----------

# 中文语境：CJK 文字 + CJK 标点 + 全角字符（判断一个标点是否「长在中文里」）
_CJK_CONTEXT_RE = re.compile(
    r"[\u3000-\u303f\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uac00-\ud7af\uff00-\uffef]"
)
_CJK_CLASS = r"[\u3040-\u30ff\u3400-\u4dbf\u4e00-\u9fff\uac00-\ud7af]"   # 仅 CJK 文字
_LATIN_DIGIT_CLASS = r"[0-9A-Za-z]"
_HSPACE = r" \t\u3000"
_WIDTH_FOLD_TABLE = str.maketrans({chr(code): chr(code - 0xFEE0) for code in range(0xFF01, 0xFF5F)})


def _fold_width(text: str) -> str:
    """全角 ASCII 区（U+FF01–FF5E）折成半角，其余原样。"""
    return text.translate(_WIDTH_FOLD_TABLE)


def _is_word(ch: str) -> bool:
    return bool(ch) and (ch.isalnum() or ch == "_")


def _is_ascii_alnum(ch: str) -> bool:
    return ("a" <= ch <= "z") or ("A" <= ch <= "Z") or ("0" <= ch <= "9")


def _is_cjk_at(text: str, pos: int) -> bool:
    return 0 <= pos < len(text) and bool(_CJK_CONTEXT_RE.match(text, pos))


def _in_cjk_context(text: str, pos: int) -> bool:
    """pos 处的字符左右至少一边是 CJK。"""
    return _is_cjk_at(text, pos - 1) or _is_cjk_at(text, pos + 1)


def _run_in_cjk(text: str, start: int, end: int) -> bool:
    return _is_cjk_at(text, start - 1) or _is_cjk_at(text, end)


# ---------- 对象采集与输出组装 ----------

def _validate_objects(objects: Any) -> List[Dict[str, Any]]:
    if not isinstance(objects, (list, tuple)):
        raise ValueError("objects 必须是列表")
    for index, obj in enumerate(objects):
        if not isinstance(obj, dict):
            raise ValueError(f"objects 第 {index} 项不是对象")
    return list(objects)


def _check_protected(is_protected: Any) -> Optional[Callable[[Dict[str, Any]], bool]]:
    if is_protected is None:
        return None
    if not callable(is_protected):
        raise ValueError("is_protected 必须是可调用对象")
    return is_protected


def _object_id(obj: Dict[str, Any]) -> str:
    raw = obj.get("shape_id") if obj.get("shape_id") is not None else obj.get("id")
    return str(raw).strip() if raw is not None else ""


def _slide_index(obj: Dict[str, Any]) -> Optional[int]:
    value = obj.get("slide_index")
    if value is None or isinstance(value, bool):
        return None
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def _text_items(
    objects: List[Dict[str, Any]], is_protected: Optional[Callable[[Dict[str, Any]], bool]]
) -> Tuple[List[Dict[str, Any]], int]:
    """待检文本 [{id, slide_index, text}]（按对象顺序，同 id 只取首个）+ 超长跳过数。

    单对象超过 MAX_TEXT_CHARS、或整稿累计超过 MAX_TOTAL_CHARS 的对象都跳过并计数，
    保证运行时间与稿子大小线性相关且有上限。
    """
    items: List[Dict[str, Any]] = []
    skipped_long = 0
    total_chars = 0
    seen = set()
    for obj in objects:
        if obj.get("kind") not in TEXT_KINDS:
            continue
        text = obj.get("text")
        if not isinstance(text, str) or not text.strip():
            continue
        oid = _object_id(obj)
        if not oid or oid in seen:
            continue
        seen.add(oid)
        if is_protected is not None and is_protected(obj):
            continue
        if len(text) > MAX_TEXT_CHARS or total_chars + len(text) > MAX_TOTAL_CHARS:
            skipped_long += 1
            continue
        total_chars += len(text)
        items.append({"id": oid, "slide_index": _slide_index(obj), "text": text})
    return items, skipped_long


def _snippet(text: str, start: int, end: int) -> str:
    left = max(0, start - SNIPPET_RADIUS)
    right = min(len(text), max(start + 1, end + SNIPPET_RADIUS))
    prefix = "…" if left > 0 else ""
    suffix = "…" if right < len(text) else ""
    body = text[left:right][: MAX_SNIPPET - len(prefix) - len(suffix)]
    return prefix + body + suffix


def _variant(items: List[Dict[str, Any]], text: str, hits: List[Hit]) -> Dict[str, Any]:
    objects: List[str] = []
    for idx, _start, _end in sorted(hits):
        oid = items[idx]["id"]
        if oid not in objects:
            objects.append(oid)
    return {"text": text, "count": len(hits), "objects": objects}


def _hits_to_fields(
    items: List[Dict[str, Any]], hits: List[Hit]
) -> Tuple[List[str], List[Dict[str, str]]]:
    """命中 → (涉及对象 id 列表, 每对象首个命中的样例)。"""
    objects: List[str] = []
    samples: List[Dict[str, str]] = []
    for idx, start, end in sorted(hits):
        oid = items[idx]["id"]
        if oid in objects:
            continue
        objects.append(oid)
        if len(samples) < MAX_SAMPLES:
            samples.append({"id": oid, "text": _snippet(items[idx]["text"], start, end)})
    return objects, samples


def _issue(
    kind: str,
    title: str,
    *,
    variants: List[Dict[str, Any]],
    suggested: Optional[str],
    suggestion: str,
    objects: List[str],
    samples: List[Dict[str, str]],
    count: int,
) -> Dict[str, Any]:
    return {
        "kind": kind,
        "severity": SEVERITY[kind],
        "title": title,
        "variants": variants,
        "suggested": suggested,
        "suggestion": suggestion,
        "objects": objects,
        "samples": samples,
        "count": count,       # 内部排序用，输出前去掉
    }


def _mixed_issue(
    kind: str,
    items: List[Dict[str, Any]],
    title: str,
    styles: Sequence[Tuple[str, List[Hit]]],
    suggestion: Callable[[str, str, List[Hit]], str],
) -> Optional[Dict[str, Any]]:
    """同一维度多种写法：≥2 种才报；suggested = 出现最多的写法（平局取 styles 里靠前者）。

    styles 已按各自命中收集；返回的 issue.objects / samples 只列「少数写法」所在对象
    （也就是修复会动的对象）。
    """
    found = [(label, hits) for label, hits in styles if hits]
    if len(found) < 2:
        return None
    found.sort(key=lambda entry: -len(entry[1]))
    suggested = found[0][0]
    stray = sorted(hit for _label, hits in found[1:] for hit in hits)
    objects, samples = _hits_to_fields(items, stray)
    return _issue(
        kind,
        title,
        variants=[_variant(items, label, hits) for label, hits in found],
        suggested=suggested,
        suggestion=suggestion(suggested, found[1][0], stray),
        objects=objects,
        samples=samples,
        count=len(stray),
    )


def _find_all(pattern: re.Pattern[str]) -> Callable[[str], Spans]:
    def finder(text: str) -> Spans:
        return [(m.start(), m.end()) for m in pattern.finditer(text)]

    return finder


def _collect(items: List[Dict[str, Any]], finder: Callable[[str], Spans]) -> List[Hit]:
    hits: List[Hit] = []
    for idx, item in enumerate(items):
        hits.extend((idx, start, end) for start, end in finder(item["text"]))
    return hits


# ---------- 1. 术语大小写 ----------

_TOKEN_RE = re.compile(
    r"[0-9A-Za-z_+\-\uff10-\uff1a\uff21-\uff3a\uff41-\uff5a\uff0b\uff0d\uff3f]{2,}"
)
_TOKEN_ALNUM_RE = re.compile(r"[0-9A-Za-z]")
# 行首/句首大写是英文句首规则，不算写法不一致：token 前面（同一行内）只能隔空白、
# 项目符号、编号或开引号/开括号；行内则只允许紧跟句末标点或冒号（可带一个闭引号/闭括号）
_PREFIX_SCAN = 40           # 往前最多看这么多字符（项目符号/编号不会更长）
_LINE_PREFIX_CHARS = frozenset(" \t\u3000-–—•·*.、()（）\"“‘「『《〈【")
_SENTENCE_END_CHARS = frozenset(".!?。！？:：")
_CLOSER_CHARS = frozenset("\"'”’）)]")


def _tokens(text: str) -> List[Tuple[str, int]]:
    """(写法, 起点) 列表：去掉首尾连字符，长度 2..MAX_TOKEN_CHARS，至少含一个字母/数字。"""
    out: List[Tuple[str, int]] = []
    for match in _TOKEN_RE.finditer(text):
        raw = match.group(0)
        surface = raw.strip("-\uff0d")
        if len(surface) < 2 or len(surface) > MAX_TOKEN_CHARS:
            continue
        folded = surface if surface.isascii() else _fold_width(surface)
        if not _TOKEN_ALNUM_RE.search(folded):
            continue
        leading = len(raw) - len(raw.lstrip("-\uff0d"))
        out.append((surface, match.start() + leading))
    return out


def _term_key(surface: str) -> str:
    """术语分组键：全角折半角后小写。"""
    return surface.lower() if surface.isascii() else _fold_width(surface).lower()


def _after_sentence(text: str, pos: int) -> bool:
    ch = text[pos]
    if ch in _SENTENCE_END_CHARS:
        return True
    return ch in _CLOSER_CHARS and pos > 0 and text[pos - 1] in _SENTENCE_END_CHARS


def _capitalizable(text: str, start: int) -> bool:
    pos = start - 1
    for _step in range(_PREFIX_SCAN):
        if pos < 0 or text[pos] == "\n":
            return True
        ch = text[pos]
        if ch not in _LINE_PREFIX_CHARS and not ch.isdigit():
            return _after_sentence(text, pos)
        pos -= 1
    return False


def _is_sentence_case_group(forms: Sequence[str]) -> bool:
    """组内只有全小写 / 首字母大写两种形态（有 API、iPhone 这类就不是）。"""
    return all(form == form.lower() or form == form.capitalize() for form in forms)


def _upper_count(surface: str) -> int:
    return sum(1 for ch in surface if ch.isupper())


def _folded_class(ch: str) -> str:
    wide = chr(ord(ch) + 0xFEE0)
    if ch.isalpha():
        upper = ch.upper()
        return "[" + ch + upper + wide + chr(ord(upper) + 0xFEE0) + "]"
    return "[" + re.escape(ch + wide) + "]"


def _term_pattern(key: str) -> str:
    boundary = r"0-9A-Za-z_\uff10-\uff5a\uff3f"
    return (
        "(?<![" + boundary + "])"
        + "".join(_folded_class(ch) for ch in key)
        + "(?![" + boundary + "])"
    )


def _term_case_fixer(key: str, suggested: str, sentence_case: bool) -> Fix:
    pattern = re.compile(_term_pattern(key), re.IGNORECASE)

    def fix(text: str) -> str:
        def repl(match: re.Match[str]) -> str:
            surface = match.group(0)
            if surface == suggested:
                return surface
            if sentence_case and surface == surface.capitalize() and _capitalizable(text, match.start()):
                return surface
            return suggested

        return pattern.sub(repl, text)

    return fix


def _check_term_case(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    groups: Dict[str, Dict[str, List[Hit]]] = {}
    for idx, item in enumerate(items):
        for surface, start in _tokens(item["text"]):
            groups.setdefault(_term_key(surface), {}).setdefault(surface, []).append((idx, start, start + len(surface)))
    issues: List[Dict[str, Any]] = []
    for forms in groups.values():
        if len(forms) < 2 or sum(len(hits) for hits in forms.values()) < MIN_GROUP_OCCURRENCES:
            continue
        if _is_sentence_case_group(forms):
            kept: Dict[str, List[Hit]] = {}
            for surface, hits in forms.items():
                if surface == surface.capitalize():
                    hits = [hit for hit in hits if not _capitalizable(items[hit[0]]["text"], hit[1])]
                if hits:
                    kept[surface] = hits
            forms = kept
            if len(forms) < 2 or sum(len(hits) for hits in forms.values()) < MIN_GROUP_OCCURRENCES:
                continue
        ranked = sorted(
            forms.items(),
            key=lambda entry: (-len(entry[1]), -_upper_count(entry[0]), min(entry[1])),
        )
        suggested = ranked[0][0]
        stray = sorted(hit for surface, hits in ranked if surface != suggested for hit in hits)
        objects, samples = _hits_to_fields(items, stray)
        issues.append(_issue(
            "term_case",
            f"术语「{suggested}」写法不统一",
            variants=[_variant(items, surface, hits) for surface, hits in ranked],
            suggested=suggested,
            suggestion=f"编辑会把全稿这个词统一成出现最多的「{suggested}」（{len(stray)} 处待改）",
            objects=objects,
            samples=samples,
            count=len(stray),
        ))
    return issues


# ---------- 2. 标点全半角 ----------

_WIDTH_PAIRS: Tuple[Tuple[str, str, str], ...] = (
    (",", "，", "逗号"), (":", "：", "冒号"), (";", "；", "分号"),
    ("(", "（", "左括号"), (")", "）", "右括号"), ("!", "！", "叹号"), ("?", "？", "问号"),
)
_WIDTH_LOOKUP = {
    char: (index, is_full)
    for index, (half, full, _name) in enumerate(_WIDTH_PAIRS)
    for char, is_full in ((half, False), (full, True))
}
_WIDTH_CHAR_RE = re.compile(
    "[" + re.escape("".join(char for pair in _WIDTH_PAIRS for char in pair[:2])) + "]"
)


def _punct_width_fix(suggested: str, minority: str) -> Fix:
    pattern = re.compile(re.escape(minority))
    return lambda text: pattern.sub(
        lambda m: suggested if _in_cjk_context(text, m.start()) else m.group(0), text
    )


def _check_punctuation_width(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    found: Dict[int, Dict[bool, List[Hit]]] = {}
    for idx, item in enumerate(items):
        text = item["text"]
        for match in _WIDTH_CHAR_RE.finditer(text):
            if not _in_cjk_context(text, match.start()):
                continue
            pair, is_full = _WIDTH_LOOKUP[match.group(0)]
            found.setdefault(pair, {False: [], True: []})[is_full].append((idx, match.start(), match.end()))
    issues: List[Dict[str, Any]] = []
    for pair in sorted(found):
        half_hits, full_hits = found[pair][False], found[pair][True]
        half, full, name = _WIDTH_PAIRS[pair]
        issue = _mixed_issue(
            "punctuation_width",
            items,
            f"{name}全半角不一致",
            [(full, full_hits), (half, half_hits)],
            lambda suggested, minority, stray: (
                f"编辑会把中文语境里的「{minority}」统一成「{suggested}」（{len(stray)} 处），"
                "英文和数字里的标点（如 1,000）不动"
            ),
        )
        if issue:
            issues.append(issue)
    return issues


# ---------- 3. 数字格式 ----------

_THOUSANDS_GROUPED_RE = re.compile(r"(?<![\d,A-Za-z.])\d{1,3}(?:,\d{3})+(?![\d,A-Za-z])")
_THOUSANDS_PLAIN_RE = re.compile(r"(?<![\d,A-Za-z.\-/])\d{4,}(?![\d,A-Za-z,])")
_YEAR_TAIL_RE = re.compile(r"年|[-/.．]\s*\d")
_WAN_RE = re.compile(r"(?<![\dA-Za-z.])\d+(?:\.\d+)?[ \t\u3000]*[万萬]")
_W_SUFFIX_RE = re.compile(r"(?<![\dA-Za-z.])\d+(?:\.\d+)?[ \t\u3000]*[wW](?![A-Za-z])")
_PERCENT_TIGHT_RE = re.compile(r"\d[%％]")
_PERCENT_SPACED_RE = re.compile(r"\d[ \t\u3000]+[%％]")
_RMB_RE = re.compile(r"(?<![A-Za-z])[Rr][Mm][Bb](?![A-Za-z])")
_YEN_RE = re.compile("[¥￥]")


def _plain_thousands(text: str) -> Spans:
    """不带千分位的 ≥4 位整数；四位数后面紧跟「年」或日期/区间分隔符的当年份跳过。"""
    return [
        (match.start(), match.end())
        for match in _THOUSANDS_PLAIN_RE.finditer(text)
        if not (len(match.group(0)) == 4 and _YEAR_TAIL_RE.match(text, match.end()))
    ]


def _yen_hits(char: str) -> Callable[[str], Spans]:
    return lambda text: [(m.start(), m.end()) for m in _YEN_RE.finditer(text) if m.group(0) == char]


_NUMBER_FAMILIES: Tuple[Tuple[str, Tuple[Tuple[str, Callable[[str], Spans]], ...]], ...] = (
    ("千分位", (("1,000", _find_all(_THOUSANDS_GROUPED_RE)), ("1000", _plain_thousands))),
    ("万/w 后缀", (("万", _find_all(_WAN_RE)), ("w", _find_all(_W_SUFFIX_RE)))),
    ("百分号", (("50%", _find_all(_PERCENT_TIGHT_RE)), ("50 %", _find_all(_PERCENT_SPACED_RE)))),
    ("人民币符号", (("¥", _yen_hits("¥")), ("￥", _yen_hits("￥")), ("RMB", _find_all(_RMB_RE)))),
)


def _manual_style_suggestion(family: str, hint: str) -> Callable[[str, str, List[Hit]], str]:
    def suggest(suggested: str, _minority: str, stray: List[Hit]) -> str:
        return (
            f"编辑会把全稿{family}统一成「{suggested}」（当前多数写法，{len(stray)} 处不一致）；"
            f"{hint}，不自动修改，请确认后手动调整"
        )

    return suggest


def _check_number_format(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    issues: List[Dict[str, Any]] = []
    for family, styles in _NUMBER_FAMILIES:
        issue = _mixed_issue(
            "number_format",
            items,
            f"{family}写法不统一",
            [(label, _collect(items, finder)) for label, finder in styles],
            _manual_style_suggestion(family, "改数字涉及语义"),
        )
        if issue:
            issues.append(issue)
    return issues


# ---------- 4. 日期格式 ----------

_MONTH_DAY_RE = re.compile(r"(?<![\d/.])(0?[1-9]|1[0-2])/(0?[1-9]|[12]\d|3[01])(?![\d/])")


def _month_day(text: str) -> Spans:
    """M/D 短日期；两部分都是一位数的（1/2、3/4）更像分数，不算。"""
    return [
        (match.start(), match.end())
        for match in _MONTH_DAY_RE.finditer(text)
        if len(match.group(1)) == 2 or len(match.group(2)) == 2
    ]


_DATE_STYLES: Tuple[Tuple[str, Callable[[str], Spans]], ...] = (
    ("YYYY-MM-DD", _find_all(re.compile(r"(?<![\d.A-Za-z-])[12]\d{3}-\d{1,2}-\d{1,2}(?![\d-])"))),
    ("YYYY/MM/DD", _find_all(re.compile(r"(?<![\d.A-Za-z./])[12]\d{3}/\d{1,2}/\d{1,2}(?![\d/])"))),
    ("YYYY.MM.DD", _find_all(re.compile(r"(?<![\d.A-Za-z.-])[12]\d{3}\.\d{1,2}\.\d{1,2}(?![\d.])"))),
    ("YYYY年M月D日", _find_all(re.compile(r"(?<![\d.A-Za-z])[12]\d{3}年\d{1,2}月\d{1,2}日"))),
    ("M月D日", _find_all(re.compile(r"(?<![\d年])\d{1,2}月\d{1,2}日"))),
    ("MM/DD", _month_day),
)


def _check_date_format(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    issue = _mixed_issue(
        "date_format",
        items,
        "日期格式不统一",
        [(label, _collect(items, finder)) for label, finder in _DATE_STYLES],
        _manual_style_suggestion("日期", "日期改写要逐处核对"),
    )
    return [issue] if issue else []


# ---------- 5. 中英文间距 ----------

_SPACED_RE = re.compile(
    f"(?:{_CJK_CLASS}[{_HSPACE}]+(?={_LATIN_DIGIT_CLASS})"
    f"|{_LATIN_DIGIT_CLASS}[{_HSPACE}]+(?={_CJK_CLASS}))"
)
_UNSPACED_RE = re.compile(
    f"(?:{_CJK_CLASS}(?={_LATIN_DIGIT_CLASS})|{_LATIN_DIGIT_CLASS}(?={_CJK_CLASS}))"
)


def _check_spacing(items: List[Dict[str, Any]], min_count: int) -> List[Dict[str, Any]]:
    spaced = _collect(items, _find_all(_SPACED_RE))
    unspaced = _collect(items, _find_all(_UNSPACED_RE))
    if len(spaced) < min_count or len(unspaced) < min_count:
        return []
    issue = _mixed_issue(
        "spacing_cjk_latin",
        items,
        "中英文之间空格不统一",
        [("不加空格", unspaced), ("加空格", spaced)],
        _manual_style_suggestion("中英文间距", "间距牵动排版"),
    )
    return [issue] if issue else []


# ---------- 6. 重复标点 ----------

_DUP_RUNS: Tuple[Tuple[str, re.Pattern[str]], ...] = tuple(
    (char, re.compile(re.escape(char) + "{2,}")) for char in ("。", "，", "、", "！", "？", "；")
) + ((":", re.compile(":{2,}")),)
_DUP_CHARS = frozenset(char for char, _pattern in _DUP_RUNS)


def _collapse_duplicates(pairs: Sequence[str]) -> Fix:
    rules = [(char, pattern) for char, pattern in _DUP_RUNS if char in {pair[:1] for pair in pairs}]

    def fix(text: str) -> str:
        for char, pattern in rules:
            if char == ":":
                # 半角冒号在代码里是合法分隔符（std::vector），只收中文语境里的
                text = pattern.sub(
                    lambda m, src=text: ":" if _run_in_cjk(src, m.start(), m.end()) else m.group(0),
                    text,
                )
            else:
                text = pattern.sub(char, text)
        return text

    return fix


def _check_duplicate_punct(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    issues: List[Dict[str, Any]] = []
    for char, pattern in _DUP_RUNS:
        hits: List[Hit] = []
        for idx, item in enumerate(items):
            for match in pattern.finditer(item["text"]):
                if char == ":" and not _run_in_cjk(item["text"], match.start(), match.end()):
                    continue
                hits.append((idx, match.start(), match.end()))
        if not hits:
            continue
        objects, samples = _hits_to_fields(items, hits)
        issues.append(_issue(
            "duplicate_punct",
            f"重复标点「{char}{char}」",
            variants=[_variant(items, char + char, hits)],
            suggested=char,
            suggestion=f"编辑会删掉多余的「{char}」，只保留一个",
            objects=objects,
            samples=samples,
            count=len(hits),
        ))
    return issues


# ---------- 7. 标点前空格 ----------

# 环视锁住空白串的起点：没有它，一长串后面不是标点的空白会在串内每个位置重试并回溯（平方级）
_SPACE_BEFORE_PUNCT_RE = re.compile(f"(?<![{_HSPACE}])[{_HSPACE}]+(?=[，。；：！？、）】])")


def _remove_space_before_punct(text: str) -> str:
    return _SPACE_BEFORE_PUNCT_RE.sub("", text)


def _check_space_before_punct(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    hits = _collect(items, _find_all(_SPACE_BEFORE_PUNCT_RE))
    if not hits:
        return []
    by_punct: Dict[str, List[Hit]] = {}
    for idx, start, end in hits:
        by_punct.setdefault(items[idx]["text"][end], []).append((idx, start, end))
    ranked = sorted(by_punct.items(), key=lambda entry: (-len(entry[1]), entry[0]))
    objects, samples = _hits_to_fields(items, hits)
    return [_issue(
        "space_before_punct",
        "中文标点前多了空格",
        variants=[_variant(items, label, punct_hits) for label, punct_hits in ranked],
        suggested=None,
        suggestion=f"编辑会删掉中文标点前的空格（{len(hits)} 处），如「你好 ，」改成「你好，」",
        objects=objects,
        samples=samples,
        count=len(hits),
    )]


# ---------- 8. 引号样式 ----------

_CURLY_DQ_RE = re.compile("[“”]")
_CURLY_SQ_RE = re.compile("[‘’]")


def _curly_single_hits(text: str) -> Spans:
    """弯单引号：开引号 ‘ 全算；闭引号 ’ 夹在两个 ASCII 字母/数字之间是撇号（don’t），
    跟在 s 后面是所有格（users’），都不算。"""
    spans: Spans = []
    for match in _CURLY_SQ_RE.finditer(text):
        if match.group(0) == "‘":
            spans.append((match.start(), match.end()))
            continue
        prev_ch = text[match.start() - 1] if match.start() > 0 else ""
        next_ch = text[match.end():match.end() + 1]
        apostrophe = _is_ascii_alnum(prev_ch) and _is_ascii_alnum(next_ch)
        possessive = prev_ch in "sS" and not _is_word(next_ch)
        if not apostrophe and not possessive:
            spans.append((match.start(), match.end()))
    return spans


# (名称, 直引号, 弯引号标签, 弯引号命中, 开引号, 闭引号)
_QUOTE_STYLES: Tuple[Tuple[str, str, str, Callable[[str], Spans], str, str], ...] = (
    ("双引号", '"', "“”", _find_all(_CURLY_DQ_RE), "“", "”"),
    ("单引号", "'", "‘’", _curly_single_hits, "‘", "’"),
)
_QUOTE_CHARS: Dict[str, Tuple[str, str, str]] = {
    curly: (straight, open_ch, close_ch)
    for _name, straight, curly, _finder, open_ch, close_ch in _QUOTE_STYLES
}


def _is_straight_quote(text: str, pos: int, char: str) -> bool:
    prev_ch = text[pos - 1] if pos > 0 else ""
    next_ch = text[pos + 1] if pos + 1 < len(text) else ""
    if prev_ch.isdigit() and not _is_word(next_ch):
        return False                       # 24" / 5'：英寸、英尺
    if char == "'" and _is_word(prev_ch) and _is_word(next_ch):
        return False                       # don't / 用户's：撇号
    if char == "'" and prev_ch in "sS" and not _is_word(next_ch):
        return False                       # users'：复数所有格
    return True


def _straight_quote_hits(items: List[Dict[str, Any]], char: str) -> List[Hit]:
    hits: List[Hit] = []
    for idx, item in enumerate(items):
        text = item["text"]
        pos = text.find(char)
        while pos != -1:
            if _is_straight_quote(text, pos, char):
                hits.append((idx, pos, pos + 1))
            pos = text.find(char, pos + 1)
    return hits


def _curl_quotes(text: str, char: str, open_ch: str, close_ch: str) -> str:
    """直引号 → 弯引号：每行第一个引号看前后字符定开/闭，之后成对交替。"""
    out: List[str] = []
    opening: Optional[bool] = None
    for pos, ch in enumerate(text):
        prev_ch = text[pos - 1] if pos > 0 else ""
        next_ch = text[pos + 1] if pos + 1 < len(text) else ""
        if ch == char:
            if prev_ch.isdigit() and not _is_word(next_ch):
                out.append(ch)              # 英寸/英尺标记不动
                continue
            if char == "'" and _is_ascii_alnum(prev_ch) and _is_ascii_alnum(next_ch):
                out.append(close_ch)       # don't → don’t
                continue
            if opening is None:
                closing_first = bool(prev_ch) and _is_word(prev_ch) and not _is_word(next_ch)
                opening = not closing_first
            out.append(open_ch if opening else close_ch)
            opening = not opening
            continue
        out.append(ch)
        if ch == "\n":
            opening = None
    return "".join(out)


def _quote_fix(suggested: str, minority: str) -> Fix:
    curly = suggested if suggested in _QUOTE_CHARS else minority
    char, open_ch, close_ch = _QUOTE_CHARS[curly]
    if suggested == curly:
        return lambda text: _curl_quotes(text, char, open_ch, close_ch)
    table = str.maketrans({open_ch: char, close_ch: char})
    return lambda text: text.translate(table)


def _check_quote_style(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    issues: List[Dict[str, Any]] = []
    for name, straight, curly, curly_finder, _open_ch, _close_ch in _QUOTE_STYLES:
        issue = _mixed_issue(
            "quote_style",
            items,
            f"{name}直引号与弯引号混用",
            [(curly, _collect(items, curly_finder)), (straight, _straight_quote_hits(items, straight))],
            lambda suggested, _minority, stray: (
                f"编辑会把直引号 {straight} 换成弯引号「{curly}」（{len(stray)} 处），中英文排版都用弯引号"
                if suggested == curly
                else f"编辑会把弯引号统一成直引号 {straight}（全稿多数写法，{len(stray)} 处）"
            ),
        )
        if issue:
            issues.append(issue)
    return issues


# ---------- 9. 首尾/连续空格 ----------

# 只管半角空格/制表符：段首的全角空格（U+3000）是中文首行缩进的惯例，不算问题。
# 行尾分支用环视锁住空白串起点，否则长空白串会在串内每个位置重试（平方级）
_EDGE_WS_RE = re.compile(r"^[ \t]+|(?<![ \t])[ \t]+$", re.MULTILINE)
_INNER_WS_RE = re.compile(r"[ \t]{2,}")


def _tidy_whitespace(text: str) -> str:
    return _INNER_WS_RE.sub(" ", _EDGE_WS_RE.sub("", text))


def _check_edge_whitespace(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    edge_hits: List[Hit] = []
    inner_hits: List[Hit] = []
    for idx, item in enumerate(items):
        text = item["text"]
        edge_hits.extend((idx, m.start(), m.end()) for m in _EDGE_WS_RE.finditer(text))
        for match in _INNER_WS_RE.finditer(text):
            start, end = match.span()
            at_edge = start == 0 or text[start - 1] == "\n" or end == len(text) or text[end] == "\n"
            if not at_edge:
                inner_hits.append((idx, start, end))
    if not edge_hits and not inner_hits:
        return []
    hits = sorted(edge_hits + inner_hits)
    objects, samples = _hits_to_fields(items, hits)
    variants = [
        variant for variant in (
            _variant(items, "行首/行尾空格", edge_hits), _variant(items, "连续空格", inner_hits),
        ) if variant["count"]
    ]
    return [_issue(
        "edge_whitespace",
        "文字里有多余空格",
        variants=variants,
        suggested=None,
        suggestion="编辑会删掉每行首尾的空格/制表符，并把中间连续的空格压成一个",
        objects=objects,
        samples=samples,
        count=len(hits),
    )]


# ---------- 10. 省略号 ----------

_ELLIPSIS_DOTS_RE = re.compile(r"\.{3,}")
_ELLIPSIS_CHARS_RE = re.compile(r"…+")


def _ellipsis_fix(suggested: str, minority: str) -> Fix:
    pattern = _ELLIPSIS_DOTS_RE if minority == "..." else _ELLIPSIS_CHARS_RE
    return lambda text: pattern.sub(suggested, text)


def _check_ellipsis(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    issue = _mixed_issue(
        "ellipsis",
        items,
        "省略号写法不统一",
        [("……", _collect(items, _find_all(_ELLIPSIS_CHARS_RE))), ("...", _collect(items, _find_all(_ELLIPSIS_DOTS_RE)))],
        lambda suggested, minority, stray: f"编辑会把「{minority}」统一成「{suggested}」（{len(stray)} 处）",
    )
    return [issue] if issue else []


# ---------- 11. 残留占位符 ----------

# (规范写法, 匹配正则)。TODO/TBD/XXX 必须是独立单词；「待定」后面跟常见词
# （待定价、待定位…）不算；「占位」后面跟 符/图 是正常术语
_PLACEHOLDERS: Tuple[Tuple[str, str], ...] = (
    ("【待补】", r"【[ \t\u3000]*待补[ \t\u3000]*】"),
    ("[待补]", r"\[[ \t]*待补[ \t]*\]"),
    ("待补充", "待补充"),
    ("待定", "待定(?![价义单向额期律型位点区])"),
    ("TBD", r"(?<![0-9A-Za-z_])TBD(?![0-9A-Za-z_])"),
    ("TODO", r"(?<![0-9A-Za-z_])TODO(?![0-9A-Za-z_])"),
    ("XXX", r"(?<![0-9A-Za-z_])XXX(?![0-9A-Za-z_])"),
    ("lorem ipsum", r"lorem[ \t\u3000]+ipsum"),
    ("此处输入", "此处输入"),
    ("单击此处添加", "单击此处添加"),
    ("Click to add", r"Click[ \t]+to[ \t]+add"),
    ("占位", "占位(?![符图])"),
)
_PLACEHOLDER_RES = tuple((marker, re.compile(pattern, re.IGNORECASE)) for marker, pattern in _PLACEHOLDERS)


def _check_placeholders(items: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    issues: List[Dict[str, Any]] = []
    for marker, pattern in _PLACEHOLDER_RES:
        surfaces: Dict[str, List[Hit]] = {}
        for idx, item in enumerate(items):
            for match in pattern.finditer(item["text"]):
                surfaces.setdefault(match.group(0), []).append((idx, match.start(), match.end()))
        if not surfaces:
            continue
        hits = sorted(hit for surface_hits in surfaces.values() for hit in surface_hits)
        ranked = sorted(surfaces.items(), key=lambda entry: (-len(entry[1]), min(entry[1])))
        objects, samples = _hits_to_fields(items, hits)
        issues.append(_issue(
            "leftover_placeholder",
            f"残留占位符：{marker}",
            variants=[_variant(items, surface, surface_hits) for surface, surface_hits in ranked],
            suggested=None,
            suggestion="交付前补上真实内容；确实没有内容的，删掉这条文字或整个文本框",
            objects=objects,
            samples=samples,
            count=len(hits),
        ))
    return issues


# ---------- 修复：issue → 每对象的文本变换 ----------

def _pair_from_issue(issue: Dict[str, Any]) -> Tuple[str, str]:
    """两种写法取一：返回 (suggested, minority)。"""
    kind = str(issue.get("kind"))
    labels = [str(variant.get("text") or "") for variant in issue["variants"]]
    suggested = issue.get("suggested")
    if len(labels) != 2 or suggested not in labels:
        raise ValueError(f"{kind} issue 需要恰好两个 variants，且 suggested 是其中之一")
    minority = labels[0] if labels[1] == suggested else labels[1]
    if kind == "punctuation_width":
        pair_of = [_WIDTH_LOOKUP.get(label, (None,))[0] for label in (suggested, minority)]
        if pair_of[0] is None or pair_of[0] != pair_of[1]:
            raise ValueError("punctuation_width issue 的两种写法必须是同一标点的全角/半角")
    if kind == "quote_style" and {suggested, minority} not in ({'"', "“”"}, {"'", "‘’"}):
        raise ValueError("quote_style issue 的写法无效")
    if kind == "ellipsis" and {suggested, minority} != {"...", "……"}:
        raise ValueError("ellipsis issue 的写法无效")
    return suggested, minority


_PAIR_FIXERS: Dict[str, Callable[[str, str], Fix]] = {
    "punctuation_width": _punct_width_fix,
    "quote_style": _quote_fix,
    "ellipsis": _ellipsis_fix,
}


def _fixer_for(issue: Dict[str, Any], strict: bool) -> Optional[Fix]:
    """issue → 文本变换；不可自动修复的类型返回 None。

    strict=False（apply_fixes）时，不属于本模块的 kind 直接忽略，允许调用方把
    lint 之类的 issue 混在同一个列表里传进来。
    """
    kind = str(issue.get("kind") or "")
    if kind not in SEVERITY:
        if strict:
            raise ValueError(f"未知的检查类型：{kind or '空'}")
        return None
    if kind not in FIXABLE_KINDS:
        return None
    if not isinstance(issue.get("objects"), list):
        raise ValueError(f"{kind} issue 缺少 objects 列表")
    variants = issue.get("variants")
    if not isinstance(variants, list) or any(
        not isinstance(variant, dict) or not isinstance(variant.get("text"), str) for variant in variants
    ):
        raise ValueError(f"{kind} issue 的 variants 无效")
    if kind == "space_before_punct":
        return _remove_space_before_punct
    if kind == "edge_whitespace":
        return _tidy_whitespace
    if kind == "duplicate_punct":
        chars = [variant["text"][:1] for variant in variants]
        if not chars or any(char not in _DUP_CHARS for char in chars):
            raise ValueError("duplicate_punct issue 的标点无效")
        return _collapse_duplicates([variant["text"] for variant in variants])
    if kind == "term_case":
        suggested = issue.get("suggested")
        if not isinstance(suggested, str) or not suggested:
            raise ValueError("term_case issue 缺少 suggested")
        forms = [variant["text"] for variant in variants]
        return _term_case_fixer(_term_key(suggested), suggested, _is_sentence_case_group(forms))
    suggested, minority = _pair_from_issue(issue)
    return _PAIR_FIXERS[kind](suggested, minority)


def _compose(
    objects: List[Dict[str, Any]],
    issues: List[Dict[str, Any]],
    is_protected: Any,
    strict: bool,
) -> Dict[str, Any]:
    """把可修 issue 合成每对象最多一条 edit patch（patches_for_issue / apply_fixes 共用）。"""
    items, _skipped = _text_items(_validate_objects(objects), _check_protected(is_protected))
    by_id = {item["id"]: item for item in items}
    pending: Dict[str, List[Tuple[str, Fix]]] = {}
    for issue in issues:
        fix = _fixer_for(issue, strict)
        if fix is None:
            continue
        kind = str(issue["kind"])
        for oid in issue["objects"]:
            if isinstance(oid, str) and oid in by_id:
                pending.setdefault(oid, []).append((kind, fix))
    patches: List[Dict[str, Any]] = []
    kinds_applied = set()
    for item in items:
        rules = pending.get(item["id"])
        if not rules or len(patches) >= MAX_PATCHES:
            continue
        applied: List[str] = []
        new_text = item["text"]
        for kind, fix in rules:
            updated = fix(new_text)
            if updated != new_text:
                new_text = updated
                if kind not in applied:
                    applied.append(kind)
        if not applied:
            continue
        patch: Dict[str, Any] = {"action": "edit", "shape_id": item["id"]}
        if item["slide_index"] is not None:
            patch["slide_index"] = item["slide_index"]
        patch["before"] = item["text"]
        patch["after"] = new_text
        patch["description"] = "一致性：" + "、".join(KIND_LABELS[kind] for kind in applied)
        patches.append(patch)
        kinds_applied.update(applied)
    return {"patches": patches, "objects_fixed": len(patches), "kinds_applied": sorted(kinds_applied)}


def _validate_issues(issues: Any) -> List[Dict[str, Any]]:
    if not isinstance(issues, (list, tuple)):
        raise ValueError("issues 必须是列表")
    for index, issue in enumerate(issues):
        if not isinstance(issue, dict):
            raise ValueError(f"issues 第 {index} 项不是对象")
    return list(issues)


# ---------- 公开 API ----------

def check_consistency(
    objects: List[Dict[str, Any]],
    *,
    is_protected: Optional[Callable[[Dict[str, Any]], bool]] = None,
    min_count: int = 2,
) -> Dict[str, Any]:
    """整稿一致性检查。

    objects 用 parse.parse_pptx 的 objects（只看 kind ∈ TEXT_KINDS 且有文本的对象）；
    is_protected(obj) 返回 True 的对象（页码/页脚/logo 等）跳过；min_count 是
    spacing_cjk_latin 两种写法各需达到的次数。

    返回 {"issues": [...], "stats": {...}, "score": 100 − 5·warn − 2·info（下限 0）}。
    issue 固定八个键：kind / severity("warn"|"info") / title / variants[{text, count, objects}] /
    suggested(str|None) / suggestion / objects(修复会动的对象 id) / samples[{id, text}]。
    issues 按 severity（warn 在前）再按待改处数降序，最多 MAX_ISSUES 条。
    """
    if isinstance(min_count, bool) or not isinstance(min_count, int) or min_count < 1:
        raise ValueError("min_count 必须是 ≥ 1 的整数")
    protected = _check_protected(is_protected)
    entries = _validate_objects(objects)
    items, skipped_long = _text_items(entries, protected)
    issues: List[Dict[str, Any]] = []
    issues += _check_term_case(items)
    issues += _check_punctuation_width(items)
    issues += _check_number_format(items)
    issues += _check_date_format(items)
    issues += _check_spacing(items, min_count)
    issues += _check_duplicate_punct(items)
    issues += _check_space_before_punct(items)
    issues += _check_quote_style(items)
    issues += _check_edge_whitespace(items)
    issues += _check_ellipsis(items)
    issues += _check_placeholders(items)
    issues.sort(key=lambda issue: (_SEVERITY_RANK[issue["severity"]], -issue["count"]))
    issues = issues[:MAX_ISSUES]
    warn = sum(1 for issue in issues if issue["severity"] == "warn")
    info = len(issues) - warn
    score = max(0, 100 - _SEVERITY_PENALTY["warn"] * warn - _SEVERITY_PENALTY["info"] * info)
    return {
        "issues": [_public_issue(issue) for issue in issues],
        "stats": {
            "objects": len(entries),
            "text_objects": len(items),
            "issues": len(issues),
            "skipped_long": skipped_long,
        },
        "score": score,
    }


def _public_issue(issue: Dict[str, Any]) -> Dict[str, Any]:
    return {
        "kind": issue["kind"],
        "severity": issue["severity"],
        "title": issue["title"],
        "variants": issue["variants"],
        "suggested": issue["suggested"],
        "suggestion": issue["suggestion"],
        "objects": issue["objects"],
        "samples": issue["samples"],
    }


def patches_for_issue(objects: List[Dict[str, Any]], issue: Dict[str, Any]) -> List[Dict[str, Any]]:
    """单个 issue → object 级 edit patch 列表（只动 issue.objects 里列的对象）。

    patch 形如 {"action": "edit", "shape_id", "slide_index", "before": 当前原文,
    "after": 修复后, "description": "一致性：…"}；新旧文本相同的对象不出 patch。
    number_format / date_format / spacing_cjk_latin / leftover_placeholder 返回 []。
    多个 issue 一起修请用 apply_fixes——同一批次里一个对象两条 edit 会冲突。
    """
    if not isinstance(issue, dict):
        raise ValueError("issue 必须是对象")
    return _compose(objects, [issue], None, strict=True)["patches"]


def apply_fixes(
    objects: List[Dict[str, Any]],
    issues: List[Dict[str, Any]],
    *,
    is_protected: Optional[Callable[[Dict[str, Any]], bool]] = None,
) -> Dict[str, Any]:
    """把所有可自动修复的 issue 合成每对象最多一条 edit patch。

    对每个受影响对象：从当前原文出发依次套用每条 issue 的修复规则，原文没变的不出
    patch，受保护对象跳过。不属于本模块的 issue 类型（如 lint）直接忽略。
    返回 {"patches": [...], "objects_fixed": n, "kinds_applied": [实际改动过文本的
    类型名, 排序]}；patches 最多 MAX_PATCHES 条，超出的对象留给下一轮
    （修完重新 check 再 apply）。
    """
    return _compose(objects, _validate_issues(issues), is_protected, strict=False)
