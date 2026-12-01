"""v0.7：三种交付格式导出——离线 HTML 幻灯片 / 长图 / Markdown 文稿。

渲染页图（PNG bytes）+ 解析后的文稿结构 → 纯内存生成，不落盘、不起进程、
不依赖 LibreOffice；也不 import edits/agent（避免循环依赖）。wiring 层负责
准备输入并把产物写出/作为响应返回。

- build_html_slideshow：单文件离线放映页（base64 内嵌；键盘/点击翻页、备注
  面板、缩略图总览、hash 路由）。超宽页自动降采样；内嵌总量超限则从最大的
  页起逐页转 JPEG(q=88)，直到达标；
- build_long_image：竖向或网格拼接成一张 PNG（透明像素按背景色压平）；
- build_markdown：文稿结构 → GFM Markdown（标题/段落/项目符号/表格/图片/
  图表占位/备注）。

安全契约：用户文本进 HTML 一律 html.escape，且只落在 HTML 文本/属性里——
内嵌脚本不拼接任何用户数据（标题、备注都从 DOM 读）；Markdown 只做行首
控制符的最小转义。
"""
from __future__ import annotations

import base64
import html
import io
import re
from typing import Any, Dict, List, Tuple

from PIL import Image

PNG_DATA_URL = "data:image/png;base64,"
JPEG_DATA_URL = "data:image/jpeg;base64,"
JPEG_QUALITY = 88                 # 超限时的降级编码质量（规格约定）
_MB = 1024 * 1024
_PNG_MODES = ("1", "L", "LA", "RGB", "RGBA")   # resize 前允许直通的 PNG 模式（P 走调色板插值，先升真彩）

_THEMES = {
    "dark": ":root{color-scheme:dark;--bg:#111214;--fg:#e8eaed;--muted:#9aa0a6;--accent:#4c8dff;"
            "--border:#2a2f3a;--panel:rgba(18,20,22,.96);--badge-bg:#b45309;--badge-fg:#fff7ed;"
            "--shadow:0 12px 40px rgba(0,0,0,.55)}",
    "light": ":root{color-scheme:light;--bg:#f3f4f6;--fg:#1f2329;--muted:#646a73;--accent:#1d4ed8;"
             "--border:#d9dce1;--panel:rgba(255,255,255,.96);--badge-bg:#d97706;--badge-fg:#fff7ed;"
             "--shadow:0 12px 40px rgba(0,0,0,.12)}",
}

_PLACEHOLDER_RE = re.compile(r"\{\{([A-Z_]+)\}\}")
_BG_RE = re.compile(r"^#[0-9a-fA-F]{6}$")
_HTML_TAG_RE = re.compile(r"<(?=[A-Za-z!/?])")
# 行首 Markdown 控制符：ATX 标题 / 列表或分割线 / 引用 / setext 下划线 / 有序列表
_LINE_START_RE = re.compile(r"^ {0,3}(?:#{1,6}(?=\s|$)|-(?=-|\s|$)|>|=+(?=\s|$)|\d+\.(?=\s|$))")


def _check_positive_int(func: str, name: str, value: Any) -> None:
    if not isinstance(value, int) or isinstance(value, bool) or value < 1:
        raise ValueError(f"{func}：{name} 必须是正整数（收到 {value!r}）")


def _text(value: Any) -> str:
    return "" if value is None else str(value).replace("\x00", "")


def _int(value: Any, default: int) -> int:
    if isinstance(value, int) and not isinstance(value, bool):
        return value
    return default


def _as_list(value: Any) -> List[Any]:
    return list(value) if isinstance(value, (list, tuple)) else []


def _as_bytes(value: Any, func: str, label: str) -> bytes:
    if isinstance(value, (bytes, bytearray, memoryview)) and len(value):
        return bytes(value)
    raise ValueError(f"{func}：{label}不是字节数据")


def _peek_size(data: bytes, func: str, label: str) -> Tuple[int, int]:
    """只读图片头拿尺寸（不解码像素），坏图/超巨图在此拦下。"""
    try:
        with Image.open(io.BytesIO(data)) as img:
            return img.size
    except Exception as exc:
        raise ValueError(f"{func}：{label}不是可识别的图片") from exc


def _load_image(data: bytes, func: str, label: str) -> Image.Image:
    """完整解码（文件头正常但数据截断的图只能在这里暴露）。"""
    try:
        img = Image.open(io.BytesIO(data))
        img.load()
    except Exception as exc:
        raise ValueError(f"{func}：{label}不是可识别的图片") from exc
    return img


def _has_alpha(img: Image.Image) -> bool:
    return "A" in img.mode or "a" in img.mode or (img.mode == "P" and "transparency" in img.info)


def _flatten(img: Image.Image, bg: Tuple[int, int, int]) -> Image.Image:
    """透明像素按背景色压平成 RGB（JPEG 与拼接连图都不带 alpha）。"""
    if img.mode == "RGB":
        return img
    if not _has_alpha(img):
        return img.convert("RGB")
    rgba = img.convert("RGBA")
    canvas = Image.new("RGB", img.size, bg)
    canvas.paste(rgba, mask=rgba.getchannel("A"))
    return canvas


def _resize(img: Image.Image, size: Tuple[int, int]) -> Image.Image:
    if img.mode == "P":
        img = img.convert("RGBA" if _has_alpha(img) else "RGB")
    elif img.mode not in _PNG_MODES:
        img = _flatten(img, (255, 255, 255))
    return img.resize(size, Image.LANCZOS)


def _encode_png(img: Image.Image) -> bytes:
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def _fill(template: str, values: Dict[str, str]) -> str:
    """单遍占位符替换：替换进去的用户文本即使含 {{X}} 也不会被二次展开。"""
    def replace(match: re.Match[str]) -> str:
        key = match.group(1)
        if key not in values:
            raise KeyError(key)
        return values[key]

    return _PLACEHOLDER_RE.sub(replace, template)


# ---------- 1. 离线 HTML 幻灯片 ----------

def _downscale_png(data: bytes, max_width_px: int, func: str, label: str) -> bytes:
    img = _load_image(data, func, label)
    height = max(1, round(img.height * max_width_px / img.width))
    return _encode_png(_resize(img, (max_width_px, height)))


def _jpeg_bytes(data: bytes, func: str, label: str) -> bytes:
    flat = _flatten(_load_image(data, func, label), (255, 255, 255))
    buf = io.BytesIO()
    flat.save(buf, "JPEG", quality=JPEG_QUALITY, optimize=True)
    return buf.getvalue()


def _fit_size_limit(items: List[Dict[str, Any]], limit: int, max_total_mb: int) -> None:
    """内嵌总量（base64 后字节数）超限时，从最大的页起逐页转 JPEG 直到达标。"""
    total = sum(len(item["url"]) for item in items)
    order = sorted(range(len(items)), key=lambda k: len(items[k]["url"]), reverse=True)
    for k in order:
        if total <= limit:
            return
        item = items[k]
        label = f"第 {k + 1} 页 png "
        url = JPEG_DATA_URL + base64.b64encode(_jpeg_bytes(item["raw"], "build_html_slideshow", label)).decode("ascii")
        if len(url) >= len(item["url"]):
            continue   # 小图/纯色图转 JPEG 反而更大，保留 PNG
        total -= len(item["url"]) - len(url)
        item["url"] = url
    if total > limit:
        raise ValueError(
            f"build_html_slideshow：全部页面转为 JPEG 后仍超过 max_total_mb={max_total_mb} MB"
            f"（约 {total / _MB:.1f} MB），请调低 max_width_px 或调高 max_total_mb"
        )


def build_html_slideshow(
    pages: List[Dict[str, Any]],
    *,
    title: str,
    theme: str = "dark",
    max_width_px: int = 1600,
    max_total_mb: int = 60,
) -> str:
    """渲染页图 → 单文件离线 HTML 放映页（字符串，调用方自行 .encode("utf-8")）。

    pages 每项 {"png": bytes, "notes": str, "title": str, "index": int, "hidden": bool}，
    列表顺序即放映顺序：hash #p=n 与 n / total 计数按 1-based 位置计（index 仅透传）。
    - 宽于 max_width_px 的页 LANCZOS 降采样后重编码 PNG，其余页原字节内嵌；
    - 内嵌总量（base64 后字节数，1 MB = 1024²）超过 max_total_mb 时逐页转 JPEG；
    - 隐藏页照常内嵌并打「已隐藏」标，放映时默认跳过，hash 直指时才显示。
    theme 取 dark / light（大小写不敏感）。
    """
    if not isinstance(pages, (list, tuple)) or not pages:
        raise ValueError("build_html_slideshow：pages 不能为空")
    theme_name = _text(theme).strip().lower()
    if theme_name not in _THEMES:
        raise ValueError(f"build_html_slideshow：theme 只支持 dark 或 light（收到 {theme!r}）")
    _check_positive_int("build_html_slideshow", "max_width_px", max_width_px)
    _check_positive_int("build_html_slideshow", "max_total_mb", max_total_mb)
    deck_title = _text(title).strip() or "演示文稿"

    items: List[Dict[str, Any]] = []
    for position, page in enumerate(pages, start=1):
        if not isinstance(page, dict):
            raise ValueError(f"build_html_slideshow：第 {position} 页不是对象")
        label = f"第 {position} 页 png "
        raw = _as_bytes(page.get("png"), "build_html_slideshow", label)
        width, _height = _peek_size(raw, "build_html_slideshow", label)
        if width > max_width_px:
            raw = _downscale_png(raw, max_width_px, "build_html_slideshow", label)
        items.append({"raw": raw, "url": PNG_DATA_URL + base64.b64encode(raw).decode("ascii")})
    _fit_size_limit(items, max_total_mb * _MB, max_total_mb)

    # 首屏落在第一个非隐藏页（无 JS 也能看到内容）
    start = next((k for k, page in enumerate(pages) if not page.get("hidden")), 0)
    sections: List[str] = []
    for position, (page, item) in enumerate(zip(pages, items), start=1):
        page_title = _text(page.get("title"))
        hidden = bool(page.get("hidden"))
        alt = f"第 {position} 页" + (f"：{page_title}" if page_title else "") + ("（已隐藏）" if hidden else "")
        active = position == start + 1
        sections.append(
            '<section class="page' + (" is-active" if active else "")
            + '" data-index="' + str(position - 1)
            + '" data-title="' + html.escape(page_title, quote=True)
            + '" data-hidden="' + str(hidden).lower()
            + '" aria-hidden="' + str(not active).lower() + '">'
            + '<img src="' + item["url"] + '" alt="' + html.escape(alt, quote=True) + '">'
            + ('<span class="badge-hidden">已隐藏</span>' if hidden else "")
            + '<div class="notes-src" hidden>' + html.escape(_text(page.get("notes"))) + "</div>"
            + "</section>"
        )
    return _fill(_HTML_TEMPLATE, {
        "TITLE": html.escape(deck_title, quote=True),
        "PALETTE": _THEMES[theme_name],
        "PAGES": "\n".join(sections),
        "TOTAL": str(len(items)),
        "COUNTER": f"{start + 1} / {len(items)}",
        "PROGRESS": f"{(start + 1) / len(items) * 100:.2f}",
    })


# ---------- 2. 长图 ----------

def build_long_image(
    images: List[bytes],
    *,
    gap_px: int = 24,
    bg: str = "#111111",
    columns: int = 1,
    max_width_px: int = 1600,
) -> bytes:
    """多张页图竖向（columns=1）或按行优先网格拼成一张 RGB PNG。

    每列等宽 = min(max_width_px, 最宽源图宽)，各图等比缩到列宽（小图会放大）；
    行高取该行最高者，图在行内顶对齐；透明像素按 bg（#RRGGBB）压平。
    画布像素超过 Pillow 两倍 MAX_IMAGE_PIXELS 时拒绝（再大内存和浏览器都吃不消）。
    """
    if not isinstance(images, (list, tuple)) or not images:
        raise ValueError("build_long_image：images 不能为空")
    if not isinstance(columns, int) or isinstance(columns, bool) or columns < 1:
        raise ValueError(f"build_long_image：columns 必须 ≥ 1（收到 {columns!r}）")
    if not isinstance(gap_px, int) or isinstance(gap_px, bool) or gap_px < 0:
        raise ValueError(f"build_long_image：gap_px 不能为负（收到 {gap_px!r}）")
    bg_value = _text(bg).strip()
    if not _BG_RE.match(bg_value):
        raise ValueError(f"build_long_image：bg 必须是 #RRGGBB 格式（收到 {bg!r}）")
    _check_positive_int("build_long_image", "max_width_px", max_width_px)
    bg_rgb = tuple(int(bg_value[i:i + 2], 16) for i in (1, 3, 5))

    sources: List[Image.Image] = []
    for position, value in enumerate(images, start=1):
        label = f"第 {position} 张图片 "
        sources.append(_load_image(_as_bytes(value, "build_long_image", label), "build_long_image", label))

    column_width = min(max_width_px, max(img.width for img in sources))
    columns = min(columns, len(sources))
    scaled = [
        img if img.width == column_width
        else _resize(img, (column_width, max(1, round(img.height * column_width / img.width))))
        for img in sources
    ]
    rows = [scaled[k:k + columns] for k in range(0, len(scaled), columns)]
    row_heights = [max(img.height for img in row) for row in rows]
    canvas_w = column_width * columns + gap_px * (columns - 1)
    canvas_h = sum(row_heights) + gap_px * (len(rows) - 1)
    pixel_cap = Image.MAX_IMAGE_PIXELS * 2 if Image.MAX_IMAGE_PIXELS else None
    if pixel_cap and canvas_w * canvas_h > pixel_cap:
        raise ValueError(
            f"build_long_image：拼接连图 {canvas_w}×{canvas_h} 像素过大，"
            "请减少页数、降低 max_width_px 或增加 columns"
        )
    canvas = Image.new("RGB", (canvas_w, canvas_h), bg_rgb)
    y = 0
    for row, row_height in zip(rows, row_heights):
        x = 0
        for img in row:
            canvas.paste(_flatten(img, bg_rgb), (x, y))
            x += column_width + gap_px
        y += row_height + gap_px
    return _encode_png(canvas)


# ---------- 3. Markdown 文稿 ----------

def _escape_line(line: str) -> str:
    """行首 Markdown 控制符最小转义；疑似 HTML 标签开头的 < 也转义（防渲染器放行原始 HTML）。"""
    line = _HTML_TAG_RE.sub(r"\\<", line)
    match = _LINE_START_RE.match(line)
    if match is None:
        return line
    token = match.group(0)
    indent = token[: len(token) - len(token.lstrip(" "))]
    token = token.lstrip(" ")
    cut = match.start() + len(indent) + (len(token) - 1 if token[0].isdigit() else 0)
    return line[:cut] + "\\" + line[cut:]


def _inline(value: Any) -> str:
    """多行文本压成单行 + 行首转义（标题、项目符号、表格单元格共用）。"""
    return _escape_line(" ".join(_text(value).split()))


def _paragraph_lines(value: Any) -> List[str]:
    lines = [_escape_line(line).rstrip() for line in _text(value).replace("\r\n", "\n").replace("\r", "\n").split("\n")]
    while lines and not lines[0]:
        lines.pop(0)
    while lines and not lines[-1]:
        lines.pop()
    return lines


def _code_span(text: str) -> str:
    """反引号代码片段：内容含 ` 时按 CommonMark 规则加长围栏。"""
    runs = re.findall(r"`+", text)
    fence = "`" * (max((len(run) for run in runs), default=0) + 1)
    pad = " " if text.startswith("`") or text.endswith("`") else ""
    return fence + pad + text + pad + fence


def _table_block(block: Dict[str, Any]) -> str:
    header = [_inline(cell).replace("|", "\\|") for cell in _as_list(block.get("header"))]
    rows = [[_inline(cell).replace("|", "\\|") for cell in _as_list(row)] for row in _as_list(block.get("rows"))]
    width = max([len(header)] + [len(row) for row in rows] + [2])
    header = header + [""] * (width - len(header))
    cells = [cell or f"列{k + 1}" for k, cell in enumerate(header)]
    lines = ["| " + " | ".join(cells) + " |", "| " + " | ".join(["---"] * width) + " |"]
    for row in rows:
        lines.append("| " + " | ".join(row + [""] * (width - len(row))) + " |")
    return "\n".join(lines)


def _render_blocks(
    blocks: List[Any], number: int, picture: Dict[str, int], position: int
) -> List[Tuple[str, str]]:
    """blocks → [(kind, text)]，kind ∈ {block, bullet}；相邻 bullet 由调用方并成一个列表。"""
    parts: List[Tuple[str, str]] = []
    for block in blocks:
        if not isinstance(block, dict):
            raise ValueError(f"build_markdown：第 {position} 页 blocks 含非对象项")
        kind = str(block.get("type") or "")
        if kind == "heading":
            text = _inline(block.get("text"))
            if text:
                level = min(2 + min(max(_int(block.get("level"), 1), 1), 6), 6)
                parts.append(("block", "#" * level + " " + text))
        elif kind == "paragraph":
            lines = _paragraph_lines(block.get("text"))
            if lines:
                parts.append(("block", "\n".join(lines)))
        elif kind == "bullet":
            text = _inline(block.get("text"))
            if text:
                parts.append(("bullet", "  " * min(max(_int(block.get("level"), 0), 0), 8) + "- " + text))
        elif kind == "table":
            parts.append(("block", _table_block(block)))
        elif kind == "picture":
            picture["count"] += 1
            alt = _inline(block.get("alt")).replace("[", "\\[").replace("]", "\\]") or "图片"
            parts.append(("block", f"![{alt}](slide-{number}-image-{picture['count']})"))
        elif kind == "chart":
            parts.append(("block", _code_span("图表：" + (_inline(block.get("title")) or "未命名"))))
        elif kind == "group":
            parts.extend(_render_blocks(_as_list(block.get("children")), number, picture, position))
    return parts


def build_markdown(doc: Dict[str, Any]) -> str:
    """文稿结构 → GFM Markdown（字符串，调用方自行 .encode("utf-8")）。

    doc = {"title", "author"?, "slides": [{"index", "title", "hidden", "notes", "blocks"}]}，
    blocks 见模块说明（group 递归）。页码 n = index + 1（index 非法/缺失时取列表位置），
    图片引用写成 slide-{n}-image-{k}（k 为该页第几张图），由 wiring 层导出同名文件。
    """
    if not isinstance(doc, dict) or not isinstance(doc.get("slides"), (list, tuple)) or not doc["slides"]:
        raise ValueError("build_markdown：slides 不能为空")
    if doc.get("title") is None:
        raise ValueError("build_markdown：doc 缺少 title")
    chunks: List[str] = ["# " + (_inline(doc["title"]) or "无标题")]
    author = _inline(doc.get("author"))
    if author:
        chunks.append("> 作者：" + author)

    for position, slide in enumerate(doc["slides"], start=1):
        if not isinstance(slide, dict):
            raise ValueError(f"build_markdown：第 {position} 页不是对象")
        index = _int(slide.get("index"), -1)
        number = index + 1 if index >= 0 else position
        head = [f"## {number}. " + (_inline(slide.get("title")) or "无标题")]
        if slide.get("hidden"):
            head.append("> （已隐藏）")
        body: List[Tuple[bool, List[str]]] = []
        for kind, text in _render_blocks(_as_list(slide.get("blocks")), number, {"count": 0}, position):
            is_bullet = kind == "bullet"
            if is_bullet and body and body[-1][0]:
                body[-1][1].append(text)
            else:
                body.append((is_bullet, [text]))
        sections = ["\n".join(head)] + ["\n".join(lines) for _, lines in body]
        note_lines = _paragraph_lines(slide.get("notes"))
        if note_lines:
            sections.append("\n".join(["> **备注**："] + ["> " + line if line else ">" for line in note_lines]))
        chunks.append("\n\n".join(sections))
    return "\n\n".join(chunks) + "\n"


# ---------- HTML 模板（CSS/JS 含大量引号与反斜杠：raw 字符串 + {{占位符}} 单遍替换） ----------

_HTML_TEMPLATE = r"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'; script-src 'unsafe-inline'">
<title>{{TITLE}}</title>
<style>
{{PALETTE}}
*{box-sizing:border-box}
html,body{height:100%}
body{margin:0;height:100vh;height:100dvh;display:flex;flex-direction:column;overflow:hidden;background:var(--bg);color:var(--fg);font:14px/1.5 -apple-system,BlinkMacSystemFont,"PingFang SC","Microsoft YaHei","Segoe UI",sans-serif}
[hidden]{display:none !important}
.sr-only{position:absolute;width:1px;height:1px;margin:-1px;padding:0;overflow:hidden;clip:rect(0 0 0 0);white-space:nowrap;border:0}
button{font:inherit;color:var(--fg);background:transparent;border:1px solid var(--border);border-radius:6px;padding:4px 10px;cursor:pointer}
button:hover{border-color:var(--accent);color:var(--accent)}
button[aria-pressed="true"]{border-color:var(--accent);color:var(--accent)}
:focus-visible{outline:2px solid var(--accent);outline-offset:2px}
.toolbar{display:flex;align-items:center;gap:8px;padding:8px 16px;background:var(--panel);border-bottom:1px solid var(--border)}
.toolbar h1{margin:0;font-size:15px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:45vw}
.toolbar .spacer{flex:1}
.stage{position:relative;flex:1;min-width:0;min-height:0;display:flex;padding:16px 64px}
.page{display:none}
.page.is-active{flex:1;min-width:0;min-height:0;display:flex;align-items:center;justify-content:center;position:relative}
.page img{display:block;max-width:100%;max-height:100%;min-width:0;min-height:0;width:auto;height:auto;background:#fff;border-radius:4px;box-shadow:var(--shadow);user-select:none;-webkit-user-drag:none}
html.hash-start .page,html.hash-start .page.is-active{display:none}
.badge-hidden{position:absolute;top:12px;right:52px;background:var(--badge-bg);color:var(--badge-fg);font-size:12px;line-height:1.5;padding:2px 8px;border-radius:999px;pointer-events:none}
.nav{position:absolute;top:50%;width:40px;height:64px;transform:translateY(-50%);font-size:30px;line-height:1;color:var(--muted);border-color:transparent}
.nav:hover{color:var(--accent);background:var(--bg)}
.nav.prev{left:10px}
.nav.next{right:10px}
.notes-panel{max-height:34vh;overflow:auto;padding:10px 20px 12px;background:var(--panel);border-top:1px solid var(--border)}
.notes-panel h2{margin:0 0 4px;font-size:13px;font-weight:600;color:var(--muted)}
.notes-panel .body{white-space:pre-wrap;line-height:1.7;font-size:15px}
.footer{display:flex;align-items:center;gap:14px;padding:6px 16px 8px;background:var(--panel);border-top:1px solid var(--border)}
.progress{flex:1;height:4px;background:var(--border);border-radius:2px;overflow:hidden}
.progress-fill{height:100%;width:0;background:var(--accent)}
.counter{min-width:64px;text-align:right;font-variant-numeric:tabular-nums;color:var(--muted)}
.hint{color:var(--muted);font-size:12px;white-space:nowrap}
.overlay{position:fixed;inset:0;z-index:20;display:flex;flex-direction:column;background:var(--bg)}
.overlay-bar{display:flex;align-items:center;gap:12px;padding:10px 16px;background:var(--panel);border-bottom:1px solid var(--border)}
.overlay-bar .muted{flex:1;color:var(--muted);font-size:12px}
.grid-list{flex:1;overflow:auto;padding:16px;display:grid;grid-template-columns:repeat(auto-fill,minmax(200px,1fr));gap:12px;align-content:start}
.thumb{position:relative;display:block;padding:0;border:2px solid var(--border);border-radius:6px;overflow:hidden;background:#fff}
.thumb img{display:block;width:100%;height:auto}
.thumb .num{position:absolute;left:6px;bottom:6px;background:rgba(0,0,0,.65);color:#fff;font-size:12px;line-height:1.5;padding:0 6px;border-radius:4px}
.thumb .badge{position:absolute;top:6px;right:6px;background:var(--badge-bg);color:var(--badge-fg);font-size:12px;line-height:1.5;padding:0 8px;border-radius:999px}
.thumb.is-current{border-color:var(--accent)}
.thumb.is-hidden img{opacity:.55}
.help-list{padding:16px 24px;columns:2 320px;column-gap:40px;font-size:14px;line-height:2.2}
kbd{display:inline-block;min-width:1.6em;text-align:center;padding:0 6px;border:1px solid var(--border);border-bottom-width:2px;border-radius:4px;background:var(--bg);font:inherit;font-size:12px}
@media (max-width:720px){.stage{padding:12px 44px}.toolbar h1{max-width:40vw}.hint{display:none}.nav{width:32px;height:48px}.help-list{columns:1}}
@media (prefers-reduced-motion:no-preference){.progress-fill{transition:width .25s ease}}
@media print{.toolbar,.nav,.footer,.notes-panel,.overlay,.badge-hidden{display:none !important}body{height:auto;overflow:visible;display:block;background:#fff}.stage{display:block;padding:0}.page,.page.is-active{display:flex !important;break-inside:avoid}.page+.page{break-before:page}.page img{max-width:100%;max-height:96vh;box-shadow:none}}
</style>
<script>if(/^#p=\d+/.test(location.hash))document.documentElement.classList.add("hash-start");</script>
</head>
<body>
<header class="toolbar">
  <h1 id="deck-title">{{TITLE}}</h1>
  <span class="spacer"></span>
  <button type="button" id="btn-notes" aria-pressed="false" aria-keyshortcuts="N" title="演讲者备注（N）">备注</button>
  <button type="button" id="btn-grid" aria-pressed="false" aria-keyshortcuts="T" title="缩略图总览（T）">总览</button>
  <button type="button" id="btn-fullscreen" aria-pressed="false" aria-keyshortcuts="F" title="全屏（F）">全屏</button>
  <button type="button" id="btn-help" aria-pressed="false" aria-keyshortcuts="?" title="快捷键（?）">帮助</button>
</header>
<main class="stage" id="stage">
{{PAGES}}
<button type="button" class="nav prev" id="btn-prev" aria-label="上一页" title="上一页（←）">‹</button>
<button type="button" class="nav next" id="btn-next" aria-label="下一页" title="下一页（→）">›</button>
</main>
<aside class="notes-panel" id="notes" hidden aria-label="演讲者备注">
  <h2 id="note-title"></h2>
  <div class="body" id="note-body"></div>
</aside>
<footer class="footer">
  <div class="progress" id="progress" role="progressbar" aria-label="放映进度" aria-valuemin="1" aria-valuemax="{{TOTAL}}" aria-valuenow="1"><div class="progress-fill" id="progress-fill" style="width:{{PROGRESS}}%"></div></div>
  <span class="counter" id="counter">{{COUNTER}}</span>
  <span class="hint">← → 或空格翻页 · N 备注 · T 总览 · F 全屏 · ? 帮助</span>
</footer>
<div class="sr-only" aria-live="polite" id="live"></div>
<div class="overlay" id="grid" hidden role="dialog" aria-label="页面总览">
  <header class="overlay-bar"><strong>页面总览</strong><span class="muted">点击缩略图跳转 · T 或 Esc 关闭</span><button type="button" id="btn-close-grid">关闭</button></header>
  <div class="grid-list" id="grid-list"></div>
</div>
<div class="overlay" id="help" hidden role="dialog" aria-labelledby="help-title">
  <header class="overlay-bar"><strong id="help-title">快捷键</strong><button type="button" id="btn-close-help">关闭</button></header>
  <div class="help-list">
    <div><kbd>←</kbd> <kbd>PageUp</kbd> 上一页，<kbd>→</kbd> <kbd>空格</kbd> <kbd>PageDown</kbd> 下一页</div>
    <div><kbd>Home</kbd> 首页，<kbd>End</kbd> 末页</div>
    <div>点击画面左半 / 右半：上一页 / 下一页</div>
    <div><kbd>N</kbd> 演讲者备注 · <kbd>T</kbd> 缩略图总览</div>
    <div><kbd>F</kbd> 全屏 · <kbd>?</kbd> 本帮助 · <kbd>Esc</kbd> 关闭浮层</div>
    <div>隐藏页在翻页时自动跳过；地址栏 #p=页码 可直达任意页。</div>
  </div>
</div>
<script>
(function () {
  "use strict";
  const root = document.documentElement;
  const pages = Array.from(document.querySelectorAll(".page"));
  const total = pages.length;
  const stage = document.getElementById("stage");
  const progress = document.getElementById("progress");
  const fill = document.getElementById("progress-fill");
  const counter = document.getElementById("counter");
  const live = document.getElementById("live");
  const notesPanel = document.getElementById("notes");
  const noteTitle = document.getElementById("note-title");
  const noteBody = document.getElementById("note-body");
  const grid = document.getElementById("grid");
  const help = document.getElementById("help");
  const deckTitle = document.getElementById("deck-title").textContent;
  let current = 0;
  let gridBuilt = false;

  // 鼠标点击按钮后释放焦点，空格/方向键继续走全局翻页；键盘激活则保留焦点
  function wire(id, handler) {
    const button = document.getElementById(id);
    button.addEventListener("click", function (event) {
      handler(event);
      if (event.detail > 0) button.blur();
    });
    return button;
  }
  const btnPrev = wire("btn-prev", function () { step(-1); });
  const btnNext = wire("btn-next", function () { step(1); });
  const btnNotes = wire("btn-notes", toggleNotes);
  const btnGrid = wire("btn-grid", function () { setGrid(grid.hidden); });
  wire("btn-close-grid", function () { setGrid(false); });
  const btnFullscreen = wire("btn-fullscreen", toggleFullscreen);
  const btnHelp = wire("btn-help", function () { setHelp(help.hidden); });
  wire("btn-close-help", function () { setHelp(false); });

  function isHidden(i) { return pages[i].getAttribute("data-hidden") === "true"; }
  function pageTitle(i) { return pages[i].getAttribute("data-title") || ""; }
  function setPressed(button, on) { button.setAttribute("aria-pressed", on ? "true" : "false"); }

  // 隐藏页默认跳过；整稿都隐藏时退化为全部可翻，避免卡死
  function navigable() {
    const list = [];
    for (let i = 0; i < total; i++) if (!isHidden(i)) list.push(i);
    return list.length ? list : pages.map(function (_, i) { return i; });
  }
  function hashPage() {
    const match = /^#p=(\d+)/.exec(location.hash);
    return match ? parseInt(match[1], 10) : NaN;
  }
  // 预解码相邻页，翻页零等待
  function warm(i) {
    if (i < 0 || i >= total) return;
    const img = pages[i].querySelector("img");
    if (img && typeof img.decode === "function") img.decode().catch(function () {});
  }
  function markThumb() {
    if (!gridBuilt) return;
    let active = null;
    grid.querySelectorAll(".thumb").forEach(function (node) {
      const on = Number(node.getAttribute("data-index")) === current;
      node.classList.toggle("is-current", on);
      if (on) active = node;
    });
    if (active && !grid.hidden) active.scrollIntoView({ block: "nearest" });
  }

  function goTo(page, updateHash) {
    const index = Math.max(0, Math.min(total - 1, page - 1));
    current = index;
    pages.forEach(function (node, i) {
      const on = i === index;
      node.classList.toggle("is-active", on);
      node.setAttribute("aria-hidden", on ? "false" : "true");
    });
    const n = index + 1;
    const title = pageTitle(index);
    counter.textContent = n + " / " + total;
    progress.setAttribute("aria-valuenow", String(n));
    fill.style.width = (n / total * 100).toFixed(2) + "%";
    noteTitle.textContent = "第 " + n + " 页" + (title ? "：" + title : "");
    const source = pages[index].querySelector(".notes-src");
    const note = source ? source.textContent : "";
    noteBody.textContent = note.trim() ? note : "（本页无备注）";
    live.textContent = "第 " + n + " 页，共 " + total + " 页" + (title ? "：" + title : "") + (isHidden(index) ? "（已隐藏）" : "");
    document.title = (title ? title + " · " : "") + deckTitle;
    markThumb();
    if (updateHash && hashPage() !== n) {
      try { history.replaceState(null, "", "#p=" + n); } catch (e) { location.replace("#p=" + n); }
    }
    warm(index - 1);
    warm(index + 1);
  }
  function step(delta) {
    const list = navigable();
    let target = null;
    if (delta > 0) { for (const i of list) { if (i > current) { target = i; break; } } }
    else { for (const i of list) { if (i < current) target = i; } }
    if (target !== null) goTo(target + 1, true);
  }
  function toFirst() { const list = navigable(); goTo(list[0] + 1, true); }
  function toLast() { const list = navigable(); goTo(list[list.length - 1] + 1, true); }

  function toggleNotes() {
    notesPanel.hidden = !notesPanel.hidden;
    setPressed(btnNotes, !notesPanel.hidden);
  }
  function toggleFullscreen() {
    const request = root.requestFullscreen || root.webkitRequestFullscreen;
    if (document.fullscreenElement) { document.exitFullscreen(); }
    else if (request) {
      const pending = request.call(root);
      if (pending && pending.catch) pending.catch(function () {});
    }
  }
  document.addEventListener("fullscreenchange", function () {
    const on = Boolean(document.fullscreenElement);
    btnFullscreen.textContent = on ? "退出全屏" : "全屏";
    setPressed(btnFullscreen, on);
  });

  // 缩略图在首次打开时从各页 <img> 克隆：data URL 在文件里只存一份
  function buildGrid() {
    const fragment = document.createDocumentFragment();
    pages.forEach(function (node, i) {
      const thumb = document.createElement("button");
      thumb.type = "button";
      thumb.className = "thumb" + (isHidden(i) ? " is-hidden" : "");
      thumb.setAttribute("data-index", String(i));
      thumb.setAttribute("aria-label", "跳到第 " + (i + 1) + " 页" + (isHidden(i) ? "（已隐藏）" : ""));
      const img = node.querySelector("img").cloneNode(false);
      img.alt = "";
      img.setAttribute("decoding", "async");
      const num = document.createElement("span");
      num.className = "num";
      num.textContent = String(i + 1);
      thumb.appendChild(img);
      thumb.appendChild(num);
      if (isHidden(i)) {
        const badge = document.createElement("span");
        badge.className = "badge";
        badge.textContent = "已隐藏";
        thumb.appendChild(badge);
      }
      thumb.addEventListener("click", function () { goTo(i + 1, true); setGrid(false); });
      fragment.appendChild(thumb);
    });
    document.getElementById("grid-list").appendChild(fragment);
    gridBuilt = true;
  }
  function setGrid(open) {
    if (open && !gridBuilt) buildGrid();
    if (!open && grid.contains(document.activeElement)) btnGrid.focus();
    grid.hidden = !open;
    setPressed(btnGrid, open);
    markThumb();
  }
  function setHelp(open) {
    if (!open && help.contains(document.activeElement)) btnHelp.focus();
    help.hidden = !open;
    setPressed(btnHelp, open);
  }
  function closeOverlays() {
    if (!grid.hidden) setGrid(false);
    if (!help.hidden) setHelp(false);
  }

  stage.addEventListener("click", function (event) {
    if (event.target.closest("button, a")) return;
    const rect = stage.getBoundingClientRect();
    step(event.clientX - rect.left < rect.width / 2 ? -1 : 1);
  });

  document.addEventListener("keydown", function (event) {
    if (event.metaKey || event.ctrlKey || event.altKey) return;
    const node = event.target;
    if (node && node.closest && node.closest("input, textarea, select, [contenteditable]")) return;
    // 焦点在按钮上时，空格/回车交给按钮本身，避免一次按键触发两次
    if (node && node.closest && node.closest("button") && (event.key === " " || event.key === "Enter")) return;
    const key = event.key;
    if (key === "ArrowRight" || key === " " || key === "PageDown") { event.preventDefault(); step(1); }
    else if (key === "ArrowLeft" || key === "PageUp") { event.preventDefault(); step(-1); }
    else if (key === "Home") { event.preventDefault(); toFirst(); }
    else if (key === "End") { event.preventDefault(); toLast(); }
    else if (key === "n" || key === "N") toggleNotes();
    else if (key === "f" || key === "F") toggleFullscreen();
    else if (key === "t" || key === "T") setGrid(grid.hidden);
    else if (key === "?" || key === "h" || key === "H") setHelp(help.hidden);
    else if (key === "Escape") closeOverlays();
  });

  window.addEventListener("hashchange", function () {
    const page = hashPage();
    if (!isNaN(page)) goTo(page, false);
  });

  const start = hashPage();
  goTo(isNaN(start) ? navigable()[0] + 1 : start, false);
  root.classList.remove("hash-start");
})();
</script>
</body>
</html>
"""
