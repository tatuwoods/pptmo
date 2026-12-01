"""v0.7：三种交付格式导出 —— 离线 HTML 幻灯片 / 长图 / Markdown 文稿。

全部在内存里跑：PNG 用 Pillow 现场生成，不依赖 LibreOffice / 渲染目录。
"""
from __future__ import annotations

import base64
import io
import random
import re

import pytest
from PIL import Image

from services import exports

_DATA_URL_RE = re.compile(r'src="data:image/(png|jpeg);base64,([A-Za-z0-9+/=]+)"')


def _png(width: int, height: int, color=(200, 30, 30), mode: str = "RGB") -> bytes:
    buf = io.BytesIO()
    Image.new(mode, (width, height), color).save(buf, "PNG")
    return buf.getvalue()


def _noise_png(width: int, height: int, seed: int = 1) -> bytes:
    """随机噪点图：PNG 压不动，用来触发体积上限（500×500 ≈ 750 KB，JPEG ≈ 200 KB）。"""
    rng = random.Random(seed)
    img = Image.frombytes("RGB", (width, height), rng.randbytes(width * height * 3))
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def _page(png: bytes, title: str = "", notes: str = "", hidden: bool = False, index: int = 0) -> dict:
    return {"png": png, "title": title, "notes": notes, "hidden": hidden, "index": index}


def _data_urls(document: str):
    return [("image/" + mime, base64.b64decode(payload)) for mime, payload in _DATA_URL_RE.findall(document)]


def _payload_lengths(document: str):
    return [len(payload) for _, payload in _DATA_URL_RE.findall(document)]


def _css(document: str) -> str:
    return re.search(r"<style>(.*?)</style>", document, re.S).group(1)


# ---------- 1. HTML 幻灯片 ----------


class TestHtmlSlideshow:
    def test_embeds_every_page_as_base64_data_url(self):
        pages = [_png(40, 30, (10, 20, 30)), _png(50, 30, (40, 50, 60)), _png(60, 30, (70, 80, 90))]
        document = exports.build_html_slideshow([_page(p, index=k) for k, p in enumerate(pages)], title="季报")
        assert document.startswith("<!doctype html>")
        assert '<html lang="zh-CN">' in document and '<meta charset="utf-8">' in document
        assert "<title>季报</title>" in document
        for png in pages:
            assert base64.b64encode(png).decode("ascii") in document
        urls = _data_urls(document)
        assert [mime for mime, _ in urls] == ["image/png"] * 3   # 每页恰好一个 <img>（缩略图运行时克隆）
        assert [payload for _, payload in urls] == pages           # 未超宽的页原字节内嵌

    def test_escapes_script_injected_through_title_and_notes(self):
        pages = [
            _page(_png(20, 20), title='<script>alert("title")</script>', notes="</script><img src=x onerror=alert(1)>"),
            _page(_png(20, 20), title='x" onmouseover="alert(1)', notes='<b onclick="x()">粗体</b>'),
        ]
        document = exports.build_html_slideshow(pages, title='<script>alert("deck")</script>')
        assert "<script>alert" not in document
        assert "</script><img" not in document
        assert '<img src=x onerror' not in document
        assert '" onmouseover="' not in document
        assert "<b onclick=" not in document
        assert "&lt;script&gt;alert(&quot;deck&quot;)&lt;/script&gt;" in document
        assert "&lt;/script&gt;&lt;img src=x onerror=alert(1)&gt;" in document
        assert "x&quot; onmouseover=&quot;alert(1)" in document

    def test_keyboard_handler_and_page_counter(self):
        document = exports.build_html_slideshow([_page(_png(10, 10)) for _ in range(3)], title="t")
        assert 'addEventListener("keydown"' in document
        for key in ("ArrowRight", "ArrowLeft", "PageDown", "PageUp", "Home", "End"):
            assert f'"{key}"' in document
        assert 'key === " "' in document
        assert 'id="counter"' in document and "1 / 3" in document
        assert 'aria-live="polite"' in document
        assert 'id="progress" role="progressbar"' in document and 'style="width:33.33%"' in document
        assert "#p=" in document and 'addEventListener("hashchange"' in document
        for button_id in ("btn-prev", "btn-next", "btn-notes", "btn-grid", "btn-fullscreen", "btn-help"):
            assert f'id="{button_id}"' in document
        assert 'aria-label="上一页"' in document and 'aria-label="下一页"' in document
        for feature in ("requestFullscreen", "img.decode", 'classList.toggle("is-active"', ".thumb"):
            assert feature in document
        # 点击画面左右半边翻页
        assert "getBoundingClientRect" in document and "rect.width / 2" in document
        assert "@media (prefers-reduced-motion:no-preference)" in document
        assert ":focus-visible" in document

    def test_downscales_wide_image(self):
        small = _png(800, 450)
        document = exports.build_html_slideshow(
            [_page(_png(3000, 1500)), _page(small)], title="宽", max_width_px=1200,
        )
        urls = _data_urls(document)
        assert len(urls) == 2
        with Image.open(io.BytesIO(urls[0][1])) as img:
            assert img.width <= 1200 and img.width == 1200
            assert img.height == 600 and img.format == "PNG"
        assert urls[1][1] == small   # 窄于上限的页不动

    def test_light_theme_changes_css(self):
        pages = [_page(_png(10, 10))]
        dark = exports.build_html_slideshow(pages, title="t")
        light = exports.build_html_slideshow(pages, title="t", theme="light")
        assert _css(dark) != _css(light)
        assert "color-scheme:dark" in _css(dark) and "color-scheme:light" in _css(light)
        assert "--bg:#f3f4f6" in _css(light) and "--bg:#111214" in _css(dark)
        # 主题只换调色板：其余结构一字不差
        assert dark.replace(exports._THEMES["dark"], "") == light.replace(exports._THEMES["light"], "")
        assert exports.build_html_slideshow(pages, title="t", theme=" Light ") == light

    def test_hidden_page_marked(self):
        pages = [_page(_png(10, 10), title="可见"), _page(_png(10, 10), title="藏", hidden=True), _page(_png(10, 10))]
        document = exports.build_html_slideshow(pages, title="t")
        assert document.count('<span class="badge-hidden">已隐藏</span>') == 1
        assert 'data-title="藏" data-hidden="true" aria-hidden="true"' in document
        assert 'alt="第 2 页：藏（已隐藏）"' in document
        assert 'class="page is-active" data-index="0"' in document and "1 / 3" in document
        # 首页就隐藏时，首屏落到第一个非隐藏页
        hidden_first = exports.build_html_slideshow(
            [_page(_png(10, 10), hidden=True), _page(_png(10, 10))], title="t",
        )
        assert 'class="page is-active" data-index="1"' in hidden_first and "2 / 2" in hidden_first

    @pytest.mark.parametrize("bad", [[], (), None, "x"])
    def test_empty_pages_rejected(self, bad):
        with pytest.raises(ValueError, match="^build_html_slideshow：pages 不能为空"):
            exports.build_html_slideshow(bad, title="t")

    def test_invalid_inputs_rejected(self):
        page = _page(_png(10, 10))
        with pytest.raises(ValueError, match="theme 只支持 dark 或 light"):
            exports.build_html_slideshow([page], title="t", theme="neon")
        with pytest.raises(ValueError, match="max_width_px 必须是正整数"):
            exports.build_html_slideshow([page], title="t", max_width_px=0)
        with pytest.raises(ValueError, match="max_total_mb 必须是正整数"):
            exports.build_html_slideshow([page], title="t", max_total_mb=True)
        with pytest.raises(ValueError, match="第 1 页不是对象"):
            exports.build_html_slideshow(["page"], title="t")
        with pytest.raises(ValueError, match="第 1 页 png 不是字节数据"):
            exports.build_html_slideshow([_page(b"")], title="t")
        with pytest.raises(ValueError, match="第 2 页 png 不是可识别的图片"):
            exports.build_html_slideshow([page, _page(b"not a png")], title="t")

    def test_truncated_png_is_rejected_with_value_error(self):
        """文件头正常、数据截断：只有完整解码才暴露，也要转成带函数名的 ValueError。"""
        truncated = _png(3000, 100)[:60]   # 宽 3000 触发降采样 → 完整解码
        with pytest.raises(ValueError, match="^build_html_slideshow：第 1 页 png 不是可识别的图片"):
            exports.build_html_slideshow([_page(truncated)], title="t")
        with pytest.raises(ValueError, match="^build_long_image：第 1 张图片 不是可识别的图片"):
            exports.build_long_image([_png(100, 100)[:60]])

    def test_over_limit_converts_largest_pages_to_jpeg(self):
        big = _noise_png(700, 700)          # PNG ≈ 1.4 MB > 1 MB 上限，JPEG ≈ 0.4 MB
        small = _png(8, 8)
        pages = [_page(small), _page(big), _page(small)]
        document = exports.build_html_slideshow(pages, title="大", max_total_mb=1)
        urls = _data_urls(document)
        assert [mime for mime, _ in urls] == ["image/png", "image/jpeg", "image/png"]   # 只动最大的那页
        with Image.open(io.BytesIO(urls[1][1])) as img:
            assert img.format == "JPEG" and img.size == (700, 700)
        assert urls[0][1] == small and urls[2][1] == small
        assert sum(_payload_lengths(document)) <= 1024 * 1024

    def test_all_pages_to_jpeg_when_needed(self):
        pages = [_page(_noise_png(500, 500, seed=k)) for k in range(3)]   # 每页 ≈ 750 KB，共 2.2 MB
        document = exports.build_html_slideshow(pages, title="多", max_total_mb=1)
        assert [mime for mime, _ in _data_urls(document)] == ["image/jpeg"] * 3
        assert sum(_payload_lengths(document)) <= 1024 * 1024

    def test_rejects_when_even_jpeg_exceeds_limit(self):
        pages = [_page(_noise_png(900, 900, seed=k)) for k in range(4)]   # JPEG 每页仍 ≈ 0.6 MB
        with pytest.raises(ValueError, match="仍超过 max_total_mb=1 MB"):
            exports.build_html_slideshow(pages, title="爆", max_total_mb=1)

    def test_offline_self_contained(self):
        document = exports.build_html_slideshow([_page(_png(10, 10), notes="讲稿\n第二行")], title="t")
        assert not re.search(r'(?:src|href)="(?:https?:)?//', document)
        assert "http://" not in document and "https://" not in document
        assert "<link" not in document and "@import" not in document
        assert '<div class="notes-src" hidden>讲稿\n第二行</div>' in document
        assert document.rstrip().endswith("</html>")

    def test_placeholder_in_user_text_is_not_expanded(self):
        document = exports.build_html_slideshow([_page(_png(10, 10), title="{{PAGES}}")], title="{{TITLE}}")
        assert document.count('<section class="page') == 1
        assert 'data-title="{{PAGES}}"' in document
        assert "<title>{{TITLE}}</title>" in document
        leftover = document.replace("{{TITLE}}", "").replace("{{PAGES}}", "")
        assert "{{" not in leftover


# ---------- 2. 长图 ----------


class TestLongImage:
    def test_vertical_stack_with_gap(self):
        images = [_png(100, 50, (k * 40, 0, 0)) for k in range(3)]
        out = exports.build_long_image(images, gap_px=10)
        with Image.open(io.BytesIO(out)) as img:
            assert img.format == "PNG" and img.mode == "RGB"
            assert img.size == (100, 3 * 50 + 2 * 10)       # 高 = 3·50 + 2·10，宽 100
            assert img.getpixel((0, 0)) == (0, 0, 0) and img.getpixel((0, 60)) == (40, 0, 0)
            assert img.getpixel((50, 50)) == (17, 17, 17)    # 间隙是背景 #111111

    def test_two_columns_three_images_give_two_rows(self):
        images = [_png(100, 50) for _ in range(3)]
        out = exports.build_long_image(images, gap_px=10, columns=2)
        with Image.open(io.BytesIO(out)) as img:
            assert img.size == (2 * 100 + 10, 2 * 50 + 10)   # 2 行：高 = 2·50 + 1·10
            assert img.getpixel((105, 20)) == (17, 17, 17)   # 列间隙是背景色
            assert img.getpixel((150, 80)) == (17, 17, 17)   # 第二行空位是背景色
            assert img.getpixel((150, 20)) == (200, 30, 30)

    def test_transparent_rgba_composites_over_bg(self):
        clear = io.BytesIO()
        Image.new("RGBA", (60, 40), (255, 0, 0, 0)).save(clear, "PNG")
        out = exports.build_long_image([clear.getvalue()], bg="#336699")
        with Image.open(io.BytesIO(out)) as img:
            assert img.mode == "RGB" and img.getpixel((30, 20)) == (0x33, 0x66, 0x99)

        half = io.BytesIO()
        Image.new("RGBA", (60, 40), (255, 0, 0, 128)).save(half, "PNG")
        out = exports.build_long_image([half.getvalue()], bg="#000000")
        with Image.open(io.BytesIO(out)) as img:
            red, green, blue = img.getpixel((0, 0))
            assert 120 <= red <= 135 and green == 0 and blue == 0

    def test_scales_to_column_width(self):
        wide, narrow = _png(3000, 100), _png(50, 25)
        out = exports.build_long_image([wide, narrow], gap_px=0, max_width_px=1000)
        with Image.open(io.BytesIO(out)) as img:
            assert img.size == (1000, 33 + 500)   # 宽图降到 1000，小图放大到列宽 1000
        out = exports.build_long_image([narrow], max_width_px=1600)
        with Image.open(io.BytesIO(out)) as img:
            assert img.size == (50, 25)           # 列宽被最宽源图封顶，单张小图不放大

    def test_canvas_pixel_cap(self, monkeypatch):
        monkeypatch.setattr(exports.Image, "MAX_IMAGE_PIXELS", 5000)   # 画布上限 = 2×5000 像素 < 100×170
        with pytest.raises(ValueError, match="像素过大"):
            exports.build_long_image([_png(100, 50) for _ in range(3)])

    @pytest.mark.parametrize("bad", [[], ()])
    def test_empty_rejected(self, bad):
        with pytest.raises(ValueError, match="^build_long_image：images 不能为空"):
            exports.build_long_image(bad)

    def test_invalid_arguments_rejected(self):
        img = _png(10, 10)
        with pytest.raises(ValueError, match="columns 必须 ≥ 1"):
            exports.build_long_image([img], columns=0)
        with pytest.raises(ValueError, match="gap_px 不能为负"):
            exports.build_long_image([img], gap_px=-1)
        with pytest.raises(ValueError, match="bg 必须是 #RRGGBB"):
            exports.build_long_image([img], bg="red")
        with pytest.raises(ValueError, match="bg 必须是 #RRGGBB"):
            exports.build_long_image([img], bg="#fff")
        with pytest.raises(ValueError, match="第 1 张图片 不是字节数据"):
            exports.build_long_image([None])
        with pytest.raises(ValueError, match="第 1 张图片 不是可识别的图片"):
            exports.build_long_image([b"png?"])
        with pytest.raises(ValueError, match="max_width_px 必须是正整数"):
            exports.build_long_image([img], max_width_px=0)


# ---------- 3. Markdown ----------


def _sample_doc() -> dict:
    return {
        "title": "第三季度经营回顾",
        "author": "战略部",
        "slides": [
            {
                "index": 0, "title": "封面", "hidden": False, "notes": "开场 30 秒\n先讲结论",
                "blocks": [
                    {"type": "heading", "level": 1, "text": "三个关键词"},
                    {"type": "paragraph", "text": "增长、提效、出海。"},
                    {"type": "bullet", "level": 0, "text": "增长"},
                    {"type": "bullet", "level": 1, "text": "新客户 +18%"},
                    {"type": "bullet", "level": 0, "text": "提效"},
                    {"type": "table", "header": ["指标", "目标", "实际"],
                     "rows": [["营收", "1.2 亿", "1.3 亿"], ["毛利", "40%", "42%"]]},
                    {"type": "picture", "alt": "营收柱状图"},
                    {"type": "chart", "title": "季度营收趋势"},
                    {"type": "group", "children": [
                        {"type": "picture", "alt": None},
                        {"type": "group", "children": [
                            {"type": "bullet", "level": 2, "text": "嵌套要点"},
                            {"type": "chart", "title": None},
                        ]},
                    ]},
                ],
            },
            {"index": 1, "title": None, "hidden": True, "notes": None,
             "blocks": [{"type": "heading", "level": 9, "text": "过深的标题"}]},
        ],
    }


_EXPECTED_MD = """# 第三季度经营回顾

> 作者：战略部

## 1. 封面

### 三个关键词

增长、提效、出海。

- 增长
  - 新客户 +18%
- 提效

| 指标 | 目标 | 实际 |
| --- | --- | --- |
| 营收 | 1.2 亿 | 1.3 亿 |
| 毛利 | 40% | 42% |

![营收柱状图](slide-1-image-1)

`图表：季度营收趋势`

![图片](slide-1-image-2)

    - 嵌套要点

`图表：未命名`

> **备注**：
> 开场 30 秒
> 先讲结论

## 2. 无标题
> （已隐藏）

###### 过深的标题
"""


class TestMarkdown:
    def test_every_block_type(self):
        assert exports.build_markdown(_sample_doc()) == _EXPECTED_MD

    def test_table_pipe_escaping_and_header_fallback(self):
        doc = {"title": "T", "slides": [{"index": 0, "title": "表", "blocks": [
            {"type": "table", "header": [], "rows": [["a|b", "c"], ["d"]]},
            {"type": "table", "header": ["", "名称"], "rows": []},
        ]}]}
        md = exports.build_markdown(doc)
        assert "| 列1 | 列2 |\n| --- | --- |\n| a\\|b | c |\n| d |  |" in md
        assert "| 列1 | 名称 |\n| --- | --- |" in md

    def test_escapes_markdown_controls_at_line_start(self):
        text = "# 不是标题\n- 不是列表\n> 不是引用\n1. 不是有序\n<script>alert(1)</script>\n普通 <b>粗体</b>"
        doc = {"title": "T", "slides": [{"index": 0, "title": "x", "blocks": [{"type": "paragraph", "text": text}]}]}
        md = exports.build_markdown(doc)
        for escaped in ("\\# 不是标题", "\\- 不是列表", "\\> 不是引用", "1\\. 不是有序"):
            assert escaped in md
        assert "\\<script>alert(1)\\</script>" in md     # 原始 HTML 标签（开/闭）开头的 < 都转义
        assert "普通 \\<b>粗体\\</b>" in md
        assert "\n# 不是标题" not in md and "\n- 不是列表" not in md   # 行首已无裸控制符

    def test_nested_group_recursion_and_picture_order(self):
        doc = {
            "title": "T",
            "slides": [
                {
                    "index": 4, "title": "图",
                    "blocks": [
                        {"type": "picture", "alt": "外层"},
                        {"type": "group", "children": [
                            {"type": "group", "children": [{"type": "picture", "alt": "[内层]"}]},
                        ]},
                    ],
                },
                {"title": "缺 index", "blocks": [{"type": "picture"}]},
            ],
        }
        md = exports.build_markdown(doc)
        assert "## 5. 图" in md                       # 页码 = index + 1
        assert "![外层](slide-5-image-1)" in md
        assert "![\\[内层\\]](slide-5-image-2)" in md   # k 跨 group 连续计数
        assert "## 2. 缺 index" in md and "![图片](slide-2-image-1)" in md   # 缺 index 时取列表位置

    def test_notes_blockquote_and_hidden_marker(self):
        md = exports.build_markdown(_sample_doc())
        assert "> **备注**：\n> 开场 30 秒\n> 先讲结论\n" in md
        assert "## 2. 无标题\n> （已隐藏）\n" in md

    def test_minimal_doc_without_author_notes_blocks(self):
        assert exports.build_markdown({"title": "只有标题", "slides": [{"index": 0, "title": "一页"}]}) == "# 只有标题\n\n## 1. 一页\n"

    def test_unknown_and_empty_blocks_are_skipped(self):
        doc = {"title": "T", "slides": [{"index": 0, "title": "空", "blocks": [
            {"type": "video", "src": "x.mp4"}, {"type": "paragraph", "text": "  "},
            {"type": "heading", "level": 2, "text": ""}, {"type": "bullet", "level": 0, "text": ""},
        ]}]}
        assert exports.build_markdown(doc) == "# T\n\n## 1. 空\n"

    def test_code_span_with_backtick_in_chart_title(self):
        doc = {"title": "T", "slides": [{"index": 0, "title": "c", "blocks": [{"type": "chart", "title": "a`b"}]}]}
        assert "``图表：a`b``" in exports.build_markdown(doc)

    @pytest.mark.parametrize("bad", [{"title": "T", "slides": []}, {"title": "T"}, {"title": "T", "slides": None}, "x"])
    def test_empty_deck_rejected(self, bad):
        with pytest.raises(ValueError, match="^build_markdown：slides 不能为空"):
            exports.build_markdown(bad)

    def test_missing_title_rejected(self):
        with pytest.raises(ValueError, match="doc 缺少 title"):
            exports.build_markdown({"slides": [{"index": 0}]})
