"""v0.7：Markdown 大纲 → 原生可编辑幻灯片（services/outline.py）。

parse_outline（宽松 Markdown 解析）/ pick_layouts（版式分类）/ strip_slides（清空页面）
/ append_outline_slides（建页、调序、兜底）/ build_from_outline（demo.pptx 整稿重建）。
所有结构断言都在 prs.save() + 重新打开之后做。
"""
from __future__ import annotations

import copy
import json
import shutil
import zipfile
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

from services import outline

SAMPLE = Path(__file__).resolve().parent.parent / "samples" / "demo.pptx"

OUTLINE = """\
# 2024 年度总结
汇报人：产品部
2025 年 1 月

> 开场先感谢团队
> 时长 5 分钟

## 一、核心进展
- 市场规模扩大
  - 国内增长 35%
\t- 海外起步
* 效率提升

### 二、关键数据
| 指标 | 2023 | 备注 |
| --- | --- | --- |
| 营收 | 120 亿 | 同比 **+25%** |
| 用户 | 800 万 \\| 含海外 | — |

---
- 补充说明

## 三、计划
1. 第一步
2) 第二步

## 只有标题
"""


# ---------- helpers ----------


def _all_layouts(prs):
    return [layout for master in prs.slide_masters for layout in master.slide_layouts]


def _drop_placeholders(prs, types) -> None:
    """测试夹具：从所有版式里删掉指定类型的占位符，模拟「缺版式」的模板。"""
    for layout in _all_layouts(prs):
        for ph in list(layout.placeholders):
            if ph.placeholder_format.type in types:
                ph._element.getparent().remove(ph._element)


def _save_and_reopen(prs, tmp_path: Path, name: str = "out.pptx"):
    path = tmp_path / name
    prs.save(str(path))
    return Presentation(str(path))


def _deck_with_slides(tmp_path: Path, count: int):
    """默认模板 + count 页空白页（各带一个 EXISTING-n 文本框），保存后重新打开。"""
    prs = Presentation()
    for index in range(count):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
        box.text_frame.text = f"EXISTING-{index}"
    path = tmp_path / "seed.pptx"
    prs.save(str(path))
    return Presentation(str(path))


def _slide_label(slide) -> str:
    title = slide.shapes.title
    if title is not None and title.text_frame.text.strip():
        return title.text_frame.text.strip()
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text_frame.text.strip():
            return shape.text_frame.text.strip().split("\n")[0]
    return ""


def _body(slide):
    return slide.placeholders[1]


def _table_shape(slide):
    return next(shape for shape in slide.shapes if shape.has_table)


# ---------- parse_outline ----------


class TestParseOutline:
    def test_cover_content_levels_notes_table_hr_numbered_emphasis(self):
        slides = outline.parse_outline(OUTLINE)
        assert len(slides) == 6

        cover = slides[0]
        assert cover["title"] == "2024 年度总结"
        assert cover["subtitle"] == "汇报人：产品部\n2025 年 1 月"
        assert cover["notes"] == "开场先感谢团队\n时长 5 分钟"
        assert cover["bullets"] == [] and cover["paragraphs"] == [] and cover["table"] is None

        content = slides[1]
        assert content["title"] == "一、核心进展"
        assert [item["level"] for item in content["bullets"]] == [0, 1, 2, 0]   # 2 空格一级，Tab 算 4 空格
        assert [item["text"] for item in content["bullets"]] == [
            "市场规模扩大", "国内增长 35%", "海外起步", "效率提升",
        ]
        assert content["subtitle"] is None and content["notes"] is None

        table = slides[2]["table"]
        assert slides[2]["title"] == "二、关键数据"
        assert table["header"] == ["指标", "2023", "备注"]
        assert table["rows"] == [
            ["营收", "120 亿", "同比 +25%"],       # 行内 ** 标记已去掉
            ["用户", "800 万 | 含海外", "—"],       # \| 是转义竖线
        ]

        assert slides[3] == {
            "title": "", "subtitle": None, "bullets": [{"text": "补充说明", "level": 0}],
            "paragraphs": [], "table": None, "notes": None,
            "blocks": [{"kind": "bullet", "text": "补充说明", "level": 0}],
        }                                                        # --- 强制另起无标题页
        numbered = slides[4]["bullets"]
        assert numbered == [
            {"text": "第一步", "level": 0, "numbered": "1."},
            {"text": "第二步", "level": 0, "numbered": "2)"},
        ]
        assert slides[5]["title"] == "只有标题" and not slides[5]["bullets"]
        json.dumps(slides, ensure_ascii=False)                   # 纯 JSON 数据

    def test_blocks_keep_document_order_and_plain_lines(self):
        slides = outline.parse_outline(
            "<!-- 顶部注释\n跨行 -->\n# 封面\n## 标题\n第一段\n- 要点\n第二段\n#### 四级标题\n结尾\n"
        )
        assert slides[0]["title"] == "封面" and len(slides) == 2
        slide = slides[1]
        assert slide["title"] == "标题"
        assert slide["paragraphs"] == ["第一段", "第二段", "四级标题", "结尾"]
        assert slide["blocks"] == [
            {"kind": "paragraph", "text": "第一段"},
            {"kind": "bullet", "text": "要点", "level": 0},
            {"kind": "paragraph", "text": "第二段"},
            {"kind": "paragraph", "text": "四级标题"},
            {"kind": "paragraph", "text": "结尾"},
        ]

    def test_emphasis_stripping_keeps_multiplication_sign(self):
        slides = outline.parse_outline(
            "## T\n- **粗体** 和 *斜体* 与 `代码` 与 ~~删除~~\n- 5 * 3 = 15\n"
        )
        assert [item["text"] for item in slides[0]["bullets"]] == [
            "粗体 和 斜体 与 代码 与 删除", "5 * 3 = 15",
        ]

    def test_cover_paragraph_after_bullets_is_not_subtitle(self):
        slides = outline.parse_outline("# 标题\n- 要点\n段落")
        assert slides[0]["subtitle"] is None
        assert slides[0]["paragraphs"] == ["段落"]

    @pytest.mark.parametrize("text", ["", "   \n\n\t", "<!-- 只有注释 -->", "---\n---"])
    def test_empty_outline_raises(self, text):
        with pytest.raises(ValueError, match="^parse_outline: 大纲为空$"):
            outline.parse_outline(text)

    @pytest.mark.parametrize("text", [None, 123, ["# 不是字符串"]])
    def test_non_string_raises(self, text):
        with pytest.raises(ValueError, match="^parse_outline: markdown 必须是字符串$"):
            outline.parse_outline(text)

    def test_crlf_bom_and_second_table(self):
        slides = outline.parse_outline(   # 两个表格之间要有空行，否则按 GFM 规则并入前一个表格
            "\ufeff## 甲\r\n| a | b |\r\n|---|---|\r\n| 1 | 2 |\r\n\r\n| c |\r\n|---|\r\n| 3 |\r\n"
        )
        assert len(slides) == 2
        assert slides[0]["title"] == "甲" and slides[0]["table"]["header"] == ["a", "b"]
        assert slides[1]["title"] == "" and slides[1]["table"] == {"header": ["c"], "rows": [["3"]]}
        merged = outline.parse_outline("## 甲\n| a |\n|---|\n| 1 |\n| 2 |")
        assert merged[0]["table"]["rows"] == [["1"], ["2"]]


# ---------- pick_layouts ----------


class TestPickLayouts:
    def test_default_template(self):
        picks = outline.pick_layouts(Presentation())
        assert picks["cover"] == 0            # Title Slide
        assert picks["content"] == 1          # Title and Content
        assert picks["title_only"] == 5       # Title Only
        assert picks["blank"] == 6            # Blank（只剩页脚类占位符）
        assert picks["section"] == 9          # Title and Vertical Text：标题 + 竖排正文
        assert picks["source_master"] == "母版1"
        assert [entry["index"] for entry in picks["layouts"]] == list(range(11))
        assert picks["layouts"][1] == {"index": 1, "name": "Title and Content", "master": "母版1"}
        json.dumps(picks, ensure_ascii=False)

    def test_prefers_single_body_layout_over_two_column(self):
        prs = Presentation()
        _drop_placeholders(prs, {PP_PLACEHOLDER.OBJECT})   # Title and Content 没了正文 → Section Header 顶上
        picks = outline.pick_layouts(prs)
        assert picks["content"] == 2 and picks["cover"] == 0
        assert picks["title_only"] == 1                   # 只剩标题的 Title and Content 成了第一个「仅标题」

    def test_missing_categories_are_none(self):
        prs = Presentation()
        _drop_placeholders(prs, {PP_PLACEHOLDER.SUBTITLE, PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT})
        picks = outline.pick_layouts(prs)
        assert picks["cover"] is None and picks["content"] is None and picks["section"] is None
        assert picks["title_only"] == 0 and picks["blank"] == 6

    def test_blank_falls_back_to_last_layout(self):
        prs = Presentation()
        layouts = _all_layouts(prs)
        blank = layouts[6]
        title_source = next(ph for ph in layouts[5].placeholders if ph.placeholder_format.idx == 0)
        blank.shapes._spTree.append(copy.deepcopy(title_source._element))   # Blank 版式也带上标题
        picks = outline.pick_layouts(prs)
        assert picks["blank"] == 10                       # 没有无占位符的版式 → 最后一个

    @pytest.mark.parametrize("bad", [None, "prs", 42])
    def test_invalid_presentation_raises(self, bad):
        with pytest.raises(ValueError, match="^pick_layouts: prs 必须是 python-pptx 的 Presentation 对象$"):
            outline.pick_layouts(bad)


# ---------- strip_slides ----------


class TestStripSlides:
    def test_demo_deck_keeps_masters_layouts_theme_notes_master(self, tmp_path):
        shutil.copy(SAMPLE, tmp_path / "demo.pptx")
        prs = Presentation(str(tmp_path / "demo.pptx"))
        masters_before = [master._element.xml for master in prs.slide_masters]
        layouts_before = [layout._element.xml for layout in _all_layouts(prs)]
        theme_before = prs.slide_masters[0].part.part_related_by(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
        ).blob

        assert outline.strip_slides(prs) == 3
        assert outline.strip_slides(prs) == 0            # 再清一次是空操作

        path = tmp_path / "stripped.pptx"
        prs.save(str(path))
        reopened = Presentation(str(path))
        assert len(reopened.slides) == 0
        assert len(_all_layouts(reopened)) == 11
        assert [master._element.xml for master in reopened.slide_masters] == masters_before
        assert [layout._element.xml for layout in _all_layouts(reopened)] == layouts_before
        assert reopened.slide_masters[0].part.part_related_by(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
        ).blob == theme_before
        names = zipfile.ZipFile(str(path)).namelist()
        assert not [name for name in names if name.startswith(("ppt/slides/", "ppt/notesSlides/", "ppt/media/"))]
        assert "ppt/notesMasters/notesMaster1.xml" in names
        assert len(names) == len(set(names))

    def test_prunes_custom_show_and_section_references(self, tmp_path):
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        r_id = prs.slides._sldIdLst[0].get(qn("r:id"))
        sld_id = prs.slides._sldIdLst[0].get("id")
        prs._element.append(parse_xml(
            '<p:custShowLst %s><p:custShow name="自定义放映 1" id="0"><p:sldLst><p:sld r:id="%s"/>'
            '</p:sldLst></p:custShow></p:custShowLst>' % (nsdecls("p", "r"), r_id)
        ))
        prs._element.append(parse_xml(
            '<p:extLst %s><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">'
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            '<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">'
            '<p14:sectionLst><p14:section name="默认节" id="{00000000-0000-0000-0000-000000000001}">'
            '<p14:sldIdLst><p14:sldId id="%s"/></p14:sldIdLst></p14:section></p14:sectionLst>'
            '</mc:Choice></mc:AlternateContent></p:ext></p:extLst>' % (nsdecls("p"), sld_id)
        ))
        assert slide.part.partname is not None

        outline.strip_slides(prs)
        reopened = _save_and_reopen(prs, tmp_path)
        assert len(reopened.slides) == 0
        assert reopened._element.find(qn("p:custShowLst")) is None
        assert reopened._element.find(qn("p:extLst")) is None


# ---------- append_outline_slides ----------


SPEC = outline.parse_outline(OUTLINE)


class TestAppendOutlineSlides:
    def test_append_at_end_keeps_existing_slides_first(self, tmp_path):
        prs = _deck_with_slides(tmp_path, 2)
        result = outline.append_outline_slides(prs, SPEC)
        assert result["added"] == [2, 3, 4, 5, 6, 7]
        assert result["cover"] is True
        assert result["layouts_used"] == ["Title Slide"] + ["Title and Content"] * 5
        assert result["warnings"] == []
        assert result["summary"].startswith("已按大纲生成 6 页")
        reopened = _save_and_reopen(prs, tmp_path)
        labels = [_slide_label(slide) for slide in reopened.slides]
        assert labels[:2] == ["EXISTING-0", "EXISTING-1"]
        assert labels[2:] == ["2024 年度总结", "一、核心进展", "二、关键数据", "补充说明", "三、计划", "只有标题"]

    def test_after_slide_moves_new_block_in_order(self, tmp_path):
        prs = _deck_with_slides(tmp_path, 3)
        result = outline.append_outline_slides(prs, SPEC, after_slide=1)
        assert result["added"] == [2, 3, 4, 5, 6, 7]
        reopened = _save_and_reopen(prs, tmp_path)
        labels = [_slide_label(slide) for slide in reopened.slides]
        assert labels == [
            "EXISTING-0", "EXISTING-1", "2024 年度总结", "一、核心进展", "二、关键数据",
            "补充说明", "三、计划", "只有标题", "EXISTING-2",
        ]
        # python-pptx 看到的 sldIdLst 顺序与各页实际内容一致
        assert [prs.slides[i].shapes.title.text_frame.text for i in (2, 7)] == ["2024 年度总结", "只有标题"]

    def test_placeholders_keep_inheritance(self, tmp_path):
        prs = Presentation()
        outline.build_from_outline(prs, OUTLINE)
        reopened = _save_and_reopen(prs, tmp_path)
        cover, content = reopened.slides[0], reopened.slides[1]
        assert cover.slide_layout.name == "Title Slide"
        assert cover.shapes.title.placeholder_format.type == PP_PLACEHOLDER.CENTER_TITLE
        assert cover.shapes.title.text_frame.text == "2024 年度总结"
        subtitle = cover.placeholders[1]
        assert subtitle.placeholder_format.type == PP_PLACEHOLDER.SUBTITLE
        assert [p.text for p in subtitle.text_frame.paragraphs] == ["汇报人：产品部", "2025 年 1 月"]

        assert content.slide_layout.name == "Title and Content"
        assert content.shapes.title.text_frame.text == "一、核心进展"
        body = _body(content)
        assert body.placeholder_format.type == PP_PLACEHOLDER.OBJECT
        assert [p.level for p in body.text_frame.paragraphs] == [0, 1, 2, 0]
        assert body.text_frame.auto_size == MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        body_pr = body._element.find(qn("p:txBody")).find(qn("a:bodyPr"))
        assert body_pr.find(qn("a:normAutofit")) is not None
        for shape in (content.shapes.title, body):         # 几何与字体全部继承：不钉 xfrm、不写字号
            assert shape._element.spPr.find(qn("a:xfrm")) is None
            assert all(run.font.size is None for p in shape.text_frame.paragraphs for run in p.runs)

    def test_plain_and_numbered_paragraphs(self, tmp_path):
        prs = Presentation()
        outline.build_from_outline(prs, OUTLINE)
        reopened = _save_and_reopen(prs, tmp_path)
        paragraphs = _body(reopened.slides[4]).text_frame.paragraphs
        assert [p._p.pPr.find(qn("a:buAutoNum")).get("type") for p in paragraphs] == [
            "arabicPeriod", "arabicParenR",
        ]
        assert [p._p.pPr.find(qn("a:buAutoNum")).get("startAt") for p in paragraphs] == ["1", "2"]
        plain = outline.parse_outline("## 标题\n正文段落")[0]
        prs = Presentation()
        outline.append_outline_slides(prs, [plain], cover=False)
        paragraph = _body(_save_and_reopen(prs, tmp_path).slides[0]).text_frame.paragraphs[0]
        assert paragraph._p.pPr.find(qn("a:buNone")) is not None
        assert paragraph._p.pPr.get("marL") == "0"

    def test_table_slide(self, tmp_path):
        prs = Presentation()
        outline.build_from_outline(prs, OUTLINE)
        reopened = _save_and_reopen(prs, tmp_path)
        slide = reopened.slides[2]
        assert [ph.placeholder_format.idx for ph in slide.placeholders] == [0]   # 正文占位符已移除
        frame = _table_shape(slide)
        table = frame.table
        assert (frame.left, frame.top, frame.width) == (457200, 1600200, 8229600)  # 版式正文占位符的位置
        assert table.rows[0].height == Inches(0.4) and len(table.rows) == 3 and len(table.columns) == 3
        assert table.first_row is True and table.horz_banding is True
        assert [table.cell(0, c).text for c in range(3)] == ["指标", "2023", "备注"]
        assert all(run.font.bold for run in table.cell(0, 0).text_frame.paragraphs[0].runs)
        assert all(run.font.bold is None for run in table.cell(1, 0).text_frame.paragraphs[0].runs)
        assert table.cell(2, 1).text == "800 万 | 含海外"
        assert sum(column.width for column in table.columns) == frame.width

    def test_tall_table_compresses_rows_and_font(self, tmp_path):
        rows = [[f"{i} 月", f"事项 {i}"] for i in range(1, 14)]
        prs = Presentation()
        outline.append_outline_slides(prs, [{"title": "排期", "table": {"header": ["月份", "计划"], "rows": rows}}])
        reopened = _save_and_reopen(prs, tmp_path)
        frame = _table_shape(reopened.slides[0])
        table = frame.table
        assert len(table.rows) == 14 and frame.top + frame.height <= Inches(7.5)
        assert table.rows[0].height < Inches(0.4)                 # 行高按可用空间压缩
        run = table.cell(1, 0).text_frame.paragraphs[0].runs[0]   # 压行高时单元格才写字号，否则行会被撑回去
        assert run.font.size is not None and run.font.size < Pt(18)

    def test_table_below_bullets_shrinks_body(self, tmp_path):
        spec = [{
            "title": "要点 + 表格", "bullets": [{"text": "要点一", "level": 0}, {"text": "要点二", "level": 1}],
            "table": {"header": ["列 1", "列 2"], "rows": [["a", "b"], ["c", "d"]]},
        }]
        prs = Presentation()
        result = outline.append_outline_slides(prs, spec)
        reopened = _save_and_reopen(prs, tmp_path)
        slide = reopened.slides[0]
        body, frame = _body(slide), _table_shape(slide)
        assert body.text_frame.text == "要点一\n要点二"
        assert body.height < Inches(4.9)                   # 原正文区 4.95in，被压缩
        xfrm = body._element.spPr.find(qn("a:xfrm"))       # 压缩时四个几何值一起写，不能是残缺的 xfrm
        assert xfrm.find(qn("a:off")).get("x") == "457200" and xfrm.find(qn("a:off")).get("y") == "1600200"
        assert (body.left, body.top, body.width) == (457200, 1600200, 8229600)
        assert frame.top >= body.top + body.height         # 表格在正文区之下
        assert frame.top + frame.height <= Inches(7.5)
        assert result["warnings"] == []

    def test_notes_written(self, tmp_path):
        prs = Presentation()
        outline.build_from_outline(prs, OUTLINE)
        reopened = _save_and_reopen(prs, tmp_path)
        assert reopened.slides[0].has_notes_slide
        assert reopened.slides[0].notes_slide.notes_text_frame.text == "开场先感谢团队\n时长 5 分钟"
        assert not reopened.slides[1].has_notes_slide     # 没备注的页不凭空造备注页

    def test_title_only_and_untitled_slides(self, tmp_path):
        prs = Presentation()
        outline.build_from_outline(prs, OUTLINE)
        reopened = _save_and_reopen(prs, tmp_path)
        titled, untitled = reopened.slides[5], reopened.slides[3]
        assert titled.shapes.title.text_frame.text == "只有标题"
        assert [ph.placeholder_format.idx for ph in titled.placeholders] == [0]      # 空正文占位符已移除
        assert untitled.shapes.title is None                                          # 空标题 → 占位符移除
        assert [ph.placeholder_format.idx for ph in untitled.placeholders] == [1]
        assert _body(untitled).text_frame.text == "补充说明"

    def test_cover_false_builds_first_slide_as_content(self, tmp_path):
        prs = Presentation()
        outline.build_from_outline(prs, OUTLINE, cover=False)
        reopened = _save_and_reopen(prs, tmp_path)
        first = reopened.slides[0]
        assert first.slide_layout.name == "Title and Content"
        assert [p.text for p in _body(first).text_frame.paragraphs] == ["汇报人：产品部", "2025 年 1 月"]

    def test_fallback_title_only_layout_uses_textbox(self, tmp_path):
        prs = Presentation()
        for layout in _all_layouts(prs):                 # 只留「仅标题」「标题幻灯片」两个版式可用
            if layout.name not in ("Title Only", "Title Slide"):
                for ph in list(layout.placeholders):
                    if ph.placeholder_format.type not in (PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER,
                                                          PP_PLACEHOLDER.SLIDE_NUMBER):
                        ph._element.getparent().remove(ph._element)
        picks = outline.pick_layouts(prs)
        assert picks["content"] is None and picks["title_only"] == 5 and picks["cover"] == 0
        result = outline.build_from_outline(prs, OUTLINE)
        assert result["warnings"] == ["模板没有「标题 + 正文」的版式，正文改用文本框"]
        reopened = _save_and_reopen(prs, tmp_path)
        content = reopened.slides[1]
        assert content.slide_layout.name == "Title Only"
        assert content.shapes.title.text_frame.text == "一、核心进展"
        assert [ph.placeholder_format.idx for ph in content.placeholders] == [0]
        box = next(shape for shape in content.shapes if shape.name == "Outline Body")
        assert not box.is_placeholder
        assert (box.left, box.top) == (Inches(0.6), Inches(1.8)) and box.width == Inches(10) - Inches(1.2)
        assert box.text_frame.word_wrap is True
        paragraphs = box.text_frame.paragraphs
        assert [p.level for p in paragraphs] == [0, 1, 2, 0]
        assert all(run.font.size == Pt(20) for p in paragraphs for run in p.runs)
        assert paragraphs[0]._p.pPr.find(qn("a:buChar")) is not None      # 文本框没有继承来源，补项目符号
        table_slide = reopened.slides[2]
        assert [ph.placeholder_format.idx for ph in table_slide.placeholders] == [0]
        assert _table_shape(table_slide).top == Inches(1.8)

    def test_fallback_blank_layout_uses_textboxes(self, tmp_path):
        prs = Presentation()
        _drop_placeholders(prs, {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.SUBTITLE,
                                 PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT})
        result = outline.build_from_outline(prs, OUTLINE)
        assert result["warnings"] == [
            "模板没有带标题的版式，标题和正文都改用文本框",
            "模板没有「标题 + 副标题」的封面版式，首页按内容页生成",
        ]
        reopened = _save_and_reopen(prs, tmp_path)
        cover, content = reopened.slides[0], reopened.slides[1]
        assert list(cover.placeholders) == [] and list(content.placeholders) == []
        title_box = next(shape for shape in cover.shapes if shape.name == "Outline Title")
        assert title_box.text_frame.text == "2024 年度总结"
        run = title_box.text_frame.paragraphs[0].runs[0]
        assert run.font.size == Pt(32) and run.font.bold is True
        body_box = next(shape for shape in cover.shapes if shape.name == "Outline Body")
        assert [p.text for p in body_box.text_frame.paragraphs] == ["汇报人：产品部", "2025 年 1 月"]
        assert all(run.font.size == Pt(20) for p in body_box.text_frame.paragraphs for run in p.runs)
        numbered = next(shape for shape in reopened.slides[4].shapes if shape.name == "Outline Body")
        assert numbered.text_frame.paragraphs[0]._p.pPr.find(qn("a:buAutoNum")) is not None

    def test_missing_cover_layout_falls_back_to_content(self, tmp_path):
        prs = Presentation()
        _drop_placeholders(prs, {PP_PLACEHOLDER.SUBTITLE})
        result = outline.build_from_outline(prs, OUTLINE)
        assert result["warnings"] == ["模板没有「标题 + 副标题」的封面版式，首页按内容页生成"]
        assert result["cover"] is False
        reopened = _save_and_reopen(prs, tmp_path)
        first = reopened.slides[0]
        assert first.slide_layout.name == "Title and Content"
        assert _body(first).text_frame.text == "汇报人：产品部\n2025 年 1 月"

    def test_partname_collision_with_non_contiguous_deck(self, tmp_path):
        prs = Presentation(str(SAMPLE))                 # slide1 / slide2 / slide3
        entries = list(prs.slides._sldIdLst)
        prs.part.drop_rel(entries[1].get(qn("r:id")))
        prs.slides._sldIdLst.remove(entries[1])         # 剩 slide1 + slide3，下一页默认会叫 slide3
        partnames = [str(slide.part.partname) for slide in prs.slides]
        assert partnames == ["/ppt/slides/slide1.xml", "/ppt/slides/slide3.xml"]
        result = outline.append_outline_slides(prs, SPEC)
        assert result["added"] == [2, 3, 4, 5, 6, 7]
        path = tmp_path / "collide.pptx"
        prs.save(str(path))
        names = zipfile.ZipFile(str(path)).namelist()
        assert len(names) == len(set(names))            # 没有重名条目
        reopened = Presentation(str(path))
        assert [_slide_label(slide) for slide in reopened.slides][2:] == [
            "2024 年度总结", "一、核心进展", "二、关键数据", "补充说明", "三、计划", "只有标题",
        ]

    def test_masters_and_layouts_byte_identical(self, tmp_path):
        shutil.copy(SAMPLE, tmp_path / "demo.pptx")
        prs = Presentation(str(tmp_path / "demo.pptx"))
        masters_before = [master._element.xml for master in prs.slide_masters]
        layouts_before = [layout._element.xml for layout in _all_layouts(prs)]
        notes_master_before = prs.part.part_related_by(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"
        ).blob
        outline.build_from_outline(prs, OUTLINE)
        assert [master._element.xml for master in prs.slide_masters] == masters_before
        assert [layout._element.xml for layout in _all_layouts(prs)] == layouts_before
        reopened = _save_and_reopen(prs, tmp_path)
        assert [master._element.xml for master in reopened.slide_masters] == masters_before
        assert [layout._element.xml for layout in _all_layouts(reopened)] == layouts_before
        assert reopened.part.part_related_by(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"
        ).blob == notes_master_before

    def test_validation_errors(self, tmp_path):
        prs = Presentation()
        with pytest.raises(ValueError, match="^append_outline_slides: slides_spec 必须是列表$"):
            outline.append_outline_slides(prs, "not a list")
        with pytest.raises(ValueError, match="^append_outline_slides: slides_spec 为空，没有可生成的页面$"):
            outline.append_outline_slides(prs, [])
        with pytest.raises(ValueError, match="^append_outline_slides: 第 2 项不是字典（str）$"):
            outline.append_outline_slides(prs, [{"title": "ok"}, "nope"])
        with pytest.raises(ValueError, match="^append_outline_slides: 第 1 项格式不正确：table 至少需要一列$"):
            outline.append_outline_slides(prs, [{"title": "t", "table": {"header": [], "rows": []}}])
        with pytest.raises(ValueError, match="^append_outline_slides: after_slide 超出范围：0（文档共 0 页，0-based）$"):
            outline.append_outline_slides(prs, SPEC, after_slide=0)
        seeded = _deck_with_slides(tmp_path, 2)
        with pytest.raises(ValueError, match="^append_outline_slides: after_slide 超出范围：2（文档共 2 页，0-based）$"):
            outline.append_outline_slides(seeded, SPEC, after_slide=2)
        with pytest.raises(ValueError, match="^append_outline_slides: after_slide 必须是整数或 None$"):
            outline.append_outline_slides(seeded, SPEC, after_slide=True)
        assert len(seeded.slides) == 2                  # 出错时文档不动
        with pytest.raises(ValueError, match="^append_outline_slides: prs 必须是 python-pptx 的 Presentation 对象$"):
            outline.append_outline_slides("prs", SPEC)

    def test_hand_written_spec_without_blocks(self, tmp_path):
        prs = Presentation()
        outline.append_outline_slides(prs, [{
            "title": "手写规格", "subtitle": "副标题降为正文", "bullets": ["字符串要点", {"text": "二级", "level": 12}],
            "paragraphs": ["段落"], "notes": "备注",
        }])
        reopened = _save_and_reopen(prs, tmp_path)
        body = reopened.slides[0].placeholders[1].text_frame
        assert [p.text for p in body.paragraphs] == ["副标题降为正文", "字符串要点", "二级", "段落"]
        assert [p.level for p in body.paragraphs] == [0, 0, 7, 0]       # level 上限 7
        assert reopened.slides[0].notes_slide.notes_text_frame.text == "备注"


# ---------- build_from_outline ----------


class TestBuildFromOutline:
    def test_rebuilds_demo_deck(self, tmp_path):
        shutil.copy(SAMPLE, tmp_path / "demo.pptx")
        prs = Presentation(str(tmp_path / "demo.pptx"))
        result = outline.build_from_outline(prs, OUTLINE)
        assert result["removed"] == 3
        assert result["added"] == [0, 1, 2, 3, 4, 5]
        assert [entry["title"] for entry in result["spec"]] == [
            "2024 年度总结", "一、核心进展", "二、关键数据", "", "三、计划", "只有标题",
        ]
        reopened = _save_and_reopen(prs, tmp_path, "rebuilt.pptx")
        assert [_slide_label(slide) for slide in reopened.slides] == [
            "2024 年度总结", "一、核心进展", "二、关键数据", "补充说明", "三、计划", "只有标题",
        ]
        assert reopened.slide_width == 12192000 and reopened.slide_height == 6858000
        assert len(_all_layouts(reopened)) == 11
        names = zipfile.ZipFile(str(tmp_path / "rebuilt.pptx")).namelist()
        assert not [name for name in names if name.startswith("ppt/media/")]   # 旧页的图片不再写入

    def test_invalid_outline_leaves_deck_untouched(self):
        prs = Presentation(str(SAMPLE))
        with pytest.raises(ValueError, match="^parse_outline: 大纲为空$"):
            outline.build_from_outline(prs, "   ")
        assert len(prs.slides) == 3
