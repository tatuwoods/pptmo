"""v0.7：文本排版引擎 —— 行距/段距/项目符号/缩进 + 文本框自适应/换行/锚点/内边距。

纯函数层测试：在 python-pptx 对象上设置，断言落在 XML 与「保存后重新打开」的
结果上，不依赖实现细节。重点盯 OOXML 顺序（a:pPr / a:bodyPr 子元素）和
「只改该改的」——已有 marL/indent、a:xfrm、未选中的段落一律不动。
"""
from __future__ import annotations

import json
from pathlib import Path

import pytest
from lxml import etree
from pptx import Presentation
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu

from services import text_layout


def _local(element) -> str:
    return etree.QName(element).localname


def _children(element) -> list:
    return [_local(child) for child in element]


def _deck() -> Presentation:
    """一页：3 段文本框 + 2x2 表格 + 自选图形；第二页：标题占位符 + 组内文本框。"""
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Emu(1000000), Emu(1000000), Emu(6000000), Emu(3000000))
    box.text_frame.text = "第一段\n第二段\n第三段"
    table = slide.shapes.add_table(2, 2, Emu(1000000), Emu(4500000), Emu(4000000), Emu(1000000))
    table.table.cell(0, 0).text = "表头\n副标题"
    table.table.cell(1, 1).text = "数据"
    auto = slide.shapes.add_shape(1, Emu(7000000), Emu(1000000), Emu(2000000), Emu(1000000))
    auto.text_frame.text = "自选图形"
    second = prs.slides.add_slide(prs.slide_layouts[1])
    second.shapes.title.text_frame.text = "标题"
    body = second.placeholders[1]
    body.text_frame.text = "要点甲\n要点乙\n要点丙"
    group = second.shapes.add_group_shape()
    group.shapes.add_textbox(Emu(3000000), Emu(4000000), Emu(3000000), Emu(500000)).text_frame.text = "组内文本"
    return prs


def _paragraph(shape_or_frame, index: int):
    frame = shape_or_frame.text_frame if hasattr(shape_or_frame, "text_frame") else shape_or_frame
    return frame._txBody.p_lst[index]


def _parse_fragment(xml: str):
    """解析一段 a: 命名空间的 XML 片段（包一层 root 以便声明命名空间）。"""
    wrapper = parse_xml("<root %s>%s</root>" % (nsdecls("a"), xml))
    return wrapper[0]


def _set_pPr(paragraph, xml: str) -> None:
    """整段替换 pPr（注入 python-pptx 写不出来的 exotic 结构）。"""
    old = paragraph.pPr
    new = _parse_fragment(xml)
    if old is not None:
        paragraph.remove(old)
    paragraph.insert(0, new)


def _set_bodyPr(shape_or_frame, xml: str) -> None:
    frame = shape_or_frame.text_frame if hasattr(shape_or_frame, "text_frame") else shape_or_frame
    txBody = frame._txBody
    old = txBody.bodyPr
    new = _parse_fragment(xml)
    old.addprevious(new)
    txBody.remove(old)


def _save_and_reopen(prs: Presentation, tmp_path: Path):
    path = tmp_path / "layout.pptx"
    prs.save(str(path))
    return Presentation(str(path))


# ---------- format_paragraphs ----------


class TestFormatParagraphs:
    def test_line_spacing_multiple_and_exact(self):
        frame = _deck().slides[0].shapes[0].text_frame
        result = text_layout.format_paragraphs(frame, line_spacing=1.5)
        pPr = _paragraph(frame, 0).pPr
        assert pPr.find(qn("a:lnSpc")).find(qn("a:spcPct")).get("val") == "150000"
        assert result["after"]["paragraphs"][0]["line_spacing"] == 1.5
        # 倍数 → 固定行距：同一 lnSpc 元素位置被替换成 spcPts
        result = text_layout.format_paragraphs(frame, line_spacing_pt=18)
        pPr = _paragraph(frame, 0).pPr
        assert pPr.find(qn("a:lnSpc")).find(qn("a:spcPts")).get("val") == "1800"
        assert pPr.find(qn("a:lnSpc")).find(qn("a:spcPct")) is None
        assert result["after"]["paragraphs"][0]["line_spacing_pt"] == 18.0
        assert result["after"]["paragraphs"][0]["line_spacing"] is None
        assert result["changed"] == ["line_spacing_pt"]

    def test_none_arguments_leave_existing_values(self):
        frame = _deck().slides[0].shapes[0].text_frame
        text_layout.format_paragraphs(frame, line_spacing_pt=24, space_before_pt=3)
        result = text_layout.format_paragraphs(frame, space_after_pt=8)
        paragraph = result["after"]["paragraphs"][0]
        assert paragraph["line_spacing_pt"] == 24.0 and paragraph["space_before_pt"] == 3.0
        assert paragraph["space_after_pt"] == 8.0
        assert result["changed"] == ["space_after_pt"]

    def test_space_before_and_after(self):
        frame = _deck().slides[0].shapes[0].text_frame
        text_layout.format_paragraphs(frame, paragraphs=[1], space_before_pt=6, space_after_pt=0)
        pPr = _paragraph(frame, 1).pPr
        assert pPr.find(qn("a:spcBef")).find(qn("a:spcPts")).get("val") == "600"
        assert pPr.find(qn("a:spcAft")).find(qn("a:spcPts")).get("val") == "0"
        assert _paragraph(frame, 0).pPr is None  # 未选中的段落不动

    def test_bullet_on_writes_font_char_and_hanging_indent(self):
        frame = _deck().slides[0].shapes[0].text_frame
        result = text_layout.format_paragraphs(frame, bullet="on")
        pPr = _paragraph(frame, 0).pPr
        assert pPr.get("marL") == "342900" and pPr.get("indent") == "-342900"
        assert pPr.find(qn("a:buFont")).get("typeface") == "Arial"
        assert pPr.find(qn("a:buChar")).get("char") == "•"
        assert _children(pPr) == ["buFont", "buChar"]
        assert result["after"]["paragraphs"][0]["bullet"] == "on"
        assert result["after"]["paragraphs"][0]["bullet_char"] == "•"
        assert result["changed"] == ["bullet"]

    def test_bullet_on_uses_new_indent_level_for_margin(self):
        frame = _deck().slides[0].shapes[0].text_frame
        text_layout.format_paragraphs(frame, paragraphs=[2], bullet="on", indent_level=2)
        pPr = _paragraph(frame, 2).pPr
        assert pPr.get("lvl") == "2"
        assert pPr.get("marL") == str(342900 + 457200 * 2) and pPr.get("indent") == "-342900"
        # 已有级别但本次不改：沿用现有级别
        text_layout.format_paragraphs(frame, paragraphs=[1], bullet="on")
        assert _paragraph(frame, 1).pPr.get("marL") == "342900"

    def test_bullet_on_custom_char_and_replaces_other_kinds(self):
        frame = _deck().slides[0].shapes[0].text_frame
        _set_pPr(_paragraph(frame, 0), """
            <a:pPr marL="0" indent="0">
              <a:spcAft><a:spcPts val="300"/></a:spcAft>
              <a:buClr><a:srgbClr val="FF0000"/></a:buClr>
              <a:buSzPct val="80000"/>
              <a:buFont typeface="Wingdings"/>
              <a:buChar char="§"/>
              <a:tabLst><a:tab pos="914400" algn="l"/></a:tabLst>
              <a:defRPr sz="1800"/>
            </a:pPr>""")
        result = text_layout.format_paragraphs(frame, bullet="on", bullet_char="▶", space_before_pt=4)
        pPr = _paragraph(frame, 0).pPr
        assert _children(pPr) == [
            "spcBef", "spcAft", "buClr", "buSzPct", "buFont", "buChar", "tabLst", "defRPr",
        ]
        assert pPr.find(qn("a:buFont")).get("typeface") == "Arial"   # Wingdings 被换掉
        assert pPr.find(qn("a:buChar")).get("char") == "▶"
        assert pPr.get("marL") == "0" and pPr.get("indent") == "0"    # 已有缩进不动
        assert result["after"]["paragraphs"][0]["bullet_char"] == "▶"

    def test_bullet_on_replaces_auto_number_and_none(self):
        prs = _deck()
        frame = prs.slides[1].placeholders[1].text_frame
        _set_pPr(_paragraph(frame, 0), '<a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr>')
        _set_pPr(_paragraph(frame, 1), '<a:pPr><a:buNone/></a:pPr>')
        before = text_layout.get_text_layout(frame)["paragraphs"]
        assert [p["bullet"] for p in before[:2]] == ["on", "off"]
        text_layout.format_paragraphs(frame, bullet="on")
        for index in (0, 1):
            assert _children(_paragraph(frame, index).pPr) == ["buFont", "buChar"]
        after = text_layout.get_text_layout(frame)["paragraphs"]
        assert after[0]["bullet"] == "on" and after[0]["bullet_char"] == "•"

    def test_bullet_off_keeps_indent_and_font(self):
        frame = _deck().slides[0].shapes[0].text_frame
        text_layout.format_paragraphs(frame, bullet="on")
        result = text_layout.format_paragraphs(frame, bullet="off")
        pPr = _paragraph(frame, 0).pPr
        assert pPr.find(qn("a:buNone")) is not None
        assert pPr.find(qn("a:buChar")) is None and pPr.find(qn("a:buFont")) is not None
        assert pPr.get("marL") == "342900" and pPr.get("indent") == "-342900"
        assert result["changed"] == ["bullet"]
        assert result["after"]["paragraphs"][0]["bullet"] == "off"
        # 再关一次：仍只有一个 buNone
        text_layout.format_paragraphs(frame, bullet="off")
        assert _children(_paragraph(frame, 0).pPr) == ["buFont", "buNone"]

    def test_indent_level_attribute(self):
        frame = _deck().slides[0].shapes[0].text_frame
        text_layout.format_paragraphs(frame, paragraphs=[0], indent_level=3)
        text_layout.format_paragraphs(frame, paragraphs=[1], indent_level=0)
        assert _paragraph(frame, 0).pPr.get("lvl") == "3"
        assert _paragraph(frame, 1).pPr.get("lvl") == "0"
        assert text_layout.get_text_layout(frame)["paragraphs"][0]["level"] == 3

    def test_paragraph_selection_and_duplicates(self):
        frame = _deck().slides[0].shapes[0].text_frame
        result = text_layout.format_paragraphs(frame, paragraphs=[2, 0, 2], line_spacing=2)
        assert [p["index"] for p in result["after"]["paragraphs"]] == [2, 0]
        assert _paragraph(frame, 1).pPr is None
        assert _paragraph(frame, 2).pPr.find(qn("a:lnSpc")).find(qn("a:spcPct")).get("val") == "200000"
        assert "段落 2、0" in result["summary"]

    def test_table_cell_text_frame(self, tmp_path):
        prs = _deck()
        cell = prs.slides[0].shapes[1].table.cell(0, 0)
        result = text_layout.format_paragraphs(cell.text_frame, line_spacing=1.2, bullet="on")
        assert result["changed"] == ["line_spacing", "bullet"]
        reopened = _save_and_reopen(prs, tmp_path).slides[0].shapes[1].table.cell(0, 0)
        pPr = reopened.text_frame._txBody.p_lst[0].pPr
        assert pPr.find(qn("a:lnSpc")).find(qn("a:spcPct")).get("val") == "120000"
        assert pPr.find(qn("a:buChar")).get("char") == "•"

    def test_xfrm_body_and_text_untouched_and_survives_reopen(self, tmp_path):
        prs = _deck()
        shape = prs.slides[0].shapes[0]
        spPr_before = etree.tostring(shape._element.spPr)
        body_before = etree.tostring(shape.text_frame._txBody.bodyPr)
        text_layout.format_paragraphs(
            shape.text_frame, line_spacing=1.5, space_before_pt=6, bullet="on", indent_level=1,
        )
        assert etree.tostring(shape._element.spPr) == spPr_before
        assert etree.tostring(shape.text_frame._txBody.bodyPr) == body_before
        expected = [etree.tostring(p) for p in shape.text_frame._txBody.p_lst]
        reopened = _save_and_reopen(prs, tmp_path).slides[0].shapes[0]
        assert [etree.tostring(p) for p in reopened.text_frame._txBody.p_lst] == expected
        assert reopened.text_frame.text == "第一段\n第二段\n第三段"
        pPr = reopened.text_frame._txBody.p_lst[0].pPr
        assert _children(pPr) == ["lnSpc", "spcBef", "buFont", "buChar"]
        assert pPr.get("marL") == str(342900 + 457200)

    def test_idempotent(self):
        frame = _deck().slides[0].shapes[0].text_frame
        kwargs = dict(line_spacing_pt=20, space_after_pt=4, bullet="on", bullet_char="▪", indent_level=2)
        first = text_layout.format_paragraphs(frame, **kwargs)
        snapshot = etree.tostring(frame._txBody)
        second = text_layout.format_paragraphs(frame, **kwargs)
        assert etree.tostring(frame._txBody) == snapshot
        assert second["changed"] == [] and second["before"] == first["after"]
        assert second["summary"].endswith("（与当前一致，无实际变化）")

    def test_return_shape_is_json(self):
        frame = _deck().slides[0].shapes[0].text_frame
        result = text_layout.format_paragraphs(frame, paragraphs=[1], line_spacing=1.1, space_after_pt=2)
        assert set(result) == {"before", "after", "changed", "summary"}
        assert set(result["after"]) == {"paragraphs"}
        paragraph = result["after"]["paragraphs"][0]
        assert set(paragraph) == {
            "index", "level", "line_spacing", "line_spacing_pt", "space_before_pt", "space_after_pt",
            "bullet", "bullet_char", "text",
        }
        assert paragraph == {
            "index": 1, "level": 0, "line_spacing": 1.1, "line_spacing_pt": None, "space_before_pt": None,
            "space_after_pt": 2.0, "bullet": "inherited", "bullet_char": None, "text": "第二段",
        }
        assert result["changed"] == ["line_spacing", "space_after_pt"]
        assert result["summary"] == "已对段落 1 设置：行距 1.1 倍、段后 2pt"
        json.dumps(result)  # 纯 JSON 可序列化

    def test_no_effective_change_when_bullet_char_differs_only(self):
        frame = _deck().slides[0].shapes[0].text_frame
        text_layout.format_paragraphs(frame, bullet="on")
        assert text_layout.format_paragraphs(frame, bullet="on")["changed"] == []
        assert text_layout.format_paragraphs(frame, bullet="on", bullet_char="▶")["changed"] == ["bullet"]

    def test_invalid_index_does_not_touch_any_paragraph(self):
        frame = _deck().slides[0].shapes[0].text_frame
        with pytest.raises(ValueError, match="段落序号越界：3（有效范围 0–2）"):
            text_layout.format_paragraphs(frame, paragraphs=[0, 3], line_spacing=2)
        assert all(p.pPr is None for p in frame._txBody.p_lst)


class TestFormatParagraphsValidation:
    def _frame(self):
        return _deck().slides[0].shapes[0].text_frame

    @pytest.mark.parametrize("kwargs, message", [
        (dict(), "至少提供一个格式参数"),
        (dict(line_spacing=1.5, line_spacing_pt=18), "line_spacing 与 line_spacing_pt 只能二选一"),
        (dict(line_spacing=0.4), "line_spacing 超出范围 0.5–5（收到 0.4）"),
        (dict(line_spacing=5.5), "line_spacing 超出范围"),
        (dict(line_spacing="1.5"), "line_spacing 必须是数字（收到 '1.5'）"),
        (dict(line_spacing=True), "line_spacing 必须是数字"),
        (dict(line_spacing_pt=0), "line_spacing_pt 超出范围 1–400（收到 0）"),
        (dict(line_spacing_pt=401), "line_spacing_pt 超出范围"),
        (dict(space_before_pt=-1), "space_before_pt 超出范围 0–400（收到 -1）"),
        (dict(space_after_pt=400.5), "space_after_pt 超出范围 0–400"),
        (dict(space_before_pt=None, space_after_pt=None), "至少提供一个格式参数"),
        (dict(bullet="yes"), 'bullet 只能是 "on" / "off"（收到'),
        (dict(bullet=1), 'bullet 只能是 "on" / "off"'),
        (dict(bullet_char="▶"), 'bullet_char 必须与 bullet="on" 搭配使用'),
        (dict(bullet="off", bullet_char="▶"), 'bullet_char 必须与 bullet="on" 搭配使用'),
        (dict(bullet="on", bullet_char="••"), "bullet_char 必须是单个字符（收到 '••'）"),
        (dict(bullet="on", bullet_char=""), "bullet_char 必须是单个字符"),
        (dict(indent_level=9), "indent_level 必须是 0–8 的整数（收到 9）"),
        (dict(indent_level=-1), "indent_level 必须是 0–8 的整数"),
        (dict(indent_level=1.0), "indent_level 必须是 0–8 的整数（收到 1.0）"),
        (dict(indent_level=True), "indent_level 必须是 0–8 的整数"),
        (dict(line_spacing=1.5, paragraphs=[]), "paragraphs 为空列表：至少选一段"),
        (dict(line_spacing=1.5, paragraphs="0"), "paragraphs 必须是整数列表（收到 '0'）"),
        (dict(line_spacing=1.5, paragraphs=[0.0]), "段落序号必须是整数（收到 0.0）"),
        (dict(line_spacing=1.5, paragraphs=[True]), "段落序号必须是整数（收到 True）"),
        (dict(line_spacing=1.5, paragraphs=[-1]), "段落序号越界：-1（有效范围 0–2）"),
        (dict(line_spacing=1.5, paragraphs=[5]), "段落序号越界：5（有效范围 0–2）"),
    ])
    def test_rejected(self, kwargs, message):
        frame = self._frame()
        with pytest.raises(ValueError, match="^format_paragraphs: " + message):
            text_layout.format_paragraphs(frame, **kwargs)
        assert all(p.pPr is None for p in frame._txBody.p_lst)

    def test_accepts_case_insensitive_enums_and_boundary_values(self):
        frame = self._frame()
        result = text_layout.format_paragraphs(
            frame, line_spacing=0.5, space_before_pt=400, space_after_pt=0, bullet=" ON ", indent_level=8,
        )
        paragraph = _paragraph(frame, 0).pPr
        assert paragraph.find(qn("a:lnSpc")).find(qn("a:spcPct")).get("val") == "50000"
        assert paragraph.find(qn("a:spcBef")).find(qn("a:spcPts")).get("val") == "40000"
        assert paragraph.get("lvl") == "8" and paragraph.find(qn("a:buChar")) is not None
        assert result["changed"] == ["line_spacing", "space_before_pt", "space_after_pt", "bullet", "indent_level"]
        text_layout.format_paragraphs(frame, line_spacing=5.0, line_spacing_pt=None)
        text_layout.format_paragraphs(frame, line_spacing_pt=400)

    def test_non_text_frame_rejected(self):
        with pytest.raises(ValueError, match="^format_paragraphs: text_frame 必须是 python-pptx 的 TextFrame"):
            text_layout.format_paragraphs(_deck().slides[0].shapes[0], line_spacing=1.5)  # noqa: 传了形状而非文本框


# ---------- set_text_fit ----------


class TestSetTextFit:
    def test_autofit_variants_replace_each_other(self):
        prs = _deck()
        shape = prs.slides[0].shapes[0]
        assert text_layout.get_text_layout(shape)["autofit"] == "resize"  # 新文本框默认 spAutoFit
        result = text_layout.set_text_fit(shape, autofit="shrink")
        assert _children(shape.text_frame._txBody.bodyPr) == ["normAutofit"]
        assert result["changed"] == ["autofit"] and result["after"]["autofit"] == "shrink"
        text_layout.set_text_fit(shape, autofit="none")
        assert _children(shape.text_frame._txBody.bodyPr) == ["noAutofit"]
        text_layout.set_text_fit(shape, autofit="RESIZE")
        assert _children(shape.text_frame._txBody.bodyPr) == ["spAutoFit"]
        assert text_layout.get_text_layout(shape)["autofit"] == "resize"

    def test_autofit_inserted_in_schema_order(self):
        shape = _deck().slides[0].shapes[0]
        _set_bodyPr(shape, """
            <a:bodyPr wrap="none" lIns="91440">
              <a:prstTxWarp prst="textNoShape"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstTxWarp>
              <a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>
              <a:sp3d/>
              <a:flatTx z="0"/>
              <a:extLst><a:ext uri="{00000000-0000-0000-0000-000000000000}"/></a:extLst>
            </a:bodyPr>""")
        text_layout.set_text_fit(shape, autofit="shrink")
        assert _children(shape.text_frame._txBody.bodyPr) == [
            "prstTxWarp", "normAutofit", "scene3d", "sp3d", "flatTx", "extLst",
        ]
        text_layout.set_text_fit(shape, autofit="none")
        assert _children(shape.text_frame._txBody.bodyPr)[1] == "noAutofit"
        assert shape.text_frame._txBody.bodyPr.get("lIns") == "91440"

    def test_shrink_keeps_existing_normAutofit_attributes(self):
        shape = _deck().slides[0].shapes[0]
        _set_bodyPr(shape, '<a:bodyPr><a:normAutofit fontScale="85000" lnSpcReduction="10000"/></a:bodyPr>')
        text_layout.set_text_fit(shape, autofit="shrink")
        bodyPr = shape.text_frame._txBody.bodyPr
        assert bodyPr.find(qn("a:normAutofit")).get("fontScale") == "85000"
        assert bodyPr.find(qn("a:normAutofit")).get("lnSpcReduction") == "10000"

    def test_word_wrap_and_anchor(self):
        shape = _deck().slides[0].shapes[0]
        result = text_layout.set_text_fit(shape, word_wrap=True, anchor="middle")
        bodyPr = shape.text_frame._txBody.bodyPr
        assert bodyPr.get("wrap") == "square" and bodyPr.get("anchor") == "ctr"
        assert result["changed"] == ["word_wrap", "anchor"]
        text_layout.set_text_fit(shape, word_wrap=False, anchor="top")
        assert bodyPr.get("wrap") == "none" and bodyPr.get("anchor") == "t"
        text_layout.set_text_fit(shape, anchor="bottom")
        assert bodyPr.get("anchor") == "b"
        assert bodyPr.get("wrap") == "none"  # 未给的参数不动

    def test_margins_partial_in_emu(self, tmp_path):
        prs = _deck()
        shape = prs.slides[0].shapes[0]
        result = text_layout.set_text_fit(shape, margins_pt={"left": 10, "top": 0, "bottom": 7.25})
        bodyPr = shape.text_frame._txBody.bodyPr
        assert bodyPr.get("lIns") == "127000" and bodyPr.get("tIns") == "0"
        assert bodyPr.get("bIns") == "92075" and bodyPr.get("rIns") is None
        assert result["after"]["margins_pt"] == {"left": 10.0, "top": 0.0, "right": None, "bottom": 7.25}
        result = text_layout.set_text_fit(shape, margins_pt={"right": 400})
        assert bodyPr.get("rIns") == "5080000" and bodyPr.get("lIns") == "127000"
        assert result["changed"] == ["margins_pt"]
        reopened = _save_and_reopen(prs, tmp_path).slides[0].shapes[0]
        layout = text_layout.get_text_layout(reopened)
        assert layout["margins_pt"] == {"left": 10.0, "top": 0.0, "right": 400.0, "bottom": 7.25}

    def test_accepts_text_frame_of_table_cell(self):
        prs = _deck()
        cell = prs.slides[0].shapes[1].table.cell(1, 1)
        result = text_layout.set_text_fit(cell.text_frame, autofit="none", word_wrap=True, anchor="bottom")
        assert result["before"] == {"autofit": "inherited", "word_wrap": None, "anchor": None, "margins_pt": None}
        assert result["after"] == {"autofit": "none", "word_wrap": True, "anchor": "bottom", "margins_pt": None}
        assert _children(cell.text_frame._txBody.bodyPr) == ["noAutofit"]

    def test_placeholder_and_group_child(self, tmp_path):
        prs = _deck()
        second = prs.slides[1]
        text_layout.set_text_fit(second.shapes.title, autofit="shrink", anchor="middle")
        group_child = second.shapes[2].shapes[0]
        text_layout.set_text_fit(group_child, autofit="none", margins_pt={"left": 2})
        reopened = _save_and_reopen(prs, tmp_path).slides[1]
        title_body = reopened.shapes.title.text_frame._txBody.bodyPr
        assert _children(title_body) == ["normAutofit"] and title_body.get("anchor") == "ctr"
        child_body = reopened.shapes[2].shapes[0].text_frame._txBody.bodyPr
        assert _children(child_body) == ["noAutofit"] and child_body.get("lIns") == str(2 * 12700)

    def test_xfrm_untouched(self):
        shape = _deck().slides[0].shapes[0]
        spPr_before = etree.tostring(shape._element.spPr)
        text_layout.set_text_fit(shape, autofit="resize", word_wrap=True, anchor="top", margins_pt={"left": 1})
        assert etree.tostring(shape._element.spPr) == spPr_before

    def test_idempotent_and_return_shape(self):
        shape = _deck().slides[0].shapes[0]
        kwargs = dict(autofit="shrink", word_wrap=True, anchor="middle", margins_pt={"left": 10, "bottom": 0})
        first = text_layout.set_text_fit(shape, **kwargs)
        assert set(first) == {"before", "after", "changed", "summary"}
        assert first["changed"] == ["autofit", "word_wrap", "anchor", "margins_pt"]
        assert first["summary"] == "已设置文本框：缩小文字适配、自动换行开、垂直居中、内边距 左 10pt 下 0pt"
        snapshot = etree.tostring(shape.text_frame._txBody.bodyPr)
        second = text_layout.set_text_fit(shape, **kwargs)
        assert etree.tostring(shape.text_frame._txBody.bodyPr) == snapshot
        assert second["changed"] == [] and second["before"] == first["after"]
        assert second["summary"].endswith("（与当前一致，无实际变化）")
        json.dumps(first)

    def test_rejects_non_text_targets(self):
        slide = _deck().slides[0]
        for bad in (None, "shape", slide.shapes[1], 42):
            with pytest.raises(ValueError, match="^set_text_fit: 目标必须是带 text_frame 的形状或 TextFrame"):
                text_layout.set_text_fit(bad, autofit="none")


class TestSetTextFitValidation:
    def _shape(self):
        return _deck().slides[0].shapes[0]

    @pytest.mark.parametrize("kwargs, message", [
        (dict(), "至少提供一个参数（autofit / word_wrap / anchor / margins_pt）"),
        (dict(autofit="grow"), 'autofit 只能是 "none" / "shrink" / "resize"（收到'),
        (dict(autofit=1), 'autofit 只能是 "none" / "shrink" / "resize"'),
        (dict(word_wrap=1), "word_wrap 必须是布尔值（收到 1）"),
        (dict(word_wrap="true"), "word_wrap 必须是布尔值"),
        (dict(anchor="center"), 'anchor 只能是 "top" / "middle" / "bottom"（收到'),
        (dict(anchor="t"), 'anchor 只能是 "top" / "middle" / "bottom"'),
        (dict(margins_pt=[1, 2]), "margins_pt 必须是对象，键为 left/top/right/bottom（收到 list）"),
        (dict(margins_pt={"padding": 1}), "margins_pt 含未知键：padding（只支持 left/top/right/bottom）"),
        (dict(margins_pt={}), "margins_pt 为空：至少指定一个方向"),
        (dict(margins_pt={"left": None}), "margins_pt 为空"),
        (dict(margins_pt={"left": 401}), "margins_pt.left 超出范围 0–400（收到 401）"),
        (dict(margins_pt={"top": -0.5}), "margins_pt.top 超出范围 0–400"),
        (dict(margins_pt={"bottom": "5"}), "margins_pt.bottom 必须是数字（收到 '5'）"),
        (dict(margins_pt={"left": True}), "margins_pt.left 必须是数字"),
    ])
    def test_rejected_without_mutation(self, kwargs, message):
        shape = self._shape()
        before = etree.tostring(shape.text_frame._txBody.bodyPr)
        with pytest.raises(ValueError, match="^set_text_fit: " + message):
            text_layout.set_text_fit(shape, **kwargs)
        assert etree.tostring(shape.text_frame._txBody.bodyPr) == before

    def test_none_values_in_margins_are_skipped(self):
        shape = self._shape()
        result = text_layout.set_text_fit(shape, margins_pt={"left": 5, "top": None})
        assert shape.text_frame._txBody.bodyPr.get("lIns") == "63500"
        assert result["summary"] == "已设置文本框：内边距 左 5pt"


# ---------- get_text_layout ----------


class TestGetTextLayout:
    def test_fresh_textbox(self):
        shape = _deck().slides[0].shapes[0]
        layout = text_layout.get_text_layout(shape)
        assert layout["autofit"] == "resize"
        assert layout["word_wrap"] is False and layout["anchor"] is None and layout["margins_pt"] is None
        assert layout["paragraphs"] == [
            {"index": 0, "level": 0, "line_spacing": None, "line_spacing_pt": None, "space_before_pt": None,
             "space_after_pt": None, "bullet": "inherited", "bullet_char": None, "text": "第一段"},
            {"index": 1, "level": 0, "line_spacing": None, "line_spacing_pt": None, "space_before_pt": None,
             "space_after_pt": None, "bullet": "inherited", "bullet_char": None, "text": "第二段"},
            {"index": 2, "level": 0, "line_spacing": None, "line_spacing_pt": None, "space_before_pt": None,
             "space_after_pt": None, "bullet": "inherited", "bullet_char": None, "text": "第三段"},
        ]
        assert set(layout) == {"autofit", "word_wrap", "anchor", "margins_pt", "paragraphs"}
        json.dumps(layout)

    def test_table_cell_body_is_all_inherited(self):
        frame = _deck().slides[0].shapes[1].table.cell(0, 0).text_frame
        layout = text_layout.get_text_layout(frame)
        assert layout["autofit"] == "inherited" and layout["word_wrap"] is None
        assert layout["anchor"] is None and layout["margins_pt"] is None
        assert [p["text"] for p in layout["paragraphs"]] == ["表头", "副标题"]

    def test_reads_explicit_values_of_every_kind(self, tmp_path):
        prs = _deck()
        shape = prs.slides[0].shapes[0]
        _set_bodyPr(shape, '<a:bodyPr wrap="square" anchor="b" lIns="91440" tIns="45720" rIns="182880"/>')
        _set_pPr(_paragraph(shape, 0), """
            <a:pPr lvl="2" marL="800100" indent="-342900">
              <a:lnSpc><a:spcPts val="1800"/></a:lnSpc>
              <a:spcBef><a:spcPts val="600"/></a:spcBef>
              <a:spcAft><a:spcPct val="50000"/></a:spcAft>
              <a:buFont typeface="Arial"/><a:buChar char="▶"/>
            </a:pPr>""")
        _set_pPr(_paragraph(shape, 1), """
            <a:pPr lvl="1">
              <a:lnSpc><a:spcPct val="120000"/></a:lnSpc>
              <a:spcAft><a:spcPts val="1250"/></a:spcAft>
              <a:buAutoNum type="arabicPeriod"/>
            </a:pPr>""")
        _set_pPr(_paragraph(shape, 2), '<a:pPr><a:buNone/></a:pPr>')
        shape.text_frame.paragraphs[2].runs[0].text = "很" * 45
        layout = text_layout.get_text_layout(_save_and_reopen(prs, tmp_path).slides[0].shapes[0])
        assert layout["autofit"] == "inherited" and layout["word_wrap"] is True and layout["anchor"] == "bottom"
        assert layout["margins_pt"] == {"left": 7.2, "top": 3.6, "right": 14.4, "bottom": None}
        first, second, third = layout["paragraphs"]
        assert first == {
            "index": 0, "level": 2, "line_spacing": None, "line_spacing_pt": 18.0, "space_before_pt": 6.0,
            "space_after_pt": None, "bullet": "on", "bullet_char": "▶", "text": "第一段",
        }
        assert second == {
            "index": 1, "level": 1, "line_spacing": 1.2, "line_spacing_pt": None, "space_before_pt": None,
            "space_after_pt": 12.5, "bullet": "on", "bullet_char": None, "text": "第二段",
        }
        assert third == {
            "index": 2, "level": 0, "line_spacing": None, "line_spacing_pt": None, "space_before_pt": None,
            "space_after_pt": None, "bullet": "off", "bullet_char": None, "text": "很" * 40,
        }

    def test_accepts_shape_or_text_frame_and_rejects_others(self):
        slide = _deck().slides[0]
        assert text_layout.get_text_layout(slide.shapes[0]) == text_layout.get_text_layout(slide.shapes[0].text_frame)
        for bad in (None, "shape", slide.shapes[1]):
            with pytest.raises(ValueError, match="^get_text_layout: 目标必须是带 text_frame 的形状或 TextFrame"):
                text_layout.get_text_layout(bad)
