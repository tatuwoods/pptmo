"""v0.7 batch A：操作接线 —— add_chart 补通 / paragraph_format / set_text_fit /
set_sections / replace_image.all_occurrences / inspect_xml。

edits 层经 POST /api/docs/{id}/apply 落盘、下载后重新打开断言 XML（passthrough 真的
保留了改动），agent 层经真实 _OperationStore.add_batch 校验；inspect_xml 按
test_v06_vision 的 run_stream 模式走工具循环。
"""
from __future__ import annotations

import base64
import copy
import hashlib
import io
import json
import re
import zipfile

import pytest
from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Emu

from services import agent, edits, parse

# 与 conftest._tiny_png 同一张 1x1 图；PNG_B 是另一张（内容不同）的 1x1 图
PNG_A = bytes.fromhex(
    "89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
    "0000000d49444154789c626001000000ffff03000006000557bfabd40000000049454e44ae426082"
)
PNG_B = bytes.fromhex(
    "89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
    "0000000d49444154789c6360000000020001e2a3bea50000000049454e44ae426082"
)
_SECTION_URI = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


# ---------- fixtures / helpers ----------


@pytest.fixture()
def layout_pptx(tmp_path):
    """3 页：第 1 页三段文本框 + 图片 A；第 2 页 2x2 表格；第 3 页同一张图片 A + 组内文本框。"""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    blank = prs.slide_layouts[6]
    s0 = prs.slides.add_slide(blank)
    tb = s0.shapes.add_textbox(Emu(1000000), Emu(1000000), Emu(8000000), Emu(3000000))
    tb.text_frame.text = "甲\n乙\n丙"
    s0.shapes.add_picture(io.BytesIO(PNG_A), Emu(9500000), Emu(500000), Emu(2000000), Emu(1500000))
    s1 = prs.slides.add_slide(blank)
    gfx = s1.shapes.add_table(2, 2, Emu(1000000), Emu(1000000), Emu(8000000), Emu(2000000))
    gfx.table.cell(0, 0).text = "表头\n副标题"
    gfx.table.cell(1, 1).text = "数据"
    s1.shapes.add_textbox(Emu(1000000), Emu(4000000), Emu(4000000), Emu(1000000))  # 空文本框：只在 elements 里
    s2 = prs.slides.add_slide(blank)
    s2.shapes.add_picture(io.BytesIO(PNG_A), Emu(1000000), Emu(1000000), Emu(2000000), Emu(1500000))
    grp = s2.shapes.add_group_shape()
    grp.shapes.add_textbox(Emu(3000000), Emu(3000000), Emu(3000000), Emu(500000)).text_frame.text = "组内文本"
    path = tmp_path / "layout.pptx"
    prs.save(str(path))
    return path


def _empty_textbox_id(payload) -> str:
    """空文本框的 id。v0.7 起它作为 kind=shape（has_text_frame=True）的对象出现在 objects 里，
    这样才能被看见并设置文本适配。"""
    return next(
        o["shape_id"] for o in payload["objects"]
        if o["kind"] == "shape" and o.get("has_text_frame")
    )


def _ids(pptx_path):
    objects, payload = parse.parse_pptx(str(pptx_path))
    by_text = {o.get("text"): o["shape_id"] for o in objects}
    return objects, payload, by_text


def _store_from(pptx_path, instruction="排版", scope=None):
    objects, payload = parse.parse_pptx(str(pptx_path))
    total = payload["slide_count"]
    view = agent._DeckView(
        objects=objects,
        elements=payload["elements"],
        tables=payload["tables"],
        total_slides=total,
        scope_slides=scope if scope is not None else list(range(total)),
        slide_size=payload["slide_size_emu"],
    )
    return agent._OperationStore(view, instruction, 24)


def _upload(client, path):
    with open(path, "rb") as fh:
        resp = client.post(
            "/api/docs/upload",
            files={"file": (path.name, fh.read(), "application/vnd.openxmlformats-officedocument.presentationml.presentation")},
        )
    assert resp.status_code == 200, resp.text
    return resp.json()


def _apply(client, doc_id, patches):
    return client.post(f"/api/docs/{doc_id}/apply", json={"label": "v0.7", "patches": patches})


def _download(client, doc_id, tmp_path, name="downloaded.pptx"):
    resp = client.get(f"/api/docs/{doc_id}/download")
    assert resp.status_code == 200, resp.text
    out = tmp_path / name
    out.write_bytes(resp.content)
    return out


def _zip_read(path, name: str) -> bytes:
    with zipfile.ZipFile(path) as zf:
        return zf.read(name)


def _shape(prs, slide_index: int, shape_id: str):
    return edits.find_shape(prs.slides[slide_index], shape_id)


def _pic_sha(slide, shape) -> str:
    rid = shape._element.blipFill.blip.get(qn("r:embed"))
    return hashlib.sha1(slide.part.related_part(rid).blob).hexdigest()


def _as_patch(op):
    return {k: v for k, v in op.items() if k not in ("id", "source", "meta", "before", "shape_name", "kind", "description")}


# ---------- 1. add_chart：agent 可达 ----------


def test_agent_add_chart_accepted_with_meta(demo_pptx):
    store = _store_from(demo_pptx)
    result = store.add_batch([{
        "action": "add_chart", "slide_index": 1, "chart_type": "柱状图",
        "categories": ["Q1", "Q2"], "series": [{"name": "营收", "values": [1, 2.5]}],
        "title": "营收", "bbox_emu": {"x": 1000, "y": 1000, "w": 3000000, "h": 2000000},
    }])
    assert result["accepted"] == 1, result["reasons"]
    op = store.ops[0]
    assert op["action"] == "add_chart" and op["description"] == "插入原生图表"
    assert op["chart_type"] == "column"  # 中文别名归一到规范名
    assert op["series"] == [{"name": "营收", "values": [1, 2.5]}]
    assert op["title"] == "营收" and op["bbox_emu"]["w"] == 3000000
    assert op["meta"] == {
        "slide_index": 1, "kind": "chart", "chart_type": "column", "series": 1,
        "categories": 2, "bbox_emu": {"x": 1000, "y": 1000, "w": 3000000, "h": 2000000},
    }
    assert result["accepted_operations"][0]["chart_type"] == "column"


def test_agent_add_chart_rejections(demo_pptx):
    store = _store_from(demo_pptx)
    good = {"action": "add_chart", "slide_index": 0, "chart_type": "column",
            "categories": ["a", "b"], "series": [{"name": "s", "values": [1, 2]}]}
    result = store.add_batch([
        {**good, "series": [{"name": "s", "values": [1]}]},           # 值数≠类目数
        {**good, "chart_type": "pie", "series": [{"name": "a", "values": [1, 2]}, {"name": "b", "values": [1, 2]}]},
        {**good, "chart_type": "nope"},
        {**good, "slide_index": 9},
        {**good, "series": [{"name": "s", "values": [1, "x"]}]},
        {"action": "add_chart", "chart_type": "line", "categories": ["a"], "series": [{"name": "s", "values": [1]}]},
    ])
    assert result["accepted"] == 0 and result["dropped"] == 6
    reasons = [r["reason"] for r in result["reasons"]]
    assert "series「s」的值数量（1）与类目数量（2）不一致" in reasons
    assert "饼图/环形图只支持一个 series（多余系列不会被渲染）" in reasons
    assert any("chart_type 不支持：nope" in r for r in reasons)
    assert "add_chart 需要 slide_index（且在当前处理范围内）" in reasons
    assert any("values 必须是数值列表" in r for r in reasons)


def test_agent_add_chart_dedupe_and_scope(demo_pptx):
    store = _store_from(demo_pptx)
    base = {"action": "add_chart", "slide_index": 0, "categories": ["a"],
            "series": [{"name": "s", "values": [1]}]}
    result = store.add_batch([
        {**base, "chart_type": "column"},
        {**base, "chart_type": "bar"},   # bar 与 column 同一类型 → 重复
        {**base, "chart_type": "pie"},   # 不同类型是不同操作
    ])
    assert result["accepted"] == 2 and result["dropped"] == 1
    assert result["reasons"][0]["reason"] == "已提交过相同的批量操作"
    narrow = _store_from(demo_pptx, scope=[1])
    assert narrow.add_batch([{**base, "chart_type": "pie"}])["reasons"][0]["reason"] == (
        "add_chart 需要 slide_index（且在当前处理范围内）"
    )


def test_agent_add_chart_flows_through_apply(client, demo_pptx):
    doc = _upload(client, demo_pptx)
    store = _store_from(demo_pptx)
    store.add_batch([{
        "action": "add_chart", "slide_index": 2, "chart_type": "doughnut",
        "categories": ["甲", "乙"], "series": [{"name": "占比", "values": [5, 3]}],
    }])
    resp = _apply(client, doc["doc_id"], [_as_patch(op) for op in store.ops])
    assert resp.status_code == 200, resp.text
    assert resp.json()["touched_slides"] == [2]
    charts = [o for o in client.get(f"/api/docs/{doc['doc_id']}").json()["objects"] if o.get("kind") == "chart"]
    assert charts and charts[0]["slide_index"] == 2


# ---------- 2. paragraph_format ----------


def test_paragraph_format_apply_writes_xml_and_survives_passthrough(client, tmp_path, layout_pptx):
    doc = _upload(client, layout_pptx)
    _, _, by_text = _ids(layout_pptx)
    # 上传时 current.pptx 会被重存 → 以上传后的下载件为字节基线
    base = _download(client, doc["doc_id"], tmp_path, "base.pptx")
    resp = _apply(client, doc["doc_id"], [{
        "action": "paragraph_format", "shape_id": by_text["甲\n乙\n丙"],
        "line_spacing": 1.5, "space_before_pt": 6, "space_after_pt": 4,
        "bullet": "on", "bullet_char": "▪", "indent_level": 1,
    }])
    assert resp.status_code == 200, resp.text
    assert resp.json()["touched_slides"] == [0]
    out = _download(client, doc["doc_id"], tmp_path)
    prs = Presentation(str(out))
    frame = _shape(prs, 0, by_text["甲\n乙\n丙"]).text_frame
    for paragraph in frame.paragraphs:
        pPr = paragraph._p.pPr
        assert pPr.get("lvl") == "1"
        assert pPr.find(qn("a:lnSpc")).find(qn("a:spcPct")).get("val") == "150000"
        assert pPr.find(qn("a:spcBef")).find(qn("a:spcPts")).get("val") == "600"
        assert pPr.find(qn("a:spcAft")).find(qn("a:spcPts")).get("val") == "400"
        assert pPr.find(qn("a:buChar")).get("char") == "▪"
        assert pPr.find(qn("a:buFont")).get("typeface") == "Arial"
    assert [p.text for p in frame.paragraphs] == ["甲", "乙", "丙"]  # 文字不动
    # 未触达的第 2 页原字节回填；被改的第 1 页走新序列化
    assert _zip_read(out, "ppt/slides/slide2.xml") == _zip_read(base, "ppt/slides/slide2.xml")
    assert _zip_read(out, "ppt/slides/slide1.xml") != _zip_read(base, "ppt/slides/slide1.xml")


def test_paragraph_format_subset_under_payload(tmp_path, layout_pptx):
    _, _, by_text = _ids(layout_pptx)
    dst = tmp_path / "subset.pptx"
    patch = {"action": "paragraph_format", "shape_id": by_text["甲\n乙\n丙"],
             "payload": {"paragraphs": [1], "line_spacing_pt": 20}}
    assert edits.apply_patches_to_file(layout_pptx, dst, [patch]) == {0}
    frame = Presentation(str(dst)).slides[0].shapes[0].text_frame
    assert frame.paragraphs[1]._p.pPr.find(qn("a:lnSpc")).find(qn("a:spcPts")).get("val") == "2000"
    assert frame.paragraphs[0]._p.pPr is None and frame.paragraphs[2]._p.pPr is None
    assert patch["meta"]["changed"] == ["line_spacing_pt"]
    assert "段落 1" in patch["meta"]["summary"]


def test_paragraph_format_table_cell_target(client, tmp_path, layout_pptx):
    doc = _upload(client, layout_pptx)
    objects, _, _ = _ids(layout_pptx)
    cell_id = next(o["shape_id"] for o in objects if o["kind"] == "table_cell" and o["text"].startswith("表头"))
    resp = _apply(client, doc["doc_id"], [{
        "action": "paragraph_format", "shape_id": cell_id, "space_after_pt": 8, "bullet": "off",
    }])
    assert resp.status_code == 200, resp.text
    assert resp.json()["touched_slides"] == [1]
    prs = Presentation(str(_download(client, doc["doc_id"], tmp_path)))
    cell = edits.find_table_cell(prs.slides[1], cell_id)
    for paragraph in cell.text_frame.paragraphs:
        assert paragraph._p.pPr.find(qn("a:spcAft")).find(qn("a:spcPts")).get("val") == "800"
        assert paragraph._p.pPr.find(qn("a:buNone")) is not None
    assert cell.text_frame.text == "表头\n副标题"


def test_paragraph_format_group_child_and_noop(tmp_path, layout_pptx):
    _, _, by_text = _ids(layout_pptx)
    inner = by_text["组内文本"]
    dst = tmp_path / "group.pptx"
    assert edits.apply_patches_to_file(layout_pptx, dst, [{
        "action": "paragraph_format", "shape_id": inner, "line_spacing": 2,
    }]) == {2}
    frame = Presentation(str(dst)).slides[2].shapes[1].shapes[0].text_frame
    assert frame.paragraphs[0]._p.pPr.find(qn("a:lnSpc")).find(qn("a:spcPct")).get("val") == "200000"
    # 同样的值再设一次：changed == [] 是合法 no-op，页面仍算触达
    again = {"action": "paragraph_format", "shape_id": inner, "line_spacing": 2}
    assert edits.apply_patches_to_file(dst, tmp_path / "again.pptx", [again]) == {2}
    assert again["meta"]["changed"] == [] and "无实际变化" in again["meta"]["summary"]


def test_paragraph_format_rejections(client, tmp_path, layout_pptx, demo_pptx):
    doc = _upload(client, layout_pptx)
    objects, _, by_text = _ids(layout_pptx)
    text_id = by_text["甲\n乙\n丙"]
    pic_id = next(o["shape_id"] for o in objects if o["kind"] == "picture")
    cell_id = next(o["shape_id"] for o in objects if o["kind"] == "table_cell")
    cases = [
        ({"action": "paragraph_format", "shape_id": text_id, "line_spacing": 9}, "超出范围 0.5–5"),
        ({"action": "paragraph_format", "shape_id": text_id, "line_spacing": 1, "line_spacing_pt": 12}, "只能二选一"),
        ({"action": "paragraph_format", "shape_id": text_id, "paragraphs": [7], "bullet": "off"}, "段落序号越界"),
        ({"action": "paragraph_format", "shape_id": text_id, "paragraphs": [0]}, "至少提供一个格式参数"),
        ({"action": "paragraph_format", "shape_id": pic_id, "line_spacing": 1.2}, "no text frame"),
        ({"action": "paragraph_format", "shape_id": cell_id, "indent_level": 11}, "indent_level 必须是 0–8"),
        ({"action": "paragraph_format", "shape_id": text_id, "bullet": "off", "bullet_char": "•"}, 'bullet_char 必须与 bullet="on" 搭配使用'),
    ]
    for patch, needle in cases:
        resp = _apply(client, doc["doc_id"], [patch])
        assert 400 <= resp.status_code < 500, (patch, resp.text)
        assert needle in resp.json()["detail"], (patch, resp.text)
    assert client.get(f"/api/docs/{doc['doc_id']}").json()["version"] == doc["version"]
    # SmartArt 节点没有 TextFrame → 明确拒绝（而不是落到 SmartArt 文本编辑的缺 after 报错）
    with pytest.raises(edits.PatchError, match="paragraph_format 不支持 SmartArt 节点"):
        edits.apply_patches_to_file(
            demo_pptx, tmp_path / "x.pptx",
            [{"action": "paragraph_format", "shape_id": "s0_id2_n0", "bullet": "off"}],
        )
    with pytest.raises(edits.PatchError, match="set_text_fit 不支持 SmartArt 节点"):
        edits.apply_patches_to_file(
            demo_pptx, tmp_path / "y.pptx",
            [{"action": "set_text_fit", "shape_id": "s0_id2_n0", "autofit": "shrink"}],
        )


def test_agent_paragraph_format_accept_and_reject(layout_pptx):
    store = _store_from(layout_pptx)
    objects, _, by_text = _ids(layout_pptx)
    text_id = by_text["甲\n乙\n丙"]
    cell_id = next(o["shape_id"] for o in objects if o["kind"] == "table_cell")
    pic_id = next(o["shape_id"] for o in objects if o["kind"] == "picture")
    result = store.add_batch([
        {"action": "paragraph_format", "shape_id": text_id, "line_spacing": 1.2, "space_after_pt": 6},
        {"action": "paragraph_format", "shape_id": cell_id, "bullet": "off"},
        {"action": "paragraph_format", "shape_id": text_id, "line_spacing": 1.2, "space_after_pt": 6},  # 重复
        {"action": "paragraph_format", "shape_id": pic_id, "line_spacing": 1.2},                      # 非文本
        {"action": "paragraph_format", "shape_id": text_id, "line_spacing": 9},                       # 超范围
        {"action": "paragraph_format", "shape_id": text_id, "line_spacing": 1, "line_spacing_pt": 12},
    ])
    assert result["accepted"] == 2 and result["dropped"] == 4, result["reasons"]
    reasons = [r["reason"] for r in result["reasons"]]
    assert "已提交过相同的批量操作" in reasons
    assert "该对象没有可编辑文本" in reasons
    assert "line_spacing 超出范围 0.5–5 倍（收到 9）" in reasons
    assert "line_spacing 与 line_spacing_pt 只能二选一" in reasons
    op = store.ops[0]
    assert op["line_spacing"] == 1.2 and op["space_after_pt"] == 6 and "paragraphs" not in op
    assert op["meta"]["kind"] == "text" and op["meta"]["slide_index"] == 0
    assert store.ops[1]["table_shape_id"] == cell_id.rsplit("_c", 1)[0]
    assert result["accepted_operations"][1]["bullet"] == "off"
    # 同一对象不同参数是不同操作
    more = store.add_batch([{"action": "paragraph_format", "shape_id": text_id, "bullet": "on", "bullet_char": "•",
                             "indent_level": 2, "paragraphs": [1]}])
    assert more["accepted"] == 1
    assert store.ops[2]["meta"]["paragraphs"] == [1] and store.ops[2]["indent_level"] == 2


def test_agent_paragraph_format_validation_details(layout_pptx):
    _, _, by_text = _ids(layout_pptx)
    text_id = by_text["甲\n乙\n丙"]
    for patch, needle in [
        ({"paragraphs": [0]}, "至少提供一个格式参数"),
        ({"bullet_char": "•"}, 'bullet_char 必须与 bullet="on" 搭配使用'),
        ({"bullet": "on", "bullet_char": "••"}, "bullet_char 必须是单个字符"),
        ({"bullet": "on", "indent_level": 1.5}, "indent_level 必须是 0–8 的整数"),
        ({"space_before_pt": 401}, "space_before_pt 超出范围 0–400pt"),
        ({"line_spacing_pt": 0.5}, "line_spacing_pt 超出范围 1–400pt"),
        ({"paragraphs": [0, "x"], "bullet": "off"}, "段落序号必须是非负整数"),
        ({"paragraphs": [], "bullet": "off"}, "paragraphs 必须是非空整数列表"),
    ]:
        result = _store_from(layout_pptx).add_batch([{"action": "paragraph_format", "shape_id": text_id, **patch}])
        assert result["accepted"] == 0 and needle in result["reasons"][0]["reason"], (patch, result["reasons"])


# ---------- 3. set_text_fit ----------


def test_set_text_fit_apply_writes_bodypr(client, tmp_path, layout_pptx):
    doc = _upload(client, layout_pptx)
    _, payload, by_text = _ids(layout_pptx)
    empty_id = _empty_textbox_id(payload)
    resp = _apply(client, doc["doc_id"], [
        {"action": "set_text_fit", "shape_id": by_text["甲\n乙\n丙"],
         "autofit": "shrink", "anchor": "middle", "word_wrap": False, "margins_pt": {"left": 7, "top": 3}},
        {"action": "set_text_fit", "shape_id": empty_id, "autofit": "resize"},  # 空文本框也可先定自适应
    ])
    assert resp.status_code == 200, resp.text
    assert resp.json()["touched_slides"] == [0, 1]
    prs = Presentation(str(_download(client, doc["doc_id"], tmp_path)))
    shape = _shape(prs, 0, by_text["甲\n乙\n丙"])
    bodyPr = shape.text_frame._txBody.bodyPr
    assert bodyPr.find(qn("a:normAutofit")) is not None
    assert bodyPr.get("anchor") == "ctr" and bodyPr.get("wrap") == "none"
    assert bodyPr.get("lIns") == "88900" and bodyPr.get("tIns") == "38100"
    assert [p.text for p in shape.text_frame.paragraphs] == ["甲", "乙", "丙"]
    assert _shape(prs, 1, empty_id).text_frame._txBody.bodyPr.find(qn("a:spAutoFit")) is not None


def test_set_text_fit_cell_rejected_and_invalid(client, layout_pptx):
    doc = _upload(client, layout_pptx)
    objects, _, by_text = _ids(layout_pptx)
    cell_id = next(o["shape_id"] for o in objects if o["kind"] == "table_cell")
    resp = _apply(client, doc["doc_id"], [{"action": "set_text_fit", "shape_id": cell_id, "autofit": "shrink"}])
    assert resp.status_code == 400
    assert "set_text_fit 不支持表格单元格" in resp.json()["detail"]
    resp = _apply(client, doc["doc_id"], [{"action": "set_text_fit", "shape_id": by_text["甲\n乙\n丙"], "autofit": "bogus"}])
    assert resp.status_code == 400
    assert 'autofit 只能是 "none" / "shrink" / "resize"' in resp.json()["detail"]
    resp = _apply(client, doc["doc_id"], [{"action": "set_text_fit", "shape_id": by_text["甲\n乙\n丙"],
                                           "margins_pt": {"left": 500}}])
    assert resp.status_code == 400
    assert "margins_pt.left 超出范围 0–400" in resp.json()["detail"]


def test_agent_set_text_fit_accept_and_reject(layout_pptx):
    _, payload, by_text = _ids(layout_pptx)
    store = _store_from(layout_pptx)
    objects = payload["objects"]
    text_id = by_text["甲\n乙\n丙"]
    cell_id = next(o["shape_id"] for o in objects if o["kind"] == "table_cell")
    pic_id = next(o["shape_id"] for o in objects if o["kind"] == "picture")
    result = store.add_batch([
        {"action": "set_text_fit", "shape_id": text_id, "autofit": "shrink", "anchor": "middle", "margins_pt": {"left": 7}},
        {"action": "set_text_fit", "shape_id": text_id, "autofit": "shrink"},                      # 参数不同 → 另一条操作
        {"action": "set_text_fit", "shape_id": text_id, "autofit": "shrink"},                      # 与上一条重复
        {"action": "set_text_fit", "shape_id": cell_id, "autofit": "shrink"},                       # 单元格
        {"action": "set_text_fit", "shape_id": pic_id, "autofit": "shrink"},                        # 图片
        {"action": "set_text_fit", "shape_id": text_id, "word_wrap": "maybe"},
    ])
    assert result["accepted"] == 2 and result["dropped"] == 4, result["reasons"]
    reasons = [r["reason"] for r in result["reasons"]]
    assert "已提交过相同的批量操作" in reasons
    assert "set_text_fit 不支持表格单元格" in reasons[1]
    assert "set_text_fit 只能作用于带文本框的形状" in reasons[2]
    assert "word_wrap 必须是布尔值" in reasons[3]
    op = store.ops[0]
    assert op["autofit"] == "shrink" and op["anchor"] == "middle" and op["margins_pt"] == {"left": 7}
    assert op["meta"]["kind"] == "text" and op["meta"]["autofit"] == "shrink"
    assert result["accepted_operations"][0]["anchor"] == "middle"
    assert store.add_batch([{"action": "set_text_fit", "shape_id": text_id, "margins_pt": {"center": 5}}])["reasons"][0][
        "reason"
    ] == "margins_pt 含未知键：center（只支持 left/top/right/bottom）"
    assert store.add_batch([{"action": "set_text_fit", "shape_id": text_id}])["reasons"][0]["reason"] == (
        "set_text_fit 至少提供一个参数（autofit / word_wrap / anchor / margins_pt）"
    )
    # 空文本框（v0.7 起是 kind=shape 的对象）允许先定自适应、再定段落格式，之后再填字
    empty_id = _empty_textbox_id(payload)
    fitted = store.add_batch([{"action": "set_text_fit", "shape_id": empty_id, "autofit": "resize"}])
    assert fitted["accepted"] == 1 and store.ops[-1]["slide_index"] == 1
    formatted = store.add_batch([{"action": "paragraph_format", "shape_id": empty_id, "bullet": "off"}])
    assert formatted["accepted"] == 1, formatted


# ---------- 4. set_sections / read_sections ----------


def _sections_xml(path) -> etree._Element:
    return etree.fromstring(_zip_read(path, "ppt/presentation.xml"))


def test_set_sections_apply_read_back(client, tmp_path, layout_pptx):
    doc = _upload(client, layout_pptx)
    base = _download(client, doc["doc_id"], tmp_path, "base.pptx")
    assert edits.read_sections(Presentation(str(base))) == []
    # "all" 需要前面还有未分配的页：1-2 + [3] 之后已无剩余 → 拒绝
    resp = _apply(client, doc["doc_id"], [{"action": "set_sections", "payload": {"sections": [
        {"name": "背景", "pages": "1-2"}, {"name": "数据", "pages": [3]}, {"name": "其余", "pages": "all"},
    ]}}])
    assert resp.status_code == 400
    assert "第 3 节「其余」没有页面" in resp.json()["detail"]
    resp = _apply(client, doc["doc_id"], [{"action": "set_sections", "payload": {"sections": [
        {"name": "背景", "pages": "1-2"}, {"name": "数据", "pages": [3]},
    ]}}])
    assert resp.status_code == 200, resp.text
    assert resp.json()["touched_slides"] == []  # 只改 presentation.xml
    out = _download(client, doc["doc_id"], tmp_path)
    prs = Presentation(str(out))
    assert edits.read_sections(prs) == [{"name": "背景", "slides": [0, 1]}, {"name": "数据", "slides": [2]}]
    root = _sections_xml(out)
    children = [etree.QName(child).localname for child in root]
    assert children[-1] == "extLst"  # schema 顺序：extLst 是 p:presentation 最后一个子元素
    ext = root.find(qn("p:extLst")).find(qn("p:ext"))
    assert ext.get("uri") == _SECTION_URI
    section_lst = ext.find("{%s}sectionLst" % _P14)
    assert section_lst.nsmap["p14"] == _P14
    sections = section_lst.findall("{%s}section" % _P14)
    assert [s.get("name") for s in sections] == ["背景", "数据"]
    assert all(re.fullmatch(r"\{[0-9A-F-]{36}\}", s.get("id")) for s in sections)
    slide_ids = [sld.get("id") for sld in prs.slides._sldIdLst]
    listed = [sid.get("id") for s in sections for sid in s.iter("{%s}sldId" % _P14)]
    assert listed == slide_ids
    # 分节不改任何页：三页 slide part 原字节一致
    for index in (1, 2, 3):
        assert _zip_read(out, f"ppt/slides/slide{index}.xml") == _zip_read(base, f"ppt/slides/slide{index}.xml")


def test_set_sections_replace_twice_and_remove(client, tmp_path, layout_pptx):
    doc = _upload(client, layout_pptx)
    first = [{"action": "set_sections", "sections": [{"name": "A", "pages": "1-3"}]}]
    second = [{"action": "set_sections", "sections": [
        {"name": "A", "pages": "1"}, {"name": "B", "pages": "2-3"},
    ]}]
    assert _apply(client, doc["doc_id"], first).status_code == 200
    assert _apply(client, doc["doc_id"], second).status_code == 200
    out = _download(client, doc["doc_id"], tmp_path)
    root = _sections_xml(out)
    exts = [e for e in root.iter(qn("p:ext")) if e.get("uri") == _SECTION_URI]
    assert len(exts) == 1
    assert len(list(exts[0].iter("{%s}sectionLst" % _P14))) == 1
    assert [etree.QName(c).localname for c in root][-1] == "extLst"
    assert [s["name"] for s in edits.read_sections(Presentation(str(out)))] == ["A", "B"]
    assert _apply(client, doc["doc_id"], [{"action": "set_sections", "sections": []}]).status_code == 200
    out = _download(client, doc["doc_id"], tmp_path)
    prs = Presentation(str(out))
    assert edits.read_sections(prs) == []
    assert prs._element.find(qn("p:extLst")) is None  # 清空后不留空 extLst
    assert len(prs.slides) == 3


def test_set_sections_keeps_other_extensions(tmp_path, layout_pptx):
    prs = Presentation(str(layout_pptx))
    ext_lst = etree.SubElement(prs._element, qn("p:extLst"))
    other = etree.SubElement(ext_lst, qn("p:ext"))
    other.set("uri", "{FFFFFFFF-0000-0000-0000-000000000000}")
    other_src = tmp_path / "other-ext.pptx"
    prs.save(str(other_src))
    dst = tmp_path / "sections.pptx"
    edits.apply_patches_to_file(other_src, dst, [{"action": "set_sections", "sections": [{"name": "全部", "pages": "all"}]}])
    root = _sections_xml(dst)
    assert [e.get("uri") for e in root.find(qn("p:extLst"))] == ["{FFFFFFFF-0000-0000-0000-000000000000}", _SECTION_URI]
    assert [etree.QName(c).localname for c in root][-1] == "extLst"
    # 取消分节只删自己的 ext，别人的保留
    edits.apply_patches_to_file(dst, tmp_path / "none.pptx", [{"action": "set_sections", "sections": []}])
    root = _sections_xml(tmp_path / "none.pptx")
    assert [e.get("uri") for e in root.find(qn("p:extLst"))] == ["{FFFFFFFF-0000-0000-0000-000000000000}"]
    assert edits.read_sections(Presentation(str(tmp_path / "none.pptx"))) == []


def test_set_sections_validation_messages(client, demo_pptx):
    doc = _upload(client, demo_pptx)
    cases = [
        ([{"name": "A", "pages": "2-3"}], "分节必须连续覆盖全部 3 页：第 1 节应从第 1 页开始"),
        ([{"name": "A", "pages": "1"}, {"name": "B", "pages": "3"}], "第 2 节应从第 2 页开始"),
        ([{"name": "A", "pages": "1"}], "第 2–3 页未分配"),
        ([{"name": "A", "pages": "1"}, {"name": "A", "pages": "2-3"}], "分节名称重复：A"),
        ([{"name": "", "pages": "1-3"}], "缺少 name"),
        ([{"name": "A" * 81, "pages": "1-3"}], "名称过长"),
        ([{"name": "A", "pages": "1,3"}], "页码不连续"),
        ([{"name": "A", "pages": "9"}], "页码超出范围"),
        ([{"name": "A", "pages": "1-3"}, {"name": "B", "pages": "all"}], "没有页面"),
        ("x", "需要 sections 列表"),
    ]
    for sections, needle in cases:
        resp = _apply(client, doc["doc_id"], [{"action": "set_sections", "sections": sections}])
        assert 400 <= resp.status_code < 500, (sections, resp.text)
        assert needle in resp.json()["detail"], (sections, resp.text)


def test_agent_set_sections_scope_and_validation(demo_pptx, tmp_path):
    store = _store_from(demo_pptx)
    result = store.add_batch([
        {"action": "set_sections", "sections": [{"name": "背景", "pages": "1-2"}, {"name": "其余", "pages": "all"}]},
        # 同名同覆盖、只是写法不同（"1,2" vs "1-2"）→ 重复
        {"action": "set_sections", "sections": [{"name": "背景", "pages": "1,2"}, {"name": "其余", "pages": "all"}]},
        {"action": "set_sections", "sections": [{"name": "A", "pages": "2-3"}]},                           # 不连续
        {"action": "set_sections", "sections": [{"name": "A", "pages": 3}]},                              # pages 类型错
        {"action": "set_sections", "sections": []},
    ])
    assert result["accepted"] == 2 and result["dropped"] == 3, result["reasons"]
    reasons = [r["reason"] for r in result["reasons"]]
    assert "已提交过相同的批量操作" in reasons
    assert any(r.startswith("分节必须连续覆盖全部 3 页：第 1 节应从第 1 页开始") for r in reasons)
    assert any("pages 无效" in r for r in reasons)
    op = store.ops[0]
    assert op["scope"] == "deck" and op["slide_index"] is None and op["description"] == "设置分节"
    assert op["sections"] == [{"name": "背景", "pages": "1-2"}, {"name": "其余", "pages": "all"}]
    assert op["meta"] == {"slide_index": None, "kind": "sections", "count": 2, "names": ["背景", "其余"]}
    assert store.ops[1]["description"] == "取消全部分节"
    # 当前页范围（无整份意图）→ 需要整份范围的提示
    narrow = _store_from(demo_pptx, scope=[0])
    assert narrow.add_batch([{"action": "set_sections", "sections": [{"name": "A", "pages": "1-3"}]}])["reasons"][0]["reason"] == (
        agent._DECK_SCOPE_HINT
    )
    # store 产出的 op 原样可被 edits 层应用
    out = tmp_path / "agent-sections.pptx"
    assert edits.apply_patches_to_file(demo_pptx, out, [_as_patch(op)]) == set()
    assert edits.read_sections(Presentation(str(out))) == [{"name": "背景", "slides": [0, 1]}, {"name": "其余", "slides": [2]}]


# ---------- 5. replace_image.all_occurrences ----------


def _new_image_patch(shape_id: str, **extra):
    return {"action": "replace_image", "shape_id": shape_id,
            "image_base64": base64.b64encode(PNG_B).decode(), **extra}


def test_replace_image_all_occurrences_via_apply(client, tmp_path, layout_pptx):
    doc = _upload(client, layout_pptx)
    objects, _, _ = _ids(layout_pptx)
    pics = [o for o in objects if o["kind"] == "picture"]
    assert [p["slide_index"] for p in pics] == [0, 2]
    target = pics[0]["shape_id"]
    patch = _new_image_patch(target, all_occurrences=True)
    resp = _apply(client, doc["doc_id"], [patch])
    assert resp.status_code == 200, resp.text
    assert resp.json()["touched_slides"] == [0, 2]
    out = _download(client, doc["doc_id"], tmp_path)
    prs = Presentation(str(out))
    new_sha = hashlib.sha1(PNG_B).hexdigest()
    for slide_index, pic in zip((0, 2), pics):
        shape = _shape(prs, slide_index, pic["shape_id"])
        assert _pic_sha(prs.slides[slide_index], shape) == new_sha
        assert shape.left == pic["bbox_emu"]["x"] and shape.width == pic["bbox_emu"]["w"]  # 帧不动
    with zipfile.ZipFile(out) as zf:  # 旧图不再被引用 → 不进包
        media = [n for n in zf.namelist() if n.startswith("ppt/media/")]
    assert media and all(_zip_read(out, n) == PNG_B for n in media)


def test_replace_image_single_default_keeps_other(client, tmp_path, layout_pptx):
    doc = _upload(client, layout_pptx)
    base = _download(client, doc["doc_id"], tmp_path, "base.pptx")
    objects, _, _ = _ids(layout_pptx)
    pics = [o for o in objects if o["kind"] == "picture"]
    resp = _apply(client, doc["doc_id"], [_new_image_patch(pics[0]["shape_id"])])
    assert resp.status_code == 200, resp.text
    assert resp.json()["touched_slides"] == [0]
    out = _download(client, doc["doc_id"], tmp_path)
    prs = Presentation(str(out))
    assert _pic_sha(prs.slides[0], _shape(prs, 0, pics[0]["shape_id"])) == hashlib.sha1(PNG_B).hexdigest()
    assert _pic_sha(prs.slides[2], _shape(prs, 2, pics[1]["shape_id"])) == hashlib.sha1(PNG_A).hexdigest()
    assert _zip_read(out, "ppt/slides/slide3.xml") == _zip_read(base, "ppt/slides/slide3.xml")
    # all_occurrences=false 与缺省一致
    resp = _apply(client, doc["doc_id"], [_new_image_patch(pics[1]["shape_id"], all_occurrences=False)])
    assert resp.status_code == 200 and resp.json()["touched_slides"] == [2]
    prs = Presentation(str(_download(client, doc["doc_id"], tmp_path)))
    assert _pic_sha(prs.slides[0], _shape(prs, 0, pics[0]["shape_id"])) == hashlib.sha1(PNG_B).hexdigest()
    assert _pic_sha(prs.slides[2], _shape(prs, 2, pics[1]["shape_id"])) == hashlib.sha1(PNG_B).hexdigest()


def test_replace_image_all_occurrences_covers_layout_and_master(tmp_path, layout_pptx):
    prs = Presentation(str(layout_pptx))
    pic_el = prs.slides[0].shapes[1]._element
    img_part = prs.slides[0].part.related_part(pic_el.blipFill.blip.get(qn("r:embed")))
    for host in (prs.slide_layouts[6], prs.slide_masters[0]):
        rid = host.part.relate_to(img_part, RT.IMAGE)
        injected = copy.deepcopy(pic_el)
        injected.blipFill.blip.set(qn("r:embed"), rid)
        host.shapes._spTree.append(injected)
    src = tmp_path / "hosts.pptx"
    prs.save(str(src))
    pic_id = f"s0_id{prs.slides[0].shapes[1].shape_id}"
    patch = _new_image_patch(pic_id, all_occurrences=True)
    touched = edits.apply_patches_to_file(src, tmp_path / "out.pptx", [patch])
    assert touched == {0, 2} and patch["meta"] == {"replaced": 4, "slides": [0, 2]}
    out = Presentation(str(tmp_path / "out.pptx"))
    new_sha = hashlib.sha1(PNG_B).hexdigest()
    for host in (out.slides[0], out.slides[2], out.slide_layouts[6], out.slide_masters[0]):
        pics = [s for s in host.shapes if str(s.shape_type).startswith("PICTURE")]
        assert pics and all(_pic_sha(host, s) == new_sha for s in pics)


def test_agent_replace_image_all_occurrences_flag(layout_pptx):
    objects, _, _ = _ids(layout_pptx)
    pic_id = next(o["shape_id"] for o in objects if o["kind"] == "picture")
    store = _store_from(layout_pptx)
    result = store.add_batch([
        {"action": "replace_image", "shape_id": pic_id, "image_path": "/tmp/logo.png", "all_occurrences": True},
        {"action": "replace_image", "shape_id": pic_id, "image_path": "/tmp/logo.png"},
        {"action": "replace_image", "shape_id": pic_id, "image_path": "/tmp/logo.png", "all_occurrences": "maybe"},
    ])
    assert result["accepted"] == 2 and result["dropped"] == 1, result["reasons"]
    assert result["reasons"][0]["reason"] == "all_occurrences 必须是布尔值（true/false）"
    flagged, plain = store.ops
    assert flagged["all_occurrences"] is True and flagged["meta"]["all_occurrences"] is True
    assert "all_occurrences" not in plain and "all_occurrences" not in plain["meta"]
    assert result["accepted_operations"][0]["all_occurrences"] is True
    assert "all_occurrences" not in result["accepted_operations"][1]
    # 显式 false 与缺省等价：同一操作（重复被挡）
    explicit = _store_from(layout_pptx).add_batch([
        {"action": "replace_image", "shape_id": pic_id, "image_path": "/tmp/logo.png", "all_occurrences": False},
    ])
    assert explicit["accepted"] == 1 and "all_occurrences" not in explicit["accepted_operations"][0]


# ---------- 6. inspect_xml ----------


_DEFAULT = object()  # _run_tools：未显式给 pptx_path 时默认用 source 本身


def _run_tools(steps, source, monkeypatch, pptx_path=_DEFAULT, scope="deck"):
    """source：解析出 objects 的文稿；pptx_path：喂给 inspect_xml 的文件（None=未接入）。"""
    objects, payload = parse.parse_pptx(str(source))
    seq = list(steps)
    seen = {"obs": []}

    def fake_stream(messages, on_token=None, temperature=0.2, max_tokens=4000):
        seen["obs"].append(messages[-1]["content"])
        parsed = seq.pop(0)
        return parsed, json.dumps(parsed, ensure_ascii=False)

    monkeypatch.setattr("services.streaming.stream_chat_json", fake_stream)
    events = []
    done = agent.run_stream(
        lambda name, data: events.append((name, data)),
        objects=objects, elements=payload["elements"], tables=payload["tables"],
        total_slides=payload["slide_count"], slide_size=payload["slide_size_emu"],
        instruction="看原始 XML", scope=scope, slide_index=0,
        pptx_path=source if pptx_path is _DEFAULT else pptx_path,
    )
    results = [data["result"] for name, data in events if name == "tool_result" and data["action"] == "inspect_xml"]
    return done, results, seen["obs"]


def test_inspect_xml_shape_slide_group_cell(demo_pptx, monkeypatch, tmp_path):
    objects, _, by_text = _ids(demo_pptx)
    title_id, inner_id, cell_id = by_text["项目进展汇报"], by_text["第一章 总体情况"], by_text["项目"]
    group_id = next(e["shape_id"] for e in parse.parse_pptx(str(demo_pptx))[1]["elements"] if e["kind"] == "group")
    steps = [
        {"thought": "看标题", "action": "inspect_xml", "args": {"shape_id": title_id}},
        {"thought": "看整页", "action": "inspect_xml", "args": {"slide_index": 1}},
        {"thought": "看组内", "action": "inspect_xml", "args": {"shape_id": inner_id}},
        {"thought": "看组", "action": "inspect_xml", "args": {"shape_id": group_id}},
        {"thought": "看单元格", "action": "inspect_xml", "args": {"shape_id": cell_id}},
        {"thought": "收尾", "action": "finish", "args": {"reply": "看完了"}},
    ]
    done, results, observations = _run_tools(steps, demo_pptx, monkeypatch)
    assert done["finished"] is True and len(results) == 5
    title, slide, inner, group, cell = results
    assert title["shape_id"] == title_id and title["slide_index"] == 0 and title["kind"] == "text"
    assert title["name"] == "TextBox 1" and title["bbox_emu"]["w"] == 6000000
    assert title["truncated"] is False and title["xml"].startswith("<p:sp ")
    assert "项目进展汇报" in title["xml"]
    assert slide["slide_index"] == 1 and slide["page"] == 2 and slide["xml"].startswith("<p:sld ")
    assert "graphicFrame" in slide["xml"] and "truncated" in slide
    assert inner["xml"].startswith("<p:sp ") and "第一章 总体情况" in inner["xml"]
    assert group["kind"] == "group" and group["xml"].startswith("<p:grpSp ")
    assert cell["kind"] == "table_cell" and cell["xml"].startswith("<a:tc ")
    assert [t["detail"] for t in done["trace"] if t["action"] == "inspect_xml"][0] == f"查看 {title_id} 的原始 XML"
    # 观察结果与喂给模型的消息里都没有文件路径
    assert "pptx" not in json.dumps(results, ensure_ascii=False)
    assert str(tmp_path) not in "".join(observations) and str(demo_pptx.parent) not in "".join(observations)


def test_inspect_xml_truncates_at_4000(tmp_path, monkeypatch):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    box = slide.shapes.add_textbox(Emu(0), Emu(0), Emu(4000000), Emu(2000000))
    box.text_frame.text = "\n".join(f"第 {i} 段文字" for i in range(400))
    path = tmp_path / "big.pptx"
    prs.save(str(path))
    full_xml = Presentation(str(path)).slides[0].shapes[0]._element.xml
    assert len(full_xml) > agent.MAX_XML_CHARS
    steps = [
        {"thought": "看", "action": "inspect_xml", "args": {"shape_id": "s0_id2"}},
        {"thought": "看页", "action": "inspect_xml", "args": {"slide_index": 0}},
        {"thought": "x", "action": "finish", "args": {"reply": "x"}},
    ]
    done, results, _ = _run_tools(steps, path, monkeypatch)
    for result in results:
        assert result["truncated"] is True and len(result["xml"]) == agent.MAX_XML_CHARS
    assert results[0]["xml"] == full_xml[: agent.MAX_XML_CHARS]
    assert "（已截断）" in [t["detail"] for t in done["trace"] if t["action"] == "inspect_xml"][0]


def test_inspect_xml_errors_and_availability(demo_pptx, monkeypatch):
    steps = [
        {"thought": "不存在", "action": "inspect_xml", "args": {"shape_id": "s0_id999"}},
        {"thought": "缺参数", "action": "inspect_xml", "args": {}},
        {"thought": "越界页", "action": "inspect_xml", "args": {"slide_index": 7}},
        {"thought": "x", "action": "finish", "args": {"reply": "x"}},
    ]
    done, results, observations = _run_tools(steps, demo_pptx, monkeypatch)
    assert results[0] == {"shape_id": "s0_id999", "error": "对象不存在，请先读取页面或使用 search_text 查找"}
    assert "inspect_xml 需要 shape_id" in results[1]["error"]
    assert results[2] == {"error": "slide_index 不在当前处理范围", "available": [0, 1, 2]}
    assert "对象不存在" in done["trace"][0]["detail"]
    # 没传 pptx_path（或文件读不了）→ 明确不可用，不抛异常、不泄露路径
    done, results, _ = _run_tools(
        [{"thought": "看", "action": "inspect_xml", "args": {"shape_id": "s0_id2"}},
         {"thought": "x", "action": "finish", "args": {"reply": "x"}}],
        demo_pptx, monkeypatch, pptx_path=None,
    )
    assert "暂不可用" in results[0]["error"] and "inspect_xml" in results[0]["hint"]
    assert done["trace"][0]["detail"] == results[0]["error"]
    objects, payload = parse.parse_pptx(str(demo_pptx))
    view = agent._DeckView(objects, payload["elements"], payload["tables"], 3, [0, 1, 2], None,
                           pptx_path=demo_pptx.parent / "missing.pptx")
    broken = view.inspect_xml({"shape_id": "s0_id2"})
    assert "文件无法读取" in broken["error"] and "missing" not in json.dumps(broken)
    # 范围外的对象
    narrow = agent._DeckView(objects, payload["elements"], payload["tables"], 3, [0], None, pptx_path=demo_pptx)
    assert narrow.inspect_xml({"shape_id": "s2_id4"}) == {"shape_id": "s2_id4", "error": "对象不在当前处理范围"}
    assert narrow.inspect_xml({"slide_index": 2}) == {"error": "slide_index 不在当前处理范围", "available": [0]}


def test_inspect_xml_registered_in_prompt_and_dispatch(demo_pptx):
    assert "inspect_xml" in agent.TOOL_NAMES
    assert "inspect_xml" in agent.ACTION_ALIASES and "read_xml" in agent.ACTION_ALIASES
    prompt = agent.SYSTEM_PROMPT
    assert 'inspect_xml {"shape_id":"s0_id2"}' in prompt and "原始 OOXML" in prompt
    assert "set_shape_style / paragraph_format" in prompt
    for needle in ("paragraph_format：", "set_text_fit：", "set_sections：", "add_chart：",
                   "all_occurrences:true", "行距/段前段后/项目符号/缩进级别", "自动缩字防溢出", "长文稿分节导航"):
        assert needle in prompt, needle
    objects, payload = parse.parse_pptx(str(demo_pptx))
    view = agent._DeckView(objects, payload["elements"], payload["tables"], 3, [0, 1, 2], None, pptx_path=demo_pptx)
    dispatched = agent._dispatch_tool("inspect_xml", {"shape_id": "s0_id2"}, view)
    assert dispatched["xml"].startswith("<p:sp ")
    assert agent._trace_detail("inspect_xml", {}, dispatched) == "查看 s0_id2 的原始 XML"
    assert agent._trace_detail("inspect_xml", {}, {"slide_index": 1, "truncated": True}) == "查看第 2 页的原始 XML（已截断）"
