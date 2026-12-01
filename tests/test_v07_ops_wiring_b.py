"""v0.7 batch B：操作接线（下半）—— 形状样式 / 图片编辑 / 表格样式 / 画形状 / 组合 / 表格转图表 /
大纲生成页面，v0.5 六个操作补通（切换动画 / 隐藏页 / 文档属性 / 替代文本 / lint 自修），
以及 rewrite_text / consistency_check 两个 agent 工具。

edits 层经 POST /api/docs/{id}/apply 落盘（整份 op 原样提交，与 UI / auto_apply 一致），下载后
重新打开断言 XML（passthrough 真的保留了改动）；agent 层经真实 _OperationStore.add_batch 校验；
两个工具按 test_v06_vision 的 run_stream 模式走工具循环，模型调用用假的
services.streaming.stream_chat_json。
"""
from __future__ import annotations

import io
import json
import re
import zipfile

import pytest
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.shapes.group import GroupShape
from pptx.util import Emu, Pt

from services import agent, ai, consistency, edits, parse

PNG_A = bytes.fromhex(
    "89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c489"
    "0000000d49444154789c626001000000ffff03000006000557bfabd40000000049454e44ae426082"
)
OUTLINE_MD = "# 新封面\n副标题\n\n## 要点一\n- a\n- b\n\n## 要点二\n1. x\n"
ISSUE_LINE_RE = re.compile(r"^\[(warn|info)\] .+ — .+ — .+ — 涉及 \d+ 个对象$")


# ---------- fixtures / helpers ----------


@pytest.fixture()
def style_pptx(tmp_path):
    """4 页：第 1 页标题框 + 圆角矩形 + 图片；第 2 页 3×3 数字表格；第 3 页 200pt 大字号 + 组内文本框；
    第 4 页空页。"""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    blank = prs.slide_layouts[6]
    s0 = prs.slides.add_slide(blank)
    s0.shapes.add_textbox(Emu(1000000), Emu(500000), Emu(6000000), Emu(1000000)).text_frame.text = "标题"
    s0.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(1000000), Emu(2000000), Emu(3000000), Emu(1500000))
    s0.shapes.add_picture(io.BytesIO(PNG_A), Emu(9500000), Emu(500000), Emu(2000000), Emu(1500000))
    s1 = prs.slides.add_slide(blank)
    table = s1.shapes.add_table(3, 3, Emu(1000000), Emu(1000000), Emu(6000000), Emu(2500000)).table
    for (row, col), value in {
        (0, 0): "项目", (0, 1): "Q1", (0, 2): "Q2",
        (1, 0): "甲", (1, 1): "10", (1, 2): "20",
        (2, 0): "乙", (2, 1): "5", (2, 2): "8",
    }.items():
        table.cell(row, col).text = value
    s2 = prs.slides.add_slide(blank)
    big = s2.shapes.add_textbox(Emu(1000000), Emu(1000000), Emu(4000000), Emu(2000000))
    big.text_frame.text = "大字号"
    for run in big.text_frame.paragraphs[0].runs:
        run.font.size = Pt(200)
    group = s2.shapes.add_group_shape()
    group.shapes.add_textbox(Emu(6000000), Emu(1000000), Emu(3000000), Emu(500000)).text_frame.text = "组内文本"
    prs.slides.add_slide(blank)
    path = tmp_path / "style.pptx"
    prs.save(str(path))
    return path


def _ids(pptx_path):
    objects, payload = parse.parse_pptx(str(pptx_path))
    by_text = {o.get("text"): o["shape_id"] for o in objects}
    return objects, payload, by_text


def _elem(payload, slide_index, kind, grouped=None):
    return next(
        e for e in payload["elements"]
        if e["slide_index"] == slide_index and e["kind"] == kind
        and (grouped is None or e["grouped"] == grouped)
    )


def _texts(payload, slide_index):
    """该页顶层文本/形状元素的 id，按出现顺序（v0.7 起无文字的形状 kind=shape）。"""
    return [
        e["shape_id"] for e in payload["elements"]
        if e["slide_index"] == slide_index and e["kind"] in ("text", "shape") and not e["grouped"]
    ]


def _store_from(pptx_path, instruction="样式", scope=None, limit=24):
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
    return agent._OperationStore(view, instruction, limit)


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


def _reasons(result):
    return [entry["reason"] for entry in result["reasons"]]


def _rgb(sp_pr) -> str:
    return sp_pr.find(qn("a:solidFill")).find(qn("a:srgbClr")).get("val")


def _rejects(store, action, needle, **extra):
    """一条操作被 store 拒绝且理由含 needle。"""
    result = store.add_batch([{"action": action, **extra}])
    assert result["accepted"] == 0 and needle in result["reasons"][0]["reason"], (extra, _reasons(result))


# ---------- 1. set_shape_style ----------


def test_set_shape_style_apply_writes_xml_and_survives_passthrough(client, tmp_path, style_pptx):
    doc = _upload(client, style_pptx)
    base = _download(client, doc["doc_id"], tmp_path, "base.pptx")
    _, payload, _ = _ids(style_pptx)
    _title, rect = _texts(payload, 0)
    patch = {
        "action": "set_shape_style", "shape_id": rect, "slide_index": 0,
        "fill": {"type": "gradient", "angle": 45, "stops": [{"color": "0F172A"}, {"color": "2563EB"}]},
        "line": {"color": "CBD5E1", "width_pt": 2, "dash": "dash"}, "shadow": {"on": True, "blur_pt": 6},
        "corner_radius": 0.3, "rotation": 15, "flip_h": True,
    }
    resp = _apply(client, doc["doc_id"], [patch])
    assert resp.status_code == 200, resp.text
    assert resp.json()["touched_slides"] == [0]
    out = _download(client, doc["doc_id"], tmp_path)
    shape = _shape(Presentation(str(out)), 0, rect)
    sp_pr = shape._element.spPr
    assert len(sp_pr.find(qn("a:gradFill")).find(qn("a:gsLst"))) == 2
    assert sp_pr.find(qn("a:ln")).get("w") == str(2 * 12700)
    assert sp_pr.find(qn("a:ln")).find(qn("a:prstDash")).get("val") == "dash"
    assert sp_pr.find(qn("a:effectLst")).find(qn("a:outerShdw")) is not None
    assert sp_pr.prstGeom.get("prst") == "roundRect"
    assert sp_pr.prstGeom.avLst.find(qn("a:gd")).get("fmla") == "val 30000"
    assert shape._element.xfrm.get("rot") == "900000" and shape._element.xfrm.get("flipH") == "1"
    assert _zip_read(out, "ppt/slides/slide1.xml") != _zip_read(base, "ppt/slides/slide1.xml")
    assert _zip_read(out, "ppt/slides/slide2.xml") == _zip_read(base, "ppt/slides/slide2.xml")


def test_set_shape_style_targets_and_rejections(tmp_path, style_pptx):
    _, payload, _ = _ids(style_pptx)
    title, rect = _texts(payload, 0)
    inner = _elem(payload, 2, "text", grouped=True)["shape_id"]
    group = _elem(payload, 2, "group")["shape_id"]
    dst = tmp_path / "style.pptx"
    # 文本框 / 组内子形状都能设样式；meta 精确记 before / after / changed
    tb = {"action": "set_shape_style", "shape_id": title, "fill": "FFEECC", "line": {"color": "1F4E79"}}
    assert edits.apply_patches_to_file(style_pptx, dst, [tb]) == {0}
    assert set(tb["meta"]) == {"before", "after", "changed"} and tb["meta"]["changed"] == ["fill", "line"]
    assert _rgb(_shape(Presentation(str(dst)), 0, title)._element.spPr) == "FFEECC"
    # 简写（"none" / false）在 /apply 直通里同样认：与 agent 侧共用同一套归一
    none_patch = {"action": "set_shape_style", "shape_id": rect, "fill": "none", "line": False}
    assert edits.apply_patches_to_file(dst, tmp_path / "none.pptx", [none_patch]) == {0}
    sp_pr = _shape(Presentation(str(tmp_path / "none.pptx")), 0, rect)._element.spPr
    assert sp_pr.find(qn("a:noFill")) is not None and sp_pr.find(qn("a:ln")).find(qn("a:noFill")) is not None
    inner_patch = {"action": "set_shape_style", "shape_id": inner, "line": {"none": True}, "rotation": 0}
    assert edits.apply_patches_to_file(dst, tmp_path / "inner.pptx", [inner_patch]) == {2}
    assert inner_patch["meta"]["changed"] == ["line"]  # rotation 0 已是当前值：不算变化
    again = {"action": "set_shape_style", "shape_id": inner, "line": {"none": True}}
    assert edits.apply_patches_to_file(tmp_path / "inner.pptx", tmp_path / "again.pptx", [again]) == {2}
    assert again["meta"]["changed"] == []  # 已是目标值：合法 no-op，页面仍触达
    cases = [
        ({"action": "set_shape_style", "shape_id": group, "fill": "FF0000"}, "不支持组合对象"),
        ({"action": "set_shape_style", "shape_id": "s1_id2", "fill": "FF0000"}, "表格样式请用 table_style"),
        ({"action": "set_shape_style", "shape_id": "s1_id2_c0_0", "fill": "FF0000"}, "不支持表格单元格"),
        ({"action": "set_shape_style", "shape_id": rect, "corner_radius": 0.9}, "corner_radius 超出范围"),
        ({"action": "set_shape_style", "shape_id": rect, "fill": "zzz"}, "颜色格式无效"),
        ({"action": "set_shape_style", "shape_id": rect, "rotation": 400}, "rotation 超出范围"),
        ({"action": "set_shape_style", "shape_id": rect, "flip_h": "maybe"}, "flip_h 须为布尔值"),
        ({"action": "set_shape_style", "shape_id": rect}, "至少提供一个样式参数"),
        ({"action": "set_shape_style", "shape_id": "s0_id4", "fill": "FF0000"}, "图片不支持填充"),
    ]
    for patch, needle in cases:
        with pytest.raises(edits.PatchError, match=needle):
            edits.apply_patches_to_file(style_pptx, tmp_path / "bad.pptx", [patch])
    assert not (tmp_path / "bad.pptx").exists()  # 出错时目标文件不落盘


def test_agent_set_shape_style_accept_and_reject(style_pptx, tmp_path):
    _, payload, _ = _ids(style_pptx)
    title, rect = _texts(payload, 0)
    group = _elem(payload, 2, "group")["shape_id"]
    store = _store_from(style_pptx)
    result = store.add_batch([
        {"action": "set_shape_style", "shape_id": rect, "fill": "#1a1a2e", "line": False, "shadow": True,
         "corner_radius": 0.2, "rotation": 15.0, "flip_h": "true"},
        {"action": "set_shape_style", "shape_id": rect, "fill": "1A1A2E", "line": False},  # 参数不同 → 另一条
        {"action": "set_shape_style", "shape_id": rect, "fill": "1A1A2E", "line": False},  # 重复
        {"action": "set_shape_style", "shape_id": group, "fill": "FF0000"},
        {"action": "set_shape_style", "shape_id": "s1_id2", "fill": "FF0000"},
        {"action": "set_shape_style", "shape_id": "s1_id2_c0_0", "fill": "FF0000"},
    ])
    assert result["accepted"] == 2 and result["dropped"] == 4, _reasons(result)
    assert _reasons(result) == [
        "已提交过相同的批量操作",
        f"set_shape_style 不支持组合对象：{group}；请对组内成员逐个设置（read_slides 可取组内 shape_id）",
        "set_shape_style 不支持表格：s1_id2；表格样式请用 table_style",
        "set_shape_style 不支持表格：s1_id2_c0_0；表格样式请用 table_style",
    ]
    op = store.ops[0]
    assert op["fill"] == {"type": "solid", "color": "1A1A2E"} and op["line"] == {"none": True}
    assert op["shadow"]["on"] is True and op["corner_radius"] == 0.2 and op["rotation"] == 15
    assert op["flip_h"] is True and "flip_v" not in op and op["slide_index"] == 0
    assert op["meta"]["changed_keys"] == ["fill", "line", "shadow", "corner_radius", "rotation", "flip_h"]
    assert op["description"] == "设置形状样式" and result["accepted_operations"][0]["rotation"] == 15
    # 归一后的写法引擎读得回去：store 产出的 op 原样可应用
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "o.pptx", [dict(op)]) == {0}
    assert _rgb(_shape(Presentation(str(tmp_path / "o.pptx")), 0, rect)._element.spPr) == "1A1A2E"
    for extra, needle in [
        ({"fill": "zzz"}, "颜色格式无效"),
        ({"fill": {"type": "bogus"}}, "fill.type 无效"),
        ({"fill": {"type": "gradient", "stops": [{"color": "FF0000"}]}}, "stops 须为 2..6 个"),
        ({"fill": {"type": "scheme", "value": "accent9"}}, "主题色名称无效"),
        ({"line": {"width_pt": 101}}, "line.width_pt 超出范围"),
        ({"line": {"dash": "zzz"}}, "dash 虚线样式无效"),
        ({"shadow": {"on": "maybe"}}, "shadow.on 须为布尔值"),
        ({"shadow": {"on": True, "blur_pt": 500}}, "shadow.blur_pt 超出范围"),
        ({"corner_radius": -0.1}, "corner_radius 超出范围 0–0.5"),
        ({"rotation": 361}, "rotation 超出范围 0–360"),
        ({}, "set_shape_style 至少提供一个样式参数"),
        ({"slide_index": 1, "fill": "FF0000"}, "slide_index 与对象所在页不一致"),
    ]:
        _rejects(_store_from(style_pptx), "set_shape_style", needle, shape_id=title, **extra)
    # 简写归一：fill "none" / 主题色名；shadow "off"
    short = _store_from(style_pptx)
    assert short.add_batch([
        {"action": "set_shape_style", "shape_id": title, "fill": "none"},
        {"action": "set_shape_style", "shape_id": title, "fill": "accent1", "shadow": "off"},
    ])["accepted"] == 2
    assert short.ops[0]["fill"] == {"type": "none"}
    assert short.ops[1]["fill"] == {"type": "scheme", "value": "accent1"} and short.ops[1]["shadow"] == {"on": False}
    _rejects(_store_from(style_pptx, scope=[1]), "set_shape_style", "对象不在当前处理范围",
             shape_id=title, fill="FF0000")


# ---------- 2. edit_picture ----------


def test_edit_picture_apply_and_reject(tmp_path, style_pptx):
    dst = tmp_path / "pic.pptx"
    patch = {"action": "edit_picture", "shape_id": "s0_id4",
             "crop": {"left": 0.1, "right": 0.2, "top": 0.05}, "rounded": 0.1, "border": {"color": "FF0000", "width_pt": 3}}
    assert edits.apply_patches_to_file(style_pptx, dst, [patch]) == {0}
    pic = _shape(Presentation(str(dst)), 0, "s0_id4")
    assert (pic.crop_left, pic.crop_right, pic.crop_top, pic.crop_bottom) == (0.1, 0.2, 0.05, 0)
    assert pic._element.spPr.prstGeom.get("prst") == "roundRect"
    assert pic._element.spPr.find(qn("a:ln")).get("w") == str(3 * 12700)
    assert set(patch["meta"]) == {"before", "after", "changed"} and patch["meta"]["changed"] == ["crop", "rounded", "border"]
    reset = {"action": "edit_picture", "shape_id": "s0_id4", "reset": True}
    assert edits.apply_patches_to_file(dst, tmp_path / "reset.pptx", [reset]) == {0}
    pic = _shape(Presentation(str(tmp_path / "reset.pptx")), 0, "s0_id4")
    assert (pic.crop_left, pic.crop_right) == (0, 0) and pic._element.spPr.prstGeom.get("prst") == "rect"
    for patch, needle in [
        ({"action": "edit_picture", "shape_id": "s0_id2", "rounded": 0.1}, "只能作用于图片对象"),
        ({"action": "edit_picture", "shape_id": "s0_id4", "crop": {"left": 0.5, "right": 0.5}}, "左右裁剪合计须小于 0.98"),
        ({"action": "edit_picture", "shape_id": "s0_id4", "rounded": 0.8}, "rounded 超出范围"),
        ({"action": "edit_picture", "shape_id": "s0_id4"}, "至少提供一个修改参数"),
    ]:
        with pytest.raises(edits.PatchError, match=needle):
            edits.apply_patches_to_file(style_pptx, tmp_path / "bad.pptx", [patch])


def test_agent_edit_picture_accept_and_reject(style_pptx):
    store = _store_from(style_pptx)
    result = store.add_batch([
        {"action": "edit_picture", "shape_id": "s0_id4", "crop": {"left": 0.1, "right": 0.2}, "rounded": 0.1},
        {"action": "edit_picture", "shape_id": "s0_id4", "crop": {"left": 0.1, "right": 0.2}, "rounded": 0.1},
        {"action": "edit_picture", "shape_id": "s0_id4", "reset": True},
        {"action": "edit_picture", "shape_id": "s0_id2", "rounded": 0.1},
        {"action": "edit_picture", "shape_id": "s0_id4", "crop": {"left": 0.5, "right": 0.5}},
        {"action": "edit_picture", "shape_id": "s0_id4", "crop": {"middle": 0.1}},
    ])
    assert result["accepted"] == 2 and result["dropped"] == 4, _reasons(result)
    assert _reasons(result) == [
        "已提交过相同的批量操作",
        "edit_picture 只能作用于图片对象；请用 inspect_shapes 确认 shape_id（kind=picture）",
        "左右裁剪合计须小于 0.98（收到 0.5 + 0.5）",
        "crop 含未知键：middle（只支持 left / top / right / bottom）",
    ]
    op = store.ops[0]
    assert op["crop"] == {"left": 0.1, "right": 0.2} and op["rounded"] == 0.1 and "reset" not in op
    assert op["meta"]["kind"] == "picture" and op["slide_index"] == 0 and op["meta"]["rounded"] == 0.1
    assert store.ops[1]["reset"] is True and store.ops[1]["description"] == "编辑图片"
    for extra, needle in [
        ({"crop": {"top": 1.5}}, "crop.top 超出范围 0–0.95"),
        ({"crop": "left"}, "crop 必须是对象"),
        ({"crop": {"left": None}}, "crop 不能为空"),
        ({"rounded": 0.6}, "rounded 超出范围 0–0.5"),
        ({"border": {"alpha": 0.5}}, "border.alpha 需与 color 一起给出"),
        ({"border": "zzz"}, "border.color 颜色格式无效"),
        ({"reset": "maybe"}, "reset 必须是布尔值"),
        ({}, "edit_picture 至少提供一个修改参数"),
    ]:
        _rejects(_store_from(style_pptx), "edit_picture", needle, shape_id="s0_id4", **extra)


# ---------- 3. table_style ----------


def test_table_style_apply_via_frame_and_cell_id(tmp_path, style_pptx):
    dst = tmp_path / "tbl.pptx"
    patch = {"action": "table_style", "shape_id": "s1_id2", "preset": "zebra"}
    assert edits.apply_patches_to_file(style_pptx, dst, [patch]) == {1}
    table = _shape(Presentation(str(dst)), 1, "s1_id2").table
    assert table.first_row is True and table.horz_banding is True
    assert table.cell(0, 0)._tc.tcPr.find(qn("a:solidFill")).find(qn("a:srgbClr")).get("val") == "1F2937"
    assert patch["meta"]["cells_styled"] == 9 and "header_fill" in patch["meta"]["changed"]
    cell_patch = {"action": "table_style", "shape_id": "s1_id2_c1_1", "header_fill": "FF00FF", "first_col": True}
    assert edits.apply_patches_to_file(dst, tmp_path / "cell.pptx", [cell_patch]) == {1}
    table = _shape(Presentation(str(tmp_path / "cell.pptx")), 1, "s1_id2").table
    assert table.cell(0, 0)._tc.tcPr.find(qn("a:solidFill")).find(qn("a:srgbClr")).get("val") == "FF00FF"
    assert table.first_col is True
    for patch, needle in [
        ({"action": "table_style", "shape_id": "s0_id2", "header_fill": "FF0000"}, "不是表格"),
        ({"action": "table_style", "shape_id": "s1_id2", "preset": "bogus"}, "未知预设"),
        ({"action": "table_style", "shape_id": "s1_id2", "header_fill": "GGGGGG"}, "颜色格式错误"),
        ({"action": "table_style", "shape_id": "s1_id2"}, "至少提供一个参数"),
    ]:
        with pytest.raises(edits.PatchError, match=needle):
            edits.apply_patches_to_file(style_pptx, tmp_path / "bad.pptx", [patch])


def test_agent_table_style_accept_and_reject(style_pptx, tmp_path):
    store = _store_from(style_pptx)
    result = store.add_batch([
        {"action": "table_style", "shape_id": "s1_id2", "preset": "Zebra"},
        {"action": "table_style", "shape_id": "s1_id2_c1_1", "header_fill": "none", "band": "false"},  # 单元格 id → 表格
        {"action": "table_style", "shape_id": "s1_id2", "preset": "zebra"},                             # 归一后重复
        {"action": "table_style", "shape_id": "s0_id2", "header_fill": "FF0000"},
        {"action": "table_style", "shape_id": "s1_id2", "header_fill": "GGGGGG"},
        {"action": "table_style", "shape_id": "s1_id2", "band": "maybe"},
    ])
    assert result["accepted"] == 2 and result["dropped"] == 4, _reasons(result)
    assert _reasons(result) == [
        "已提交过相同的批量操作",
        "table_style 只能作用于表格对象；请用 read_slides / read_table 找到表格 shape_id",
        "header_fill 颜色格式错误：'GGGGGG'（需要 6 位十六进制如 1F2937、{\"type\": \"scheme\", "
        "\"value\": \"accent1\"} 或 \"none\"）",
        "band 必须是布尔值（true/false，收到 'maybe'）",
    ]
    first, second = store.ops
    assert first["preset"] == "zebra" and first["shape_id"] == "s1_id2" and first["slide_index"] == 1
    assert second["shape_id"] == "s1_id2" and second["header_fill"] == "none" and second["band"] is False
    assert second["meta"]["kind"] == "table" and second["meta"]["header_fill"] == "none"
    assert result["accepted_operations"][0]["preset"] == "zebra"
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "t.pptx", [dict(second)]) == {1}
    table = _shape(Presentation(str(tmp_path / "t.pptx")), 1, "s1_id2").table
    assert table.cell(0, 0)._tc.tcPr.find(qn("a:noFill")) is not None and table.horz_banding is False
    for extra, needle in [
        ({"preset": "bogus"}, "preset 不支持"),
        ({"border": {"color": "FF0000", "width_pt": 20}}, "border.width_pt 必须是大于 0 且不超过 12"),
        ({}, "table_style 至少提供一个参数"),
        ({"slide_index": 0, "header_fill": "FF0000"}, "slide_index 与对象所在页不一致"),
    ]:
        _rejects(_store_from(style_pptx), "table_style", needle, shape_id="s1_id2", **extra)
    _rejects(_store_from(style_pptx), "table_style", "表格不存在，请先 read_slides 或 read_table 确认",
             shape_id="s9_id9", preset="zebra")
    _rejects(_store_from(style_pptx), "table_style", "缺少 shape_id")
    themed = _store_from(style_pptx)
    assert themed.add_batch([{"action": "table_style", "shape_id": "s1_id2", "header_fill": "accent1", "first_col": True}])[
        "accepted"] == 1
    assert themed.ops[0]["header_fill"] == {"type": "scheme", "value": "accent1"} and themed.ops[0]["first_col"] is True


# ---------- 4. add_shape ----------


def test_add_shape_apply_meta_id_usable_next_round(client, tmp_path, style_pptx):
    doc = _upload(client, style_pptx)
    patch = {
        "action": "add_shape", "slide_index": 0, "kind": "圆角矩形",
        "bbox_frac": {"x": 0.1, "y": 0.7, "w": 0.3, "h": 0.2}, "text": "便签", "name": "便签块",
        "fill": "FFFF00", "line": {"color": "FF0000", "width_pt": 1.5}, "corner_radius": 0.3,
    }
    resp = _apply(client, doc["doc_id"], [patch])
    assert resp.status_code == 200, resp.text
    assert resp.json()["touched_slides"] == [0]
    out = _download(client, doc["doc_id"], tmp_path)
    new_id = "s0_id5"
    created = _shape(Presentation(str(out)), 0, new_id)
    assert created.name == "便签块" and created.text_frame.text == "便签"
    sp_pr = created._element.spPr
    assert sp_pr.prstGeom.get("prst") == "roundRect" and sp_pr.prstGeom.avLst.find(qn("a:gd")).get("fmla") == "val 30000"
    assert _rgb(sp_pr) == "FFFF00" and sp_pr.find(qn("a:ln")).get("w") == str(int(1.5 * 12700))
    # 下一轮：parser 给新对象同一个 id，拿它继续提交操作
    _, payload, _ = _ids(out)
    assert any(e["shape_id"] == new_id and e["name"] == "便签块" for e in payload["elements"])
    store = _store_from(out)
    assert store.add_batch([{"action": "set_shape_style", "shape_id": new_id, "fill": "00FF00"}])["accepted"] == 1
    assert _apply(client, doc["doc_id"], [dict(store.ops[0])]).status_code == 200
    prs = Presentation(str(_download(client, doc["doc_id"], tmp_path, "next.pptx")))
    assert _rgb(_shape(prs, 0, new_id)._element.spPr) == "00FF00"


def test_add_shape_meta_and_validation(tmp_path, style_pptx):
    dst = tmp_path / "shape.pptx"
    first = {"action": "add_shape", "slide_index": 0, "kind": "rect",
             "bbox_emu": {"x": 1, "y": 1, "w": 500000, "h": 400000}}
    second = {"action": "add_shape", "slide_index": 0, "kind": "ellipse",
              "bbox_emu": {"x": 700000, "y": 1, "w": 500000, "h": 400000}}
    assert edits.apply_patches_to_file(style_pptx, dst, [first, second]) == {0}
    assert first["meta"] == {"shape_id": "s0_id5", "name": "矩形 4",
                             "bbox_emu": {"x": 1, "y": 1, "w": 500000, "h": 400000}}
    assert second["meta"]["shape_id"] == "s0_id6" and second["meta"]["name"] == "椭圆 5"  # 下一个空闲 id
    prs = Presentation(str(dst))
    for patch in (first, second):
        shape = _shape(prs, 0, patch["meta"]["shape_id"])
        assert shape.name == patch["meta"]["name"]
        assert (shape.left, shape.top, shape.width, shape.height) == (
            patch["meta"]["bbox_emu"]["x"], patch["meta"]["bbox_emu"]["y"],
            patch["meta"]["bbox_emu"]["w"], patch["meta"]["bbox_emu"]["h"],
        )
    box = {"x": 1, "y": 1, "w": 5, "h": 4}
    for patch, needle in [
        ({"action": "add_shape", "slide_index": 0, "kind": "nope", "bbox_emu": box}, "未知形状类型"),
        ({"action": "add_shape", "slide_index": 0, "kind": "rect", "bbox_emu": box, "bbox_frac": box}, "必须且只能提供一个"),
        ({"action": "add_shape", "slide_index": 0, "kind": "rect", "bbox_emu": {"x": 1, "y": 1, "w": 0, "h": 4}}, "w/h 必须大于 0"),
        ({"action": "add_shape", "slide_index": 0, "bbox_emu": box}, "add_shape 需要 kind"),
        ({"action": "add_shape", "slide_index": 0, "kind": "rect", "bbox_emu": box, "fill": "zzz"}, "颜色格式无效"),
        ({"action": "add_shape", "slide_index": 9, "kind": "rect", "bbox_emu": box}, "slide_index out of range"),
    ]:
        with pytest.raises(edits.PatchError, match=needle):
            edits.apply_patches_to_file(style_pptx, tmp_path / "bad.pptx", [patch])
    payload_patch = {"action": "add_shape", "payload": {"slide_index": 1, "kind": "ellipse",
                                                        "bbox_emu": {"x": 1, "y": 5300000, "w": 500000, "h": 400000}}}
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "payload.pptx", [payload_patch]) == {1}


def test_agent_add_shape_accept_and_reject(style_pptx):
    store = _store_from(style_pptx)
    box = {"x": 1, "y": 1, "w": 5, "h": 4}
    frac = {"x": 0.1, "y": 0.7, "w": 0.3, "h": 0.2}
    result = store.add_batch([
        {"action": "add_shape", "slide_index": 0, "kind": "圆角矩形", "bbox_frac": frac, "text": "便签",
         "fill": "ffff00", "corner_radius": 0.3},
        {"action": "add_shape", "slide_index": 0, "kind": "rounded_rectangle", "bbox_frac": frac, "text": "便签",
         "fill": "FFFF00", "corner_radius": 0.3},
        {"action": "add_shape", "slide_index": 0, "kind": "rect", "bbox_emu": {"x": 1.5, "y": 1, "w": 5, "h": 4}},
        {"action": "add_shape", "slide_index": 0, "kind": "rect", "bbox_emu": {"x": 13000000, "y": 1, "w": 5, "h": 4}},
        {"action": "add_shape", "slide_index": 0, "kind": "rect", "bbox_emu": box, "bbox_frac": frac},
        {"action": "add_shape", "kind": "rect", "bbox_emu": box},
    ])
    assert result["accepted"] == 1 and result["dropped"] == 5, _reasons(result)
    assert _reasons(result) == [
        "已提交过相同的批量操作",
        "bbox_emu.x 必须是整数 EMU（收到 1.5）",
        "bbox_emu 的起点需在页面内（0 ≤ x < 12192000，0 ≤ y < 6858000 EMU；收到 x=13000000, y=1）",
        "bbox_emu 与 bbox_frac 必须且只能提供一个（整数 EMU 坐标 / 相对页面的 0–1 小数）",
        "add_shape 需要 slide_index（且在当前处理范围内）",
    ]
    op = store.ops[0]
    assert op["kind"] == "rounded_rectangle" and op["text"] == "便签"
    assert op["bbox_emu"] == {"x": 1219200, "y": 4800600, "w": 3657600, "h": 1371600}  # bbox_frac 换算成 EMU
    assert op["fill"] == {"type": "solid", "color": "FFFF00"} and op["corner_radius"] == 0.3
    assert op["description"] == "插入圆角矩形" and op["meta"]["kind"] == "rounded_rectangle"
    assert result["accepted_operations"][0]["kind"] == "rounded_rectangle"
    for extra, needle in [
        ({"kind": "nope"}, "未知形状类型 nope"),
        ({"kind": "rect", "bbox_emu": {"x": 1, "y": 1, "w": 0, "h": 4}}, "w / h 必须大于 0"),
        ({"kind": "rect", "bbox_frac": {"x": 0.5, "y": 0.1, "w": 1.2, "h": 0.2}}, "bbox_frac.w 超出范围 0–1"),
        ({"kind": "rect", "bbox_emu": box, "text": 5}, "text 必须是字符串"),
        ({"kind": "rect", "bbox_emu": box, "name": " "}, "name 必须是非空字符串"),
        ({"kind": "rect", "bbox_emu": box, "fill": "zzz"}, "颜色格式无效"),
        ({"kind": "rect"}, "bbox_emu 与 bbox_frac 必须且只能提供一个"),
    ]:
        _rejects(_store_from(style_pptx), "add_shape", needle, slide_index=0, **extra)
    _rejects(_store_from(style_pptx, scope=[1]), "add_shape", "slide_index 不在当前处理范围",
             slide_index=0, kind="rect", bbox_emu=box)
    # 单页范围缺省落在当前页
    assert _store_from(style_pptx, scope=[1]).add_batch(
        [{"action": "add_shape", "kind": "star", "bbox_emu": box}]
    )["accepted"] == 1


# ---------- 5. add_line ----------


def test_add_line_apply_and_agent(tmp_path, style_pptx):
    dst = tmp_path / "line.pptx"
    patch = {"action": "add_line", "slide_index": 0, "x1_emu": 1000000, "y1_emu": 6000000, "x2_emu": 5000000,
             "y2_emu": 6000000, "color": "#C00000", "width_pt": 2.5, "dash": "dash", "tail": "triangle"}
    assert edits.apply_patches_to_file(style_pptx, dst, [patch]) == {0}
    assert patch["meta"] == {"shape_id": "s0_id5", "name": "线条 1"}
    line = _shape(Presentation(str(dst)), 0, patch["meta"]["shape_id"])
    assert line._element.tag.endswith("cxnSp") and line.name == "线条 1"
    ln = line._element.spPr.find(qn("a:ln"))
    assert ln.get("w") == str(31750) and ln.find(qn("a:prstDash")).get("val") == "dash"
    assert ln.find(qn("a:tailEnd")).get("type") == "triangle" and _rgb(ln) == "C00000"
    store = _store_from(style_pptx)
    result = store.add_batch([
        {"action": "add_line", "slide_index": 0, "x1_emu": 1000000, "y1_emu": 6000000, "x2_emu": 5000000,
         "y2_emu": 6000000, "color": "#C00000", "width_pt": 2.5, "dash": "Dash", "tail": "TRIANGLE"},
        {"action": "add_line", "slide_index": 0, "bbox_emu": {"x": 1000000, "y": 6000000, "w": 4000000, "h": 1000000}},
        {"action": "add_line", "slide_index": 0, "x1_emu": 1, "y1_emu": 1, "x2_emu": 1, "y2_emu": 1},
        {"action": "add_line", "slide_index": 0, "x1_emu": 1, "y1_emu": 1, "x2_emu": 2.5, "y2_emu": 1},
        {"action": "add_line", "slide_index": 0, "x1_emu": 1, "y1_emu": 1},
        {"action": "add_line", "slide_index": 0, "x1_emu": 1, "y1_emu": 1, "x2_emu": 2, "y2_emu": 3, "dash": "zzz"},
    ])
    assert result["accepted"] == 2 and result["dropped"] == 4, _reasons(result)
    assert _reasons(result) == [
        "零长度线条无效（起点与终点重合）",
        "x2_emu 必须是整数 EMU（收到 2.5）",
        "add_line 需要 x2_emu（整数 EMU；四个端点都没给时也可用 bbox_emu 表示左上 → 右下对角线）",
        "dash 虚线样式无效：'zzz'（可用 solid/dash/dot/dashDot/dashDotDot/lgDash/sysDash/sysDot）",
    ]
    op = store.ops[0]
    assert op["color"] == "C00000" and op["width_pt"] == 2.5 and op["dash"] == "dash" and op["tail"] == "triangle"
    assert "head" not in op and op["meta"]["kind"] == "line" and op["description"] == "插入线条"
    assert store.ops[1]["x2_emu"] == 5000000 and store.ops[1]["y2_emu"] == 7000000  # bbox → 左上→右下对角线
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "agent.pptx", [dict(store.ops[1])]) == {0}
    drawn = _shape(Presentation(str(tmp_path / "agent.pptx")), 0, "s0_id5")
    assert _rgb(drawn._element.spPr.find(qn("a:ln"))) == "595959"  # 没给颜色：引擎默认色
    for extra, needle in [
        ({"x1_emu": 1, "y1_emu": 1, "x2_emu": 2, "y2_emu": 3, "width_pt": 101}, "width_pt 超出范围 0–100"),
        ({"x1_emu": 1, "y1_emu": 1, "x2_emu": 2, "y2_emu": 3, "head": "big"}, "head 箭头样式无效"),
        ({"x1_emu": 1, "y1_emu": 1, "x2_emu": 2, "y2_emu": 3, "color": 5}, "color 格式无效"),
    ]:
        _rejects(_store_from(style_pptx), "add_line", needle, slide_index=0, **extra)
    _rejects(_store_from(style_pptx, scope=[1]), "add_line", "slide_index 不在当前处理范围",
             slide_index=0, x1_emu=1, y1_emu=1, x2_emu=2, y2_emu=3)


# ---------- 6. group_objects / ungroup ----------


def test_group_and_ungroup_apply_round_trip(tmp_path, style_pptx):
    _, payload, _ = _ids(style_pptx)
    group = _elem(payload, 2, "group")["shape_id"]
    title, rect = _texts(payload, 0)
    dst = tmp_path / "group.pptx"
    patch = {"action": "group_objects", "slide_index": 0, "shape_ids": [title, rect, title], "name": "标题块"}
    assert edits.apply_patches_to_file(style_pptx, dst, [patch]) == {0}
    assert patch["meta"] == {"group_id": "s0_id5", "members": [title, rect]}  # 重复 id 去重
    made = _shape(Presentation(str(dst)), 0, patch["meta"]["group_id"])
    assert isinstance(made, GroupShape) and made.name == "标题块" and len(made.shapes) == 2
    ungroup = {"action": "ungroup", "shape_id": patch["meta"]["group_id"], "slide_index": 0}
    assert edits.apply_patches_to_file(dst, tmp_path / "ungroup.pptx", [ungroup]) == {0}
    assert ungroup["meta"] == {"freed": [title, rect], "scaled": False}
    prs = Presentation(str(tmp_path / "ungroup.pptx"))
    assert edits.find_shape(prs.slides[0], patch["meta"]["group_id"]) is None
    assert _shape(prs, 0, title).text_frame.text == "标题"
    for bad, needle in [
        ({"action": "group_objects", "slide_index": 0, "shape_ids": [title]}, "需要 2–50 个对象"),
        ({"action": "group_objects", "slide_index": 0, "shape_ids": "a,b"}, "需要 shape_ids 列表"),
        ({"action": "group_objects", "slide_index": 0, "shape_ids": [title, "s1_id2_c0_0"]}, "shape not found"),
        ({"action": "ungroup", "shape_id": title}, "ungroup 需要组合对象"),
    ]:
        with pytest.raises(edits.PatchError, match=needle):
            edits.apply_patches_to_file(style_pptx, tmp_path / "bad.pptx", [bad])
    # 已有的组也能拆
    existing = {"action": "ungroup", "shape_id": group}
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "existing.pptx", [existing]) == {2}
    assert existing["meta"]["scaled"] is False and len(existing["meta"]["freed"]) == 1


def test_agent_group_ungroup_accept_and_reject(style_pptx, tmp_path):
    _, payload, _ = _ids(style_pptx)
    group = _elem(payload, 2, "group")["shape_id"]
    inner = _elem(payload, 2, "text", grouped=True)["shape_id"]
    title, rect = _texts(payload, 0)
    big = _texts(payload, 2)[0]
    store = _store_from(style_pptx)
    result = store.add_batch([
        {"action": "group_objects", "slide_index": 0, "shape_ids": [title, title, rect], "name": "标题块"},
        {"action": "group_objects", "slide_index": 0, "shape_ids": [title, rect], "name": "标题块"},  # 重复
        {"action": "group_objects", "slide_index": 0, "shape_ids": [title]},
        {"action": "group_objects", "slide_index": 0, "shape_ids": [title, "s1_id2"]},
        {"action": "group_objects", "slide_index": 0, "shape_ids": [title, "s1_id2_c0_0"]},
        {"action": "group_objects", "slide_index": 2, "shape_ids": [big, group]},  # 顶层已有的组可以再套一层
    ])
    assert result["accepted"] == 2 and result["dropped"] == 4, _reasons(result)
    assert _reasons(result) == [
        "已提交过相同的批量操作",
        "group_objects 需要 2–50 个对象（收到 1 个）",
        "group_objects 只支持同一页内的对象",
        "s1_id2_c0_0 是表格单元格，不能参与组合；表格请用表格对象 id",
    ]
    op = store.ops[0]
    assert op["shape_ids"] == [title, rect] and op["name"] == "标题块" and op["slide_index"] == 0
    assert op["description"] == "组合 2 个对象" and op["meta"]["members"] == [title, rect]
    assert result["accepted_operations"][0]["shape_ids"] == [title, rect]
    assert store.ops[1]["description"] == "组合 2 个对象" and store.ops[1]["slide_index"] == 2  # 组套组：嵌套组合
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "g.pptx", [dict(op)]) == {0}
    made = _shape(Presentation(str(tmp_path / "g.pptx")), 0, "s0_id5")
    assert isinstance(made, GroupShape) and [shape.shape_id for shape in made.shapes] == [2, 3]
    for bad, needle in [
        ({"slide_index": 0, "shape_ids": "a,b"}, "需要 shape_ids 列表"),
        ({"slide_index": 2, "shape_ids": [title, rect]}, "只支持同一页内的对象"),
        ({"slide_index": 0, "shape_ids": [title, "s1_id2_c0_0"]}, "是表格单元格，不能参与组合"),
        ({"slide_index": 0, "shape_ids": ["", rect]}, "shape_ids 含空 id"),
        ({"slide_index": 0, "shape_ids": [title, rect], "name": ""}, "name 必须是非空字符串"),
        ({"slide_index": 2, "shape_ids": [big, inner]}, "在分组内，不能再参与组合（如需调整请先 ungroup）"),
        ({"slide_index": 0, "shape_ids": [title] * 51}, "需要 2–50 个对象"),
    ]:
        _rejects(_store_from(style_pptx), "group_objects", needle, **bad)
    ungroup_store = _store_from(style_pptx)
    ungrouped = ungroup_store.add_batch([
        {"action": "ungroup", "shape_id": group},
        {"action": "ungroup", "shape_id": group},  # 重复
        {"action": "ungroup", "shape_id": big},    # 不是组合
        {"action": "ungroup", "shape_id": "s0_id9"},
    ])
    assert ungrouped["accepted"] == 1 and ungrouped["dropped"] == 3, _reasons(ungrouped)
    assert _reasons(ungrouped) == [
        "已提交过相同的批量操作",
        "ungroup 需要组合对象（kind=group）；请用 inspect_shapes 确认 shape_id",
        "对象不存在，请先 read_slides / inspect_shapes 确认",
    ]
    op = ungroup_store.ops[0]
    assert op["slide_index"] == 2 and op["meta"]["child_count"] == 1 and op["description"] == "取消组合"
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "u.pptx", [dict(op)]) == {2}
    assert edits.find_shape(Presentation(str(tmp_path / "u.pptx")).slides[2], group) is None
    _rejects(_store_from(style_pptx), "ungroup", "ungroup 缺少 shape_id")
    _rejects(_store_from(style_pptx, scope=[0]), "ungroup", "对象不在当前处理范围", shape_id=group)


# ---------- 7. chart_from_table ----------


def test_chart_from_table_apply_variants(tmp_path, style_pptx):
    dst = tmp_path / "chart.pptx"
    patch = {"action": "chart_from_table", "slide_index": 1, "table_shape_id": "s1_id2", "chart_type": "柱状图",
             "position": "below", "title": "趋势"}
    assert edits.apply_patches_to_file(style_pptx, dst, [patch]) == {1}
    assert patch["meta"]["chart_shape_id"] == "s1_id3" and patch["meta"]["series"] == 2
    assert patch["meta"]["categories"] == 2 and patch["meta"]["position"] == "below" and patch["meta"]["warnings"] == []
    prs = Presentation(str(dst))
    chart = _shape(prs, 1, patch["meta"]["chart_shape_id"])
    assert chart.has_chart and chart.chart.chart_title.text_frame.text == "趋势"
    assert [series.name for series in chart.chart.series] == ["Q1", "Q2"]
    assert _shape(prs, 1, "s1_id2").has_table and chart.top > _shape(prs, 1, "s1_id2").top  # 原表格还在，图在下方
    replace = {"action": "chart_from_table", "slide_index": 1, "table_shape_id": "s1_id2", "chart_type": "column",
               "position": "replace"}
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "replace.pptx", [replace]) == {1}
    assert replace["meta"]["position"] == "replace"
    prs = Presentation(str(tmp_path / "replace.pptx"))
    assert edits.find_shape(prs.slides[1], "s1_id2") is None  # 顶替：原表格移除
    assert _shape(prs, 1, replace["meta"]["chart_shape_id"]).has_chart
    boxed = {"action": "chart_from_table", "slide_index": 1, "table_shape_id": "s1_id2_c0_1", "chart_type": "bar_h",
             "bbox_emu": {"x": 1000000, "y": 4000000, "w": 6000000, "h": 2500000}, "categories_from": "first_row"}
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "boxed.pptx", [boxed]) == {1}
    assert boxed["meta"]["position"] == "bbox" and boxed["meta"]["series"] == 2  # first_row：首行当类目，每行一个系列
    box = {"x": 1000000, "y": 4000000, "w": 6000000, "h": 2500000}
    for bad, needle in [
        ({"chart_type": "pie"}, "只支持一个 series"),
        ({"chart_type": "nope"}, "chart_type 不支持：nope"),
        ({"chart_type": "column", "position": "left"}, "position 只能是"),
        ({"slide_index": 0, "table_shape_id": "s0_id2", "chart_type": "column"}, "需要表格对象"),
        ({"chart_type": "column", "gap_emu": -5}, "gap_emu 必须是"),
        ({"chart_type": "column", "bbox_emu": {"x": 1, "y": 1, "w": 0, "h": 4}}, "bbox_emu"),
        ({"slide_index": 0, "table_shape_id": "s1_id2", "chart_type": "column"}, "table_shape_id 与 slide_index 不一致"),
    ]:
        patch = {"action": "chart_from_table", "slide_index": 1, "table_shape_id": "s1_id2", **bad}
        with pytest.raises(edits.PatchError, match=needle):
            edits.apply_patches_to_file(style_pptx, tmp_path / "bad.pptx", [patch])


def test_agent_chart_from_table_accept_and_reject(style_pptx, tmp_path):
    store = _store_from(style_pptx)
    good = {"slide_index": 1, "table_shape_id": "s1_id2", "chart_type": "柱状图", "position": "below", "title": "趋势"}
    result = store.add_batch([
        {"action": "chart_from_table", **good},
        {"action": "chart_from_table", "table_shape_id": "s1_id2_c0_1", "chart_type": "line"},  # 单元格 id → 表格
        {"action": "chart_from_table", **good},                                                   # 重复
        {"action": "chart_from_table", "slide_index": 1, "table_shape_id": "s1_id2", "chart_type": "column",
         "replace_table": True},
        {"action": "chart_from_table", "slide_index": 1, "table_shape_id": "s1_id2", "chart_type": "nope"},
        {"action": "chart_from_table", "slide_index": 1, "table_shape_id": "s0_id2", "chart_type": "column"},
    ])
    assert result["accepted"] == 2 and result["dropped"] == 4, _reasons(result)
    assert _reasons(result) == [
        "已提交过相同的批量操作",
        "chart_from_table 不接受 replace_table（true 会删除原表格）；要顶替表格请写 position=replace"
        "（同样会移除原表格，需在 description 里说明）",
        "chart_type 不支持：nope（可选 column/bar/bar_h/line/pie/area/doughnut，即柱状/条形/折线/饼/面积/环形图）",
        "table_shape_id 不是表格；请先用 read_slides / read_table 找到表格 shape_id",
    ]
    first, second = store.ops
    assert first["chart_type"] == "column" and first["position"] == "below" and first["title"] == "趋势"
    assert first["table_shape_id"] == "s1_id2" and first["slide_index"] == 1 and first["categories_from"] == "auto"
    assert first["description"] == "表格转图表（柱状图）" and first["meta"]["kind"] == "chart"
    assert second["table_shape_id"] == "s1_id2" and second["chart_type"] == "line"
    assert second["position"] == "right" and "title" not in second and "shape_id" not in second  # 缺省值显式写入
    assert result["accepted_operations"][0]["chart_type"] == "column"
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "c.pptx", [dict(first), dict(second)]) == {1}
    prs = Presentation(str(tmp_path / "c.pptx"))
    charts = [shape for shape in prs.slides[1].shapes if getattr(shape, "has_chart", False)]
    assert len(charts) == 2 and _shape(prs, 1, "s1_id2").has_table
    for bad, needle in [
        ({"table_shape_id": "s1_id2", "chart_type": "column", "position": "left"},
         "position 只能是 right / below / replace（收到 'left'）"),
        ({"table_shape_id": "s1_id2", "chart_type": "column", "categories_from": "bogus"}, "categories_from 只能是"),
        ({"table_shape_id": "s1_id2", "chart_type": "column", "gap_emu": -5}, "gap_emu 必须是非负整数 EMU"),
        ({"table_shape_id": "s1_id2", "chart_type": "column", "width_emu": 0}, "width_emu 必须是正整数 EMU"),
        ({"table_shape_id": "s1_id2", "chart_type": "column", "bbox_emu": {"x": 1, "y": 1, "w": 0, "h": 4}},
         "w / h 必须是正整数 EMU"),
        ({"slide_index": 1, "chart_type": "column"}, "缺少 table_shape_id"),
        ({"slide_index": 0, "table_shape_id": "s1_id2", "chart_type": "column"}, "slide_index 与对象所在页不一致"),
        ({"table_shape_id": "s1_id2", "chart_type": "column", "title": "标" * 201}, "title 过长"),
        ({"table_shape_id": "s1_id2"}, "chart_type 不支持：空"),
    ]:
        _rejects(_store_from(style_pptx), "chart_from_table", needle, **bad)
    _rejects(_store_from(style_pptx, scope=[0]), "chart_from_table", "表格不在当前处理范围",
             table_shape_id="s1_id2", chart_type="column")


# ---------- 8. add_outline_slides ----------


def test_add_outline_slides_apply_insert_append_and_touched(tmp_path, style_pptx):
    dst = tmp_path / "outline.pptx"
    after0 = {"action": "add_outline_slides", "outline": OUTLINE_MD, "after_slide": 0, "cover": False}
    assert edits.apply_patches_to_file(style_pptx, dst, [after0]) == set(range(7))  # 3 新页 + 4 原页全部触达
    prs = Presentation(str(dst))
    heads = [[shape.text_frame.text for shape in slide.shapes if shape.has_text_frame][:1] for slide in prs.slides]
    assert heads == [["标题"], ["新封面"], ["要点一"], ["要点二"], [], ["大字号"], []]
    assert prs.slides[1].slide_layout.name == "Title and Content"  # cover=false：首页也按内容页
    append = {"action": "add_outline_slides", "payload": {"outline": "# 追加页\n- x\n"}}
    assert edits.apply_patches_to_file(dst, tmp_path / "append.pptx", [append]) == set(range(8))
    prs = Presentation(str(tmp_path / "append.pptx"))
    assert len(prs.slides) == 8 and prs.slides[7].shapes[0].text_frame.text == "追加页"
    # 与后续页级操作同批：页码仍按操作前的页序解析
    mixed = [
        {"action": "add_outline_slides", "outline": "# A\n- x\n", "after_slide": 0},
        {"action": "duplicate_slide", "source_slide": 1, "position": 3},
    ]
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "mixed.pptx", mixed) == set(range(5))
    prs = Presentation(str(tmp_path / "mixed.pptx"))
    heads = [[shape.text_frame.text for shape in slide.shapes if shape.has_text_frame][:1] for slide in prs.slides]
    assert heads == [["标题"], ["A"], [], ["大字号"], [], []]  # 原第 2 页（表格）复制一份插到第 4 页


def test_add_outline_slides_bad_outline_leaves_deck_unchanged(client, tmp_path, style_pptx):
    doc = _upload(client, style_pptx)
    base = _download(client, doc["doc_id"], tmp_path, "base.pptx")
    _, payload, _ = _ids(style_pptx)
    title = _texts(payload, 0)[0]
    cases = [
        ({"action": "add_outline_slides"}, "add_outline_slides 需要 outline"),
        ({"action": "add_outline_slides", "outline": "   "}, "add_outline_slides 需要 outline"),
        ({"action": "add_outline_slides", "outline": "<!-- 只有注释 -->"}, "大纲为空"),
        ({"action": "add_outline_slides", "outline": "# A\n", "after_slide": 9}, "after_slide 超出范围"),
        ({"action": "add_outline_slides", "outline": "# A\n", "after_slide": 1.5}, "after_slide 必须是 0-based 整数页码"),
        ({"action": "add_outline_slides", "outline": "# A\n", "cover": "maybe"}, "cover 必须是布尔值"),
    ]
    for patch, needle in cases:
        resp = _apply(client, doc["doc_id"], [patch])
        assert resp.status_code == 400, (patch, resp.text)
        assert needle in resp.json()["detail"], (patch, resp.text)
    # 坏大纲排在好补丁后面：整批作废，前面的文字修改也没落盘
    resp = _apply(client, doc["doc_id"], [
        {"action": "edit", "shape_id": title, "after": "改过的标题"},
        {"action": "add_outline_slides", "outline": "<!-- x -->"},
    ])
    assert resp.status_code == 400 and "大纲为空" in resp.json()["detail"]
    assert _download(client, doc["doc_id"], tmp_path).read_bytes() == base.read_bytes()
    assert client.get(f"/api/docs/{doc['doc_id']}").json()["version"] == doc["version"]
    dst = tmp_path / "direct.pptx"
    with pytest.raises(edits.PatchError, match="大纲为空"):
        edits.apply_patches_to_file(style_pptx, dst, [{"action": "add_outline_slides", "outline": "<!-- x -->"}])
    assert not dst.exists()


def test_add_outline_slides_good_outline_via_api(client, tmp_path, style_pptx):
    doc = _upload(client, style_pptx)
    base = _download(client, doc["doc_id"], tmp_path, "base.pptx")
    resp = _apply(client, doc["doc_id"], [{"action": "add_outline_slides", "outline": OUTLINE_MD, "after_slide": 0}])
    assert resp.status_code == 200, resp.text
    assert resp.json()["touched_slides"] == list(range(7))
    out = _download(client, doc["doc_id"], tmp_path)
    prs = Presentation(str(out))
    assert len(prs.slides) == 7 and prs.slides[1].slide_layout.name == "Title Slide"  # cover 缺省 true
    assert prs.slides[1].shapes[0].text_frame.text == "新封面" and prs.slides[1].shapes[1].text_frame.text == "副标题"
    body = client.get(f"/api/docs/{doc['doc_id']}").json()
    assert body["slide_count"] == 7
    texts = [o["text"] for o in body["objects"] if o["slide_index"] == 2]
    assert "要点一" in texts and "a\nb" in texts


def test_agent_add_outline_slides_accept_and_reject(style_pptx, tmp_path):
    store = _store_from(style_pptx)
    result = store.add_batch([
        {"action": "add_outline_slides", "outline": OUTLINE_MD, "after_slide": 0},
        {"action": "add_outline_slides", "outline": OUTLINE_MD, "after_slide": 0},  # 重复
        {"action": "add_outline_slides", "outline": "   "},
        {"action": "add_outline_slides", "outline": "# A\n", "after_slide": 9},
        {"action": "add_outline_slides", "outline": "# A\n", "cover": "maybe"},
        {"action": "add_outline_slides", "outline": "<!-- x -->"},
    ])
    assert result["accepted"] == 1 and result["dropped"] == 5, _reasons(result)
    assert _reasons(result) == [
        "已提交过相同的幻灯片级操作",
        "add_outline_slides 需要 outline（Markdown 大纲：# / ## / ### 标题各起一页，- 要点，> 备注）",
        "after_slide 必须在 0..3（null 表示追加到末尾）",
        "cover 必须是布尔值（true/false：首页是否按封面版式生成）",
        "大纲为空",
    ]
    op = store.ops[0]
    assert op["action"] == "add_outline_slides" and op["source"] == "agent" and op["before"] is None
    assert op["slide_index"] is None and op["after_slide"] == 0 and op["cover"] is True and op["outline"] == OUTLINE_MD
    assert op["description"] == "按大纲生成 3 页（插在第 1 页之后）"
    assert op["meta"] == {"slide_index": None, "kind": "outline", "pages": 3, "after_slide": 0, "cover": True}
    assert result["accepted_operations"][0] == {
        "id": "op1", "action": "add_outline_slides", "slide_index": None, "description": op["description"],
        "after_slide": 0, "cover": True, "pages": 3, "outline": OUTLINE_MD,
    }
    # store 产出的 op 原样可应用（整份 op，含元数据键）
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "o.pptx", [dict(op)]) == set(range(7))
    assert len(Presentation(str(tmp_path / "o.pptx")).slides) == 7
    # 缺省追加到末尾；不同位置 / 不同大纲是不同操作
    more = _store_from(style_pptx)
    assert more.add_batch([
        {"action": "add_outline_slides", "outline": "# 追加\n- x\n"},
        {"action": "add_outline_slides", "outline": "# 追加\n- x\n", "after_slide": 2, "cover": False},
    ])["accepted"] == 2
    assert more.ops[0]["after_slide"] is None and more.ops[0]["description"] == "按大纲生成 1 页（追加到末尾）"
    assert more.ops[1]["cover"] is False and more._op_summary(more.ops[0])["pages"] == 1
    narrow = _store_from(style_pptx, scope=[0])
    _rejects(narrow, "add_outline_slides", "after_slide 不在当前处理范围", outline="# A\n", after_slide=2)
    assert narrow.add_batch([{"action": "add_outline_slides", "outline": "# A\n", "after_slide": 0}])["accepted"] == 1
    long_outline = "\n".join(f"# 第 {index} 页" for index in range(edits.MAX_OUTLINE_SLIDES + 1))
    _rejects(_store_from(style_pptx), "add_outline_slides", "outline 页数过多", outline=long_outline)
    _rejects(_store_from(style_pptx), "add_outline_slides", "outline 过长", outline="#" + "长" * edits.MAX_OUTLINE_CHARS)


# ---------- 9. v0.5 六个操作补通 ----------


def test_v05_ops_accepted_by_real_store(style_pptx, tmp_path):
    store = _store_from(style_pptx, "整份优化")
    result = store.add_batch([
        {"action": "set_transition", "effect": "淡入", "speed": "慢", "advance_after": 5, "pages": "all"},
        {"action": "hide_slide", "pages": "3-4"},
        {"action": "show_slide", "pages": [2, 3]},
        {"action": "edit_props", "props": {"标题": "季度汇报", "author": "张三", "keywords": ["销售", "复盘"]}},
        {"action": "set_alt_text", "shape_id": "s0_id4", "alt_text": "一张示意图"},
        {"action": "fix_issues", "kinds": ["font_size_out_of_range"], "pages": "3"},
    ])
    assert result["accepted"] == 6 and result["dropped"] == 0, _reasons(result)
    transition, hide, show, props, alt, fix = store.ops
    assert transition["effect"] == "fade" and transition["speed"] == "slow" and transition["advance_after"] == 5
    assert transition["slide_index"] is None and transition["pages"] == "all"
    assert transition["meta"] == {"kind": "transition", "effect": "fade", "pages": 4, "slide_index": None}
    assert hide["pages"] == "3-4" and hide["slide_index"] == 2 and hide["hidden"] is True
    assert hide["meta"] == {"kind": "visibility", "hidden": True, "pages": 2, "page_numbers": [3, 4], "slide_index": 2}
    assert show["pages"] == "2,3" and show["slide_index"] == 1 and show["hidden"] is False
    assert show["description"] == "取消隐藏"
    assert props["scope"] == "deck" and "slide_index" not in props
    assert props["props"] == {"title": "季度汇报", "author": "张三", "keywords": "销售, 复盘"}
    assert props["meta"] == {"kind": "props", "fields": ["author", "keywords", "title"]}
    assert alt["shape_id"] == "s0_id4" and alt["slide_index"] == 0 and alt["alt_text"] == "一张示意图"
    assert alt["meta"]["kind"] == "picture" and alt["description"] == "设置替代文本"
    assert fix["kinds"] == ["font_size_out_of_range"] and fix["pages"] == "3" and fix["slide_index"] is None
    assert fix["meta"] == {"kind": "fix", "kinds": ["font_size_out_of_range"], "pages": 1, "slide_index": None}
    summaries = {item["action"]: item for item in result["accepted_operations"]}
    assert summaries["set_transition"]["effect"] == "fade" and summaries["set_transition"]["advance_after"] == 5
    assert summaries["set_transition"]["speed"] == "slow" and summaries["hide_slide"]["hidden"] is True
    assert summaries["show_slide"]["pages"] == "2,3" and summaries["fix_issues"]["kinds"] == ["font_size_out_of_range"]
    assert summaries["edit_props"]["props"] == {"title": "季度汇报", "author": "张三", "keywords": "销售, 复盘"}
    assert summaries["set_alt_text"]["alt_text"] == "一张示意图"
    # 整份 op（含 id / source / description / meta 等元数据键）原样交给 edits 层
    assert edits.apply_patches_to_file(style_pptx, tmp_path / "v05.pptx", [dict(op) for op in store.ops]) == {0, 1, 2, 3}
    prs = Presentation(str(tmp_path / "v05.pptx"))
    assert prs.slides[0]._element.find(qn("p:transition")).find(qn("p:fade")) is not None
    assert prs.slides._sldIdLst[3].get("show") == "0" and "show" not in prs.slides._sldIdLst[1].attrib
    assert prs.core_properties.title == "季度汇报" and prs.core_properties.comments != "改文档属性"
    assert edits._shape_cnvpr(_shape(prs, 0, "s0_id4")).get("descr") == "一张示意图"
    big = next(shape for shape in prs.slides[2].shapes if shape.has_text_frame and shape.text == "大字号")
    assert big.text_frame.paragraphs[0].runs[0].font.size == Pt(96)


def test_v05_ops_rejections(style_pptx):
    cases = [
        ("set_transition", {"effect": "bogus"}, "未知切换效果 'bogus'"),
        ("set_transition", {"effect": "push", "direction": "left"}, "效果 push 不支持方向 'left'（允许 d/l/r/u）"),
        ("set_transition", {"effect": "fade", "speed": "quick"}, "speed 无效：'quick'（支持 slow/med/fast）"),
        ("set_transition", {"effect": "fade", "advance_after": 5000}, "advance_after 超出范围（0-3600 秒）：5000"),
        ("set_transition", {"effect": "fade", "advance_on_click": "maybe"}, "advance_on_click 需要 bool"),
        ("set_transition", {"effect": "fade", "pages": "9"}, "页码超出范围：第 9 页（文稿共 4 页）"),
        ("set_transition", {"effect": "fade", "slide_index": 1, "pages": "2"}, "slide_index 与 pages 只能给一个"),
        ("set_transition", {}, "set_transition 需要 effect"),
        ("hide_slide", {"pages": "all"}, "hide_slide 不能作用于全部页面（all）；请用 pages 指定具体页码"),
        ("hide_slide", {"pages": "x"}, "页码格式无效：'x'（支持 2-5 / 1,3,5）"),
        ("show_slide", {"pages": True}, "show_slide 的 pages 无效（收到 True）"),
        ("edit_props", {"props": {"foo": "x"}}, "未知属性 foo（支持：title, author, subject, keywords, comments, category）"),
        ("edit_props", {"props": {}}, "edit_props 需要至少一个字段"),
        ("edit_props", {"props": {"title": "x"}, "slide_index": 0}, "不需要 slide_index"),
        ("edit_props", {"title": {"a": 1}}, "title 必须是字符串"),
        ("edit_props", {"author": "x" * 501}, "author 过长（最多 500 字符）"),
        ("set_alt_text", {"shape_id": "s1_id2_c0_0", "alt_text": "x"}, "set_alt_text 不支持表格单元格"),
        ("set_alt_text", {"shape_id": "s0_id4"}, "set_alt_text 需要 alt_text（空字符串表示清除替代文本）"),
        ("set_alt_text", {"shape_id": "s0_id4", "alt_text": "长" * 1001}, "alt_text 过长（最多 1000 字符）"),
        ("fix_issues", {"kinds": ["bogus"]}, "fix_issues 不支持的问题类型：['bogus']"),
        ("fix_issues", {"kinds": []}, "kinds 不能为空"),
        ("fix_issues", {"pages": "9"}, "页码超出范围：第 9 页（文稿共 4 页）"),
    ]
    for action, extra, needle in cases:
        result = _store_from(style_pptx).add_batch([{"action": action, **extra}])
        assert result["accepted"] == 0 and needle in result["reasons"][0]["reason"], (action, _reasons(result))


def test_v05_ops_dedupe_and_scope(style_pptx):
    store = _store_from(style_pptx)
    assert store.add_batch([
        {"action": "hide_slide", "pages": "3"},
        {"action": "hide_slide", "pages": "4"},
        {"action": "set_alt_text", "shape_id": "s0_id4", "alt_text": "甲"},
        {"action": "set_transition", "effect": "fade", "slide_index": 0},
    ])["accepted"] == 4
    duplicate = store.add_batch([
        {"action": "hide_slide", "pages": "3"},
        {"action": "set_alt_text", "shape_id": "s0_id4", "alt_text": "甲"},
        {"action": "set_transition", "effect": "fade", "slide_index": 0},
    ])
    assert duplicate["accepted"] == 0 and set(_reasons(duplicate)) == {"已提交过相同的批量操作"}
    # 参数不同就是另一条操作
    assert store.add_batch([
        {"action": "set_alt_text", "shape_id": "s0_id4", "alt_text": "乙"},
        {"action": "set_transition", "effect": "fade", "slide_index": 0, "speed": "fast"},
        {"action": "edit_props", "props": {"title": "x"}},
    ])["accepted"] == 3
    hint = agent._DECK_SCOPE_HINT
    narrow = _store_from(style_pptx, scope=[1])
    for action, extra, needle in [
        ("edit_props", {"props": {"title": "x"}}, hint),
        ("fix_issues", {}, hint),
        ("fix_issues", {"pages": "all"}, hint),
        ("set_transition", {"effect": "fade", "pages": "all"}, hint),
        ("set_transition", {"effect": "fade", "scope": "deck"}, hint),
        ("show_slide", {"pages": "all"}, hint),
        ("hide_slide", {"pages": "1"}, "页 1 不在当前处理范围"),
        ("set_transition", {"effect": "fade", "slide_index": 2}, "slide_index 不在当前处理范围"),
        ("set_transition", {"effect": "fade", "pages": "1"}, "页 1 不在当前处理范围"),
        ("fix_issues", {"pages": "1"}, "页 1 不在当前处理范围"),
    ]:
        _rejects(_store_from(style_pptx, scope=[1]), action, needle, **extra)
    # 单页范围：不写 pages / slide_index 的缺省只作用于当前页
    assert narrow.add_batch([
        {"action": "set_transition", "effect": "fade"},
        {"action": "hide_slide"},
        {"action": "fix_issues", "pages": "2"},
    ])["accepted"] == 3
    assert narrow.ops[0]["slide_index"] == 1 and "pages" not in narrow.ops[0]
    assert narrow.ops[1]["pages"] == "2" and narrow.ops[1]["slide_index"] == 1
    assert narrow.ops[2]["pages"] == "2" and narrow.ops[2]["meta"]["pages"] == 1


def test_v05_ops_apply_edge_cases(tmp_path, style_pptx):
    dst = tmp_path / "v05.pptx"
    patches = [
        {"action": "set_transition", "effect": "push", "direction": "u", "advance_on_click": False, "slide_index": 1},
        {"action": "set_transition", "effect": "fade", "slide_index": 0},
        {"action": "set_transition", "effect": "none", "slide_index": 0},
        {"action": "show_slide", "pages": "3"},
        {"action": "edit_props", "title": "平铺写法", "comments": "备注"},
        {"action": "edit_props", "payload": {"author": "载荷写法"}},
    ]
    assert edits.apply_patches_to_file(style_pptx, dst, patches) == {0, 1, 2}
    prs = Presentation(str(dst))
    push = prs.slides[1]._element.find(qn("p:transition"))
    assert push.find(qn("p:push")).get("dir") == "u" and push.get("advClick") == "0"
    assert prs.slides[0]._element.find(qn("p:transition")) is None  # none 移除
    assert "show" not in prs.slides._sldIdLst[2].attrib
    assert prs.core_properties.title == "平铺写法" and prs.core_properties.comments == "备注"
    assert prs.core_properties.author == "载荷写法"
    clear = {"action": "set_alt_text", "shape_id": "s0_id4", "alt_text": "", "id": "op1", "meta": {"k": 1}}
    assert edits.apply_patches_to_file(dst, tmp_path / "clear.pptx", [clear]) == {0}
    assert "descr" not in edits._shape_cnvpr(_shape(Presentation(str(tmp_path / "clear.pptx")), 0, "s0_id4")).attrib


# ---------- 10. 工具：rewrite_text / consistency_check ----------


def _tool_deck(tmp_path):
    """一页 16 条写法不一的文本，排成两列避开页脚区。"""
    texts = [
        "使用PPT制作", "PPT模板", "ppt教程", "中文,含半角逗号", "中文，含全角逗号", "  前导空格  ", "双  空格", "完了。。",
        "你好 ，世界", '他说"你好"', "他说“再见”", "等等...", "等等……", "日期 2024-01-02 与 2024/01/03",
        "收入 1,000 元与 1000 元", "待补充：TBD",
    ]
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for index, text in enumerate(texts):
        slide.shapes.add_textbox(
            Emu(400000 + (index // 8) * 6000000), Emu(300000 + (index % 8) * 650000), Emu(5800000), Emu(500000)
        ).text_frame.text = text
    path = tmp_path / "consistency.pptx"
    prs.save(str(path))
    return path


def _whitespace_only(patch) -> bool:
    return patch.get("action") == "edit" and edits.normalize_text(patch.get("before")) == edits.normalize_text(
        patch.get("after")
    )


def _fake_model(monkeypatch, steps, rewrite=None, notes=None, fail=False):
    """假的 services.streaming.stream_chat_json：agent 循环的调用按 steps 依次返回；
    rewrite_text 内部的调用按 rewrite(items) / notes 的结果返回。返回 (calls, seen)。"""
    seq = list(steps)
    calls, seen = [], {"obs": [], "user": []}

    def fake_stream(messages, on_token=None, temperature=0.2, max_tokens=4000):
        system, user = messages[0]["content"], messages[-1]["content"]
        calls.append(system)
        if "你是 PPT 文案编辑" in system:
            if fail:
                raise ai.AIServiceError("未配置 DEEPSEEK_API_KEY")
            out = rewrite(json.loads(user.rstrip().split("\n")[-1]))
            return {"items": out}, json.dumps({"items": out}, ensure_ascii=False)
        if "你是资深演讲教练" in system:
            return {"notes": notes}, json.dumps({"notes": notes}, ensure_ascii=False)
        seen["obs"].append(user)
        step = seq.pop(0)
        return step, json.dumps(step, ensure_ascii=False)

    monkeypatch.setattr("services.streaming.stream_chat_json", fake_stream)
    return calls, seen


def _run_tools(source, monkeypatch, instruction="改写", scope="deck"):
    objects, payload = parse.parse_pptx(str(source))
    events = []
    done = agent.run_stream(
        lambda name, data: events.append((name, data)),
        objects=objects, elements=payload["elements"], tables=payload["tables"],
        total_slides=payload["slide_count"], slide_size=payload["slide_size_emu"],
        instruction=instruction, scope=scope, slide_index=0,
    )
    return done, events


def test_rewrite_text_tool_adds_ops_reports_skips_and_budget(monkeypatch, demo_pptx):
    def rewrite(items):
        out = []
        for item in items:
            if item["text"] == "目录":                      # 没改：不出补丁也不算跳过
                out.append({"id": item["id"], "text": item["text"]})
            elif item["text"].startswith("本季度"):          # 数字被改动
                out.append({"id": item["id"], "text": "本季度完成了 4 个关键里程碑。"})
            elif item["text"] != "项目进展汇报":             # 标题没返回
                out.append({"id": item["id"], "text": "EN·" + item["text"]})
        return out

    calls, _ = _fake_model(monkeypatch, steps=[], rewrite=rewrite)
    store = _store_from(demo_pptx, "整份翻译", limit=5)
    detail = store.tool_rewrite_text({"mode": "translate", "target_lang": "英文"})
    assert "error" not in detail, detail
    assert detail["summary"] == (
        "已加入 5 条翻译修改建议（待用户审阅）；跳过 2 处：数字被改动（数字须原样保留） ×1、"
        "模型未返回该对象的结果 ×1；剩余 4 处未加入本轮预算，可缩小范围后再次调用"
    )
    assert (detail["added"], detail["remaining"], detail["skipped"], detail["calls"]) == (5, 4, 2, 1)
    assert detail["skipped_reasons"] == [
        {"reason": "数字被改动（数字须原样保留）", "count": 1}, {"reason": "模型未返回该对象的结果", "count": 1},
    ]
    assert {entry["id"] for entry in detail["skipped_detail"]} == {"s0_id2", "s0_id3"}
    assert detail["mode"] == "translate" and detail["label"] == "翻译" and detail["objects"] == 12
    assert len(store.ops) == 5 and store.dropped == 0 and store.limit - len(store.ops) == 0
    assert all(op["action"] == "edit" and op["after"].startswith("EN·") for op in store.ops)
    assert store.ops[0]["description"].startswith("翻译：译为英文") and detail["added_ids"][0] == store.ops[0]["shape_id"]
    assert calls and all(agent.REWRITE_WRAP_INSTRUCTION in system for system in calls)  # 文本模式追加包装指令
    assert agent._trace_detail("rewrite_text", {}, detail) == detail["summary"]


def test_rewrite_text_tool_chunks_store_rejections_and_scope(monkeypatch, demo_pptx):
    _objects, _payload, by_text = _ids(demo_pptx)
    title, body = by_text["项目进展汇报"], by_text["本季度完成了三个关键里程碑。"]
    _fake_model(monkeypatch, steps=[], rewrite=lambda items: [{"id": item["id"], "text": "EN·" + item["text"]} for item in items])
    store = _store_from(demo_pptx, "整份翻译", limit=24)
    store.add_batch([{"action": "edit", "shape_id": title, "after": "手改的标题"}])
    detail = store.tool_rewrite_text({"mode": "translate", "target_lang": "英文", "slides": [0]})
    # 第 1 页 2 个文本对象：标题本轮已有 edit → store 拒；正文加入
    assert detail["added"] == 1 and detail["remaining"] == 0 and len(store.ops) == 2
    assert detail["summary"] == "已加入 1 条翻译修改建议（待用户审阅）；跳过 1 处：同一对象已有文本修改操作 ×1"
    assert detail["skipped_detail"] == [{"id": title, "reason": "同一对象已有文本修改操作"}]
    # 12 条补丁按 ≤6 一批分两批推入，全部入账
    full = _store_from(demo_pptx, "整份翻译", limit=24)
    detail = full.tool_rewrite_text({"mode": "polish"})
    assert detail["added"] == len(full.ops) == 12 and detail["skipped"] == 0 and detail["remaining"] == 0
    assert full.dropped == 0 and detail["added_ids"][:2] == [title, body]
    # 当前页范围：不传 slides 只改范围内的页；范围外的页码直接报错
    page = _store_from(demo_pptx, "润色", scope=[2], limit=24)
    detail = page.tool_rewrite_text({"mode": "polish"})
    assert detail["added"] == 2 and {op["slide_index"] for op in page.ops} == {2}
    assert "不在当前处理范围" in page.tool_rewrite_text({"mode": "polish", "slides": [0]})["error"]
    picked = page.tool_rewrite_text({"mode": "polish", "shape_ids": [title]})
    assert picked["error"] == "所选范围内没有可改写的文本"  # 点名的对象都在范围外


def test_rewrite_text_tool_errors_and_notes_mode(monkeypatch, demo_pptx, tmp_path):
    _fake_model(monkeypatch, steps=[], fail=True)
    store = _store_from(demo_pptx, "整份翻译")
    assert store.tool_rewrite_text({"mode": "translate", "target_lang": "英文"})["error"] == (
        "rewrite_text 模型调用失败 — 未配置 DEEPSEEK_API_KEY；请向用户说明原因，不要编造改写结果"
    )
    assert "rewrite_text 需要 mode" in store.tool_rewrite_text({"mode": "bogus"})["error"]
    assert "translate 模式需要 target_lang" in store.tool_rewrite_text({"mode": "translate"})["error"]
    assert "total_minutes 仅用于 notes" in store.tool_rewrite_text({"mode": "polish", "total_minutes": 5})["error"]
    assert "slides 含无效页码" in store.tool_rewrite_text({"mode": "polish", "slides": [True]})["error"]
    assert "必须是页码列表" in store.tool_rewrite_text({"mode": "polish", "slides": "0"})["error"]
    assert "shape_ids 必须是对象 id 列表" in store.tool_rewrite_text({"mode": "polish", "shape_ids": "s0_id2"})["error"]
    assert "没有可改写的文本" in store.tool_rewrite_text({"mode": "polish", "shape_ids": ["s0_id999"]})["error"]
    assert store.ops == []
    # 讲稿模式：提示不加包装指令，产出 edit_notes
    calls, _ = _fake_model(monkeypatch, steps=[], notes="大家好。\n这一页讲两个重点。")
    store = _store_from(demo_pptx, "整份讲稿")
    detail = store.tool_rewrite_text({"mode": "notes", "total_minutes": 6})
    assert detail["summary"] == "已加入 3 条讲稿修改建议（待用户审阅）" and detail["remaining"] == 0
    assert [op["action"] for op in store.ops] == ["edit_notes"] * 3 and store.ops[0]["slide_index"] == 0
    assert store.ops[0]["text"] == "大家好。\n这一页讲两个重点。" and "分钟" in store.ops[0]["description"]
    assert calls and all(agent.REWRITE_WRAP_INSTRUCTION not in system for system in calls)
    # 没有可读文本的页：讲稿模式报错而不是静默返回
    blank = Presentation()
    blank.slides.add_slide(blank.slide_layouts[6])
    blank_path = tmp_path / "blank.pptx"
    blank.save(str(blank_path))
    empty = _store_from(blank_path, "讲稿").tool_rewrite_text({"mode": "notes"})
    assert empty["error"] == "所选范围内没有可读文本，未生成讲稿" and "hint" in empty


def test_rewrite_text_tool_in_agent_loop(monkeypatch, demo_pptx):
    steps = [
        {"thought": "整稿润色", "action": "rewrite_text", "args": {"mode": "polish"}},
        {"thought": "完成", "action": "finish", "args": {"reply": "已加入润色建议"}},
    ]
    _calls, seen = _fake_model(monkeypatch, steps, rewrite=lambda items: [
        {"id": item["id"], "text": item["text"] + "（润色）"} for item in items
    ])
    done, events = _run_tools(demo_pptx, monkeypatch, instruction="整份润色一下")
    assert done["finished"] is True and len(done["operations"]) == 12 and done["dropped"] == 0
    assert all(op["action"] == "edit" and op["after"].endswith("（润色）") for op in done["operations"])
    op_events = [data for name, data in events if name == "operations"]
    assert len(op_events) == 1 and len(op_events[0]["operations"]) == 12 and op_events[0]["total"] == 12
    assert [entry["detail"] for entry in done["trace"] if entry["action"] == "rewrite_text"] == [
        "已加入 12 条润色修改建议（待用户审阅）"
    ]
    results = [data for name, data in events if name == "tool_result" and data["action"] == "rewrite_text"]
    assert results[0]["detail"] == results[0]["result"]["summary"] and results[0]["result"]["added"] == 12
    assert "已加入待审阅列表" in seen["obs"][1]
    assert [name for name, _ in events].count("tool_result") == 2  # rewrite_text + finish


def test_rewrite_text_tool_failure_in_agent_loop(monkeypatch, demo_pptx):
    steps = [
        {"thought": "翻译", "action": "rewrite_text", "args": {"mode": "translate", "target_lang": "英文"}},
        {"thought": "说明", "action": "finish", "args": {"reply": "模型暂不可用"}},
    ]
    _fake_model(monkeypatch, steps, fail=True)
    done, events = _run_tools(demo_pptx, monkeypatch, instruction="翻译成英文")
    assert done["finished"] is True and done["operations"] == [] and done["error"] is None
    trace = [entry for entry in done["trace"] if entry["action"] == "rewrite_text"]
    assert "模型调用失败" in trace[0]["detail"] and "不要编造改写结果" in trace[0]["detail"]
    result = [data for name, data in events if name == "tool_result" and data["action"] == "rewrite_text"][0]
    assert result["detail"] == result["result"]["error"] and result["result"]["error"].startswith("rewrite_text 模型调用失败")
    assert not [name for name, _ in events if name == "operations"]


def test_rewrite_round_trip_real_deck(monkeypatch, demo_pptx, tmp_path):
    """parse → rewrite_text（工具）→ store → apply → 再 parse。"""
    _objects, _payload, by_text = _ids(demo_pptx)
    _fake_model(monkeypatch, steps=[], rewrite=lambda items: [{"id": item["id"], "text": "润色：" + item["text"]} for item in items])
    store = _store_from(demo_pptx, "润色全文", limit=24)
    detail = store.tool_rewrite_text({"mode": "polish"})
    assert detail["added"] == 12 and detail["skipped"] == 0
    out = tmp_path / "polished.pptx"
    assert edits.apply_patches_to_file(demo_pptx, out, [dict(op) for op in store.ops]) == {0, 1, 2}
    texts = {obj["shape_id"]: obj["text"] for obj in parse.parse_pptx(str(out))[0]}
    for op in store.ops:
        assert texts[op["shape_id"]] == op["after"] == "润色：" + op["before"]
    prs = Presentation(str(out))
    body = next(shape for shape in prs.slides[0].shapes if shape.has_text_frame and shape.text.startswith("润色：本季度"))
    assert body.text == "润色：本季度完成了三个关键里程碑。"
    assert edits.find_shape(prs.slides[2], by_text["第一章 总体情况"]).text_frame.text == "润色：第一章 总体情况"
    assert by_text["200 万"] in texts and texts[by_text["200 万"]] == "润色：200 万"  # 合并单元格的起始格照常改写


def test_consistency_check_tool_report_and_fix(monkeypatch, tmp_path):
    source = _tool_deck(tmp_path)
    _fake_model(monkeypatch, steps=[])
    store = _store_from(source, "统一全稿写法", limit=24)
    # 期望值直接取自引擎（同一份 objects、同一条保护规则）
    objects, _payload, _by_text = _ids(source)
    engine = consistency.check_consistency(objects, is_protected=store._protected_text)
    content_fixes = [
        patch for patch in consistency.apply_fixes(objects, engine["issues"], is_protected=store._fix_protected)["patches"]
        if not _whitespace_only(patch)
    ]
    all_fixes = consistency.apply_fixes(objects, engine["issues"], is_protected=store._fix_protected)["patches"]
    kinds = list(dict.fromkeys(issue["kind"] for issue in engine["issues"]))
    report = store.tool_consistency_check({})
    assert "error" not in report and store.ops == []
    assert (report["score"], report["issue_count"]) == (engine["score"], len(engine["issues"]))
    assert (report["warn"], report["info"]) == (
        sum(1 for issue in engine["issues"] if issue["severity"] == "warn"),
        sum(1 for issue in engine["issues"] if issue["severity"] == "info"),
    )
    assert len(report["issues"]) == min(len(engine["issues"]), agent.MAX_REPORT_ISSUES)
    assert all(ISSUE_LINE_RE.match(line) for line in report["issues"])
    assert report["issues"][0].startswith("[warn] 文字里有多余空格 — 行首/行尾空格 ×2、连续空格 ×1 — ")
    assert report["issues"][0].endswith(" — 涉及 2 个对象")
    assert set(kinds) >= {"term_case", "edge_whitespace", "leftover_placeholder", "number_format", "date_format"}
    assert report["manual_kinds"] == [kind for kind in kinds if kind not in consistency.FIXABLE_KINDS]
    assert report["manual_kinds"] and report["manual_hint"].endswith(
        "、".join(agent._CONSISTENCY_KIND_LABELS[kind] for kind in report["manual_kinds"])
    )
    assert report["summary"] == f"一致性评分 {engine['score']}/100：{report['warn']} 个告警、{report['info']} 个提示"
    assert agent._trace_detail("consistency_check", {}, report) == report["summary"]
    assert "scope_note" not in report and '"fix": true' in report["hint"]
    whitespace_only = len(all_fixes) - len(content_fixes)
    fixed = store.tool_consistency_check({"fix": True})
    assert fixed["summary"] == (
        report["summary"] + f"；已加入 {len(content_fixes)} 条修复（待用户审阅）"
        + (f"；{whitespace_only} 处只差空白（空格类修正需走 /apply，对话里加不进）" if whitespace_only else "")
    )
    assert (fixed["added"], fixed["whitespace_only"], fixed["remaining"], fixed["rejected"]) == (
        len(content_fixes), whitespace_only, 0, [],
    )
    assert fixed["kinds_applied"] == consistency.apply_fixes(
        objects, engine["issues"], is_protected=store._fix_protected
    )["kinds_applied"]
    assert len(store.ops) == len(content_fixes) >= 5 and all(op["action"] == "edit" for op in store.ops)
    assert all(not _whitespace_only(op) for op in store.ops)
    assert all(op["description"].startswith("一致性：") for op in store.ops)
    by_id = {op["shape_id"]: op for op in store.ops}
    assert by_id[_by_text["ppt教程"]]["after"] == "PPT教程" and by_id[_by_text["中文,含半角逗号"]]["after"] == "中文，含半角逗号"
    assert by_id[_by_text["完了。。"]]["after"] == "完了。" and by_id[_by_text['他说"你好"']]['after'] == "他说“你好”"
    assert by_id[_by_text["等等..."]]["after"] == "等等……"
    # 修复落盘后再查：可机械修的类型消失，评分上升
    out = tmp_path / "fixed.pptx"
    assert edits.apply_patches_to_file(source, out, [dict(op) for op in store.ops]) == {0}
    after = consistency.check_consistency(parse.parse_pptx(str(out))[0])
    assert after["score"] > engine["score"]
    assert not {"term_case", "punctuation_width", "quote_style", "ellipsis", "duplicate_punct"} & {
        issue["kind"] for issue in after["issues"]
    }


def test_consistency_check_tool_scope_budget_and_errors(monkeypatch, tmp_path, demo_pptx):
    source = _tool_deck(tmp_path)
    _fake_model(monkeypatch, steps=[])
    objects, _payload, _by_text = _ids(source)
    content_fixes = [
        patch for patch in consistency.apply_fixes(objects, consistency.check_consistency(objects)["issues"])["patches"]
        if not _whitespace_only(patch)
    ]
    # 预算：limit=3 → 只加 3 条，其余报剩余
    small = _store_from(source, "统一写法", limit=3)
    detail = small.tool_consistency_check({"fix": True})
    assert detail["added"] == 3 == len(small.ops) and detail["remaining"] == len(content_fixes) - 3
    assert "已加入 3 条修复（待用户审阅）" in detail["summary"]
    assert f"剩余 {len(content_fixes) - 3} 处未加入本轮预算，应用后重新 check" in detail["summary"]
    assert "fix 必须是布尔值" in small.tool_consistency_check({"fix": "maybe"})["error"]
    assert small.tool_consistency_check({"fix": False})["summary"].endswith("个提示")  # 只查不修：不带修复段
    # 单页范围：检查看整份，修复只动范围内的对象
    second = Presentation(str(source))
    second.slides.add_slide(second.slide_layouts[6]).shapes.add_textbox(
        Emu(500000), Emu(300000), Emu(6000000), Emu(500000)
    ).text_frame.text = "再来一个PPT模板"
    second.save(str(source))
    narrow = _store_from(source, "统一写法", scope=[0])
    detail = narrow.tool_consistency_check({"fix": True})
    assert detail["scope_note"] == "检查覆盖整份文稿；修复只会作用于当前处理范围内的对象"
    assert detail["added"] == len(content_fixes) and all(op["slide_index"] == 0 for op in narrow.ops)
    # 干净文稿：没有问题、没有手工类型
    clean = _store_from(demo_pptx)
    detail = clean.tool_consistency_check({"fix": True})
    assert detail["issue_count"] == 0 and detail["manual_kinds"] == [] and detail["manual_hint"] is None
    assert "已加入 0 条修复" in detail["summary"] and clean.ops == []


def test_consistency_check_tool_caps_reported_issues(tmp_path):
    """问题超过 15 条：只列前 15 条并在摘要里说明总数。"""
    texts = ["甲。。", "乙，，", "丙！！", "丁？？", "戊；；", "待补充", "待定", "TBD", "TODO", "XXX", "lorem ipsum",
             "此处输入", "单击此处添加", "Click to add", "占位内容", "等等...", "等等……", '直"引"号', "弯“引”号",
             "中文,半角", "中文，全角", "你好 ，世界"]
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for index, text in enumerate(texts):
        slide.shapes.add_textbox(
            Emu(300000 + (index // 8) * 4000000), Emu(300000 + (index % 8) * 650000), Emu(3800000), Emu(500000)
        ).text_frame.text = text
    source = tmp_path / "crowded.pptx"
    prs.save(str(source))
    total = len(consistency.check_consistency(parse.parse_pptx(str(source))[0])["issues"])
    assert total > agent.MAX_REPORT_ISSUES
    detail = _store_from(source).tool_consistency_check({"fix": True})
    assert len(detail["issues"]) == agent.MAX_REPORT_ISSUES and detail["issue_count"] == total
    assert f"（共 {total} 条，以下列出前 {agent.MAX_REPORT_ISSUES} 条）" in detail["summary"]


def test_consistency_check_tool_in_agent_loop(monkeypatch, tmp_path):
    source = _tool_deck(tmp_path)
    objects, _payload, _by_text = _ids(source)
    report = consistency.check_consistency(objects)
    fixes = consistency.apply_fixes(objects, report["issues"])["patches"]
    content = [patch for patch in fixes if not _whitespace_only(patch)]
    whitespace_only = len(fixes) - len(content)
    expected = (
        f"一致性评分 {report['score']}/100："
        f"{sum(1 for issue in report['issues'] if issue['severity'] == 'warn')} 个告警、"
        f"{sum(1 for issue in report['issues'] if issue['severity'] == 'info')} 个提示"
        f"；已加入 {len(content)} 条修复（待用户审阅）"
        + (f"；{whitespace_only} 处只差空白（空格类修正需走 /apply，对话里加不进）" if whitespace_only else "")
    )
    steps = [
        {"thought": "交付前检查", "action": "consistency_check", "args": {"fix": True}},
        {"thought": "完成", "action": "finish", "args": {"reply": "已修复"}},
    ]
    _calls, seen = _fake_model(monkeypatch, steps)
    done, events = _run_tools(source, monkeypatch, instruction="检查全稿一致性并修复")
    assert done["finished"] is True and len(done["operations"]) == len(content) >= 5
    op_events = [data for name, data in events if name == "operations"]
    assert len(op_events) == 1 and len(op_events[0]["operations"]) == len(content)
    assert [entry["detail"] for entry in done["trace"] if entry["action"] == "consistency_check"] == [expected]
    assert "残留占位符" in seen["obs"][1] and "已加入待审阅列表" in seen["obs"][1]
    # 只查不修：没有 operations 事件，观察结果里提示可用 fix=true
    steps = [{"thought": "查", "action": "consistency_check", "args": {}},
             {"thought": "x", "action": "finish", "args": {"reply": "ok"}}]
    _calls, seen = _fake_model(monkeypatch, steps)
    done, events = _run_tools(source, monkeypatch, instruction="检查一致性")
    assert done["operations"] == [] and not [name for name, _ in events if name == "operations"]
    assert done["trace"][0]["detail"] == expected.split("；已加入")[0]
    result = [data for name, data in events if name == "tool_result" and data["action"] == "consistency_check"][0]
    assert "本次没有加入新操作" in seen["obs"][1] and '"fix": true' in result["result"]["hint"]


# ---------- 11. 注册与提示词 ----------


def test_prompt_and_registration():
    for name in ("set_shape_style", "edit_picture", "table_style", "add_shape", "add_line", "group_objects",
                 "ungroup", "chart_from_table"):
        assert name in agent.V03_ACTIONS and agent.ACTION_ALIASES[name] == name
        assert name in edits._ACTION_ALIASES and name not in edits.SLIDE_ACTIONS and name not in edits.DECK_ACTIONS
    assert "add_outline_slides" in agent.SLIDE_ACTIONS and "add_outline_slides" in edits.SLIDE_ACTIONS
    assert "add_outline_slides" not in agent.V03_ACTIONS
    for alias, canonical in (
        ("style_shape", "set_shape_style"), ("crop_picture", "edit_picture"), ("style_table", "table_style"),
        ("insert_shape", "add_shape"), ("add_connector", "add_line"), ("group_shapes", "group_objects"),
        ("ungroup_shapes", "ungroup"), ("table_to_chart", "chart_from_table"), ("outline_slides", "add_outline_slides"),
        ("lint_fix", "fix_issues"), ("alt_text", "set_alt_text"), ("check_consistency", "consistency_check"),
    ):
        assert agent.ACTION_ALIASES[alias] == canonical
    for name in ("set_transition", "hide_slide", "show_slide", "edit_props", "fix_issues"):
        assert name in agent.V03_ACTIONS and name in edits.DECK_ACTIONS
    assert "set_alt_text" in agent.V03_ACTIONS and "set_alt_text" not in edits.DECK_ACTIONS  # 对象级：走 _apply_one
    assert {"rewrite_text", "consistency_check"} <= agent.TOOL_NAMES
    prompt = agent.SYSTEM_PROMPT
    for needle in (
        "set_shape_style：", "edit_picture：", "table_style：", "add_shape：", "add_line：", "group_objects：", "ungroup：",
        "chart_from_table：", "add_outline_slides：", "不接受 replace_table",
        "按 Markdown 大纲批量生成页面（沿用当前文稿的版式与主题）：after_slide 为 0 起始插入位置；生成后对象 id 全量重编号，需重新 read_slides",
        "分节不要与增删/移动页面的操作放在同一批（分节记录的是操作前的页序）",
        "set_transition：", "hide_slide / show_slide：", "edit_props：", "set_alt_text：", "fix_issues：",
        '13. rewrite_text {"mode":', '14. consistency_check {"fix":false}',
        "整稿翻译/润色/精简/扩写/校对/生成讲稿优先用 rewrite_text，而不是逐个对象手写 edit",
        "交付前用 consistency_check 查术语大小写、全半角、数字日期格式、残留占位符",
        '15. finish {"summary":"...","reply":"给用户的回复","question":"可选反问"}：结束。',
    ):
        assert needle in prompt, needle
    for dropped in ("12. finish", "13. inspect_xml"):
        assert dropped not in prompt


# ---------- 回归：去重键对 list / dict 字段可哈希 ----------


class TestDedupeKeyHashable:
    def test_batch_slide_ops_accepts_list_pages(self, style_pptx):
        """v0.3 起 batch_slide_ops 的 pages 传列表时，list 进了去重键 → TypeError，整批 add_batch 崩溃。"""
        store = _store_from(style_pptx, instruction="批量复制第 1、2 页")
        patch = {"action": "batch_slide_ops", "op": "duplicate_slide", "pages": [1, 2]}
        result = store.add_batch([dict(patch)])
        assert result["accepted"] == 1, result
        # 同一条再提交：按去重规则拒绝，而不是崩溃；页码不同则视为不同操作
        again = store.add_batch([dict(patch)])
        assert again["accepted"] == 0 and "相同" in again["reasons"][0]["reason"]
        other = store.add_batch([{"action": "batch_slide_ops", "op": "duplicate_slide", "pages": [3]}])
        assert other["accepted"] == 1, other

    def test_hashable_normalises_nested_containers(self):
        assert agent._hashable([1, {"b": 2, "a": [3]}]) == (1, '{"a": [3], "b": 2}')
        assert agent._hashable("2-5") == "2-5" and agent._hashable(None) is None


# ---------- v0.7 收尾：没有文字的形状可删除 ----------


class TestTextlessShapes:
    """v0.7：没有文字的形状（色块、箭头、线条）进 objects（kind=shape），
    这样 read 工具能列出、agent 能改样式/组合/删除，也能给它加字；空占位符照旧不收。"""

    def _deck(self, tmp_path):
        prs = Presentation()
        prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Emu(600000), Emu(4200000), Emu(1800000), Emu(800000))
        slide.shapes.add_connector(1, Emu(600000), Emu(5600000), Emu(4200000), Emu(5600000))
        slide.shapes.add_picture(io.BytesIO(PNG_A), Emu(9500000), Emu(500000), Emu(2000000), Emu(1500000))
        slide.shapes.add_textbox(Emu(1000000), Emu(500000), Emu(4000000), Emu(800000)).text_frame.text = "文字"
        path = tmp_path / "textless.pptx"
        prs.save(path)
        return path

    @staticmethod
    def _by_name(objects):
        return {o["shape_name"]: o for o in objects}

    def test_parser_lists_textless_shapes(self, tmp_path):
        objects, payload = parse.parse_pptx(str(self._deck(tmp_path)))
        by_name = self._by_name(objects)
        arrow, line = by_name["Right Arrow 1"], by_name["Connector 2"]
        assert arrow["kind"] == "shape" and arrow["has_text_frame"] is True and arrow["prst"] == "rightArrow"
        assert line["kind"] == "shape" and line["has_text_frame"] is False
        assert by_name["Picture 3"]["kind"] == "picture" and by_name["TextBox 4"]["kind"] == "text"
        # elements 的 kind 同步成 shape，read_slides 的 visuals 才会列出它
        assert {e["kind"] for e in payload["elements"] if e["name"] == "Right Arrow 1"} == {"shape"}
        tags = {e["name"]: e["tag"] for e in payload["elements"]}
        assert tags == {"Right Arrow 1": "sp", "Connector 2": "cxnSp", "Picture 3": "pic", "TextBox 4": "sp"}

    def test_empty_placeholders_are_still_skipped(self, tmp_path):
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[1])  # 标题 + 正文占位符，全部留空
        path = tmp_path / "placeholders.pptx"
        prs.save(path)
        objects, payload = parse.parse_pptx(str(path))
        assert objects == []
        assert all(e["kind"] == "text" for e in payload["elements"])

    def test_agent_can_delete_textless_shapes_but_not_pictures(self, tmp_path):
        path = self._deck(tmp_path)
        objects, _payload = parse.parse_pptx(str(path))
        by_name = self._by_name(objects)
        store = _store_from(path, instruction="删掉箭头和线条", limit=24)
        result = store.add_batch([
            {"action": "delete_textbox", "shape_id": by_name["Right Arrow 1"]["shape_id"]},
            {"action": "delete_textbox", "shape_id": by_name["Connector 2"]["shape_id"]},
        ])
        assert result["accepted"] == 2, result
        rejected = store.add_batch([
            {"action": "delete_textbox", "shape_id": by_name["Picture 3"]["shape_id"]},
        ])
        assert rejected["accepted"] == 0

    def test_apply_removes_textless_shape_and_keeps_picture(self, client, tmp_path):
        doc = _upload(client, self._deck(tmp_path))
        doc_id = doc["doc_id"]
        by_name = self._by_name(doc["objects"])
        arrow, line, picture = by_name["Right Arrow 1"], by_name["Connector 2"], by_name["Picture 3"]
        resp = client.post(f"/api/docs/{doc_id}/apply", json={
            "patches": [
                {"action": "delete_textbox", "shape_id": arrow["shape_id"], "description": "删箭头"},
                {"action": "delete_textbox", "shape_id": line["shape_id"], "description": "删线条"},
            ],
            "label": "删除测试", "base_version": 0,
        })
        assert resp.status_code == 200, resp.text
        target = tmp_path / "after.pptx"
        target.write_bytes(client.get(f"/api/docs/{doc_id}/download").content)
        names = {shape.name for shape in Presentation(str(target)).slides[0].shapes}
        assert arrow["shape_id"] and line["shape_id"]
        assert "Right Arrow 1" not in names and "Connector 2" not in names and "Picture 3" in names
        # 图片仍不可删
        bad = client.post(f"/api/docs/{doc_id}/apply", json={
            "patches": [{"action": "delete_textbox", "shape_id": picture["shape_id"]}],
            "label": "x", "base_version": 1,
        })
        assert bad.status_code == 400

    def test_agent_can_add_text_to_a_textless_shape(self, client, tmp_path):
        path = self._deck(tmp_path)
        arrow = self._by_name(parse.parse_pptx(str(path))[0])["Right Arrow 1"]
        store = _store_from(path, instruction="给箭头加上「第一步」", limit=24)
        result = store.add_batch([{"action": "edit", "shape_id": arrow["shape_id"], "after": "第一步"}])
        assert result["accepted"] == 1, result
        line = self._by_name(parse.parse_pptx(str(path))[0])["Connector 2"]
        refused = store.add_batch([{"action": "edit", "shape_id": line["shape_id"], "after": "字"}])
        assert refused["accepted"] == 0  # 连接线没有文本框

        doc = _upload(client, path)
        resp = client.post(f"/api/docs/{doc['doc_id']}/apply", json={
            "patches": [{"action": "edit", "shape_id": arrow["shape_id"], "after": "第一步"}],
            "label": "加字", "base_version": 0,
        })
        assert resp.status_code == 200, resp.text
        target = tmp_path / "text.pptx"
        target.write_bytes(client.get(f"/api/docs/{doc['doc_id']}/download").content)
        shape = next(s for s in Presentation(str(target)).slides[0].shapes if s.name == "Right Arrow 1")
        assert shape.text_frame.text == "第一步"
