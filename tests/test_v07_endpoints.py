"""v0.7 HTTP 端点：AI 文案改写 / 一致性检查 / 大纲新建文稿 / HTML·长图·Markdown 导出。

模型调用按既有惯例替换 services.streaming.stream_chat_json；渲染走 conftest 的假渲染
（每页一张 PNG，导出端点因此有页图）。返回的操作一律回灌 POST /apply 证明「拿到就能
用」；密码保护与宏只读的守卫与既有端点保持一致。
"""
from __future__ import annotations

import base64
import hashlib
import io
import json
import re
import zipfile
from pathlib import Path
from urllib.parse import quote

import pytest
from fastapi import HTTPException
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls
from pptx.util import Emu

import storage
from services import copyedit, export_blocks, render as render_mod

SLIDE_W, SLIDE_H = Emu(12192000), Emu(6858000)
EDIT_KEYS = {"action", "shape_id", "slide_index", "before", "after", "description"}
NOTES_KEYS = {"action", "slide_index", "text", "description"}
REWRITE_KEYS = {"mode", "label", "operations", "skipped", "stats", "base_version", "truncated", "apply_hint"}
ISSUE_KEYS = {"kind", "severity", "title", "variants", "suggested", "suggestion", "objects", "samples"}
PASSWORD_DETAIL = "文档已设置密码保护：请先用正确的密码解锁（X-Doc-Password 请求头）"


# ---------- helpers ----------


def _png(width: int = 4, height: int = 3, color=(30, 120, 200)) -> bytes:
    """真实可解码的 PNG（conftest 的 1px PNG 坏在 IDAT 校验，Pillow 读不出像素）。"""
    buf = io.BytesIO()
    Image.new("RGB", (width, height), color).save(buf, "PNG")
    return buf.getvalue()


def _valid_png_renderer(monkeypatch, png: bytes) -> list:
    """把假渲染换成写出真实 PNG 的版本；返回调用记录列表。"""
    calls: list = []

    def render(pptx_path, out_dir, scale=2.0, stale_dir=None):
        calls.append(str(pptx_path))
        out_dir.mkdir(parents=True, exist_ok=True)
        count = len(Presentation(str(pptx_path)).slides)
        for index in range(count):
            (out_dir / f"slide-{index + 1:03d}.png").write_bytes(png)
            (out_dir / f"thumb-{index + 1:03d}.png").write_bytes(png)
        (out_dir / "export.pdf").write_bytes(b"%PDF-1.4 stub\n%%EOF\n")
        return count

    monkeypatch.setattr(render_mod, "render_pptx", render)
    return calls


def _upload(client, path_or_bytes, name: str = "deck.pptx") -> dict:
    data = path_or_bytes if isinstance(path_or_bytes, bytes) else Path(path_or_bytes).read_bytes()
    resp = client.post("/api/docs/upload", files={"file": (name, data, "application/octet-stream")})
    assert resp.status_code == 200, resp.text
    return resp.json()


def _blank_deck(path: Path) -> Presentation:
    prs = Presentation()
    prs.slide_width, prs.slide_height = SLIDE_W, SLIDE_H
    return prs


def _text_deck(path: Path, texts, per_slide: int = 40) -> Path:
    """纯文本框的稿子：每页 per_slide 条（页内纵向排布；排在 0.86 版心高以下会被当成页脚），
    id 形如 s{页}_id{页内序号 + 2}。"""
    prs = _blank_deck(path)
    blank = prs.slide_layouts[6]
    for start in range(0, len(texts), per_slide):
        slide = prs.slides.add_slide(blank)
        for offset, text in enumerate(texts[start : start + per_slide]):
            box = slide.shapes.add_textbox(Emu(600000), Emu(300000 + offset * 150000), Emu(9000000), Emu(300000))
            box.text_frame.text = text
    prs.save(str(path))
    return path


def _boxes_deck(path: Path, boxes) -> Path:
    """boxes: [{"text", "name"?, "top"?}]——用来造页脚 / logo / 普通文本框。"""
    prs = _blank_deck(path)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for index, spec in enumerate(boxes):
        top = spec.get("top", 800000 + index * 600000)
        box = slide.shapes.add_textbox(Emu(600000), Emu(top), Emu(9000000), Emu(400000))
        box.text_frame.text = spec["text"]
        if spec.get("name"):
            box.name = spec["name"]
    prs.save(str(path))
    return path


def _rich_deck(path: Path, author: str = "张三") -> Path:
    """标题占位符 / 项目符号 / 表格 / 图片 / 图表 / 分组 / 备注齐全的三页稿。"""
    prs = _blank_deck(path)
    prs.core_properties.author = author

    s0 = prs.slides.add_slide(prs.slide_layouts[0])
    s0.shapes.title.text_frame.text = "季度总结"
    s0.placeholders[1].text_frame.text = "产品部"
    s0.notes_slide.notes_text_frame.text = "讲稿：先看结论。"

    s1 = prs.slides.add_slide(prs.slide_layouts[5])
    s1.shapes.title.text_frame.text = "关键数据"
    body = s1.shapes.add_textbox(Emu(600000), Emu(1500000), Emu(5000000), Emu(2400000))
    tf = body.text_frame
    tf.text = "普通段落"
    bullet = tf.add_paragraph()
    bullet.text = "项目符号一"
    bullet._p.get_or_add_pPr().append(parse_xml('<a:buChar %s char="•"/>' % nsdecls("a")))
    nested = tf.add_paragraph()
    nested.text = "二级符号"
    nested.level = 1
    table = s1.shapes.add_table(3, 2, Emu(6500000), Emu(1500000), Emu(5000000), Emu(1500000)).table
    for column, name in enumerate(("季度", "营收")):
        table.cell(0, column).text = name
    for row, (quarter, revenue) in enumerate((("Q1", "120"), ("Q2", "150")), start=1):
        table.cell(row, 0).text = quarter
        table.cell(row, 1).text = revenue
    s1.shapes.add_picture(io.BytesIO(_png()), Emu(600000), Emu(4300000), Emu(1500000), Emu(1125000))
    data = CategoryChartData()
    data.categories = ["Q1", "Q2"]
    data.add_series("营收", (120, 150))
    chart = s1.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Emu(2500000), Emu(4000000), Emu(4500000), Emu(2200000), data
    ).chart
    chart.has_title = True
    chart.chart_title.text_frame.text = "营收趋势"

    s2 = prs.slides.add_slide(prs.slide_layouts[5])
    s2.shapes.title.text_frame.text = "目录"
    group = s2.shapes.add_group_shape()
    group.shapes.add_textbox(Emu(1000000), Emu(2000000), Emu(4000000), Emu(500000)).text_frame.text = "组内文本"
    prs.save(str(path))
    return path


def _hide_page(client, doc_id: str, page: int) -> None:
    resp = client.post(
        f"/api/docs/{doc_id}/apply",
        json={"label": "隐藏草稿页", "patches": [{"action": "hide_slide", "payload": {"pages": str(page)}}]},
    )
    assert resp.status_code == 200, resp.text


def _objects(client, doc_id: str) -> dict:
    return {obj["shape_id"]: obj for obj in client.get(f"/api/docs/{doc_id}/objects").json()["objects"]}


def _pptx(doc_id: str) -> Presentation:
    return Presentation(str(storage.current_path(doc_id)))


class FakeLLM:
    """替换 services.streaming.stream_chat_json：记录调用，按规则回 JSON 对象。

    文本模式回 {"items": [...]}（包装后的数组）；讲稿模式回 {"notes": ...}。
    本批对象从 user 提示最后一行的 JSON 数组里取。"""

    def __init__(self, rewrite=None, notes: str = "这是这一页的讲稿。", error: Exception | None = None):
        self.calls: list = []
        self.rewrite = rewrite or (lambda text: text + "（改写）")
        self.notes = notes
        self.error = error

    def __call__(self, messages, on_token=None, temperature=0.2, max_tokens=4000):
        if self.error is not None:
            raise self.error
        system, user = messages[0]["content"], messages[1]["content"]
        notes_mode = "演讲教练" in system
        batch = [] if notes_mode else json.loads(user.strip().split("\n")[-1])
        self.calls.append({"system": system, "user": user, "batch": batch})
        if notes_mode:
            parsed = {"notes": self.notes}
        else:
            parsed = {"items": [{"id": item["id"], "text": self.rewrite(item["text"])} for item in batch]}
        return parsed, json.dumps(parsed, ensure_ascii=False)

    def batch_sizes(self) -> list:
        return [len(call["batch"]) for call in self.calls]


@pytest.fixture()
def llm_factory(monkeypatch):
    """配置 key + 把 services.streaming.stream_chat_json 换成 FakeLLM（既有惯例）。"""

    def make(rewrite=None, notes: str = "这是这一页的讲稿。", error: Exception | None = None) -> FakeLLM:
        fake = FakeLLM(rewrite=rewrite, notes=notes, error=error)
        monkeypatch.setenv("DEEPSEEK_API_KEY", "test-key")
        monkeypatch.setattr("services.streaming.stream_chat_json", fake)
        return fake

    return make


@pytest.fixture()
def llm(llm_factory) -> FakeLLM:
    return llm_factory()


OUTLINE = """\
# 季度计划
产品部

## 第一节
- 要点 A
  - 子要点
- 要点 B

## 第二节
1. 甲
2. 乙

> 开场讲稿
"""


def _create(client, outline: str = OUTLINE, *, title=None, template=None, template_doc_id=None, headers=None):
    """template: (文件名, 字节)。"""
    data = {"outline": outline}
    if title is not None:
        data["title"] = title
    if template_doc_id is not None:
        data["template_doc_id"] = template_doc_id
    files = {"template": template} if template is not None else None
    return client.post("/api/docs/create-from-outline", data=data, files=files, headers=headers)


def _template_deck(path: Path) -> Path:
    """带可识别特征的模板：16:9 + 改名的版式 + 旧页面。"""
    prs = _blank_deck(path)
    prs.slide_layouts[1].name = "品牌内容版式"
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_textbox(Emu(1000000), Emu(1000000), Emu(4000000), Emu(500000)).text_frame.text = "旧页面"
    prs.save(str(path))
    return path


def _tmp_outlines() -> set:
    """data/tmp 里大纲建稿留下的临时文件（生成的文稿 / 上传模板的副本）。"""
    tmp_dir = storage.DATA_DIR / "tmp"
    return {path.name for path in tmp_dir.glob("outline-*")} if tmp_dir.exists() else set()


# ---------- 1. POST /api/docs/{id}/rewrite ----------

TEXT_MODES = {
    "translate": (lambda text: "EN " + text, {"target_lang": "英文"}),
    "polish": (lambda text: text + "（润色）", {}),
    "condense": (lambda text: re.sub(r"[，。]", "", text), {}),
    "expand": (lambda text: text + "，补充说明", {}),
    "proofread": (lambda text: text[:-1] + "！" if len(text) >= 6 and text.endswith("。") else text, {}),
}


class TestRewrite:
    @pytest.mark.parametrize("mode", list(TEXT_MODES))
    def test_text_modes_return_edit_operations(self, client, uploaded_doc, llm_factory, mode):
        rewrite, extra = TEXT_MODES[mode]
        fake = llm_factory(rewrite=rewrite)
        doc_id = uploaded_doc["doc_id"]
        resp = client.post(f"/api/docs/{doc_id}/rewrite", json={"mode": mode, **extra})
        assert resp.status_code == 200, resp.text
        body = resp.json()
        assert set(body) == REWRITE_KEYS
        assert body["mode"] == mode and body["label"] == copyedit.MODE_LABELS[mode]
        assert body["base_version"] == uploaded_doc["version"] == 0
        assert body["truncated"] is False and body["apply_hint"] is None and body["skipped"] == []
        assert body["operations"], "至少改写一条"
        before = _objects(client, doc_id)
        for op in body["operations"]:
            assert set(op) == EDIT_KEYS and op["action"] == "edit"
            assert op["before"] == before[op["shape_id"]]["text"]
            assert op["after"] != op["before"]
        # demo 稿 12 个可编辑文本对象（含表格单元格与组内文本）≤ 单批 12 条 → 恰好一次模型调用
        assert fake.batch_sizes() == [12]
        assert body["stats"] == {
            "objects": 12, "calls": 1, "changed": len(body["operations"]), "slides": 3, "remaining": 0,
        }

    def test_real_adapter_wraps_array_request_in_items(self, client, uploaded_doc, llm):
        """真实适配器：系统提示追加 items 包装要求（原有指令原样保留），解析出的对象交回规划器。"""
        resp = client.post(f"/api/docs/{uploaded_doc['doc_id']}/rewrite", json={"mode": "polish"})
        assert resp.status_code == 200, resp.text
        system = llm.calls[0]["system"]
        assert system.startswith("你是 PPT 文案编辑。")
        assert "数字、日期、金额、百分比、版本号、URL、邮箱" in system  # 原有规则都在
        assert "无法处理的条目也要返回，text 填原文。" in system
        assert '"items"' in system and system.index("输出包装") > system.index("无法处理的条目")
        assert resp.json()["operations"][0]["after"].endswith("（改写）")

    def test_requests_are_batched_by_twelve_objects(self, client, tmp_path, llm):
        doc = _upload(client, _text_deck(tmp_path / "many.pptx", [f"第 {index} 条要点" for index in range(25)]))
        resp = client.post(f"/api/docs/{doc['doc_id']}/rewrite", json={"mode": "polish"})
        assert resp.status_code == 200, resp.text
        body = resp.json()
        assert llm.batch_sizes() == [12, 12, 1]
        assert body["stats"]["calls"] == 3 and len(body["operations"]) == 25
        requested = [item["id"] for call in llm.calls for item in call["batch"]]
        assert requested == [f"s0_id{index + 2}" for index in range(25)]  # 每个对象恰好请求一次

    def test_notes_mode_one_call_per_slide(self, client, uploaded_doc, llm):
        doc_id = uploaded_doc["doc_id"]
        resp = client.post(f"/api/docs/{doc_id}/rewrite", json={"mode": "notes", "total_minutes": 10})
        assert resp.status_code == 200, resp.text
        body = resp.json()
        assert body["mode"] == "notes" and body["label"] == "讲稿"
        assert [op["slide_index"] for op in body["operations"]] == [0, 1, 2]
        for op in body["operations"]:
            assert set(op) == NOTES_KEYS and op["action"] == "edit_notes" and op["text"] == llm.notes
            assert "分钟" in op["description"]
        assert body["stats"]["calls"] == 3 and body["stats"]["slides"] == 3
        # 讲稿提示本来要的就是 JSON 对象：不追加包装要求
        assert all("输出包装" not in call["system"] and "资深演讲教练" in call["system"] for call in llm.calls)

    def test_notes_mode_slide_filter(self, client, uploaded_doc, llm):
        resp = client.post(f"/api/docs/{uploaded_doc['doc_id']}/rewrite", json={"mode": "notes", "slides": [1]})
        assert resp.status_code == 200, resp.text
        assert [op["slide_index"] for op in resp.json()["operations"]] == [1]
        assert len(llm.calls) == 1 and "第 2 页（slide_index=1）" in llm.calls[0]["user"]

    def test_filters_slides_and_shape_ids(self, client, uploaded_doc, llm):
        doc_id = uploaded_doc["doc_id"]
        resp = client.post(f"/api/docs/{doc_id}/rewrite", json={"mode": "polish", "slides": [2]})
        body = resp.json()
        assert resp.status_code == 200 and len(body["operations"]) == 2
        assert {op["slide_index"] for op in body["operations"]} == {2}
        assert {op["shape_id"] for op in body["operations"]} == {"s2_id2", "s2_id4"}
        assert llm.batch_sizes() == [2]

        llm.calls.clear()
        resp = client.post(f"/api/docs/{doc_id}/rewrite", json={"mode": "polish", "shape_ids": ["s0_id3", "s9_id1"]})
        body = resp.json()
        assert resp.status_code == 200
        assert [op["shape_id"] for op in body["operations"]] == ["s0_id3"]
        assert body["skipped"] == [{"id": "s9_id1", "reason": "对象不存在"}]
        assert llm.batch_sizes() == [1]

    def test_protected_objects_never_returned(self, client, tmp_path, llm):
        """页码 / 页脚 / logo 文本（agent 的受保护规则）不进模型请求，也不出现在操作里。"""
        doc = _upload(
            client,
            _boxes_deck(
                tmp_path / "protected.pptx",
                [
                    {"text": "品牌口号一", "name": "Logo 文案"},
                    {"text": "版权所有，保留全部权利", "name": "Footer 2"},
                    {"text": "联系电话 400-000", "top": 6300000},  # 页脚区域（y > 0.86 版心高）
                    {"text": "12", "name": "TextBox 4"},  # 纯数字：页码
                    {"text": "正常正文", "name": "正文 5"},
                ],
            ),
        )
        objects = _objects(client, doc["doc_id"])
        protected = {oid for oid, obj in objects.items() if obj["text"] != "正常正文"}
        assert len(protected) == 4
        resp = client.post(f"/api/docs/{doc['doc_id']}/rewrite", json={"mode": "polish"})
        assert resp.status_code == 200, resp.text
        body = resp.json()
        returned = {op["shape_id"] for op in body["operations"]}
        assert returned == set(objects) - protected
        assert not protected & {item["id"] for item in llm.calls[0]["batch"]}
        assert body["stats"]["objects"] == 1

    @pytest.mark.parametrize(
        "payload, fragment",
        [
            ({"mode": "foo"}, "未知模式"),
            ({"mode": "translate"}, "target_lang"),
            ({"mode": "notes", "shape_ids": ["s0_id2"]}, "shape_ids"),
            ({"mode": "polish", "total_minutes": 3}, "total_minutes"),
            ({"mode": "polish", "slides": [9]}, "页码超出范围"),
            ({"mode": "polish", "slides": [-1]}, "页码超出范围"),
            ({"mode": "polish", "shape_ids": ["s0_id999"]}, "没有可改写的文本"),
        ],
    )
    def test_bad_requests_return_400(self, client, uploaded_doc, llm, payload, fragment):
        resp = client.post(f"/api/docs/{uploaded_doc['doc_id']}/rewrite", json=payload)
        assert resp.status_code == 400, resp.text
        assert fragment in resp.json()["detail"]
        assert llm.calls == []  # 参数错误不花模型调用

    def test_no_eligible_text_returns_400(self, client, tmp_path, llm):
        prs = _blank_deck(tmp_path / "pics.pptx")
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        slide.shapes.add_picture(io.BytesIO(_png()), 0, 0, Emu(2000000), Emu(1500000))
        prs.save(str(tmp_path / "pics.pptx"))
        doc = _upload(client, tmp_path / "pics.pptx")
        for mode, fragment in (("polish", "没有可改写的文本"), ("notes", "没有可读文本")):
            resp = client.post(f"/api/docs/{doc['doc_id']}/rewrite", json={"mode": mode})
            assert resp.status_code == 400 and fragment in resp.json()["detail"]
        assert llm.calls == []

    def test_ai_not_configured_is_502(self, client, uploaded_doc):
        """conftest 不配 key：与 /chat 底层同一个错误（未配置 DEEPSEEK_API_KEY），HTTP 层回 502。"""
        resp = client.post(f"/api/docs/{uploaded_doc['doc_id']}/rewrite", json={"mode": "polish"})
        assert resp.status_code == 502
        assert resp.json() == {"detail": "未配置 DEEPSEEK_API_KEY"}
        # 输入校验先于模型调用：没配 key 时参数错误仍是 400
        assert client.post(f"/api/docs/{uploaded_doc['doc_id']}/rewrite", json={"mode": "foo"}).status_code == 400

    @pytest.mark.parametrize("kind", ["ai", "runtime"])
    def test_llm_failure_is_502(self, client, uploaded_doc, llm_factory, kind):
        from services import ai

        boom = ai.AIServiceError("网关超时") if kind == "ai" else RuntimeError("boom")
        llm_factory(error=boom)
        resp = client.post(f"/api/docs/{uploaded_doc['doc_id']}/rewrite", json={"mode": "polish"})
        assert resp.status_code == 502
        assert resp.json()["detail"] == str(boom)

    @pytest.mark.parametrize("mode", ["polish", "notes"])
    def test_operations_apply_round_trip(self, client, uploaded_doc, llm, mode):
        doc_id = uploaded_doc["doc_id"]
        body = client.post(f"/api/docs/{doc_id}/rewrite", json={"mode": mode}).json()
        assert body["operations"]
        payload = {"patches": body["operations"], "base_version": body["base_version"], "label": "AI 改稿"}
        resp = client.post(f"/api/docs/{doc_id}/apply", json=payload)
        assert resp.status_code == 200, resp.text
        assert resp.json()["version_id"] == "v1"
        after = client.get(f"/api/docs/{doc_id}").json()
        if mode == "polish":
            texts = {obj["shape_id"]: obj["text"] for obj in after["objects"]}
            assert all(texts[op["shape_id"]] == op["after"] for op in body["operations"])
        else:
            assert [slide["notes"] for slide in after["slides"]] == [llm.notes] * 3
        assert client.post(f"/api/docs/{doc_id}/apply", json=payload).status_code == 409  # 旧 base_version

    def test_over_100_operations_are_truncated(self, client, tmp_path, llm):
        texts = [f"第 {index} 条要点" for index in range(130)]  # 5 页 × 26 条
        doc = _upload(client, _text_deck(tmp_path / "big.pptx", texts, per_slide=26))
        body = client.post(f"/api/docs/{doc['doc_id']}/rewrite", json={"mode": "polish"}).json()
        assert len(body["operations"]) == 100  # /apply 单批上限
        assert body["truncated"] is True and body["apply_hint"] == "分批应用，每批不超过 100 条"
        assert body["stats"]["remaining"] == 30 and body["stats"]["changed"] == 130
        assert body["stats"]["objects"] == 130 and len(llm.calls) == 11  # 12 条一批，最后一批 10 条
        resp = client.post(
            f"/api/docs/{doc['doc_id']}/apply",
            json={"patches": body["operations"], "base_version": body["base_version"], "label": "AI 改稿"},
        )
        assert resp.status_code == 200, resp.text

    def test_macro_document_is_read_only(self, client, demo_pptx, llm):
        with zipfile.ZipFile(demo_pptx) as zin:
            items = {name: zin.read(name) for name in zin.namelist()}
        items["ppt/vbaProject.bin"] = b"\x00\x01\x02MACRO-STUB"
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, data in items.items():
                zout.writestr(name, data)
        doc = _upload(client, buf.getvalue(), "macro.pptx")
        assert doc["has_macro"] is True
        resp = client.post(f"/api/docs/{doc['doc_id']}/rewrite", json={"mode": "polish"})
        assert resp.status_code == 400 and "只读" in resp.json()["detail"]
        assert llm.calls == []
        # 只读稿仍可做一致性检查与导出
        assert client.get(f"/api/docs/{doc['doc_id']}/consistency").status_code == 200
        assert client.get(f"/api/docs/{doc['doc_id']}/export/markdown").status_code == 200


# ---------- 2. GET /api/docs/{id}/consistency ----------

CONSISTENCY_KEYS = {"issues", "stats", "score", "patches", "objects_fixed", "base_version"}


def _inconsistent_deck(path: Path) -> Path:
    return _text_deck(
        path,
        [
            "PPT 模板",
            "用 PPT 打开",
            "ppt 教程",  # 术语大小写：PPT ×3 vs ppt ×1
            "PPT 大纲",
            "你好 ，世界",  # 标点前空格
            "  前导空格",  # 多余空格（只差空白的 edit：/apply 直通路径能收）
            "完全正常的一行",
        ],
    )


class TestConsistency:
    def test_clean_deck_shape(self, client, uploaded_doc):
        resp = client.get(f"/api/docs/{uploaded_doc['doc_id']}/consistency")
        assert resp.status_code == 200, resp.text
        body = resp.json()
        assert set(body) == CONSISTENCY_KEYS
        assert body["score"] == 100 and body["issues"] == []
        assert body["patches"] == [] and body["objects_fixed"] == 0
        assert body["base_version"] == uploaded_doc["version"] == 0
        assert set(body["stats"]) == {"objects", "text_objects", "issues", "skipped_long"}

    def test_inconsistent_deck_reports_fixable_issues_with_patches(self, client, tmp_path):
        doc = _upload(client, _inconsistent_deck(tmp_path / "messy.pptx"))
        body = client.get(f"/api/docs/{doc['doc_id']}/consistency").json()
        kinds = {issue["kind"] for issue in body["issues"]}
        assert {"term_case", "space_before_punct", "edge_whitespace"} <= kinds
        for issue in body["issues"]:
            assert set(issue) == ISSUE_KEYS and issue["severity"] in ("warn", "info")
            assert issue["suggestion"]
        warn = sum(1 for issue in body["issues"] if issue["severity"] == "warn")
        info = len(body["issues"]) - warn
        assert body["score"] == max(0, 100 - 5 * warn - 2 * info) < 100
        assert body["stats"]["issues"] == len(body["issues"])
        assert body["objects_fixed"] == len(body["patches"]) >= 3
        before = _objects(client, doc["doc_id"])
        for patch in body["patches"]:
            assert set(patch) == EDIT_KEYS and patch["action"] == "edit"
            assert patch["before"] == before[patch["shape_id"]]["text"]
            assert patch["description"].startswith("一致性：")
        fixed = {patch["before"]: patch["after"] for patch in body["patches"]}
        assert fixed["ppt 教程"] == "PPT 教程"
        assert fixed["你好 ，世界"] == "你好，世界"
        assert fixed["  前导空格"] == "前导空格"

    def test_patches_apply_round_trip(self, client, tmp_path):
        doc = _upload(client, _inconsistent_deck(tmp_path / "messy.pptx"))
        first = client.get(f"/api/docs/{doc['doc_id']}/consistency").json()
        resp = client.post(
            f"/api/docs/{doc['doc_id']}/apply",
            json={"patches": first["patches"], "base_version": first["base_version"], "label": "一致性修复"},
        )
        assert resp.status_code == 200, resp.text
        texts = {obj["shape_id"]: obj["text"] for obj in resp.json()["objects"]}
        assert all(texts[patch["shape_id"]] == patch["after"] for patch in first["patches"])
        second = client.get(f"/api/docs/{doc['doc_id']}/consistency").json()
        assert second["base_version"] == 1
        assert second["issues"] == [] and second["score"] == 100 and second["patches"] == []

    def test_unfixable_issues_carry_no_patches(self, client, tmp_path):
        deck = _text_deck(tmp_path / "numbers.pptx", ["营收 1,200 万元", "营收 1200 万元", "利润 1,500 万元"])
        doc = _upload(client, deck)
        body = client.get(f"/api/docs/{doc['doc_id']}/consistency").json()
        assert any(issue["kind"] == "number_format" for issue in body["issues"])
        assert all(issue["suggestion"] for issue in body["issues"])
        assert body["patches"] == [] and body["objects_fixed"] == 0 and body["score"] < 100

    def test_protected_objects_are_excluded(self, client, tmp_path):
        """同样的不一致文案：放在页脚区域 / 名字带 logo 的文本框里就不报，普通文本框才报。"""
        texts = ["我们用 ppt 做 PPT，下一步做 PPT", "你好 ，世界"]
        protected = _upload(
            client,
            _boxes_deck(
                tmp_path / "protected.pptx",
                [
                    {"text": texts[0], "name": "Logo 说明"},
                    {"text": texts[1], "top": 6300000},
                    {"text": "一切正常", "name": "正文"},
                ],
            ),
        )
        body = client.get(f"/api/docs/{protected['doc_id']}/consistency").json()
        assert body["issues"] == [] and body["score"] == 100 and body["patches"] == []
        assert body["stats"]["text_objects"] == 1  # 受保护对象不参与扫描

        plain = _upload(client, _text_deck(tmp_path / "plain.pptx", texts))
        report = client.get(f"/api/docs/{plain['doc_id']}/consistency").json()
        assert {"term_case", "space_before_punct"} <= {issue["kind"] for issue in report["issues"]}
        assert report["patches"]  # 同样的文案，不受保护就有可应用的修复

    def test_protection_predicate_mirrors_agent_rule(self, client, tmp_path):
        import main as main_mod

        doc = _upload(
            client,
            _boxes_deck(
                tmp_path / "mixed.pptx",
                [
                    {"text": "3", "name": "TextBox 1"},
                    {"text": "页脚文字", "top": 6300000},
                    {"text": "标识文字", "name": "标志"},
                    {"text": "正文文字", "name": "正文"},
                ],
            ),
        )
        verdict = {obj["text"]: main_mod._is_protected_object(obj) for obj in _objects(client, doc["doc_id"]).values()}
        assert verdict == {"3": True, "页脚文字": True, "标识文字": True, "正文文字": False}
        assert main_mod._is_protected_object({"kind": "table_cell", "text": "3", "shape_name": "表格 / R1C1"}) is False


# ---------- 3. POST /api/docs/create-from-outline ----------


class TestCreateFromOutline:
    def test_default_template_builds_three_slides(self, client, demo_pptx):
        upload_keys = set(_upload(client, demo_pptx, "seed.pptx"))
        assert _tmp_outlines() == set()
        resp = _create(client)
        assert resp.status_code == 200, resp.text
        body = resp.json()
        assert set(body) >= upload_keys  # 与 /api/docs/upload 同一响应形状
        assert body["slide_count"] == 3 and body["version_id"] == "v0" and body["version"] == 0
        assert body["title"] == "季度计划"  # 没给 title → 封面标题
        assert body["outline"] == {
            "pages": 3, "layouts_used": ["Title Slide", "Title and Content", "Title and Content"], "warnings": [],
        }
        assert len(body["layouts"]) == 11
        assert body["message_count"] == 1 and body["messages"][-1]["kind"] == "outline"
        assert "已按大纲生成 3 页" in body["messages"][-1]["content"]
        assert _tmp_outlines() == set()  # 生成的临时文稿已清理

        prs = _pptx(body["doc_id"])
        assert (prs.slide_width, prs.slide_height) == (12192000, 6858000)  # 默认模板换成 16:9
        assert prs.core_properties.title == "季度计划"
        cover, first, second = prs.slides
        assert [slide.shapes.title.text_frame.text for slide in prs.slides] == ["季度计划", "第一节", "第二节"]
        assert cover.placeholders[1].text_frame.text == "产品部"  # 副标题占位符
        assert first.placeholders[1].text_frame.text == "要点 A\n子要点\n要点 B"
        assert second.placeholders[1].text_frame.text == "甲\n乙"
        assert second.notes_slide.notes_text_frame.text == "开场讲稿"
        render_dir = storage.render_dir(body["doc_id"], 0)
        rendered = sorted(path.name for path in render_dir.glob("slide-*.png"))
        assert rendered == ["slide-001.png", "slide-002.png", "slide-003.png"]
        assert client.get(f"/api/docs/{body['doc_id']}").json()["slide_count"] == 3

    @pytest.mark.parametrize(
        "outline, given, expected",
        [
            (OUTLINE, "我的文稿", "我的文稿"),  # 表单 title 优先
            ("- 只有要点\n- 没有标题", "", "大纲稿"),  # 没有封面标题 → 兜底
        ],
    )
    def test_title_precedence(self, client, outline, given, expected):
        resp = _create(client, outline, title=given)
        assert resp.status_code == 200, resp.text
        body = resp.json()
        assert body["title"] == expected and body["file_name"] == f"{expected}.pptx"
        assert _pptx(body["doc_id"]).core_properties.title == expected
        assert body["slide_count"] == (3 if given else 1)

    def test_template_doc_id_leaves_source_untouched(self, client, tmp_path):
        template = _upload(client, _template_deck(tmp_path / "template.pptx"))
        template_id = template["doc_id"]
        source_path = storage.current_path(template_id)
        digest_before = hashlib.sha256(source_path.read_bytes()).hexdigest()
        meta_before = storage.load_meta(template_id)
        versions_before = sorted(path.name for path in storage.versions_dir(template_id).iterdir())

        resp = _create(client, template_doc_id=template_id)
        assert resp.status_code == 200, resp.text
        body = resp.json()
        assert body["doc_id"] != template_id and body["slide_count"] == 3
        prs = _pptx(body["doc_id"])
        assert prs.slide_layouts[1].name == "品牌内容版式"  # 母版 / 版式来自模板文档
        assert (prs.slide_width, prs.slide_height) == (12192000, 6858000)
        assert body["slide_size_emu"] == {"width": 12192000, "height": 6858000}
        texts = [shape.text_frame.text for slide in prs.slides for shape in slide.shapes if shape.has_text_frame]
        assert "旧页面" not in texts  # 模板原有的页面被清掉

        # 源文档一字节没动、不升版本、不写消息
        assert hashlib.sha256(source_path.read_bytes()).hexdigest() == digest_before
        assert storage.load_meta(template_id) == meta_before
        assert sorted(path.name for path in storage.versions_dir(template_id).iterdir()) == versions_before
        assert storage.load_messages(template_id) == []
        assert client.get(f"/api/docs/{template_id}").json()["slide_count"] == 1

    def test_uploaded_template_file(self, client, tmp_path):
        template = _template_deck(tmp_path / "brand.pptx")
        resp = _create(client, title="品牌稿", template=(template.name, template.read_bytes()))
        assert resp.status_code == 200, resp.text
        body = resp.json()
        assert _pptx(body["doc_id"]).slide_layouts[1].name == "品牌内容版式"
        assert body["title"] == "品牌稿" and body["file_name"] == "品牌稿.pptx"
        assert _tmp_outlines() == set()  # 上传模板的临时副本已清理

    def test_both_template_sources_rejected(self, client, uploaded_doc, demo_pptx):
        resp = _create(
            client, template_doc_id=uploaded_doc["doc_id"], template=(demo_pptx.name, demo_pptx.read_bytes())
        )
        assert resp.status_code == 400
        assert resp.json()["detail"] == "template 与 template_doc_id 只能二选一"
        assert len(client.get("/api/docs").json()["docs"]) == 1  # 没有半成品文档
        assert _tmp_outlines() == set()

    @pytest.mark.parametrize("outline", ["", "   \n\t", "<!-- 只有注释 -->", "---"])
    def test_empty_outline_rejected(self, client, outline):
        resp = _create(client, outline)
        assert resp.status_code == 400, resp.text
        assert "空" in resp.json()["detail"]
        assert client.get("/api/docs").json()["docs"] == []

    @pytest.mark.parametrize(
        "name, payload, fragment",
        [
            ("old.ppt", b"x" * 200, "旧版/宏格式"),
            ("deck.pptm", b"x" * 200, "旧版/宏格式"),
            ("deck.docx", b"x" * 200, "只支持 .pptx 文件"),
            ("empty.pptx", b"", "空的"),
            ("tiny.pptx", b"x" * 40, "过小"),
            ("corrupt.pptx", b"x" * 200, "模板无法解析"),
        ],
    )
    def test_bad_template_file_rejected(self, client, name, payload, fragment):
        resp = _create(client, template=(name, payload))
        assert resp.status_code == 400, resp.text
        assert fragment in resp.json()["detail"]
        assert client.get("/api/docs").json()["docs"] == []
        assert _tmp_outlines() == set()

    def test_oversized_template_rejected(self, client, monkeypatch):
        import main as main_mod

        monkeypatch.setattr(main_mod, "MAX_UPLOAD_BYTES", 1024 * 1024)
        resp = _create(client, template=("big.pptx", b"x" * (2 * 1024 * 1024)))
        assert resp.status_code == 413
        assert "1 MB" in resp.json()["detail"]
        assert client.get("/api/docs").json()["docs"] == []

    @pytest.mark.parametrize("template_id, status", [("ffffffffffffffffffffffffffffffff", 404), ("not-a-doc", 400)])
    def test_template_doc_lookup_errors(self, client, template_id, status):
        resp = _create(client, template_doc_id=template_id)
        assert resp.status_code == status, resp.text

    def test_template_doc_honours_password(self, client, uploaded_doc):
        doc_id = uploaded_doc["doc_id"]
        assert client.post(f"/api/docs/{doc_id}/password", json={"password": "s3cret"}).status_code == 200
        resp = _create(client, template_doc_id=doc_id)
        assert resp.status_code == 401 and resp.json()["detail"] == PASSWORD_DETAIL
        resp = _create(client, template_doc_id=doc_id, headers={"X-Doc-Password": "s3cret"})
        assert resp.status_code == 200, resp.text
        assert resp.json()["slide_count"] == 3

    def test_render_failure_rolls_back_doc_and_temp_files(self, client, monkeypatch):
        def boom(*args, **kwargs):
            raise render_mod.RenderError("soffice 挂了")

        monkeypatch.setattr(render_mod, "render_pptx", boom)
        resp = _create(client)
        assert resp.status_code == 500
        assert client.get("/api/docs").json()["docs"] == []  # 半成品文档目录已回滚
        assert _tmp_outlines() == set()  # 生成的临时文稿没泄漏

    def test_later_failure_cleans_temp_copy(self, client, tmp_path, monkeypatch):
        import main as main_mod

        def refuse(*args, **kwargs):
            raise HTTPException(status_code=503, detail="模拟落盘失败")

        monkeypatch.setattr(main_mod, "_create_doc_from_pptx", refuse)
        template = _template_deck(tmp_path / "brand.pptx")
        resp = _create(client, template=(template.name, template.read_bytes()))
        assert resp.status_code == 503
        assert client.get("/api/docs").json()["docs"] == []
        assert _tmp_outlines() == set()


# ---------- 4. 导出：HTML / 长图 / Markdown ----------


@pytest.fixture()
def rich_doc(client, tmp_path) -> dict:
    return _upload(client, _rich_deck(tmp_path / "rich.pptx"), "rich.pptx")


def _disposition(kind: str, ascii_name: str, utf8_name: str) -> str:
    """Content-Disposition 期望值：ASCII 回退名 + RFC 5987 的 UTF-8 原名。"""
    return f'{kind}; filename="{ascii_name}"; filename*=UTF-8' + "''" + utf8_name


def _sections(html: str) -> list:
    return re.findall(r"<section ", html)


class TestExportHtml:
    def test_embeds_pages_with_titles_and_notes(self, client, rich_doc):
        resp = client.get(f"/api/docs/{rich_doc['doc_id']}/export/html")
        assert resp.status_code == 200, resp.text
        assert resp.headers["content-type"].startswith("text/html")
        assert resp.headers["content-disposition"] == _disposition("inline", "deck.html", "rich.html")
        assert resp.headers["cache-control"] == "no-store"
        assert resp.text.startswith("<!doctype html>") and "<title>rich</title>" in resp.text
        assert len(_sections(resp.text)) == 3
        assert 'data-title="季度总结"' in resp.text and 'data-title="关键数据"' in resp.text
        assert 'data-index="1"' in resp.text and 'data-hidden="false"' in resp.text
        assert 'data-hidden="true"' not in resp.text
        images = re.findall(r'src="data:image/png;base64,([A-Za-z0-9+/=]+)"', resp.text)
        assert len(images) == 3  # 每页内嵌一张页图
        assert base64.b64decode(images[1]) == (storage.render_dir(rich_doc["doc_id"], 0) / "slide-002.png").read_bytes()
        assert '<div class="notes-src" hidden>讲稿：先看结论。</div>' in resp.text

    def test_hidden_slides_skipped_unless_requested(self, client, rich_doc):
        doc_id = rich_doc["doc_id"]
        _hide_page(client, doc_id, 3)
        resp = client.get(f"/api/docs/{doc_id}/export/html")
        assert resp.status_code == 200, resp.text
        assert len(_sections(resp.text)) == 2
        assert 'data-title="目录"' not in resp.text and 'data-hidden="true"' not in resp.text
        assert "1 / 2" in resp.text
        resp = client.get(f"/api/docs/{doc_id}/export/html?include_hidden=1")
        assert len(_sections(resp.text)) == 3
        assert 'data-title="目录"' in resp.text and 'data-hidden="true"' in resp.text
        assert '<span class="badge-hidden">已隐藏</span>' in resp.text

    def test_all_hidden_needs_include_hidden(self, client, demo_pptx):
        doc = _upload(client, demo_pptx)
        client.post(f"/api/docs/{doc['doc_id']}/apply", json={"patches": [{"action": "hide_slide", "payload": {}}]})
        for url in ("export/html", "export/long-image.png", "export/markdown"):
            resp = client.get(f"/api/docs/{doc['doc_id']}/{url}")
            assert resp.status_code == 400 and "include_hidden" in resp.json()["detail"], url

    def test_missing_renders_are_regenerated_once(self, client, rich_doc, monkeypatch):
        doc_id = rich_doc["doc_id"]
        for path in storage.render_dir(doc_id, 0).glob("slide-*.png"):
            path.unlink()
        calls = _valid_png_renderer(monkeypatch, _png())
        assert client.get(f"/api/docs/{doc_id}/export/html").status_code == 200
        assert len(calls) == 1
        # Markdown 从文稿结构生成，不需要页图
        assert client.get(f"/api/docs/{doc_id}/export/markdown").status_code == 200
        assert len(calls) == 1


class TestExportLongImage:
    @pytest.fixture()
    def png_doc(self, client, demo_pptx, monkeypatch) -> dict:
        _valid_png_renderer(monkeypatch, _png(4, 3))  # 长图要真解码像素：conftest 的 1px PNG 读不出
        return _upload(client, demo_pptx, "demo.pptx")

    def _size(self, resp) -> tuple:
        assert resp.status_code == 200, resp.text
        assert resp.headers["content-type"] == "image/png"
        assert resp.headers["cache-control"] == "no-store"
        assert resp.content.startswith(b"\x89PNG\r\n\x1a\n")
        return Image.open(io.BytesIO(resp.content)).size

    def test_single_column_stacks_pages(self, client, png_doc):
        resp = client.get(f"/api/docs/{png_doc['doc_id']}/export/long-image.png")
        assert self._size(resp) == (4, 3 * 3 + 24 * 2)
        assert resp.headers["content-disposition"] == _disposition("attachment", "demo-__.png", quote("demo-长图.png"))

    def test_grid_columns_and_gap(self, client, png_doc):
        resp = client.get(f"/api/docs/{png_doc['doc_id']}/export/long-image.png?columns=2&gap=10")
        assert self._size(resp) == (4 * 2 + 10, 3 + 10 + 3)

    def test_hidden_slides_skipped_unless_requested(self, client, png_doc):
        doc_id = png_doc["doc_id"]
        _hide_page(client, doc_id, 2)
        assert self._size(client.get(f"/api/docs/{doc_id}/export/long-image.png")) == (4, 3 + 24 + 3)
        full = client.get(f"/api/docs/{doc_id}/export/long-image.png?include_hidden=1")
        assert self._size(full) == (4, 3 * 3 + 24 * 2)

    @pytest.mark.parametrize(
        "query, name",
        [
            ("columns=0", "columns"), ("columns=7", "columns"), ("columns=abc", "columns"), ("columns=2.5", "columns"),
            ("gap=201", "gap"), ("gap=-1", "gap"), ("gap=x", "gap"),
        ],
    )
    def test_invalid_params_return_400(self, client, png_doc, query, name):
        resp = client.get(f"/api/docs/{png_doc['doc_id']}/export/long-image.png?{query}")
        assert resp.status_code == 400
        assert resp.json()["detail"].startswith(name)

    def test_bounds_are_inclusive(self, client, png_doc):
        base = f"/api/docs/{png_doc['doc_id']}/export/long-image.png"
        assert client.get(f"{base}?columns=6&gap=200").status_code == 200
        assert client.get(f"{base}?columns=1&gap=0").status_code == 200
        assert client.get(f"{base}?columns=&gap=").status_code == 200  # 空值取默认


class TestExportMarkdown:
    def test_document_structure(self, client, rich_doc):
        resp = client.get(f"/api/docs/{rich_doc['doc_id']}/export/markdown")
        assert resp.status_code == 200, resp.text
        assert resp.headers["content-type"].startswith("text/markdown")
        assert resp.headers["content-disposition"] == _disposition("attachment", "rich.md", "rich.md")
        text = resp.text
        assert text.startswith("# rich\n")
        assert "> 作者：张三" in text
        assert "## 1. 季度总结" in text and "## 2. 关键数据" in text and "## 3. 目录" in text
        assert "| 季度 | 营收 |" in text and "| Q1 | 120 |" in text  # 表格：首行表头
        assert "普通段落" in text and "\n- 项目符号一\n" in text and "\n  - 二级符号" in text
        assert "`图表：营收趋势`" in text and "![image.png](slide-2-image-1)" in text
        assert "组内文本" in text  # 分组递归
        assert "> **备注**：\n> 讲稿：先看结论。" in text

    def test_slide_blocks_shape(self, rich_doc):
        first, second, third = _pptx(rich_doc["doc_id"]).slides
        assert export_blocks.slide_title(first) == "季度总结"
        # 标题占位符不进 blocks：build_markdown 已经用 slide["title"] 打出 `## N. 标题`
        assert export_blocks.slide_blocks(first) == [
            {"type": "paragraph", "text": "产品部"},
        ]
        blocks = export_blocks.slide_blocks(second)
        assert not any(b["type"] == "heading" and b["text"] == "关键数据" for b in blocks)
        assert {"type": "paragraph", "text": "普通段落"} in blocks
        assert {"type": "bullet", "level": 0, "text": "项目符号一"} in blocks
        assert {"type": "bullet", "level": 1, "text": "二级符号"} in blocks
        assert {"type": "table", "header": ["季度", "营收"], "rows": [["Q1", "120"], ["Q2", "150"]]} in blocks
        assert {"type": "picture", "alt": "image.png"} in blocks
        assert {"type": "chart", "title": "营收趋势"} in blocks
        assert export_blocks.slide_blocks(third)[0] == {
            "type": "group", "children": [{"type": "paragraph", "text": "组内文本"}],
        }

    def test_markdown_prints_each_slide_title_once(self, client, rich_doc):
        text = client.get(f"/api/docs/{rich_doc['doc_id']}/export/markdown").text
        assert "## 1. 季度总结" in text
        assert "### 季度总结" not in text

    def test_hidden_slides_skipped_unless_requested(self, client, rich_doc):
        doc_id = rich_doc["doc_id"]
        _hide_page(client, doc_id, 3)
        text = client.get(f"/api/docs/{doc_id}/export/markdown").text
        assert "## 1. 季度总结" in text and "## 2. 关键数据" in text
        assert "## 3." not in text and "组内文本" not in text and "已隐藏" not in text
        text = client.get(f"/api/docs/{doc_id}/export/markdown?include_hidden=1").text
        assert "## 3. 目录" in text and "组内文本" in text and "> （已隐藏）" in text

    def test_untitled_slides_and_merged_cells(self, client, uploaded_doc):
        """demo 稿：文本框不是标题占位符；合并单元格的文字只出现一次。"""
        resp = client.get(f"/api/docs/{uploaded_doc['doc_id']}/export/markdown")
        assert resp.headers["content-disposition"] == _disposition("attachment", "demo.md", "demo.md")
        text = resp.text
        assert "## 1. 无标题" in text and "项目进展汇报" in text
        assert "基础设施建设 | 200 万 |  |" in text
        assert "> **备注**：\n> 讲稿：先回顾里程碑。" in text
        assert "> 作者" not in text  # 没有作者就不出作者行


# ---------- 5. 守卫：密码保护 / 不存在的文档 ----------

NEW_DOC_ENDPOINTS = ("rewrite", "consistency", "export/html", "export/long-image.png", "export/markdown")


class TestGuards:
    def test_password_protected_doc_rejects_without_header(self, client, demo_pptx, monkeypatch, llm):
        _valid_png_renderer(monkeypatch, _png(4, 3))  # 长图需要能解码的页图
        doc = _upload(client, demo_pptx)
        doc_id = doc["doc_id"]
        assert client.post(f"/api/docs/{doc_id}/password", json={"password": "s3cret"}).status_code == 200
        headers = {"X-Doc-Password": "s3cret"}
        for endpoint in NEW_DOC_ENDPOINTS:
            url = f"/api/docs/{doc_id}/{endpoint}"
            method, kwargs = ("post", {"json": {"mode": "polish"}}) if endpoint == "rewrite" else ("get", {})
            resp = getattr(client, method)(url, **kwargs)
            assert resp.status_code == 401, f"{method.upper()} {endpoint}: {resp.text}"
            assert resp.json() == {"detail": PASSWORD_DETAIL}
            resp = getattr(client, method)(url, headers=headers, **kwargs)
            assert resp.status_code == 200, f"{method.upper()} {endpoint}: {resp.text}"
        assert len(llm.calls) == 1  # 只在带了正确密码的那次 rewrite 里调了模型

        resp = _create(client, template_doc_id=doc_id)
        assert resp.status_code == 401 and resp.json()["detail"] == PASSWORD_DETAIL
        assert _create(client, template_doc_id=doc_id, headers=headers).status_code == 200

    def test_wrong_password_is_rejected(self, client, uploaded_doc):
        doc_id = uploaded_doc["doc_id"]
        client.post(f"/api/docs/{doc_id}/password", json={"password": "s3cret"})
        for endpoint in NEW_DOC_ENDPOINTS:
            method, kwargs = ("post", {"json": {"mode": "polish"}}) if endpoint == "rewrite" else ("get", {})
            wrong = {"X-Doc-Password": "wrong"}
            resp = getattr(client, method)(f"/api/docs/{doc_id}/{endpoint}", headers=wrong, **kwargs)
            assert resp.status_code == 401, endpoint

    def test_unknown_document_is_404(self, client):
        base = "/api/docs/deadbeefdeadbeefdeadbeefdeadbeef"
        assert client.post(f"{base}/rewrite", json={"mode": "polish"}).status_code == 404
        for endpoint in NEW_DOC_ENDPOINTS[1:]:
            assert client.get(f"{base}/{endpoint}").status_code == 404, endpoint
