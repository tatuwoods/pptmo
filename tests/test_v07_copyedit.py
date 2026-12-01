"""v0.7：文案批量改写规划器（copyedit）—— 翻译 / 润色 / 精简 / 扩写 / 校对 / 讲稿。

只测纯函数：objects 按 parse.py 的 schema 手工构造，模型是假 callable，
不依赖 LibreOffice / 渲染。最后两节把产出的 patch 推进真实的
agent._OperationStore.add_batch（与 test_agent_ops_v03.py 同样的构造）并经
edits.apply_patches_to_file 落到一个 python-pptx 生成的真文件上——
契约是证明出来的，不是假设出来的。
"""
from __future__ import annotations

import copy
import inspect
import json
import random
import re
import time
from typing import Any, Callable, Dict, List, Optional, Tuple

import pytest
from pptx import Presentation
from pptx.util import Emu, Pt

from services import copyedit

SLIDE_SIZE = {"width": 12192000, "height": 6858000}
NOTES_REPLY = "大家好。\n这一页讲两个重点。"


# ---------- 手工构造的对象（parse.py schema） ----------


def _box(x: int, y: int, w: int, h: int) -> Dict[str, int]:
    return {"x": x, "y": y, "w": w, "h": h}


def _text(shape_id: str, slide_index: int, text: str, **extra: Any) -> Dict[str, Any]:
    return {
        "slide_index": slide_index,
        "shape_index": 1,
        "shape_id": shape_id,
        "shape_name": "文本框",
        "kind": "text",
        "text": text,
        "bbox_emu": _box(1000000, 2000000, 8000000, 1500000),
        "slide_size_emu": SLIDE_SIZE,
        "grouped": False,
        "parent_shape_id": None,
        "group_path": [],
        "deletable": True,
        "movable": True,
        "resizable": True,
        "font_name": None,
        "font_size_pt": 18.0,
        "bold": None,
        "italic": None,
        "color": None,
        "alignment": None,
        **extra,
    }


def _cell(shape_id: str, table_id: str, slide_index: int, row: int, col: int, text: str) -> Dict[str, Any]:
    return {
        "slide_index": slide_index,
        "shape_index": 3,
        "shape_id": shape_id,
        "shape_name": f"预算表 / R{row + 1}C{col + 1}",
        "kind": "table_cell",
        "text": text,
        "bbox_emu": _box(1000000 + col * 4000000, 1000000 + row * 1000000, 4000000, 1000000),
        "slide_size_emu": SLIDE_SIZE,
        "table_shape_id": table_id,
        "row": row,
        "col": col,
        "row_span": 1,
        "col_span": 1,
        "table_rows": 2,
        "table_cols": 2,
        "grouped": False,
        "parent_shape_id": table_id,
        "group_path": [],
        "deletable": False,
        "movable": False,
        "resizable": False,
        "alignment": None,
        "font_name": None,
        "font_size_pt": 12.0,
        "bold": None,
        "italic": None,
        "color": None,
    }


def _node(shape_id: str, slide_index: int, text: str) -> Dict[str, Any]:
    return {
        "slide_index": slide_index,
        "shape_index": 7,
        "shape_id": shape_id,
        "shape_name": "流程图 节点 1",
        "kind": "smartart_node",
        "text": text,
        "bbox_emu": _box(1000000, 3000000, 6000000, 2500000),
        "slide_size_emu": SLIDE_SIZE,
        "grouped": False,
        "parent_shape_id": None,
        "group_path": [],
        "deletable": False,
        "movable": False,
        "resizable": False,
    }


def _other(shape_id: str, kind: str, slide_index: int, text: str = "", **extra: Any) -> Dict[str, Any]:
    return {
        "slide_index": slide_index,
        "shape_index": 2,
        "shape_id": shape_id,
        "shape_name": kind,
        "kind": kind,
        "text": text,
        "bbox_emu": _box(9000000, 500000, 2000000, 1500000),
        "slide_size_emu": SLIDE_SIZE,
        "grouped": False,
        "parent_shape_id": None,
        "group_path": [],
        **extra,
    }


# 3 页：普通文本 + 分组内文本 + 表格单元格 + SmartArt 节点，外加不可编辑的图片 / 图表 / SmartArt 聚合对象
EDITABLE_IDS = [
    "s0_id1", "s0_id2", "s0_id5",
    "s1_id6_c0_0", "s1_id6_c0_1", "s1_id6_c1_0", "s1_id6_c1_1",
    "s2_id7_n0", "s2_id7_n1", "s2_id7_n2",
]
TABLES = [
    {
        "shape_id": "s1_id6", "slide_index": 1, "name": "预算表", "rows": 2, "cols": 2,
        "bbox_emu": _box(1000000, 1000000, 8000000, 2000000), "cell_count": 4,
        "editable_cells": 4, "grouped": False,
    }
]


def _deck() -> List[Dict[str, Any]]:
    return [
        _text(
            "s0_id1", 0, "项目进展汇报", shape_name="标题", font_size_pt=32.0, bold=True,
            bbox_emu=_box(1000000, 500000, 6000000, 1000000),
        ),
        _text(
            "s0_id2", 0,
            "本季度完成了三个关键里程碑。\n收入增长 20%，详见 https://example.com/report 或联系 a.b@example.com",
        ),
        _other("s0_id3", "picture", 0, alt_text="团队合影"),
        _text(
            "s0_id5", 0, "第一章 总体情况", grouped=True, parent_shape_id="s0_id4", group_path=["s0_id4"],
            deletable=False, movable=False, resizable=False,
            bbox_emu=_box(3000000, 1000000, 3000000, 500000),
        ),
        _cell("s1_id6_c0_0", "s1_id6", 1, 0, 0, "项目"),
        _cell("s1_id6_c0_1", "s1_id6", 1, 0, 1, "金额"),
        _cell("s1_id6_c1_0", "s1_id6", 1, 1, 0, "基础设施建设"),
        _cell("s1_id6_c1_1", "s1_id6", 1, 1, 1, "200 万"),
        _other("s2_id7", "smartart", 2, text="计划\n执行\n复盘", shape_name="流程图"),
        _node("s2_id7_n0", 2, "计划"),
        _node("s2_id7_n1", 2, "执行"),
        _node("s2_id7_n2", 2, "复盘"),
        _other("s2_id8", "chart", 2, chart_type="COLUMN_CLUSTERED", series=["收入"]),
    ]


# ---------- 假模型 ----------


def _prefix(prefix: str) -> Callable[[Dict[str, str]], str]:
    return lambda item: prefix + item["text"]


class FakeLLM:
    """文本模式假模型：记录每次调用，按 transform(item) 逐条生成新文本。

    raw 可直接指定回复原文（测试代码块 / 包装对象 / 非 JSON 等情形）。
    """

    def __init__(
        self,
        transform: Optional[Callable[[Dict[str, str]], str]] = None,
        raw: Optional[str] = None,
    ) -> None:
        self.calls: List[Tuple[str, str]] = []
        self.transform = transform or (lambda item: item["text"])
        self.raw = raw

    @staticmethod
    def items_of(user_prompt: str) -> List[Dict[str, str]]:
        # 用户提示词最后一行就是待处理的 JSON 数组（文本里的换行已被转义）
        return json.loads(user_prompt.rstrip().rsplit("\n", 1)[-1])

    def __call__(self, system_prompt: str, user_prompt: str) -> str:
        self.calls.append((system_prompt, user_prompt))
        if self.raw is not None:
            return self.raw
        items = self.items_of(user_prompt)
        return json.dumps(
            [{"id": item["id"], "text": self.transform(item)} for item in items], ensure_ascii=False
        )

    def requested_ids(self) -> List[str]:
        return [item["id"] for _system, user in self.calls for item in self.items_of(user)]


class NotesLLM:
    """讲稿模式假模型：每页一次调用，默认回 {"notes": ...}。"""

    def __init__(self, reply: Optional[Callable[[str, str], str]] = None) -> None:
        self.calls: List[Tuple[str, str]] = []
        self.reply = reply or (lambda system, user: json.dumps({"notes": NOTES_REPLY}, ensure_ascii=False))

    def __call__(self, system_prompt: str, user_prompt: str) -> str:
        self.calls.append((system_prompt, user_prompt))
        return self.reply(system_prompt, user_prompt)


def _run(mode: str, llm: Any, objects: Optional[List[Dict[str, Any]]] = None, **kwargs: Any) -> Dict[str, Any]:
    if mode == "translate" and "target_lang" not in kwargs:
        kwargs["target_lang"] = "英文"
    return copyedit.plan_rewrite(_deck() if objects is None else objects, mode=mode, call_llm=llm, **kwargs)


# ---------- 常量 / 产出形状 ----------


def test_modes_and_labels():
    assert copyedit.MODES == ("translate", "polish", "condense", "expand", "proofread", "notes")
    assert set(copyedit.MODE_LABELS) == set(copyedit.MODES)
    assert copyedit.MODE_LABELS["translate"] == "翻译"
    assert copyedit.MODE_LABELS["proofread"] == "校对"
    assert copyedit.MODE_LABELS["notes"] == "讲稿"


def test_patch_shape_and_eligible_kinds():
    result = _run("translate", FakeLLM(_prefix("EN·")))
    assert set(result) == {"mode", "label", "patches", "skipped", "stats"}
    assert set(result["stats"]) == {"objects", "calls", "changed", "slides"}
    assert result["mode"] == "translate" and result["label"] == "翻译"
    assert result["skipped"] == []
    # 图片 / 图表（无文本）与 SmartArt 聚合对象不参与；分组内文本、单元格、SmartArt 节点参与
    assert [patch["shape_id"] for patch in result["patches"]] == EDITABLE_IDS
    for patch in result["patches"]:
        assert set(patch) == {"action", "shape_id", "slide_index", "before", "after", "description"}
        assert patch["action"] == "edit"
        assert patch["slide_index"] == int(patch["shape_id"][1:patch["shape_id"].index("_")])
        assert patch["description"].startswith("翻译：")
    assert result["stats"] == {"objects": 10, "calls": 1, "changed": 10, "slides": 3}


def test_inputs_are_not_mutated():
    objects = _deck()
    snapshot = copy.deepcopy(objects)
    _run("translate", FakeLLM(_prefix("EN·")), objects)
    _run("notes", NotesLLM(), objects, total_minutes=3)
    assert objects == snapshot


def test_module_stays_pure_no_runtime_coupling_to_apply_layer():
    source = inspect.getsource(copyedit)
    for forbidden in (
        "import requests", "subprocess", "open(", "from services", "import agent", "import edits", "import main",
    ):
        assert forbidden not in source, forbidden


# ---------- 分批 ----------


def test_batching_respects_object_limit():
    objects = [_text(f"s0_id{index}", 0, f"第 {index} 条文案，内容很短。") for index in range(1, 31)]
    llm = FakeLLM(_prefix("EN "))
    result = _run("translate", llm, objects)
    assert result["stats"] == {"objects": 30, "calls": 3, "changed": 30, "slides": 1}
    assert [len(llm.items_of(user)) for _system, user in llm.calls] == [12, 12, 6]
    assert llm.requested_ids() == [obj["shape_id"] for obj in objects]


def test_batching_respects_char_limit():
    objects = [_text(f"s0_id{index}", 0, "字" * 1500) for index in range(1, 11)]
    llm = FakeLLM(_prefix("EN "))
    result = _run("translate", llm, objects)
    assert [len(llm.items_of(user)) for _system, user in llm.calls] == [4, 4, 2]
    for _system, user in llm.calls:
        assert sum(len(item["text"]) for item in llm.items_of(user)) <= 6000
    assert result["stats"]["changed"] == 10


def test_every_call_within_both_limits():
    objects = [_text(f"s0_id{index}", 0, "条" * (37 * index + 5)) for index in range(1, 41)]
    llm = FakeLLM(_prefix("EN "))
    result = _run("translate", llm, objects)
    assert result["stats"]["calls"] >= 3 and result["stats"]["changed"] == 40
    for _system, user in llm.calls:
        items = llm.items_of(user)
        assert len(items) <= 12
        assert sum(len(item["text"]) for item in items) <= 6000


def test_huge_object_gets_its_own_call():
    objects = [_text(f"s0_id{index}", 0, f"第 {index} 条文案") for index in range(1, 30)]
    objects.insert(7, _text("s0_id99", 0, "长" * 7000))
    llm = FakeLLM(_prefix("EN "))
    result = _run("translate", llm, objects)
    per_call = [llm.items_of(user) for _system, user in llm.calls]
    huge_calls = [items for items in per_call if any(item["id"] == "s0_id99" for item in items)]
    assert len(huge_calls) == 1 and [item["id"] for item in huge_calls[0]] == ["s0_id99"]
    for items in per_call:
        assert len(items) == 1 or sum(len(item["text"]) for item in items) <= 6000
    assert result["skipped"] == [] and result["stats"]["changed"] == 30
    assert sorted(llm.requested_ids()) == sorted(obj["shape_id"] for obj in objects)


def test_custom_limits_and_no_eligible_objects_means_no_calls():
    objects = [_text(f"s0_id{index}", 0, "短文案") for index in range(1, 6)]
    llm = FakeLLM(_prefix("EN "))
    result = _run("translate", llm, objects, max_objects_per_call=2)
    assert [len(llm.items_of(user)) for _system, user in llm.calls] == [2, 2, 1]
    silent = FakeLLM()
    empty = _run("translate", silent, objects, slides=[3])
    assert silent.calls == []
    assert empty["patches"] == [] and empty["skipped"] == []
    assert empty["stats"] == {"objects": 0, "calls": 0, "changed": 0, "slides": 0}


# ---------- 筛选 / 保护 ----------


def test_filter_by_slides():
    llm = FakeLLM(_prefix("EN "))
    result = _run("translate", llm, slides=[1])
    assert llm.requested_ids() == ["s1_id6_c0_0", "s1_id6_c0_1", "s1_id6_c1_0", "s1_id6_c1_1"]
    assert result["stats"] == {"objects": 4, "calls": 1, "changed": 4, "slides": 1}


def test_filter_by_shape_ids_and_report_unknown_ids():
    llm = FakeLLM(_prefix("EN "))
    result = _run("translate", llm, shape_ids=["s0_id5", "s0_id2", "s0_id3", "s9_id777", "s2_id7", "s0_id2"])
    assert llm.requested_ids() == ["s0_id2", "s0_id5"]   # 按文档顺序请求，重复 id 只算一次
    assert [patch["shape_id"] for patch in result["patches"]] == ["s0_id2", "s0_id5"]
    assert result["skipped"] == [
        {"id": "s0_id3", "reason": "对象没有可编辑文本"},
        {"id": "s9_id777", "reason": "对象不存在"},
        {"id": "s2_id7", "reason": "对象没有可编辑文本"},
    ]


def test_shape_ids_outside_selected_slides():
    result = _run("translate", FakeLLM(_prefix("EN ")), slides=[0], shape_ids=["s0_id1", "s1_id6_c0_0"])
    assert [patch["shape_id"] for patch in result["patches"]] == ["s0_id1"]
    assert result["skipped"] == [{"id": "s1_id6_c0_0", "reason": "对象不在所选页面内"}]


def test_protection_predicate_excludes_objects():
    seen: List[str] = []

    def is_protected(obj: Dict[str, Any]) -> bool:
        seen.append(obj["shape_id"])
        return obj["shape_id"] in ("s0_id1", "s2_id7_n1")

    llm = FakeLLM(_prefix("EN "))
    result = _run("translate", llm, is_protected=is_protected)
    assert sorted(seen) == sorted(EDITABLE_IDS)          # 只对候选对象调用
    assert "s0_id1" not in llm.requested_ids() and "s2_id7_n1" not in llm.requested_ids()
    assert result["skipped"] == []                        # 受保护是「不参与」，不算失败
    assert result["stats"] == {"objects": 8, "calls": 1, "changed": 8, "slides": 3}


def test_protection_predicate_used_for_notes_digest_too():
    llm = NotesLLM()
    result = _run("notes", llm, slides=[0], is_protected=lambda obj: obj["shape_id"] == "s0_id1")
    assert "项目进展汇报" not in llm.calls[0][1]
    assert "本季度完成了三个关键里程碑" in llm.calls[0][1]
    assert len(result["patches"]) == 1


def test_inconsistent_or_duplicate_objects_are_skipped():
    objects = [
        _text("s0_id1", 0, "正常文案"),
        _text("s1_id9", 0, "前缀页码对不上"),                  # id 说第 1 页，slide_index 却是 0
        _text("s0_id1", 0, "重复 id 的第二条"),
        _text("s0_id2", 0, "   "),                              # 只有空白 = 没有文本
        _text("s0_id3", None, "没有页码"),
        _text("s0_id4", 0, 12345),                              # text 不是字符串
        "not a dict",
    ]
    result = _run("translate", FakeLLM(_prefix("EN ")), objects)
    assert [patch["shape_id"] for patch in result["patches"]] == ["s0_id1"]
    assert result["skipped"] == [
        {"id": "s1_id9", "reason": "slide_index 与 shape_id 前缀不一致，无法生成可应用的补丁"},
        {"id": "s0_id1", "reason": "对象 id 重复，已忽略重复项"},
    ]


# ---------- 逐条校验 ----------


@pytest.mark.parametrize(
    "original,new,fragment",
    [
        ("收入增长 20%", "Revenue grew 25%", "数字被改动"),
        ("收入增长 20%", "Revenue grew strongly", "数字被改动"),          # 数字被删
        ("收入增长 20%", "Revenue grew 20.0%", "数字被改动"),            # 20 ≠ 20.0：数字不做等价换算
        ("详见 https://example.com/a", "see https://example.org/a", "链接或邮箱被改动"),
        ("详见 https://example.com/a", "see the link", "链接或邮箱被改动"),
        ("联系 a.b@example.com", "contact x.y@example.com", "链接或邮箱被改动"),
        ("尊敬的{客户名}", "Dear {customer}", "占位符被改动"),
        ("尊敬的{客户名}", "Dear customer", "占位符被改动"),
        ("第一点\n第二点", "Point one Point two", "段落数与原文不一致"),
        ("第一点\n第二点", "Point one\nPoint two\nExtra", "段落数与原文不一致"),
        ("第一点\n第二点", "Point one\n\nPoint two", "段落数与原文不一致"),   # 中间多出空段
        ("你好", "   ", "改写结果为空"),
        ("你好", "", "改写结果为空"),
        ("你好", 123, "模型返回的文本不是字符串"),
        ("你好", None, "模型返回的文本不是字符串"),
        ("你好", {"text": "hi"}, "模型返回的文本不是字符串"),
        ("短文本", "x" * 1300, "改写结果过长"),
        ("字" * 500, "x" * 2001, "改写结果过长"),                        # 4 倍上限
    ],
)
def test_validation_rules_skip_with_reason(original: str, new: Any, fragment: str) -> None:
    result = _run("translate", FakeLLM(lambda item: new), [_text("s0_id1", 0, original)])
    assert result["patches"] == []
    assert result["stats"]["changed"] == 0 and result["stats"]["calls"] == 1
    assert len(result["skipped"]) == 1
    assert result["skipped"][0]["id"] == "s0_id1"
    assert fragment in result["skipped"][0]["reason"]


def test_skip_reasons_are_chinese_and_specific():
    cases = {
        "收入增长 20%": "收入增长 21%",
        "第一点\n第二点": "只有一点",
    }
    objects = [_text("s0_id1", 0, "收入增长 20%"), _text("s0_id2", 0, "第一点\n第二点")]
    result = _run("translate", FakeLLM(lambda item: cases[item["text"]]), objects)
    assert [entry["reason"] for entry in result["skipped"]] == [
        "数字被改动（数字须原样保留）",
        "段落数与原文不一致（原文 2 段，改写后 1 段）",
    ]


def test_numeric_tokens_must_match_as_multiset_in_every_mode():
    original = "2024 年营收 1,000 万元，增长 12.5%；2023 年为 889 万元"
    good = "改写后的 889 万元、12.5%、1,000 万元与 2023 / 2024 年"      # 顺序可变，多重集相同
    bad = "2024 年营收 1,000 万元，增长 12.5%；2023 年为 890 万元"      # 889 → 890
    for mode in copyedit.TEXT_MODES:
        rejected = _run(mode, FakeLLM(lambda item: bad), [_text("s0_id1", 0, original)])
        assert rejected["patches"] == [] and "数字被改动" in rejected["skipped"][0]["reason"], mode
        if mode == "proofread":
            continue                                                      # 整句重排超出校对的改动幅度，另行覆盖
        accepted = _run(mode, FakeLLM(lambda item: good), [_text("s0_id1", 0, original)])
        assert [patch["after"] for patch in accepted["patches"]] == [good], mode


def test_surrounding_noise_and_fullwidth_digits_are_tolerated():
    original = "本季度营收２０２４万元，同比增长两成，详见附表说明。"
    result = _run("proofread", FakeLLM(lambda item: "  本季度营收2024万元，同比增长两成，详见附表说明。 \n"), [_text("s0_id1", 0, original)])
    assert [patch["after"] for patch in result["patches"]] == ["本季度营收2024万元，同比增长两成，详见附表说明。"]


def test_unchanged_text_is_not_emitted_and_not_counted_as_skipped():
    same = _run("polish", FakeLLM(lambda item: item["text"]))
    assert same["patches"] == [] and same["skipped"] == []
    assert same["stats"] == {"objects": 10, "calls": 1, "changed": 0, "slides": 3}
    # 只差空白：store 会按「新文本与原文相同」拒掉，这里按未修改处理
    objects = [_text("s0_id1", 0, "收入 增长 20%")]
    whitespace = _run("proofread", FakeLLM(lambda item: "收入  增长  20% "), objects)
    assert whitespace["patches"] == [] and whitespace["skipped"] == []


def test_mixed_batch_keeps_good_items_and_reports_bad_ones_in_document_order():
    objects = [
        _text("s0_id1", 0, "第一句"),
        _text("s0_id2", 0, "增长 20%"),
        _text("s0_id3", 0, "保持不变"),
        _text("s0_id4", 0, "多段\n文本"),
    ]
    answers = {"s0_id1": "Sentence one", "s0_id2": "grew 25%", "s0_id3": "保持不变", "s0_id4": "single line"}
    result = _run("translate", FakeLLM(lambda item: answers[item["id"]]), objects)
    assert [(patch["shape_id"], patch["after"]) for patch in result["patches"]] == [("s0_id1", "Sentence one")]
    assert result["skipped"] == [
        {"id": "s0_id2", "reason": "数字被改动（数字须原样保留）"},
        {"id": "s0_id4", "reason": "段落数与原文不一致（原文 2 段，改写后 1 段）"},
    ]
    assert result["stats"] == {"objects": 4, "calls": 1, "changed": 1, "slides": 1}


def test_multi_line_text_keeps_paragraph_breaks():
    original = "第一段。\n第二段。\n\n第四段。"
    objects = [_text("s0_id1", 0, original)]
    result = _run("polish", FakeLLM(lambda item: item["text"].replace("第", "其第")), objects)
    assert [patch["after"] for patch in result["patches"]] == ["其第一段。\n其第二段。\n\n其第四段。"]
    assert result["patches"][0]["before"] == original


@pytest.mark.parametrize(
    "original,new,ok",
    [
        ("我们在本季度完成了三个关键里程碑,收入增长 20%。", "我们在本季度完成了三个关键里程碑，收入增长 20%。", True),
        ("abcdefghijklmnopqrst", "Xbcdefghijklmnopqrst", True),      # 1/20 = 5%
        ("abcdefghijklmnopqrst", "XbcdefgXYZklmnopqrST", True),       # 6/20 = 30%（边界含）
        ("abcdefghijklmnopqrst", "XBcdefgXYZklmnopqrST", False),      # 7/20 = 35%
        ("这一段文字比较长，用来测试校对模式的改动幅度限制是否生效。", "本文已被彻底重写成另一段意思不同的句子。", False),
        ("你好", "再见", False),                                       # 2 字文本的 30% 取整为 0，只允许零改动
    ],
)
def test_proofread_distance_threshold(original: str, new: str, ok: bool) -> None:
    result = _run("proofread", FakeLLM(lambda item: new), [_text("s0_id1", 0, original)])
    if ok:
        assert result["skipped"] == []
        assert [patch["after"] for patch in result["patches"]] == [new]
    else:
        assert result["patches"] == []
        assert "改动过大（校对只做最小修改：编辑距离超过原文长度的 30%）" in result["skipped"][0]["reason"]


def test_proofread_skips_distance_check_for_very_long_objects():
    original = "甲" * 4500
    rewritten = "乙" * 1800 + "甲" * 2700        # 编辑距离 1800 > 30%，但超过 4000 字不做该项检查
    result = _run("proofread", FakeLLM(lambda item: rewritten), [_text("s0_id1", 0, original)])
    assert [patch["after"] for patch in result["patches"]] == [rewritten]
    # 其他模式不受编辑距离约束
    polish = _run("polish", FakeLLM(lambda item: "完全不同的内容"), [_text("s0_id1", 0, "原文内容")])
    assert polish["patches"] and polish["skipped"] == []


def test_levenshtein_matches_reference_implementation():
    rng = random.Random(7)
    alphabet = "abc字"

    def reference(a: str, b: str) -> int:
        previous = list(range(len(b) + 1))
        for i, char_a in enumerate(a, 1):
            current = [i]
            for j, char_b in enumerate(b, 1):
                current.append(min(previous[j] + 1, current[j - 1] + 1, previous[j - 1] + (char_a != char_b)))
            previous = current
        return previous[-1]

    for _ in range(300):
        a = "".join(rng.choice(alphabet) for _ in range(rng.randint(0, 12)))
        b = "".join(rng.choice(alphabet) for _ in range(rng.randint(0, 12)))
        distance = reference(a, b)
        for limit in range(0, 14):
            assert copyedit._levenshtein_within(a, b, limit) is (distance <= limit), (a, b, limit)
    # 较长的串 + 以「编辑」方式派生（覆盖前后缀裁剪 / 多重集下界 / 提前退出三条捷径）
    for _ in range(60):
        a = "".join(rng.choice(alphabet) for _ in range(rng.randint(20, 160)))
        b = list(a)
        for _ in range(rng.randint(0, 40)):
            position = rng.randrange(len(b) + 1)
            kind = rng.choice(("sub", "ins", "del"))
            if kind == "ins":
                b.insert(position, rng.choice(alphabet))
            elif kind == "del" and b:
                del b[min(position, len(b) - 1)]
            elif b:
                b[min(position, len(b) - 1)] = rng.choice(alphabet)
        b = "".join(b)
        distance = reference(a, b)
        for limit in (0, 1, 3, 7, 15, 31, 63, distance, distance - 1, distance + 1):
            assert copyedit._levenshtein_within(a, b, limit) is (distance <= limit), (a, b, limit)


def test_levenshtein_rejects_very_different_long_texts_quickly():
    original = "甲乙丙丁戊己庚辛" * 500          # 4000 字：检查上限内的最长对象
    rewritten = "子丑寅卯辰巳午未" * 500        # 完全不同：多重集下界直接判负，不进 DP
    started = time.perf_counter()
    assert copyedit._levenshtein_within(original, rewritten, 1200) is False
    assert time.perf_counter() - started < 0.5


# ---------- 模型回复的容错解析 ----------


@pytest.mark.parametrize(
    "raw,original,expected",
    [
        ('[{"id": "s0_id1", "text": "Hello"}]', "你好", "Hello"),
        ('```json\n[{"id": "s0_id1", "text": "Hello"}]\n```', "你好", "Hello"),
        ('```\n[{"id": "s0_id1", "text": "Hello"}]\n```', "你好", "Hello"),
        ('  \n[{"id": "s0_id1", "text": "Hello"}]\n  ', "你好", "Hello"),
        ('好的，结果如下：\n[{"id": "s0_id1", "text": "Hello"}]\n以上。', "你好", "Hello"),
        ('{"items": [{"id": "s0_id1", "text": "Hello"}]}', "你好", "Hello"),
        ('```json\n{"results": [{"id": "s0_id1", "text": "Hello"}]}\n```', "你好", "Hello"),
        ('{"s0_id1": "Hello"}', "你好", "Hello"),
        ('结果 [草稿] 如下：[{"id": "s0_id1", "text": "Hello [ok]"}]', "你好", "Hello [ok]"),
        ('[{"shape_id": "s0_id1", "after": "Hello"}]', "你好", "Hello"),      # 本产品 edit 操作的字段名
        ('[{"id": "s0_id1", "text": "He said \\"hi\\" [ok]"}]', "你好", 'He said "hi" [ok]'),
        ('[{"id": "s0_id1", "text": "第一行\\n第二行"}]', "原文一行\n原文二行", "第一行\n第二行"),
    ],
)
def test_robust_json_parsing(raw: str, original: str, expected: str) -> None:
    result = _run("translate", FakeLLM(raw=raw), [_text("s0_id1", 0, original)])
    assert result["skipped"] == []
    assert [patch["after"] for patch in result["patches"]] == [expected]


@pytest.mark.parametrize(
    "raw,reason",
    [
        ("抱歉，我无法处理这些内容。", "模型返回的不是合法 JSON 数组"),
        ("{}", "模型返回的不是合法 JSON 数组"),
        ('{"items": "not a list"}', "模型返回的不是合法 JSON 数组"),
        ('{"a": 1, "b": 2}', "模型返回的不是合法 JSON 数组"),
        ("", "模型返回的不是合法 JSON 数组"),
        ("[not json]", "模型返回的不是合法 JSON 数组"),
        ("[]", "模型未返回该对象的结果"),
    ],
)
def test_unusable_responses_skip_instead_of_raising(raw: str, reason: str) -> None:
    result = _run("translate", FakeLLM(raw=raw), [_text("s0_id1", 0, "你好"), _text("s0_id2", 0, "再见")])
    assert result["patches"] == []
    assert result["stats"] == {"objects": 2, "calls": 1, "changed": 0, "slides": 1}
    assert result["skipped"] == [
        {"id": "s0_id1", "reason": reason},
        {"id": "s0_id2", "reason": reason},
    ]


def test_unknown_missing_and_duplicate_ids_in_response():
    raw = json.dumps(
        [
            {"id": "s0_id1", "text": "Hello"},
            {"id": "s9_id1", "text": "x"},
            {"text": "没有 id"},
            {"id": " s0_id5 ", "text": "First"},
            {"id": "s0_id5", "text": "Second"},
            {"id": "s2_id7_n0", "text": ""},
            {"id": "s2_id7_n0", "text": "Recovered"},
        ],
        ensure_ascii=False,
    )
    result = _run("translate", FakeLLM(raw=raw))
    assert [(patch["shape_id"], patch["after"]) for patch in result["patches"]] == [
        ("s0_id1", "Hello"), ("s0_id5", "First"), ("s2_id7_n0", "Recovered"),
    ]
    answered = {"s0_id1", "s0_id5", "s2_id7_n0"}
    skipped = [(entry["id"], entry["reason"]) for entry in result["skipped"]]
    assert ("s9_id1", "模型返回了未请求的对象 id") in skipped
    assert ("", "模型返回了未请求的对象 id") in skipped
    missing = sorted(entry["id"] for entry in result["skipped"] if entry["reason"] == "模型未返回该对象的结果")
    assert missing == sorted(set(EDITABLE_IDS) - answered)
    assert len(result["skipped"]) == len(missing) + 2          # 每个未请求 id 只记一次，不重复记
    assert result["stats"] == {"objects": 10, "calls": 1, "changed": 3, "slides": 3}


def test_runaway_unknown_ids_do_not_flood_skipped():
    raw = json.dumps([{"id": f"s9_x{index}", "text": "x"} for index in range(200)])
    result = _run("translate", FakeLLM(raw=raw), [_text("s0_id1", 0, "你好")])
    unknown = [entry for entry in result["skipped"] if entry["reason"] == "模型返回了未请求的对象 id"]
    assert len(unknown) == 20
    assert {"id": "s0_id1", "reason": "模型未返回该对象的结果"} in result["skipped"]


# ---------- 参数校验 ----------


def test_translate_requires_target_lang():
    for value in (None, "", "   "):
        with pytest.raises(ValueError, match=r"^plan_rewrite: translate 模式需要 target_lang"):
            copyedit.plan_rewrite(_deck(), mode="translate", call_llm=FakeLLM(), target_lang=value)
    # 其他模式不要求，也不报错
    assert _run("polish", FakeLLM(_prefix("P ")), target_lang="英文")["patches"]


def test_notes_rejects_shape_ids_and_text_modes_reject_minutes():
    with pytest.raises(ValueError, match=r"^plan_rewrite: notes 模式按页生成讲稿，不接受 shape_ids"):
        copyedit.plan_rewrite(_deck(), mode="notes", call_llm=NotesLLM(), shape_ids=["s0_id1"])
    with pytest.raises(ValueError, match=r"^plan_rewrite: total_minutes 仅用于 notes"):
        copyedit.plan_rewrite(_deck(), mode="polish", call_llm=FakeLLM(), total_minutes=5)
    for value in (0, -3, "10", True, float("nan")):
        with pytest.raises(ValueError, match=r"^plan_rewrite: total_minutes 必须是正数"):
            copyedit.plan_rewrite(_deck(), mode="notes", call_llm=NotesLLM(), total_minutes=value)


@pytest.mark.parametrize(
    "override,fragment",
    [
        ({"mode": "rewrite"}, "未知模式：rewrite"),
        ({"mode": None}, "未知模式：None"),
        ({"mode": ""}, "未知模式："),
        ({"objects": {"objects": []}}, "objects 必须是解析出的对象列表"),
        ({"call_llm": None}, "call_llm 必须是可调用对象"),
        ({"slides": "0"}, "slides 必须是非负整数页码列表"),
        ({"slides": [0, -1]}, "slides 必须是非负整数页码列表"),
        ({"slides": [0.5]}, "slides 必须是非负整数页码列表"),
        ({"slides": [True]}, "slides 必须是非负整数页码列表"),
        ({"slides": []}, "slides 为空列表"),
        ({"shape_ids": "s0_id1"}, "shape_ids 必须是对象 id 字符串列表"),
        ({"shape_ids": [None, "  "]}, "shape_ids 为空列表"),
        ({"is_protected": 1}, "is_protected 必须是可调用对象"),
        ({"max_objects_per_call": 0}, "max_objects_per_call 必须是 ≥ 1 的整数"),
        ({"max_objects_per_call": True}, "max_objects_per_call 必须是 ≥ 1 的整数"),
        ({"max_chars_per_call": 2.5}, "max_chars_per_call 必须是 ≥ 1 的整数"),
    ],
)
def test_invalid_arguments_raise_value_error(override: Dict[str, Any], fragment: str) -> None:
    llm = FakeLLM()
    kwargs: Dict[str, Any] = {"mode": "polish", "call_llm": llm}
    kwargs.update(override)
    if kwargs["mode"] == "translate":
        kwargs["target_lang"] = "英文"
    objects = kwargs.pop("objects", None)
    with pytest.raises(ValueError) as excinfo:
        copyedit.plan_rewrite(_deck() if objects is None else objects, **kwargs)
    assert str(excinfo.value).startswith("plan_rewrite: ") and fragment in str(excinfo.value)
    assert llm.calls == []                                   # 参数不合法时一次模型都不调


def test_mode_argument_is_normalized():
    result = copyedit.plan_rewrite(_deck(), mode=" Proofread ", call_llm=FakeLLM(_prefix("P ")))
    assert result["mode"] == "proofread" and result["label"] == "校对"


# ---------- 模型调用失败 ----------


class Boom(RuntimeError):
    pass


def test_llm_exception_becomes_value_error_with_first_120_chars():
    detail = "AI 返回 500：" + "x" * 300

    def llm(system_prompt: str, user_prompt: str) -> str:
        raise Boom(detail)

    with pytest.raises(ValueError) as excinfo:
        copyedit.plan_rewrite(_deck(), mode="polish", call_llm=llm)
    message = str(excinfo.value)
    assert message == "plan_rewrite: 模型调用失败 — " + detail[:120]
    assert isinstance(excinfo.value.__cause__, Boom)


def test_llm_exception_without_message_uses_class_name():
    def llm(system_prompt: str, user_prompt: str) -> str:
        raise RuntimeError()

    with pytest.raises(ValueError, match=r"^plan_rewrite: 模型调用失败 — RuntimeError$"):
        copyedit.plan_rewrite(_deck(), mode="notes", call_llm=llm)


def test_llm_failure_on_a_later_batch_still_raises():
    counter = {"n": 0}

    def llm(system_prompt: str, user_prompt: str) -> str:
        counter["n"] += 1
        if counter["n"] == 2:
            raise Boom("timeout")
        items = FakeLLM.items_of(user_prompt)
        return json.dumps([{"id": item["id"], "text": "x " + item["text"]} for item in items], ensure_ascii=False)

    objects = [_text(f"s0_id{index}", 0, f"第 {index} 条文案") for index in range(1, 25)]
    with pytest.raises(ValueError, match=r"^plan_rewrite: 模型调用失败 — timeout$"):
        _run("translate", llm, objects)
    assert counter["n"] == 2


def test_llm_returning_none_is_treated_as_empty_response():
    result = copyedit.plan_rewrite(_deck(), mode="polish", call_llm=lambda system, user: None)
    assert result["patches"] == [] and result["stats"]["calls"] == 1
    assert all(entry["reason"] == "模型返回的不是合法 JSON 数组" for entry in result["skipped"])


# ---------- 提示词 ----------


def test_system_prompt_states_hard_rules_with_lang_and_tone():
    llm = FakeLLM()
    _run("translate", llm, target_lang="英文", tone="更正式", deck_title="季度汇报")
    system, user = llm.calls[0]
    for fragment in (
        "JSON 数组", "每一个 id", "换行符数量必须与原文完全相同", "{name}", "URL",
        "不添加原文没有的事实", "翻译成「英文」", "语气 / 风格要求：更正式", "text 填原文",
    ):
        assert fragment in system, fragment
    assert "文稿标题：季度汇报" in user
    assert "待处理文本共 10 条" in user


def test_system_prompt_per_mode_and_tone_handling():
    expectations = {
        "polish": ("不改变事实与要点",),
        "condense": ("40%–60%",),
        "expand": ("不得新增事实", "3 倍"),
        "proofread": ("错别字", "全角/半角", "改动越少越好"),
    }
    for mode, fragments in expectations.items():
        llm = FakeLLM(_prefix("P "))
        _run(mode, llm)
        system = llm.calls[0][0]
        for fragment in fragments:
            assert fragment in system, (mode, fragment)
        assert "6. " not in system and "语气" not in system      # 没给 tone 就没有第 6 条
    llm = FakeLLM(_prefix("P "))
    _run("proofread", llm, tone="偏书面")
    assert "6. 用词与标点倾向（仍只做最小修改）：偏书面。" in llm.calls[0][0]
    llm = FakeLLM(_prefix("P "))
    _run("polish", llm, tone="更正式")
    assert "6. 语气 / 风格要求：更正式。" in llm.calls[0][0]
    assert "文稿标题：" not in llm.calls[0][1]


def test_description_echoes_label_tone_and_original_head():
    llm = FakeLLM(_prefix("EN "))
    result = _run("translate", llm, tone="更正式")
    by_id = {patch["shape_id"]: patch["description"] for patch in result["patches"]}
    assert by_id["s0_id1"] == "翻译：译为英文（更正式） · 项目进展汇报"
    assert by_id["s0_id2"] == "翻译：译为英文（更正式） · " + "本季度完成了三个关键里程碑。 / 收入增长 20%，详见 https://ex" + "…"
    for mode, detail in (
        ("polish", "润色语句"), ("condense", "压缩至四到六成"),
        ("expand", "补充承接说明"), ("proofread", "修正错别字与标点"),
    ):
        # 校对模式用 1 字符改动（2 字前缀会超过 6 字标题的 30% 上限）
        transform = (lambda item: item["text"] + "!") if mode == "proofread" else _prefix("P ")
        result = _run(mode, FakeLLM(transform))
        assert result["patches"][0]["description"] == f"{copyedit.MODE_LABELS[mode]}：{detail} · 项目进展汇报"


# ---------- 讲稿模式 ----------


def test_slide_digest_truncates_each_object_and_caps_total():
    objects = [_text(f"s0_id{index}", 0, "段" * 1000) for index in range(1, 6)]
    digest = copyedit.slide_digest(objects)
    assert digest.split("\n") == ["- " + "段" * 299 + "…"] * 5
    assert len(digest) <= 4000

    many = [_text(f"s0_id{index}", 0, f"{index:02d}" + "字" * 298) for index in range(1, 21)]
    digest = copyedit.slide_digest(many)
    assert len(digest) <= 4000
    assert len(digest.split("\n")) == 14              # 13 条完整 + 第 14 条按剩余预算截断，其余放弃
    assert digest.endswith("…")
    assert copyedit.slide_digest([_other("s0_id1", "picture", 0), _other("s0_id2", "chart", 0)]) == ""


def test_slide_digest_flattens_paragraphs_and_skips_smartart_node_duplicates():
    objects = [
        _text("s0_id1", 0, "第一段\n第二段"),
        _cell("s0_id2_c0_0", "s0_id2", 0, 0, 0, "单元格"),
        _other("s0_id3", "smartart", 0, text="计划\n执行"),
        _node("s0_id3_n0", 0, "计划"),
        _node("s0_id3_n1", 0, "执行"),
        _other("s0_id4", "picture", 0, alt_text="图"),
    ]
    assert copyedit.slide_digest(objects) == "- 第一段 / 第二段\n- 单元格\n- 计划 / 执行"


def test_notes_mode_builds_one_prompt_per_slide_and_edit_notes_patches():
    llm = NotesLLM()
    result = _run("notes", llm, deck_title="季度汇报")
    assert result["mode"] == "notes" and result["label"] == "讲稿" and result["skipped"] == []
    assert result["stats"] == {"objects": 8, "calls": 3, "changed": 3, "slides": 3}
    for index, (system, user) in enumerate(llm.calls):
        assert f"第 {index + 1} 页（slide_index={index}）内容摘要：" in user
        assert "文稿标题：季度汇报" in user
        assert '{"notes": "讲稿正文"}' in system
        assert "不添加摘要没有的事实" in system and "没有时间预算" in system
    assert "页面元素：图片×1" in llm.calls[0][1]
    assert "页面元素：表格 2×2" in llm.calls[1][1]
    assert "页面元素：图表×1" in llm.calls[2][1]
    assert llm.calls[2][1].count("计划") == 1          # SmartArt 节点已在聚合文本里，不重复
    assert "- 本季度完成了三个关键里程碑。 / 收入增长 20%" in llm.calls[0][1]
    for index, patch in enumerate(result["patches"]):
        assert set(patch) == {"action", "slide_index", "text", "description"}
        assert patch["action"] == "edit_notes"
        assert patch["slide_index"] == index
        assert patch["text"] == NOTES_REPLY
        assert patch["description"] == f"讲稿：第 {index + 1} 页"


def _minutes_of(patch: Dict[str, Any]) -> float:
    match = re.search(r"约 ([\d.]+) 分钟", patch["description"])
    assert match, patch["description"]
    return float(match.group(1))


def test_notes_minutes_spread_proportionally_to_text_volume():
    objects = [_text("s0_id1", 0, "甲" * 300), _text("s1_id1", 1, "乙" * 100)]
    llm = NotesLLM()
    result = _run("notes", llm, objects, total_minutes=10)
    assert "时间预算约 7.5 分钟：口播稿约 1650 字" in llm.calls[0][0]
    assert "时间预算约 2.5 分钟：口播稿约 550 字" in llm.calls[1][0]
    assert [_minutes_of(patch) for patch in result["patches"]] == [7.5, 2.5]
    assert [patch["description"] for patch in result["patches"]] == [
        "讲稿：第 1 页，约 7.5 分钟", "讲稿：第 2 页，约 2.5 分钟",
    ]

    uneven = [
        _text("s0_id1", 0, "短"), _text("s1_id1", 1, "短"), _text("s2_id1", 2, "短短短短"),
        _other("s3_id1", "picture", 3),
    ]
    llm = NotesLLM()
    result = _run("notes", llm, uneven, total_minutes=5)
    assert len(llm.calls) == 3                        # 只有图片的第 4 页不发请求
    assert abs(sum(_minutes_of(patch) for patch in result["patches"]) - 5.0) < 1e-6
    assert _minutes_of(result["patches"][2]) > _minutes_of(result["patches"][0]) == _minutes_of(result["patches"][1])
    assert result["skipped"] == [{"id": "slide:3", "reason": "该页没有可读文本，未生成讲稿"}]
    assert result["stats"] == {"objects": 3, "calls": 3, "changed": 3, "slides": 4}


def test_notes_length_hint_switches_to_words_for_latin_content():
    objects = [_text("s0_id1", 0, "Quarterly revenue grew across all regions this year.")]
    llm = NotesLLM()
    _run("notes", llm, objects, total_minutes=2)
    assert "时间预算约 2.0 分钟：口播稿约 260 个单词" in llm.calls[0][0]
    llm = NotesLLM()
    _run("notes", llm, objects + [_text("s1_id1", 1, "乙" * 1900)], total_minutes=1)
    assert "时间预算约 不足 0.1 分钟" in llm.calls[0][0]
    assert "时间预算约 1.0 分钟" in llm.calls[1][0]


def test_notes_slides_filter_and_invalid_notes_response():
    def reply(system: str, user: str) -> str:
        return '{"notes": ""}' if "slide_index=1" in user else json.dumps({"notes": "纯讲稿"}, ensure_ascii=False)

    llm = NotesLLM(reply=reply)
    result = _run("notes", llm, slides=[1, 5])
    assert len(llm.calls) == 1 and "slide_index=1" in llm.calls[0][1]
    assert result["patches"] == []
    assert result["skipped"] == [                          # 按目标页顺序：先第 1 页（模型没给），再第 5 页（没文本）
        {"id": "slide:1", "reason": "模型未返回有效讲稿（需要 JSON 对象，notes 键为讲稿正文）"},
        {"id": "slide:5", "reason": "该页没有可读文本，未生成讲稿"},
    ]
    assert result["stats"] == {"objects": 4, "calls": 1, "changed": 0, "slides": 2}


@pytest.mark.parametrize(
    "raw,expected",
    [
        ('{"notes": "第一段。\\n第二段。"}', "第一段。\n第二段。"),
        ('```json\n{"notes": " fenced "}\n```', "fenced"),
        ('前言 {"notes": "正文"} 后记', "正文"),
        ('{"text": "别名键"}', "别名键"),
        ('"JSON 字符串字面量"', "JSON 字符串字面量"),
        ("大家好，这一页讲进展。", "大家好，这一页讲进展。"),          # 纯文本也认
        ("```\n大家好。\n```", "大家好。"),
    ],
)
def test_notes_response_parsing_variants(raw: str, expected: str) -> None:
    llm = NotesLLM(reply=lambda system, user: raw)
    result = _run("notes", llm, slides=[0])
    assert result["skipped"] == []
    assert [patch["text"] for patch in result["patches"]] == [expected]


def test_notes_are_capped_at_2000_chars_on_a_paragraph_boundary():
    paragraphs = [f"第{index}段" + "讲" * 497 for index in range(1, 6)]
    llm = NotesLLM(reply=lambda system, user: json.dumps({"notes": "\n".join(paragraphs)}, ensure_ascii=False))
    result = _run("notes", llm, slides=[0])
    notes = result["patches"][0]["text"]
    assert len(notes) <= 2000
    assert notes == "\n".join(paragraphs[:3])


# ---------- 真实校验器：agent._OperationStore ----------


def _real_store(objects: List[Dict[str, Any]], tables: List[Dict[str, Any]], total_slides: int, instruction: str):
    # 与 tests/test_agent_ops_v03.py 的 _store_from 同样的构造
    from services import agent

    view = agent._DeckView(
        objects=objects,
        elements=[],
        tables=tables,
        total_slides=total_slides,
        scope_slides=list(range(total_slides)),
        slide_size=SLIDE_SIZE,
    )
    return agent._OperationStore(view, instruction, max(24, len(objects) * 2))


def _push_through_store(store, patches: List[Dict[str, Any]]) -> Tuple[int, List[Dict[str, Any]]]:
    """add_batch 单次最多收 MAX_OPS_PER_CALL 条，照 agent 循环的做法分批推入。"""
    from services import agent

    accepted, reasons = 0, []
    for start in range(0, len(patches), agent.MAX_OPS_PER_CALL):
        result = store.add_batch(patches[start: start + agent.MAX_OPS_PER_CALL])
        assert "error" not in result, result
        accepted += result["accepted"]
        reasons.extend(result["reasons"])
    return accepted, reasons


PROOFREAD_TOO_BIG = "改动过大（校对只做最小修改：编辑距离超过原文长度的 30%）"


@pytest.mark.parametrize(
    "mode,transform,changed,skip_reason",
    [
        ("translate", _prefix("EN "), 10, None),
        ("polish", _prefix("润色后："), 10, None),
        ("condense", _prefix("精简："), 10, None),
        ("expand", _prefix("补充说明："), 10, None),
        # 2 字文本的 30% 取整为 0 → 校对模式不允许改动（5 条跳过）；其余 5 条各改 1 个字符
        ("proofread", lambda item: item["text"] + "!", 5, PROOFREAD_TOO_BIG),
    ],
)
def test_text_patches_accepted_by_real_operation_store(
    mode: str, transform: Callable[[Dict[str, str]], str], changed: int, skip_reason: Optional[str]
) -> None:
    result = _run(mode, FakeLLM(transform))
    assert result["stats"]["changed"] == changed == len(result["patches"])
    assert [entry["reason"] for entry in result["skipped"]] == ([skip_reason] * (10 - changed) if skip_reason else [])
    store = _real_store(_deck(), TABLES, 3, "整份改稿")
    accepted, reasons = _push_through_store(store, result["patches"])
    assert reasons == []
    assert accepted == len(result["patches"]) == len(store.ops) == changed
    for patch, op in zip(result["patches"], store.ops):
        assert op["action"] == "edit"
        assert op["shape_id"] == patch["shape_id"] and op["slide_index"] == patch["slide_index"]
        assert op["before"] == patch["before"] and op["after"] == patch["after"]
        assert op["description"] == patch["description"]
    kinds = {op["shape_id"]: op["kind"] for op in store.ops}
    assert kinds["s0_id5"] == "text" and kinds["s1_id6_c1_1"] == "table_cell"
    if mode != "proofread":                                 # 校对模式下 2 字的 SmartArt 节点不可改动
        assert kinds["s2_id7_n0"] == "smartart_node"


def test_every_edit_patch_the_module_can_emit_survives_the_store():
    """各种边界产出（多段 / 链接 / 占位符 / 超长对象 / 分组内 / 单元格 / SmartArt 节点）逐条过真实 store。"""
    objects = [
        _text("s0_id1", 0, "第一段\n第二段\n\n第四段"),
        _text("s0_id2", 0, "详见 https://example.com/a 或 a.b@example.com"),
        _text("s0_id3", 0, "尊敬的{客户名}："),
        _text("s0_id4", 0, "长" * 7000),
        _text("s0_id5", 0, "分组内文字", grouped=True, parent_shape_id="s0_id9", group_path=["s0_id9"]),
        _cell("s1_id6_c1_1", "s1_id6", 1, 1, 1, "200 万"),
        _node("s2_id7_n0", 2, "计划"),
    ]
    result = _run("translate", FakeLLM(_prefix("EN ")), objects)
    assert result["skipped"] == [] and len(result["patches"]) == len(objects)
    store = _real_store(objects, TABLES, 3, "整份翻译")
    accepted, reasons = _push_through_store(store, result["patches"])
    assert reasons == [] and accepted == len(objects)


def test_many_patches_survive_store_limit_and_batch_cap():
    from services import agent

    objects = [_text(f"s0_id{index}", 0, f"第 {index} 条文案") for index in range(1, 31)]
    result = _run("translate", FakeLLM(_prefix("EN ")), objects)
    store = _real_store(objects, [], 1, "整份翻译")
    accepted, reasons = _push_through_store(store, result["patches"])
    assert accepted == 30 and reasons == [] and store.dropped == 0
    # 不分批硬塞：store 只收前 MAX_OPS_PER_CALL 条——接线层必须分批
    naive = _real_store(objects, [], 1, "整份翻译").add_batch(result["patches"])
    assert naive["accepted"] == agent.MAX_OPS_PER_CALL and naive["dropped"] == 30 - agent.MAX_OPS_PER_CALL


def test_notes_patches_accepted_by_real_operation_store():
    result = _run("notes", NotesLLM(), total_minutes=12)
    store = _real_store(_deck(), TABLES, 3, "整份讲稿")
    accepted, reasons = _push_through_store(store, result["patches"])
    assert reasons == [] and accepted == 3
    for patch, op in zip(result["patches"], store.ops):
        assert op["action"] == "edit_notes"
        assert op["slide_index"] == patch["slide_index"]
        assert op["text"] == patch["text"]
        assert op["description"] == patch["description"]


def test_store_rejections_outside_module_control_are_documented_by_behaviour():
    """store 自己的页脚 / 纯数字保护与本模块无关：同一份 patch，指令里没提「页脚」就被拒。"""
    footer = _text("s0_id9", 0, "第 1 页", bbox_emu=_box(5000000, 6300000, 2000000, 300000), font_size_pt=10.0)
    objects = _deck() + [footer]
    result = _run("translate", FakeLLM(_prefix("EN ")), objects)
    assert "s0_id9" in [patch["shape_id"] for patch in result["patches"]]      # 模块不知道它是页脚
    store = _real_store(objects, TABLES, 3, "整份翻译")
    accepted, reasons = _push_through_store(store, result["patches"])
    assert accepted == len(result["patches"]) - 1
    assert any("页码/页脚/logo" in reason["reason"] for reason in reasons)
    authorized = _real_store(objects, TABLES, 3, "整份翻译，页脚也要翻")
    accepted, reasons = _push_through_store(authorized, result["patches"])
    assert accepted == len(result["patches"]) and reasons == []


# ---------- 真文件闭环：parse → plan → store → edits ----------


def _sample_pptx(path) -> None:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    blank = prs.slide_layouts[6]
    s0 = prs.slides.add_slide(blank)
    title = s0.shapes.add_textbox(Emu(1000000), Emu(500000), Emu(6000000), Emu(1000000))
    title.text_frame.text = "项目进展汇报"
    title.text_frame.paragraphs[0].runs[0].font.size = Pt(32)
    body = s0.shapes.add_textbox(Emu(1000000), Emu(2000000), Emu(8000000), Emu(2000000))
    body.text_frame.text = "第一点：收入增长 20%\n第二点：联系 a.b@example.com"
    group = s0.shapes.add_group_shape()
    inner = group.shapes.add_textbox(Emu(3000000), Emu(4000000), Emu(3000000), Emu(500000))
    inner.text_frame.text = "第一章 总体情况"
    s1 = prs.slides.add_slide(blank)
    table = s1.shapes.add_table(2, 2, Emu(1000000), Emu(1000000), Emu(8000000), Emu(2000000)).table
    cells = {(0, 0): "项目", (0, 1): "金额", (1, 0): "基础设施建设", (1, 1): "200 万"}
    for (row, col), value in cells.items():
        table.cell(row, col).text = value
    prs.save(str(path))


def test_round_trip_real_deck_through_store_and_edits(tmp_path):
    from services import edits, parse

    source = tmp_path / "deck.pptx"
    _sample_pptx(source)
    objects, payload = parse.parse_pptx(str(source))

    plan = _run("translate", FakeLLM(_prefix("EN·")), objects)
    assert plan["skipped"] == [] and plan["stats"]["changed"] == 7
    original_text = {obj["shape_id"]: obj["text"] for obj in objects}
    assert all(patch["before"] == original_text[patch["shape_id"]] for patch in plan["patches"])
    grouped_ids = [obj["shape_id"] for obj in objects if obj.get("grouped")]
    assert len(grouped_ids) == 1 and grouped_ids[0] in [patch["shape_id"] for patch in plan["patches"]]
    store = _real_store(objects, payload["tables"], payload["slide_count"], "整份翻译")
    accepted, reasons = _push_through_store(store, plan["patches"])
    assert accepted == 7 and reasons == []

    # 与 UI（applyAcceptedPatches）和 auto_apply（main._finalize_chat）一致：整份 op 原样交给 edits 层
    translated = tmp_path / "translated.pptx"
    touched = edits.apply_patches_to_file(source, translated, store.ops)
    assert touched == {0, 1}
    texts = {obj["shape_id"]: obj["text"] for obj in parse.parse_pptx(str(translated))[0]}
    for patch in plan["patches"]:
        assert texts[patch["shape_id"]] == patch["after"] == "EN·" + patch["before"]
    body = next(
        shape for shape in Presentation(str(translated)).slides[0].shapes
        if shape.has_text_frame and shape.text.startswith("EN·第一点")
    )
    assert len(body.text_frame.paragraphs) == 2                      # 段落数不变
    assert body.text == "EN·第一点：收入增长 20%\n第二点：联系 a.b@example.com"

    notes_plan = _run("notes", NotesLLM(), objects, total_minutes=6)
    assert notes_plan["skipped"] == [] and len(notes_plan["patches"]) == 2
    notes_store = _real_store(objects, payload["tables"], payload["slide_count"], "整份讲稿")
    accepted, reasons = _push_through_store(notes_store, notes_plan["patches"])
    assert accepted == 2 and reasons == []
    final = tmp_path / "final.pptx"
    assert edits.apply_patches_to_file(translated, final, notes_store.ops) == {0, 1}
    final_payload = parse.parse_pptx(str(final))[1]
    assert {item["slide_index"]: item["text"] for item in final_payload["notes"]} == {
        patch["slide_index"]: patch["text"] for patch in notes_plan["patches"]
    }

    # 直接走 POST /apply 的最小 patch（只带模块产出的六个字段）同样能落盘
    bare = tmp_path / "bare.pptx"
    edits.apply_patches_to_file(source, bare, plan["patches"])
    assert {obj["shape_id"]: obj["text"] for obj in parse.parse_pptx(str(bare))[0]} == texts
