"""v0.7 整稿一致性检查：11 类文本一致性检测、评分、自动修复 patch。

覆盖每类检查的正/反例（干净文本不误报）、建议写法的选择规则、评分与排序、
patches_for_issue / apply_fixes 的 patch 形状与合成规则，并把产出的 patch 送进
agent._OperationStore 的真实校验器（以及一次真实 pptx 的 parse → check →
apply → 重新 parse 回环）证明符合 edit 操作契约。
"""
from __future__ import annotations

import json

import pytest
from pptx import Presentation
from pptx.util import Emu

from services import agent, consistency, edits, parse

ISSUE_KEYS = {"kind", "severity", "title", "variants", "suggested", "suggestion", "objects", "samples"}
PATCH_KEYS = {"action", "shape_id", "slide_index", "before", "after", "description"}


def _obj(shape_id, text, slide_index=0, kind="text"):
    return {
        "slide_index": slide_index,
        "shape_id": shape_id,
        "shape_name": "文本框",
        "kind": kind,
        "text": text,
        "bbox_emu": {"x": 1000000, "y": 2000000, "w": 4000000, "h": 600000},
        "slide_size_emu": {"width": 12192000, "height": 6858000},
        "grouped": False,
        "parent_shape_id": None,
        "group_path": [],
        "deletable": True,
        "movable": True,
        "resizable": True,
    }


def _deck(*texts, slide_index=0):
    """按 parse.py 的 objects 结构手建文本对象；id 从 s{slide}_id2 起顺延。"""
    return [_obj(f"s{slide_index}_id{index + 2}", text, slide_index) for index, text in enumerate(texts)]


def _issue(report, kind):
    return next((issue for issue in report["issues"] if issue["kind"] == kind), None)


def _kinds(report):
    return [issue["kind"] for issue in report["issues"]]


def _labels(variants):
    return [variant["text"] for variant in variants]


def _counts(variants):
    return [variant["count"] for variant in variants]


# ---------- 基础行为 ----------

class TestBasics:
    def test_empty_deck_is_clean(self):
        assert consistency.check_consistency([]) == {
            "issues": [],
            "stats": {"objects": 0, "text_objects": 0, "issues": 0, "skipped_long": 0},
            "score": 100,
        }

    def test_only_editable_text_objects_are_examined(self):
        objects = _deck("PPT 模板", "PPT 教程", "PPT 大纲")
        objects += [
            _obj("s0_id9", "", kind="picture"),
            _obj("s0_id10", "", kind="chart"),
            _obj("s0_id11", "ppt\nppt\nppt", kind="smartart"),      # 聚合对象：各节点拼接，不重复计
            _obj("s0_id11_n0", "PPT", kind="smartart_node"),
            _obj("s0_id11_n1", "PPT", kind="smartart_node"),
            _obj("s0_id5_c0_0", "PPT", slide_index=1, kind="table_cell"),
        ]
        report = consistency.check_consistency(objects)
        assert report["stats"] == {"objects": 9, "text_objects": 6, "issues": 0, "skipped_long": 0}
        assert report["score"] == 100

    def test_issue_shape_and_determinism(self):
        objects = _deck("中文,半角逗号", "中文，全角逗号")
        report = consistency.check_consistency(objects)
        (issue,) = report["issues"]
        assert set(issue) == ISSUE_KEYS
        assert issue["severity"] == "warn" and issue["kind"] == "punctuation_width"
        assert all(set(variant) == {"text", "count", "objects"} for variant in issue["variants"])
        assert all(set(sample) == {"id", "text"} and len(sample["text"]) <= 60 for sample in issue["samples"])
        assert json.loads(json.dumps(report, ensure_ascii=False)) == report
        assert consistency.check_consistency(objects) == report

    def test_long_text_is_skipped_and_counted(self):
        objects = _deck("正常文本", "中文,逗号" * 1001)
        report = consistency.check_consistency(objects)
        assert report["issues"] == [] and report["score"] == 100
        assert report["stats"] == {"objects": 2, "text_objects": 1, "issues": 0, "skipped_long": 1}

    def test_deck_wide_text_budget(self, monkeypatch):
        monkeypatch.setattr(consistency, "MAX_TOTAL_CHARS", 12)
        objects = _deck("中文，逗号", "中文，句号。", "中文，分号；")
        report = consistency.check_consistency(objects)
        assert report["stats"] == {"objects": 3, "text_objects": 2, "issues": 0, "skipped_long": 1}

    def test_long_whitespace_runs_do_not_trigger_backtracking(self):
        # 一长串后面不是标点的空白：曾让 [ \t]+(?=标点) 和 [ \t]+$ 在串内逐位重试（平方级）
        objects = _deck("中" + " " * 4998 + "中", "中\t" * 2500, "中" + "\u3000" * 4998 + "中")
        report = consistency.check_consistency(objects)
        assert _kinds(report) == ["edge_whitespace"]
        (patch, _) = consistency.apply_fixes(objects, report["issues"])["patches"]
        assert patch["after"] == "中 中"

    def test_protected_objects_are_skipped(self):
        objects = _deck("中文,半角逗号", "中文，全角逗号")
        report = consistency.check_consistency(
            objects, is_protected=lambda obj: obj["shape_id"] == "s0_id2"
        )
        assert report["issues"] == [] and report["score"] == 100
        assert report["stats"]["text_objects"] == 1

    def test_invalid_inputs_raise_value_error(self):
        with pytest.raises(ValueError, match="objects 必须是列表"):
            consistency.check_consistency("not a list")
        with pytest.raises(ValueError, match="第 1 项不是对象"):
            consistency.check_consistency([_obj("s0_id2", "文本"), "junk"])
        with pytest.raises(ValueError, match="is_protected"):
            consistency.check_consistency([], is_protected="yes")
        for bad in (0, -1, "2", 2.0, True):
            with pytest.raises(ValueError, match="min_count"):
                consistency.check_consistency([], min_count=bad)
        with pytest.raises(ValueError, match="issue 必须是对象"):
            consistency.patches_for_issue([], None)
        with pytest.raises(ValueError, match="未知的检查类型"):
            consistency.patches_for_issue([], {"kind": "text_overflow", "objects": [], "variants": []})
        with pytest.raises(ValueError, match="issues 必须是列表"):
            consistency.apply_fixes([], "nope")
        with pytest.raises(ValueError, match="第 0 项不是对象"):
            consistency.apply_fixes([], ["nope"])


# ---------- 1. 术语大小写 ----------

class TestTermCase:
    def test_mixed_case_reported_with_majority_suggested(self):
        objects = _deck("PPT 模板", "ppt 教程", "用 ppt 做")
        issue = _issue(consistency.check_consistency(objects), "term_case")
        assert issue["severity"] == "warn" and "ppt" in issue["title"]
        assert issue["suggested"] == "ppt"
        assert _labels(issue["variants"]) == ["ppt", "PPT"]
        assert _counts(issue["variants"]) == [2, 1]
        assert issue["objects"] == ["s0_id2"]            # 只有少数写法所在对象要改
        assert issue["variants"][1]["objects"] == ["s0_id2"]

    def test_consistent_casing_is_clean(self):
        report = consistency.check_consistency(_deck("PPT 模板", "PPT 教程", "PPT 大纲"))
        assert _issue(report, "term_case") is None and report["score"] == 100

    def test_needs_two_forms_and_three_occurrences(self):
        assert _issue(consistency.check_consistency(_deck("PPT", "ppt")), "term_case") is None
        assert _issue(consistency.check_consistency(_deck("PPT", "PPT")), "term_case") is None

    def test_tie_break_uppercase_then_first_seen(self):
        upper = _issue(consistency.check_consistency(_deck("KPI 考核", "kpi 指标", "KPI 看板", "kpi 表")), "term_case")
        assert upper["suggested"] == "KPI"
        first = _issue(consistency.check_consistency(_deck("aBc 方案", "Abc 方案", "aBc 方案", "Abc 方案")), "term_case")
        assert first["suggested"] == "aBc"

    def test_full_width_tokens_fold_into_same_group(self):
        objects = _deck("ＡＰＩ 赋能", "API 简介", "API 教程", "API 大纲")
        report = consistency.check_consistency(objects)
        issue = _issue(report, "term_case")
        assert issue["suggested"] == "API" and _labels(issue["variants"]) == ["API", "ＡＰＩ"]
        (patch,) = consistency.patches_for_issue(objects, issue)
        assert patch["after"] == "API 赋能"

    def test_sentence_initial_capital_is_not_an_inconsistency(self):
        clean = _deck("Strategy is key", "our strategy works", "the strategy team", "a strategy for growth")
        assert _issue(consistency.check_consistency(clean), "term_case") is None
        mid_line = _deck("Our Strategy works", "our strategy works", "the strategy team", "Strategy first\nthen strategy")
        issue = _issue(consistency.check_consistency(mid_line), "term_case")
        assert issue["suggested"] == "strategy" and issue["objects"] == ["s0_id2"]
        (patch,) = consistency.patches_for_issue(mid_line, issue)
        assert patch["after"] == "Our strategy works"     # 行首的 Strategy 不动

    def test_quoted_or_colon_led_title_is_not_an_inconsistency(self):
        quoted = _deck('"Strategy is key"', "our strategy works", "the strategy team", "a strategy for growth")
        assert _issue(consistency.check_consistency(quoted), "term_case") is None
        colon_led = _deck("标题：Strategy 计划", "strategy 执行", "strategy 复盘", "strategy 更新")
        assert _issue(consistency.check_consistency(colon_led), "term_case") is None
        listed = _deck("1. Strategy", "• Strategy", "strategy", "strategy", "strategy")
        assert _issue(consistency.check_consistency(listed), "term_case") is None

    def test_camel_case_group_counts_sentence_initial(self):
        issue = _issue(consistency.check_consistency(_deck("Iphone launch", "iPhone 15", "iPhone 16", "iphone case")), "term_case")
        assert issue["suggested"] == "iPhone"
        assert sorted(issue["objects"]) == ["s0_id2", "s0_id5"]

    def test_single_character_tokens_ignored(self):
        assert _issue(consistency.check_consistency(_deck("A 方案", "a 方案", "A 方案", "a 方案")), "term_case") is None

    def test_token_shape(self):
        # 去首尾连字符、长度 ≥ 2、至少含一个字母/数字；C++ 的加号属于术语本身
        assert consistency._tokens("++ __ a-b C++ --x ＡＰＩ") == [("a-b", 6), ("C++", 10), ("ＡＰＩ", 18)]

    def test_patch_shape_and_token_boundaries(self):
        objects = _deck("调用 api 接口", "API 文档", "API 规范", "api-gateway 配置")
        report = consistency.check_consistency(objects)
        issue = _issue(report, "term_case")
        assert issue["suggested"] == "API" and issue["objects"] == ["s0_id2"]
        (patch,) = consistency.patches_for_issue(objects, issue)
        assert set(patch) == PATCH_KEYS
        assert patch["action"] == "edit" and patch["shape_id"] == "s0_id2" and patch["slide_index"] == 0
        assert patch["before"] == "调用 api 接口" and patch["after"] == "调用 API 接口"
        assert patch["description"].startswith("一致性：术语大小写")


# ---------- 2. 标点全半角 ----------

class TestPunctuationWidth:
    def test_mixed_width_reported_with_majority(self):
        objects = _deck("中文,半角", "中文，全角", "再一句，也是全角")
        issue = _issue(consistency.check_consistency(objects), "punctuation_width")
        assert issue["severity"] == "warn" and "逗号" in issue["title"]
        assert issue["suggested"] == "，"
        assert issue["variants"] == [
            {"text": "，", "count": 2, "objects": ["s0_id3", "s0_id4"]},
            {"text": ",", "count": 1, "objects": ["s0_id2"]},
        ]
        assert issue["objects"] == ["s0_id2"]

    def test_half_width_can_be_the_majority(self):
        objects = _deck("中文,半角", "再来,一次", "中文，全角")
        assert _issue(consistency.check_consistency(objects), "punctuation_width")["suggested"] == ","

    def test_tie_goes_to_full_width(self):
        objects = _deck("中文,半角", "中文，全角")
        assert _issue(consistency.check_consistency(objects), "punctuation_width")["suggested"] == "，"

    def test_english_and_number_punctuation_is_clean(self):
        report = consistency.check_consistency(_deck(
            "Hello, world: yes (no)! really? ok; fine", "营收 1,000 元 时间 10:30", "https://x.y/a,b",
            "中文，全角", "中文，也全角",
        ))
        assert _issue(report, "punctuation_width") is None and report["score"] == 100

    def test_one_issue_per_punctuation_pair(self):
        objects = _deck("中文,半角", "中文，全角", "备注:半角", "备注：全角")
        titles = [i["title"] for i in consistency.check_consistency(objects)["issues"]]
        assert titles == ["逗号全半角不一致", "冒号全半角不一致"]

    def test_patch_only_touches_cjk_context(self):
        objects = _deck("营收1,000元,利润", "中文，全角")
        (patch,) = consistency.patches_for_issue(objects, _issue(consistency.check_consistency(objects), "punctuation_width"))
        assert patch["before"] == "营收1,000元,利润" and patch["after"] == "营收1,000元，利润"


# ---------- 3. 数字格式 ----------

class TestNumberFormat:
    def test_thousands_separator_family(self):
        objects = _deck("营收 1,000 元", "预计 2000 万")
        issue = _issue(consistency.check_consistency(objects), "number_format")
        assert issue["severity"] == "info" and "千分位" in issue["title"]
        assert _labels(issue["variants"]) == ["1,000", "1000"] and issue["suggested"] == "1,000"
        assert issue["objects"] == ["s0_id3"]
        assert "不自动修改" in issue["suggestion"]
        assert consistency.patches_for_issue(objects, issue) == []

    def test_years_versions_and_ranges_are_clean(self):
        report = consistency.check_consistency(_deck("2024年营收 1,000 元", "2019-2024 回顾", "版本 1.2.3", "成本 2,500 元"))
        assert _issue(report, "number_format") is None and report["score"] == 100

    def test_wan_suffix_family(self):
        issue = _issue(consistency.check_consistency(_deck("用户 5 万", "预算 10w")), "number_format")
        assert _labels(issue["variants"]) == ["万", "w"] and issue["suggested"] in ("万", "w")

    def test_percent_family(self):
        issue = _issue(consistency.check_consistency(_deck("增长 50 %", "下降50%")), "number_format")
        assert set(_labels(issue["variants"])) == {"50%", "50 %"}

    def test_currency_family_reports_all_three_styles(self):
        issue = _issue(consistency.check_consistency(_deck("¥100", "￥100", "RMB 100")), "number_format")
        assert _labels(issue["variants"]) == ["¥", "￥", "RMB"]

    def test_single_style_is_clean(self):
        assert _issue(consistency.check_consistency(_deck("营收 1,000 元", "成本 2,500 元", "增长 50%", "¥1 元")), "number_format") is None


# ---------- 4. 日期格式 ----------

class TestDateFormat:
    def test_two_or_more_families_reported_majority_first(self):
        objects = _deck("2024-05-01 发布", "2024/5/1 发布", "2024.5.1 发布", "2024年5月1日 发布", "5月1日 发布", "12/25 发布")
        issue = _issue(consistency.check_consistency(objects), "date_format")
        assert issue["severity"] == "info"
        assert _labels(issue["variants"]) == ["YYYY-MM-DD", "YYYY/MM/DD", "YYYY.MM.DD", "YYYY年M月D日", "M月D日", "MM/DD"]
        assert issue["suggested"] == "YYYY-MM-DD"
        assert "不自动修改" in issue["suggestion"]
        assert consistency.patches_for_issue(objects, issue) == []

    def test_majority_family_suggested(self):
        objects = _deck("2024-05-01", "2024-06-01", "2024/07/01")
        assert _issue(consistency.check_consistency(objects), "date_format")["suggested"] == "YYYY-MM-DD"

    def test_single_family_fractions_and_versions_are_clean(self):
        report = consistency.check_consistency(_deck("2024-05-01 发布", "2025-01-01 发布", "比例 1/2", "增长 3/4", "v1.2.3"))
        assert _issue(report, "date_format") is None and report["score"] == 100


# ---------- 5. 中英文间距 ----------

class TestSpacingCjkLatin:
    def test_both_styles_reported_with_majority(self):
        objects = _deck("中文 AI 技术", "使用 React 开发", "前端 Vue 实战", "中文AI技术", "英文English中文")
        issue = _issue(consistency.check_consistency(objects), "spacing_cjk_latin")
        assert issue["severity"] == "info"
        assert issue["variants"][0] == {"text": "加空格", "count": 6, "objects": ["s0_id2", "s0_id3", "s0_id4"]}
        assert issue["suggested"] == "加空格" and issue["objects"] == ["s0_id5", "s0_id6"]
        assert "不自动修改" in issue["suggestion"]
        assert consistency.patches_for_issue(objects, issue) == []

    def test_tie_goes_to_unspaced(self):
        objects = _deck("中文 AI 技术", "中文AI技术", "英文English中文")
        assert _issue(consistency.check_consistency(objects), "spacing_cjk_latin")["suggested"] == "不加空格"

    def test_single_style_is_clean(self):
        for objects in (_deck("中文 AI 技术", "使用 React 开发"), _deck("中文AI技术", "英文English中文")):
            report = consistency.check_consistency(objects)
            assert _issue(report, "spacing_cjk_latin") is None and report["score"] == 100

    def test_min_count_applies_to_both_styles(self):
        objects = _deck("中文 AI 技术", "中文AI技术", "英文English中文")
        assert _issue(consistency.check_consistency(objects), "spacing_cjk_latin") is not None
        assert _issue(consistency.check_consistency(objects, min_count=3), "spacing_cjk_latin") is None


# ---------- 6. 重复标点 ----------

class TestDuplicatePunct:
    def test_each_doubled_punctuation_is_its_own_issue(self):
        objects = _deck("完了。。", "真的？？")
        report = consistency.check_consistency(objects)
        assert [i["title"] for i in report["issues"]] == ["重复标点「。。」", "重复标点「？？」"]
        patches = consistency.patches_for_issue(objects, report["issues"][0])
        assert [(p["shape_id"], p["after"]) for p in patches] == [("s0_id2", "完了。")]
        for issue, shape_id, fixed in zip(report["issues"], ("s0_id2", "s0_id3"), ("完了。", "真的？")):
            assert issue["severity"] == "warn"
            assert issue["variants"] == [{"text": issue["suggested"] * 2, "count": 1, "objects": [shape_id]}]
            (patch,) = consistency.patches_for_issue(objects, issue)
            assert patch["after"] == fixed

    def test_double_colon_only_in_cjk_context(self):
        objects = _deck("std::vector 用法", "类名::方法")
        issue = _issue(consistency.check_consistency(objects), "duplicate_punct")
        assert issue["suggested"] == ":" and issue["objects"] == ["s0_id3"]
        (patch,) = consistency.patches_for_issue(objects, issue)
        assert patch["after"] == "类名:方法"

    def test_em_dash_ellipsis_and_single_punctuation_are_clean(self):
        report = consistency.check_consistency(_deck("——破折号——", "等等……", "好的。", "a::b"))
        assert _issue(report, "duplicate_punct") is None and report["score"] == 100


# ---------- 7. 标点前空格 ----------

class TestSpaceBeforePunct:
    def test_space_before_chinese_punctuation_is_an_error(self):
        objects = _deck("你好 ，世界", "结束 。", "列表 、项")
        issue = _issue(consistency.check_consistency(objects), "space_before_punct")
        assert issue["severity"] == "warn" and issue["suggested"] is None
        assert issue["objects"] == ["s0_id2", "s0_id3", "s0_id4"]
        assert _counts(issue["variants"]) == [1, 1, 1]
        patches = consistency.patches_for_issue(objects, issue)
        assert [(p["shape_id"], p["after"]) for p in patches] == [
            ("s0_id2", "你好，世界"), ("s0_id3", "结束。"), ("s0_id4", "列表、项"),
        ]

    def test_half_width_and_tight_punctuation_are_clean(self):
        report = consistency.check_consistency(_deck("你好，世界", "a (b)", "x )y", "Hello , world"))
        assert _issue(report, "space_before_punct") is None and report["score"] == 100


# ---------- 8. 引号样式 ----------

class TestQuoteStyle:
    def test_straight_and_curly_double_quotes_mixed(self):
        objects = _deck('他说"你好"', "他说“再见”")
        issue = _issue(consistency.check_consistency(objects), "quote_style")
        assert issue["severity"] == "warn" and "双引号" in issue["title"]
        assert _labels(issue["variants"]) == ["“”", '"'] and issue["suggested"] == "“”"   # 平局取弯引号
        (patch,) = consistency.patches_for_issue(objects, issue)
        assert patch["before"] == '他说"你好"' and patch["after"] == "他说“你好”"

    def test_majority_straight_wins(self):
        objects = _deck('a "b"', 'c "d"', 'e “f”')
        issue = _issue(consistency.check_consistency(objects), "quote_style")
        assert issue["suggested"] == '"' and issue["objects"] == ["s0_id4"]
        (patch,) = consistency.patches_for_issue(objects, issue)
        assert patch["after"] == 'e "f"'

    def test_single_quotes_and_apostrophes(self):
        objects = _deck("it's 'fine'", "他说‘好’")
        issue = _issue(consistency.check_consistency(objects), "quote_style")
        assert "单引号" in issue["title"] and issue["suggested"] == "‘’"
        (patch,) = consistency.patches_for_issue(objects, issue)
        assert patch["after"] == "it’s ‘fine’"

    def test_open_close_direction_follows_pairing(self):
        objects = _deck('他说"你好"，然后"再见"', "“引号”", "“再引号”", "“又引号”")
        (patch,) = consistency.patches_for_issue(objects, _issue(consistency.check_consistency(objects), "quote_style"))
        assert patch["after"] == "他说“你好”，然后“再见”"

    def test_apostrophes_inches_and_all_curly_are_clean(self):
        report = consistency.check_consistency(_deck("don't “worry”", "it’s fine", "尺寸 24\" 和 5'", "“你好”", "“再见”"))
        assert _issue(report, "quote_style") is None and report["score"] == 100


# ---------- 9. 首尾/连续空格 ----------

class TestEdgeWhitespace:
    def test_leading_trailing_and_double_spaces_in_one_issue(self):
        objects = _deck("  前导", "尾随  ", "双  空格", "换行\n  第二行")
        report = consistency.check_consistency(objects)
        (issue,) = report["issues"]
        assert issue["kind"] == "edge_whitespace" and issue["severity"] == "warn" and issue["suggested"] is None
        assert issue["objects"] == ["s0_id2", "s0_id3", "s0_id4", "s0_id5"]
        assert _labels(issue["variants"]) == ["行首/行尾空格", "连续空格"]
        assert _counts(issue["variants"]) == [3, 1]
        assert [p["after"] for p in consistency.patches_for_issue(objects, issue)] == ["前导", "尾随", "双 空格", "换行\n第二行"]

    def test_single_spaces_newlines_and_full_width_indent_are_clean(self):
        report = consistency.check_consistency(_deck("正常 文本", "　　全角缩进", "a\tb", "换行\n第二行"))
        assert _issue(report, "edge_whitespace") is None and report["score"] == 100

    def test_patch_strips_ends_and_collapses_runs(self):
        objects = _deck("  前导  中间\t\t 尾随  ")
        (patch,) = consistency.patches_for_issue(objects, _issue(consistency.check_consistency(objects), "edge_whitespace"))
        assert patch["before"] == "  前导  中间\t\t 尾随  " and patch["after"] == "前导 中间 尾随"


# ---------- 10. 省略号 ----------

class TestEllipsis:
    def test_dots_and_unicode_ellipsis_mixed(self):
        objects = _deck("等等...", "等等……")
        issue = _issue(consistency.check_consistency(objects), "ellipsis")
        assert issue["severity"] == "warn" and issue["suggested"] == "……"   # 平局取 ……
        assert _labels(issue["variants"]) == ["……", "..."]
        (patch,) = consistency.patches_for_issue(objects, issue)
        assert patch["after"] == "等等……"

    def test_majority_dots_wins(self):
        objects = _deck("a...", "b...", "c……")
        (patch,) = consistency.patches_for_issue(objects, _issue(consistency.check_consistency(objects), "ellipsis"))
        assert patch["after"] == "c..."

    def test_single_style_is_clean(self):
        for objects in (_deck("等等……", "更多…"), _deck("等等...", "其他....")):
            report = consistency.check_consistency(objects)
            assert _issue(report, "ellipsis") is None and report["score"] == 100


# ---------- 11. 残留占位符 ----------

class TestLeftoverPlaceholder:
    MARKERS = ("【待补】", "TODO", "待定", "此处输入", "单击此处添加", "Click to add", "lorem ipsum")

    def test_each_marker_is_a_warn_issue_and_never_auto_fixed(self):
        objects = _deck(
            "预算【待补】", "TODO: 补数据", "Todo 清理", "时间待定", "此处输入标题",
            "单击此处添加文本", "Click to add notes", "Lorem ipsum dolor",
        )
        report = consistency.check_consistency(objects)
        placeholders = [issue for issue in report["issues"] if issue["kind"] == "leftover_placeholder"]
        assert len(placeholders) == len(self.MARKERS)
        assert {issue["title"].split("：", 1)[1] for issue in placeholders} == set(self.MARKERS)
        assert all(issue["severity"] == "warn" and issue["suggested"] is None for issue in placeholders)
        todo = next(issue for issue in placeholders if issue["suggested"] is None and "TODO" in issue["title"])
        assert _labels(todo["variants"]) == ["TODO", "Todo"] and _counts(todo["variants"]) == [1, 1]
        assert all(len(sample["text"]) <= 60 for issue in placeholders for sample in issue["samples"])
        assert "补上真实内容" in placeholders[0]["suggestion"]
        for issue in placeholders:
            assert consistency.patches_for_issue(objects, issue) == []
        assert consistency.apply_fixes(objects, report["issues"]) == {"patches": [], "objects_fixed": 0, "kinds_applied": []}

    def test_common_false_positives_are_clean(self):
        report = consistency.check_consistency(_deck(
            "待定价机制", "TODOS 已清空", "xx公司", "此处的输入框", "占位符说明", "点击添加按钮", "待定位需求",
        ))
        assert _issue(report, "leftover_placeholder") is None and report["score"] == 100


# ---------- 评分 / 排序 ----------

class TestScoreAndOrder:
    def test_score_penalises_warn_and_info(self):
        objects = _deck("完了。。", "你好 ，世界", "营收 1,000 元", "预计 2000 元", "2024-05-01", "2024/5/1", "中文AI技术")
        report = consistency.check_consistency(objects)
        warn = [issue for issue in report["issues"] if issue["severity"] == "warn"]
        info = [issue for issue in report["issues"] if issue["severity"] == "info"]
        assert len(warn) == 2 and len(info) == 3
        assert report["score"] == 84 and report["stats"]["issues"] == 5

    def test_score_floors_at_zero(self):
        upper = " ".join(f"ABC{index}" for index in range(30))
        lower = " ".join(f"abc{index}" for index in range(30))
        report = consistency.check_consistency(_deck(upper, upper, lower))
        assert len(report["issues"]) == 30 and report["score"] == 0

    def test_issues_sorted_by_severity_then_count(self):
        objects = _deck("完了。。再来。。", "你好 ，世界", "PPT", "PPT", "ppt", "营收 1,000 元", "预计 2000 元")
        report = consistency.check_consistency(objects)
        order = [(issue["severity"], issue["kind"]) for issue in report["issues"]]
        # 同为 warn 时按待改处数降序；处数相同保持检查顺序（术语在标点前空格之前）
        assert order == [("warn", "duplicate_punct"), ("warn", "term_case"), ("warn", "space_before_punct"), ("info", "number_format")]


# ---------- patches_for_issue 细节 ----------

class TestPatchesForIssue:
    def test_patch_targets_table_cell_with_its_slide(self):
        objects = [_obj("s1_id5_c0_1", "中文,半角", slide_index=1, kind="table_cell"), _obj("s1_id5_c0_0", "中文，全角", slide_index=1, kind="table_cell")]
        (patch,) = consistency.patches_for_issue(objects, _issue(consistency.check_consistency(objects), "punctuation_width"))
        assert patch["shape_id"] == "s1_id5_c0_1" and patch["slide_index"] == 1 and patch["after"] == "中文，半角"

    def test_before_is_current_text_and_unchanged_objects_emit_nothing(self):
        objects = _deck("调用 api 接口", "API 文档", "API 规范")
        issue = _issue(consistency.check_consistency(objects), "term_case")
        objects[0]["text"] = "调用 API 接口"                  # 已被别的操作改好
        assert consistency.patches_for_issue(objects, issue) == []
        objects[0]["text"] = "再调用 api 一次"
        (patch,) = consistency.patches_for_issue(objects, issue)
        assert patch["before"] == "再调用 api 一次" and patch["after"] == "再调用 API 一次"

    def test_malformed_issue_raises(self):
        with pytest.raises(ValueError, match="variants"):
            consistency.patches_for_issue([], {"kind": "term_case", "suggested": "API", "objects": []})
        with pytest.raises(ValueError, match="objects"):
            consistency.patches_for_issue([], {"kind": "edge_whitespace", "variants": []})
        with pytest.raises(ValueError, match="suggested"):
            consistency.patches_for_issue([], {"kind": "term_case", "variants": [{"text": "API"}], "objects": []})
        with pytest.raises(ValueError, match="同一标点"):
            consistency.patches_for_issue([], {"kind": "punctuation_width", "suggested": "，", "objects": [], "variants": [{"text": "，"}, {"text": "!"}]})


# ---------- apply_fixes ----------

class TestApplyFixes:
    def _triple_hit(self):
        # s0_id2 同时中三条：术语大小写（ppt→PPT）、逗号全半角（,→，）、首尾空格
        objects = _deck("  使用ppt,然后  ", "PPT 模板", "PPT 教程", "中文，全角")
        return objects, consistency.check_consistency(objects)

    def test_one_patch_per_object_with_all_fixes_composed(self):
        objects, report = self._triple_hit()
        assert set(_kinds(report)) == {"term_case", "punctuation_width", "edge_whitespace"}
        result = consistency.apply_fixes(objects, report["issues"])
        assert result["objects_fixed"] == 1
        assert result["kinds_applied"] == ["edge_whitespace", "punctuation_width", "term_case"]
        (patch,) = result["patches"]
        assert set(patch) == PATCH_KEYS and patch["action"] == "edit"
        assert patch["shape_id"] == "s0_id2" and patch["slide_index"] == 0
        assert patch["before"] == "  使用ppt,然后  "
        assert patch["after"] == "使用PPT，然后"
        assert patch["description"].startswith("一致性：")
        assert set(patch["description"].split("：", 1)[1].split("、")) == {"术语大小写", "标点全半角", "多余空格"}
        # 修完后三条都没了
        fixed = [dict(obj, text=patch["after"]) if obj["shape_id"] == patch["shape_id"] else obj for obj in objects]
        assert consistency.check_consistency(fixed)["score"] == 100

    def test_unfixable_issues_contribute_nothing(self):
        objects, _report = self._triple_hit()
        objects += _deck(
            "预算【待补】", "营收 1,000 元", "预计 2000 元", "2024-05-01", "2024/5/1", "中文 AI 技术", "中文AI技术",
            slide_index=1,
        )
        report = consistency.check_consistency(objects)
        assert {"leftover_placeholder", "number_format", "date_format", "spacing_cjk_latin"} <= set(_kinds(report))
        result = consistency.apply_fixes(objects, report["issues"])
        assert result["objects_fixed"] == 1 and result["kinds_applied"] == ["edge_whitespace", "punctuation_width", "term_case"]
        assert result["patches"][0]["shape_id"] == "s0_id2"

    def test_protected_objects_are_skipped(self):
        objects = _deck("完了。。", "再来，，")
        report = consistency.check_consistency(objects)
        result = consistency.apply_fixes(objects, report["issues"], is_protected=lambda obj: obj["shape_id"] == "s0_id2")
        assert [patch["shape_id"] for patch in result["patches"]] == ["s0_id3"]
        assert result["objects_fixed"] == 1

    def test_same_kind_twice_lists_label_once(self):
        objects = _deck("中文,半角:冒号", "全角，句", "全角：句")
        result = consistency.apply_fixes(objects, consistency.check_consistency(objects)["issues"])
        (patch,) = result["patches"]
        assert patch["after"] == "中文，半角：冒号"
        assert patch["description"] == "一致性：标点全半角"

    def test_foreign_issue_kinds_are_ignored(self):
        objects = _deck("完了。。")
        issues = consistency.check_consistency(objects)["issues"] + [{"kind": "text_overflow", "objects": ["s0_id2"]}]
        assert consistency.apply_fixes(objects, issues)["objects_fixed"] == 1

    def test_patch_count_is_capped(self):
        objects = _deck(*["。。"] * 101)
        result = consistency.apply_fixes(objects, consistency.check_consistency(objects)["issues"])
        assert result["objects_fixed"] == consistency.MAX_PATCHES == len(result["patches"])


# ---------- edit 操作契约：真实校验器 + 真实 pptx 回环 ----------

def _store(objects, total_slides, tables=None, slide_size=None):
    """与 tests/test_agent_ops_v03.py 相同的构造方式。"""
    view = agent._DeckView(
        objects=objects,
        elements=[],
        tables=tables or [],
        total_slides=total_slides,
        scope_slides=list(range(total_slides)),
        slide_size=slide_size,
    )
    return agent._OperationStore(view, "统一全稿写法", 24)


def _feed(store, patches):
    """add_batch 单次最多 MAX_OPS_PER_CALL 条，分批喂给真实校验器。"""
    accepted = 0
    for start in range(0, len(patches), agent.MAX_OPS_PER_CALL):
        result = store.add_batch(patches[start:start + agent.MAX_OPS_PER_CALL])
        assert result["dropped"] == 0 and result["reasons"] == [], result
        accepted += result["accepted"]
    return accepted


class TestEditContract:
    def test_patches_pass_real_validator_and_bad_before_is_rejected(self):
        objects, report = TestApplyFixes()._triple_hit()
        objects += [
            _obj("s1_id7_c0_1", "中文,半角", slide_index=1, kind="table_cell"),
            _obj("s1_id7_c0_0", "中文，全角", slide_index=1, kind="table_cell"),
        ]
        report = consistency.check_consistency(objects)
        patches = consistency.apply_fixes(objects, report["issues"])["patches"]
        assert [p["shape_id"] for p in patches] == ["s0_id2", "s1_id7_c0_1"]
        tables = [{"shape_id": "s1_id7", "slide_index": 1, "name": "表格", "rows": 1, "cols": 2}]
        store = _store(objects, total_slides=2, tables=tables)
        assert _feed(store, patches) == len(patches)
        for op, patch in zip(store.ops, patches):
            assert op["action"] == "edit"
            assert (op["shape_id"], op["slide_index"], op["before"], op["after"]) == (
                patch["shape_id"], patch["slide_index"], patch["before"], patch["after"],
            )
        for patch in patches:
            edits._validate_before(patch, next(o["text"] for o in objects if o["shape_id"] == patch["shape_id"]), patch["shape_id"])

        bad = store.add_batch([{"action": "edit", "shape_id": "s0_id3", "slide_index": 0, "before": "不匹配的原文", "after": "新文本"}])
        assert bad["accepted"] == 0 and "before" in bad["reasons"][0]["reason"]
        same = store.add_batch([{"action": "edit", "shape_id": "s0_id3", "slide_index": 0, "before": "PPT 模板", "after": "PPT 模板"}])
        assert same["accepted"] == 0 and "相同" in same["reasons"][0]["reason"]

    def test_round_trip_on_real_deck(self, tmp_path):
        texts = [
            "使用PPT制作", "PPT模板", "ppt教程",
            "中文,含半角逗号", "中文，含全角逗号",
            "  前导空格  ", "双  空格",
            "完了。。", "你好 ，世界",
            '他说"你好"', "他说“再见”",
            "等等...", "等等……",
        ]
        prs = Presentation()
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        for index, text in enumerate(texts):
            box = slide.shapes.add_textbox(Emu(500000), Emu(300000 + index * 450000), Emu(6000000), Emu(400000))
            box.text_frame.text = text
        src = tmp_path / "consistency.pptx"
        prs.save(str(src))

        objects, payload = parse.parse_pptx(str(src))
        report = consistency.check_consistency(objects)
        assert report["score"] < 100
        assert set(_kinds(report)) == {
            "term_case", "punctuation_width", "edge_whitespace", "duplicate_punct",
            "space_before_punct", "quote_style", "ellipsis",
        }
        fixes = consistency.apply_fixes(objects, report["issues"])
        assert fixes["objects_fixed"] == 8 == len(fixes["patches"])
        assert fixes["kinds_applied"] == sorted(_kinds(report))

        # agent 校验器：改了内容的 edit 全部接受。只差空白的（首尾/连续空格、标点前空格）
        # 被 normalize_text 抹平后按「新文本与原文相同」拒掉——这是 store 的既有行为，
        # 这类 patch 只能走 edits.apply_patches_to_file 直通路径（/apply）。
        def whitespace_only(patch):
            return edits.normalize_text(patch["before"]) == edits.normalize_text(patch["after"])

        content = [patch for patch in fixes["patches"] if not whitespace_only(patch)]
        spacing = [patch for patch in fixes["patches"] if whitespace_only(patch)]
        assert [patch["shape_id"] for patch in spacing] == ["s0_id7", "s0_id8", "s0_id10"]
        store = _store(objects, payload["slide_count"], payload["tables"], payload["slide_size_emu"])
        assert _feed(store, content) == len(content)
        rejected = store.add_batch(spacing)
        assert rejected["accepted"] == 0 and rejected["dropped"] == 3
        assert all("相同" in entry["reason"] for entry in rejected["reasons"])
        for patch in fixes["patches"]:
            edits._validate_before(patch, next(o["text"] for o in objects if o["shape_id"] == patch["shape_id"]), patch["shape_id"])

        dst = tmp_path / "fixed.pptx"
        edits.apply_patches_to_file(src, dst, fixes["patches"])
        objects_after, _payload = parse.parse_pptx(str(dst))
        assert [obj["text"] for obj in objects_after] == [
            "使用PPT制作", "PPT模板", "PPT教程",
            "中文，含半角逗号", "中文，含全角逗号",
            "前导空格", "双 空格",
            "完了。", "你好，世界",
            "他说“你好”", "他说“再见”",
            "等等……", "等等……",
        ]
        after = consistency.check_consistency(objects_after)
        assert after["issues"] == [] and after["score"] == 100
