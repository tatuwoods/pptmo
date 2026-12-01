"""v0.7 前端契约：操作卡片 / 文案·一致性·导出·大纲新建入口 / 静态资源可访问。

沿用 test_web_v03 / test_v04_web 的做法：前端无 JS 测试基建，以静态契约锁住实现。
多加两层：(a) index.html 用 html.parser 解析，重复 id（v0.6 演示按钮踩过的坑）直接红；
(b) 操作卡片的格式化函数是纯函数，本机有 node 时真跑一遍，确认缺字段不抛错、文案符合约定。
"""
from __future__ import annotations

import json
import re
import shutil
import subprocess
from html.parser import HTMLParser
from pathlib import Path

import pytest

WEB = Path(__file__).resolve().parent.parent / "app" / "web"


def _read(name: str) -> str:
    return (WEB / name).read_text(encoding="utf-8")


class _PageParser(HTMLParser):
    """按文档顺序收集 id（查重复）、带 id 元素的属性、以及按钮文字。"""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.ids: list[str] = []
        self.elements: dict[str, tuple[str, dict[str, str | None]]] = {}
        self.button_text: dict[str, str] = {}
        self._button_id: str | None = None
        self._buffer: list[str] = []

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        attributes = dict(attrs)
        element_id = attributes.get("id")
        if not element_id:
            return
        self.ids.append(element_id)
        self.elements[element_id] = (tag, attributes)
        if tag == "button":
            self._button_id = element_id
            self._buffer = []

    def handle_data(self, data: str) -> None:
        if self._button_id:
            self._buffer.append(data)

    def handle_endtag(self, tag: str) -> None:
        if tag == "button" and self._button_id:
            self.button_text[self._button_id] = " ".join("".join(self._buffer).split())
            self._button_id = None


def _parse_index() -> _PageParser:
    parser = _PageParser()
    parser.feed(_read("index.html"))
    return parser


# ---------- 1. 新按钮 id 唯一，且整页没有重复 id ----------

NEW_BUTTONS = {  # id → 必须出现在按钮文字里的中文
    "outlineNewBtn": "大纲新建",
    "exportBtn": "导出",
    "rewriteBtn": "文案",
    "consistencyBtn": "一致性",
    "rewriteSubmitBtn": "生成修改建议",
    "outlineSubmitBtn": "生成初稿",
}
# v0.7 新增的其余元素（对话框、表单控件、菜单容器）
NEW_ELEMENT_IDS = (
    "exportMenu", "rewriteDialog", "rewriteForm", "rewriteMode", "rewriteWholeDeck",
    "rewriteTargetLang", "rewriteTone", "rewriteMinutes", "rewriteError", "rewriteScopeHint",
    "outlineDialog", "outlineForm", "outlineTitle", "outlineText", "outlineUseTemplate",
    "outlineTemplateHint", "outlineError",
)


def test_new_button_ids_exist_once_and_all_ids_unique():
    page = _parse_index()
    duplicates = sorted({element_id for element_id in page.ids if page.ids.count(element_id) > 1})
    assert not duplicates, f"index.html 存在重复 id: {duplicates}"
    for button_id, label in NEW_BUTTONS.items():
        assert page.ids.count(button_id) == 1, f"{button_id} 应恰好出现一次"
        tag, attrs = page.elements[button_id]
        assert tag == "button", button_id
        # 普通按钮必须是 type=button（避免误提交表单）；表单里的提交按钮才是 submit
        assert attrs.get("type") == ("submit" if button_id.endswith("SubmitBtn") else "button"), button_id
        assert label in page.button_text[button_id], f"{button_id} 文字应为「{label}」，实际「{page.button_text[button_id]}」"
    for element_id in NEW_ELEMENT_IDS:
        assert page.ids.count(element_id) == 1, f"{element_id} 应恰好出现一次"


def test_every_dom_entry_resolves_to_an_html_id():
    """$id() 查不到会得到 null：监听器一挂就 TypeError。dom 键 ↔ index.html id 必须一一对应。"""
    js = _read("app.js")
    entries = re.findall(r"^\s{2}(\w+): \$id\(\"([\w-]+)\"\),$", js, re.M)
    assert entries, "没解析到 dom 条目"
    html_ids = set(_parse_index().ids)
    missing = sorted({element_id for _, element_id in entries if element_id not in html_ids})
    assert not missing, f"app.js 的 dom 引用了 index.html 里不存在的 id: {missing}"
    for element_id in (*NEW_BUTTONS, *NEW_ELEMENT_IDS):
        assert element_id in {key for key, _ in entries}, f"{element_id} 缺少 dom 条目"


def test_new_controls_each_have_exactly_one_listener():
    js = _read("app.js")
    # 入口按钮：一个按钮只挂一个 click 监听器（v0.6 两个同 id 演示按钮 → 双函数双监听的回归）
    for button_id in ("outlineNewBtn", "exportBtn", "rewriteBtn", "consistencyBtn"):
        assert js.count(f'dom.{button_id}.addEventListener("click"') == 1, f"{button_id} 的 click 监听器应恰好一个"
    assert js.count('dom.rewriteForm.addEventListener("submit"') == 1
    assert js.count('dom.outlineForm.addEventListener("submit"') == 1
    assert js.count('dom.exportMenu.addEventListener("click"') == 1
    # 处理函数只定义一次
    for handler in ("openRewriteDialog", "submitRewrite", "runConsistencyCheck", "toggleExportMenu",
                    "runExport", "openOutlineDialog", "submitOutline", "queueRemoteOperations"):
        assert len(re.findall(rf"^(?:async )?function {handler}\(", js, re.M)) == 1, f"{handler} 应只定义一次"


def test_new_controls_are_accessible():
    page = _parse_index()
    # 文案 / 一致性在窄工具栏会收起文字只留图标，可访问名不能依赖可见文字
    for button_id, name in (("rewriteBtn", "文案"), ("consistencyBtn", "一致性检查")):
        assert page.elements[button_id][1].get("aria-label") == name, button_id
        assert page.elements[button_id][1].get("title"), f"{button_id} 缺少 title 提示"
    assert page.elements["rewriteBtn"][1].get("aria-haspopup") == "dialog"
    # 导出：菜单语义 + aria-controls 指向真实存在的菜单
    export_attrs = page.elements["exportBtn"][1]
    assert export_attrs.get("aria-haspopup") == "menu"
    assert export_attrs.get("aria-controls") == "exportMenu"
    assert page.elements["exportMenu"][0] == "div"
    assert page.elements["exportMenu"][1].get("role") == "menu"
    # 对话框：<dialog>（原生 Esc / 焦点圈定）+ aria-labelledby 指向存在的标题
    for dialog_id, title_id in (("rewriteDialog", "rewriteDialogTitle"), ("outlineDialog", "outlineDialogTitle")):
        tag, attrs = page.elements[dialog_id]
        assert tag == "dialog" and attrs.get("aria-labelledby") == title_id
        assert title_id in page.elements
    # 对话框里有关闭按钮（键盘可达），错误提示是 role=alert
    for button_id in ("closeRewriteBtn", "closeOutlineBtn"):
        assert page.elements[button_id][1].get("aria-label") == "关闭", button_id
    for alert_id in ("rewriteError", "outlineError"):
        assert page.elements[alert_id][1].get("role") == "alert", alert_id
    # 文案面板的控件齐全：模式六选、整份文稿、目标语言、语气、讲稿时长
    html = _read("index.html")
    for mode, label in (("polish", "润色"), ("condense", "精简"), ("expand", "扩写"),
                        ("proofread", "校对"), ("translate", "翻译"), ("notes", "讲稿")):
        assert f'<option value="{mode}">{label}</option>' in html, mode
    for control_id, control_type in (("rewriteWholeDeck", "checkbox"), ("rewriteTargetLang", "text"),
                                     ("rewriteTone", "text"), ("rewriteMinutes", "number")):
        tag, attrs = page.elements[control_id]
        assert (tag, attrs.get("type")) == ("input", control_type), control_id
    # 大纲新建：标题、Markdown 文本域（带示例占位）、默认禁用的模板勾选
    assert page.elements["outlineTitle"][1].get("type") == "text"
    outline_attrs = page.elements["outlineText"][1]
    assert page.elements["outlineText"][0] == "textarea"
    assert (outline_attrs.get("placeholder") or "").startswith("# 项目汇报")
    assert "讲稿备注写在这里" in (outline_attrs.get("placeholder") or "")
    template_attrs = page.elements["outlineUseTemplate"][1]
    assert template_attrs.get("type") == "checkbox" and "disabled" in template_attrs
    assert "以当前文稿为模板" in html


# ---------- 2. 操作卡片：renderPatchList 对每个新操作有分支 ----------

NEW_ACTION_TITLES = {
    "set_shape_style": "形状样式",
    "paragraph_format": "段落格式",
    "set_text_fit": "文本适配",
    "add_shape": "新增形状",
    "add_line": "新增线条",
    "group_objects": "组合",
    "ungroup": "取消组合",
    "edit_picture": "图片编辑",
    "table_style": "表格样式",
    "chart_from_table": "表格转图表",
    "add_outline_slides": "大纲生成页面",
    "set_sections": "分节",
}


def _function_body(js: str, name: str) -> str:
    assert f"function {name}(" in js, name
    return js.split(f"function {name}(", 1)[1].split("\nfunction ", 1)[0]


def test_render_patch_list_has_branch_for_each_new_action():
    js = _read("app.js")
    renderer = _function_body(js, "renderPatchList")
    for action in NEW_ACTION_TITLES:
        assert re.search(rf'(?:if|else if) \(action === "{action}"\)', renderer), f"renderPatchList 缺少 {action} 分支"
    # replace_image：all_occurrences 才走「全稿替换图片」，否则沿用原文/新文对比
    assert 'action === "replace_image" && cardTitle' in renderer
    assert "全稿替换图片" in js
    # 短中文标题来自一张表，缺字一眼可见
    titles = js.split("const OP_CARD_TITLES = {", 1)[1].split("};", 1)[0]
    for action, label in NEW_ACTION_TITLES.items():
        assert f'{action}: "{label}"' in titles, action
    # 拼不出明细时回退到 op.description
    assert "detail || String(patch.description" in _function_body(js, "operationCardBody")


def test_locate_jumps_to_slide_but_not_for_deck_level_operations():
    js = _read("app.js")
    preview = _function_body(js, "previewPatch")
    assert 'const shapeId = patch.shape_id || opField(patch, "table_shape_id");' in preview
    # 页面级操作（新增形状 / 组合 / 讲稿…）没有 shape_id 也要跳到所在页
    assert "const slideIndex = opSlideIndex(patch);" in preview
    assert "if (slideIndex !== null) setSlide(slideIndex);" in preview
    # 全稿级操作（无 slide_index）卡片不再渲染「第NaN页」
    renderer = _function_body(js, "renderPatchList")
    assert 'const slideLabel = slideIndex === null ? "全稿" : `第${slideIndex + 1}页`;' in renderer


@pytest.mark.skipif(shutil.which("node") is None, reason="需要 node 执行前端格式化函数")
def test_operation_detail_formatters_are_human_readable_and_crash_free():
    """把格式化函数那一段源码切出来真跑：样例取自 scripts/smoke_test_v07.sh 的操作对象。"""
    js = _read("app.js")
    start = js.index("/* ---------- v0.7 operation cards")
    block = js[start:js.index("function renderPatchList()")]
    detailers = {
        "set_shape_style": "shapeStyleDetail",
        "paragraph_format": "paragraphFormatDetail",
        "set_text_fit": "textFitDetail",
        "add_shape": "addShapeDetail",
        "add_line": "addLineDetail",
        "group_objects": "groupDetail",
        "edit_picture": "pictureDetail",
        "table_style": "tableStyleDetail",
        "chart_from_table": "chartFromTableDetail",
        "add_outline_slides": "outlineSlidesDetail",
        "set_sections": "sectionsDetail",
    }
    samples = [
        ("set_shape_style", {"payload": {"fill": {"type": "solid", "color": "1A1A2E", "alpha": 0.8},
                                          "line": {"color": "E94560", "width_pt": 1.5}, "shadow": {"on": True},
                                          "corner_radius": 0.15, "rotation": 10}},
         "填充 #1A1A2E 80%、描边 #E94560 1.5pt、阴影 开、圆角 15%、旋转 10°"),
        ("set_shape_style", {"payload": {"fill": {"type": "gradient", "stops": [{}, {}, {}]}, "line": {"none": True},
                                          "shadow": {"on": False}, "flip_h": True}},
         "渐变 3 色、无描边、阴影 关、水平翻转"),
        ("set_shape_style", {"payload": {"fill": {"type": "none"}}}, "无填充"),
        ("set_shape_style", {"payload": {"fill": {"type": "scheme", "value": "accent1"}}}, "主题色 accent1"),
        ("paragraph_format", {"payload": {"line_spacing": 1.5, "bullet": "on"}}, "行距 1.5、项目符号 开、全部段落"),
        ("paragraph_format", {"payload": {"line_spacing_pt": 18, "space_before_pt": 6, "space_after_pt": 4,
                                           "indent_level": 2, "paragraphs": [0, 2]}},
         "固定行距 18pt、段前 6pt、段后 4pt、缩进级别 2、第 1、3 段"),
        ("paragraph_format", {"payload": {"paragraphs": None, "line_spacing": 1.2}}, "行距 1.2、全部段落"),
        ("set_text_fit", {"payload": {"autofit": "shrink", "word_wrap": True, "anchor": "middle",
                                       "margins_pt": {"top": 7.2, "bottom": 3.6, "left": 9, "right": 9}}},
         "自动缩字、自动换行 开、垂直居中、边距 上7.2 下3.6 左9 右9 pt"),
        ("set_text_fit", {"payload": {"autofit": "resize"}}, "随文字调整形状"),
        ("set_text_fit", {"payload": {"autofit": "none", "anchor": "top"}}, "不自动调整、顶端对齐"),
        ("add_shape", {"payload": {"kind": "right_arrow", "bbox_emu": {"x": 600000, "y": 4200000, "w": 1800000, "h": 800000}}},
         "右箭头（x 1.7 · y 11.7 · 宽 5.0 × 高 2.2 cm）"),
        ("add_line", {"payload": {"x1_emu": 600000, "y1_emu": 5600000, "x2_emu": 4200000, "y2_emu": 5600000, "width_pt": 2}},
         "从 (1.7,15.6) 到 (11.7,15.6) cm，线宽 2pt"),
        ("group_objects", {"payload": {"shape_ids": ["s0_id1", "s0_id2"]}}, "组合 2 个对象"),
        ("edit_picture", {"payload": {"crop": {"left": 0.1}, "rounded": 0.2, "border": {"color": "FFFFFF", "width_pt": 2}}},
         "裁剪 左10%、圆角 20%、边框 #FFFFFF 2pt"),
        ("edit_picture", {"payload": {"reset": True}}, "还原裁剪与边框"),
        ("table_style", {"payload": {"preset": "header_band"}}, "表头+隔行底纹"),
        ("table_style", {"payload": {"preset": "dark_header", "bold_header": True, "border": {"color": "EEEEEE"}}},
         "深色表头 · 表头加粗 · 边框"),
        ("chart_from_table", {"payload": {"table_shape_id": "s1_id4", "chart_type": "column", "position": "below"}},
         "柱形图 · 位置 下方"),
        ("chart_from_table", {"payload": {"chart_type": "doughnut", "position": "replace"}}, "环形图 · 位置 替换表格"),
        ("add_outline_slides", {"payload": {"outline": "# 新增页\n- 要点一\n  - 子要点\n\n## 第二节\n1. 甲\n> 讲稿备注"}, "after_slide": 1},
         "新增 2 页 · 插在第 2 页后"),
        ("add_outline_slides", {"payload": {"outline": "# A\n### 页内层级\n```\n# 代码里的井号\n```\n## B"}},
         "新增 2 页 · 追加到末尾"),
        ("set_sections", {"payload": {"sections": [{"name": "冒烟节", "pages": "1-3"}, {"name": "第二节", "pages": [4, 5]}]}},
         "冒烟节：1-3；第二节：4,5"),
    ]
    # 没有任何字段的操作对象：拼不出明细就是空串，交给 op.description 兜底
    samples += [(action, {}, "") for action in detailers]
    # 缺字段 / null / payload 不是对象：一律不抛错，返回字符串
    crash_free = [(action, op) for action in detailers for op in (None, {"payload": None}, {"payload": "x"}, {"payload": []})]
    script = f"""
const block = {json.dumps(block, ensure_ascii=False)};
const escapeHtml = (value) => String(value ?? "");
const f = new Function(block + "; return {{{', '.join(f'{name}: {name}' for name in detailers.values())}}};")();
const detailers = {json.dumps(detailers)};
const samples = {json.dumps(samples, ensure_ascii=False)};
const crashFree = {json.dumps(crash_free)};
const results = samples.map(([action, op, expected]) => {{
  const got = f[detailers[action]](op);
  return {{ action, op, got, expected, ok: got === expected }};
}});
const failures = [];
for (const [action, op] of crashFree) {{
  try {{
    const got = f[detailers[action]](op);
    if (typeof got !== "string") failures.push(`${{action}}: ${{JSON.stringify(op)}} → ${{JSON.stringify(got)}}`);
  }} catch (error) {{ failures.push(`${{action}}: ${{JSON.stringify(op)}} threw ${{error.message}}`); }}
}}
console.log(JSON.stringify({{ results, failures }}));
"""
    completed = subprocess.run(["node", "-e", script], capture_output=True, text=True, timeout=60, check=False)
    assert completed.returncode == 0, completed.stderr
    payload = json.loads(completed.stdout)
    wrong = [(item["action"], item["got"], item["expected"]) for item in payload["results"] if not item["ok"]]
    assert not wrong, f"卡片明细文案不符 (action, got, expected): {wrong}"
    assert not payload["failures"], f"缺字段时不应抛错: {payload['failures']}"
    assert payload["results"], "node 没有返回任何结果"


# ---------- 3. 端点与导出入口接线 ----------

NEW_ENDPOINT_PATHS = ("/rewrite", "/consistency", "/create-from-outline")
EXPORT_PATHS = (
    "/export/pdf", "/export/images.zip", "/export/pdf-notes", "/export/outline",  # 既有四项
    "/export/html", "/export/long-image.png", "/export/markdown",                  # v0.7 三项
)


def test_new_endpoints_and_export_urls_are_wired():
    js = _read("app.js")
    for path in (*NEW_ENDPOINT_PATHS, *EXPORT_PATHS):
        assert path in js, f"app.js 缺少 {path}"
    exports = js.split("const EXPORT_ITEMS = [", 1)[1].split("];", 1)[0]
    assert len(re.findall(r"\{ key:", exports)) == 7, "导出菜单应有 7 项（4 既有 + HTML / 长图 / Markdown）"
    for path in EXPORT_PATHS:
        assert f'path: "{path}"' in exports, path
    # HTML 像「演示」一样开新标签页；长图 / Markdown 走下载
    assert 'path: "/export/html", open: "tab"' in exports
    assert 'path: "/export/long-image.png", open: "download"' in exports
    assert 'path: "/export/markdown", open: "download"' in exports
    run_export = _function_body(js, "runExport")
    assert 'window.open(url, "_blank", "noopener")' in run_export
    assert "anchor.download" in run_export
    # 导出按钮没有文档时禁用（与「下载 PPTX」一致）
    assert "dom.exportBtn.disabled = true" in _function_body(js, "showLanding")
    assert "dom.exportBtn.disabled = false" in _function_body(js, "showWorkspace")


def test_rewrite_request_shape_and_result_handling():
    js = _read("app.js")
    submit = _function_body(js, "submitRewrite")
    assert "/rewrite`" in submit
    assert "JSON.stringify(body)" in submit
    body = _function_body(js, "rewriteRequestBody")
    assert "slides: wholeDeck ? null : [state.slideIndex]" in body  # 不勾「整份文稿」= 仅当前页
    for key in ("target_lang", "tone", "total_minutes"):
        assert f"body.{key} =" in body, f"缺 {key}"
    # 只有非空值才进请求体
    assert "if (targetLang) body.target_lang = targetLang;" in body
    assert "if (tone) body.tone = tone;" in body
    # 目标语言只在翻译模式显示、讲稿时长只在讲稿模式显示
    form = _function_body(js, "updateRewriteForm")
    assert 'dom.rewriteLangField.classList.toggle("is-hidden", mode !== "translate");' in form
    assert 'dom.rewriteMinutesField.classList.toggle("is-hidden", mode !== "notes");' in form
    # 有操作 → 待确认（默认接受）+ 系统气泡；无操作 → 「没有需要修改的文字」；非 200 → 服务端 detail
    assert 'queueRemoteOperations(operations, data.base_version, "rewrite")' in submit
    assert "建议修改 ${count} 处，已加入待确认" in js
    assert "没有需要修改的文字" in submit
    assert "文案改写失败：${escapeHtml(error.message)}" in submit
    result = _function_body(js, "rewriteResultHtml")
    assert "<details" in result and "item.reason" in result  # 跳过原因折叠列表


def test_consistency_report_and_fixes():
    js = _read("app.js")
    run_check = _function_body(js, "runConsistencyCheck")
    assert "/consistency`" in run_check
    report = _function_body(js, "consistencyReportHtml")
    assert "一致性得分" in report
    assert "未发现一致性问题" in report
    assert 'data-severity="${warn ? "warn" : "info"}"' in report
    assert "⚠" in report and "ℹ" in report
    assert "report-chip" in report and "×${Number(variant.count) || 0}" in report  # text ×count
    assert "issue.suggestion || issue.suggested" in report
    assert "定位" in report and "data-locate=" in report
    assert "应用自动修复（${patches.length} 处）" in report
    # 定位：对象 id「s3_id7」→ 第 4 页（0-based 3）
    assert re.search(r'match\(/\^s\(\\d\+\)\(\?:_\|\$\)/\)', _function_body(js, "slideFromObjectId"))
    locate = _function_body(js, "locateObjectId")
    assert "gotoObject(id, { flash: true })" in locate and "setSlide(slide)" in locate
    assert 'queueRemoteOperations(patches, baseVersion, "consistency")' in _function_body(js, "applyConsistencyFixes")


def test_pending_operations_helper_normalises_backend_operations():
    """rewrite / consistency 的操作对象没有 id：卡片接受/忽略靠 id 找回条目，helper 必须补上并默认接受。"""
    js = _read("app.js")
    helper = _function_body(js, "queueRemoteOperations")
    assert "showPendingOperations(ops, baseVersion, null)" in helper
    assert "id:" in helper and "origin," in helper
    assert "switchTab(\"ai\")" in helper
    accepted = _function_body(js, "showPendingOperations")
    assert 'uiState: "accepted"' in accepted
    # origin 不回传给 /apply，且 label 不以「AI 改稿」开头（那个前缀会让后端去标记聊天里的 AI 消息）
    apply = _function_body(js, "applyAcceptedPatches")
    assert "const { uiState, message_id, origin, ...operation } = patch;" in apply
    assert 'const labels = { consistency: "一致性修复", rewrite: "文案改写" };' in apply


def test_outline_creation_posts_multipart_and_opens_new_document():
    js = _read("app.js")
    submit = _function_body(js, "submitOutline")
    assert 'api("/api/docs/create-from-outline", { method: "POST", body: form }' in submit
    assert 'form.append("outline"' in submit
    assert 'form.append("title"' in submit
    # template_doc_id 只在勾选时发
    assert "if (useTemplate) form.append(\"template_doc_id\"" in submit
    # 打开新文稿走既有的文档打开路径（含 #doc=<id>）
    assert "await openDocument(docId)" in submit
    assert "已生成 ${data.slide_count} 页初稿" in submit and '"已生成初稿"' in submit
    assert 'setFormError(dom.outlineError, error.message || "生成失败，请重试")' in submit
    # 没有打开文稿时模板勾选禁用并带提示
    dialog = _function_body(js, "openOutlineDialog")
    assert "dom.outlineUseTemplate.disabled = !canTemplate;" in dialog
    assert "先打开一份文稿" in dialog
    # Esc / 关闭按钮 / 点遮罩都能关；生成中不关
    assert "closeOutlineDialog" in js and 'dom.outlineDialog.addEventListener("cancel"' in js
    assert "if (outlineSubmitting) event.preventDefault();" in js
    assert 'history.replaceState(null, "", `#doc=${docId}`)' in _function_body(js, "openDocument")


# ---------- 4. 样式：新组件有样式，且不写死随主题变化的颜色 ----------

NEW_CSS_SELECTORS = (
    ".menu-wrap", ".menu-item", ".menu-sep", ".dialog.compact", ".dialog-body", ".form-field", ".form-input",
    ".check-field", ".form-hint", ".form-error", ".chat-msg.system.report", ".report-item", ".report-mark",
    ".report-chip", ".report-suggestion", ".chat-report-skip", ".tool-label",
)


def test_new_components_are_styled_and_theme_safe():
    css = _read("styles.css")
    html = _read("index.html")
    for selector in NEW_CSS_SELECTORS:
        assert selector in css, f"styles.css 缺少 {selector}"
    # 工具栏多了两个按钮：按容器（content-box）宽度收缩提示语与按钮文字，避免溢出
    assert "container-type: inline-size" in css
    assert "@container (max-width: 740px)" in css and ".toolbar-hint { display: none; }" in css
    assert "@container (max-width: 500px)" in css and ".toolbar-actions .tool-label { display: none; }" in css
    assert html.count('class="tool-label"') == 2
    # v0.7 新增的那段 CSS：颜色一律走变量，深色模式才会跟着变
    block = css.split("/* ---------- v0.7", 1)[1]
    hardcoded = [
        f"{prop}: {value.strip()}"
        for prop, value in re.findall(r"([\w-]+)\s*:\s*([^;{}]+)", block)
        if prop in ("color", "background", "background-color", "border", "border-color")
        and re.search(r"#[0-9a-fA-F]{3,8}\b", value) and "var(" not in value
    ]
    assert not hardcoded, f"v0.7 样式写死了颜色: {hardcoded}"


# ---------- 5. 前端静态文件可访问 ----------


def test_frontend_files_are_served(client):
    for path, name, fragment in (
        ("/", "index.html", 'id="rewriteBtn"'),
        ("/app.js", "app.js", "/api/docs/create-from-outline"),
        ("/styles.css", "styles.css", ".report-item"),
    ):
        response = client.get(path)
        assert response.status_code == 200, (path, response.status_code, response.text[:200])
        assert fragment in response.text, f"{path} 应包含 {fragment}"
        assert response.text == _read(name), f"{path} 内容应与 app/web/{name} 一致"
