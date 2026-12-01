const $id = (id) => document.getElementById(id);

const dom = {
  landing: $id("landing"),
  workspace: $id("workspace"),
  docMeta: $id("docMeta"),
  docName: $id("docName"),
  docVersion: $id("docVersion"),
  backBtn: $id("backBtn"),
  uploadBtn: $id("uploadBtn"),
  landingUploadBtn: $id("landingUploadBtn"),
  historyBtn: $id("historyBtn"),
  downloadBtn: $id("downloadBtn"),
  shareBtn: $id("shareBtn"),
  auditBtn: $id("auditBtn"),
  fileInput: $id("fileInput"),
  dropzone: $id("dropzone"),
  recentSection: $id("recentSection"),
  recentList: $id("recentList"),
  refreshDocsBtn: $id("refreshDocsBtn"),
  slideCount: $id("slideCount"),
  thumbs: $id("thumbs"),
  prevBtn: $id("prevBtn"),
  nextBtn: $id("nextBtn"),
  slideLabel: $id("slideLabel"),
  addTextBtn: $id("addTextBtn"),
  visionBtn: $id("visionBtn"),
  presentBtn: $id("presentBtn"),
  stageScroll: $id("stageScroll"),
  stage: $id("stage"),
  slideImage: $id("slideImage"),
  overlay: $id("overlay"),
  stageLoader: $id("stageLoader"),
  statusText: $id("statusText"),
  statusRight: $id("statusRight"),
  aiBadge: $id("aiBadge"),
  sessionLogBtn: $id("sessionLogBtn"),
  chatList: $id("chatList"),
  chatInput: $id("chatInput"),
  chatHint: $id("chatHint"),
  sendBtn: $id("sendBtn"),
  stopBtn: $id("stopBtn"),
  autoApplyToggle: $id("autoApplyToggle"),
  chatPending: $id("chatPending"),
  sessionDialog: $id("sessionDialog"),
  sessionDialogMeta: $id("sessionDialogMeta"),
  messageList: $id("messageList"),
  closeSessionLogBtn: $id("closeSessionLogBtn"),
  tabAi: $id("tabAi"),
  tabText: $id("tabText"),
  aiPane: $id("aiPane"),
  textPane: $id("textPane"),
  scopeSegment: $id("scopeSegment"),
  promptChips: $id("promptChips"),
  aiNotice: $id("aiNotice"),
  patchCount: $id("patchCount"),
  acceptAllBtn: $id("acceptAllBtn"),
  clearPatchesBtn: $id("clearPatchesBtn"),
  patchList: $id("patchList"),
  applyBar: $id("applyBar"),
  acceptedCount: $id("acceptedCount"),
  applyBtn: $id("applyBtn"),
  noSelection: $id("noSelection"),
  inspector: $id("inspector"),
  inspectPage: $id("inspectPage"),
  inspectFont: $id("inspectFont"),
  inspectId: $id("inspectId"),
  textEditor: $id("textEditor"),
  saveTextBtn: $id("saveTextBtn"),
  deleteShapeBtn: $id("deleteShapeBtn"),
  fontSizeInput: $id("fontSizeInput"),
  colorInput: $id("colorInput"),
  alignSelect: $id("alignSelect"),
  boldToggle: $id("boldToggle"),
  italicToggle: $id("italicToggle"),
  applyStyleBtn: $id("applyStyleBtn"),
  inspectGeo: $id("inspectGeo"),
  busy: $id("busy"),
  busyTitle: $id("busyTitle"),
  busyText: $id("busyText"),
  toastStack: $id("toastStack"),
  historyDialog: $id("historyDialog"),
  closeHistoryBtn: $id("closeHistoryBtn"),
  versionList: $id("versionList"),
  dropOverlay: $id("dropOverlay"),
  // v0.7
  outlineNewBtn: $id("outlineNewBtn"),
  exportBtn: $id("exportBtn"),
  exportMenu: $id("exportMenu"),
  rewriteBtn: $id("rewriteBtn"),
  rewriteDialog: $id("rewriteDialog"),
  rewriteForm: $id("rewriteForm"),
  rewriteMode: $id("rewriteMode"),
  rewriteWholeDeck: $id("rewriteWholeDeck"),
  rewriteLangField: $id("rewriteLangField"),
  rewriteTargetLang: $id("rewriteTargetLang"),
  rewriteTone: $id("rewriteTone"),
  rewriteMinutesField: $id("rewriteMinutesField"),
  rewriteMinutes: $id("rewriteMinutes"),
  rewriteScopeHint: $id("rewriteScopeHint"),
  rewriteError: $id("rewriteError"),
  rewriteSubmitBtn: $id("rewriteSubmitBtn"),
  rewriteCancelBtn: $id("rewriteCancelBtn"),
  closeRewriteBtn: $id("closeRewriteBtn"),
  consistencyBtn: $id("consistencyBtn"),
  outlineDialog: $id("outlineDialog"),
  outlineForm: $id("outlineForm"),
  outlineTitle: $id("outlineTitle"),
  outlineText: $id("outlineText"),
  outlineUseTemplate: $id("outlineUseTemplate"),
  outlineTemplateField: $id("outlineTemplateField"),
  outlineTemplateHint: $id("outlineTemplateHint"),
  outlineError: $id("outlineError"),
  outlineSubmitBtn: $id("outlineSubmitBtn"),
  outlineCancelBtn: $id("outlineCancelBtn"),
  closeOutlineBtn: $id("closeOutlineBtn"),
};

const state = {
  doc: null,
  slideIndex: 0,
  selectedId: null,
  patches: [],
  patchesStale: false,
  scope: "current",
  busy: false,
  streaming: false,
  streamController: null,
  live: null,
  inline: null,
  stageFitted: false,
  lastTrace: [],
};

const MIN_TEXT_EMU = 91440;

function clamp(value, min, max) {
  return Math.max(min, Math.min(max, value));
}

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (char) => ({
    "&": "&amp;",
    "<": "&lt;",
    ">": "&gt;",
    '"': "&quot;",
    "'": "&#39;",
  }[char]));
}

function formatDate(iso) {
  if (!iso) return "";
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return "";
  return date.toLocaleString("zh-CN", {
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
  });
}

function formatSize(bytes) {
  const num = Number(bytes || 0);
  if (num < 1024) return `${num} B`;
  if (num < 1024 * 1024) return `${(num / 1024).toFixed(1)} KB`;
  return `${(num / 1024 / 1024).toFixed(1)} MB`;
}

function emuToCm(value) {
  return (Number(value || 0) / 360000).toFixed(2);
}

async function api(url, options = {}, timeout = 180000) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeout);
  try {
    const response = await fetch(url, { ...options, signal: controller.signal });
    const raw = await response.text();
    let data = null;
    if (raw) {
      try {
        data = JSON.parse(raw);
      } catch {
        data = null;
      }
    }
    if (response.status === 401 && !options._retriedAuth) {
      // v0.4 密码保护：一次交互式补密重试（X-Doc-Password），取消则按原样抛错
      const password = window.prompt("这份文稿已设置密码保护，请输入访问密码：", "");
      if (password !== null) {
        return api(
          url,
          {
            ...options,
            headers: { ...(options.headers || {}), "X-Doc-Password": password },
            _retriedAuth: true,
          },
          timeout
        );
      }
    }
    if (!response.ok) {
      const message = (data && data.detail) || raw || response.statusText || "请求失败";
      const error = new Error(typeof message === "string" ? message : JSON.stringify(message));
      error.status = response.status;
      throw error;
    }
    return data;
  } catch (error) {
    if (error.name === "AbortError") {
      const timeoutError = new Error("请求超时，请重试");
      timeoutError.status = 0;
      throw timeoutError;
    }
    throw error;
  } finally {
    clearTimeout(timer);
  }
}

// ---------- v0.4 C：只读分享 / 审计面板 ----------

async function createShareLink() {
  if (!state.doc) return;
  try {
    const share = await api(`/api/docs/${state.doc.doc_id}/share`, { method: "POST" }, 30000);
    const url = `${location.origin}${share.share_url}`;
    try {
      await navigator.clipboard.writeText(url);
      toast(`分享链接已复制（只读，可撤销）：\n${url}`);
    } catch {
      window.prompt("只读分享链接（可随时撤销）：", url);
    }
  } catch (error) {
    toast(`创建分享失败：${error.message}`, "error");
  }
}

function renderAuditPanel(entries) {
  const overlay = document.createElement("div");
  overlay.className = "audit-overlay";
  overlay.innerHTML = `
    <div class="audit-panel" role="dialog" aria-label="操作审计日志">
      <header>
        <strong>操作审计（最近 ${entries.length} 条）</strong>
        <button class="btn tiny ghost" type="button" data-close>关闭</button>
      </header>
      <ul class="audit-list">
        ${entries.map((entry) => `
          <li class="${entry.ok ? "" : "is-failed"}">
            <span class="audit-at">${new Date(entry.at).toLocaleString()}</span>
            <span class="audit-action">${entry.action}</span>
            <span class="audit-summary">${(entry.summary || "").replace(/</g, "&lt;")}</span>
            <span class="audit-meta">${entry.op_count} 项 · ${entry.ok ? "成功" : `失败：${(entry.error || "").replace(/</g, "&lt;")}`}</span>
          </li>`).join("")}
      </ul>
    </div>`;
  overlay.addEventListener("click", (event) => {
    if (event.target === overlay || event.target.closest("[data-close]")) overlay.remove();
  });
  document.body.appendChild(overlay);
}

async function openAuditPanel() {
  try {
    const data = await api("/api/audit?limit=50", {}, 30000);
    renderAuditPanel(data.entries || []);
  } catch (error) {
    toast(`读取审计日志失败：${error.message}`, "error");
  }
}

// v0.6 #1：渲染验证闭环——多模态模型「看」当前页渲染图（溢出/乱码/塌版/对比度）
async function runVisionCheck() {
  if (!state.doc) return;
  const slide = state.slideIndex;
  setStatus(`视觉自检中（第 ${slide + 1} 页）…`);
  appendChatElement(
    `<div class="chat-msg system"><div class="chat-bubble"><div class="chat-text">👁 正在自检第 ${slide + 1} 页渲染图…</div></div></div>`
  );
  try {
    const data = await api(`/api/docs/${state.doc.doc_id}/vision-check?slides=${slide}`, {}, 240000);
    const page = (data.pages || [])[0] || { issues: [] };
    const kindLabels = { overflow: "溢出", garbled: "乱码", layout: "塌版", contrast: "对比度", other: "其他" };
    const lines = (page.issues || []).map((issue) => {
      const label = kindLabels[issue.kind] || issue.kind;
      return `• [${label}] ${escapeHtml(issue.description)}${issue.suggestion ? `<br/>　→ 建议：${escapeHtml(issue.suggestion)}` : ""}`;
    });
    const body = page.ok
      ? `✅ 第 ${slide + 1} 页自检通过，未发现溢出/乱码/塌版问题。`
      : `第 ${slide + 1} 页发现 ${(page.issues || []).length} 处问题：<br/>${lines.join("<br/>")}`;
    appendChatElement(
      `<div class="chat-msg system"><div class="chat-bubble"><div class="chat-text">${body}</div><div class="chat-meta"><span>${escapeHtml(data.model || "")} · ${escapeHtml(data.version_id || "")}</span></div></div></div>`
    );
    setStatus(data.summary || "视觉自检完成");
  } catch (error) {
    appendChatElement(
      `<div class="chat-msg system"><div class="chat-bubble"><div class="chat-text">⚠️ 视觉自检失败：${escapeHtml(error.message)}</div></div></div>`
    );
    setStatus("视觉自检失败");
  }
}

// v0.6 #5：演示模式——渲染 PNG 全屏翻页 + 演讲者视图 + 排练计时（独立页面）
function openPresentMode() {
  if (!state.doc) return;
  window.open(`/api/docs/${state.doc.doc_id}/present`, "_blank");
}

// ---------- v0.7：文案改写 / 一致性检查 / 导出菜单 / 大纲新建 ----------

const REWRITE_MODE_LABELS = { polish: "润色", condense: "精简", expand: "扩写", proofread: "校对", translate: "翻译", notes: "讲稿" };

const EXPORT_ITEMS = [
  { key: "pdf", label: "PDF", path: "/export/pdf", open: "download" },
  { key: "images.zip", label: "图片 ZIP", path: "/export/images.zip", open: "download" },
  { key: "pdf-notes", label: "讲义 PDF", path: "/export/pdf-notes", open: "download" },
  { key: "outline", label: "大纲", path: "/export/outline", open: "download" },
  { key: "html", label: "HTML", path: "/export/html", open: "tab", separated: true },
  { key: "long-image.png", label: "长图", path: "/export/long-image.png", open: "download" },
  { key: "markdown", label: "Markdown", path: "/export/markdown", open: "download" },
];

function systemBubbleHtml(html) {
  return `<div class="chat-msg system"><div class="chat-bubble"><div class="chat-text">${html}</div></div></div>`;
}

// 把「正在…」占位气泡原位换成结果，一次操作在对话里只留一条
function replaceChatElement(node, html) {
  const host = document.createElement("div");
  host.innerHTML = String(html).trim();
  const next = host.firstElementChild;
  if (node && node.isConnected) {
    if (next) node.replaceWith(next);
    else node.remove();
  } else if (next) {
    appendChatElement(html);
  }
  scrollChatBottom();
}

function setFormError(node, message) {
  node.textContent = message || "";
  node.classList.toggle("is-hidden", !message);
}

// 对象 id 形如 s3_id7 / s0_id4_c1_2：前缀就是 0-based 页码
function slideFromObjectId(objectId) {
  const match = String(objectId ?? "").match(/^s(\d+)(?:_|$)/);
  return match ? Number(match[1]) : null;
}

function objectRefLabel(objectId) {
  const id = String(objectId ?? "");
  if (!id) return "";
  const slide = slideFromObjectId(id);
  return slide === null ? `${id}：` : `第 ${slide + 1} 页 · ${id}：`;
}

/* 文案（✨）：POST /rewrite → 待确认操作 */
let rewriteInFlight = false;

function updateRewriteForm() {
  const mode = dom.rewriteMode.value;
  dom.rewriteLangField.classList.toggle("is-hidden", mode !== "translate");
  dom.rewriteMinutesField.classList.toggle("is-hidden", mode !== "notes");
  dom.rewriteScopeHint.textContent = dom.rewriteWholeDeck.checked
    ? "范围：整份文稿"
    : `范围：仅第 ${state.slideIndex + 1} 页`;
}

function openRewriteDialog() {
  if (!state.doc || state.busy || state.streaming) return;
  dom.rewriteWholeDeck.checked = state.scope === "deck";
  setFormError(dom.rewriteError, "");
  updateRewriteForm();
  if (!dom.rewriteDialog.open) dom.rewriteDialog.showModal();
  dom.rewriteMode.focus();
}

function closeRewriteDialog() {
  if (dom.rewriteDialog.open) dom.rewriteDialog.close();
}

// 空值 / None 一律不进请求体（后端把缺省和 null 同义）
function rewriteRequestBody() {
  const mode = dom.rewriteMode.value;
  const wholeDeck = dom.rewriteWholeDeck.checked;
  const body = { mode, slides: wholeDeck ? null : [state.slideIndex] };
  const targetLang = dom.rewriteTargetLang.value.trim();
  if (targetLang) body.target_lang = targetLang;
  const tone = dom.rewriteTone.value.trim();
  if (tone) body.tone = tone;
  const minutes = Number(dom.rewriteMinutes.value);
  if (mode === "notes" && dom.rewriteMinutes.value !== "" && minutes > 0) body.total_minutes = minutes;
  return { body, mode, wholeDeck, targetLang };
}

async function submitRewrite(event) {
  event.preventDefault();
  if (!state.doc || state.busy || state.streaming || rewriteInFlight) return;
  if (!state.doc.ai_configured) {
    setFormError(dom.rewriteError, "后端还没有配置 AI key，无法改写文案。");
    return;
  }
  const { body, mode, wholeDeck, targetLang } = rewriteRequestBody();
  if (mode === "translate" && !targetLang) {
    setFormError(dom.rewriteError, "翻译需要先填写目标语言，例如：英文");
    dom.rewriteTargetLang.focus();
    return;
  }
  setFormError(dom.rewriteError, "");
  closeRewriteDialog();
  const docId = state.doc.doc_id;
  const modeLabel = REWRITE_MODE_LABELS[mode] || mode;
  const scopeLabel = wholeDeck ? "整份文稿" : `第 ${state.slideIndex + 1} 页`;
  switchTab("ai");
  setStatus(`文案${modeLabel}中（${scopeLabel}）…`);
  const progress = appendChatElement(systemBubbleHtml(`✨ 正在${modeLabel}${scopeLabel}的文案…`));
  rewriteInFlight = true;
  dom.rewriteSubmitBtn.disabled = true;
  dom.rewriteSubmitBtn.textContent = "AI 正在处理…";
  try {
    const data = await api(
      `/api/docs/${docId}/rewrite`,
      { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body) },
      300000
    );
    if (state.doc?.doc_id !== docId) return; // 用户中途切到了别的文稿
    const operations = Array.isArray(data.operations) ? data.operations : [];
    const label = data.label || modeLabel;
    if (operations.length) {
      const count = queueRemoteOperations(operations, data.base_version, "rewrite");
      // /apply 单批上限 100 条：后端截断时说明还剩多少，避免用户以为只改了这些
      const remaining = data.truncated ? Number(data.stats?.remaining) || 0 : 0;
      replaceChatElement(progress, rewriteResultHtml(label, count, data.skipped, remaining));
      setStatus(`文案（${label}）：建议修改 ${count} 处，待确认`);
    } else {
      replaceChatElement(progress, systemBubbleHtml("没有需要修改的文字"));
      setStatus("文案：没有需要修改的文字");
    }
  } catch (error) {
    if (state.doc?.doc_id === docId) {
      replaceChatElement(progress, systemBubbleHtml(`⚠️ 文案改写失败：${escapeHtml(error.message)}`));
    }
    setStatus("文案改写失败");
  } finally {
    rewriteInFlight = false;
    dom.rewriteSubmitBtn.disabled = false;
    dom.rewriteSubmitBtn.textContent = "生成修改建议";
  }
}

function rewriteResultHtml(label, count, skipped, remaining = 0) {
  const items = (Array.isArray(skipped) ? skipped : []).filter((item) => item && typeof item === "object");
  const list = items.length
    ? `<details class="chat-report-skip"><summary>${items.length} 处未改写，查看原因</summary><ul>${items
      .map((item) => `<li>${escapeHtml(objectRefLabel(item.id))}${escapeHtml(item.reason || "")}</li>`).join("")}</ul></details>`
    : "";
  const more = remaining > 0
    ? `<div class="chat-report-more">另有 ${remaining} 处建议未返回（单批最多 100 条），应用这一批后可再次生成。</div>`
    : "";
  return `<div class="chat-msg system report"><div class="chat-bubble"><div class="chat-text">✨ 文案（${escapeHtml(label)}）：建议修改 ${count} 处，已加入待确认</div>${list}${more}</div></div>`;
}

/* 一致性（🔍）：GET /consistency → 报告气泡；可修的进待确认 */
let consistencyInFlight = false;
let consistencyFixes = null;

async function runConsistencyCheck() {
  if (!state.doc || state.busy || state.streaming || consistencyInFlight) return;
  const docId = state.doc.doc_id;
  consistencyInFlight = true;
  dom.consistencyBtn.disabled = true;
  switchTab("ai");
  setStatus("正在检查全稿一致性…");
  const progress = appendChatElement(systemBubbleHtml("🔍 正在检查全稿一致性…"));
  try {
    const data = await api(`/api/docs/${docId}/consistency`, {}, 120000);
    if (state.doc?.doc_id !== docId) return;
    const issues = (Array.isArray(data.issues) ? data.issues : []).filter((issue) => issue && typeof issue === "object");
    const patches = Array.isArray(data.patches) ? data.patches : [];
    consistencyFixes = { docId, baseVersion: data.base_version, patches };
    replaceChatElement(progress, consistencyReportHtml(data.score, issues, patches));
    const score = Number(data.score);
    setStatus(
      `一致性得分 ${Number.isFinite(score) ? Math.round(score) : 0} · ${issues.length ? `${issues.length} 个问题` : "未发现问题"}`
    );
  } catch (error) {
    if (state.doc?.doc_id === docId) {
      replaceChatElement(progress, systemBubbleHtml(`⚠️ 一致性检查失败：${escapeHtml(error.message)}`));
    }
    setStatus("一致性检查失败");
  } finally {
    consistencyInFlight = false;
    dom.consistencyBtn.disabled = false;
  }
}

function consistencyReportHtml(score, issues, patches) {
  const value = Number(score);
  const rows = issues.map((issue) => {
    const warn = issue.severity !== "info";
    const firstObject = (Array.isArray(issue.objects) ? issue.objects : [])[0];
    const locate = firstObject
      ? `<button class="link-btn" type="button" data-locate="${escapeHtml(firstObject)}" title="跳到第一个出现的位置">定位</button>`
      : "";
    const chips = (Array.isArray(issue.variants) ? issue.variants : [])
      .filter((variant) => variant && typeof variant === "object")
      .map((variant) => `<span class="report-chip" title="${escapeHtml(variant.text || "")}">${escapeHtml(variant.text || "")} <b>×${Number(variant.count) || 0}</b></span>`)
      .join("");
    const suggestion = issue.suggestion || issue.suggested || "";
    return `
      <li class="report-item" data-severity="${warn ? "warn" : "info"}">
        <div class="report-title">
          <span class="report-mark ${warn ? "warn" : "info"}" role="img" aria-label="${warn ? "警告" : "提示"}">${warn ? "⚠" : "ℹ"}</span>
          <span>${escapeHtml(issue.title || issue.kind || "")}</span>
          ${locate}
        </div>
        ${chips ? `<div class="report-chips">${chips}</div>` : ""}
        ${suggestion ? `<div class="report-suggestion">${escapeHtml(suggestion)}</div>` : ""}
      </li>`;
  }).join("");
  const fixable = patches.length
    ? `<div class="report-actions"><button class="btn tiny primary" type="button" data-apply-fixes="1">应用自动修复（${patches.length} 处）</button></div>`
    : "";
  return `
    <div class="chat-msg system report"><div class="chat-bubble">
      <div class="report-head"><strong>🔍 一致性得分 ${Number.isFinite(value) ? Math.round(value) : 0}</strong><span>${issues.length ? `${issues.length} 个问题` : "未发现一致性问题"}</span></div>
      ${issues.length ? `<ul class="report-list">${rows}</ul>` : ""}
      ${fixable}
    </div></div>`;
}

function handleChatListClick(event) {
  if (event.target.closest("[data-apply-fixes]")) {
    applyConsistencyFixes();
    return;
  }
  const locateButton = event.target.closest("[data-locate]");
  if (locateButton) locateObjectId(locateButton.dataset.locate);
}

function applyConsistencyFixes() {
  if (!state.doc || state.busy || state.streaming || !consistencyFixes) return;
  const { docId, baseVersion, patches } = consistencyFixes;
  if (docId !== state.doc.doc_id) return;
  const count = queueRemoteOperations(patches, baseVersion, "consistency");
  if (count) setStatus(`一致性：${count} 处自动修复已加入待确认`);
}

function locateObjectId(objectId) {
  const id = String(objectId || "");
  if (documentObject(id)) {
    gotoObject(id, { flash: true });
    return;
  }
  // 对象已不在当前 objects 里：按 id 约定（s<页码>_…）至少跳到那一页
  const slide = slideFromObjectId(id);
  if (slide !== null) setSlide(slide);
}

/* 导出菜单：PDF / 图片 ZIP / 讲义 PDF / 大纲 + HTML / 长图 / Markdown */
function renderExportMenu() {
  dom.exportMenu.innerHTML = EXPORT_ITEMS.map((item) => `${item.separated ? '<div class="menu-sep" role="separator"></div>' : ""}
    <button class="menu-item" type="button" role="menuitem" data-export="${item.key}">${escapeHtml(item.label)}</button>`).join("");
}

function setExportMenuOpen(open) {
  dom.exportMenu.classList.toggle("is-hidden", !open);
  dom.exportBtn.setAttribute("aria-expanded", open ? "true" : "false");
}

function toggleExportMenu() {
  if (dom.exportBtn.disabled) return;
  setExportMenuOpen(dom.exportMenu.classList.contains("is-hidden"));
}

function runExport(key) {
  if (!state.doc) return;
  const item = EXPORT_ITEMS.find((entry) => entry.key === key);
  if (!item) return;
  const url = `/api/docs/${state.doc.doc_id}${item.path}`;
  if (item.open === "tab") {
    window.open(url, "_blank", "noopener");
    return;
  }
  // 同源 <a download>：文件名交给服务端的 Content-Disposition
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = "";
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  toast(`正在导出${item.label}，多页文稿可能需要几秒`);
}

function closeExportMenuOnOutsidePointer(event) {
  if (dom.exportMenu.classList.contains("is-hidden")) return;
  if (dom.exportBtn.contains(event.target) || dom.exportMenu.contains(event.target)) return;
  setExportMenuOpen(false);
}

function navigateExportMenu(event) {
  const items = Array.from(dom.exportMenu.querySelectorAll(".menu-item"));
  const key = event.key;
  if (key === "Escape" || key === "Tab") {
    event.preventDefault();
    setExportMenuOpen(false);
    if (key === "Escape") dom.exportBtn.focus();
    return;
  }
  if (!["ArrowDown", "ArrowUp", "Home", "End"].includes(key)) return;
  const index = items.indexOf(document.activeElement);
  let target = items[0] || null; // 焦点还在按钮上：任意方向键都进到第一项
  if (index >= 0) {
    if (key === "ArrowDown") target = items[(index + 1) % items.length];
    else if (key === "ArrowUp") target = items[(index - 1 + items.length) % items.length];
    else if (key === "End") target = items[items.length - 1];
  }
  if (!target) return;
  // 方向键只在菜单里移动焦点，不再触发画布翻页
  event.preventDefault();
  event.stopPropagation();
  target.focus();
}

/* 大纲新建（📝）：POST /api/docs/create-from-outline → 打开新文稿 */
let outlineSubmitting = false;

function openOutlineDialog() {
  if (state.busy || state.streaming) return;
  const template = state.doc ? (state.doc.title || state.doc.file_name) : "";
  const canTemplate = Boolean(state.doc);
  dom.outlineUseTemplate.disabled = !canTemplate;
  dom.outlineUseTemplate.checked = false;
  // 禁用态的 input 在部分浏览器不弹 title，提示同时挂在 label 上
  const hint = canTemplate
    ? `沿用「${template}」的母版、版式与配色`
    : "先打开一份文稿，才能沿用它的母版、版式与配色";
  dom.outlineUseTemplate.title = hint;
  dom.outlineTemplateField.title = hint;
  dom.outlineTemplateField.classList.toggle("is-disabled", !canTemplate);
  dom.outlineTemplateHint.textContent = canTemplate ? `当前文稿：${template}` : "未打开文稿：将使用默认模板";
  setFormError(dom.outlineError, "");
  if (!dom.outlineDialog.open) dom.outlineDialog.showModal();
  dom.outlineTitle.focus();
}

function closeOutlineDialog() {
  if (outlineSubmitting) return; // 生成中不让 Esc / 点遮罩关掉，否则报错无处可显示
  if (dom.outlineDialog.open) dom.outlineDialog.close();
}

async function submitOutline(event) {
  event.preventDefault();
  if (state.busy || state.streaming || outlineSubmitting) return;
  if (!dom.outlineText.value.trim()) {
    setFormError(dom.outlineError, "请先粘贴或输入 Markdown 大纲");
    dom.outlineText.focus();
    return;
  }
  const useTemplate = dom.outlineUseTemplate.checked && Boolean(state.doc);
  const form = new FormData();
  form.append("outline", dom.outlineText.value);
  const title = dom.outlineTitle.value.trim();
  if (title) form.append("title", title);
  if (useTemplate) form.append("template_doc_id", state.doc.doc_id);
  setFormError(dom.outlineError, "");
  outlineSubmitting = true;
  setBusy(true, "正在生成初稿", "按大纲建页，LibreOffice 正在渲染每一页预览…");
  dom.outlineSubmitBtn.disabled = true;
  dom.outlineSubmitBtn.textContent = "正在生成…";
  try {
    const data = await api("/api/docs/create-from-outline", { method: "POST", body: form }, 360000);
    dom.outlineDialog.close();
    const docId = data.doc_id;
    await openDocument(docId);
    if (docId && state.doc?.doc_id === docId) {
      toast(Number.isInteger(data.slide_count) ? `已生成 ${data.slide_count} 页初稿` : "已生成初稿", "success");
    }
  } catch (error) {
    setFormError(dom.outlineError, error.message || "生成失败，请重试");
  } finally {
    outlineSubmitting = false;
    setBusy(false);
    dom.outlineSubmitBtn.disabled = false;
    dom.outlineSubmitBtn.textContent = "生成初稿";
  }
}

function setBusy(show, title = "处理中", text = "请稍候…") {
  state.busy = show;
  if (show) {
    dom.busyTitle.textContent = title;
    dom.busyText.textContent = text;
    dom.busy.classList.remove("is-hidden");
  } else {
    dom.busy.classList.add("is-hidden");
    renderApplyBar();
  }
}

function toast(message, type = "") {
  const node = document.createElement("div");
  node.className = `toast ${type}`.trim();
  node.textContent = message;
  dom.toastStack.appendChild(node);
  setTimeout(() => {
    node.style.opacity = "0";
    node.style.transform = "translateY(4px)";
    node.style.transition = "opacity .2s, transform .2s";
    setTimeout(() => node.remove(), 220);
  }, type === "error" ? 5600 : 3800);
}

function setStatus(text, right) {
  if (text !== undefined) dom.statusText.textContent = text;
  if (right !== undefined) dom.statusRight.textContent = right;
}

function documentObject(shapeId) {
  if (!state.doc || !shapeId) return null;
  return state.doc.objects.find((obj) => obj.shape_id === shapeId) || null;
}

function currentSlideObjects() {
  if (!state.doc) return [];
  return state.doc.objects.filter((obj) => obj.slide_index === state.slideIndex);
}

function imageUrl(slideIndex, { thumb = false, versionId } = {}) {
  if (!state.doc) return "";
  const version = versionId || state.doc.version_id;
  return `${state.doc.image_url_base}/${slideIndex}/image?${thumb ? "thumb=1&" : ""}v=${encodeURIComponent(version)}`;
}

function showLanding() {
  dom.landing.classList.remove("is-hidden");
  dom.workspace.classList.add("is-hidden");
  dom.docMeta.classList.add("is-hidden");
  dom.backBtn.classList.add("is-hidden");
  dom.uploadBtn.classList.add("is-hidden");
  dom.historyBtn.classList.add("is-hidden");
  dom.downloadBtn.classList.add("is-hidden");
  dom.historyBtn.disabled = true;
  dom.downloadBtn.disabled = true;
  dom.exportBtn.disabled = true;
}

function showWorkspace() {
  dom.landing.classList.add("is-hidden");
  dom.workspace.classList.remove("is-hidden");
  dom.docMeta.classList.remove("is-hidden");
  dom.backBtn.classList.remove("is-hidden");
  dom.uploadBtn.classList.remove("is-hidden");
  dom.historyBtn.classList.remove("is-hidden");
  dom.downloadBtn.classList.remove("is-hidden");
  dom.historyBtn.disabled = false;
  dom.downloadBtn.disabled = false;
  dom.exportBtn.disabled = false;
  dom.shareBtn.classList.remove("is-hidden");
  dom.shareBtn.disabled = false;
}

/* landing + recent documents */
async function loadRecent() {
  try {
    const data = await api("/api/sessions", {}, 20000);
    renderSessions(data.sessions || []);
  } catch (error) {
    dom.recentList.innerHTML = `<div class="session-empty">无法读取会话：${escapeHtml(error.message)}</div>`;
  }
}

function messagePreview(session) {
  const last = session.last_message;
  if (!last) return "尚未开始对话，打开后可以直接改稿。";
  const prefix = last.role === "user" ? "你：" : last.role === "assistant" ? "AI：" : "";
  return `${prefix}${last.content || ""}`;
}

function renderSessions(sessions) {
  if (!sessions.length) {
    dom.recentList.innerHTML = `
      <div class="session-empty">
        <strong>还没有会话</strong>
        <p>上传一份 PPTX，开始你的第一次修改。</p>
      </div>`;
    return;
  }
  dom.recentList.innerHTML = sessions
    .map((session) => {
      const thumb = `/api/docs/${session.doc_id}/slides/0/image?thumb=1&v=${encodeURIComponent(session.version_id || "v0")}`;
      const title = session.title || session.file_name || "未命名会话";
      return `
        <div class="session-row">
          <button class="session-open" type="button" data-open="${session.doc_id}" aria-label="继续编辑 ${escapeHtml(title)}">
            <img class="session-thumb" loading="lazy" src="${thumb}" alt="">
            <span class="session-content">
              <span class="session-top">
                <span class="session-title">${escapeHtml(title)}</span>
                <span class="session-version">${escapeHtml(session.version_id || "v0")}</span>
              </span>
              <span class="session-last">${escapeHtml(messagePreview(session))}</span>
              <span class="session-meta">${session.slide_count} 页 · ${session.message_count || 0} 条记录 · ${escapeHtml(formatDate(session.updated_at))}</span>
            </span>
            <span class="session-arrow"><svg viewBox="0 0 24 24"><path d="m9 5 7 7-7 7"/></svg></span>
          </button>
          <button class="session-del" type="button" data-delete="${session.doc_id}" data-title="${escapeHtml(title)}" title="删除会话" aria-label="删除会话">
            <svg viewBox="0 0 24 24"><path d="M4 7h16M9 7V4h6v3m-8 0 1 13h8l1-13"/></svg>
          </button>
        </div>`;
    })
    .join("") + '<div class="session-tip">每个会话都会保留对话、建议与版本，可随时回来继续。</div>';
}

async function deleteDocument(docId, title) {
  if (!window.confirm(`确定删除「${title}」？本地文件、会话记录和所有版本都会被移除。`)) return;
  try {
    await api(`/api/docs/${docId}`, { method: "DELETE" }, 30000);
    toast("会话已删除", "success");
    await loadRecent();
  } catch (error) {
    toast(error.message, "error");
  }
}

/* document lifecycle */
async function openDocument(docId) {
  if (state.streaming && state.streamController) state.streamController.abort();
  setBusy(true, "正在载入文档", "读取版本与渲染图…");
  try {
    const doc = await api(`/api/docs/${docId}`, {}, 60000);
    applyDocument(doc, { resetSlide: true, preserveSelection: false, clearPatches: true });
    showWorkspace();
    history.replaceState(null, "", `#doc=${docId}`);
    requestAnimationFrame(fitStage);
  } catch (error) {
    toast(error.message, "error");
    goHome();
  } finally {
    setBusy(false);
  }
}

function applyDocument(doc, options = {}) {
  const { resetSlide = false, preserveSelection = true, clearPatches = true } = options;
  const sameDoc = state.doc && state.doc.doc_id === doc.doc_id;
  const previousSlide = state.slideIndex;
  const previousSelected = state.selectedId;
  const wasPartial = Boolean(sameDoc && state.doc.render_partial);

  state.doc = doc;
  state.slideIndex = resetSlide || !sameDoc
    ? 0
    : clamp(previousSlide, 0, Math.max(0, doc.slide_count - 1));
  const selectedStillExists = preserveSelection && previousSelected
    && doc.objects.some((obj) => obj.shape_id === previousSelected && obj.slide_index === state.slideIndex);
  state.selectedId = selectedStillExists ? previousSelected : null;
  state.stageFitted = false;
  if (clearPatches) {
    state.patches = [];
    state.patchesStale = false;
    setNotice("");
  }
  const lastTrace = [...(doc.messages || [])]
    .reverse()
    .find((message) => Array.isArray(message.trace))?.trace;
  state.lastTrace = lastTrace || [];
  renderChrome();
  renderThumbs();
  renderStage();
  renderPatchList();
  renderInspector();
  renderChat();
  renderMessages();
  if (clearPatches) restorePendingOperations();
  updateThumbsActive();
  updateStatus();
  // 本版渲染超时、画布上是上一版的旧页图：刚进入这个状态时当场说一声（状态栏随后常驻）
  if (doc.render_partial && !wasPartial) {
    toast("渲染超时：修改已保存，预览暂为上一版画面，下次保存后自动更新", "error");
  }
  requestAnimationFrame(fitStage);
}

function restorePendingOperations() {
  if (state.streaming || state.patches.length || !state.doc) return;
  // server-computed pending ops survive message trimming — prefer them
  const pending = state.doc.pending_operations;
  if (pending && Array.isArray(pending.operations) && pending.operations.length) {
    state.patches = pending.operations.map((operation) => ({
      ...operation,
      uiState: "accepted",
      message_id: pending.message_id || null,
    }));
    const baseVersion = Number.isInteger(pending.base_version)
      ? pending.base_version
      : state.doc.version;
    state.patchesStale = baseVersion !== state.doc.version;
    renderPatchList();
    if (state.patchesStale) setNotice("待确认操作基于旧版本，请重新生成后再应用。", "error");
    return;
  }
  if (pending) return; // server says nothing pending — trust it
  const messages = state.doc.messages || [];
  for (let index = messages.length - 1; index >= 0; index -= 1) {
    const message = messages[index];
    if (message.role !== "assistant") continue;
    const operations = Array.isArray(message.operations) ? message.operations : [];
    if (!operations.length) continue;
    if (message.applied_version) return;
    if (messages.slice(index + 1).some((later) => later.kind === "apply")) return;
    if (messages.length - 1 - index > 4) return;
    // ops already applied through a partial apply must not be offered again
    const appliedIds = new Set(
      (Array.isArray(message.partial_applies) ? message.partial_applies : [])
        .flatMap((apply) => (Array.isArray(apply.applied_shape_ids) ? apply.applied_shape_ids : []))
    );
    const remaining = operations.filter(
      (operation) => !operation.shape_id || !appliedIds.has(String(operation.shape_id))
    );
    if (!remaining.length) return;
    state.patches = remaining.map((operation) => ({
      ...operation,
      uiState: "accepted",
      message_id: message.id || null,
    }));
    const baseVersion = Number.isInteger(message.base_version)
      ? message.base_version
      : Number.isInteger(message.version)
        ? message.version
        : state.doc.version;
    state.patchesStale = baseVersion !== state.doc.version;
    renderPatchList();
    if (state.patchesStale) setNotice("待确认操作基于旧版本，请重新生成后再应用。", "error");
    return;
  }
}

function goHome() {
  if (state.streaming && state.streamController) state.streamController.abort();
  if (state.inline) closeInline(false);
  state.doc = null;
  state.selectedId = null;
  state.patches = [];
  state.patchesStale = false;
  state.lastTrace = [];
  if (dom.sessionDialog.open) dom.sessionDialog.close();
  closeRewriteDialog();
  closeOutlineDialog();
  history.replaceState(null, "", location.pathname + location.search);
  dom.slideImage.removeAttribute("src");
  dom.slideImage.dataset.url = "";
  dom.overlay.innerHTML = "";
  dom.recentList.innerHTML = '<div class="session-empty">正在读取会话…</div>';
  showLanding();
  loadRecent();
}

function renderChrome() {
  if (!state.doc) return;
  dom.docName.textContent = state.doc.title || state.doc.file_name;
  dom.docName.title = state.doc.file_name || "";
  dom.docVersion.textContent = state.doc.version_id;
  dom.slideCount.textContent = String(state.doc.slide_count);
  dom.aiBadge.textContent = state.doc.ai_configured ? (state.doc.ai_model || "AI") : "AI 未配置";
  dom.aiBadge.classList.toggle("warn", !state.doc.ai_configured);
  dom.slideLabel.textContent = `${state.slideIndex + 1} / ${state.doc.slide_count}`;
  dom.prevBtn.disabled = state.slideIndex <= 0;
  dom.nextBtn.disabled = state.slideIndex >= state.doc.slide_count - 1;
  updateScanButtonLabel();
}

function updateStatus() {
  if (!state.doc) return;
  const count = state.doc.objects.filter((obj) => obj.slide_index === state.slideIndex).length;
  // render_partial：本版渲染超时，预览降级为上一版页图 —— 换页/保存后提示仍在，直到下一次渲染成功
  const savedState = state.doc.render_partial
    ? "渲染超时，预览暂为上一版画面"
    : "所有修改直接写入原 PPTX";
  setStatus(
    `已保存 ${state.doc.version_id} · ${savedState}`,
    `第 ${state.slideIndex + 1} 页 · ${count} 个文本 · 共 ${state.doc.objects.length} 个`
  );
}

// v0.4 D19：大文档（>50 页）缩略图懒加载——进入视口才装入真实图片地址
const LAZY_THUMB_THRESHOLD = 50;
let thumbObserver = null;

function ensureThumbObserver() {
  if (thumbObserver || !("IntersectionObserver" in window)) return thumbObserver;
  thumbObserver = new IntersectionObserver(
    (entries) => {
      entries.forEach((entry) => {
        if (!entry.isIntersecting) return;
        const img = entry.target;
        thumbObserver.unobserve(img);
        const url = img.dataset.url;
        if (url && !img.dataset.loaded) {
          img.dataset.loaded = "1";
          img.src = url;
        }
      });
    },
    { root: dom.thumbs, rootMargin: "400px" }
  );
  return thumbObserver;
}

function loadThumbNow(img) {
  if (!img.dataset.loaded) {
    img.dataset.loaded = "1";
    if (img.dataset.url) img.src = img.dataset.url;
  }
}

function renderThumbs() {
  if (!state.doc) {
    dom.thumbs.innerHTML = "";
    return;
  }
  const lazy = state.doc.slide_count > LAZY_THUMB_THRESHOLD;
  const existing = dom.thumbs.querySelectorAll(".thumb");
  if (existing.length === state.doc.slide_count) {
    // same deck shape: patch image sources only — rebuilding the DOM would
    // re-download every thumbnail and re-attach listeners on each save
    existing.forEach((button) => {
      const index = Number(button.dataset.slide);
      const img = button.querySelector("img");
      if (!img) return;
      const url = imageUrl(index, { thumb: true });
      if (img.dataset.url !== url) {
        img.dataset.url = url;
        if (img.dataset.loaded) img.src = url; // 懒加载未触达的页等进入视口再取
      }
    });
    return;
  }
  const parts = [];
  for (let index = 0; index < state.doc.slide_count; index += 1) {
    const url = imageUrl(index, { thumb: true });
    const imgAttrs = lazy
      ? `loading="lazy" data-url="${url}"`
      : `loading="lazy" src="${url}" data-url="${url}" data-loaded="1"`;
    parts.push(`
      <button class="thumb" type="button" data-slide="${index}" aria-label="第 ${index + 1} 页">
        <span class="thumb-frame"><img ${imgAttrs} alt=""></span>
        <span class="thumb-num">${index + 1}</span>
      </button>`);
  }
  dom.thumbs.innerHTML = parts.join("");
  if (lazy) {
    const observer = ensureThumbObserver();
    dom.thumbs.querySelectorAll(".thumb-frame img").forEach((img) => {
      if (observer) observer.observe(img);
      else loadThumbNow(img); // 环境不支持 IntersectionObserver：直接加载
    });
  }
  dom.thumbs.querySelectorAll(".thumb").forEach((button) => {
    button.addEventListener("click", () => {
      // 画布切页 + 对话范围联动：点缩略图后「当前页」即该页
      setSlide(Number(button.dataset.slide));
      if (state.scope !== "current") setScope("current");
    });
  });
}

function updateThumbsActive() {
  dom.thumbs.querySelectorAll(".thumb").forEach((button) => {
    const active = Number(button.dataset.slide) === state.slideIndex;
    button.classList.toggle("is-active", active);
    button.setAttribute("aria-current", active ? "true" : "false");
  });
  const active = dom.thumbs.querySelector(".thumb.is-active");
  if (active) active.scrollIntoView({ block: "nearest" });
}

function setSlide(index, options = {}) {
  if (!state.doc) return;
  const next = clamp(Number(index), 0, state.doc.slide_count - 1);
  if (next === state.slideIndex && !options.force) {
    updateThumbsActive();
    return;
  }
  if (state.inline) closeInline(false);
  state.slideIndex = next;
  if (!options.keepSelection) state.selectedId = null;
  dom.slideLabel.textContent = `${state.slideIndex + 1} / ${state.doc.slide_count}`;
  dom.prevBtn.disabled = state.slideIndex <= 0;
  dom.nextBtn.disabled = state.slideIndex >= state.doc.slide_count - 1;
  updateThumbsActive();
  renderStage();
  renderInspector();
  updateStatus();
  updateScanButtonLabel();
}

function renderStage() {
  if (!state.doc) return;
  const url = imageUrl(state.slideIndex);
  if (dom.slideImage.dataset.url !== url) {
    dom.slideImage.dataset.url = url;
    dom.stageLoader.classList.remove("is-hidden");
    dom.slideImage.src = url;
  }
  renderOverlay();
  fitStage();
}

function renderOverlay() {
  dom.overlay.innerHTML = "";
  if (!state.doc) return;
  const size = state.doc.slide_size_emu || { width: 1, height: 1 };
  const width = Math.max(1, Number(size.width));
  const height = Math.max(1, Number(size.height));
  for (const obj of currentSlideObjects()) {
    const bbox = obj.bbox_emu || {};
    const box = document.createElement("div");
    box.className = "hit";
    if (obj.kind) box.classList.add(`hit-${obj.kind}`);
    if (obj.shape_id === state.selectedId) box.classList.add("is-selected");
    box.dataset.shapeId = obj.shape_id;
    box.style.left = `${(Number(bbox.x || 0) / width) * 100}%`;
    box.style.top = `${(Number(bbox.y || 0) / height) * 100}%`;
    box.style.width = `${(Number(bbox.w || 1) / width) * 100}%`;
    box.style.height = `${(Number(bbox.h || 1) / height) * 100}%`;
    box.title = obj.kind === "table_cell"
      ? `${obj.text || ""} · R${Number(obj.row) + 1}C${Number(obj.col) + 1}`
      : (obj.text || "");
    const tag = document.createElement("span");
    tag.className = "hit-tag";
    tag.textContent = obj.kind === "shape"
      ? (obj.prst || "形状")
      : (obj.font_size_pt
        ? `${Math.round(obj.font_size_pt)}pt`
        : `≈${Math.round(estimatedFontSize(obj))}pt`);
    box.append(tag);
    if (obj.resizable !== false) {
      const handle = document.createElement("span");
      handle.className = "hit-handle";
      handle.title = "拖动缩放";
      box.append(handle);
      handle.addEventListener("pointerdown", (event) => {
        event.stopPropagation();
        startBoxGesture(event, obj, box, "resize");
      });
    }
    if (obj.movable !== false) {
      box.addEventListener("pointerdown", (event) => startBoxGesture(event, obj, box, "move"));
    } else {
      box.addEventListener("pointerdown", (event) => {
        event.stopPropagation();
        setSelected(obj.shape_id, { switchToText: true });
      });
    }
    box.addEventListener("dblclick", (event) => {
      event.stopPropagation();
      event.preventDefault();
      openInlineEditor(obj, { draft: false });
    });
    dom.overlay.appendChild(box);
  }
}

function fitStage() {
  if (!state.doc || dom.workspace.classList.contains("is-hidden")) return;
  const size = state.doc.slide_size_emu || { width: 16, height: 9 };
  const ratio = Math.max(0.2, Number(size.width) / Math.max(1, Number(size.height)));
  const scrollRect = dom.stageScroll.getBoundingClientRect();
  const availableWidth = Math.max(280, scrollRect.width - 44);
  const availableHeight = Math.max(220, scrollRect.height - 44);
  const width = Math.min(availableWidth, availableHeight * ratio, 1440);
  dom.stage.style.width = `${Math.round(width)}px`;
}

function fitStageSoon() {
  requestAnimationFrame(fitStage);
}

function setSelected(shapeId, options = {}) {
  const { switchToText = true, flash = false } = options;
  state.selectedId = shapeId;
  dom.overlay.querySelectorAll(".hit").forEach((box) => {
    box.classList.toggle("is-selected", box.dataset.shapeId === shapeId);
  });
  if (switchToText && shapeId) switchTab("text");
  renderInspector();
  if (flash && shapeId) {
    const box = dom.overlay.querySelector(`.hit[data-shape-id="${shapeId}"]`);
    if (box) {
      box.classList.remove("is-flash");
      void box.offsetWidth;
      box.classList.add("is-flash");
      setTimeout(() => box.classList.remove("is-flash"), 1300);
    }
  }
}

function gotoObject(shapeId, options = {}) {
  const obj = documentObject(shapeId);
  if (!obj) {
    toast("这条建议对应的文本框已不存在，请重新生成建议", "error");
    return;
  }
  if (obj.slide_index !== state.slideIndex) {
    setSlide(obj.slide_index, { keepSelection: true });
  }
  setSelected(shapeId, { switchToText: false, flash: options.flash !== false });
}

function switchTab(tab) {
  const ai = tab === "ai";
  dom.tabAi.classList.toggle("is-active", ai);
  dom.tabText.classList.toggle("is-active", !ai);
  dom.aiPane.classList.toggle("is-hidden", !ai);
  dom.textPane.classList.toggle("is-hidden", ai);
  if (!ai) renderInspector();
}

function setNotice(text, type = "") {
  dom.aiNotice.className = `notice ${type}`.trim();
  dom.aiNotice.textContent = text || "";
  dom.aiNotice.classList.toggle("is-hidden", !text);
}

function updateScanButtonLabel() {
  if (!dom.chatHint) return;
  const suffix = state.scope === "current" ? `第 ${state.slideIndex + 1} 页` : "整份文稿";
  dom.chatHint.textContent = `范围：${suffix} · Enter 发送 · Shift+Enter 换行`;
  if (dom.chatInput) {
    dom.chatInput.placeholder = state.scope === "current"
      ? `描述第 ${state.slideIndex + 1} 页要怎么改，例如：把这段压成 3 个要点，其他页不动。`
      : "描述整份文稿要怎么改，例如：先检查全篇，统一术语和数字格式，再给出高价值修改。";
  }
}

function renderInspector() {
  const obj = documentObject(state.selectedId);
  if (!obj) {
    dom.noSelection.classList.remove("is-hidden");
    dom.inspector.classList.add("is-hidden");
    return;
  }
  dom.noSelection.classList.add("is-hidden");
  dom.inspector.classList.remove("is-hidden");
  const tableMeta = obj.kind === "table_cell" ? ` · R${Number(obj.row) + 1}C${Number(obj.col) + 1}` : "";
  dom.inspectPage.textContent = `第 ${obj.slide_index + 1} / ${state.doc.slide_count} 页${tableMeta}`;
  dom.inspectFont.textContent = `${obj.kind === "table_cell" ? "表格单元格" : "文本框"} · ${obj.font_name || "继承字体"} · ${obj.font_size_pt ? `${Math.round(obj.font_size_pt)}pt` : `≈${Math.round(estimatedFontSize(obj))}pt（继承）`}`;
  dom.inspectId.textContent = obj.shape_id;
  if (document.activeElement !== dom.textEditor || dom.textEditor.dataset.shapeId !== obj.shape_id) {
    dom.textEditor.value = obj.text || "";
  }
  dom.textEditor.dataset.shapeId = obj.shape_id;
  const bbox = obj.bbox_emu || {};
  dom.inspectGeo.innerHTML = `
    <div><span>X</span><strong>${emuToCm(bbox.x)} cm</strong></div>
    <div><span>Y</span><strong>${emuToCm(bbox.y)} cm</strong></div>
    <div><span>宽</span><strong>${emuToCm(bbox.w)} cm</strong></div>
    <div><span>高</span><strong>${emuToCm(bbox.h)} cm</strong></div>`;
  dom.fontSizeInput.value = Number(effectiveFontSize(obj)).toFixed(1);
  dom.boldToggle.checked = Boolean(obj.bold);
  dom.italicToggle.checked = Boolean(obj.italic);
  dom.alignSelect.value = String(effectiveAlignment(obj) || "LEFT").toUpperCase().replace("PP_ALIGN.", "");
  const color = String(obj.color || "").replace("#", "");
  dom.colorInput.value = /^[0-9a-fA-F]{6}$/.test(color) ? `#${color}` : "#1f2937";
  dom.deleteShapeBtn.textContent = obj.kind === "table_cell" ? "清空单元格" : "删除文本框";
  dom.deleteShapeBtn.disabled = obj.deletable === false;
}

async function saveSelectedText() {
  const obj = documentObject(state.selectedId);
  if (!obj) return;
  const value = dom.textEditor.value;
  if (!value.trim()) {
    if (obj.kind === "table_cell") {
      await runApply(
        [{
          action: "clear",
          slide_index: obj.slide_index,
          shape_id: obj.shape_id,
          before: obj.text,
          description: "清空表格单元格",
        }],
        "清空单元格",
        { successMessage: "单元格已清空" }
      );
      return;
    }
    toast("文本不能为空。如需移除，请使用「删除文本框」。", "error");
    dom.textEditor.focus();
    return;
  }
  if (value === obj.text) {
    toast("文本没有变化");
    return;
  }
  await runApply(
    [{
      action: "edit",
      slide_index: obj.slide_index,
      shape_id: obj.shape_id,
      before: obj.text,
      after: value,
      description: obj.kind === "table_cell" ? "手动修改表格单元格" : "手动修改文本",
    }],
    obj.kind === "table_cell" ? "修改单元格" : "手动改字",
    { successMessage: "文本已写入原 PPTX" }
  );
}

async function deleteSelectedShape() {
  const obj = documentObject(state.selectedId);
  if (!obj) return;
  if (obj.kind === "table_cell") {
    if (!window.confirm("清空这个单元格的文字？该操作会生成新版本，可在历史中恢复。")) return;
    await runApply(
      [{
        action: "clear",
        slide_index: obj.slide_index,
        shape_id: obj.shape_id,
        before: obj.text,
        description: "清空表格单元格",
      }],
      "清空单元格",
      { successMessage: "单元格已清空" }
    );
    return;
  }
  if (obj.deletable === false) {
    toast("分组内的文字不能删除，只能修改", "error");
    return;
  }
  if (!window.confirm("确定删除这个文本框？该操作会生成新版本，可在历史中恢复。")) return;
  await runApply(
    [{
      action: "delete_textbox",
      slide_index: obj.slide_index,
      shape_id: obj.shape_id,
      before: obj.text,
      after: "",
      description: "删除文本框",
    }],
    "删除文本框",
    { successMessage: "文本框已删除" }
  );
}

async function applySelectedStyle() {
  const obj = documentObject(state.selectedId);
  if (!obj) return;
  const fontValue = Number(dom.fontSizeInput.value);
  const style = {
    bold: dom.boldToggle.checked,
    italic: dom.italicToggle.checked,
    alignment: dom.alignSelect.value,
    color: dom.colorInput.value.replace("#", "").toUpperCase(),
  };
  if (Number.isFinite(fontValue) && fontValue >= 6) style.font_size_pt = fontValue;
  await runApply(
    [{
      action: "style",
      slide_index: obj.slide_index,
      shape_id: obj.shape_id,
      style,
      description: "精确调整文字样式",
    }],
    "调整样式",
    { successMessage: "样式已写入原 PPTX" }
  );
}

/* inline editor */
function draftBbox() {
  const size = state.doc.slide_size_emu || { width: 9144000, height: 5143500 };
  const width = Math.round(size.width * 0.8);
  const height = Math.round(size.height * 0.11);
  return {
    x: Math.round(size.width * 0.1),
    y: Math.round(size.height * 0.62),
    w: width,
    h: height,
  };
}

function estimatedFontSize(obj) {
  const size = state.doc?.slide_size_emu || { width: 1, height: 1 };
  const bbox = obj.bbox_emu || {};
  const heightPt = Number(bbox.h || 0) / 12700;
  const lines = Math.max(1, String(obj.text || "").split("\n").length);
  const topRatio = Number(bbox.y || 0) / Math.max(1, Number(size.height));
  if (topRatio < 0.2 && heightPt > 80) return clamp(heightPt * 0.3, 24, 54);
  return clamp((heightPt / lines) * 0.55, 10, 40);
}

function effectiveFontSize(obj) {
  return Number(obj.font_size_pt) || estimatedFontSize(obj);
}

function effectiveAlignment(obj) {
  if (obj.alignment) return obj.alignment;
  const size = state.doc?.slide_size_emu || { width: 1, height: 1 };
  const bbox = obj.bbox_emu || {};
  const left = Number(bbox.x || 0);
  const right = Number(size.width) - left - Number(bbox.w || 0);
  if (Math.abs(left - right) < Number(size.width) * 0.08) return "CENTER";
  return "LEFT";
}

function draftFontSize() {
  const body = currentSlideObjects()
    .filter((obj) => (obj.text || "").length > 8)
    .sort((a, b) => effectiveFontSize(b) - effectiveFontSize(a))[0];
  return body ? effectiveFontSize(body) : 20;
}

function closeInline(commit = false) {
  if (!state.inline) return;
  const session = state.inline;
  // Escape calls finish(false) directly (explicit cancel); this path is
  // navigation-away, where silently dropping typed text is a data loss
  if (!commit && !session.finished) {
    const changed = session.draft
      ? Boolean(session.textarea.value.trim())
      : session.textarea.value !== (session.obj?.text || "");
    if (changed && !window.confirm("有未保存的修改，确定放弃吗？")) return;
  }
  if (commit) session.finish(true);
  else session.finish(false);
}

function openInlineEditor(obj, options = {}) {
  const draft = Boolean(options.draft);
  if (!state.doc || state.busy) return;
  if (state.inline) closeInline(false);

  const stageWidth = dom.slideImage.clientWidth || dom.stage.clientWidth;
  const stageHeight = dom.slideImage.clientHeight || dom.stage.clientHeight;
  if (!stageWidth || !stageHeight) {
    toast("预览图还未加载完成，请稍后再试", "error");
    return;
  }
  const size = state.doc.slide_size_emu || { width: 9144000, height: 5143500 };
  const bbox = draft ? draftBbox() : obj.bbox_emu;
  const pxPerEmuX = stageWidth / Math.max(1, size.width);
  const pxPerEmuY = stageHeight / Math.max(1, size.height);
  const fontPt = draft ? draftFontSize() : effectiveFontSize(obj);
  const fontPx = clamp(fontPt * (stageHeight / (Number(size.height) / 12700)), 8, 120);
  const left = clamp(Number(bbox.x) * pxPerEmuX, 0, stageWidth - 60);
  const top = clamp(Number(bbox.y) * pxPerEmuY, 0, stageHeight - 28);
  const width = clamp(Number(bbox.w) * pxPerEmuX, 80, stageWidth - left);
  const height = clamp(Math.max(Number(bbox.h) * pxPerEmuY, fontPx * 1.45), 28, stageHeight - top);

  const textarea = document.createElement("textarea");
  textarea.className = "inline-editor";
  textarea.value = draft ? "" : (obj.text || "");
  textarea.placeholder = draft ? "输入新文本框内容，Ctrl+Enter 保存" : "";
  textarea.spellcheck = false;
  textarea.style.left = `${Math.round(left)}px`;
  textarea.style.top = `${Math.round(top)}px`;
  textarea.style.width = `${Math.round(width)}px`;
  textarea.style.height = `${Math.round(height)}px`;
  textarea.style.fontSize = `${fontPx.toFixed(1)}px`;
  textarea.style.textAlign = alignmentToCss(effectiveAlignment(obj));
  textarea.style.fontWeight = obj.bold ? "700" : "400";
  textarea.style.fontStyle = obj.italic ? "italic" : "normal";

  const session = { obj, textarea, draft, finished: false };
  session.finish = async (commit) => {
    if (session.finished) return;
    session.finished = true;
    const value = textarea.value;
    textarea.remove();
    if (state.inline === session) state.inline = null;
    if (!commit) return;
    if (draft && !value.trim()) return;
    if (!draft && value === (obj.text || "")) return;
    if (!draft && !value.trim() && obj.kind !== "table_cell") {
      toast("文本不能为空。如需移除，请使用「删除文本框」。", "error");
      return;
    }

    let patch;
    if (draft) {
      patch = {
        action: "add_textbox",
        slide_index: state.slideIndex,
        after: value,
        description: "新增文本框",
        payload: {
          bbox_emu: bbox,
          text: value,
          font_size_pt: fontPt,
          alignment: "LEFT",
        },
      };
    } else if (obj.kind === "table_cell" && !value.trim()) {
      patch = {
        action: "clear",
        slide_index: obj.slide_index,
        shape_id: obj.shape_id,
        before: obj.text,
        description: "清空表格单元格",
      };
    } else {
      patch = {
        action: "edit",
        slide_index: obj.slide_index,
        shape_id: obj.shape_id,
        before: obj.text,
        after: value,
        description: obj.kind === "table_cell" ? "原位修改表格单元格" : "原位修改文本",
      };
    }
    const slideIndex = state.slideIndex;
    const previousIds = new Set(state.doc.objects.map((item) => item.shape_id));
    const doc = await runApply(
      [patch],
      draft ? "新增文本框" : (obj.kind === "table_cell" ? "修改单元格" : "原位改字"),
      { successMessage: draft ? "文本框已添加" : "文本已写入原 PPTX" }
    );
    if (doc && draft) {
      const added = doc.objects
        .filter((item) => item.slide_index === slideIndex && !previousIds.has(item.shape_id))
        .sort((a, b) => Number(b.shape_index || 0) - Number(a.shape_index || 0))[0];
      if (added) {
        state.selectedId = added.shape_id;
        setSelected(added.shape_id, { switchToText: true, flash: true });
        renderInspector();
      }
    }
  };

  textarea.addEventListener("blur", () => { void session.finish(true); });
  textarea.addEventListener("pointerdown", (event) => event.stopPropagation());
  textarea.addEventListener("keydown", (event) => {
    event.stopPropagation();
    if (event.key === "Escape") {
      event.preventDefault();
      void session.finish(false);
    } else if ((event.metaKey || event.ctrlKey) && event.key === "Enter") {
      event.preventDefault();
      void session.finish(true);
    }
  });

  state.inline = session;
  dom.overlay.appendChild(textarea);
  textarea.focus();
  if (!draft) textarea.select();
}

function alignmentToCss(alignment) {
  const value = String(alignment || "").toUpperCase();
  if (value.includes("CENTER")) return "center";
  if (value.includes("RIGHT")) return "right";
  if (value.includes("JUSTIFY")) return "justify";
  return "left";
}

function startDraftTextbox() {
  if (!state.doc || state.busy) return;
  if (state.inline) closeInline(false);
  switchTab("text");
  openInlineEditor(
    {
      shape_id: "__draft__",
      slide_index: state.slideIndex,
      text: "",
      bbox_emu: draftBbox(),
      font_size_pt: draftFontSize(),
      alignment: "LEFT",
    },
    { draft: true }
  );
}

/* drag / resize */
function startBoxGesture(event, obj, box, mode) {
  if (event.button !== undefined && event.button !== 0) return;
  if (state.busy) return;
  event.preventDefault();
  event.stopPropagation();
  if (state.inline) closeInline(false);
  setSelected(obj.shape_id, { switchToText: true });

  const stageWidth = dom.slideImage.clientWidth || dom.stage.clientWidth;
  const stageHeight = dom.slideImage.clientHeight || dom.stage.clientHeight;
  if (!stageWidth || !stageHeight) return;
  const size = state.doc.slide_size_emu || { width: 9144000, height: 5143500 };
  const bbox = obj.bbox_emu || {};
  const orig = {
    left: Number(bbox.x) / size.width * stageWidth,
    top: Number(bbox.y) / size.height * stageHeight,
    width: Number(bbox.w) / size.width * stageWidth,
    height: Number(bbox.h) / size.height * stageHeight,
  };
  const startX = event.clientX;
  const startY = event.clientY;
  const current = { ...orig };
  let moved = false;
  const previousUserSelect = document.body.style.userSelect;
  document.body.style.userSelect = "none";
  box.style.cursor = mode === "resize" ? "nwse-resize" : "grabbing";

  const onMove = (moveEvent) => {
    const dx = moveEvent.clientX - startX;
    const dy = moveEvent.clientY - startY;
    if (Math.abs(dx) + Math.abs(dy) > 6) moved = true;
    if (mode === "move") {
      current.left = clamp(orig.left + dx, 0, stageWidth - orig.width);
      current.top = clamp(orig.top + dy, 0, stageHeight - orig.height);
      box.style.left = `${current.left}px`;
      box.style.top = `${current.top}px`;
    } else {
      // clamp the on-screen box to the same min size the commit enforces, so
      // the re-rendered overlay doesn't jump bigger than what was positioned
      const minPxW = Math.max(6, MIN_TEXT_EMU * stageWidth / Math.max(1, size.width));
      const minPxH = Math.max(6, MIN_TEXT_EMU * stageHeight / Math.max(1, size.height));
      current.width = clamp(orig.width + dx, minPxW, stageWidth - orig.left);
      current.height = clamp(orig.height + dy, minPxH, stageHeight - orig.top);
      box.style.width = `${current.width}px`;
      box.style.height = `${current.height}px`;
    }
  };

  const onUp = () => {
    window.removeEventListener("pointermove", onMove);
    window.removeEventListener("pointerup", onUp);
    window.removeEventListener("pointercancel", onUp);
    document.body.style.userSelect = previousUserSelect;
    box.style.cursor = "";
    if (!moved) return;
    const pxPerEmuX = Math.max(1, size.width) / stageWidth;
    const pxPerEmuY = Math.max(1, size.height) / stageHeight;
    const nextBbox = {
      x: Math.round(current.left * pxPerEmuX),
      y: Math.round(current.top * pxPerEmuY),
      w: Math.max(MIN_TEXT_EMU, Math.round(current.width * pxPerEmuX)),
      h: Math.max(MIN_TEXT_EMU, Math.round(current.height * pxPerEmuY)),
    };
    // ~20000 EMU (≈0.055 cm): stray 1px jitter must not trigger a full
    // LibreOffice re-render of every page
    const changed = ["x", "y", "w", "h"].some(
      (key) => Math.abs(Number(nextBbox[key]) - Number(bbox[key] || 0)) > 20000
    );
    if (!changed) return;
    const patch = {
      action: "edit",
      slide_index: obj.slide_index,
      shape_id: obj.shape_id,
      before: obj.text,
      description: mode === "move" ? "调整文本框位置" : "调整文本框大小",
      payload: { bbox_emu: nextBbox },
    };
    void runApply([patch], mode === "move" ? "移动文本框" : "缩放文本框", {
      successMessage: mode === "move" ? "位置已保存" : "尺寸已保存",
    }).then((doc) => {
      if (!doc) {
        renderOverlay();
        renderInspector();
      }
    });
  };

  window.addEventListener("pointermove", onMove);
  window.addEventListener("pointerup", onUp);
  window.addEventListener("pointercancel", onUp);
}

/* server write */
async function runApply(patches, label, options = {}) {
  if (!state.doc || state.busy) return null;
  const { successMessage, preserveSelection = true, assistantMessageId } = options;
  setBusy(
    true,
    "正在回写 PPTX",
    `应用 ${patches.length} 条修改，LibreOffice 正在重新渲染每一页…`
  );
  setStatus("正在保存并重新渲染…");
  try {
    const doc = await api(
      `/api/docs/${state.doc.doc_id}/apply`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          patches,
          label,
          base_version: state.doc.version,
          ...(assistantMessageId ? { assistant_message_id: assistantMessageId } : {}),
        }),
      },
      300000
    );
    applyDocument(doc, { preserveSelection, clearPatches: true });
    toast(successMessage || `已保存为 ${doc.version_id}`, "success");
    // 状态栏文案由 applyDocument → updateStatus 按 render_partial 决定（降级态要
    // 常驻提示），这里不再另写一份，否则会把「预览暂为上一版画面」当场盖掉
    return doc;
  } catch (error) {
    let recovered = false;
    if (error.status === 409) {
      try {
        const fresh = await api(`/api/docs/${state.doc.doc_id}`, {}, 60000);
        applyDocument(fresh, { preserveSelection: true, clearPatches: true });
        toast("文档已在别处更新，已加载最新版本", "error");
        recovered = true;
      } catch {
        /* keep original error */
      }
    }
    if (!recovered) toast(error.message, "error");
    return null;
  } finally {
    setBusy(false);
  }
}

/* AI suggestions */
function diffPair(before, after) {
  const a = String(before ?? "");
  const b = String(after ?? "");
  if (a === b) return { before: escapeHtml(a), after: escapeHtml(b) };
  let start = 0;
  while (start < a.length && start < b.length && a[start] === b[start]) start += 1;
  let endA = a.length;
  let endB = b.length;
  while (endA > start && endB > start && a[endA - 1] === b[endB - 1]) {
    endA -= 1;
    endB -= 1;
  }
  const context = 84;
  const changeLimit = 280;
  const trim = (text) => text.length > changeLimit ? `${text.slice(0, changeLimit)}…` : text;
  const prefix = start > context ? `…${a.slice(start - context, start)}` : a.slice(0, start);
  const suffix = a.length - endA > context ? `${a.slice(endA, endA + context)}…` : a.slice(endA);
  const removed = trim(a.slice(start, endA));
  const inserted = trim(b.slice(start, endB));
  return {
    before: `${escapeHtml(prefix)}${removed ? `<span class="del">${escapeHtml(removed)}</span>` : ""}${escapeHtml(suffix)}`,
    after: `${escapeHtml(prefix)}${inserted ? `<span class="ins">${escapeHtml(inserted)}</span>` : ""}${escapeHtml(suffix)}`,
  };
}

function patchStateLabel(patch) {
  if (patch.uiState === "accepted") return "已接受";
  if (patch.uiState === "ignored") return "已忽略";
  return "待审阅";
}

function styleSummary(style) {
  if (!style || typeof style !== "object") return "";
  const parts = [];
  if (style.font_size_pt) parts.push(`${Number(style.font_size_pt)}pt`);
  if (style.bold) parts.push("加粗");
  if (style.italic) parts.push("斜体");
  if (style.color) parts.push(`#${style.color}`);
  if (style.alignment) parts.push(String(style.alignment).toLowerCase());
  return parts.join(" · ");
}

/* ---------- v0.7 operation cards：新操作 → 中文标题 + 一行人话 ----------
   纯函数，只读操作对象的字段（payload 优先，与后端 apply 的 {**patch, **payload} 一致），
   缺字段返回空串，由调用方回退到 op.description，绝不抛错。 */

const OP_CARD_TITLES = {
  set_shape_style: "形状样式",
  paragraph_format: "段落格式",
  set_text_fit: "文本适配",
  add_shape: "新增形状",
  add_line: "新增线条",
  group_objects: "组合",
  ungroup: "取消组合",
  edit_picture: "图片编辑",
  table_style: "表格样式",
  chart_from_table: "表格转图表",
  add_outline_slides: "大纲生成页面",
  set_sections: "分节",
  edit_notes: "讲稿",
};

function opSlideIndex(patch) {
  const raw = patch.slide_index;
  if (raw === null || raw === undefined || raw === "") return null;
  const index = Number(raw);
  return Number.isInteger(index) && index >= 0 ? index : null;
}

function opField(op, key) {
  const payload = opPayload(op);
  const value = payload[key] !== undefined ? payload[key] : op ? op[key] : undefined;
  return value === undefined || value === null ? undefined : value;
}

function opPayload(op) {
  return op && typeof op.payload === "object" && op.payload !== null ? op.payload : {};
}

function opNum(value, digits = 2) {
  if (value === undefined || value === null || value === "" || typeof value === "boolean") return "";
  const num = Number(value);
  return Number.isFinite(num) ? String(Number(num.toFixed(digits))) : "";
}

function opHexColor(value) {
  if (value === undefined || value === null || typeof value === "object") return "";
  let text = String(value).trim().replace(/^#/, "");
  if (/^[0-9a-fA-F]{3}$/.test(text)) text = text.split("").map((char) => char + char).join("");
  return /^[0-9a-fA-F]{6}$/.test(text) ? `#${text.toUpperCase()}` : "";
}

// 后端用占比（0.15），人看百分比（15）；已经写成 15 的不再乘 100
function opPercent(value) {
  if (value === undefined || value === null || value === "" || typeof value === "boolean") return "";
  const num = Number(value);
  if (!Number.isFinite(num) || num < 0) return "";
  return String(Math.round(num <= 1 ? num * 100 : num));
}

// true / "on" / 1 → 开；false / "off" / 0 / "none" → 关（word_wrap 的 "square" 即开）
function opOnOff(value) {
  if (value === undefined || value === null || value === "") return "";
  if (typeof value === "string") {
    const lower = value.trim().toLowerCase();
    if (["on", "true", "1", "yes", "square", "开"].includes(lower)) return "开";
    if (["off", "false", "0", "no", "none", "关"].includes(lower)) return "关";
    return "";
  }
  return value ? "开" : "关";
}

const NO_FILL_WORDS = ["none", "no_fill", "nofill", "transparent"];

function opFillLabel(fill) {
  if (fill === undefined || fill === null || fill === "") return "";
  if (typeof fill === "string") {
    const text = fill.trim();
    const lower = text.toLowerCase();
    if (NO_FILL_WORDS.includes(lower)) return "无填充";
    return opHexColor(text) ? `填充 ${opHexColor(text)}` : (text ? `主题色 ${text}` : "");
  }
  if (typeof fill !== "object") return "";
  if (fill.none === true) return "无填充";
  const type = String(fill.type || "").trim().toLowerCase();
  if (NO_FILL_WORDS.includes(type)) return "无填充";
  if (type.startsWith("grad")) {
    const stops = Array.isArray(fill.stops) ? fill.stops : [];
    return stops.length > 1 ? `渐变 ${stops.length} 色` : "渐变";
  }
  if (type === "scheme") return `主题色 ${fill.value || fill.scheme || fill.color || ""}`.trim();
  const color = opHexColor(fill.color || fill.value || fill.hex || fill.rgb);
  if (!color) return "";
  const alpha = Number(fill.alpha);
  return Number.isFinite(alpha) && alpha > 0 && alpha < 1 ? `填充 ${color} ${opPercent(alpha)}%` : `填充 ${color}`;
}

function opLineWidthPt(line) {
  if (opNum(line.width_pt, 1)) return opNum(line.width_pt, 1);
  return opNum(line.width_emu === undefined ? undefined : Number(line.width_emu) / 12700, 1);
}

function opLineLabel(line) {
  if (line === undefined || line === null || line === "") return "";
  if (line === false) return "无描边";
  if (typeof line === "string") {
    const lower = line.trim().toLowerCase();
    if (["none", "no_line", "transparent"].includes(lower)) return "无描边";
    return opHexColor(line) ? `描边 ${opHexColor(line)}` : "";
  }
  if (typeof line !== "object") return "";
  if (line.none === true) return "无描边";
  if (["none", "no_line", "transparent"].includes(String(line.type || "").trim().toLowerCase())) return "无描边";
  const color = opHexColor(line.color || line.value);
  const width = opLineWidthPt(line);
  if (!color && !width) return "";
  return ["描边", color, width ? `${width}pt` : ""].filter(Boolean).join(" ");
}

function opShadowLabel(shadow) {
  if (shadow === undefined || shadow === null || shadow === "") return "";
  let on;
  if (typeof shadow === "boolean") {
    on = shadow;
  } else if (typeof shadow === "string") {
    const lower = shadow.trim().toLowerCase();
    if (["on", "true", "1"].includes(lower)) on = true;
    else if (["off", "false", "0", "none"].includes(lower)) on = false;
  } else if (typeof shadow === "object") {
    if (shadow.on !== undefined) on = Boolean(shadow.on);
    else if (shadow.enabled !== undefined) on = Boolean(shadow.enabled);
    else if (shadow.type !== undefined) on = !["none", "off"].includes(String(shadow.type).toLowerCase());
  }
  return on === undefined ? "" : `阴影 ${on ? "开" : "关"}`;
}

function shapeStyleDetail(op) {
  const parts = [];
  const fill = opFillLabel(opField(op, "fill"));
  if (fill) parts.push(fill);
  const line = opLineLabel(opField(op, "line"));
  if (line) parts.push(line);
  const shadow = opShadowLabel(opField(op, "shadow"));
  if (shadow) parts.push(shadow);
  const radius = opPercent(opField(op, "corner_radius"));
  if (radius) parts.push(`圆角 ${radius}%`);
  const rotation = opNum(opField(op, "rotation"), 1);
  if (rotation) parts.push(`旋转 ${rotation}°`);
  if (opOnOff(opField(op, "flip_h")) === "开") parts.push("水平翻转");
  if (opOnOff(opField(op, "flip_v")) === "开") parts.push("垂直翻转");
  return parts.join("、");
}

function paragraphFormatDetail(op) {
  const parts = [];
  const spacing = opNum(opField(op, "line_spacing"));
  if (spacing) parts.push(`行距 ${spacing}`);
  const spacingPt = opNum(opField(op, "line_spacing_pt"), 1);
  if (spacingPt) parts.push(`固定行距 ${spacingPt}pt`);
  const before = opNum(opField(op, "space_before_pt"), 1);
  if (before) parts.push(`段前 ${before}pt`);
  const after = opNum(opField(op, "space_after_pt"), 1);
  if (after) parts.push(`段后 ${after}pt`);
  const bullet = opOnOff(opField(op, "bullet"));
  if (bullet) parts.push(`项目符号 ${bullet}`);
  const level = opNum(opField(op, "indent_level"), 0);
  if (level) parts.push(`缩进级别 ${level}`);
  const paragraphs = opField(op, "paragraphs");
  const numbers = (Array.isArray(paragraphs) ? paragraphs : [])
    .map((index) => Number(index) + 1)
    .filter((number) => Number.isInteger(number) && number >= 1);
  if (numbers.length) parts.push(`第 ${numbers.join("、")} 段`);
  else if (parts.length || paragraphs !== undefined) parts.push("全部段落");
  return parts.join("、");
}

const AUTOFIT_LABELS = {
  shrink: "自动缩字", normautofit: "自动缩字",
  resize: "随文字调整形状", spautofit: "随文字调整形状",
  none: "不自动调整", noautofit: "不自动调整",
};
const ANCHOR_LABELS = {
  top: "顶端对齐", t: "顶端对齐",
  middle: "垂直居中", center: "垂直居中", ctr: "垂直居中",
  bottom: "底端对齐", b: "底端对齐",
};

function textFitDetail(op) {
  const parts = [];
  const autofit = opField(op, "autofit");
  if (autofit !== undefined && autofit !== "") {
    const label = AUTOFIT_LABELS[String(autofit).trim().toLowerCase()];
    if (label) parts.push(label);
  }
  const wrap = opOnOff(opField(op, "word_wrap"));
  if (wrap) parts.push(`自动换行 ${wrap}`);
  const anchor = opField(op, "anchor");
  if (anchor) {
    const label = ANCHOR_LABELS[String(anchor).trim().toLowerCase()];
    if (label) parts.push(label);
  }
  const margins = opField(op, "margins_pt");
  if (margins && typeof margins === "object") {
    const items = [["top", "上"], ["bottom", "下"], ["left", "左"], ["right", "右"]]
      .map(([key, label]) => (opNum(margins[key]) ? `${label}${opNum(margins[key])}` : ""))
      .filter(Boolean);
    if (items.length) parts.push(`边距 ${items.join(" ")} pt`);
  }
  return parts.join("、");
}

function emuToCm1(value) {
  return (Number(value || 0) / 360000).toFixed(1);
}

const SHAPE_KIND_LABELS = {
  rect: "矩形", rectangle: "矩形", round_rect: "圆角矩形", rounded_rectangle: "圆角矩形",
  ellipse: "椭圆", oval: "椭圆", circle: "圆形", triangle: "三角形",
  right_arrow: "右箭头", left_arrow: "左箭头", up_arrow: "上箭头", down_arrow: "下箭头", arrow: "箭头",
  pentagon: "五边形", hexagon: "六边形", chevron: "V 形箭头", star: "星形", callout: "标注框", line: "线条",
};

function opClip(text, limit) {
  const value = String(text ?? "");
  return value.length > limit ? `${value.slice(0, limit)}…` : value;
}

function addShapeDetail(op) {
  const kind = String(opField(op, "kind") || "").trim();
  const kindLabel = SHAPE_KIND_LABELS[kind.toLowerCase()] || kind;
  const bbox = opField(op, "bbox_emu");
  const place = bbox && typeof bbox === "object"
    ? `x ${emuToCm1(bbox.x)} · y ${emuToCm1(bbox.y)} · 宽 ${emuToCm1(bbox.w)} × 高 ${emuToCm1(bbox.h)} cm`
    : "";
  const text = opClip(opField(op, "text"), 30);
  return [kindLabel && `${kindLabel}（${place}）`, text ? `文字：${text}` : ""].filter(Boolean).join("，");
}

function addLineDetail(op) {
  const hasEndpoints = ["x1_emu", "y1_emu", "x2_emu", "y2_emu"].some((key) => opField(op, key) !== undefined);
  let points = "";
  if (hasEndpoints) {
    const x1 = emuToCm1(opField(op, "x1_emu"));
    const y1 = emuToCm1(opField(op, "y1_emu"));
    const x2 = emuToCm1(opField(op, "x2_emu"));
    const y2 = emuToCm1(opField(op, "y2_emu"));
    points = `从 (${x1},${y1}) 到 (${x2},${y2}) cm`;
  } else {
    const bbox = opField(op, "bbox_emu");
    if (bbox && typeof bbox === "object") {
      points = `从 (${emuToCm1(bbox.x)},${emuToCm1(bbox.y)}) 到 (${emuToCm1(Number(bbox.x || 0) + Number(bbox.w || 0))},${emuToCm1(Number(bbox.y || 0) + Number(bbox.h || 0))}) cm`;
    }
  }
  const width = opNum(opField(op, "width_pt"), 1);
  return [points, width ? `线宽 ${width}pt` : ""].filter(Boolean).join("，");
}

function groupDetail(op) {
  const ids = opField(op, "shape_ids") || opField(op, "ids") || opField(op, "members");
  const count = Array.isArray(ids) ? ids.length : 0;
  return count ? `组合 ${count} 个对象` : "";
}

function pictureDetail(op) {
  const parts = [];
  const crop = opField(op, "crop");
  if (crop && typeof crop === "object") {
    const sides = [["left", "左"], ["right", "右"], ["top", "上"], ["bottom", "下"]]
      .map(([key, label]) => (opPercent(crop[key]) ? `${label}${opPercent(crop[key])}%` : ""))
      .filter(Boolean);
    if (sides.length) parts.push(`裁剪 ${sides.join(" ")}`);
  }
  const rounded = opPercent(opField(op, "rounded"));
  if (rounded) parts.push(`圆角 ${rounded}%`);
  const border = opLineLabel(opField(op, "border"));
  if (border) parts.push(border.replace(/^描边/, "边框"));
  if (opOnOff(opField(op, "reset")) === "开") parts.push("还原裁剪与边框");
  return parts.join("、");
}

const TABLE_PRESET_LABELS = {
  header_band: "表头+隔行底纹", header_only: "仅表头", plain_grid: "简洁网格",
  zebra: "斑马纹", minimal: "极简", dark_header: "深色表头",
};
const TABLE_OVERRIDE_LABELS = {
  header_fill: "表头填充", header_text_color: "表头文字颜色", body_fill: "表体填充", band_fill: "斑马纹填充",
  band: "斑马纹", bold_header: "表头加粗", border: "边框", first_row: "首行强调", first_col: "首列强调",
  header_bottom_border: "表头下边线",
};

function tableStyleDetail(op) {
  const parts = [];
  const preset = opField(op, "preset");
  if (preset !== undefined && preset !== "") {
    parts.push(TABLE_PRESET_LABELS[String(preset)] || String(preset));
  }
  const payload = opPayload(op);
  Object.keys(TABLE_OVERRIDE_LABELS).forEach((key) => {
    if (payload[key] !== undefined && payload[key] !== null) parts.push(TABLE_OVERRIDE_LABELS[key]);
  });
  return parts.join(" · ");
}

const CHART_TYPE_LABELS = {
  column: "柱形图", bar: "柱形图", bar_v: "柱形图", bar_chart: "柱形图",
  bar_h: "条形图", bar_horizontal: "条形图",
  line: "折线图", line_chart: "折线图", pie: "饼图", pie_chart: "饼图",
  area: "面积图", area_chart: "面积图", doughnut: "环形图", donut: "环形图",
};
const CHART_POSITION_LABELS = { right: "右侧", below: "下方", replace: "替换表格" };

function chartFromTableDetail(op) {
  const type = opField(op, "chart_type");
  const position = opField(op, "position");
  const typeLabel = type !== undefined && type !== ""
    ? (CHART_TYPE_LABELS[String(type).trim().toLowerCase()] || String(type))
    : "";
  const positionLabel = position !== undefined && position !== ""
    ? (CHART_POSITION_LABELS[String(position).trim().toLowerCase()] || String(position))
    : "";
  return [typeLabel, positionLabel && `位置 ${positionLabel}`].filter(Boolean).join(" · ");
}

// 一个 # / ## 标题一页；### 及更深是页内层级，代码围栏里的 # 不算
function countOutlinePages(outline) {
  let fenced = false;
  let count = 0;
  String(outline ?? "").split(/\r?\n/).forEach((line) => {
    if (/^[ \t]*(```|~~~)/.test(line)) {
      fenced = !fenced;
      return;
    }
    if (!fenced && /^[ \t]*#{1,2}(?!#)[ \t]*\S/.test(line)) count += 1;
  });
  return count;
}

function outlineSlidesDetail(op) {
  const count = countOutlinePages(opField(op, "outline"));
  const afterSlide = opField(op, "after_slide");
  if (!count && afterSlide === undefined) return "";
  const parts = [];
  if (count) parts.push(`新增 ${count} 页`);
  parts.push(afterSlide !== undefined && Number.isInteger(Number(afterSlide))
    ? `插在第 ${Number(afterSlide) + 1} 页后`
    : "追加到末尾");
  return parts.join(" · ");
}

function sectionsDetail(op) {
  const sections = opField(op, "sections");
  if (!Array.isArray(sections)) return "";
  return sections
    .filter((section) => section && typeof section === "object")
    .map((section) => {
      const name = section.name || section.title || "";
      const pages = Array.isArray(section.pages) ? section.pages.join(",") : section.pages;
      return `${name}：${pages === undefined || pages === null ? "" : pages}`;
    })
    .join("；");
}

function notesDetail(op) {
  const text = opField(op, "text") ?? opField(op, "after");
  return text === undefined ? "" : String(text);
}

// 有标题的新操作：标题进卡片头，正文是一行人话；拼不出来就回退到 op.description
function operationCardBody(patch, detail) {
  const text = detail || String(patch.description || "");
  return text ? `<div class="patch-text after">${escapeHtml(text)}</div>` : "";
}

function operationCardTitle(patch, action) {
  if (action === "replace_image" && opOnOff(opField(patch, "all_occurrences")) === "开") return "全稿替换图片";
  return OP_CARD_TITLES[action] || "";
}

function renderPatchList() {
  dom.patchCount.textContent = String(state.patches.length);
  if (!state.patches.length) {
    dom.patchList.innerHTML = `
      <div class="empty-soft">
        <span class="empty-mark">✦</span>
        <p>暂无可应用的操作。</p>
      </div>`;
  } else {
    dom.patchList.innerHTML = state.patches.map((patch) => {
      const accepted = patch.uiState === "accepted";
      const ignored = patch.uiState === "ignored";
      const classes = ["patch-card"];
      if (accepted) classes.push("is-accepted");
      if (ignored) classes.push("is-ignored");
      if (state.patchesStale) classes.push("is-stale");
      const action = String(patch.action || "edit");
      const slideIndex = opSlideIndex(patch);
      // 全稿级操作（分节 / 大纲生成页面…）没有页码：不渲染「第NaN页」，也没有可定位的目标
      const locatable = slideIndex !== null || Boolean(patch.shape_id) || Boolean(opField(patch, "table_shape_id"));
      const slideLabel = slideIndex === null ? "全稿" : `第${slideIndex + 1}页`;
      const cardTitle = operationCardTitle(patch, action);
      let body = "";
      if (action === "style") {
        body = `<div class="patch-text after">样式：${escapeHtml(styleSummary(patch.style) || "未指定")}</div>
          <div class="patch-text before">${escapeHtml(patch.before || "（无原文）")}</div>`;
      } else if (action === "geometry") {
        const bbox = patch.bbox_emu || {};
        const loc = [`x ${emuToCm(bbox.x)} cm`, `y ${emuToCm(bbox.y)} cm`];
        if (bbox.w) loc.push(`宽 ${emuToCm(bbox.w)} cm`);
        if (bbox.h) loc.push(`高 ${emuToCm(bbox.h)} cm`);
        body = `<div class="patch-text after">精确调整：${escapeHtml(loc.join(" · "))}</div>`;
      } else if (action === "clear") {
        body = `<div class="patch-text before">${escapeHtml(patch.before || "（无原文）")}</div>
          <div class="patch-text after">（清空此文字）</div>`;
      } else if (action === "add_textbox") {
        const bbox = patch.bbox_emu || {};
        body = `<div class="patch-text after">新增文本框：${escapeHtml(patch.after || "")}</div>
          <div class="patch-text before">位置：x ${emuToCm(bbox.x)} cm · y ${emuToCm(bbox.y)} cm · ${emuToCm(bbox.w)} × ${emuToCm(bbox.h)} cm</div>`;
      } else if (action === "duplicate_slide") {
        const src = Number(patch.source_slide) + 1;
        const pos = Number(patch.position) + 1;
        body = `<div class="patch-text after">复制第 ${src} 页 → 插入为第 ${pos} 页</div>
          <div class="patch-text before">整页复制（文字、图片、表格、样式、备注全保留）</div>`;
      } else if (action === "add_slide") {
        const after = patch.after_slide;
        const where = after === null || after === undefined ? "加到末尾" : `插入到第 ${Number(after) + 1} 页之后`;
        body = `<div class="patch-text after">新增空白页（${where}）</div>`;
      } else if (action === "delete_slide") {
        body = `<div class="patch-text after">删除第 ${Number(patch.slide) + 1} 页</div>
          <div class="patch-text before">该页全部内容将随页面移除</div>`;
      } else if (action === "move_slide") {
        body = `<div class="patch-text after">第 ${Number(patch.slide) + 1} 页 → 移动到第 ${Number(patch.to) + 1} 页的位置</div>`;
      } else if (action === "set_shape_style") {
        body = operationCardBody(patch, shapeStyleDetail(patch));
      } else if (action === "paragraph_format") {
        body = operationCardBody(patch, paragraphFormatDetail(patch));
      } else if (action === "set_text_fit") {
        body = operationCardBody(patch, textFitDetail(patch));
      } else if (action === "add_shape") {
        body = operationCardBody(patch, addShapeDetail(patch));
      } else if (action === "add_line") {
        body = operationCardBody(patch, addLineDetail(patch));
      } else if (action === "group_objects") {
        body = operationCardBody(patch, groupDetail(patch));
      } else if (action === "ungroup") {
        body = operationCardBody(patch, "");
      } else if (action === "edit_picture") {
        body = operationCardBody(patch, pictureDetail(patch));
      } else if (action === "table_style") {
        body = operationCardBody(patch, tableStyleDetail(patch));
      } else if (action === "chart_from_table") {
        body = operationCardBody(patch, chartFromTableDetail(patch));
      } else if (action === "add_outline_slides") {
        body = operationCardBody(patch, outlineSlidesDetail(patch));
      } else if (action === "set_sections") {
        body = operationCardBody(patch, sectionsDetail(patch));
      } else if (action === "edit_notes") {
        body = operationCardBody(patch, notesDetail(patch));
      } else if (action === "replace_image" && cardTitle) {
        body = operationCardBody(patch, "所有相同图片一并替换");
      } else {
        const diff = diffPair(patch.before, patch.after);
        const afterHtml = action === "delete_textbox" ? "（将删除此文本框）" : diff.after;
        body = `<div class="patch-text before">${diff.before || "（原文为空）"}</div>
          <div class="patch-text after">${afterHtml}</div>`;
      }
      return `
        <article class="${classes.join(" ")}" data-id="${escapeHtml(patch.id)}">
          <div class="patch-top">
            ${locatable
              ? `<button class="patch-loc" type="button" data-action="locate" title="定位到对象">${slideLabel}</button>`
              : `<span class="patch-loc">${slideLabel}</span>`}
            <div class="patch-desc" title="${escapeHtml(patch.description || "")}">${escapeHtml(cardTitle || patch.description || "AI 操作")}</div>
            <span class="patch-state">${patchStateLabel(patch)}</span>
          </div>
          ${body}
          <div class="patch-actions">
            ${locatable ? '<button class="btn tiny ghost" type="button" data-action="locate">定位</button>' : ""}
            <button class="btn tiny ghost" type="button" data-action="ignore">${ignored ? "恢复" : "忽略"}</button>
            <button class="btn tiny ${accepted ? "ghost" : "primary"}" type="button" data-action="accept">${accepted ? "取消接受" : "接受"}</button>
          </div>
        </article>`;
    }).join("");
  }
  const allAccepted = state.patches.length > 0
    && state.patches.every((patch) => patch.uiState === "accepted");
  dom.acceptAllBtn.textContent = allAccepted ? "取消全选" : "全选";
  if (dom.chatPending) dom.chatPending.classList.toggle("is-hidden", state.patches.length === 0);
  renderApplyBar();
}

function chatTraceHtml(trace) {
  if (!Array.isArray(trace) || !trace.length) return "";
  return `<details class="chat-trace"><summary>执行轨迹 ${trace.length} 步</summary><div class="chat-trace-list">${trace.map((step) => `
    <div class="chat-trace-step"><b>${Number(step.step) || ""}</b><span>${escapeHtml(step.detail || step.action || "")}</span></div>`).join("")}</div></details>`;
}

function planListHtml(steps) {
  const items = (Array.isArray(steps) ? steps : [])
    .map((step) => String(step || "").trim())
    .filter(Boolean);
  if (!items.length) return "";
  return `<div class="plan-block"><div class="plan-head">我将：</div><ol class="plan-list">${items
    .map((step) => `<li>${escapeHtml(step)}</li>`).join("")}</ol></div>`;
}

function chatMessageHtml(message) {
  const role = message.role === "user" ? "user" : (message.role === "system" ? "system" : "assistant");
  const content = escapeHtml(message.content || "");
  if (role === "system") {
    return `<div class="chat-msg system"><div class="chat-bubble"><div class="chat-text">${content}</div><div class="chat-meta">${escapeHtml(formatDate(message.at))}</div></div></div>`;
  }
  const ops = Array.isArray(message.operations) ? message.operations : [];
  const tags = [];
  if (ops.length) tags.push(`<span class="chat-ops-badge">${message.applied_version ? "已执行" : "待确认"} ${ops.length} 项</span>`);
  if (message.applied_version) tags.push(`<span class="chat-tag">${escapeHtml(message.applied_version)}</span>`);
  if (message.scope) tags.push(`<span>${escapeHtml(message.scope)}</span>`);
  if (message.model) tags.push(`<span>${escapeHtml(message.model)}</span>`);
  const trace = chatTraceHtml(message.trace);
  const plan = role === "assistant" ? planListHtml(message.plan) : "";
  return `<div class="chat-msg ${role}"><div class="chat-avatar">${role === "user" ? "你" : "AI"}</div><div class="chat-bubble"><div class="chat-text">${content}</div>${plan}<div class="chat-meta">${tags.join("")}<span>${escapeHtml(formatDate(message.at))}</span></div>${trace}</div></div>`;
}

function renderChat() {
  if (!dom.chatList) return;
  const messages = state.doc?.messages || [];
  if (!messages.length) {
    dom.chatList.innerHTML = `
      <div class="chat-empty">
        <span class="empty-mark">✦</span>
        <strong>先看清，再动 PPT</strong>
        <p>告诉我页码和要改的内容。AI 会自己读页、定位表格单元格、提出精确操作；开启「自动执行」后会直接写入并生成版本。</p>
      </div>`;
    return;
  }
  dom.chatList.innerHTML = messages.map(chatMessageHtml).join("");
  dom.chatList.scrollTop = dom.chatList.scrollHeight;
}

function renderMessages() {
  if (!state.doc) {
    dom.messageList.innerHTML = '<div class="message-empty">还没有会话记录</div>';
    return;
  }
  const messages = (state.doc.messages || []).slice(-60);
  dom.sessionDialogMeta.textContent = `${state.doc.title || state.doc.file_name} · ${messages.length} 条记录`;
  if (!messages.length) {
    dom.messageList.innerHTML = '<div class="message-empty">还没有对话。向 AI 描述一次修改，或直接点选文字编辑。</div>';
    return;
  }
  const kindLabels = {
    request: "需求",
    suggest: "AI 建议",
    apply: "已保存",
    restore: "版本恢复",
  };
  dom.messageList.innerHTML = messages.map((message) => {
    const role = message.role === "user" ? "user" : message.role === "assistant" ? "assistant" : "system";
    const tag = kindLabels[message.kind];
    const meta = [];
    if (tag) meta.push(`<span class="message-tag">${escapeHtml(tag)}</span>`);
    if (message.patch_count) meta.push(`<span>${Number(message.patch_count)} 条建议</span>`);
    if (message.version) meta.push(`<span>${escapeHtml(message.version)}</span>`);
    if (message.mode === "react" || message.mode === "react+fallback") {
      meta.push(`<span>${message.mode === "react" ? "ReAct" : "ReAct + 回退"}</span>`);
    }
    if (Array.isArray(message.trace) && message.trace.length) {
      meta.push(`<span>${message.trace.length} 步</span>`);
    }
    return `
      <div class="message ${role}">
        <div class="message-text">${escapeHtml(message.content || "")}</div>
        <div class="message-meta">
          ${meta.join("")}
          <span>${escapeHtml(formatDate(message.at))}</span>
        </div>
      </div>`;
  }).join("");
  dom.messageList.scrollTop = dom.messageList.scrollHeight;
}

function openSessionLog() {
  if (!state.doc) return;
  renderMessages();
  if (!dom.sessionDialog.open) dom.sessionDialog.showModal();
}

function renderApplyBar() {
  const accepted = state.patches.filter((patch) => patch.uiState === "accepted");
  const visible = accepted.length > 0;
  dom.applyBar.classList.toggle("is-hidden", !visible);
  dom.acceptedCount.textContent = state.patchesStale
    ? "建议已过期，请重新生成"
    : `已接受 ${accepted.length} 条 · 将保存为新版本`;
  dom.applyBtn.disabled = !visible || state.patchesStale || state.busy;
}

function setScope(scope) {
  state.scope = scope === "deck" ? "deck" : "current";
  dom.scopeSegment.querySelectorAll("button").forEach((button) => {
    button.classList.toggle("is-active", button.dataset.scope === state.scope);
  });
  updateScanButtonLabel();
}

function scrollChatBottom() {
  if (dom.chatList) dom.chatList.scrollTop = dom.chatList.scrollHeight;
}

function appendChatElement(html) {
  dom.chatList.querySelector(".chat-empty")?.remove();
  const host = document.createElement("div");
  host.innerHTML = String(html).trim();
  const node = host.firstElementChild;
  if (node) {
    dom.chatList.appendChild(node);
    scrollChatBottom();
  }
  return node;
}

function partialThought(raw) {
  const match = String(raw || "").match(/"thought"\s*:\s*"((?:\\.|[^"\\])*)/);
  if (!match) return "";
  return match[1]
    .replace(/\\n/g, "\n")
    .replace(/\\"/g, '"')
    .replace(/\\\\/g, "\\")
    .slice(0, 800);
}

function toolLabel(action, args = {}) {
  if (action === "outline") return "读取整份大纲";
  if (action === "read_slides" || action === "read_slide" || action === "get_slides") {
    const list = Array.isArray(args.slide_indices) ? args.slide_indices : [args.slide_index];
    return `读取第 ${list.filter((v) => v !== undefined && v !== null).map((v) => Number(v) + 1).join("、") || "?"} 页`;
  }
  if (action === "search_text") return `搜索「${args.query || ""}」`;
  if (action === "read_table") return `读取表格 ${args.table_shape_id || ""}`;
  if (action === "inspect_shapes") return "查看对象细节";
  if (action === "plan") return "制定计划";
  if (action === "undo_last") return "撤销上一轮";
  if (action === "propose_operations") return `提交 ${Number(args.count || 0)} 项操作`;
  if (action === "finish") return "完成";
  return action || "执行工具";
}

function createLiveBubble() {
  const root = appendChatElement(`
    <div class="chat-msg assistant"><div class="chat-avatar">AI</div>
      <div class="chat-bubble chat-live">
        <div class="live-head"><span class="live-dot"></span><span class="live-head-text">AI 正在连接…</span></div>
        <div class="live-thought"></div>
        <div class="live-plan"></div>
        <div class="live-steps"></div>
        <div class="live-output"></div>
      </div>
    </div>`);
  if (!root) return null;
  return {
    root,
    head: root.querySelector(".live-head-text"),
    thought: root.querySelector(".live-thought"),
    plan: root.querySelector(".live-plan"),
    steps: root.querySelector(".live-steps"),
    output: root.querySelector(".live-output"),
    raw: "",
    step: 0,
    stepNodes: new Map(),
    ops: [],
  };
}

function addLiveStep(live, step, action, args) {
  if (!live) return;
  const row = document.createElement("div");
  row.className = "live-step";
  row.innerHTML = `<b>${Number(step) || ""}</b><span>${escapeHtml(toolLabel(action, args))}</span>`;
  live.steps.appendChild(row);
  live.stepNodes.set(Number(step), row.querySelector("span"));
  scrollChatBottom();
}

function handleChatEvent(event, data, live, doneRef) {
  if (!live) return;
  if (event === "start") {
    live.head.textContent = `AI 正在执行${data.model ? ` · ${data.model}` : ""}`;
  } else if (event === "step") {
    live.step = Number(data.step) || 0;
    live.raw = "";
    live.head.textContent = `第 ${live.step} 步 · 思考中…`;
  } else if (event === "token") {
    live.raw += String(data.text || "");
    const thought = partialThought(live.raw);
    if (thought) live.thought.textContent = thought;
  } else if (event === "thought") {
    live.thought.textContent = data.text || "";
  } else if (event === "plan") {
    // 多步计划：先把「我将：1… 2… 3…」亮出来，后面的 tool_call 行就是逐项执行
    live.plan.innerHTML = planListHtml(data.steps);
    live.head.textContent = "已制定计划 · 正在逐步执行…";
  } else if (event === "retry") {
    // 自愈重试：丢掉上一次尝试流出的半截 token，否则会和重试输出拼成一段乱码思考
    live.raw = "";
    live.head.textContent = `第 ${Number(data.step) || live.step} 步 · ${data.message || "AI 服务波动，自动重试一次"}`;
  } else if (event === "tool_call") {
    addLiveStep(live, data.step, data.action, data.args || {});
    live.head.textContent = `第 ${Number(data.step) || ""} 步 · ${toolLabel(data.action, data.args || {})}`;
  } else if (event === "tool_result") {
    const node = live.stepNodes.get(Number(data.step));
    if (node && data.detail) node.textContent = data.detail;
  } else if (event === "operations") {
    const ops = Array.isArray(data.operations) ? data.operations : [];
    live.ops.push(...ops);
    live.output.textContent = `已提交 ${ops.length} 项操作，等待收尾…`;
  } else if (event === "summary") {
    live.output.textContent = data.text || data.summary || "";
  } else if (event === "error") {
    live.output.textContent = `执行出错：${data.message || "未知错误"}`;
    live.output.style.color = "var(--red)";
  } else if (event === "applying") {
    live.head.textContent = "正在写回 PPTX…";
    live.output.textContent = `正在应用 ${data.count || 0} 项操作，LibreOffice 重新渲染中…`;
  } else if (event === "applied") {
    live.head.textContent = `已执行 · ${data.version_id || ""}`;
    live.output.textContent = `已写入 ${data.operation_count || 0} 项操作，保存为 ${data.version_id || "新版本"}。`;
  } else if (event === "apply_error") {
    live.output.textContent = `自动执行失败：${data.message || "未知错误"}。操作已保留，可手动确认。`;
    live.output.style.color = "var(--red)";
  } else if (event === "done") {
    doneRef.value = data;
    if (!live.output.textContent) live.output.textContent = data.reply || data.summary || "";
    live.head.textContent = data.applied ? "已完成并保存" : "已完成，等待确认";
  }
}

function parseSseChunk(chunk) {
  let event = "message";
  const dataLines = [];
  for (const rawLine of String(chunk).split("\n")) {
    const line = rawLine.replace(/\r$/, "");
    if (line.startsWith("event:")) event = line.slice(6).trim();
    else if (line.startsWith("data:")) dataLines.push(line.slice(5).trimStart());
  }
  if (!dataLines.length) return null;
  try {
    return { event, data: JSON.parse(dataLines.join("\n")) };
  } catch {
    return null;
  }
}

async function refreshChatMessages(docId) {
  const targetDocId = docId || state.doc?.doc_id;
  if (!targetDocId) return;
  const data = await api(`/api/docs/${targetDocId}/messages`, {}, 30000);
  if (state.doc?.doc_id !== targetDocId) return; // user switched docs mid-flight
  state.doc.messages = data.messages || [];
  state.doc.message_count = state.doc.messages.length;
  renderChat();
  renderMessages();
  if (!state.streaming) restorePendingOperations();
}

function showPendingOperations(operations, baseVersion, messageId) {
  const ops = Array.isArray(operations) ? operations : [];
  state.patches = ops.map((op) => ({
    ...op,
    uiState: "accepted",
    ...(messageId ? { message_id: messageId } : {}),
  }));
  // staleness must come from the version the ops were computed against, not
  // from whatever version the doc happens to be on when the stream ends
  state.patchesStale = Number.isInteger(baseVersion) && baseVersion !== state.doc.version;
  renderPatchList();
  dom.chatPending.classList.toggle("is-hidden", state.patches.length === 0);
  if (state.patchesStale) {
    setNotice("这组操作基于旧版本生成，请重新生成后再应用。", "error");
  }
  if (state.patches.length) {
    dom.chatPending.scrollTop = 0;
  }
}

// v0.7：/rewrite 与 /consistency 返回的操作对象走和聊天返回的操作同一条路——默认接受、
// 进待确认列表、审阅后 /apply。两点和聊天操作不同：
// - 服务端这两个端点不带 id，而卡片的接受/忽略靠 id 找回条目，缺了就在这里补一个；
// - 记下 origin，/apply 的 label 不能以「AI 改稿」开头——那个前缀会让后端去标记
//   聊天里最新的未应用 AI 消息，把这些操作当成它的。
function queueRemoteOperations(operations, baseVersion, origin) {
  const stamp = Date.now().toString(36);
  const ops = (Array.isArray(operations) ? operations : [])
    .filter((op) => op && typeof op === "object" && op.action)
    .map((op, index) => ({
      ...op,
      id: op.id === undefined || op.id === null || op.id === "" ? `${origin}-${stamp}-${index}` : String(op.id),
      origin,
    }));
  if (!ops.length) return 0;
  showPendingOperations(ops, baseVersion, null);
  switchTab("ai");
  return ops.length;
}

async function finalizeChat(done, slideIndex, docId) {
  const targetDocId = docId || state.doc?.doc_id;
  if (!targetDocId) return;
  if (done.undo) {
    // AI 调过 undo_last：服务端已经提交了回退版本，画布和版本号必须跟上 ——
    // 只刷新 messages 会让界面停在旧版本，下一次操作直接撞 409
    try {
      const doc = await api(`/api/docs/${targetDocId}`, {}, 90000);
      if (state.doc?.doc_id === targetDocId) {
        applyDocument(doc, { preserveSelection: false, clearPatches: true });
        toast(`AI 已撤销上一轮，当前为 ${done.undo.new_version || doc.version_id}`, "success");
      }
    } catch (error) {
      toast(`收尾失败：${error.message || error}`, "error");
    }
  }
  if (done.applied) {
    const doc = await api(`/api/docs/${targetDocId}`, {}, 90000);
    if (state.doc?.doc_id !== targetDocId) {
      toast(`AI 已执行并保存为 ${done.applied_version_id || doc.version_id}`, "success");
      return;
    }
    const selected = state.selectedId;
    applyDocument(doc, { preserveSelection: Boolean(selected), clearPatches: true });
    const touched = (done.operations || [])
      .map((operation) => Number(operation.slide_index))
      .filter((index) => Number.isInteger(index) && index >= 0);
    const target = touched.length ? touched[0] : slideIndex;
    if (state.slideIndex !== target) setSlide(target, { keepSelection: true });
    state.patches = [];
    dom.chatPending.classList.add("is-hidden");
    toast(`AI 已执行并保存为 ${done.applied_version_id || doc.version_id}`, "success");
    setNotice(`已自动执行 ${(done.operations || []).length} 项操作 · ${done.reply || done.summary || ""}`, "success");
    return;
  }
  try {
    await refreshChatMessages(targetDocId);
  } catch (error) {
    if (done.assistant && state.doc?.doc_id === targetDocId) {
      state.doc.messages = [...(state.doc.messages || []), done.assistant];
      renderChat();
    }
  }
  if (state.doc?.doc_id !== targetDocId) return;
  const ops = done.operations || [];
  if (ops.length) {
    const target = Number(ops[0]?.slide_index);
    if (Number.isInteger(target) && target !== state.slideIndex) {
      setSlide(target, { keepSelection: true });
    }
    showPendingOperations(ops, done.base_version, done.message_id);
    setNotice(`AI 提出 ${ops.length} 项操作，已默认选中，确认后写入。`, "");
  } else {
    state.patches = [];
    renderPatchList();
    dom.chatPending.classList.add("is-hidden");
    setNotice(done.apply_error ? `自动执行失败：${done.apply_error}` : "", done.apply_error ? "error" : "");
  }
  if (done.apply_error) {
    toast(`自动执行失败：${done.apply_error}`, "error");
    if (ops.length) showPendingOperations(ops, done.base_version, done.message_id);
  }
}

async function sendChat() {
  if (!state.doc || state.streaming) return;
  const instruction = dom.chatInput.value.trim();
  if (!instruction) {
    toast("先说清楚要改什么", "error");
    dom.chatInput.focus();
    return;
  }
  if (!state.doc.ai_configured) {
    switchTab("ai");
    setNotice("后端还没有配置 AI key，无法使用对话改稿。", "error");
    return;
  }
  switchTab("ai");
  setNotice("");
  state.streaming = true;
  state.busy = true;
  state.patches = [];
  state.patchesStale = false;
  renderPatchList();
  dom.chatPending.classList.add("is-hidden");
  dom.sendBtn.disabled = true;
  dom.stopBtn.classList.remove("is-hidden");
  dom.chatInput.disabled = true;
  const controller = new AbortController();
  state.streamController = controller;
  const docId = state.doc.doc_id;
  const docVersion = state.doc.version;
  const slideIndex = state.slideIndex;
  const scope = state.scope;
  const selected = state.selectedId;
  const auto = Boolean(dom.autoApplyToggle.checked);
  const scopeLabel = scope === "deck" ? "整份文稿" : `第 ${slideIndex + 1} 页`;
  appendChatElement(chatMessageHtml({
    role: "user",
    content: instruction,
    at: new Date().toISOString(),
    scope: scopeLabel,
    model: "",
  }));
  const live = createLiveBubble();
  state.live = live;
  const doneRef = { value: null };
  let failure = "";
  let idleAborted = false;
  try {
    const response = await fetch(`/api/docs/${docId}/chat`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        message: instruction,
        scope,
        slide_index: slideIndex,
        selected_shape_id: selected || null,
        auto_apply: auto,
        base_version: docVersion,
      }),
      signal: controller.signal,
    });
    if (!response.ok || !response.body) {
      let detail = `HTTP ${response.status}`;
      try {
        const data = await response.json();
        detail = data.detail || detail;
      } catch { /* ignore */ }
      const error = new Error(detail);
      error.status = response.status;
      throw error;
    }
    // request accepted — only now clear the composer, so a rejected send
    // (409 conflict, validation) keeps what the user typed
    dom.chatInput.value = "";
    const reader = response.body.getReader();
    const decoder = new TextDecoder();
    let buffer = "";
    let idleTimer = setTimeout(() => {
      idleAborted = true;
      try {
        controller.abort();
      } catch { /* already aborted */ }
    }, 90000); // dead-connection guard: no bytes for 90s → abort
    try {
      while (true) {
        const { value, done } = await reader.read();
        if (done) break;
        clearTimeout(idleTimer);
        idleTimer = setTimeout(() => {
          idleAborted = true;
          try {
            controller.abort();
          } catch { /* already aborted */ }
        }, 90000);
        buffer += decoder.decode(value, { stream: true });
        // CRLF-tolerant frame delimiter: a proxy normalizing \n to \r\n must
        // not fuse the whole stream into one unparseable buffer
        let boundary = buffer.match(/\r?\n\r?\n/);
        while (boundary) {
          const chunk = buffer.slice(0, boundary.index);
          buffer = buffer.slice(boundary.index + boundary[0].length);
          const parsed = parseSseChunk(chunk);
          if (parsed) {
            handleChatEvent(parsed.event, parsed.data, live, doneRef);
            if (parsed.event === "done") doneRef.value = parsed.data;
          }
          boundary = buffer.match(/\r?\n\r?\n/);
        }
      }
    } finally {
      clearTimeout(idleTimer);
    }
  } catch (error) {
    if (error.name === "AbortError") {
      if (idleAborted) {
        setNotice("连接超过 90 秒没有数据，已中断；输入已保留，可重试。", "error");
        if (!dom.chatInput.value) dom.chatInput.value = instruction;
        if (live?.output) live.output.textContent = "执行中断：连接超时";
        toast("对话连接超时", "error");
        failure = "";
      } else {
        failure = "已停止生成";
        setNotice("已停止生成；已写入的用户消息会保留在会话里。", "");
        if (!dom.chatInput.value) dom.chatInput.value = instruction;
      }
    } else {
      failure = error.message || "请求失败";
      if (error.status === 409 || /已经更新/.test(failure)) {
        // stale doc: refresh to the latest version and give the input back
        try {
          const fresh = await api(`/api/docs/${docId}`, {}, 60000);
          if (state.doc?.doc_id === docId) {
            applyDocument(fresh, { preserveSelection: true, clearPatches: true });
          }
          dom.chatInput.value = instruction;
          setNotice("文档已在别处更新，已加载最新版本；输入已保留，请重新发送。", "error");
          failure = "";
        } catch { /* fall through to generic error handling */ }
      }
      if (failure) {
        if (!dom.chatInput.value) dom.chatInput.value = instruction;
        setNotice(`对话失败：${failure}`, "error");
        if (live?.output) live.output.textContent = `执行中断：${failure}`;
        toast(`对话失败：${failure}`, "error");
      }
    }
  } finally {
    state.streaming = false;
    state.streamController = null;
    dom.sendBtn.disabled = false;
    dom.stopBtn.classList.add("is-hidden");
    dom.chatInput.disabled = false;
    if (live?.root) live.root.remove();
    state.live = null;
    try {
      if (doneRef.value) await finalizeChat(doneRef.value, slideIndex, docId);
      else await refreshChatMessages(docId);
    } catch (error) {
      toast(`收尾失败：${error.message || error}`, "error");
    }
    state.busy = false;
    updateScanButtonLabel();
    dom.chatInput.focus();
    scrollChatBottom();
  }
  if (failure && !doneRef.value) setNotice(failure, "error");
}

function togglePatchAccept(patchId) {
  const patch = state.patches.find((item) => item.id === patchId);
  if (!patch) return;
  patch.uiState = patch.uiState === "accepted" ? "pending" : "accepted";
  renderPatchList();
}

function togglePatchIgnore(patchId) {
  const patch = state.patches.find((item) => item.id === patchId);
  if (!patch) return;
  patch.uiState = patch.uiState === "ignored" ? "pending" : "ignored";
  renderPatchList();
}

function previewPatch(patch) {
  if (!patch) return;
  if (patch.action === "add_textbox") {
    setSlide(Number(patch.slide_index) || 0);
    toast(`新增文本框位置：x ${emuToCm((patch.bbox_emu || {}).x)} cm · y ${emuToCm((patch.bbox_emu || {}).y)} cm`);
    return;
  }
  if (["duplicate_slide", "add_slide", "delete_slide", "move_slide"].includes(patch.action)) {
    setSlide(Number(patch.slide_index) || 0);
    return;
  }
  const shapeId = patch.shape_id || opField(patch, "table_shape_id");
  if (shapeId) {
    gotoObject(shapeId, { flash: true });
    return;
  }
  // v0.7：新增形状 / 组合 / 讲稿等没有 shape_id 的页面级操作 → 跳到所在页；
  // 全稿级操作（分节、大纲生成页面）没有 slide_index，不跳
  const slideIndex = opSlideIndex(patch);
  if (slideIndex !== null) setSlide(slideIndex);
}

function clearPatches() {
  state.patches = [];
  state.patchesStale = false;
  setNotice("");
  renderPatchList();
}

function toggleAcceptAll() {
  if (!state.patches.length) return;
  const allAccepted = state.patches.every((patch) => patch.uiState === "accepted");
  state.patches.forEach((patch) => {
    patch.uiState = allAccepted ? "pending" : "accepted";
  });
  renderPatchList();
}

async function applyAcceptedPatches() {
  if (!state.doc || state.busy) return;
  const accepted = state.patches.filter((patch) => patch.uiState === "accepted");
  if (!accepted.length) {
    toast("先接受至少一条建议", "error");
    return;
  }
  if (state.patchesStale) {
    toast("这组建议已过期，请重新生成", "error");
    return;
  }
  // origin 只在前端用（见 queueRemoteOperations），不回传给 /apply
  const patches = accepted.map((patch) => {
    const { uiState, message_id, origin, ...operation } = patch;
    return operation;
  });
  const messageId = state.patches.find((patch) => patch.message_id)?.message_id || null;
  // label 不能一概以「AI 改稿」开头：后端按这个前缀去标记聊天里的 AI 消息
  const source = accepted.find((patch) => patch.origin)?.origin;
  const labels = { consistency: "一致性修复", rewrite: "文案改写" };
  const prefix = labels[source] || "AI 改稿";
  const success = {
    consistency: `${patches.length} 处一致性修复已写入原 PPTX`,
    rewrite: `${patches.length} 处文案修改已写入原 PPTX`,
  };
  const doc = await runApply(patches, `${prefix} · ${patches.length} 项`, {
    successMessage: success[source] || `${patches.length} 项 AI 操作已写入原 PPTX`,
    assistantMessageId: messageId,
  });
  const target = Number(accepted[0]?.slide_index);
  if (doc && Number.isInteger(target) && target !== state.slideIndex) {
    setSlide(target, { keepSelection: true });
  }
}

/* undo last applied round (⌘Z / AI undo_last share the same endpoint) */
async function undoLastApplied() {
  if (!state.doc || state.busy || state.streaming) return;
  if (state.doc.version <= 0) {
    toast("当前是初始版本，没有可撤销的修改", "error");
    return;
  }
  setBusy(true, "正在撤销上一轮", "回退到上一版本并重新渲染…");
  try {
    const doc = await api(
      `/api/docs/${state.doc.doc_id}/undo`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ base_version: state.doc.version }),
      },
      300000
    );
    applyDocument(doc, { preserveSelection: false, clearPatches: true });
    toast(`已撤销上一轮，当前为 ${doc.version_id}`, "success");
  } catch (error) {
    if (error.status === 409) {
      try {
        const fresh = await api(`/api/docs/${state.doc.doc_id}`, {}, 60000);
        applyDocument(fresh, { preserveSelection: true, clearPatches: true });
        toast("文档已在别处更新，已加载最新版本", "error");
      } catch {
        toast(error.message, "error");
      }
    } else {
      toast(error.message, "error");
    }
  } finally {
    setBusy(false);
  }
}

/* version history */async function openHistory() {
  if (!state.doc) return;
  dom.historyDialog.showModal();
  dom.versionList.innerHTML = '<div class="version-empty">正在读取版本…</div>';
  try {
    const data = await api(`/api/docs/${state.doc.doc_id}/versions`, {}, 30000);
    renderVersionList(data);
  } catch (error) {
    dom.versionList.innerHTML = `<div class="version-empty">${escapeHtml(error.message)}</div>`;
  }
}

function renderVersionList(data) {
  const versions = [...(data.versions || [])].reverse();
  if (!versions.length) {
    dom.versionList.innerHTML = '<div class="version-empty">还没有版本记录</div>';
    return;
  }
  dom.versionList.innerHTML = versions.map((version) => {
    const current = version.is_current || version.id === state.doc.version_id;
    const thumb = `/api/docs/${state.doc.doc_id}/slides/0/image?thumb=1&v=${encodeURIComponent(version.id)}`;
    return `
      <div class="version-row ${current ? "is-current" : ""}">
        <img class="version-thumb" loading="lazy" src="${thumb}" alt="">
        <div class="version-info">
          <strong>${escapeHtml(version.id)} · ${escapeHtml(version.label || "编辑")}${current ? '<span class="current-tag">当前</span>' : ""}</strong>
          <p>${escapeHtml(formatDate(version.created_at))} · ${escapeHtml(formatSize(version.size))}</p>
        </div>
        <div class="version-actions">
          ${current
            ? '<button class="btn tiny ghost" type="button" disabled>当前版本</button>'
            : `<button class="btn tiny ghost" type="button" data-restore="${escapeHtml(version.id)}">恢复</button>`}
        </div>
      </div>`;
  }).join("");
}

async function restoreVersion(versionId) {
  if (!state.doc || state.busy || state.streaming) return;
  if (!window.confirm(`恢复到 ${versionId}？当前内容会保留在历史中，并生成一个新版本。`)) return;
  dom.historyDialog.close();
  setBusy(true, "正在恢复版本", `读取 ${versionId} 并重新渲染…`);
  try {
    const doc = await api(
      `/api/docs/${state.doc.doc_id}/versions/${encodeURIComponent(versionId)}/restore`,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ base_version: state.doc.version }),
      },
      300000
    );
    applyDocument(doc, { preserveSelection: false, clearPatches: true });
    toast(`已恢复 ${versionId}，并保存为 ${doc.version_id}`, "success");
  } catch (error) {
    if (error.status === 409) {
      try {
        const fresh = await api(`/api/docs/${state.doc.doc_id}`, {}, 60000);
        applyDocument(fresh, { preserveSelection: true, clearPatches: true });
        toast("文档已在别处更新，已加载最新版本；请重新选择要恢复的版本", "error");
      } catch {
        toast(error.message, "error");
      }
    } else {
      toast(error.message, "error");
    }
  } finally {
    setBusy(false);
  }
}

/* upload */
async function handleFile(file) {
  if (!file || state.busy) return;
  const lowerName = file.name.toLowerCase();
  if (/\.(ppt|pptm|pps|ppsx|pot|potx|potm)$/.test(lowerName)) {
    // 旧二进制格式 / 放映格式：LibreOffice 也能转，但解析链只认 pptx，给出去向明确的指引
    toast("检测到旧格式（.ppt/.pptm 等），请先用 PowerPoint 或 WPS「另存为 .pptx」再上传", "error");
    return;
  }
  if (!lowerName.endsWith(".pptx")) {
    toast("只支持 .pptx 文件", "error");
    return;
  }
  if (file.size === 0) {
    toast("文件是空的（0 字节），请检查下载是否完整", "error");
    return;
  }
  const capMb = Number(state.doc?.max_upload_mb) || 60;
  if (file.size > capMb * 1024 * 1024) {
    toast(`文件超过 ${capMb} MB 限制，请压缩图片或拆分后重试`, "error");
    return;
  }
  const form = new FormData();
  form.append("file", file, file.name);
  setBusy(true, "正在上传并高保真渲染", "LibreOffice 正在生成每一页预览，通常需要几秒…");
  try {
    const doc = await api(
      "/api/docs/upload",
      { method: "POST", body: form },
      360000
    );
    applyDocument(doc, { resetSlide: true, preserveSelection: false, clearPatches: true });
    showWorkspace();
    history.replaceState(null, "", `#doc=${doc.doc_id}`);
    toast(`已上传「${doc.file_name}」，v0 渲染完成`, "success");
    requestAnimationFrame(fitStage);
  } catch (error) {
    toast(error.message, "error");
  } finally {
    setBusy(false);
    dom.fileInput.value = "";
  }
}

function downloadCurrent() {
  if (!state.doc) return;
  const anchor = document.createElement("a");
  anchor.href = state.doc.download_url;
  anchor.download = state.doc.file_name || "presentation.pptx";
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
}

/* events */
function bindEvents() {
  const chooseFile = () => dom.fileInput.click();
  dom.uploadBtn.addEventListener("click", chooseFile);
  dom.landingUploadBtn.addEventListener("click", (event) => {
    event.stopPropagation();
    chooseFile();
  });
  dom.fileInput.addEventListener("change", () => {
    const file = dom.fileInput.files && dom.fileInput.files[0];
    if (file) void handleFile(file);
  });

  dom.dropzone.addEventListener("click", (event) => {
    if (event.target.closest("button")) return;
    chooseFile();
  });
  dom.dropzone.addEventListener("keydown", (event) => {
    if (event.key === "Enter" || event.key === " ") {
      event.preventDefault();
      chooseFile();
    }
  });
  dom.dropzone.addEventListener("dragenter", (event) => {
    event.preventDefault();
    dom.dropzone.classList.add("is-dragover");
  });
  dom.dropzone.addEventListener("dragover", (event) => {
    event.preventDefault();
    event.dataTransfer.dropEffect = "copy";
  });
  dom.dropzone.addEventListener("dragleave", (event) => {
    if (!dom.dropzone.contains(event.relatedTarget)) dom.dropzone.classList.remove("is-dragover");
  });
  dom.dropzone.addEventListener("drop", (event) => {
    event.preventDefault();
    event.stopPropagation();
    dom.dropzone.classList.remove("is-dragover");
    const file = event.dataTransfer.files && event.dataTransfer.files[0];
    if (file) void handleFile(file);
  });
  document.addEventListener("dragover", (event) => event.preventDefault());
  document.addEventListener("drop", (event) => {
    event.preventDefault();
    hideDropOverlay();
    if (dom.dropzone.contains(event.target)) return;
    const file = event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files[0];
    if (file) void handleFile(file);
  });
  // full-window drag overlay: counter-based so nested dragenter/leave don't flicker
  let dragDepth = 0;
  function showDropOverlay() {
    if (dom.dropOverlay) dom.dropOverlay.classList.remove("is-hidden");
  }
  function hideDropOverlay() {
    if (dom.dropOverlay) dom.dropOverlay.classList.add("is-hidden");
  }
  window.addEventListener("dragenter", (event) => {
    event.preventDefault();
    if (!event.dataTransfer || !Array.from(event.dataTransfer.types || []).includes("Files")) return;
    dragDepth += 1;
    showDropOverlay();
  });
  window.addEventListener("dragleave", (event) => {
    event.preventDefault();
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) hideDropOverlay();
  });
  window.addEventListener("dragend", hideDropOverlay);

  dom.recentList.addEventListener("click", (event) => {
    const deleteButton = event.target.closest("[data-delete]");
    if (deleteButton) {
      event.stopPropagation();
      void deleteDocument(deleteButton.dataset.delete, deleteButton.dataset.title || "会话");
      return;
    }
    const openButton = event.target.closest("[data-open]");
    if (openButton) void openDocument(openButton.dataset.open);
  });
  dom.refreshDocsBtn.addEventListener("click", () => void loadRecent());
  dom.backBtn.addEventListener("click", goHome);
  $id("brandLink").addEventListener("click", (event) => {
    event.preventDefault();
    goHome();
  });

  dom.shareBtn.addEventListener("click", () => createShareLink());
  dom.auditBtn.addEventListener("click", () => openAuditPanel());
  dom.downloadBtn.addEventListener("click", downloadCurrent);
  dom.historyBtn.addEventListener("click", () => void openHistory());
  dom.sessionLogBtn.addEventListener("click", openSessionLog);
  dom.closeSessionLogBtn.addEventListener("click", () => dom.sessionDialog.close());
  dom.sessionDialog.addEventListener("click", (event) => {
    if (event.target === dom.sessionDialog) dom.sessionDialog.close();
  });
  dom.closeHistoryBtn.addEventListener("click", () => dom.historyDialog.close());
  dom.historyDialog.addEventListener("click", (event) => {
    if (event.target === dom.historyDialog) dom.historyDialog.close();
  });
  dom.versionList.addEventListener("click", (event) => {
    const button = event.target.closest("[data-restore]");
    if (button) void restoreVersion(button.dataset.restore);
  });

  dom.prevBtn.addEventListener("click", () => setSlide(state.slideIndex - 1));
  dom.nextBtn.addEventListener("click", () => setSlide(state.slideIndex + 1));
  dom.addTextBtn.addEventListener("click", startDraftTextbox);
  if (dom.visionBtn) dom.visionBtn.addEventListener("click", () => void runVisionCheck());
  if (dom.presentBtn) dom.presentBtn.addEventListener("click", openPresentMode);
  if (dom.rewriteBtn) dom.rewriteBtn.addEventListener("click", openRewriteDialog);
  if (dom.consistencyBtn) dom.consistencyBtn.addEventListener("click", () => void runConsistencyCheck());

  // v0.7 对话框：<dialog> 原生支持 Esc 关闭；点遮罩（target 就是 dialog 本身）也关
  dom.closeRewriteBtn.addEventListener("click", closeRewriteDialog);
  dom.rewriteCancelBtn.addEventListener("click", closeRewriteDialog);
  dom.rewriteDialog.addEventListener("click", (event) => {
    if (event.target === dom.rewriteDialog) closeRewriteDialog();
  });
  dom.rewriteForm.addEventListener("submit", (event) => void submitRewrite(event));
  dom.rewriteMode.addEventListener("change", updateRewriteForm);
  dom.rewriteWholeDeck.addEventListener("change", updateRewriteForm);

  // 一致性报告气泡里的「定位」「应用自动修复」（事件委托，气泡是动态插入的）
  dom.chatList.addEventListener("click", handleChatListClick);

  renderExportMenu();
  dom.exportBtn.addEventListener("click", toggleExportMenu);
  dom.exportBtn.addEventListener("keydown", (event) => {
    if (event.key !== "ArrowDown" && event.key !== "ArrowUp") return;
    if (dom.exportBtn.disabled) return;
    event.preventDefault();
    event.stopPropagation();
    setExportMenuOpen(true);
    const items = dom.exportMenu.querySelectorAll(".menu-item");
    (event.key === "ArrowUp" ? items[items.length - 1] : items[0])?.focus();
  });
  dom.exportMenu.addEventListener("click", (event) => {
    const item = event.target.closest("[data-export]");
    if (!item) return;
    setExportMenuOpen(false);
    runExport(item.dataset.export);
  });
  dom.exportMenu.addEventListener("keydown", navigateExportMenu);
  document.addEventListener("pointerdown", closeExportMenuOnOutsidePointer);

  dom.outlineNewBtn.addEventListener("click", openOutlineDialog);
  dom.closeOutlineBtn.addEventListener("click", closeOutlineDialog);
  dom.outlineCancelBtn.addEventListener("click", closeOutlineDialog);
  dom.outlineDialog.addEventListener("click", (event) => {
    if (event.target === dom.outlineDialog) closeOutlineDialog();
  });
  dom.outlineDialog.addEventListener("cancel", (event) => {
    if (outlineSubmitting) event.preventDefault();
  });
  dom.outlineForm.addEventListener("submit", (event) => void submitOutline(event));

  dom.tabAi.addEventListener("click", () => switchTab("ai"));
  dom.tabText.addEventListener("click", () => switchTab("text"));

  dom.scopeSegment.addEventListener("click", (event) => {
    const button = event.target.closest("[data-scope]");
    if (button) setScope(button.dataset.scope);
  });
  dom.promptChips.addEventListener("click", (event) => {
    const button = event.target.closest("[data-prompt]");
    if (!button) return;
    const prompt = button.dataset.prompt;
    const current = dom.chatInput.value.trim();
    dom.chatInput.value = current ? `${current}；${prompt}` : prompt;
    dom.chatInput.focus();
  });
  dom.sendBtn.addEventListener("click", () => void sendChat());
  dom.stopBtn.addEventListener("click", () => {
    if (state.streamController) state.streamController.abort();
  });
  dom.chatInput.addEventListener("keydown", (event) => {
    event.stopPropagation();
    if (event.key === "Enter" && !event.shiftKey && !event.isComposing) {
      event.preventDefault();
      void sendChat();
    } else if ((event.metaKey || event.ctrlKey) && event.key === "Enter") {
      // ⌘Enter 也发送（输入法组合期间不触发）
      event.preventDefault();
      if (!event.isComposing) void sendChat();
    }
  });
  try {
    // 默认自动执行：用户要求"直接改，留还原点即可"（版本历史即是回退点）。
    // 无记录时默认开；用户手动关过才保持关（存 "0"）。
    dom.autoApplyToggle.checked = localStorage.getItem("ppt-light-auto-apply") !== "0";
  } catch { /* ignore */ }
  dom.autoApplyToggle.addEventListener("change", () => {
    try { localStorage.setItem("ppt-light-auto-apply", dom.autoApplyToggle.checked ? "1" : "0"); } catch { /* ignore */ }
  });
  dom.acceptAllBtn.addEventListener("click", toggleAcceptAll);
  dom.clearPatchesBtn.addEventListener("click", clearPatches);
  dom.applyBtn.addEventListener("click", () => void applyAcceptedPatches());

  dom.patchList.addEventListener("click", (event) => {
    const card = event.target.closest(".patch-card");
    if (!card) return;
    const patch = state.patches.find((item) => item.id === card.dataset.id);
    if (!patch) return;
    const actionButton = event.target.closest("[data-action]");
    if (actionButton) {
      event.stopPropagation();
      const action = actionButton.dataset.action;
      if (action === "accept") togglePatchAccept(patch.id);
      else if (action === "ignore") togglePatchIgnore(patch.id);
      else previewPatch(patch);
      return;
    }
    previewPatch(patch);
  });

  dom.saveTextBtn.addEventListener("click", () => void saveSelectedText());
  dom.deleteShapeBtn.addEventListener("click", () => void deleteSelectedShape());
  dom.applyStyleBtn.addEventListener("click", () => void applySelectedStyle());
  dom.textEditor.addEventListener("keydown", (event) => {
    if ((event.metaKey || event.ctrlKey) && event.key === "Enter") {
      event.preventDefault();
      void saveSelectedText();
    }
  });

  dom.slideImage.addEventListener("pointerdown", () => {
    if (!state.inline) setSelected(null);
  });
  dom.stage.addEventListener("pointerdown", (event) => {
    if (event.target === dom.stage) setSelected(null);
  });
  dom.slideImage.addEventListener("load", () => {
    dom.stageLoader.classList.add("is-hidden");
    fitStage();
  });
  dom.slideImage.addEventListener("error", () => {
    dom.stageLoader.classList.add("is-hidden");
    toast("预览图加载失败，请检查渲染版本", "error");
  });

  let resizeTimer = null;
  window.addEventListener("resize", () => {
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(fitStage, 100);
  });

  document.addEventListener("keydown", (event) => {
    // Esc stops a running stream before anything else (works even while busy)
    if (event.key === "Escape" && state.streaming) {
      event.preventDefault();
      if (state.streamController) state.streamController.abort();
      return;
    }
    if (state.busy || state.inline || dom.historyDialog.open) return;
    const target = event.target;
    const typing = target instanceof HTMLElement
      && (["INPUT", "TEXTAREA", "SELECT"].includes(target.tagName) || target.isContentEditable);
    if (typing) return;
    if ((event.metaKey || event.ctrlKey) && (event.key === "z" || event.key === "Z")) {
      // ⌘Z / Ctrl+Z — undo the last applied round (server-side version rollback)
      event.preventDefault();
      void undoLastApplied();
    } else if (event.key === "ArrowLeft") {
      event.preventDefault();
      setSlide(state.slideIndex - 1);
    } else if (event.key === "ArrowRight") {
      event.preventDefault();
      setSlide(state.slideIndex + 1);
    } else if (event.key === "Escape") {
      setSelected(null);
    }
  });

  window.addEventListener("hashchange", () => {
    const match = location.hash.match(/^#doc=([a-f0-9]{32})$/);
    if (match) {
      if (!state.doc || state.doc.doc_id !== match[1]) void openDocument(match[1]);
    } else if (state.doc) {
      goHome();
    }
  });
}

function init() {
  bindEvents();
  const match = location.hash.match(/^#doc=([a-f0-9]{32})$/);
  if (match) {
    void openDocument(match[1]);
  } else {
    showLanding();
    void loadRecent();
  }
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", init, { once: true });
} else {
  init();
}


