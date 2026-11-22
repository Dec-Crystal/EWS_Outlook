/* ============================================================
   EWS Outlook 智能邮件终端 — 前端逻辑
   ============================================================ */
"use strict";

/* ---------- 全局错误回传到后端日志 ---------- */
function reportJsError(msg) {
  try {
    if (window.pywebview && window.pywebview.api && window.pywebview.api.log_js_error) {
      window.pywebview.api.log_js_error(String(msg));
    }
  } catch (e) { /* 忽略 */ }
}
window.addEventListener("error", e => reportJsError(`${e.message} @ ${e.filename || ""}:${e.lineno || ""}`));
window.addEventListener("unhandledrejection", e => reportJsError("Promise 异常: " + (e.reason && e.reason.message || e.reason)));

/* ---------- 图标 ---------- */
const ICONS = {
  dashboard: '<rect x="3" y="3" width="7" height="9" rx="1.5"/><rect x="14" y="3" width="7" height="5" rx="1.5"/><rect x="14" y="12" width="7" height="9" rx="1.5"/><rect x="3" y="16" width="7" height="5" rx="1.5"/>',
  mail: '<rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/>',
  compose: '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 013 3L7 19l-4 1 1-4z"/>',
  rules: '<path d="M4 6h16M4 12h10M4 18h7"/><circle cx="18" cy="12" r="2"/><circle cx="15" cy="18" r="2"/>',
  workflow: '<circle cx="5" cy="6" r="2.5"/><circle cx="19" cy="6" r="2.5"/><circle cx="12" cy="18" r="2.5"/><path d="M7 7l3 8M17 7l-3 8M7.5 6h9"/>',
  automation: '<path d="M12 2v4M12 18v4M2 12h4M18 12h4"/><circle cx="12" cy="12" r="4"/><path d="M12 8a4 4 0 014 4"/>',
  settings: '<circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.6 1.6 0 00.3 1.8l.1.1a2 2 0 11-2.8 2.8l-.1-.1a1.6 1.6 0 00-2.7 1.1V21a2 2 0 11-4 0v-.1a1.6 1.6 0 00-2.7-1.1l-.1.1a2 2 0 11-2.8-2.8l.1-.1a1.6 1.6 0 00-1.1-2.7H3a2 2 0 110-4h.1a1.6 1.6 0 001.1-2.7l-.1-.1a2 2 0 112.8-2.8l.1.1a1.6 1.6 0 002.7-1.1V3a2 2 0 114 0v.1a1.6 1.6 0 002.7 1.1l.1-.1a2 2 0 112.8 2.8l-.1.1a1.6 1.6 0 001.1 2.7H21a2 2 0 110 4h-.1a1.6 1.6 0 00-1.5 1z"/>',
  logs: '<path d="M4 4h16v16H4z"/><path d="M8 9l3 3-3 3M13 15h4"/>',
  theme: '<path d="M21 12.8A9 9 0 1111.2 3a7 7 0 009.8 9.8z"/>',
  refresh: '<path d="M21 12a9 9 0 11-3-6.7L21 8"/><path d="M21 3v5h-5"/>',
  link: '<path d="M10 13a5 5 0 007.5.5l3-3a5 5 0 00-7-7l-1.7 1.7"/><path d="M14 11a5 5 0 00-7.5-.5l-3 3a5 5 0 007 7l1.7-1.7"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  search: '<circle cx="11" cy="11" r="7"/><path d="M21 21l-4.3-4.3"/>',
  close: '<path d="M18 6L6 18M6 6l12 12"/>',
  clip: '<path d="M21.4 11.05l-9.19 9.19a6 6 0 01-8.49-8.49l9.19-9.19a4 4 0 015.66 5.66l-9.2 9.19a2 2 0 01-2.83-2.83l8.49-8.48"/>',
  send: '<path d="M22 2L11 13"/><path d="M22 2l-7 20-4-9-9-4z"/>',
  trash: '<path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6M10 11v6M14 11v6"/>',
  folder: '<path d="M3 7a2 2 0 012-2h4l2 2h8a2 2 0 012 2v8a2 2 0 01-2 2H5a2 2 0 01-2-2z"/>',
  chevron: '<path d="M9 6l6 6-6 6"/>',
  flag: '<path d="M4 22V4a1 1 0 011-1h9l1 2h5v11h-6l-1-2H6"/>',
  inbox: '<path d="M22 12h-6l-2 3h-4l-2-3H2"/><path d="M5.5 5h13L22 12v6a2 2 0 01-2 2H4a2 2 0 01-2-2v-6z"/>',
  clock: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 3"/>',
  bell: '<path d="M18 8a6 6 0 10-12 0c0 7-3 9-3 9h18s-3-2-3-9"/><path d="M13.7 21a2 2 0 01-3.4 0"/>',
  chart: '<path d="M4 20V10M10 20V4M16 20v-7M22 20H2"/>',
  browser: '<circle cx="12" cy="12" r="9"/><path d="M3 12h18"/><path d="M12 3c2.5 2.6 4 5.6 4 9s-1.5 6.4-4 9c-2.5-2.6-4-5.6-4-9s1.5-6.4 4-9z"/>',
  upload: '<path d="M12 16V6M8 10l4-4 4 4"/><path d="M4 20h16"/>',
};
function icon(name) {
  return `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${ICONS[name] || ""}</svg>`;
}
function hydrateIcons(root = document) {
  root.querySelectorAll("[data-ico]").forEach(el => { el.innerHTML = icon(el.dataset.ico); });
}

/* ---------- 工具 ---------- */
const $ = sel => document.querySelector(sel);
const $$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));
function esc(s) {
  return String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
function fmtTime(ts) {
  if (!ts) return "";
  const d = new Date(ts);
  if (isNaN(d)) return ts;
  const now = new Date();
  const sameDay = d.toDateString() === now.toDateString();
  if (sameDay) return d.toLocaleTimeString("zh-CN", { hour: "2-digit", minute: "2-digit" });
  return d.toLocaleDateString("zh-CN", { month: "2-digit", day: "2-digit" }) + " " +
         d.toLocaleTimeString("zh-CN", { hour: "2-digit", minute: "2-digit" });
}
function fmtSize(n) {
  n = Number(n) || 0;
  if (n < 1024) return n + " B";
  if (n < 1048576) return (n / 1024).toFixed(1) + " KB";
  return (n / 1048576).toFixed(1) + " MB";
}
function splitAddrs(s) { return String(s || "").split(/[,;，；\s]+/).map(x => x.trim()).filter(Boolean); }

/* ---------- 左侧应用显示开关（邮件与设置强制保留） ---------- */
const NAV_APPS = [
  ["dashboard", "仪表盘"], ["compose", "撰写"], ["productivity", "效率中心"],
  ["analytics", "邮件分析"], ["workflow", "自动化工作流"],
  ["browser", "浏览器网页上传"],
  ["sheet", "数据表"], ["search", "邮件搜索"],
  ["logs", "调试日志"],
];

/* ---------- 状态 ---------- */
const S = {
  config: null, meta: null, connected: false,
  view: "dashboard",
  folder: "inbox", folderName: "收件箱",
  page: 1, pageSize: 25, unreadOnly: false, search: "",
  messages: [], total: 0, selected: new Set(),
  reader: null,
  folderPrefs: {},
  compose: { mode: "new", ref: null, attachments: [] },
  rules: [],
  logSince: 0, logPaused: false, logTimer: null,
  autoTimer: null,
};

/* ---------- 后端调用 ---------- */
async function call(method, ...args) {
  if (!window.pywebview || !window.pywebview.api) throw new Error("后端桥接尚未就绪");
  const fn = window.pywebview.api[method];
  if (!fn) throw new Error("未知接口: " + method);
  const res = await fn(...args);
  if (res && res.ok === false) throw new Error(res.error || "操作失败");
  return res ? res.data : null;
}
async function tryCall(method, ...args) {
  try { return await call(method, ...args); }
  catch (e) { toast(e.message, "error"); return null; }
}

/* ---------- Toast ---------- */
function toast(message, level = "info", ttl = 4200) {
  const box = $("#toasts");
  const el = document.createElement("div");
  el.className = "toast " + level;
  const glyph = level === "success" ? "✓" : level === "error" ? "✕" : level === "warning" ? "!" : "i";
  el.innerHTML = `<span class="toast-ico">${glyph}</span><span>${esc(message)}</span>`;
  box.appendChild(el);
  setTimeout(() => { el.classList.add("out"); setTimeout(() => el.remove(), 320); }, ttl);
}
window.__onBackendEvent = payload => { try { toast(payload.message, payload.level || "info"); } catch (e) {} };

/* ---------- 模态 ---------- */
function openModal(html, wide = false) {
  const panel = $("#modal-panel");
  panel.className = "modal-panel" + (wide ? " wide" : "");
  panel.innerHTML = html;
  $("#modal-root").classList.remove("hidden");
  hydrateIcons(panel);
  return panel;
}
function closeModal() { $("#modal-root").classList.add("hidden"); $("#modal-panel").innerHTML = ""; }
document.addEventListener("click", e => { if (e.target.closest("[data-close-modal]")) closeModal(); });

function confirmModal(title, message, onYes, danger = true) {
  const p = openModal(`
    <div class="modal-title">${esc(title)}</div>
    <p class="muted" style="line-height:1.7;font-size:13px">${esc(message)}</p>
    <div class="modal-foot">
      <button class="btn btn-ghost" data-close-modal>取消</button>
      <button class="btn ${danger ? "btn-danger" : "btn-primary"}" id="modal-yes">确认</button>
    </div>`);
  p.querySelector("#modal-yes").onclick = () => { closeModal(); onYes(); };
}

/* ---------- 上下文菜单（邮件列表 / 表格网格共用） ---------- */
function showCtxMenu(x, y, items) {
  const m = $("#ctx-menu");
  if (!m) return;
  m._items = items;
  m.innerHTML = items.map((it, i) => {
    if (it.sep) return '<div class="ctx-sep"></div>';
    return `<button class="ctx-item${it.danger ? " danger" : ""}" data-ctx="${i}"${it.disabled ? " disabled" : ""}>` +
      `<span class="ctx-ico">${it.icon || "•"}</span><span>${esc(it.label)}</span>` +
      (it.hint ? `<span class="ctx-hint">${esc(it.hint)}</span>` : "") + `</button>`;
  }).join("");
  m.classList.remove("hidden");
  m.style.left = "0px"; m.style.top = "0px";
  const w = m.offsetWidth || 220, h = m.offsetHeight || 220;
  m.style.left = Math.max(6, Math.min(x, window.innerWidth - w - 8)) + "px";
  m.style.top = Math.max(6, Math.min(y, window.innerHeight - h - 8)) + "px";
}
function hideCtxMenu() { const m = $("#ctx-menu"); if (m) m.classList.add("hidden"); }
document.addEventListener("click", e => {
  const btn = e.target.closest("#ctx-menu [data-ctx]");
  if (btn) {
    const m = $("#ctx-menu");
    const item = m._items ? m._items[Number(btn.dataset.ctx)] : null;
    hideCtxMenu();
    if (item && item.act) item.act();
    return;
  }
  hideCtxMenu();
});
document.addEventListener("keydown", e => { if (e.key === "Escape") hideCtxMenu(); });
document.addEventListener("scroll", () => hideCtxMenu(), true);

async function mailCtxAction(id, ck, action) {
  const r = await tryCall("message_action", id, ck, action);
  if (r) { toast("操作成功", "success"); loadMessages(); loadFolders(); }
}
function showSaveResult(title, result) {
  const files = (result && result.saved) || [];
  if (!files.length) { toast((result && result.reason) || "没有文件被保存", "warning"); return; }
  openModal(`
    <div class="modal-title">${esc(title)}</div>
    <p class="muted" style="font-size:12.5px">共保存 ${files.length} 个文件 · 目录：${esc(result.dir || "")}</p>
    <div class="result-list">${files.map(f => `<div class="result-file">${esc(f)}</div>`).join("")}</div>
    <div class="modal-foot"><button class="btn btn-primary" data-close-modal>完成</button></div>`);
}
async function pickInto(inputId) {
  const dir = await tryCall("pick_save_dir");
  if (dir) { const el = $(inputId); if (el) { el.value = dir; el.dispatchEvent(new Event("change")); } }
}

/* 保存附件：默认用配置路径，可在弹窗中临时修改并决定是否记住 */
async function saveAttachmentsFlow(id, ck, msg) {
  const p = await tryCall("get_save_paths");
  if (!p) return;
  const subject = (msg && msg.subject) || "邮件";
  const panel = openModal(`
    <div class="modal-title">保存附件到指定地址</div>
    <p class="muted" style="font-size:12.5px;line-height:1.6">邮件：${esc(subject)}<br>将把该邮件的全部文件附件保存到以下目录。</p>
    <div class="path-row"><span>保存目录</span><input id="ctx-save-dir" type="text" value="${attr(p.attachment.path)}"><button class="btn btn-ghost btn-sm" id="ctx-pick-dir">浏览…</button></div>
    <label class="toggle-inline" style="margin-top:10px"><input type="checkbox" id="ctx-remember"><span class="track"></span>同时更新设置中的附件目录</label>
    <div class="modal-foot">
      <button class="btn btn-ghost" data-close-modal>取消</button>
      <button class="btn btn-primary" id="ctx-save-ok">开始保存</button>
    </div>`);
  panel.querySelector("#ctx-pick-dir").onclick = () => pickInto("#ctx-save-dir");
  panel.querySelector("#ctx-save-ok").onclick = async () => {
    const dir = panel.querySelector("#ctx-save-dir").value.trim();
    if (!dir) { toast("请填写保存目录", "warning"); return; }
    if (panel.querySelector("#ctx-remember").checked) await tryCall("set_save_path", "attachment", dir);
    const r = await tryCall("save_attachments", id, ck, dir);
    closeModal();
    if (r) showSaveResult("附件保存结果", r);
  };
}

/* 识别正文表格：先预览再落盘 */
async function extractTablesFlow(id, ck, msg) {
  toast("正在识别正文表格…", "info");
  const preview = await tryCall("preview_body_tables", id, ck);
  if (!preview) return;
  if (!preview.length) { toast("未在邮件正文中识别到表格", "warning"); return; }
  const p = await tryCall("get_save_paths");
  if (!p) return;
  const rows = preview.map(t => `
    <tr><th>${esc(t.name)}</th><td>${t.rows} 行 × ${t.cols} 列</td></tr>
    ${(t.head || []).map(h => `<tr><td colspan="2">${esc((h || []).join(" | "))}</td></tr>`).join("")}`).join("");
  const panel = openModal(`
    <div class="modal-title">识别正文表格并保存</div>
    <p class="muted" style="font-size:12.5px">在正文中识别到 <b>${preview.length}</b> 个表格，保存前请确认。</p>
    <table class="preview-table"><tbody>${rows}</tbody></table>
    <div class="path-row"><span>保存目录</span><input id="ctx-table-dir" type="text" value="${attr(p.body_table.path)}"><button class="btn btn-ghost btn-sm" id="ctx-table-pick">浏览…</button></div>
    <div class="form-grid" style="margin-top:10px">
      <label>格式<select id="ctx-table-fmt"><option value="xlsx"${p.table_format === "xlsx" ? " selected" : ""}>xlsx</option><option value="csv"${p.table_format === "csv" ? " selected" : ""}>csv</option></select></label>
      <label class="span-all">命名模板<input id="ctx-table-tpl" type="text" value="${attr(p.table_name_template)}"></label>
    </div>
    <label class="toggle-inline" style="margin-top:10px"><input type="checkbox" id="ctx-table-remember"><span class="track"></span>记住此目录与格式设置</label>
    <div class="modal-foot">
      <button class="btn btn-ghost" data-close-modal>取消</button>
      <button class="btn btn-primary" id="ctx-table-ok">确认保存</button>
    </div>`, true);
  panel.querySelector("#ctx-table-pick").onclick = () => pickInto("#ctx-table-dir");
  panel.querySelector("#ctx-table-ok").onclick = async () => {
    const dest = panel.querySelector("#ctx-table-dir").value.trim();
    const fmt = panel.querySelector("#ctx-table-fmt").value;
    const tpl = panel.querySelector("#ctx-table-tpl").value.trim();
    if (!dest) { toast("请填写保存目录", "warning"); return; }
    if (panel.querySelector("#ctx-table-remember").checked) {
      await tryCall("set_save_path", "body_table", dest);
      await tryCall("set_table_options", fmt, tpl);
    }
    const r = await tryCall("extract_body_tables", id, ck, dest, fmt, tpl, true);
    closeModal();
    if (r) showSaveResult("正文表格保存结果", r);
  };
}

/* 保存路径：设置页 + 右键快捷弹窗共用 */
async function loadSavePaths() {
  const p = await tryCall("get_save_paths");
  if (!p) return;
  const map = { "#set-attach-dir": p.attachment, "#set-table-dir": p.body_table, "#set-export-dir": p.export };
  Object.entries(map).forEach(([sel, info]) => { const el = $(sel); if (el) el.value = info.path || ""; });
  if ($("#set-table-format")) $("#set-table-format").value = p.table_format || "xlsx";
  if ($("#set-table-template")) $("#set-table-template").value = p.table_name_template || "{subject}_{date}";
}
async function saveAllPaths() {
  const dirs = [
    ["attachment", $("#set-attach-dir") ? $("#set-attach-dir").value.trim() : ""],
    ["body_table", $("#set-table-dir") ? $("#set-table-dir").value.trim() : ""],
    ["export", $("#set-export-dir") ? $("#set-export-dir").value.trim() : ""],
  ];
  for (const [kind, path] of dirs) {
    if (path && !(await tryCall("set_save_path", kind, path))) return;
  }
  const fmt = $("#set-table-format") ? $("#set-table-format").value : "xlsx";
  const tpl = $("#set-table-template") ? $("#set-table-template").value.trim() : "";
  if (!(await tryCall("set_table_options", fmt, tpl || "{subject}_{date}"))) return;
  toast("保存路径设置已更新", "success");
  const p = await tryCall("get_save_paths");
  const bad = p ? Object.entries(p).filter(([k, v]) => v && v.error) : [];
  const box = $("#set-path-status");
  if (box) {
    box.classList.toggle("hidden", !bad.length);
    box.textContent = bad.length ? "注意：" + bad.map(([k, v]) => k + " — " + v.error).join("；") : "";
  }
}
async function openPathsModal() {
  const p = await tryCall("get_save_paths");
  if (!p) return;
  const panel = openModal(`
    <div class="modal-title">修改保存路径</div>
    <p class="muted" style="font-size:12.5px">修改后会立即生效，并同步到设置页。</p>
    <div class="path-grid">
      <label class="path-row"><span>附件目录</span><input id="pm-attach" value="${attr(p.attachment.path)}"><button class="btn btn-ghost btn-sm" data-pm-pick="pm-attach">浏览…</button></label>
      <label class="path-row"><span>表格目录</span><input id="pm-table" value="${attr(p.body_table.path)}"><button class="btn btn-ghost btn-sm" data-pm-pick="pm-table">浏览…</button></label>
      <label class="path-row"><span>导出目录</span><input id="pm-export" value="${attr(p.export.path)}"><button class="btn btn-ghost btn-sm" data-pm-pick="pm-export">浏览…</button></label>
    </div>
    <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>取消</button><button class="btn btn-primary" id="pm-ok">保存</button></div>`);
  panel.querySelectorAll("[data-pm-pick]").forEach(b => b.onclick = () => pickInto("#" + b.dataset.pmPick));
  panel.querySelector("#pm-ok").onclick = async () => {
    const pairs = [["attachment", panel.querySelector("#pm-attach").value.trim()],
                   ["body_table", panel.querySelector("#pm-table").value.trim()],
                   ["export", panel.querySelector("#pm-export").value.trim()]];
    for (const [kind, path] of pairs) {
      if (path && !(await tryCall("set_save_path", kind, path))) return;
    }
    closeModal(); toast("保存路径已更新", "success"); loadSavePaths();
  };
}

/* ---------- 主题 ---------- */
function applyTheme(theme, accent, anim) {
  document.documentElement.dataset.theme = theme === "light" ? "light" : "dark";
  document.documentElement.dataset.accent = accent || document.documentElement.dataset.accent || "indigo";
  document.documentElement.dataset.motion = anim ? "on" : "off";
}
// 主窗口保存外观后，后端会把主题推送到所有独立表格窗口。
window.__onThemeChange = payload => {
  if (!payload) return;
  applyTheme(payload.theme, payload.accent, payload.animations);
};
function applyPersonal(ui) {
  ui = ui || {};
  const root = document.documentElement;
  root.dataset.density = ui.density || "comfortable";
  root.dataset.showPreview = ui.show_preview === false ? "off" : "on";
  root.dataset.fontSize = String(ui.font_size || 13);
  document.body.style.fontSize = (ui.font_size || 13) + "px";
}
function applyNavVisibility(ui) {
  const visibility = (ui && ui.nav_visibility) || {};
  $$("#nav .nav-item").forEach(btn => {
    const view = btn.dataset.view;
    if (view === "mail" || view === "settings") { btn.classList.remove("hidden"); return; }
    btn.classList.toggle("hidden", visibility[view] === false);
  });
}
function renderNavVisibility(ui) {
  const host = $("#nav-visibility-list");
  if (!host) return;
  const visibility = (ui && ui.nav_visibility) || {};
  host.innerHTML = NAV_APPS.map(([view, label]) =>
    `<label class="toggle-inline"><input type="checkbox" data-nav-view="${view}"${visibility[view] === false ? "" : " checked"}><span class="track"></span>${label}</label>`
  ).join("");
}

/* ---------- 设置备份与迁移 ---------- */
async function exportAllSettings() {
  const path = await tryCall("pick_save_file", "EWS_Outlook_settings.json");
  if (!path) return;
  const r = await tryCall("save_settings_file", path);
  const box = $("#settings-io-status");
  if (r) {
    if (box) { box.classList.remove("hidden"); box.textContent = "已导出到：" + r; }
    toast("全部设置已导出", "success");
  }
}
async function importAllSettings() {
  const files = await tryCall("pick_files");
  if (!files || !files.length) return;
  const file = files[0];
  if (!/\.json$/i.test(file)) { toast("请选择 .json 设置文件", "warning"); return; }
  confirmModal("导入全部设置",
    "将用所选文件覆盖当前设置。密码与客户端密钥保留本机原值，系统会自动备份当前设置后再导入。确认继续？",
    async () => {
      const r = await tryCall("load_settings_file", file, true);
      if (!r) return;
      toast("设置已导入，部分更改需重启应用生效", "success");
      await refreshState(); await loadSettings();
      const box = $("#settings-io-status");
      if (box) {
        box.classList.remove("hidden");
        box.textContent = `导入成功 · 配置段：${r.sections.join(", ")} · 原设置备份：${r.backup}`;
      }
    }, true);
}
const ACCENTS = [
  ["indigo", "#6366f1"], ["cyan", "#06b6d4"], ["violet", "#a855f7"],
  ["emerald", "#10b981"], ["rose", "#f43f5e"], ["amber", "#f59e0b"],
];

/* ---------- 视图切换 ---------- */
const VIEW_TITLES = {
  dashboard: ["仪表盘", "邮件概览与自动化状态"],
  mail: ["邮件", "浏览、搜索与批量处理"],
  search: ["邮件搜索", "按文件夹、标题与日期范围智能查找"],
  compose: ["撰写", "新建 / 回复 / 转发 / 模板 / 定时"],
  productivity: ["效率中心", "定时发送 · 稍后处理 · 待回复 · 模板"],
  analytics: ["邮件分析", "发件人排行 · 退订 · 活动趋势"],
  workflow: ["自动化工作流", "一套规则 = 一个工作流 = 一个自动化"],
  browser: ["浏览器网页上传", "Chromium 内核自动化：上传文件并确认提交"],
  settings: ["设置", "服务器、外观与日志"],
  logs: ["调试日志", "实时运行日志"],
  sheet: ["数据表", "类 Excel 电子表格 · 公式 · 美化 · 邮件工作流"],
};
let __viewSwitchTimer = null;
function switchView(name) {
  const box = $("#views");
  if (box && document.documentElement.dataset.motion !== "off") {
    box.classList.add("switching");
    clearTimeout(__viewSwitchTimer);
    __viewSwitchTimer = setTimeout(() => box.classList.remove("switching"), 130);
  }
  S.view = name;
  $$(".nav-item").forEach(b => b.classList.toggle("active", b.dataset.view === name));
  $$(".view").forEach(v => v.classList.toggle("active", v.id === "view-" + name));
  const [t, sub] = VIEW_TITLES[name] || [name, ""];
  $("#view-title").textContent = t;
  $("#view-sub").textContent = sub;
  if (name === "dashboard") loadDashboard();
  if (name === "mail") { loadFolders(); loadMessages(); }
  if (name === "search") loadSearchFolders();
  if (name === "compose") loadTemplateSelect();
  if (name === "productivity") loadProductivity();
  if (name === "analytics") loadAnalytics();
  if (name === "workflow") loadWorkflowHub();
  if (name === "browser") loadBrowserView();
  if (name === "settings") { loadSettings(); loadSavePaths(); }
  if (name === "logs") startLogPolling(); else stopLogPolling();
  if (name === "sheet") loadSheet();
}

/* ---------- 连接状态 ---------- */
function setConnected(connected, email, server) {
  S.connected = connected;
  const pill = $("#conn-pill");
  pill.classList.toggle("online", connected);
  pill.classList.toggle("offline", !connected);
  $("#conn-text").textContent = connected ? "已连接" : "未连接";
  $("#conn-email").textContent = connected ? (email || "") : "";
  $("#btn-connect-text").textContent = connected ? "断开" : "连接";
}
async function refreshState() {
  const st = await tryCall("get_state");
  if (!st) return;
  S.config = st.config; S.meta = st.meta;
  S.mode = st.mode || "ews";
  S.setupDone = !!st.setup_done;
  S.windowsUser = st.windows_user || "";
  S.proxyInfo = st.proxy_info || {};
  setConnected(st.connected, st.email, st.server);
  $("#conn-mode").textContent = S.mode === "outlook" ? "模式：Outlook 本地桥接" : "模式：EWS 直连";
  applyTheme(st.config.ui.theme, st.config.ui.accent, st.config.ui.animations);
  applyPersonal(st.config.ui);
  applyNavVisibility(st.config.ui);
  S.pageSize = st.config.ui.page_size || 25;
  updateAutomationChip(st.automation?.running);
  if (st.connected) {
    const stats = await tryCall("get_stats");
    if (stats) $("#nav-unread").textContent = stats.inbox_unread, $("#nav-unread").classList.toggle("hidden", !stats.inbox_unread);
  }
}
function updateAutomationChip(running) {
  $("#automation-chip").classList.toggle("hidden", !running);
}

/* ---------- 仪表盘 ---------- */
async function loadDashboard() {
  const grid = $("#stat-grid");
  if (!S.connected) {
    grid.innerHTML = `<div class="stat-card" style="grid-column:1/-1"><div class="stat-label">尚未连接服务器</div>
      <div class="muted" style="margin-top:8px;line-height:1.7">请前往「设置」填写 Exchange 服务器地址与凭据，然后点击右上角「连接」。本地 Exchange Server 不受微软 EWS 退役计划影响。</div>
      <div style="margin-top:14px"><button class="btn btn-primary btn-sm" data-goto="settings">前往设置</button></div></div>`;
    $("#dash-recent").innerHTML = emptyMini("连接后可查看最近未读邮件");
    $("#dash-rules").innerHTML = emptyMini("暂无规则");
    $("#dash-automation").innerHTML = "";
    bindGoto();
    return;
  }
  const stats = await tryCall("get_stats");
  if (stats) {
    const cards = [
      ["收件箱未读", stats.inbox_unread, "共 " + stats.inbox_total + " 封"],
      ["今日收到", stats.received_today, "封"],
      ["今日发送", stats.sent_today, "封"],
      ["未读带附件", stats.unread_with_attachment, "封"],
    ];
    grid.innerHTML = cards.map(([l, v, f]) =>
      `<div class="stat-card"><div class="stat-label">${l}</div><div class="stat-value">${v}</div><div class="stat-foot">${f}</div></div>`).join("");
    $("#nav-unread").textContent = stats.inbox_unread;
    $("#nav-unread").classList.toggle("hidden", !stats.inbox_unread);
  }
  const recent = await tryCall("get_messages", "inbox", 1, 6, true, "");
  $("#dash-recent").innerHTML = recent && recent.items.length
    ? recent.items.map(m => `<div class="mini-item" data-open="${esc(m.id)}" data-ck="${esc(m.change_key)}">
        <div class="mi-title">${esc(m.subject)}</div><div class="mi-sub">${esc(m.sender || m.sender_email)} · ${fmtTime(m.ts)}</div></div>`).join("")
    : emptyMini("没有未读邮件");
  $$("#dash-recent .mini-item").forEach(el => el.onclick = () => openReader(el.dataset.open, el.dataset.ck));

  const rules = await tryCall("list_rules");
  const enabled = (rules || []).filter(r => r.enabled !== false);
  $("#dash-rules").innerHTML = enabled.length
    ? enabled.slice(0, 6).map(r => `<div class="mini-item" data-goto="workflow"><div class="mi-title">${esc(r.name)}</div>
        <div class="mi-sub">${(r.actions || []).length} 个动作 · 优先级 ${r.priority ?? 100}</div></div>`).join("")
    : emptyMini("暂无启用的规则");

  const auto = await tryCall("get_automation");
  if (auto) {
    $("#dash-automation").innerHTML = kv([
      ["引擎状态", auto.running ? "运行中" : "已停止"],
      ["扫描间隔", (auto.config?.interval_seconds ?? "-") + " 秒"],
      ["累计处理", auto.stats?.processed ?? 0],
      ["累计命中", auto.stats?.matched ?? 0],
      ["上次执行", auto.last_run || "—"],
    ]);
    updateAutomationChip(auto.running);
  }
  bindGoto();
}
function emptyMini(text) { return `<div class="empty-state" style="padding:24px 0">${esc(text)}</div>`; }
function kv(pairs) { return pairs.map(([k, v]) => `<div class="kv"><span class="k">${esc(k)}</span><span class="v">${esc(v)}</span></div>`).join(""); }
function bindGoto() { $$("[data-goto]").forEach(b => b.onclick = () => switchView(b.dataset.goto)); }

/* ---------- 文件夹 ---------- */
async function loadFolders() {
  if (!S.connected) { $("#folder-tree").innerHTML = emptyMini("未连接"); $("#quick-folders").innerHTML = ""; return; }
  const data = await tryCall("get_folders");
  if (!data) return;
  const prefs = await tryCall("get_folder_prefs");
  if (prefs) S.folderPrefs = prefs;
  const labels = { inbox: "收件箱", sent: "已发送", drafts: "草稿", trash: "已删除", junk: "垃圾邮件", outbox: "发件箱" };
  $("#quick-folders").innerHTML = Object.entries(data.quick).map(([key, f]) =>
    `<button class="qf ${S.folder === key ? "active" : ""}" data-folder="${key}" data-name="${esc(f.name)}">
      ${icon(key === "inbox" ? "inbox" : "folder")}<span>${labels[key] || f.name}</span>
      ${f.unread ? `<span class="qf-unread">${f.unread}</span>` : ""}<span class="qf-count">${f.total}</span></button>`).join("");
  $$("#quick-folders .qf").forEach(b => b.onclick = () => selectFolder(b.dataset.folder, b.dataset.name));
  $("#folder-tree").innerHTML = renderTree(data.tree);
  hydrateIcons($("#folder-tree"));
  $$("#folder-tree .ft-row").forEach(row => {
    row.onclick = e => {
      if (e.target.closest(".ft-caret")) {
        const node = row.parentElement;
        const kids = node.querySelector(".ft-children");
        if (kids) { kids.classList.toggle("hidden"); row.querySelector(".ft-caret").classList.toggle("open"); }
        return;
      }
      selectFolder(row.dataset.id, row.dataset.name);
    };
    row.addEventListener("contextmenu", e => {
      e.preventDefault(); e.stopPropagation();
      openFolderContextMenu(e.clientX, e.clientY, row.dataset.id, row.dataset.name);
    });
  });
}
const FOLDER_COLORS = [
  ["靛蓝", "#6366f1"], ["青色", "#06b6d4"], ["绿色", "#10b981"],
  ["琥珀", "#f59e0b"], ["玫红", "#f43f5e"], ["紫色", "#a855f7"],
];
function renderTree(nodes) {
  if (!nodes || !nodes.length) return "";
  const prefs = S.folderPrefs || {};
  const sorted = [...nodes].sort((a, b) => {
    const pa = prefs[a.id] && prefs[a.id].pinned ? 1 : 0;
    const pb = prefs[b.id] && prefs[b.id].pinned ? 1 : 0;
    return pb - pa;
  });
  return sorted.map(n => {
    const hasKids = n.children && n.children.length;
    const pref = prefs[n.id] || {};
    const color = /^#[0-9a-fA-F]{6}$/.test(pref.color || "") ? pref.color : "";
    const style = color ? ` style="background:${color}20;box-shadow:inset 3px 0 0 ${color}"` : "";
    const pin = pref.pinned ? '<span class="ft-pin" title="已钉住">📌</span>' : "";
    return `<div class="ft-node">
      <div class="ft-row ${S.folder === n.id ? "active" : ""}${pref.pinned ? " pinned" : ""}" data-id="${esc(n.id)}" data-name="${esc(n.name)}"${style}>
        <span class="ft-caret ${hasKids ? "" : "empty"}">${icon("chevron")}</span>
        ${pin}<span class="ft-name">${esc(n.name)}</span><span class="ft-count">${n.total || 0}</span>
      </div>
      ${hasKids ? `<div class="ft-children hidden">${renderTree(n.children)}</div>` : ""}
    </div>`;
  }).join("");
}
function openFolderContextMenu(x, y, id, name) {
  const pref = (S.folderPrefs || {})[id] || {};
  showCtxMenu(x, y, [
    { label: pref.pinned ? "取消钉住" : "钉住到顶部", icon: "📌",
      act: () => setFolderPref(id, { pinned: !pref.pinned }) },
    { sep: true },
    ...FOLDER_COLORS.map(([label, color]) => ({
      label: `背景色 · ${label}`, icon: "●", hint: color,
      act: () => setFolderPref(id, { color }),
    })),
    { sep: true },
    { label: "自定义颜色…", icon: "✏", act: () => openFolderColorModal(id, name) },
    { label: "重置外观", icon: "↺", danger: true, act: () => resetFolderPref(id) },
  ]);
}
async function setFolderPref(id, patch) {
  const r = await tryCall("set_folder_pref", id,
                          patch.pinned === undefined ? null : patch.pinned,
                          patch.color === undefined ? null : patch.color);
  if (r) { S.folderPrefs = r; await loadFolders(); toast("文件夹外观已更新", "success"); }
}
async function resetFolderPref(id) {
  const r = await tryCall("reset_folder_pref", id);
  if (r) { S.folderPrefs = r; await loadFolders(); toast("已重置文件夹外观", "info"); }
}
function openFolderColorModal(id, name) {
  const pref = (S.folderPrefs || {})[id] || {};
  const p = openModal(`
    <div class="modal-title">设置文件夹外观</div>
    <p class="muted" style="font-size:12.5px;margin-bottom:12px">文件夹：${esc(name)}<br>颜色仅用于视觉区分，不影响邮件数据。</p>
    <div class="form-grid">
      <label>背景色<input type="color" id="fc-color" value="${pref.color && /^#[0-9a-fA-F]{6}$/.test(pref.color) ? pref.color : "#6366f1"}"></label>
      <label class="toggle-inline"><input type="checkbox" id="fc-pin"${pref.pinned ? " checked" : ""}><span class="track"></span>钉住到顶部</label>
    </div>
    <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>取消</button>
      <button class="btn btn-primary" id="fc-ok">保存</button></div>`);
  p.querySelector("#fc-ok").onclick = async () => {
    const color = p.querySelector("#fc-color").value;
    const pinned = p.querySelector("#fc-pin").checked;
    closeModal();
    await setFolderPref(id, { color, pinned });
  };
}
function selectFolder(ref, name) {
  S.folder = ref; S.folderName = name || ref; S.page = 1; S.selected.clear();
  loadFolders(); loadMessages();
}

/* ---------- 邮件智能查找 ---------- */
async function loadSearchFolders() {
  const sel = $("#search-folder");
  if (!sel) return;
  const data = await tryCall("get_folders");
  if (!data) return;
  const options = [];
  const seen = new Set();
  const add = (value, name) => {
    const v = String(value || "");
    if (!v || seen.has(v)) return;
    seen.add(v);
    options.push([v, name]);
  };
  Object.entries(data.quick || {}).forEach(([key, f]) => add(key === "inbox" ? "inbox" : (f.id || key), f.name || key));
  const walk = nodes => (nodes || []).forEach(n => {
    add(n.id || n.name, n.name);
    walk(n.children);
  });
  walk(data.tree);
  const previous = sel.value;
  sel.innerHTML = options.map(([v, n]) => `<option value="${attr(v)}">${esc(n)}</option>`).join("");
  sel.value = options.some(([v]) => v === previous) ? previous : "inbox";
}

async function runMailSearch() {
  const list = $("#search-list");
  if (!S.connected) { toast("请先连接邮箱", "warning"); return; }
  const dateFrom = $("#search-date-from").value;
  const dateTo = $("#search-date-to").value;
  if (dateFrom && dateTo && dateFrom > dateTo) { toast("开始日期不能晚于结束日期", "warning"); return; }
  const criteria = {
    folder: $("#search-folder").value || "inbox",
    subject: $("#search-subject").value.trim(),
    date_field: $("#search-date-field").value,
    date_from: dateFrom,
    date_to: dateTo,
    unread_only: $("#search-unread").checked,
    include_subfolders: $("#search-subfolders")?.checked || false,  // v2.1：递归子文件夹
    limit: 50,
  };
  list.innerHTML = `<div class="empty-state">正在查找…</div>`;
  const items = await tryCall("search_messages_advanced", criteria);
  if (!items) { list.innerHTML = `<div class="empty-state">查找失败</div>`; return; }
  $("#search-count").textContent = `找到 ${items.length} 封（最多 50 封）`;
  if (!items.length) { list.innerHTML = `<div class="empty-state">${icon("search")}<div>没有符合条件的邮件</div></div>`; hydrateIcons(list); return; }
  list.innerHTML = items.map((m, i) => `
    <div class="mail-row ${m.is_read ? "" : "unread"}" data-id="${esc(m.id)}" data-ck="${esc(m.change_key)}" style="animation-delay:${Math.min(i * 0.02, 0.3)}s">
      <span></span>
      <span class="unread-dot ${m.is_read ? "read" : ""}"></span>
      <div class="mail-mid">
        <div class="mail-subject">${esc(m.subject)}</div>
        <div class="mail-meta"><span>${esc(m.sender || m.sender_email || "(未知发件人)")}</span><span>${esc(m.folder || criteria.folder)}</span><span class="mail-preview">${esc(m.preview)}</span></div>
      </div>
      <div class="mail-right"><span class="mail-time">${fmtTime(m.ts)}</span></div>
    </div>`).join("");
  $$("#search-list .mail-row").forEach(row => {
    row.onclick = () => openReader(row.dataset.id, row.dataset.ck);
  });
}

/* ---------- 邮件列表 ---------- */
function skeletonRows(n = 8) {
  let out = "";
  for (let i = 0; i < n; i++) {
    out += `<div class="skeleton-row" style="animation-delay:${i * 0.06}s"><span class="sk-dot"></span>
      <div class="sk-lines"><div class="sk-line" style="width:${52 - i * 4}%"></div><div class="sk-line short" style="width:${35 - i * 3}%"></div></div>
      <span class="sk-block"></span></div>`;
  }
  return out;
}
async function loadMessages() {
  const list = $("#mail-list");
  if (!S.connected) { list.innerHTML = `<div class="empty-state">${icon("mail")}<div>尚未连接服务器</div></div>`; hydrateIcons(list); $("#page-info").textContent = ""; return; }
  list.innerHTML = skeletonRows(Math.min(S.pageSize || 25, 10));  // v2.1：骨架屏替代「加载中…」
  const data = await tryCall("get_messages", S.folder, S.page, S.pageSize, S.unreadOnly, S.search);
  if (!data) { list.innerHTML = `<div class="empty-state">加载失败</div>`; return; }
  S.messages = data.items; S.total = data.total;
  $("#page-info").textContent = `第 ${data.page} 页 · 共 ${data.total} 封`;
  $("#page-prev").disabled = data.page <= 1;
  $("#page-next").disabled = data.page * data.page_size >= data.total;
  if (!data.items.length) { list.innerHTML = `<div class="empty-state">${icon("inbox")}<div>此文件夹暂无邮件</div></div>`; hydrateIcons(list); updateBulkBar(); return; }
  list.innerHTML = data.items.map((m, i) => {
    const badges = [];
    if (m.has_attachment) badges.push('<span class="badge attach">附件</span>');
    if (m.flag === "Flagged") badges.push('<span class="badge flag">旗标</span>');
    if (m.importance === "High") badges.push('<span class="badge imp-high">重要</span>');
    (m.categories || []).slice(0, 2).forEach(c => badges.push(`<span class="badge cat">${esc(c)}</span>`));
    return `<div class="mail-row ${m.is_read ? "" : "unread"} ${S.selected.has(m.id) ? "selected" : ""}"
        data-id="${esc(m.id)}" data-ck="${esc(m.change_key)}" style="animation-delay:${Math.min(i * 0.02, 0.3)}s">
      <label class="check" onclick="event.stopPropagation()"><input type="checkbox" data-sel="${esc(m.id)}" ${S.selected.has(m.id) ? "checked" : ""}><span></span></label>
      <span class="unread-dot ${m.is_read ? "read" : ""}"></span>
      <div class="mail-mid">
        <div class="mail-subject">${esc(m.subject)}</div>
        <div class="mail-meta"><span>${esc(m.sender || m.sender_email || "(未知发件人)")}</span><span class="mail-preview">${esc(m.preview)}</span></div>
      </div>
      <div class="mail-right"><span class="mail-time">${fmtTime(m.ts)}</span><div class="mail-badges">${badges.join("")}</div></div>
    </div>`;
  }).join("");
  $$("#mail-list .mail-row").forEach(row => {
    row.onclick = () => openReader(row.dataset.id, row.dataset.ck);
    row.addEventListener("contextmenu", e => {
      e.preventDefault(); e.stopPropagation();
      const id = row.dataset.id, ck = row.dataset.ck;
      if (!S.selected.has(id)) {
        S.selected.clear(); S.selected.add(id);
        $$("#mail-list .mail-row").forEach(r => r.classList.toggle("selected", r.dataset.id === id));
        updateBulkBar();
      }
      const msg = S.messages.find(m => m.id === id) || {};
      showCtxMenu(e.clientX, e.clientY, [
        { label: "打开邮件", icon: "✉", act: () => openReader(id, ck) },
        { sep: true },
        { label: "保存附件到指定地址", icon: "📎", hint: msg.has_attachment ? "" : "无附件",
          disabled: !msg.has_attachment, act: () => saveAttachmentsFlow(id, ck, msg) },
        { label: "识别正文表格并保存", icon: "▦", act: () => extractTablesFlow(id, ck, msg) },
        { sep: true },
        { label: "标记为已读", icon: "✓", act: () => mailCtxAction(id, ck, "read") },
        { label: "标记为未读", icon: "○", act: () => mailCtxAction(id, ck, "unread") },
        { label: msg.flag === "Flagged" ? "取消旗标" : "添加旗标", icon: "⚑",
          act: () => mailCtxAction(id, ck, msg.flag === "Flagged" ? "unflag" : "flag") },
        { sep: true },
        { label: "修改保存路径…", icon: "⚙", act: () => openPathsModal() },
      ]);
    });
  });
  $$("#mail-list [data-sel]").forEach(cb => cb.onchange = () => {
    const id = cb.dataset.sel;
    if (cb.checked) S.selected.add(id); else S.selected.delete(id);
    cb.closest(".mail-row").classList.toggle("selected", cb.checked);
    updateBulkBar();
  });
  updateBulkBar();
}
function updateBulkBar() {
  const n = S.selected.size;
  $("#bulk-bar").classList.toggle("hidden", n === 0);
  $("#bulk-count").textContent = `已选 ${n} 封`;
  $("#chk-select-all").checked = n > 0 && n === S.messages.length;
}
async function doBulk(action) {
  const ids = Array.from(S.selected);
  if (!ids.length) return;
  let value = null;
  if (action === "move") { value = await pickFolderModal(); if (!value) return; }
  if (action === "delete") {
    confirmModal("批量删除", `确认将选中的 ${ids.length} 封邮件移入「已删除邮件」？`, async () => {
      const r = await tryCall("bulk_action", S.folder, ids, "delete");
      if (r) { toast(`已删除 ${r.affected} 封`, "success"); S.selected.clear(); loadMessages(); loadFolders(); }
    });
    return;
  }
  const r = await tryCall("bulk_action", S.folder, ids, action, value);
  if (r) { toast(`操作完成，影响 ${r.affected} 封`, "success"); S.selected.clear(); loadMessages(); loadFolders(); }
}

/* ---------- 阅读抽屉 ---------- */
async function openReader(id, ck) {
  const data = await tryCall("get_message", id, ck);
  if (!data) return;
  S.reader = data;
  $("#reader-subject").textContent = data.subject;
  $("#reader-meta").innerHTML =
    `<div>发件人：${esc(data.sender || "")} &lt;${esc(data.sender_email)}&gt;</div>
     <div>收件人：${esc((data.to || []).map(t => t.name || t.email).join(", "))}</div>
     <div>时间：${esc(data.ts)} · 文件夹：${esc(data.folder)} · 大小：${fmtSize(data.size)}</div>`;
  $("#r-read-toggle").textContent = data.is_read ? "标为未读" : "标为已读";
  $("#r-flag").textContent = data.flag === "Flagged" ? "取消旗标" : "旗标";
  const atts = (data.attachments || []).filter(a => a.is_file);
  $("#reader-attachments").innerHTML = atts.length
    ? atts.map(a => `<span class="att-chip">${icon("clip")}${esc(a.name)} · ${fmtSize(a.size)}</span>`).join("") : "";
  hydrateIcons($("#reader-attachments"));
  const body = $("#reader-body");
  if (data.body_html) {
    // v2.1：图片懒加载 + 超大正文折叠（>150k 只显示前 150k，可展开全文）
    let html = String(data.body_html).replace(/<img(\s)/gi, '<img loading="lazy"$1');
    const LARGE_BODY = 150000;
    let notice = "";
    if (html.length > LARGE_BODY) {
      notice = `<div class="body-truncated-note">正文较大（约 ${Math.round(html.length / 1000)}k 字符），已显示前 ${Math.round(LARGE_BODY / 1000)}k，<button id="body-expand" class="btn btn-soft btn-sm">展开完整正文</button></div>`;
      html = html.slice(0, LARGE_BODY);
    }
    body.innerHTML = notice + `<iframe sandbox="allow-same-origin" srcdoc="${esc(html)}"></iframe>`;
    const expandBtn = body.querySelector("#body-expand");
    if (expandBtn) expandBtn.onclick = () => {
      const full = String(data.body_html).replace(/<img(\s)/gi, '<img loading="lazy"$1');
      body.innerHTML = `<iframe sandbox="allow-same-origin" srcdoc="${esc(full)}"></iframe>`;
    };
  } else {
    body.innerHTML = `<pre>${esc(data.body_text || data.body || "(无正文)")}</pre>`;
  }
  $("#reader").classList.remove("hidden");
}
function closeReader() { $("#reader").classList.add("hidden"); S.reader = null; }
document.addEventListener("click", e => { if (e.target.closest("[data-close-reader]")) closeReader(); });

async function readerAction(action, value) {
  if (!S.reader) return;
  const { id, change_key } = S.reader;
  const r = await tryCall("message_action", id, change_key, action, value);
  if (r) { toast("操作成功", "success"); closeReader(); loadMessages(); loadFolders(); }
}

/* ---------- 文件夹选择模态 ---------- */
async function pickFolderModal() {
  const data = await tryCall("get_folders");
  if (!data) return null;
  return new Promise(resolve => {
    const opts = [];
    const walk = (nodes, prefix) => nodes.forEach(n => {
      const path = prefix ? prefix + "/" + n.name : n.name;
      opts.push(`<option value="${esc(n.id)}">${esc(path)}</option>`);
      if (n.children) walk(n.children, path);
    });
    walk(data.tree, "");
    const p = openModal(`
      <div class="modal-title">选择目标文件夹</div>
      <select id="pick-folder" size="12" style="height:auto">${opts.join("")}</select>
      <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>取消</button>
      <button class="btn btn-primary" id="pick-ok">确定</button></div>`);
    p.querySelector("#pick-ok").onclick = () => { const v = p.querySelector("#pick-folder").value; closeModal(); resolve(v); };
    p.querySelector("[data-close-modal]").addEventListener("click", () => resolve(null));
  });
}

/* ---------- 撰写 ---------- */
function setComposeMode(mode, ref) {
  S.compose.mode = mode; S.compose.ref = ref || null;
  $$(".compose-mode .seg").forEach(b => b.classList.remove("active"));
  $("#compose-mode-" + mode).classList.add("active");
  $("#compose-title").textContent = mode === "new" ? "撰写新邮件" : mode === "reply" ? "回复邮件" : "转发邮件";
  $("#c-to").value = ""; $("#c-cc").value = ""; $("#c-bcc").value = "";
  $("#c-subject").value = ""; $("#c-body").value = "";
  $("#c-schedule-at").value = "";
  S.compose.attachments = []; renderAttachList();
  if (ref) {
    $("#c-subject").value = (mode === "reply" ? "RE: " : "FW: ") + (ref.subject || "").replace(/^(RE|FW):\s*/i, "");
    if (mode === "reply") $("#c-to").value = ref.sender_email || "";
    $("#compose-hint").textContent = "引用邮件：" + (ref.subject || "");
  } else {
    $("#compose-hint").textContent = "";
  }
}
function renderAttachList() {
  $("#attach-list").innerHTML = S.compose.attachments.map((p, i) =>
    `<span class="att-chip">${icon("clip")}${esc(p.split(/[\\/]/).pop())}<button class="icon-btn danger" data-rm="${i}" style="width:20px;height:20px">${icon("close")}</button></span>`).join("");
  hydrateIcons($("#attach-list"));
  $$("#attach-list [data-rm]").forEach(b => b.onclick = () => { S.compose.attachments.splice(+b.dataset.rm, 1); renderAttachList(); });
}
async function sendCompose() {
  const mode = S.compose.mode;
  const body = $("#c-body").value;
  const html = $("#c-html").checked;
  if (mode === "new") {
    const to = splitAddrs($("#c-to").value);
    if (!to.length) { toast("请填写收件人", "warning"); return; }
    const r = await tryCall("send_mail", {
      to, cc: splitAddrs($("#c-cc").value), bcc: splitAddrs($("#c-bcc").value),
      subject: $("#c-subject").value, body, html,
      attachments: S.compose.attachments, importance: $("#c-importance").value,
    });
    if (r) { toast("邮件已发送", "success"); setComposeMode("new"); }
  } else if (mode === "reply") {
    if (!S.compose.ref) { toast("缺少引用邮件", "warning"); return; }
    const r = await tryCall("reply_mail", S.compose.ref.id, S.compose.ref.change_key, body, html, false);
    if (r) { toast("回复已发送", "success"); setComposeMode("new"); }
  } else {
    if (!S.compose.ref) { toast("缺少引用邮件", "warning"); return; }
    const to = splitAddrs($("#c-to").value);
    if (!to.length) { toast("请填写转发收件人", "warning"); return; }
    const r = await tryCall("forward_mail", S.compose.ref.id, S.compose.ref.change_key, to, body);
    if (r) { toast("转发已发送", "success"); setComposeMode("new"); }
  }
}

/* ---------- v1.1 模板 ---------- */
async function loadTemplateSelect() {
  const list = await tryCall("list_templates");
  const sel = $("#c-template");
  sel.innerHTML = '<option value="">选择模板…</option>' +
    (list || []).map(t => `<option value="${esc(t.id)}">${esc(t.name)}</option>`).join("");
  sel.onchange = () => {
    const t = (list || []).find(x => x.id === sel.value);
    if (!t) return;
    $("#c-subject").value = t.subject || "";
    $("#c-body").value = t.body || "";
    $("#c-html").checked = !!t.html;
    toast(`已填充模板「${t.name}」`, "info");
  };
}
function openTemplateEditor(tpl) {
  const isNew = !tpl;
  tpl = tpl || { name: "", subject: "", body: "", html: false };
  const p = openModal(`
    <div class="modal-title">${isNew ? "新建模板" : "编辑模板"}<button class="icon-btn" data-close-modal>${icon("close")}</button></div>
    <div class="form-grid">
      <label>模板名称<input id="tpl-name" type="text" value="${esc(tpl.name)}" placeholder="如：会议确认回复"></label>
      <label>主题<input id="tpl-subject" type="text" value="${esc(tpl.subject)}"></label>
      <label class="span-all">正文<textarea id="tpl-body" rows="8">${esc(tpl.body)}</textarea></label>
      <label class="toggle-inline"><input type="checkbox" id="tpl-html" ${tpl.html ? "checked" : ""}><span class="track"></span>HTML 正文</label>
    </div>
    <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>取消</button>
    <button class="btn btn-primary" id="tpl-save">保存模板</button></div>`);
  p.querySelector("#tpl-save").onclick = async () => {
    const data = { id: tpl.id, name: p.querySelector("#tpl-name").value.trim(),
      subject: p.querySelector("#tpl-subject").value, body: p.querySelector("#tpl-body").value,
      html: p.querySelector("#tpl-html").checked };
    if (!data.name) { toast("请填写模板名称", "warning"); return; }
    const r = await tryCall("save_template", data);
    if (r) { toast("模板已保存", "success"); closeModal(); loadProductivity(); loadTemplateSelect(); }
  };
}

/* ---------- v1.1 定时发送 ---------- */
async function scheduleCompose() {
  if (S.compose.mode !== "new") { toast("定时发送仅支持新邮件模式", "warning"); return; }
  const to = splitAddrs($("#c-to").value);
  if (!to.length) { toast("请填写收件人", "warning"); return; }
  const at = $("#c-schedule-at").value;
  if (!at) { toast("请选择定时发送时间", "warning"); return; }
  const payload = { to, cc: splitAddrs($("#c-cc").value), bcc: splitAddrs($("#c-bcc").value),
    subject: $("#c-subject").value, body: $("#c-body").value, html: $("#c-html").checked,
    attachments: S.compose.attachments, importance: $("#c-importance").value };
  const r = await tryCall("schedule_mail", payload, at);
  if (r) { toast(`已加入定时发送队列：${fmtTime(r.send_at)}`, "success"); setComposeMode("new"); }
}

/* ---------- v1.1 效率中心 ---------- */
async function loadProductivity() {
  const scheduled = await tryCall("list_scheduled", false);
  $("#scheduled-list").innerHTML = (scheduled && scheduled.length)
    ? scheduled.map(s => `<div class="mini-item">
        <div class="mi-title">${esc(s.payload.subject || "(无主题)")}</div>
        <div class="mi-sub">发送至 ${esc((s.payload.to || []).join(", "))} · ${fmtTime(s.send_at)}
          <button class="btn btn-danger btn-sm" data-cancel-sch="${esc(s.id)}" style="margin-left:8px">取消</button></div></div>`).join("")
    : emptyMini("暂无定时发送任务");
  $$("#scheduled-list [data-cancel-sch]").forEach(b => b.onclick = async () => {
    await tryCall("cancel_scheduled", b.dataset.cancelSch); loadProductivity();
  });

  const snoozed = await tryCall("list_snoozed", false);
  $("#snoozed-list").innerHTML = (snoozed && snoozed.length)
    ? snoozed.map(s => `<div class="mini-item">
        <div class="mi-title">${esc(s.subject || "(无主题)")}</div>
        <div class="mi-sub">${esc(s.sender || "")} · ${fmtTime(s.return_at)} 放回「${esc(s.from_folder_name || "收件箱")}」
          <button class="btn btn-danger btn-sm" data-cancel-snz="${esc(s.id)}" style="margin-left:8px">取消</button></div></div>`).join("")
    : emptyMini("暂无稍后处理邮件");
  $$("#snoozed-list [data-cancel-snz]").forEach(b => b.onclick = async () => {
    await tryCall("cancel_snooze", b.dataset.cancelSnz); loadProductivity();
  });

  const followups = await tryCall("list_followups", false);
  $("#followup-list").innerHTML = (followups && followups.length)
    ? followups.map(f => `<div class="mini-item">
        <div class="mi-title">${esc(f.subject || "(无主题)")}</div>
        <div class="mi-sub">${esc(f.sender || "")}${f.note ? " · " + esc(f.note) : ""}${f.due ? " · 截止 " + fmtTime(f.due) : ""}
          <button class="btn btn-soft btn-sm" data-done-fu="${esc(f.id)}" style="margin-left:8px">完成</button>
          <button class="btn btn-danger btn-sm" data-del-fu="${esc(f.id)}">删除</button></div></div>`).join("")
    : emptyMini("暂无待回复跟进");
  $$("#followup-list [data-done-fu]").forEach(b => b.onclick = async () => {
    await tryCall("complete_followup", b.dataset.doneFu); loadProductivity();
  });
  $$("#followup-list [data-del-fu]").forEach(b => b.onclick = async () => {
    await tryCall("delete_followup", b.dataset.delFu); loadProductivity();
  });

  const templates = await tryCall("list_templates");
  $("#template-list").innerHTML = (templates && templates.length)
    ? templates.map(t => `<div class="mini-item">
        <div class="mi-title">${esc(t.name)}</div>
        <div class="mi-sub">${esc(t.subject || "(无主题)")}
          <button class="btn btn-ghost btn-sm" data-edit-tpl="${esc(t.id)}" style="margin-left:8px">编辑</button>
          <button class="btn btn-danger btn-sm" data-del-tpl="${esc(t.id)}">删除</button></div></div>`).join("")
    : emptyMini("暂无模板");
  $$("#template-list [data-edit-tpl]").forEach(b => b.onclick = () =>
    openTemplateEditor((templates || []).find(t => t.id === b.dataset.editTpl)));
  $$("#template-list [data-del-tpl]").forEach(b => b.onclick = () => confirmModal("删除模板", "确认删除该模板？", async () => {
    await tryCall("delete_template", b.dataset.delTpl); loadProductivity(); loadTemplateSelect();
  }));
  bindGoto();
}

/* ---------- v1.1 邮件分析 ---------- */
async function loadAnalytics() {
  if (!S.connected) {
    $("#sender-table").innerHTML = emptyMini("连接服务器后可统计发件人");
    $("#activity-chart").innerHTML = "";
  } else {
    $("#sender-table").innerHTML = emptyMini("统计中…");
    const data = await tryCall("get_sender_stats", "inbox", 300, $("#an-unread-only").checked);
    if (data && data.senders.length) {
      const max = data.senders[0].count || 1;
      $("#sender-table").innerHTML =
        `<div class="muted" style="margin-bottom:10px">样本 ${data.sampled} 封 · 文件夹「${esc(data.folder)}」</div>` +
        data.senders.slice(0, 20).map(s => `
        <div class="sender-row">
          <div class="sender-info"><div class="sender-name">${esc(s.name || s.email)}</div>
            <div class="sender-email">${esc(s.email)}</div></div>
          <div class="sender-bar"><span style="width:${Math.max(4, Math.round(s.count / max * 100))}%"></span></div>
          <div class="sender-nums">${s.count} 封${s.unread ? ` · <b>${s.unread} 未读</b>` : ""}</div>
          <div class="sender-ops">
            <button class="btn btn-ghost btn-sm" data-block-sender="${esc(s.email)}">生成屏蔽规则</button>
          </div>
        </div>`).join("");
      $$("#sender-table [data-block-sender]").forEach(b => b.onclick = () => {
        const email = b.dataset.blockSender;
        openRuleEditor({ name: `屏蔽 ${email}`, enabled: false, priority: 5,
          condition: { type: "all", conditions: [{ field: "sender_email", operator: "equals", value: email }] },
          actions: [{ type: "move", folder: "junk" }, { type: "mark_read", value: true }, { type: "stop" }] });
      });
    } else if (data) {
      $("#sender-table").innerHTML = emptyMini("没有符合条件的邮件");
    }
  }
  const act = await tryCall("get_activity_stats", 30);
  if (act) {
    const days = act.send_by_day || [];
    const max = Math.max(1, ...days.map(d => d.count));
    $("#activity-chart").innerHTML = days.length
      ? days.map(d => `<div class="bar-col" title="${esc(d.date)}：${d.count} 封">
          <span class="bar" style="height:${Math.max(4, Math.round(d.count / max * 100))}%"></span>
          <span class="bar-label">${esc(d.date.slice(5))}</span></div>`).join("")
      : emptyMini("近 30 天暂无本地发送记录");
    const labels = { send: "发送", schedule: "定时任务", snooze: "稍后处理", snooze_return: "稍后回归",
      unsubscribe: "退订", followup: "新增跟进", followup_done: "完成跟进" };
    $("#activity-kinds").innerHTML = kv(Object.entries(act.by_kind || {}).map(([k, v]) => [labels[k] || k, v]));
  }
}

/* ---------- v1.1 稍后处理 / 跟进 / 退订 ---------- */
function openSnoozeModal() {
  if (!S.reader) return;
  const presets = [["1 小时后", 1], ["今晚 20:00", -1], ["明天 09:00", -2], ["下周一 09:00", -3]];
  const p = openModal(`
    <div class="modal-title">稍后处理：${esc(S.reader.subject)}</div>
    <p class="muted" style="margin-bottom:12px">邮件将标记已读并暂时收起，到点自动放回原文件夹。参照 Mailspring Snooze。</p>
    <div class="quick-actions">${presets.map(([l], i) => `<button class="btn btn-soft" data-sn-preset="${i}">${l}</button>`).join("")}</div>
    <div class="form-grid" style="margin-top:14px"><label>自定义时间<input id="sn-custom" type="datetime-local"></label></div>
    <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>取消</button>
    <button class="btn btn-primary" id="sn-ok">确定</button></div>`);
  const compute = i => {
    const now = new Date();
    if (i === 0) return new Date(now.getTime() + 3600e3);
    if (i === 1) { const d = new Date(now); d.setHours(20, 0, 0, 0); if (d <= now) d.setDate(d.getDate() + 1); return d; }
    if (i === 2) { const d = new Date(now); d.setDate(d.getDate() + 1); d.setHours(9, 0, 0, 0); return d; }
    const d = new Date(now); d.setDate(d.getDate() + ((8 - d.getDay()) % 7 || 7)); d.setHours(9, 0, 0, 0); return d;
  };
  const toLocal = d => { const pad = n => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`; };
  let chosen = null;
  p.querySelectorAll("[data-sn-preset]").forEach(b => b.onclick = () => {
    chosen = toLocal(compute(+b.dataset.snPreset));
    p.querySelector("#sn-custom").value = chosen;
  });
  p.querySelector("#sn-ok").onclick = async () => {
    const at = p.querySelector("#sn-custom").value || chosen;
    if (!at) { toast("请选择时间", "warning"); return; }
    const r = await tryCall("snooze_message", S.reader.id, S.reader.change_key, at,
      S.reader.folder_id || "", S.reader.folder || "");
    if (r) { closeModal(); closeReader(); loadMessages(); loadFolders(); }
  };
}
function openFollowupModal() {
  if (!S.reader) return;
  const p = openModal(`
    <div class="modal-title">加入待回复：${esc(S.reader.subject)}</div>
    <div class="form-grid">
      <label class="span-all">备注<input id="fu-note" type="text" placeholder="如：周五前给出报价"></label>
      <label>截止时间（可选）<input id="fu-due" type="datetime-local"></label>
    </div>
    <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>取消</button>
    <button class="btn btn-primary" id="fu-ok">加入跟进</button></div>`);
  p.querySelector("#fu-ok").onclick = async () => {
    const r = await tryCall("add_followup", S.reader.id, S.reader.change_key,
      p.querySelector("#fu-note").value, p.querySelector("#fu-due").value);
    if (r) { toast("已加入待回复跟进", "success"); closeModal(); }
  };
}
async function openUnsubModal() {
  if (!S.reader) return;
  const data = await tryCall("get_unsubscribe_info", S.reader.id, S.reader.change_key);
  if (!data) return;
  const u = data.unsubscribe;
  if (!u.available) { toast("该邮件没有 List-Unsubscribe 退订头，无法一键退订", "warning"); return; }
  const ways = [];
  if (u.https) ways.push(`HTTP${u.one_click ? " 一键退订（RFC 8058）" : ""}：${u.https}`);
  if (u.mailto) ways.push(`邮件退订：发送至 ${u.mailto}`);
  const p = openModal(`
    <div class="modal-title">退订：${esc(S.reader.subject)}</div>
    <p class="muted" style="line-height:1.8;margin-bottom:10px">检测到以下退订方式（来自邮件 List-Unsubscribe 头）：<br>${ways.map(esc).join("<br>")}<br><br>
    确认后将向发件方的退订地址发出请求（HTTP 方式会访问外部地址；邮件方式会从你的邮箱发出一封退订信）。参照 Inbox Zero Bulk Unsubscriber。</p>
    <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>取消</button>
    <button class="btn btn-primary" id="unsub-ok">确认退订</button></div>`);
  p.querySelector("#unsub-ok").onclick = async () => {
    const r = await tryCall("unsubscribe", S.reader.id, S.reader.change_key, "auto");
    if (r) { toast(`退订请求已发出（${r.method}）`, "success"); closeModal(); }
  };
}

/* ---------- v1.1 自动答复 ---------- */
async function loadOof() {
  if (!S.connected) { toast("请先连接服务器", "warning"); return; }
  const o = await tryCall("get_oof");
  if (!o) return;
  $("#oof-state").value = o.state || "Disabled";
  $("#oof-audience").value = o.external_audience || "All";
  $("#oof-internal").value = o.internal_reply || "";
  $("#oof-external").value = o.external_reply || "";
  const toLocal = iso => iso ? iso.slice(0, 16) : "";
  $("#oof-start").value = toLocal(o.start);
  $("#oof-end").value = toLocal(o.end);
  toast("已读取当前自动答复设置", "info");
}
async function saveOof() {
  const state = $("#oof-state").value;
  const r = await tryCall("set_oof", state, $("#oof-internal").value, $("#oof-external").value,
    $("#oof-start").value, $("#oof-end").value, $("#oof-audience").value);
  if (r) toast("自动答复设置已保存", "success");
}

/* ---------- 规则 ---------- */
async function loadRules() {
  const rules = await tryCall("list_rules");
  S.rules = rules || [];
  const box = $("#workflow-list");
  if (!box) return;
  $("#workflow-count").textContent = `共 ${S.rules.length} 套`;
  if (!S.rules.length) {
    box.innerHTML = `<div class="empty-state">${icon("workflow")}<div>暂无自动化工作流，点击「新建工作流」开始创建</div></div>`;
    hydrateIcons(box); return;
  }
  const sorted = [...S.rules].sort((a, b) => (a.priority ?? 100) - (b.priority ?? 100));
  box.innerHTML = sorted.map(r => {
    const acts = (r.actions || []).map(a => `<span class="tag">${esc(S.meta?.actions?.[a.type] || a.type)}</span>`).join("");
    const condCount = countConds(r.condition);
    const wf = r.workflow || {};
    const schedule = wf.folder ? `${wf.folder} · 每 ${wf.interval_seconds || 120} 秒` : `默认文件夹 · 每 ${wf.interval_seconds || 120} 秒`;
    return `<div class="rule-card workflow-card ${r.enabled === false ? "disabled" : ""}" data-id="${esc(r.id)}">
      <div class="rule-top">
        <label class="toggle-inline"><input type="checkbox" data-toggle="${esc(r.id)}" ${r.enabled !== false ? "checked" : ""}><span class="track"></span></label>
        <span class="rule-name">${esc(r.name)}</span><span class="rule-prio">优先级 ${r.priority ?? 100}</span>
        <span class="spacer"></span>
        <div class="rule-ops">
          <button class="btn btn-ghost btn-sm" data-test="${esc(r.id)}">测试</button>
          <button class="btn btn-ghost btn-sm" data-edit="${esc(r.id)}">编辑步骤</button>
          <button class="btn btn-danger btn-sm" data-del="${esc(r.id)}">删除</button>
        </div>
      </div>
      <div class="rule-summary">${wf.description ? esc(wf.description) + "<br>" : ""}当 ${condCount} 个条件成立 → 执行 ${acts || "无动作"} · <span class="muted">${esc(schedule)}</span></div>
    </div>`;
  }).join("");
  $$("#workflow-list [data-toggle]").forEach(cb => cb.onchange = async () => {
    const r = S.rules.find(x => x.id === cb.dataset.toggle);
    if (r) { r.enabled = cb.checked; await tryCall("save_rule", r); loadRules(); }
  });
  $$("#workflow-list [data-edit]").forEach(b => b.onclick = () => openRuleEditor(S.rules.find(x => x.id === b.dataset.edit)));
  $$("#workflow-list [data-del]").forEach(b => b.onclick = () => {
    const r = S.rules.find(x => x.id === b.dataset.del);
    confirmModal("删除工作流", `确认删除工作流「${r?.name}」？该套规则与自动化设置将一并移除。`, async () => { await tryCall("delete_rule", b.dataset.del); loadRules(); });
  });
  $$("#workflow-list [data-test]").forEach(b => b.onclick = () => openRuleTest(S.rules.find(x => x.id === b.dataset.test)));
}
function countConds(cond) {
  if (!cond) return 0;
  if (cond.conditions) return cond.conditions.reduce((s, c) => s + countConds(c), 0);
  return cond.field ? 1 : 0;
}

const DATE_OPS = ["date_today", "date_on", "date_before", "date_after", "date_between", "date_last_n_days"];
function condRowHtml(c = {}) {
  return `<div class="cond-row"><div class="cond-inner">${condInnerHtml(c)}</div>
    <button class="icon-btn danger" data-rm-cond>${icon("close")}</button></div>`;
}
function condInnerHtml(c = {}) {
  const fields = S.meta?.fields || {};
  const ops = S.meta?.operators || {};
  const field = c.field || "subject";
  const isDate = field === "received_date";
  const fieldOpts = Object.entries(fields).map(([k, v]) => `<option value="${k}" ${field === k ? "selected" : ""}>${v}</option>`).join("");
  const opEntries = Object.entries(ops).filter(([k]) => isDate ? DATE_OPS.includes(k) : !DATE_OPS.includes(k));
  const opOpts = opEntries.map(([k, v]) => `<option value="${k}" ${(c.operator || (isDate ? "date_today" : "contains")) === k ? "selected" : ""}>${v}</option>`).join("");
  const operator = c.operator || (isDate ? "date_today" : "contains");
  return `<select data-c="field">${fieldOpts}</select>
    <select data-c="operator">${opOpts}</select>
    <div data-c="value-wrap" class="cond-value-wrap">${condValueHtml(field, operator, c.value)}</div>`;
}
function condValueHtml(field, op, value) {
  if (field === "received_date") {
    const obj = (value && typeof value === "object") ? value : {};
    const date = esc(typeof value === "string" ? value : (obj.date || ""));
    const date2 = esc(obj.date2 || "");
    const days = Number(obj.days) || 7;
    if (op === "date_today") return `<span class="muted">无需填写，命中收件时间为今天的邮件</span>`;
    if (op === "date_last_n_days") return `<input data-c="days" type="number" min="1" value="${days}" style="max-width:90px"><span class="muted">天内（含今天）</span>`;
    if (op === "date_between") return `<input data-c="date" type="date" value="${date}"><span class="muted">至</span><input data-c="date2" type="date" value="${date2}">`;
    return `<input data-c="date" type="date" value="${date}" title="选择日期">`;
  }
  const val = Array.isArray(value) ? value.join(",") : (value ?? "");
  return `<input data-c="value" type="text" value="${esc(val)}" placeholder="值（列表用逗号分隔）">`;
}
function collectCondValue(row) {
  const field = row.querySelector('[data-c="field"]')?.value || "subject";
  const operator = row.querySelector('[data-c="operator"]')?.value || "contains";
  if (field === "received_date") {
    if (operator === "date_today") return "";
    if (operator === "date_last_n_days") return { days: Number(row.querySelector('[data-c="days"]')?.value) || 7 };
    if (operator === "date_between") return { date: row.querySelector('[data-c="date"]')?.value || "", date2: row.querySelector('[data-c="date2"]')?.value || "" };
    return { date: row.querySelector('[data-c="date"]')?.value || "" };
  }
  return row.querySelector('[data-c="value"]')?.value ?? "";
}
function bindCondRow(row) {
  row.querySelector('[data-c="field"]').onchange = e => {
    const field = e.target.value;
    const isDate = field === "received_date";
    row.querySelector(".cond-inner").innerHTML = condInnerHtml({ field, operator: isDate ? "date_today" : "contains", value: "" });
    bindCondRow(row);
  };
  row.querySelector('[data-c="operator"]').onchange = e => {
    const wrap = row.querySelector('[data-c="value-wrap"]');
    const field = row.querySelector('[data-c="field"]').value;
    wrap.innerHTML = condValueHtml(field, e.target.value, collectCondValue(row));
  };
}
function actionRowHtml(a = {}) {
  const types = S.meta?.action_types || [];
  const labels = S.meta?.actions || {};
  const opts = types.map(t => `<option value="${t}" ${a.type === t ? "selected" : ""}>${labels[t] || t}</option>`).join("");
  return `<div class="action-row">
    <select data-a="type">${opts}</select>
    <div class="action-params"></div>
    <button class="icon-btn danger" data-rm-action>${icon("close")}</button>
  </div>`;
}
function actionParamsHtml(type, a = {}) {
  const v = k => esc(a[k] ?? "");
  switch (type) {
    case "move": case "copy":
      return `<input data-p="folder" type="text" value="${v("folder")}" placeholder="文件夹名称 / 路径 / ID（如 归档/发票）">`;
    case "delete":
      return `<label class="toggle-inline"><input type="checkbox" data-p="hard" ${a.hard ? "checked" : ""}><span class="track"></span>彻底删除（进入可恢复项）</label>`;
    case "mark_read":
      return `<select data-p="value"><option value="true" ${a.value !== false ? "selected" : ""}>标记已读</option><option value="false" ${a.value === false ? "selected" : ""}>标记未读</option></select>`;
    case "flag":
      return `<select data-p="value"><option value="Flagged" ${a.value !== "Complete" && a.value !== "NotFlagged" ? "selected" : ""}>已标记</option><option value="Complete" ${a.value === "Complete" ? "selected" : ""}>已完成</option><option value="NotFlagged" ${a.value === "NotFlagged" ? "selected" : ""}>清除旗标</option></select>`;
    case "categorize":
      return `<input data-p="categories" type="text" value="${v("categories")}" placeholder="分类，逗号分隔">
        <select data-p="mode"><option value="set" ${a.mode !== "append" && a.mode !== "remove" ? "selected" : ""}>覆盖</option><option value="append" ${a.mode === "append" ? "selected" : ""}>追加</option><option value="remove" ${a.mode === "remove" ? "selected" : ""}>移除</option></select>`;
    case "forward":
      return `<input data-p="to" type="text" value="${v("to")}" placeholder="转发收件人，逗号分隔">`;
    case "reply":
      return `<textarea data-p="body" rows="3" placeholder="回复正文，可用 {{subject}} {{sender}} 占位符">${v("body")}</textarea>
        <label class="toggle-inline"><input type="checkbox" data-p="html" ${a.html ? "checked" : ""}><span class="track"></span>HTML 正文</label>`;
    case "save_attachments":
      return `<input data-p="folder" type="text" value="${v("folder")}" placeholder="保存目录（留空用默认附件目录）">`;
    case "webhook":
      return `<input data-p="url" type="text" value="${v("url")}" placeholder="https://example.com/hook">
        <select data-p="method"><option value="POST" ${a.method !== "GET" ? "selected" : ""}>POST</option><option value="GET" ${a.method === "GET" ? "selected" : ""}>GET</option></select>`;
    case "run_command": {
      const cmd = String(v("command") || "");
      const isScript = cmd.startsWith("@script:");
      const scriptName = isScript ? cmd.slice(8) : "";
      return `<div class="cmd-row">
        <select data-p="cmd-mode" title="执行方式">
          <option value="script" ${isScript ? "selected" : ""}>Python 脚本</option>
          <option value="shell" ${!isScript ? "selected" : ""}>命令行</option>
        </select>
        <select data-p="script" class="${isScript ? "" : "hidden"}" title="选择脚本"></select>
        <button type="button" class="btn btn-soft btn-sm" data-script-manage title="新建 / 编辑 / 删除脚本">管理脚本</button>
        <input data-p="command" type="text" class="${isScript ? "hidden" : ""}" value="${isScript ? "" : esc(cmd)}" placeholder="本地命令（需启用高风险开关）">
      </div>`;
    }
    case "stop":
      return `<span class="muted">命中后停止执行后续规则</span>`;
    default: return "";
  }
}
function openRuleEditor(rule) {
  const isNew = !rule;
  rule = rule || {
    name: "", enabled: true, priority: 100,
    condition: { type: "all", conditions: [] }, actions: [],
    workflow: { description: "", folder: "", interval_seconds: 120, batch_size: 50,
                unread_only: true, mark_read_after: false },
  };
  const wf = rule.workflow || {};
  const conds = rule.condition?.conditions || [];
  const p = openModal(`
    <div class="modal-title">${isNew ? "新建自动化工作流" : "编辑自动化工作流"}<button class="icon-btn" data-close-modal>${icon("close")}</button></div>
    <p class="muted" style="margin-bottom:12px">按步骤配置：定义工作流 → 设置触发条件 → 添加执行动作 → 配置自动运行。</p>
    <div class="wf-stepper">
      <button class="wf-step active" data-wf-step="basic"><span>1</span>基本信息</button>
      <button class="wf-step" data-wf-step="condition"><span>2</span>触发条件</button>
      <button class="wf-step" data-wf-step="action"><span>3</span>执行动作</button>
      <button class="wf-step" data-wf-step="schedule"><span>4</span>自动运行</button>
    </div>
    <div class="rule-editor wf-editor">
      <section class="wf-step-panel" data-panel="basic">
        <div class="wf-step-title">步骤 1 · 定义这套工作流</div>
        <div class="form-grid">
          <label>工作流名称<input id="re-name" type="text" value="${esc(rule.name)}" placeholder="如：发票自动归档"></label>
          <label>优先级（越小越先）<input id="re-prio" type="number" value="${rule.priority ?? 100}"></label>
          <label class="span-all">简要说明<textarea id="re-desc" rows="2" placeholder="这套工作流用于解决什么问题？">${esc(wf.description || "")}</textarea></label>
        </div>
      </section>
      <section class="wf-step-panel hidden" data-panel="condition">
        <div class="wf-step-title">步骤 2 · 设置触发条件</div>
        <div class="cond-group">
          <div class="cond-group-head">匹配方式
            <select id="re-ctype">
              <option value="all" ${rule.condition?.type !== "any" && rule.condition?.type !== "not" ? "selected" : ""}>满足全部条件 (AND)</option>
              <option value="any" ${rule.condition?.type === "any" ? "selected" : ""}>满足任一条件 (OR)</option>
              <option value="not" ${rule.condition?.type === "not" ? "selected" : ""}>不满足以下条件 (NOT)</option>
            </select>
            <button class="btn btn-soft btn-sm" id="re-add-cond">${icon("plus")}添加条件</button>
          </div>
          <div id="re-conds">${conds.map(condRowHtml).join("") || condRowHtml()}</div>
        </div>
      </section>
      <section class="wf-step-panel hidden" data-panel="action">
        <div class="wf-step-title">步骤 3 · 添加执行动作</div>
        <div class="cond-group">
          <div class="cond-group-head">命中后按顺序执行 <button class="btn btn-soft btn-sm" id="re-add-action">${icon("plus")}添加动作</button></div>
          <div id="re-actions">${(rule.actions || []).map(actionRowHtml).join("") || actionRowHtml()}</div>
        </div>
      </section>
      <section class="wf-step-panel hidden" data-panel="schedule">
        <div class="wf-step-title">步骤 4 · 配置独立运行设置</div>
        <div class="form-grid">
          <label>扫描文件夹<input id="re-folder" type="text" value="${esc(wf.folder || "")}" placeholder="留空则使用全局默认文件夹"></label>
          <label>检查间隔（秒）<input id="re-interval" type="number" min="15" value="${wf.interval_seconds ?? 120}"></label>
          <label>每轮最多处理<input id="re-batch" type="number" min="1" max="50" value="${wf.batch_size ?? 50}"></label>
          <label class="toggle-inline"><input type="checkbox" id="re-unread" ${wf.unread_only !== false ? "checked" : ""}><span class="track"></span>仅处理未读邮件</label>
          <label class="toggle-inline"><input type="checkbox" id="re-markread" ${wf.mark_read_after ? "checked" : ""}><span class="track"></span>命中处理后标记已读</label>
        </div>
        <div class="notice" id="wf-preview"></div>
      </section>
    </div>
    <div class="modal-foot">
      <button class="btn btn-ghost" data-close-modal>取消</button>
      <button class="btn btn-primary" id="re-save">${isNew ? "创建工作流" : "保存工作流"}</button>
    </div>`, true);

  const initActionRow = (row, seed = {}) => {
    const type = row.querySelector('[data-a="type"]').value;
    row.querySelector(".action-params").innerHTML = actionParamsHtml(type, seed);
    row.querySelector('[data-a="type"]').onchange = e => {
      row.querySelector(".action-params").innerHTML = actionParamsHtml(e.target.value, {});
      bindRowRemove(p);
      bindActionRowExtras(row, {});
    };
    bindActionRowExtras(row, seed);
  };
  const bindActionRowExtras = (row, seed = {}) => {
    const params = row.querySelector(".action-params");
    if (!params) return;
    const cmd = String(seed.command || "");
    if (params.querySelector('[data-p="script"]')) {
      fillScriptOptions(params.querySelector('[data-p="script"]'),
        cmd.startsWith("@script:") ? cmd.slice(8) : "");
    }
    params.querySelector('[data-p="cmd-mode"]')?.addEventListener("change", e => {
      const isScript = e.target.value === "script";
      params.querySelector('[data-p="script"]').classList.toggle("hidden", !isScript);
      params.querySelector('[data-p="command"]').classList.toggle("hidden", isScript);
    });
    params.querySelector("[data-script-manage]")?.addEventListener("click", () => {
      openScriptManager().then(sel => {
        if (sel) fillScriptOptions(params.querySelector('[data-p="script"]'), sel);
      });
    });
  };
  p.querySelectorAll(".action-row").forEach((row, i) => initActionRow(row, (rule.actions || [])[i] || {}));
  p.querySelectorAll("[data-wf-step]").forEach(btn => btn.onclick = () => {
    p.querySelectorAll("[data-wf-step]").forEach(b => b.classList.toggle("active", b === btn));
    p.querySelectorAll(".wf-step-panel").forEach(panel =>
      panel.classList.toggle("hidden", panel.dataset.panel !== btn.dataset.wfStep));
    updatePreview();
  });
  const updatePreview = () => {
    const box = p.querySelector("#wf-preview");
    if (!box) return;
    const name = p.querySelector("#re-name").value.trim() || "未命名工作流";
    const condCount = Array.from(p.querySelectorAll("#re-conds .cond-row")).filter(r =>
      r.querySelector('[data-c="field"]').value).length;
    const actionTypes = Array.from(p.querySelectorAll("#re-actions .action-row")).map(r =>
      S.meta?.actions?.[r.querySelector('[data-a="type"]').value] || r.querySelector('[data-a="type"]').value);
    const interval = p.querySelector("#re-interval").value || 120;
    box.innerHTML = `<b>流程预览</b><br>当「${esc(name)}」检测到 ${condCount} 个条件成立 → 执行 ${actionTypes.length ? actionTypes.map(esc).join("、") : "（尚未添加动作）"} → 每 ${esc(interval)} 秒自动扫描一次。`;
  };
  p.querySelector("#re-name").addEventListener("input", updatePreview);
  p.querySelector("#re-interval").addEventListener("input", updatePreview);
  p.querySelector("#re-add-cond").onclick = () => {
    p.querySelector("#re-conds").insertAdjacentHTML("beforeend", condRowHtml());
    const last = p.querySelector("#re-conds .cond-row:last-child");
    if (last) bindCondRow(last);
    hydrateIcons(p); bindRowRemove(p); updatePreview();
  };
  p.querySelectorAll("#re-conds .cond-row").forEach(bindCondRow);
  p.querySelector("#re-add-action").onclick = () => {
    p.querySelector("#re-actions").insertAdjacentHTML("beforeend", actionRowHtml());
    const last = p.querySelector("#re-actions .action-row:last-child");
    initActionRow(last, {});
    hydrateIcons(p); bindRowRemove(p); updatePreview();
  };
  bindRowRemove(p);
  updatePreview();
  p.querySelector("#re-save").onclick = async () => {
    const name = p.querySelector("#re-name").value.trim();
    if (!name) { toast("请填写工作流名称", "warning"); return; }
    const conditions = Array.from(p.querySelectorAll("#re-conds .cond-row")).map(row => ({
      field: row.querySelector('[data-c="field"]').value,
      operator: row.querySelector('[data-c="operator"]').value,
      value: collectCondValue(row),
    })).filter(c => c.field && (c.field !== "received_date" ||
      c.operator === "date_today" || (c.field === "received_date" && (
        (c.operator === "date_last_n_days" && c.value.days > 0) ||
        (c.operator === "date_between" ? (c.value.date && c.value.date2) : c.value.date)))));
    const actions = Array.from(p.querySelectorAll("#re-actions .action-row")).map(collectAction).filter(a => a.type);
    if (!actions.length) { toast("请至少添加一个动作", "warning"); return; }
    const payload = {
      id: rule.id, name, enabled: rule.enabled !== false,
      priority: Number(p.querySelector("#re-prio").value) || 100,
      condition: { type: p.querySelector("#re-ctype").value, conditions },
      actions,
      workflow: {
        description: p.querySelector("#re-desc").value.trim(),
        folder: p.querySelector("#re-folder").value.trim(),
        interval_seconds: Math.max(15, Number(p.querySelector("#re-interval").value) || 120),
        batch_size: Math.max(1, Math.min(50, Number(p.querySelector("#re-batch").value) || 50)),
        unread_only: p.querySelector("#re-unread").checked,
        mark_read_after: p.querySelector("#re-markread").checked,
      },
    };
    const saved = await tryCall("save_rule", payload);
    if (saved) { toast("自动化工作流已保存", "success"); closeModal(); loadRules(); }
  };
}
function collectAction(row) {
  const type = row.querySelector('[data-a="type"]').value;
  const a = { type };
  if (type === "run_command") {
    const mode = row.querySelector('[data-p="cmd-mode"]')?.value || "script";
    if (mode === "script") {
      const script = row.querySelector('[data-p="script"]')?.value || "";
      a.command = script ? "@script:" + script : "";
      a.args = {};
    } else {
      a.command = row.querySelector('[data-p="command"]')?.value || "";
    }
    return a;
  }
  row.querySelectorAll("[data-p]").forEach(el => {
    const key = el.dataset.p;
    if (el.type === "checkbox") a[key] = el.checked;
    else if (key === "value" && (type === "mark_read")) a[key] = el.value === "true";
    else if (key === "categories" || key === "to") a[key] = el.value;
    else a[key] = el.value;
  });
  return a;
}
async function fillScriptOptions(select, selected) {
  if (!select) return;
  const r = await tryCall("script_list");
  const items = r?.items || [];
  select.innerHTML = `<option value="">${items.length ? "选择脚本…" : "（暂无脚本，点「管理脚本」新建）"}</option>` +
    items.map(s => `<option value="${esc(s.name)}" ${s.name === selected ? "selected" : ""}>${esc(s.name)}</option>`).join("");
}

/* ---------- 自动化脚本库 ---------- */
async function renderScriptLib() {
  const box = $("#script-lib-list");
  if (!box) return;
  const r = await tryCall("script_list");
  const items = r?.items || [];
  $("#script-lib-dir").textContent = r?.dir || "";
  if (!items.length) {
    box.innerHTML = `<div class="empty-state">脚本目录还是空的。点「新建脚本」即可创建第一个自动化脚本，脚本会保存到 data/scripts/ 文件夹。</div>`;
    return;
  }
  box.innerHTML = items.map(s => `<div class="script-item" data-name="${esc(s.name)}">
    <div class="script-info">
      <b>${esc(s.name)}</b>
      <span class="muted">${esc(s.description || "（无说明，脚本首行注释可显示在这里）")}</span>
      <small class="muted">修改于 ${esc(s.modified.replace("T", " "))}</small>
    </div>
    <div class="script-ops">
      <button class="btn btn-ghost btn-sm" data-run="${esc(s.name)}">试运行</button>
      <button class="btn btn-soft btn-sm" data-edit="${esc(s.name)}">编辑</button>
      <button class="btn btn-danger btn-sm" data-del="${esc(s.name)}">删除</button>
    </div>
  </div>`).join("");
  $$("#script-lib-list [data-edit]").forEach(b => b.onclick = () => openScriptEditor(b.dataset.edit));
  $$("#script-lib-list [data-del]").forEach(b => b.onclick = () =>
    confirmModal("删除脚本", `确认删除脚本「${b.dataset.del}」？此操作不可恢复。`, async () => {
      if (await tryCall("script_delete", b.dataset.del)) { toast("脚本已删除", "success"); renderScriptLib(); }
    }));
  $$("#script-lib-list [data-run]").forEach(b => b.onclick = async () => {
    const r = await tryCall("script_test_run", b.dataset.run);
    if (r) toast(r.ok ? `脚本执行成功${r.output ? "：" + r.output.slice(0, 120) : ""}` : `脚本出错：${(r.error || "").slice(0, 160)}`, r.ok ? "success" : "error");
  });
}
async function openScriptEditor(name, onSaved) {
  // 独立窗口打开脚本编辑器（明暗主题与主应用同步）
  const r = await tryCall("open_script_editor", "mail", name || "");
  if (r) {
    toast(name ? "已在独立窗口打开脚本编辑器" : "已打开新建脚本编辑器", "info");
    renderScriptLib();
    if (onSaved) onSaved(name || "");
    return;
  }
  // 兜底：窗口不可用时退回内嵌编辑
  const p = openModal(`
    <div class="modal-title">${name ? "编辑脚本" : "新建脚本"}<button class="icon-btn" data-close-modal>${icon("close")}</button></div>
    <div class="form-grid" style="margin-bottom:10px">
      <label>脚本文件名<input id="se-name" type="text" value="${esc(name || "")}" placeholder="如：转发重要邮件.py" ${name ? "readonly" : ""}></label>
    </div>
    <textarea id="se-code" rows="18" spellcheck="false" style="width:100%;font-family:var(--mono,monospace);font-size:12.5px"></textarea>
    <div class="modal-foot">
      <button class="btn btn-ghost" data-close-modal>取消</button>
      <button class="btn btn-primary" id="se-save">保存脚本</button>
    </div>`, true);
  (async () => {
    if (name) {
      const r = await tryCall("script_read", name);
      if (r) p.querySelector("#se-code").value = r.content;
    }
  })();
  p.querySelector("#se-save").onclick = async () => {
    const n = p.querySelector("#se-name").value.trim();
    if (!n) { toast("请填写脚本文件名", "warning"); return; }
    const r = await tryCall("script_save", n, p.querySelector("#se-code").value);
    if (r) {
      toast("脚本已保存", "success"); closeModal(); renderScriptLib();
      if (onSaved) onSaved(r.name || (n.endsWith(".py") ? n : n + ".py"));
    }
  };
}
function openScriptManager() {
  return new Promise(resolve => openScriptEditor(null, n => resolve(n)));
}
function bindRowRemove(p) {
  p.querySelectorAll("[data-rm-cond]").forEach(b => b.onclick = () => b.closest(".cond-row").remove());
  p.querySelectorAll("[data-rm-action]").forEach(b => b.onclick = () => b.closest(".action-row").remove());
}

function openRuleTest(rule) {
  if (!rule) return;
  const p = openModal(`
    <div class="modal-title">测试规则：${esc(rule.name)}</div>
    <p class="muted" style="margin-bottom:12px">填写一封样例邮件，验证规则是否命中（不执行真实操作）。</p>
    <div class="form-grid">
      <label>主题<input id="rt-subject" type="text" value="发票报销申请"></label>
      <label>发件人邮箱<input id="rt-sender" type="text" value="finance@contoso.com"></label>
      <label>正文<input id="rt-body" type="text" value="请查收本月发票"></label>
      <label class="toggle-inline"><input type="checkbox" id="rt-attach" checked><span class="track"></span>有附件</label>
      <label class="toggle-inline"><input type="checkbox" id="rt-read"><span class="track"></span>已读</label>
      <label>重要性<select id="rt-imp"><option>Normal</option><option>High</option><option>Low</option></select></label>
    </div>
    <div id="rt-result" style="margin-top:14px"></div>
    <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>关闭</button>
    <button class="btn btn-primary" id="rt-run">运行测试</button></div>`);
  p.querySelector("#rt-run").onclick = async () => {
    const msg = {
      subject: p.querySelector("#rt-subject").value,
      sender_email: p.querySelector("#rt-sender").value,
      sender: p.querySelector("#rt-sender").value,
      body: p.querySelector("#rt-body").value,
      has_attachment: p.querySelector("#rt-attach").checked,
      is_read: p.querySelector("#rt-read").checked,
      importance: p.querySelector("#rt-imp").value,
      categories: [], ts: new Date().toISOString(),
    };
    const r = await tryCall("test_rule", rule, msg);
    if (r) {
      p.querySelector("#rt-result").innerHTML = r.matched
        ? `<div class="notice" style="background:rgba(52,211,153,.1);border-color:rgba(52,211,153,.4);color:var(--ok)">✓ 命中！将执行动作：${esc((r.outcome.actions?.[0]?.actions || []).join(", "))}</div>`
        : `<div class="notice">✗ 未命中：样例邮件不满足规则条件。</div>`;
    }
  };
}

/* ---------- 自动化工作流中心（统一入口） ---------- */
async function loadWorkflowHub() {
  await loadRules();
  await Promise.allSettled([loadWorkflow(), loadAutomation(), renderScriptLib()]);
}

/* ---------- 浏览器网页上传（v2.0） ---------- */
function brShow(text) {
  const el = $("#br-output");
  if (el) el.textContent = text;
}
async function loadBrowserView() {
  const r = await tryCall("browser_config");
  if (!r) return;
  const el = $("#browser-avail");
  if (el) {
    el.textContent = r.available ? `✓ ${r.available_channel || "Chromium"} 可用` : "✗ 浏览器内核不可用";
    el.style.color = r.available ? "var(--ok)" : "var(--err)";
  }
  const c = r.config || {};
  const set = (id, v) => { const n = $(id); if (n && !n.value) n.value = v ?? ""; };
  set("#br-url", c.last_url);
  set("#br-upload-sel", c.last_upload_selector);
  set("#br-confirm-sel", c.last_confirm_selector);
  set("#br-wait-sel", c.last_wait_selector);
  set("#br-result-sel", c.last_result_selector);
  set("#br-file", c.last_file_path);
  $("#br-timeout").value = c.timeout_seconds ?? 30;
  $("#br-retries").value = c.retries ?? 1;
  $("#br-headless").checked = c.headless !== false;
}
function collectBrowserForm() {
  return {
    url: $("#br-url").value.trim(),
    upload_selector: $("#br-upload-sel").value.trim(),
    file_path: $("#br-file").value.trim(),
    confirm_selector: $("#br-confirm-sel").value.trim(),
    wait_selector: $("#br-wait-sel").value.trim(),
    result_selector: $("#br-result-sel").value.trim(),
    headless: $("#br-headless").checked,
    timeout: Number($("#br-timeout").value) || 30,
    retries: Number($("#br-retries").value) || 1,
  };
}

/* ---------- 工作流执行资源 ---------- */
async function loadWorkflow() {
  const st = await tryCall("get_state");
  if (!st) return;
  const wf = st.config.workflow;
  $("#wf-attach-dir").value = wf.attachment_dir || "";
  $("#wf-export-dir").value = wf.export_dir || "";
  $("#wf-output-dir").value = wf.script_output_dir || "";
  $("#wf-webhook-timeout").value = wf.webhook_timeout ?? 10;
  $("#wf-command-timeout").value = wf.command_timeout ?? 60;
  $("#wf-allow-command").checked = !!wf.allow_command_action;
  const descs = {
    move: "将邮件移动到指定文件夹", copy: "复制邮件到指定文件夹", delete: "删除邮件（可选彻底删除）",
    mark_read: "标记已读或未读", flag: "设置/清除旗标", categorize: "设置邮件分类标签",
    forward: "转发给指定收件人", reply: "按模板自动回复发件人", save_attachments: "保存附件到本地目录",
    webhook: "向外部 URL 推送邮件事件", run_command: "执行本地命令（高风险，需启用）", stop: "停止后续规则执行",
  };
  $("#action-catalog").innerHTML = Object.entries(S.meta?.actions || {}).map(([k, v]) =>
    `<div class="cat-item"><div class="cat-name">${esc(v)}</div><div class="cat-desc">${esc(descs[k] || "")}</div></div>`).join("");
}

/* ---------- 自动化 ---------- */
async function loadAutomation() {
  const st = await tryCall("get_state");
  if (st) {
    const a = st.config.automation;
    $("#auto-folder").value = a.folder || "inbox";
    $("#auto-interval").value = a.interval_seconds ?? 120;
    $("#auto-batch").value = a.batch_size ?? 50;
    $("#auto-unread").checked = a.unread_only !== false;
    $("#auto-markread").checked = !!a.mark_read_after;
  }
  const status = await tryCall("get_automation");
  if (status) {
    $("#btn-auto-toggle").textContent = status.running ? "停止引擎" : "启动引擎";
    $("#btn-auto-toggle").className = "btn btn-sm " + (status.running ? "btn-danger" : "btn-primary");
    $("#auto-status").innerHTML = kv([
      ["引擎状态", status.running ? "运行中" : "已停止"],
      ["执行轮次", status.cycles ?? 0],
      ["上次执行", status.last_run || "—"],
      ["下次执行", status.next_run || "—"],
      ["累计处理", status.stats?.processed ?? 0],
      ["累计命中", status.stats?.matched ?? 0],
      ["动作成功", status.stats?.actions_ok ?? 0],
      ["动作失败", status.stats?.actions_failed ?? 0],
      ["最近错误", status.last_error || "无"],
    ]);
    const last = status.last_result;
    $("#auto-last").innerHTML = last
      ? (last.details && last.details.length
        ? last.details.map(d => `<div class="mini-item"><div class="mi-title">${esc(d.subject)}</div><div class="mi-sub">命中工作流：${esc(d.workflow || d.rules.join(", "))}</div></div>`).join("")
        : emptyMini(`本轮扫描 ${last.scanned ?? 0} 封，命中 ${last.matched ?? 0} 封${last.note ? "（" + last.note + "）" : ""}`))
      : emptyMini("尚未执行");
    updateAutomationChip(status.running);
  }
}

/* ---------- 设置 ---------- */
async function loadSettings() {
  const st = await tryCall("get_state");
  if (!st) return;
  const s = st.config.server, ui = st.config.ui, lg = st.config.logging;
  $("#s-email").value = s.email || "";
  $("#s-server").value = s.server || "";
  $("#s-auth").value = s.auth_type || "ntlm";
  $("#s-username").value = s.username || "";
  $("#s-password").value = "";
  $("#s-password").placeholder = st.has_password ? "已保存（留空不修改）" : "请输入密码";
  $("#s-access").value = s.access_type || "delegate";
  $("#s-keyring").checked = s.use_keyring !== false;
  $("#s-verify").checked = s.verify_ssl !== false;
  $("#s-timeout").value = s.request_timeout ?? 60;
  $("#s-tenant").value = s.tenant_id || "";
  $("#s-client").value = s.client_id || "";
  $("#s-secret").value = "";
  $("#s-scope").value = s.oauth_scope || "https://outlook.office365.com/.default";
  const vsel = $("#s-version");
  vsel.innerHTML = '<option value="">自动协商</option>' + (st.meta?.versions || []).map(v => `<option value="${v}" ${s.version === v ? "selected" : ""}>${v}</option>`).join("");
  $("#ui-theme").value = ui.theme || "dark";
  $("#ui-pagesize").value = ui.page_size ?? 25;
  $("#ui-anim").checked = ui.animations !== false;
  $("#log-debug").checked = !!lg.debug;
  $("#log-console").checked = lg.console !== false;
  if ($("#p-default-view")) $("#p-default-view").value = ui.default_view || "dashboard";
  if ($("#p-density")) $("#p-density").value = ui.density || "comfortable";
  if ($("#p-font-size")) $("#p-font-size").value = ui.font_size || 13;
  if ($("#p-show-preview")) $("#p-show-preview").checked = ui.show_preview !== false;
  renderNavVisibility(ui);
  if ($("#p-anim")) $("#p-anim").checked = ui.animations !== false;
  $("#accent-picker").innerHTML = ACCENTS.map(([name, color]) =>
    `<span class="accent-dot ${ui.accent === name ? "active" : ""}" data-accent="${name}" style="background:${color}" title="${name}"></span>`).join("");
  $$("#accent-picker .accent-dot").forEach(d => d.onclick = () => {
    $$("#accent-picker .accent-dot").forEach(x => x.classList.remove("active"));
    d.classList.add("active");
    document.documentElement.dataset.accent = d.dataset.accent;
  });
  toggleAuthFields();
  // v1.2 代理与模式
  const p = st.config.proxy || {};
  $("#s-proxy-mode").value = p.mode || "system";
  $("#s-proxy-url").value = p.url || "";
  $("#s-proxy-follow").checked = p.auth_follow !== false;
  $("#s-proxy-bypass").checked = p.bypass_local !== false;
  toggleProxyRows("s");
  $("#s-mode-ews").classList.toggle("active", S.mode === "ews");
  $("#s-mode-outlook").classList.toggle("active", S.mode === "outlook");
  $("#s-outlook-hint").classList.toggle("hidden", S.mode !== "outlook");
  const sys = (S.proxyInfo?.system_proxies?.https) || (S.proxyInfo?.system_proxies?.http) || "未配置（直连）";
  $("#s-proxy-status").innerHTML = `系统代理：<b>${esc(sys)}</b> · 当前 Windows 用户：<b>${esc(S.windowsUser)}</b>`;
}
function toggleProxyRows(prefix) {
  const mode = $(`#${prefix}-proxy-mode`).value;
  $(`#${prefix}-row-proxy-url`).classList.toggle("hidden", mode !== "manual");
}
async function saveProxyFrom(prefix) {
  const proxy = {
    mode: $(`#${prefix}-proxy-mode`).value,
    url: $(`#${prefix}-proxy-url`).value.trim(),
    auth_follow: $(`#${prefix}-proxy-follow`).checked,
    bypass_local: $(`#${prefix}-proxy-bypass`).checked,
  };
  const saved = await tryCall("save_proxy_settings", proxy);
  if (saved) {
    S.config.proxy = proxy;
    const applied = await tryCall("apply_proxy");
    toast(applied ? `代理已应用：${applied.effective}` : "代理设置已保存", "success");
    if (S.view === "settings") loadSettings();
  }
  return saved;
}
function toggleAuthFields() {
  const auth = $("#s-auth").value;
  const isOAuth = auth === "oauth_client_credentials";
  const isWindows = auth === "windows";
  $("#oauth-fields").classList.toggle("hidden", !isOAuth);
  $("#row-username").classList.toggle("hidden", isOAuth || isWindows);
  $("#row-password").classList.toggle("hidden", isOAuth || isWindows);
}
function collectServer() {
  return {
    email: $("#s-email").value.trim(), server: $("#s-server").value.trim(),
    auth_type: $("#s-auth").value, username: $("#s-username").value.trim(),
    password: $("#s-password").value, version: $("#s-version").value,
    access_type: $("#s-access").value, use_keyring: $("#s-keyring").checked,
    verify_ssl: $("#s-verify").checked, request_timeout: Number($("#s-timeout").value) || 60,
    tenant_id: $("#s-tenant").value.trim(), client_id: $("#s-client").value.trim(),
    client_secret: $("#s-secret").value, oauth_scope: $("#s-scope").value.trim(),
  };
}

/* ---------- 日志 ---------- */
function startLogPolling() {
  stopLogPolling();
  pollLogs();
  S.logTimer = setInterval(pollLogs, 1500);
}
function stopLogPolling() { if (S.logTimer) { clearInterval(S.logTimer); S.logTimer = null; } }
async function pollLogs() {
  if (S.logPaused) return;
  const level = $("#log-level").value;
  const logs = await tryCall("get_logs", S.logSince, 500, level);
  if (!logs || !logs.length) return;
  const box = $("#log-console");
  const frag = logs.map(l =>
    `<div class="log-line"><span class="log-time">${esc(l.time)}</span><span class="log-level ${l.level}">${l.level}</span><span class="log-logger">${esc(l.logger)}</span><span class="log-msg">${esc(l.message)}</span></div>`).join("");
  box.insertAdjacentHTML("beforeend", frag);
  S.logSince = logs[logs.length - 1].id;
  while (box.children.length > 2000) box.removeChild(box.firstChild);
  if ($("#log-autoscroll").checked) box.scrollTop = box.scrollHeight;
}

/* ---------- v2.1 通知中心 ---------- */
function renderNotifyPanel(data) {
  const box = $("#notify-list");
  if (!box) return;
  if (!data || !data.items || !data.items.length) {
    box.innerHTML = `<div class="empty-state">暂无通知。自动化命中、处理失败、脚本与浏览器任务的提示都会汇总在这里。</div>`;
  } else {
    box.innerHTML = data.items.map(n => `
      <div class="notify-item level-${n.level}">
        <div class="notify-msg">${esc(n.message)}</div>
        <div class="notify-meta">${esc(n.ts)}${n.source ? " · " + esc(n.source) : ""}</div>
      </div>`).join("");
  }
  const badge = $("#notify-badge");
  if (badge) {
    const unread = data.unread || 0;
    badge.classList.toggle("hidden", unread === 0);
    badge.textContent = unread > 99 ? "99+" : String(unread);
  }
}
async function refreshNotifications(markRead = false) {
  const data = await tryCall("notifications_list", 100);
  if (!data) return;
  if (markRead) { await tryCall("notifications_read_all"); data.unread = 0; }
  renderNotifyPanel(data);
}
function toggleNotifyPanel() {
  const panel = $("#notify-panel");
  if (!panel) return;
  if (panel.classList.contains("hidden")) {
    panel.classList.remove("hidden");
    refreshNotifications(true);
  } else hideNotifyPanel();
}
function hideNotifyPanel() { $("#notify-panel")?.classList.add("hidden"); }
document.addEventListener("click", e => {
  const panel = $("#notify-panel");
  if (panel && panel.classList.contains("hidden")) return;
  if (e.target.closest("#notify-panel") || e.target.closest("#btn-notify")) return;
  hideNotifyPanel();
});

/* ---------- 事件绑定 ---------- */
function bindEvents() {
  $$(".nav-item").forEach(b => b.onclick = () => switchView(b.dataset.view));
  $("#btn-save-paths").onclick = () => saveAllPaths();
  $$("[data-path-pick]").forEach(b => b.onclick = () => pickInto("#" + b.dataset.pathPick));
  $("#btn-export-settings").onclick = () => exportAllSettings();
  $("#btn-import-settings").onclick = () => importAllSettings();
  $("#btn-save-personal").onclick = async () => {
    const ui = {
      default_view: $("#p-default-view").value,
      density: $("#p-density").value,
      font_size: Number($("#p-font-size").value) || 13,
      show_preview: $("#p-show-preview").checked,
      animations: $("#p-anim").checked,
    };
    const r = await tryCall("save_settings", {}, ui);
    if (r) { applyPersonal(ui); applyTheme(ui.theme || document.documentElement.dataset.theme,
                                            document.documentElement.dataset.accent, ui.animations);
             toast("个性化设置已保存", "success"); }
  };
  $("#btn-theme").onclick = async () => {
    const cur = document.documentElement.dataset.theme;
    const next = cur === "dark" ? "light" : "dark";
    applyTheme(next, document.documentElement.dataset.accent, document.documentElement.dataset.motion !== "off");
    await tryCall("save_settings", {}, { theme: next });
  };
  $("#btn-refresh").onclick = () => switchView(S.view);
  $("#btn-connect").onclick = async () => {
    if (S.connected) { await tryCall("disconnect"); setConnected(false); toast("已断开连接", "info"); switchView(S.view); }
    else {
      const st = await tryCall("get_state");
      if (!st?.config?.server?.email) { toast("请先在设置中填写邮箱与服务器", "warning"); switchView("settings"); return; }
      toast("正在连接服务器…", "info");
      const r = await tryCall("connect");
      if (r) { setConnected(true, r.email, r.server); toast(`已连接 ${r.email}`, "success"); switchView(S.view); }
    }
  };
  // 邮件搜索
  $("#btn-run-search").onclick = () => runMailSearch();
  $("#btn-search-reset").onclick = () => {
    $("#search-subject").value = "";
    $("#search-date-from").value = "";
    $("#search-date-to").value = "";
    $("#search-unread").checked = false;
    $("#search-folder").value = "inbox";
    $("#search-list").innerHTML = `<div class="empty-state">条件已清空，点击「开始查找」执行搜索</div>`;
    $("#search-count").textContent = "尚未搜索";
  };
  ["#search-subject", "#search-date-from", "#search-date-to"].forEach(sel => {
    $(sel).addEventListener("keydown", e => { if (e.key === "Enter") runMailSearch(); });
  });
  // 邮件
  $("#btn-mail-refresh").onclick = () => { loadMessages(); loadFolders(); };
  $("#mail-search").addEventListener("keydown", e => { if (e.key === "Enter") { S.search = e.target.value.trim(); S.page = 1; loadMessages(); } });
  $("#chk-unread-only").onchange = e => { S.unreadOnly = e.target.checked; S.page = 1; loadMessages(); };
  $("#chk-select-all").onchange = e => {
    S.selected.clear();
    if (e.target.checked) S.messages.forEach(m => S.selected.add(m.id));
    loadMessages();
  };
  $("#page-prev").onclick = () => { if (S.page > 1) { S.page--; loadMessages(); } };
  $("#page-next").onclick = () => { S.page++; loadMessages(); };
  $$("[data-bulk]").forEach(b => b.onclick = () => doBulk(b.dataset.bulk));
  $("#btn-new-folder").onclick = () => {
    const p = openModal(`<div class="modal-title">新建文件夹</div>
      <div class="form-grid"><label>父文件夹<input id="nf-parent" type="text" value="root" placeholder="root 或文件夹名"></label>
      <label>名称<input id="nf-name" type="text" placeholder="新文件夹名称"></label></div>
      <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>取消</button><button class="btn btn-primary" id="nf-ok">创建</button></div>`);
    p.querySelector("#nf-ok").onclick = async () => {
      const name = p.querySelector("#nf-name").value.trim();
      if (!name) { toast("请填写名称", "warning"); return; }
      const r = await tryCall("create_folder", p.querySelector("#nf-parent").value.trim() || "root", name);
      if (r) { toast("文件夹已创建", "success"); closeModal(); loadFolders(); }
    };
  };
  // 阅读抽屉
  $("#r-reply").onclick = () => { setComposeMode("reply", S.reader); closeReader(); switchView("compose"); };
  $("#r-reply-all").onclick = async () => {
    if (!S.reader) return;
    const body = prompt("回复内容（全部答复）：");
    if (body === null) return;
    const r = await tryCall("reply_mail", S.reader.id, S.reader.change_key, body, false, true);
    if (r) { toast("已全部回复", "success"); closeReader(); }
  };
  $("#r-forward").onclick = () => { setComposeMode("forward", S.reader); closeReader(); switchView("compose"); };
  $("#r-read-toggle").onclick = () => readerAction(S.reader?.is_read ? "unread" : "read");
  $("#r-flag").onclick = () => readerAction(S.reader?.flag === "Flagged" ? "unflag" : "flag");
  $("#r-move").onclick = async () => { const f = await pickFolderModal(); if (f) readerAction("move", f); };
  $("#r-delete").onclick = () => confirmModal("删除邮件", "确认将此邮件移入「已删除邮件」？", () => readerAction("delete"));
  $("#r-attachments").onclick = async () => {
    if (!S.reader) return;
    const r = await tryCall("save_attachments", S.reader.id, S.reader.change_key, "");
    if (r) toast(`已保存 ${r.saved.length} 个附件到 ${r.dir}`, "success");
  };
  $("#r-run-rules").onclick = async () => {
    if (!S.reader) return;
    const r = await tryCall("run_rules_on_message", S.reader.id, S.reader.change_key);
    if (r) { toast(r.matched.length ? `命中规则：${r.matched.join(", ")}` : "没有规则命中此邮件", r.matched.length ? "success" : "info"); closeReader(); loadMessages(); }
  };
  $("#r-snooze").onclick = openSnoozeModal;
  $("#r-followup").onclick = openFollowupModal;
  $("#r-unsub").onclick = openUnsubModal;
  $("#r-eml").onclick = async () => {
    if (!S.reader) return;
    const r = await tryCall("export_eml", S.reader.id, S.reader.change_key);
    if (r) toast("EML 已导出到 " + r.path, "success");
  };
  $("#r-junk").onclick = () => confirmModal("标记垃圾邮件", "将此邮件移入垃圾邮件并把发件人加入阻止列表？", async () => {
    if (!S.reader) return;
    const r = await tryCall("mark_junk", S.reader.id, S.reader.change_key);
    if (r) { toast("已标记为垃圾邮件", "success"); closeReader(); loadMessages(); loadFolders(); }
  });
  // 撰写
  $("#compose-mode-new").onclick = () => setComposeMode("new");
  $("#compose-mode-reply").onclick = () => setComposeMode("reply", S.reader);
  $("#compose-mode-forward").onclick = () => setComposeMode("forward", S.reader);
  $("#btn-attach").onclick = async () => {
    const files = await tryCall("pick_files");
    if (files && files.length) { S.compose.attachments.push(...files); renderAttachList(); }
  };
  $("#btn-send").onclick = sendCompose;
  $("#btn-schedule-send").onclick = scheduleCompose;
  $("#btn-save-template").onclick = () => openTemplateEditor({
    name: "", subject: $("#c-subject").value, body: $("#c-body").value, html: $("#c-html").checked });
  // 效率中心 / 分析 / 自动答复
  $("#btn-new-template").onclick = () => openTemplateEditor(null);
  $("#btn-an-refresh").onclick = loadAnalytics;
  $("#an-unread-only").onchange = loadAnalytics;
  $("#btn-oof-load").onclick = loadOof;
  $("#btn-oof-save").onclick = saveOof;
  // 自动化工作流
  $("#btn-new-workflow").onclick = () => openRuleEditor(null);
  $("#btn-script-new") && ($("#btn-script-new").onclick = () => openScriptEditor(null));
  $("#btn-export-workflow").onclick = async () => {
    const rules = await tryCall("list_rules");
    const r = await tryCall("export_data", "rules", JSON.stringify(rules || [], null, 2));
    if (r) toast("工作流规则已导出到 " + r.path, "success");
  };
  $("#btn-import-workflow").onclick = () => {
    const p = openModal(`<div class="modal-title">导入自动化工作流</div>
      <p class="muted" style="margin-bottom:10px">粘贴工作流规则 JSON 数组（可由「导出」生成）。</p>
      <textarea id="import-text" rows="10" placeholder='[{"name":...}]'></textarea>
      <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>取消</button><button class="btn btn-primary" id="import-ok">导入</button></div>`);
    p.querySelector("#import-ok").onclick = async () => {
      const r = await tryCall("import_rules", p.querySelector("#import-text").value);
      if (r) { toast(`已导入 ${r.imported} 套工作流`, "success"); closeModal(); loadRules(); }
    };
  };
  // 工作流
  $$("[data-pick]").forEach(b => b.onclick = async () => {
    const dir = await tryCall("pick_folder");
    if (dir) $("#" + b.dataset.pick).value = dir;
  });
  // 浏览器上传：文件选择
  $$("[data-pick-file]").forEach(b => b.onclick = async () => {
    const files = await tryCall("pick_files");
    if (files && files.length) $("#" + b.dataset.pickFile).value = files[0];
  });
  $("#btn-save-workflow").onclick = async () => {
    const r = await tryCall("save_settings", {}, null, {
      attachment_dir: $("#wf-attach-dir").value, export_dir: $("#wf-export-dir").value,
      script_output_dir: $("#wf-output-dir").value,
      webhook_timeout: Number($("#wf-webhook-timeout").value) || 10,
      command_timeout: Number($("#wf-command-timeout").value) || 60,
      allow_command_action: $("#wf-allow-command").checked,
    });
    if (r) toast("工作流设置已保存", "success");
  };
  // 自动化
  $("#btn-save-auto").onclick = async () => {
    const r = await tryCall("save_automation", {
      folder: $("#auto-folder").value.trim() || "inbox",
      interval_seconds: Number($("#auto-interval").value) || 120,
      batch_size: Number($("#auto-batch").value) || 50,
      unread_only: $("#auto-unread").checked, mark_read_after: $("#auto-markread").checked,
    });
    if (r) toast("自动化设置已保存", "success");
  };
  $("#btn-auto-toggle").onclick = async () => {
    const status = await tryCall("get_automation");
    if (status?.running) { await tryCall("stop_automation"); toast("自动化已停止", "info"); }
    else { const r = await tryCall("start_automation"); if (r) toast("自动化已启动", "success"); }
    loadAutomation();
  };
  $("#btn-auto-now").onclick = async () => { const r = await tryCall("run_automation_now"); if (r) loadAutomation(); };
  $("#dash-run-now").onclick = async () => { const r = await tryCall("run_automation_now"); if (r) loadDashboard(); };
  // 浏览器网页上传（v2.0）
  $("#br-run").onclick = async () => {
    const payload = collectBrowserForm();
    if (!payload.url || !payload.upload_selector || !payload.file_path) {
      toast("请填写网页地址、上传按钮选择器与文件路径", "warning"); return;
    }
    brShow("正在执行上传…");
    const r = await tryCall("browser_upload", payload);
    if (r) brShow(r.ok ? `✓ ${r.message}\n步骤：\n  ${(r.steps || []).join("\n  ")}`
                        : `✗ ${r.message}\n步骤：\n  ${(r.steps || []).join("\n  ")}`);
  };
  $("#br-verify").onclick = async () => {
    const f = collectBrowserForm();
    if (!f.url || !f.upload_selector) { toast("请先填写网页地址与上传按钮选择器", "warning"); return; }
    if (!f.confirm_selector) { toast("请一并填写确认提交按钮选择器再验证", "warning"); return; }
    brShow("正在验证上传按钮 + 确认提交按钮…");
    const r = await tryCall("browser_verify_selector", f.url, f.upload_selector, f.confirm_selector,
                            Number($("#br-timeout").value) || 15, f.headless);
    if (r) brShow((r.ok ? "✓ 全部选择器有效\n" : "✗ 存在无效选择器\n") + r.message);
  };
  $("#br-save").onclick = async () => {
    const f = collectBrowserForm();
    const r = await tryCall("save_browser_config", {
      headless: f.headless, timeout_seconds: f.timeout, retries: f.retries,
      last_url: f.url, last_upload_selector: f.upload_selector,
      last_confirm_selector: f.confirm_selector, last_wait_selector: f.wait_selector,
      last_result_selector: f.result_selector, last_file_path: f.file_path,
    });
    if (r) toast("浏览器上传配置已保存，下次打开自动带出", "success");
  };
  $("#br-check").onclick = async () => {
    brShow("正在检测浏览器内核…");
    const r = await tryCall("browser_check");
    if (r) brShow(r.ok ? `✓ ${r.message}` : `✗ ${r.message}`);
  };
  $("#br-clear").onclick = () => { $("#br-output").textContent = ""; };
  // 设置
  $("#s-auth").onchange = toggleAuthFields;
  $("#btn-settings-connect").onclick = async () => {
    const saved = await tryCall("save_settings", collectServer());
    if (!saved) return;
    toast("配置已保存，正在连接…", "info");
    const r = await tryCall("connect");
    if (r) { setConnected(true, r.email, r.server); toast(`已连接 ${r.email}`, "success"); }
    refreshState();
  };
  $("#btn-save-ui").onclick = async () => {
    const accent = $("#accent-picker .accent-dot.active")?.dataset.accent || "indigo";
    const ui = { theme: $("#ui-theme").value, accent, animations: $("#ui-anim").checked, page_size: Number($("#ui-pagesize").value) || 25 };
    const r = await tryCall("save_settings", {}, ui);
    if (r) { applyTheme(ui.theme, ui.accent, ui.animations); S.pageSize = ui.page_size; toast("外观已保存", "success"); }
  };
  $("#btn-save-nav").onclick = async () => {
    const nav_visibility = {};
    $$("#nav-visibility-list input[data-nav-view]").forEach(input => {
      nav_visibility[input.dataset.navView] = input.checked;
    });
    const r = await tryCall("save_settings", {}, { nav_visibility });
    if (r) {
      applyNavVisibility({ nav_visibility });
      toast("左侧应用显示设置已保存", "success");
    }
  };
  $("#btn-save-log").onclick = async () => {
    const r = await tryCall("save_settings", {}, null, null, { debug: $("#log-debug").checked, console: $("#log-console").checked });
    if (r) toast("日志设置已保存", "success");
  };
  // 日志
  $("#log-level").onchange = () => { $("#log-console").innerHTML = ""; S.logSince = 0; pollLogs(); };
  $("#btn-log-pause").onclick = e => { S.logPaused = !S.logPaused; e.target.textContent = S.logPaused ? "继续" : "暂停"; };
  $("#btn-log-clear").onclick = async () => { await tryCall("clear_logs"); $("#log-console").innerHTML = ""; S.logSince = 0; };
  // v2.1：日志保存 / 导出
  $("#btn-log-save").onclick = async () => {
    const path = await tryCall("pick_save_file", `运行日志_${new Date().toISOString().slice(0, 10)}.log`);
    if (!path) return;
    const r = await tryCall("logs_save", path, $("#log-level").value);
    if (r) toast(`已保存 ${r.count} 条日志到 ${r.path}`, "success");
  };
  $("#btn-log-export").onclick = async () => {
    const r = await tryCall("logs_export", $("#log-level").value);
    if (r) toast(`已导出 ${r.count} 条日志到 ${r.path}`, "success");
  };
  // v1.2 欢迎页
  $("#w-mode-ews").onclick = () => { W.mode = "ews"; welcomeSync(); };
  $("#w-mode-outlook").onclick = () => { W.mode = "outlook"; welcomeSync(); };
  $("#w-auth").onchange = welcomeSync;
  $("#w-proxy-mode").onchange = welcomeSync;
  $("#btn-w-detect").onclick = detectOutlookStores;
  $("#btn-w-enter").onclick = enterFromWelcome;
  $("#btn-welcome-close").onclick = closeWelcome;
  $("#btn-welcome").onclick = () => openWelcome(true);
  $("#btn-open-welcome").onclick = () => openWelcome(true);
  // v1.2 设置页模式与代理
  $("#s-mode-ews").onclick = async () => {
    const r = await tryCall("set_mode", "ews");
    if (r) { toast("已切换到 EWS 直连模式", "success"); await refreshState(); loadSettings(); }
  };
  $("#s-mode-outlook").onclick = async () => {
    const r = await tryCall("set_mode", "outlook");
    if (r) { toast("已切换到 Outlook 桥接模式（请在欢迎页探测并选择邮箱）", "success"); await refreshState(); loadSettings(); }
  };
  $("#s-proxy-mode").onchange = () => toggleProxyRows("s");
  $("#btn-save-proxy").onclick = () => saveProxyFrom("s");
  // 键盘
  document.addEventListener("keydown", e => {
    if (e.key === "Escape") { closeReader(); closeModal(); hideNotifyPanel(); }
  });
  // v2.1：通知中心
  $("#btn-notify").onclick = toggleNotifyPanel;
  $("#notify-close").onclick = hideNotifyPanel;
  $("#notify-clear").onclick = async () => {
    await tryCall("notifications_clear");
    renderNotifyPanel({ items: [], unread: 0, total: 0 });
  };
  // v2.1：邮件视图快捷键（j/k 上一封下一封，r 回复，f 转发）
  document.addEventListener("keydown", e => {
    if (S.view !== "mail" || e.ctrlKey || e.metaKey || e.altKey) return;
    const tag = ((document.activeElement && document.activeElement.tagName) || "").toLowerCase();
    if (["input", "textarea", "select"].includes(tag)) return;
    if (!S.messages || !S.messages.length) return;
    const idx = S.reader ? S.messages.findIndex(m => m.id === S.reader.id) : -1;
    if (e.key === "j" || e.key === "J") {
      e.preventDefault();
      const next = S.messages[Math.min(S.messages.length - 1, idx < 0 ? 0 : idx + 1)];
      if (next) openReader(next.id, next.change_key);
    } else if (e.key === "k" || e.key === "K") {
      e.preventDefault();
      const prev = S.messages[Math.max(0, idx < 0 ? 0 : idx - 1)];
      if (prev) openReader(prev.id, prev.change_key);
    } else if (S.reader && (e.key === "r" || e.key === "R")) {
      e.preventDefault();
      setComposeMode("reply", S.reader);
      closeReader();
    } else if (S.reader && (e.key === "f" || e.key === "F")) {
      e.preventDefault();
      setComposeMode("forward", S.reader);
      closeReader();
    }
  });
}

/* ---------- v1.2 欢迎页 ---------- */
const W = { mode: "ews", stores: [], selectedStore: "" };

async function openWelcome(canClose) {
  const st = await tryCall("get_state");
  if (st) {
    S.config = st.config; S.meta = st.meta; S.mode = st.mode;
    S.windowsUser = st.windows_user; S.proxyInfo = st.proxy_info;
  }
  const cfg = S.config || {};
  const s = cfg.server || {}, p = cfg.proxy || {};
  W.mode = S.mode || "ews";
  $("#w-email").value = s.email || "";
  $("#w-server").value = s.server || "";
  $("#w-auth").value = s.auth_type || "windows";
  $("#w-username").value = s.username || "";
  $("#w-password").value = "";
  $("#w-verify").checked = s.verify_ssl !== false;
  $("#w-keyring").checked = s.use_keyring !== false;
  $("#w-tenant").value = s.tenant_id || "";
  $("#w-client").value = s.client_id || "";
  $("#w-secret").value = "";
  $("#w-version").innerHTML = '<option value="">自动协商</option>' +
    (S.meta?.versions || []).map(v => `<option value="${v}" ${s.version === v ? "selected" : ""}>${v}</option>`).join("");
  $("#w-proxy-mode").value = p.mode || "system";
  $("#w-proxy-url").value = p.url || "";
  $("#w-proxy-follow").checked = p.auth_follow !== false;
  $("#w-proxy-bypass").checked = p.bypass_local !== false;
  $("#w-winuser").textContent = S.windowsUser || "(未知)";
  const sys = S.proxyInfo?.system_proxies?.https || S.proxyInfo?.system_proxies?.http || "未配置（将直连）";
  $("#w-sysproxy").textContent = sys;
  $("#w-store-list").innerHTML = "";
  $("#w-detect-status").textContent = "请先打开 Outlook Classic 并登录邮箱";
  W.selectedStore = cfg.outlook?.store_id || "";
  $("#btn-welcome-close").classList.toggle("hidden", !canClose);
  welcomeSync();
  $("#welcome").classList.remove("hidden");
  $("#app").classList.add("hidden");
}
function welcomeSync() {
  $("#w-mode-ews").classList.toggle("active", W.mode === "ews");
  $("#w-mode-outlook").classList.toggle("active", W.mode === "outlook");
  $("#w-ews-fields").classList.toggle("hidden", W.mode !== "ews");
  $("#w-outlook-fields").classList.toggle("hidden", W.mode !== "outlook");
  const auth = $("#w-auth").value;
  const manual = auth === "ntlm" || auth === "basic" || auth === "digest";
  $("#w-row-username").classList.toggle("hidden", !manual);
  $("#w-row-password").classList.toggle("hidden", !manual);
  $("#w-oauth-fields").classList.toggle("hidden", auth !== "oauth_client_credentials");
  $("#w-windows-hint").classList.toggle("hidden", auth !== "windows");
  const pm = $("#w-proxy-mode").value;
  $("#w-row-proxy-url").classList.toggle("hidden", pm !== "manual");
  $("#w-row-proxy-follow").classList.toggle("hidden", pm !== "manual");
  $("#w-row-proxy-bypass").classList.toggle("hidden", pm !== "manual");
}
function closeWelcome() {
  $("#welcome").classList.add("hidden");
  $("#app").classList.remove("hidden");
}
async function detectOutlookStores() {
  $("#w-detect-status").textContent = "正在探测 Outlook 会话…";
  const r = await tryCall("detect_outlook");
  if (!r) { $("#w-detect-status").textContent = "探测失败，请确认 Outlook Classic 已打开"; return; }
  W.stores = r.stores || [];
  if (!W.stores.length) {
    $("#w-detect-status").textContent = "Outlook 已运行，但未找到邮箱存储";
    $("#w-store-list").innerHTML = "";
    return;
  }
  $("#w-detect-status").textContent = `已检测到 Outlook 会话，共 ${W.stores.length} 个邮箱，请选择：`;
  if (!W.selectedStore) {
    const def = W.stores.find(x => x.is_default) || W.stores[0];
    W.selectedStore = def.store_id;
  }
  $("#w-store-list").innerHTML = W.stores.map(x => `
    <label class="store-item ${x.store_id === W.selectedStore ? "selected" : ""}">
      <input type="radio" name="w-store" value="${esc(x.store_id)}" ${x.store_id === W.selectedStore ? "checked" : ""}>
      <div><div class="store-name">${esc(x.name)}${x.is_default ? ' <span class="badge cat">默认</span>' : ""}</div>
      <div class="store-email">${esc(x.email || "（无 SMTP 账户映射，可能为归档/共享邮箱）")}</div></div>
    </label>`).join("");
  $$("#w-store-list input[name=w-store]").forEach(rb => rb.onchange = () => {
    W.selectedStore = rb.value;
    $$("#w-store-list .store-item").forEach(el => el.classList.toggle("selected", el.contains(rb) && rb.checked));
  });
}
async function enterFromWelcome() {
  const btn = $("#btn-w-enter");
  btn.disabled = true;
  try {
    // 1. 代理
    const proxy = {
      mode: $("#w-proxy-mode").value, url: $("#w-proxy-url").value.trim(),
      auth_follow: $("#w-proxy-follow").checked, bypass_local: $("#w-proxy-bypass").checked,
    };
    if (proxy.mode === "manual" && !proxy.url) { toast("请填写手动代理地址", "warning"); return; }
    if (!await tryCall("save_proxy_settings", proxy)) return;
    await tryCall("apply_proxy");
    // 2. 模式
    if (!await tryCall("set_mode", W.mode)) return;
    S.mode = W.mode;
    if (W.mode === "ews") {
      const server = {
        email: $("#w-email").value.trim(), server: $("#w-server").value.trim(),
        auth_type: $("#w-auth").value, username: $("#w-username").value.trim(),
        password: $("#w-password").value, version: $("#w-version").value,
        use_keyring: $("#w-keyring").checked, verify_ssl: $("#w-verify").checked,
        tenant_id: $("#w-tenant").value.trim(), client_id: $("#w-client").value.trim(),
        client_secret: $("#w-secret").value,
      };
      if (!server.email) { toast("请填写邮箱地址", "warning"); return; }
      if (server.auth_type !== "windows" && server.auth_type !== "oauth_client_credentials"
          && !server.username) { toast("请填写域/用户名", "warning"); return; }
      if (!await tryCall("save_settings", server)) return;
      toast("正在连接 Exchange 服务器…", "info");
      const r = await tryCall("connect");
      if (!r) return;
      toast(`已连接 ${r.email}`, "success");
    } else {
      if (!W.selectedStore) { toast("请先探测并选择一个 Outlook 邮箱", "warning"); return; }
      toast("正在桥接 Outlook…", "info");
      const r = await tryCall("connect_outlook", W.selectedStore, "");
      if (!r) return;
      toast(`已桥接 ${r.email}`, "success");
    }
    await tryCall("complete_setup");
    await refreshState();
    closeWelcome();
    switchView("dashboard");
  } finally {
    btn.disabled = false;
  }
}

/* ---------- 启动 ---------- */
const STANDALONE_SHEET = window.location.hash === "#sheet-window";

async function bootStandaloneSheet() {
  // 独立数据表窗口：跳过邮件连接、欢迎页与全部邮件视图，仅初始化表格。
  window.__bootStage = "standalone";
  document.body.classList.add("standalone-sheet");
  S.view = "sheet";
  $("#splash")?.remove();
  $("#welcome")?.classList.add("hidden");
  $("#app").classList.remove("hidden");
  $$(".view").forEach(v => v.classList.toggle("active", v.id === "view-sheet"));
  $$(".nav-item").forEach(b => b.classList.remove("active"));
  $("#view-title").textContent = "数据表";
  $("#view-sub").textContent = "独立窗口 · 独立工作簿";
  try {
    const theme = await tryCall("sheet_theme");
    if (theme) applyTheme(theme.theme, theme.accent, theme.animations);
  } catch (e) { console.error("读取表格主题失败", e); }
  try { bindSheetEvents(); }
  catch (e) { console.error("表格事件绑定失败", e); }
  await loadSheet();
  window.__bootStage = "standalone-done";
}

async function boot() {
  window.__bootStage = "start";
  const splashSub = $("#splash-sub");
  const splashSay = t => { const el = splashSub || $("#splash-sub"); if (el) el.textContent = t; };
  hydrateIcons();
  bindEvents();
  if (STANDALONE_SHEET) { await bootStandaloneSheet(); return; }
  // 等待 pywebview 桥接就绪
  window.__bootStage = "wait-bridge";
  splashSay("正在连接后端桥接…（首次约需 8–10 秒，请稍候）");
  let waited = 0;
  while ((!window.pywebview || !window.pywebview.api) && waited < 10000) {
    await new Promise(r => setTimeout(r, 100)); waited += 100;
  }
  window.__bootStage = "refresh-state";
  splashSay("正在读取配置与账户状态…");
  await refreshState();
  window.__bootStage = "splash";
  splashSay("即将完成…");
  $("#splash").classList.add("fade");
  setTimeout(() => { const sp = $("#splash"); if (sp) sp.remove(); }, 600);
  window.__bootStage = "welcome-or-app";
  if (!S.setupDone) {
    await openWelcome(false);
    window.__bootStage = "welcome-done";
  } else {
    $("#app").classList.remove("hidden");
    const defaultView = (S.config && S.config.ui && S.config.ui.default_view) || "dashboard";
    switchView(VIEW_TITLES[defaultView] ? defaultView : "dashboard");
    window.__bootStage = "app-done";
  }
  // 定时刷新自动化状态芯片 + 通知中心未读徽标
  setInterval(async () => {
    if (!S.connected) return;
    const a = await tryCall("get_automation");
    if (a) updateAutomationChip(a.running);
    const n = await tryCall("notifications_list", 1);
    if (n) {
      const badge = $("#notify-badge");
      if (badge) {
        badge.classList.toggle("hidden", !n.unread);
        badge.textContent = n.unread > 99 ? "99+" : String(n.unread || "");
      }
    }
  }, 5000);
  // 数据表视图的事件绑定不阻断主界面初始化
  try { bindSheetEvents(); }
  catch (e) { window.__sheetBindError = String(e && e.message || e); console.error(e); }
}
window.addEventListener("pywebviewready", () => { if (!window.__booted) { window.__booted = true; boot(); } });
document.addEventListener("DOMContentLoaded", () => { setTimeout(() => { if (!window.__booted) { window.__booted = true; boot(); } }, 300); });

/* ============================================================
   数据表（PyExcel Studio）— 与邮件端共用同一 pywebview JS Bridge
   v2.1 窗口化渲染：大表只渲染 SH.rows × SH.cols 的可见窗口，
   通过滚动/跳转移动窗口（SH.r1 / SH.c1），彻底解决大文件不可达问题。
   ============================================================ */
const SH = { sheet: "Sheet1", c: 1, r: 1, cols: 20, rows: 60, r1: 1, c1: 1, data: null, anchor: null };
let sheetWindowTimer = null;

function sheetMaxRows() { return (SH.data && SH.data.max_row) ? Math.max(SH.data.max_row, SH.r1 + SH.rows - 1) : SH.r1 + SH.rows - 1; }
function sheetMaxCols() { return (SH.data && SH.data.max_col) ? Math.max(SH.data.max_col, SH.c1 + SH.cols - 1) : SH.c1 + SH.cols - 1; }

/* 判断单元格是否在当前窗口内 */
function sheetInWindow(c, r) {
  return c >= SH.c1 && c <= SH.c1 + SH.cols - 1 && r >= SH.r1 && r <= SH.r1 + SH.rows - 1;
}

/* 把可见窗口移动到包含 (c, r)：越界时滚动窗口并刷新数据 */
async function ensureSheetWindow(c, r, opts) {
  const optsMargin = (opts && opts.margin) || 0;
  let changed = false;
  let r1 = SH.r1, c1 = SH.c1;
  if (r < SH.r1 || r > SH.r1 + SH.rows - 1) {
    r1 = Math.max(1, r - optsMargin - Math.floor((SH.rows - 1) / 2));
    changed = true;
  }
  if (c < SH.c1 || c > SH.c1 + SH.cols - 1) {
    c1 = Math.max(1, c - optsMargin - Math.floor((SH.cols - 1) / 2));
    changed = true;
  }
  if (changed) { SH.r1 = r1; SH.c1 = c1; await refreshSheet(); }
  return changed;
}

/* 跳转到指定单元格（名称框 / Ctrl+G） */
async function sheetGoto(addr) {
  const m = String(addr || "").trim().toUpperCase().match(/^([A-Z]+)(\d+)$/);
  if (!m) { toast("单元格地址无效，如 A1 或 D500", "warning"); return; }
  let col = 0; for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
  const row = parseInt(m[2], 10);
  if (col < 1 || row < 1) { toast("单元格地址超出范围", "warning"); return; }
  SH.c = col; SH.r = row; SH.anchor = null;
  SH.r1 = Math.max(1, row - Math.floor((SH.rows - 1) / 2));
  SH.c1 = Math.max(1, col - Math.floor((SH.cols - 1) / 2));
  await refreshSheet();
  selectSheetCell(col, row, false);
  const scroller = $("#sheet-scroll");
  if (scroller) scroller.scrollTop = 0;
}

function colLetter(n) {
  let s = "";
  while (n > 0) { n--; s = String.fromCharCode(65 + (n % 26)) + s; n = Math.floor(n / 26); }
  return s;
}
function sheetAddr(c, r) { return colLetter(c) + r; }
function sheetCellRaw(c, r) {
  const d = SH.data;
  if (!d) return "";
  const i = r - d.r1, j = c - d.c1;
  const f = (i >= 0 && j >= 0 && d.formulas[i]) ? d.formulas[i][j] : "";
  if (f) return "=" + f;
  const t = (i >= 0 && j >= 0 && d.texts[i]) ? d.texts[i][j] : "";
  return t == null ? "" : String(t);
}
function safeColor(v) { return (typeof v === "string" && /^#[0-9a-fA-F]{3,8}$/.test(v)) ? v : ""; }
function attr(v) { return esc(String(v == null ? "" : v)).replace(/"/g, "&quot;"); }

function cellCss(st) {
  st = st || {};
  const p = [];
  if (st.bold) p.push("font-weight:700");
  if (st.italic) p.push("font-style:italic");
  if (st.underline) p.push("text-decoration:underline");
  if (st.strike) p.push("text-decoration:line-through");
  const fg = safeColor(st.color); if (fg) p.push("color:" + fg);
  const bg = safeColor(st.bg); if (bg) p.push("background:" + bg);
  if (["left", "center", "right"].includes(st.halign)) p.push("text-align:" + st.halign);
  if (st.wrap) p.push("white-space:pre-wrap");
  for (const edge of ["left", "right", "top", "bottom"]) {
    const b = (st.border || {})[edge];
    if (b && b.style) p.push("border-" + edge + ":1px solid " + (safeColor(b.color) || "var(--border-strong)"));
  }
  return p.join(";");
}

function renderSheetGrid() {
  const d = SH.data, tbl = $("#sheet-grid");
  if (!d || !tbl) return;
  const html = ["<thead><tr><th class='row-head'></th>"];
  for (let c = SH.c1; c < SH.c1 + SH.cols; c++) html.push(`<th>${colLetter(c)}</th>`);
  html.push("</tr></thead><tbody>");
  for (let r = SH.r1; r < SH.r1 + SH.rows; r++) {
    html.push(`<tr><th class='row-head'>${r}</th>`);
    for (let c = SH.c1; c < SH.c1 + SH.cols; c++) {
      const i = r - d.r1, j = c - d.c1;
      const text = (i >= 0 && j >= 0 && d.texts[i]) ? d.texts[i][j] : "";
      const st = (i >= 0 && j >= 0 && d.styles[i]) ? d.styles[i][j] : {};
      const f = (i >= 0 && j >= 0 && d.formulas[i]) ? d.formulas[i][j] : "";
      const sel = (c === SH.c && r === SH.r) ? " selected" : "";
      html.push(`<td class="sheet-cell${sel}" data-c="${c}" data-r="${r}" style="${attr(cellCss(st))}" title="${attr(f ? "=" + f : text)}">${esc(text == null ? "" : String(text))}</td>`);
    }
    html.push("</tr>");
  }
  tbl.innerHTML = html.join("") + "</tbody>";
  $("#sheet-cell-ref").textContent = sheetAddr(SH.c, SH.r);
  const fi = SH.r - d.r1, fj = SH.c - d.c1;
  const f = (d.formulas[fi] || [])[fj] || "";
  const input = $("#sheet-formula");
  if (document.activeElement !== input) input.value = f ? "=" + f : "";
  const beyond = (d.max_row > SH.r1 + SH.rows - 1 || d.max_col > SH.c1 + SH.cols - 1)
    ? ` · 窗口 ${SH.r1}–${SH.r1 + SH.rows - 1} 行（可滚动 / Ctrl+G 跳转）` : "";
  $("#sheet-status").textContent = `工作表 ${d.sheet} · 已用 ${d.max_row} 行 × ${d.max_col} 列 · 选中 ${sheetAddr(SH.c, SH.r)}${beyond}`;
}

function sheetSelRange() {
  const a = SH.anchor || { c: SH.c, r: SH.r };
  const lo = sheetAddr(Math.min(a.c, SH.c), Math.min(a.r, SH.r));
  const hi = sheetAddr(Math.max(a.c, SH.c), Math.max(a.r, SH.r));
  return lo === hi ? lo : lo + ":" + hi;
}
async function updateSheetStatus() {
  const d = SH.data;
  if (!d) return;
  const ref = sheetSelRange();
  let text = `工作表 ${d.sheet} · 选中 ${ref}`;
  const st = await tryCall("sheet_stats", SH.sheet, ref);
  if (st) {
    text += ` · 非空 ${st.count}`;
    if (st.numeric) text += ` · 求和 ${st.sum} · 均值 ${st.avg}`;
  }
  const el = $("#sheet-status");
  if (el && ref === sheetSelRange()) el.textContent = text;
}
function selectSheetCell(c, r, keepAnchor) {
  SH.c = c; SH.r = r;
  if (!keepAnchor) SH.anchor = { c, r };
  $$(".sheet-cell.selected, .sheet-cell.in-range").forEach(td => td.classList.remove("selected", "in-range"));
  const a = SH.anchor || { c, r };
  if (a.c !== c || a.r !== r) {
    const loC = Math.min(a.c, c), hiC = Math.max(a.c, c);
    const loR = Math.min(a.r, r), hiR = Math.max(a.r, r);
    $$("#sheet-grid td.sheet-cell").forEach(td => {
      const tc = Number(td.dataset.c), tr = Number(td.dataset.r);
      if (tc >= loC && tc <= hiC && tr >= loR && tr <= hiR) td.classList.add("in-range");
    });
  }
  const td = $(`#sheet-grid td[data-c="${c}"][data-r="${r}"]`);
  if (td) td.classList.add("selected");
  $("#sheet-cell-ref").textContent = sheetAddr(c, r);
  const d = SH.data;
  const f = d ? ((d.formulas[r - d.r1] || [])[c - d.c1] || "") : "";
  $("#sheet-formula").value = f ? "=" + f : "";
  const el = $("#sheet-status");
  if (el) el.textContent = `选中 ${sheetAddr(c, r)}` + (f ? ` · 公式 =${f}` : "");
  updateSheetStatus();
}

/* 表格常用操作的共享实现：工具栏 / 键盘 / 右键菜单复用 */
async function sheetClip(op) {
  if (op === "paste") {
    const r = await tryCall("sheet_paste", SH.sheet, sheetSelRange().split(":")[0], "all");
    if (r) { await refreshSheet(); toast(`已粘贴 ${r.rows} 行 × ${r.cols} 列`, "success"); }
  } else {
    const r = await tryCall("sheet_copy", SH.sheet, sheetSelRange(), op === "cut");
    if (r) toast(`${op === "cut" ? "已剪切" : "已复制"} ${r.rows} 行 × ${r.cols} 列`, "success");
  }
}
async function applySheetClear() {
  const r = await tryCall("sheet_clear", SH.sheet, sheetSelRange(), true, false);
  if (r) { await refreshSheet(); toast("已清除选中区域内容", "success"); }
}
async function sheetInsertDelete(op, axis) {
  const at = axis === "row" ? SH.r : SH.c;
  const r = await tryCall(op === "insert" ? "sheet_insert" : "sheet_delete_cells", SH.sheet, axis, at, 1);
  if (r) { await refreshSheet(); toast(`已${op === "insert" ? "插入" : "删除"} 1 ${axis === "row" ? "行" : "列"}`, "success"); }
}
async function sheetSortByCurrent(desc) {
  const r = await tryCall("sheet_sort", SH.sheet, sheetSelRange(), SH.c, desc);
  if (r) { await refreshSheet(); toast("已按 " + colLetter(SH.c) + " 列" + (desc ? "降序" : "升序") + "排序", "success"); }
}
function openFindReplace() {
  const p = openModal(`
    <div class="modal-title">查找与替换</div>
    <div class="form-grid">
      <label>查找<input id="fr-find" type="text" placeholder="要查找的文本"></label>
      <label>替换为<input id="fr-replace" type="text" placeholder="替换文本（可留空）"></label>
      <label class="toggle-inline"><input type="checkbox" id="fr-case"><span class="track"></span>区分大小写</label>
    </div>
    <div id="fr-result" class="notice hidden"></div>
    <div class="modal-foot">
      <button class="btn btn-ghost" data-close-modal>关闭</button>
      <button class="btn btn-soft" id="fr-find-only">仅查找</button>
      <button class="btn btn-primary" id="fr-replace-all">全部替换</button>
    </div>`);
  p.querySelector("#fr-find-only").onclick = async () => {
    const q = p.querySelector("#fr-find").value;
    if (!q) { toast("请输入查找内容", "warning"); return; }
    const r = await tryCall("sheet_find", SH.sheet, q, p.querySelector("#fr-case").checked);
    const box = p.querySelector("#fr-result");
    box.classList.remove("hidden");
    box.textContent = (r && r.length) ? "找到 " + r.length + " 处" : "未找到匹配项";
  };
  p.querySelector("#fr-replace-all").onclick = async () => {
    const q = p.querySelector("#fr-find").value;
    if (!q) { toast("请输入查找内容", "warning"); return; }
    const r = await tryCall("sheet_replace", SH.sheet, q, p.querySelector("#fr-replace").value,
                            p.querySelector("#fr-case").checked);
    if (r) { closeModal(); await refreshSheet(); toast("已替换 " + r.replaced + " 处", "success"); }
  };
}

/* ---------- v2.1 跳转单元格 ---------- */
function openSheetGoto() {
  const p = openModal(`
    <div class="modal-title">跳转到单元格</div>
    <div class="form-grid">
      <label>单元格地址<input id="goto-addr" type="text" placeholder="如 D500" value="${esc(sheetAddr(SH.c, SH.r))}"></label>
    </div>
    <div class="modal-foot"><button class="btn btn-ghost" data-close-modal>取消</button>
    <button class="btn btn-primary" id="goto-ok">跳转</button></div>`);
  const input = p.querySelector("#goto-addr");
  input.focus(); input.select();
  input.addEventListener("keydown", e => { if (e.key === "Enter") { e.preventDefault(); p.querySelector("#goto-ok").click(); } });
  p.querySelector("#goto-ok").onclick = async () => { closeModal(); await sheetGoto(input.value); };
}

/* ---------- v2.1 条件格式 ---------- */
const CF_OP_LABELS = {
  gt: "大于", gte: "大于等于", lt: "小于", lte: "小于等于",
  eq: "等于", ne: "不等于", between: "介于", not_between: "不介于",
  contains: "包含文本", not_contains: "不包含文本", blank: "为空", not_blank: "非空",
};
function cfRuleDesc(rule) {
  let cond = CF_OP_LABELS[rule.op] || rule.op;
  if (rule.op === "between" || rule.op === "not_between") cond += ` ${rule.value} ~ ${rule.value2}`;
  else if (rule.op !== "blank" && rule.op !== "not_blank") cond += ` ${rule.value}`;
  const st = rule.style || {};
  const swatch = st.bg ? `<span class="cf-swatch" style="background:${safeColor(st.bg)}"></span>` : "";
  return `${rule.ref} · ${cond} ${swatch}`;
}
async function openCondFormatModal() {
  const p = openModal(`
    <div class="modal-title">条件格式</div>
    <p class="muted" style="font-size:12px">命中条件的单元格按设置的样式高亮显示；保存为 xlsx 时导出为 Excel 原生条件格式（介于/比较类）。</p>
    <div id="cf-list" class="cf-rule-list"></div>
    <div class="form-grid" style="margin-top:10px">
      <label class="span-all">区域<input id="cf-ref" type="text" value="${esc(sheetSelRange())}"></label>
      <label>条件
        <select id="cf-op">${Object.entries(CF_OP_LABELS).map(([v, n]) => `<option value="${v}">${n}</option>`).join("")}</select>
      </label>
      <label>比较值<input id="cf-value" type="text" placeholder="如 0 或 文本"></label>
      <label class="hidden" id="cf-value2-label">比较值 2<input id="cf-value2" type="text"></label>
      <label>高亮底色<input id="cf-bg" type="color" value="#fff3cd"></label>
      <label>字体色<input id="cf-color" type="color" value="#9c0006"></label>
      <label class="toggle-inline"><input type="checkbox" id="cf-bold" checked><span class="track"></span>加粗</label>
    </div>
    <div class="modal-foot">
      <button class="btn btn-ghost" data-close-modal>关闭</button>
      <button class="btn btn-primary" id="cf-add">添加规则</button>
    </div>`);
  const reloadList = async () => {
    const r = await tryCall("sheet_cond_formats", SH.sheet);
    const box = p.querySelector("#cf-list");
    if (!r || !r.rules || !r.rules.length) {
      box.innerHTML = `<div class="empty-state">当前工作表还没有条件格式规则</div>`;
      return;
    }
    box.innerHTML = r.rules.map(rule => `
      <div class="cf-rule-row">
        <span class="cf-rule-desc">${esc(cfRuleDesc(rule))}</span>
        <button class="btn btn-danger btn-sm" data-cf-del="${esc(rule.id)}">删除</button>
      </div>`).join("");
    $$("[data-cf-del]", p).forEach(b => b.onclick = async () => {
      await tryCall("sheet_cond_format_remove", SH.sheet, b.dataset.cfDel);
      await refreshSheet(); reloadList();
    });
  };
  reloadList();
  const opSel = p.querySelector("#cf-op");
  const syncOp = () => {
    const op = opSel.value;
    const need2 = op === "between" || op === "not_between";
    p.querySelector("#cf-value2-label").classList.toggle("hidden", !need2);
    p.querySelector("#cf-value").parentElement.classList.toggle("hidden", op === "blank" || op === "not_blank");
  };
  opSel.onchange = syncOp; syncOp();
  p.querySelector("#cf-add").onclick = async () => {
    const style = { bg: p.querySelector("#cf-bg").value };
    if (p.querySelector("#cf-bold").checked) style.bold = true;
    if (p.querySelector("#cf-color").value.toUpperCase() !== "#9C0006") style.color = p.querySelector("#cf-color").value;
    const r = await tryCall("sheet_cond_format_add", SH.sheet,
                            p.querySelector("#cf-ref").value.trim(),
                            opSel.value,
                            p.querySelector("#cf-value").value.trim(),
                            p.querySelector("#cf-value2").value.trim(),
                            style);
    if (r) { toast("条件格式已添加", "success"); await refreshSheet(); reloadList(); }
  };
}

/* ---------- v2.1 透视表 ---------- */
async function loadSheetHeaders(maxCols = 60) {
  const g = await tryCall("sheet_grid", SH.sheet, 1, 1, maxCols, 1);
  if (!g || !g.texts || !g.texts.length) return [];
  return g.texts[0].map((t, i) => (t == null || t === "") ? `列${colLetter(i + 1)}` : String(t));
}
async function openPivotModal() {
  const headers = await loadSheetHeaders();
  if (!headers.length) { toast("当前工作表没有可用数据", "warning"); return; }
  const maxRef = `${colLetter(Math.max(1, SH.data ? SH.data.max_col : headers.length))}${Math.max(2, SH.data ? SH.data.max_row : 2)}`;
  const p = openModal(`
    <div class="modal-title">生成透视表</div>
    <p class="muted" style="font-size:12px">按「行分组 × 列维度 × 值聚合」汇总源区域，结果写入新工作表。聚合支持：求和 / 计数 / 平均 / 最小 / 最大。</p>
    <div class="form-grid">
      <label class="span-all">源区域（含表头）<input id="pv-ref" type="text" value="A1:${esc(maxRef)}"></label>
      <label class="span-all">行分组列（可多选）
        <div id="pv-rows" class="pv-checks">${headers.map(h => `<label class="toggle-inline"><input type="checkbox" value="${attr(h)}"><span class="track"></span>${esc(h)}</label>`).join("")}</div>
      </label>
      <label>列维度（可选）
        <select id="pv-cols"><option value="">（不交叉）</option>${headers.map(h => `<option value="${attr(h)}">${esc(h)}</option>`).join("")}</select>
      </label>
      <label class="toggle-inline"><input type="checkbox" id="pv-totals" checked><span class="track"></span>末尾加总计行</label>
    </div>
    <div class="pv-values-head">值列与聚合 <button class="btn btn-soft btn-sm" id="pv-add-value">+ 添加值列</button></div>
    <div id="pv-values" class="pv-value-rows"></div>
    <div class="modal-foot">
      <button class="btn btn-ghost" data-close-modal>取消</button>
      <button class="btn btn-primary" id="pv-go">生成透视表</button>
    </div>`);
  const valueBox = p.querySelector("#pv-values");
  const addValueRow = () => {
    const row = document.createElement("div");
    row.className = "pv-value-row";
    row.innerHTML = `
      <select class="pv-val-col">${headers.map(h => `<option value="${attr(h)}">${esc(h)}</option>`).join("")}</select>
      <select class="pv-val-agg">
        <option value="sum">求和</option><option value="count">计数</option>
        <option value="avg">平均</option><option value="min">最小</option><option value="max">最大</option>
      </select>
      <button class="btn btn-ghost btn-sm pv-val-del">×</button>`;
    row.querySelector(".pv-val-del").onclick = () => row.remove();
    valueBox.appendChild(row);
  };
  addValueRow();
  p.querySelector("#pv-add-value").onclick = addValueRow;
  p.querySelector("#pv-go").onclick = async () => {
    const rows = $$("#pv-rows input:checked", p).map(i => i.value);
    if (!rows.length) { toast("请至少勾选一个行分组列", "warning"); return; }
    const values = $$(".pv-value-row", p).map(row => ({
      col: row.querySelector(".pv-val-col").value,
      agg: row.querySelector(".pv-val-agg").value,
    }));
    if (!values.length) { toast("请至少配置一个值列", "warning"); return; }
    const r = await tryCall("sheet_pivot", SH.sheet, p.querySelector("#pv-ref").value.trim(),
                            1, rows, p.querySelector("#pv-cols").value || null,
                            values, p.querySelector("#pv-totals").checked);
    if (r) {
      closeModal();
      SH.sheet = r.sheet; SH.r1 = 1; SH.c1 = 1; SH.c = 1; SH.r = 1; SH.anchor = null;
      await loadSheet();
      toast(`透视表已生成：${r.sheet}（${r.group_count} 组 × ${r.col_count} 列）`, "success");
    }
  };
}

async function refreshSheet() {
  const r = await tryCall("sheet_grid", SH.sheet, SH.c1, SH.r1, SH.c1 + SH.cols - 1, SH.r1 + SH.rows - 1);
  if (!r) return;
  SH.data = r; SH.sheet = r.sheet;
  renderSheetGrid();
}

/* ---------- 表格自动化脚本库 ---------- */
async function loadSheetScripts() {
  const box = $("#sheet-script-list");
  if (!box) return;
  const r = await tryCall("sheet_script_list");
  const items = r?.items || [];
  $("#sheet-script-dir").textContent = r?.dir || "data/sheet_scripts/";
  if (!items.length) {
    box.innerHTML = `<div class="empty-state">脚本目录还是空的。点「新建脚本」创建第一个处理脚本，脚本会保存到 data/sheet_scripts/。</div>`;
    return;
  }
  box.innerHTML = items.map(s => `<div class="script-item" data-name="${esc(s.name)}">
    <div class="script-info">
      <b>${esc(s.name)}</b>
      <span class="muted">${esc(s.description || "（无说明，脚本首行注释可显示在这里）")}</span>
      <small class="muted">修改于 ${esc(s.modified.replace("T", " "))}</small>
    </div>
    <div class="script-ops">
      <button class="btn btn-primary btn-sm" data-run="${esc(s.name)}">执行</button>
      <button class="btn btn-soft btn-sm" data-test="${esc(s.name)}">试运行</button>
      <button class="btn btn-ghost btn-sm" data-edit="${esc(s.name)}">编辑</button>
      <button class="btn btn-danger btn-sm" data-del="${esc(s.name)}">删除</button>
    </div>
  </div>`).join("");
  $$("#sheet-script-list [data-run]").forEach(b => b.onclick = async () => {
    showSheetScriptOutput("正在执行「" + b.dataset.run + "」…");
    const r = await tryCall("sheet_script_run", b.dataset.run);
    if (r) { showSheetScriptOutput(r); await loadSheet(); }
  });
  $$("#sheet-script-list [data-test]").forEach(b => b.onclick = async () => {
    showSheetScriptOutput("正在试运行「" + b.dataset.run + "」（临时副本，不影响当前数据）…");
    const r = await tryCall("sheet_script_test", b.dataset.run);
    if (r) showSheetScriptOutput({ ...r, dry: true });
  });
  $$("#sheet-script-list [data-edit]").forEach(b => b.onclick = () => openSheetScriptEditor(b.dataset.edit));
  $$("#sheet-script-list [data-del]").forEach(b => b.onclick = () =>
    confirmModal("删除脚本", `确认删除脚本「${b.dataset.del}」？此操作不可恢复。`, async () => {
      if (await tryCall("sheet_script_delete", b.dataset.del)) { toast("脚本已删除", "success"); loadSheetScripts(); }
    }));
}
function showSheetScriptOutput(result) {
  const out = $("#sheet-script-out");
  const pre = $("#sheet-script-output");
  if (!out || !pre) return;
  out.classList.remove("hidden");
  if (typeof result === "string") { pre.textContent = result; return; }
  const ok = result.ok !== false;
  pre.textContent = (ok ? "✓ 执行成功" : "✗ 执行失败") + (result.dry ? "（试运行，未保存）" : "") +
    (result.output ? "\n\n—— 输出 ——\n" + result.output : "") +
    (result.error ? "\n\n—— 错误 ——\n" + result.error : "");
  pre.classList.toggle("error", !ok);
}
async function openSheetScriptEditor(name) {
  const r = await tryCall("open_script_editor", "sheet", name || "");
  if (r) {
    toast(name ? "已在独立窗口打开脚本编辑器" : "已打开新建脚本编辑器", "info");
    loadSheetScripts();
    return;
  }
  const p = openModal(`
    <div class="modal-title">${name ? "编辑脚本" : "新建脚本"}<button class="icon-btn" data-close-modal>${icon("close")}</button></div>
    <div class="form-grid" style="margin-bottom:10px">
      <label>脚本文件名<input id="sse-name" type="text" value="${esc(name || "")}" placeholder="如：清洗询价单.py" ${name ? "readonly" : ""}></label>
    </div>
    <textarea id="sse-code" rows="20" spellcheck="false" style="width:100%;font-family:var(--mono,monospace);font-size:12.5px"></textarea>
    <div class="modal-foot">
      <button class="btn btn-ghost" data-close-modal>取消</button>
      <button class="btn btn-primary" id="sse-save">保存脚本</button>
    </div>`, true);
  (async () => {
    if (name) {
      const r = await tryCall("sheet_script_read", name);
      if (r) p.querySelector("#sse-code").value = r.content;
    }
  })();
  p.querySelector("#sse-save").onclick = async () => {
    const n = p.querySelector("#sse-name").value.trim();
    if (!n) { toast("请填写脚本文件名", "warning"); return; }
    const r = await tryCall("sheet_script_save", n, p.querySelector("#sse-code").value);
    if (r) { toast("脚本已保存", "success"); closeModal(); loadSheetScripts(); }
  };
}

async function loadSheet() {
  await refreshSheet();
  const st = await tryCall("sheet_state");
  if (!st) return;
  $("#sheet-name").textContent = st.name;
  const sel = $("#sheet-tab-select");
  if (sel) {
    sel.innerHTML = st.sheets.map(s => `<option value="${attr(s)}"${s === st.active ? " selected" : ""}>${esc(s)}</option>`).join("");
    sel.onchange = async () => {
      SH.sheet = sel.value; SH.anchor = null;
      SH.r1 = 1; SH.c1 = 1; SH.c = 1; SH.r = 1;  // v2.1：切换工作表重置窗口
      await refreshSheet();
    };
  }
}

async function commitSheetValue(value, move) {
  const c = SH.c, r = SH.r, addr = sheetAddr(c, r);
  const ok = await tryCall("sheet_set", SH.sheet, addr, value);
  if (!ok) return false;
  await refreshSheet();
  if (move === "down" && r < sheetMaxRows()) { await ensureSheetWindow(c, r + 1); selectSheetCell(c, r + 1, false); }
  else if (move === "right" && c < sheetMaxCols()) { await ensureSheetWindow(c + 1, r); selectSheetCell(c + 1, r, false); }
  else $("#sheet-status").textContent = `${addr} 已更新`;
  return true;
}

async function applySheetStyle(patch) {
  const a = SH.anchor || { c: SH.c, r: SH.r };
  const lo = sheetAddr(Math.min(a.c, SH.c), Math.min(a.r, SH.r));
  const hi = sheetAddr(Math.max(a.c, SH.c), Math.max(a.r, SH.r));
  await tryCall("sheet_style", SH.sheet, lo === hi ? lo : lo + ":" + hi, patch);
  await refreshSheet();
}

async function sheetSaveFile(fmt) {
  const path = await tryCall("pick_save_file", "工作簿" + (fmt === "xlsx" ? ".xlsx" : ".sheet.json"));
  if (!path) return;
  const r = fmt === "xlsx"
    ? await tryCall("sheet_export_xlsx", path)
    : await tryCall("sheet_save", path, "json");
  if (r) toast("已保存：" + r.path, "success");
}

function setSheetFormulaTemplate(text) {
  const input = $("#sheet-formula");
  if (!input) return;
  input.value = text;
  input.focus();
  input.select();
}
function formulaString(s) { return String(s ?? "").replace(/"/g, '""'); }

async function openExternalDataModal() {
  const files = await tryCall("pick_files");
  if (!files || !files.length) return;
  const path = files[0];
  const info = await tryCall("sheet_external_info", path);
  if (!info) return;
  const p = openModal(`
    <div class="modal-title">连接外部数据文件</div>
    <p class="muted" style="font-size:12px;margin:0 0 12px">文件：${esc(info.name)}<br>${esc(info.path)}</p>
    <div class="form-grid">
      <label>工作表
        <select id="ext-sheet">${info.sheets.map(s => `<option value="${attr(s.name)}">${esc(s.name)}（${s.rows} 行 × ${s.cols} 列）</option>`).join("")}</select>
      </label>
      <label>数据区域（range）<input id="ext-range" type="text" placeholder="A2:D50"></label>
      <label>查找值所在单元格<input id="ext-lookup" type="text" value="A${SH.r}"></label>
      <label>返回第几列<input id="ext-col" type="number" min="1" value="2"></label>
    </div>
    <div id="ext-preview" class="notice hidden"></div>
    <div class="modal-foot">
      <button class="btn btn-ghost" data-close-modal>取消</button>
      <button class="btn btn-soft" id="ext-do-preview">预览区域</button>
      <button class="btn btn-primary" id="ext-insert">插入 VLOOKUP 公式</button>
    </div>`);
  const sheetSel = p.querySelector("#ext-sheet");
  const rangeInput = p.querySelector("#ext-range");
  const syncDefaultRange = () => {
    const s = info.sheets.find(x => x.name === sheetSel.value) || info.sheets[0] || { rows: 20, cols: 3 };
    rangeInput.value = `A1:${colLetter(Math.max(1, s.cols || 3))}${Math.max(2, s.rows || 20)}`;
  };
  syncDefaultRange();
  sheetSel.onchange = syncDefaultRange;
  const preview = () => tryCall("sheet_external_preview", path, sheetSel.value, rangeInput.value.trim());
  p.querySelector("#ext-do-preview").onclick = async () => {
    const data = await preview();
    if (!data) return;
    const box = p.querySelector("#ext-preview");
    box.classList.remove("hidden");
    const head = data.values.length ? `<tr>${data.values[0].map(v => `<th>${esc(v == null ? "" : v)}</th>`).join("")}</tr>` : "";
    const body = data.values.slice(1).map(row => `<tr>${row.map(v => `<td>${esc(v == null ? "" : v)}</td>`).join("")}</tr>`).join("");
    box.innerHTML = `<div class="muted" style="margin-bottom:6px">已读取 ${data.rows} 行 × ${data.cols} 列，展示前 20 行</div><table class="preview-table"><thead>${head}</thead><tbody>${body}</tbody></table>`;
  };
  p.querySelector("#ext-insert").onclick = () => {
    const sheet = sheetSel.value;
    const range = rangeInput.value.trim();
    const lookup = p.querySelector("#ext-lookup").value.trim() || `A${SH.r}`;
    const col = Number(p.querySelector("#ext-col").value) || 2;
    const formula = `=VLOOKUP(${lookup},LINK("${formulaString(path)}","${formulaString(sheet)}","${formulaString(range)}"),${col},FALSE)`;
    closeModal();
    setSheetFormulaTemplate(formula);
    toast("已生成跨文件 VLOOKUP 公式，按 Enter 写入单元格", "success");
  };
}

async function startCellEdit(c, r) {
  const td = $(`#sheet-grid td.sheet-cell[data-c="${c}"][data-r="${r}"]`);
  if (!td || td.querySelector(".cell-editor")) return;
  selectSheetCell(c, r, false);
  const input = document.createElement("input");
  input.type = "text";
  input.className = "cell-editor";
  input.value = sheetCellRaw(c, r);
  td.textContent = "";
  td.appendChild(input);
  td.classList.add("editing");
  let settled = false;
  const finish = async move => {
    if (settled) return;
    settled = true;
    const done = await commitSheetValue(input.value, move);
    if (!done) await refreshSheet();
  };
  input.addEventListener("keydown", e => {
    e.stopPropagation();
    if (e.key === "Enter") { e.preventDefault(); finish("down"); }
    else if (e.key === "Tab") { e.preventDefault(); finish("right"); }
    else if (e.key === "Escape") { e.preventDefault(); settled = true; refreshSheet(); }
  });
  input.addEventListener("blur", () => finish(null));
  input.focus();
  input.select();
}

function bindSheetEvents() {
  const grid = $("#sheet-grid");
  if (!grid) return;
  let dragging = false;
  grid.addEventListener("mousedown", e => {
    const td = e.target.closest("td.sheet-cell");
    if (!td || e.button !== 0) return;
    dragging = true;
    selectSheetCell(Number(td.dataset.c), Number(td.dataset.r), e.shiftKey);
  });
  grid.addEventListener("mouseover", e => {
    if (!dragging) return;
    const td = e.target.closest("td.sheet-cell");
    if (td) selectSheetCell(Number(td.dataset.c), Number(td.dataset.r), true);
  });
  document.addEventListener("mouseup", () => { dragging = false; });
  grid.addEventListener("contextmenu", e => {
    const td = e.target.closest("td.sheet-cell");
    if (!td) return;
    e.preventDefault();
    const c = Number(td.dataset.c), r = Number(td.dataset.r);
    if (c !== SH.c || r !== SH.r) selectSheetCell(c, r, false);
    showCtxMenu(e.clientX, e.clientY, [
      { label: "复制", icon: "⧉", act: () => sheetClip("copy") },
      { label: "剪切", icon: "✂", act: () => sheetClip("cut") },
      { label: "粘贴", icon: "📋", act: () => sheetClip("paste") },
      { label: "清除内容", icon: "⌫", act: () => applySheetClear() },
      { sep: true },
      { label: "上方插入行", icon: "+", act: () => sheetInsertDelete("insert", "row") },
      { label: "左侧插入列", icon: "+", act: () => sheetInsertDelete("insert", "col") },
      { label: "删除本行", icon: "−", danger: true, act: () => sheetInsertDelete("delete", "row") },
      { label: "删除本列", icon: "−", danger: true, act: () => sheetInsertDelete("delete", "col") },
      { sep: true },
      { label: "按本列升序", icon: "↑", act: () => sheetSortByCurrent(false) },
      { label: "按本列降序", icon: "↓", act: () => sheetSortByCurrent(true) },
      { label: "列宽自适应", icon: "↔", act: async () => {
        const r = await tryCall("sheet_autofit", SH.sheet, 1, SH.cols);
        if (r) await refreshSheet();
      } },
    ]);
  });
  document.addEventListener("keydown", async e => {
    if (S.view !== "sheet" || !grid.offsetParent) return;
    const tag = ((document.activeElement && document.activeElement.tagName) || "").toLowerCase();
    if (["input", "textarea", "select"].includes(tag)) return;
    const step = async (dc, dr) => {
      e.preventDefault();
      const nc = Math.max(1, Math.min(sheetMaxCols(), SH.c + dc));
      const nr = Math.max(1, Math.min(sheetMaxRows(), SH.r + dr));
      if (!sheetInWindow(nc, nr)) await ensureSheetWindow(nc, nr);
      selectSheetCell(nc, nr, e.shiftKey);
    };
    if (e.key === "ArrowLeft") return step(-1, 0);
    if (e.key === "ArrowRight") return step(1, 0);
    if (e.key === "ArrowUp") return step(0, -1);
    if (e.key === "ArrowDown") return step(0, 1);
    if (e.key === "Tab") return step(e.shiftKey ? -1 : 1, 0);
    if (e.key === "Enter" || e.key === "F2") { e.preventDefault(); startCellEdit(SH.c, SH.r); return; }
    if (e.key === "Delete" || e.key === "Backspace") { e.preventDefault(); await applySheetClear(); return; }
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "g") {
      e.preventDefault();
      openSheetGoto();
      return;
    }
    if (e.ctrlKey || e.metaKey) {
      const k = e.key.toLowerCase();
      if (k === "c") { e.preventDefault(); await sheetClip("copy"); }
      else if (k === "x") { e.preventDefault(); await sheetClip("cut"); }
      else if (k === "v") { e.preventDefault(); await sheetClip("paste"); }
      else if (k === "h") { e.preventDefault(); openFindReplace(); }
      else if (k === "z") { e.preventDefault(); await tryCall("sheet_undo"); await refreshSheet(); }
      else if (k === "y") { e.preventDefault(); await tryCall("sheet_redo"); await refreshSheet(); }
    }
  });
  grid.addEventListener("dblclick", e => {
    const td = e.target.closest("td.sheet-cell");
    if (!td || td.querySelector(".cell-editor")) return;
    startCellEdit(Number(td.dataset.c), Number(td.dataset.r));
  });
  $("#sheet-apply").onclick = () => commitSheetValue($("#sheet-formula").value);
  $("#sheet-formula").addEventListener("keydown", e => {
    if (e.key === "Enter") { e.preventDefault(); commitSheetValue(e.target.value, "down"); }
    if (e.key === "Escape") e.target.blur();
  });
  // v2.1：名称框点击跳转 + 滚动驱动的窗口化加载
  $("#sheet-cell-ref").onclick = () => openSheetGoto();
  $("#sheet-cell-ref").style.cursor = "pointer";
  $("#sheet-cell-ref").title = "点击跳转到指定单元格（Ctrl+G）";
  const scroller = $("#sheet-scroll");
  if (scroller) {
    scroller.addEventListener("scroll", () => {
      if (sheetWindowTimer) return;   // 防抖：一次刷新完成前不重复触发
      const top = scroller.scrollTop;
      const nearBottom = top + scroller.clientHeight > scroller.scrollHeight - 90;
      const nearTop = top < 90;
      if (!nearBottom && !nearTop) return;
      const dirDown = nearBottom && !nearTop;
      const nextR1 = dirDown ? SH.r1 + SH.rows - 5 : Math.max(1, SH.r1 - (SH.rows - 5));
      if (nextR1 === SH.r1) return;
      if (dirDown && SH.data && SH.r1 + SH.rows - 1 >= Math.max(SH.data.max_row, 1)) return;
      if (!dirDown && SH.r1 <= 1) return;
      sheetWindowTimer = setTimeout(async () => {
        clearTimeout(sheetWindowTimer);
        sheetWindowTimer = null;
        SH.r1 = dirDown ? Math.max(1, SH.r1 + SH.rows - 5) : Math.max(1, SH.r1 - (SH.rows - 5));
        await refreshSheet();
      }, 60);
    });
  }
  // v2.1：条件格式与透视表入口
  $("#sheet-cond-fmt").onclick = openCondFormatModal;
  $("#sheet-pivot").onclick = openPivotModal;
  // 功能区标签页：开始 / 自动化处理 + 折叠
  const sheetBodies = { home: "#sheet-options-body", scripts: "#sheet-scripts-body" };
  let activeSheetTab = "home";
  const switchSheetTab = tab => {
    activeSheetTab = tab;
    $$("[data-sheet-tab]").forEach(b => b.classList.toggle("active", b.dataset.sheetTab === tab));
    Object.entries(sheetBodies).forEach(([key, sel]) => {
      const body = $(sel);
      if (!body) return;
      body.classList.toggle("hidden", key !== tab);
      body.classList.remove("collapsed");
    });
    $("#sheet-options-toggle")?.setAttribute("aria-expanded", "true");
    if (tab === "scripts") loadSheetScripts();
  };
  $$("[data-sheet-tab]").forEach(b => b.onclick = () => switchSheetTab(b.dataset.sheetTab));
  const optionsToggle = $("#sheet-options-toggle");
  if (optionsToggle) {
    optionsToggle.onclick = () => {
      const body = $(sheetBodies[activeSheetTab]);
      const collapsed = body.classList.toggle("collapsed");
      optionsToggle.classList.toggle("collapsed", collapsed);
      optionsToggle.setAttribute("aria-expanded", collapsed ? "false" : "true");
    };
  }
  // 自动化脚本库
  $("#sheet-script-new").onclick = () => openSheetScriptEditor(null);
  $("#sheet-script-refresh").onclick = loadSheetScripts;
  $("#sheet-script-out-close").onclick = () => $("#sheet-script-out").classList.add("hidden");
  const formulaTemplates = {
    "sheet-fn-min": () => `=MIN(${sheetSelRange()})`,
    "sheet-fn-max": () => `=MAX(${sheetSelRange()})`,
    "sheet-fn-sum": () => `=SUM(${sheetSelRange()})`,
    "sheet-fn-average": () => `=AVERAGE(${sheetSelRange()})`,
    "sheet-fn-match": () => `=MATCH("查询值",${sheetSelRange()},0)`,
    "sheet-fn-vlookup": () => `=VLOOKUP(A${SH.r},${sheetSelRange()},2,FALSE)`,
  };
  Object.entries(formulaTemplates).forEach(([id, make]) => {
    const btn = $("#" + id);
    if (btn) btn.onclick = () => setSheetFormulaTemplate(make());
  });
  const linkBtn = $("#sheet-link-file");
  if (linkBtn) linkBtn.onclick = () => openExternalDataModal();
  $$("[data-sheet-act]").forEach(btn => {
    btn.onclick = async () => {
      const act = btn.dataset.sheetAct;
      if (act === "undo" || act === "redo") { await tryCall("sheet_" + act); await refreshSheet(); return; }
      if (["bold", "italic", "underline"].includes(act)) {
        const d = SH.data;
        const st = (d.styles[SH.r - d.r1] || [])[SH.c - d.c1] || {};
        await applySheetStyle({ [act]: !st[act] }); return;
      }
      if (act === "clear-bg") { await applySheetStyle({ bg: null }); return; }
      if (["copy", "cut", "paste"].includes(act)) { await sheetClip(act); return; }
      if (act === "clear") { await applySheetClear(); return; }
      if (["insert-row", "insert-col", "delete-row", "delete-col"].includes(act)) {
        await sheetInsertDelete(act.startsWith("insert") ? "insert" : "delete",
                                act.endsWith("row") ? "row" : "col");
        return;
      }
      if (act === "sort-asc" || act === "sort-desc") { await sheetSortByCurrent(act === "sort-desc"); return; }
      if (act === "autofit") {
        const r = await tryCall("sheet_autofit", SH.sheet, 1, SH.cols);
        if (r) { await refreshSheet(); toast("列宽已自适应", "success"); }
        return;
      }
      if (act === "find") { openFindReplace(); return; }
      if (act === "merge" || act === "unmerge") {
        const a = SH.anchor || { c: SH.c, r: SH.r };
        const lo = sheetAddr(Math.min(a.c, SH.c), Math.min(a.r, SH.r));
        const hi = sheetAddr(Math.max(a.c, SH.c), Math.max(a.r, SH.r));
        await tryCall("sheet_merge", SH.sheet, lo === hi ? lo : lo + ":" + hi, act === "unmerge");
        SH.anchor = null; await refreshSheet(); return;
      }
      if (act === "freeze") {
        await tryCall("sheet_freeze", SH.sheet, SH.c - 1, SH.r - 1);
        await refreshSheet(); toast("已冻结到 " + sheetAddr(SH.c, SH.r), "info");
      }
    };
  });
  $("#sheet-font-color").onchange = e => applySheetStyle({ color: e.target.value });
  $("#sheet-bg-color").onchange = e => applySheetStyle({ bg: e.target.value });
  $("#sheet-align").onchange = e => applySheetStyle({ halign: e.target.value || null });
  $("#sheet-numfmt").onchange = e => applySheetStyle({ numfmt: e.target.value || "General" });
  $("#sheet-add-tab").onclick = async () => {
    const st = await tryCall("sheet_add");
    if (st) { SH.sheet = st.active; await loadSheet(); toast("工作表已创建", "success"); }
  };
  $("#sheet-new").onclick = () => confirmModal("新建工作簿", "当前表格内容将被替换，确认继续？", async () => {
    const st = await tryCall("sheet_new");
    if (st) { SH.sheet = st.active; await loadSheet(); }
  }, false);
  $("#sheet-open").onclick = async () => {
    const files = await tryCall("pick_files");
    if (!files || !files.length) return;
    const r = await tryCall("sheet_open", files[0]);
    if (r) { SH.sheet = r.active; SH.c = 1; SH.r = 1; SH.anchor = null; await loadSheet(); toast("表格已打开", "success"); }
  };
  $("#sheet-save").onclick = () => sheetSaveFile("json");
  $("#sheet-export").onclick = () => sheetSaveFile("xlsx");
  $("#sheet-new-window").onclick = async () => {
    const r = await tryCall("open_sheet_window");
    if (r) toast(`已打开独立数据表窗口（共 ${r.total} 个）`, "success");
  };
  $("#sheet-from-mail").onclick = async () => {
    const folder = $("#sheet-src-folder").value.trim() || "inbox";
    const limit = Number($("#sheet-src-limit").value) || 50;
    const r = await tryCall("messages_to_sheet", folder, limit);
    if (r) { await loadSheet(); toast(`已导出 ${r.rows} 封邮件到表格`, "success"); }
  };
  $("#sheet-to-mail").onclick = () => {
    const opt = {
      to_col: $("#sheet-col-to").value.trim() || "收件人",
      subject_col: $("#sheet-col-subject").value.trim() || "主题",
      body_col: $("#sheet-col-body").value.trim() || "正文",
      limit: Number($("#sheet-send-limit").value) || 10,
    };
    confirmModal("批量发送邮件", `将按表格数据发送最多 ${opt.limit} 封邮件，请确认收件人与内容无误。`, async () => {
      const r = await tryCall("sheet_mail_merge", SH.sheet, opt.to_col, opt.subject_col, opt.body_col, opt.limit, true);
      if (r) toast(`发送完成：成功 ${r.sent}，失败 ${r.failed}`, r.failed ? "warning" : "success");
    }, false);
  };
}
