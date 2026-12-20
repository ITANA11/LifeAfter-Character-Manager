/* 角色状态管理器 - HTML UI 前端逻辑 */

const STATUSES = ["无状态", "离线状态", "登录状态", "封号状态", "封号倒计时", "萌芽计划"];
// 普通角色/分组管理可选模式。「已购」仅限会员服（VIP_MODES），不在此出现，
// 避免非会员服角色被设为没有有效期的假已购。
const MODES = ["正常模式", "（7天）卡回归模式", "（6天）卡回归模式", "规律回归", "封号模式", "萌芽计划"];
// 回归模式（角色管理中用于区分登录/离线行底色）
const REGRESSION_MODES = ["（7天）卡回归模式", "（6天）卡回归模式", "规律回归"];
// 渠道常用选项（一键备注渠道下拉候选项，仍支持手动输入）
const CHANNEL_OPTIONS = ["vivo", "小米", "华为", "应用宝（微信）", "4399", "OPPO", "荣耀", "360", "九游", "应用宝（QQ）"];
const STATUS_MAX_DAYS = { "离线状态": 15, "登录状态": 7, "萌芽计划": 15, "封号倒计时": 15 };

// 庄园科技数据（与旧版 TechnologyWindow.raw_data 一致）：[等级, 序号, 名称, 效果, 分类]
const TECH_DATA = [
  ["1庄", 1, "高效浇水", "解锁高级浇水壶，一次可以完成 2×2 农田浇水", "农业"],
  ["1庄", 2, "高效施肥", "解锁高级施肥机，一次可以完成 2×2 农田施肥", "农业"],
  ["1庄", 3, "种子采集 I", "在庄园收获种植植物时，有 1% 的概率获得该作物的种子", "农业"],
  ["2庄", 4, "土地开垦 I", "庄园可开拓更多地基了", "开垦"],
  ["2庄", 5, "高效种植", "解锁批量种植，一次可以完成 2×2 农田种植", "农业"],
  ["2庄", 6, "高效收割", "解锁收割机，一次可以完成 2×2 农田收割", "农业"],
  ["3庄", 7, "高效除草", "解锁高级除草剂，一次可以完成 2×2 农田除草", "农业"],
  ["3庄", 8, "高效杀虫", "解锁高级杀虫剂，一次可以完成 2×2 农田杀虫", "农业"],
  ["3庄", 9, "精细采集 I", "庄园内采集树木与矿石时有 1% 的概率获得双倍副资源产出，收获麻类与养殖物时获得 2% 的额外产出", "农业"],
  ["4庄", 10, "土地开垦 II", "庄园可开拓更多地基了", "开垦"],
  ["4庄", 11, "烹饪大师 I", "在庄园内烹饪食物时有 1% 的概率获得双倍产出", "厨艺"],
  ["5庄", 12, "种子采集 II", "在庄园收获种植植物时，有 2% 的概率获得该作物的种子", "农业"],
  ["6庄", 13, "土地开垦 III", "庄园可开拓更多地基了", "开垦"],
  ["7庄", 14, "精细采集 II", "庄园内采集树木与矿石时有 2% 的概率获得双倍副资源产出，收获麻类与养殖物时获得 4% 的额外产出", "农业"],
  ["8庄", 15, "土地开垦 IV", "庄园可开拓更多地基了", "开垦"],
  ["8庄", 16, "烹饪大师 II", "在庄园内烹饪食物时有 2% 的概率获得双倍产出", "厨艺"],
  ["9庄", 17, "种子采集 III", "在庄园收获种植植物时，有 3% 的概率获得该作物的种子", "农业"],
  ["10庄", 18, "土地开垦 V", "庄园可开拓更多地基了", "开垦"],
  ["11庄", 19, "精细采集 III", "庄园内采集树木与矿石时有 3% 的概率获得双倍副资源产出，收获麻类与养殖物时获得 6% 的额外产出", "农业"],
  ["12庄", 20, "土地开垦 VI", "庄园可开拓更多地基了", "开垦"],
  ["12庄", 21, "烹饪大师 III", "在庄园内烹饪食物时有 3% 的概率获得双倍产出", "厨艺"],
  ["13庄", 22, "种子采集 IV", "在庄园收获种植植物时，有 4% 的概率获得该作物的种子", "农业"],
  ["14庄", 23, "土地开垦 VII", "庄园可开拓更多地基了", "开垦"],
  ["15庄", 24, "精细采集 IV", "庄园内采集树木与矿石时有 4% 的概率获得双倍副资源产出，收获麻类与养殖物时获得 8% 的额外产出", "农业"],
  ["16庄", 25, "土地开垦 VIII", "庄园可开拓更多地基了", "开垦"],
  ["17庄", 26, "种子采集 V", "在庄园收获种植植物时，有 5% 的概率获得该作物的种子", "农业"],
  ["18庄", 27, "烹饪大师 IV", "在庄园内烹饪食物时有 4% 的概率获得双倍产出", "厨艺"],
  ["19庄", 28, "精细采集 V", "庄园内采集树木与矿石时有 5% 的概率获得双倍副资源产出，收获麻类与养殖物时获得 10% 的额外产出", "农业"],
  ["20庄", 29, "烹饪大师 V", "在庄园内烹饪食物时有 5% 的概率获得双倍产出", "厨艺"],
];

// 萌芽计划流程（与旧版萌芽计划流程窗口一致）：5 个阶段，每阶段 4 项任务
const SPROUT_STAGES = [
  { name: "种子阶段", tasks: ["庄园等级达到4级", "完成职业认证", "累计通关2次每日行动-普通模式", "装备战斗等级10级以上的武器或护甲"] },
  { name: "萌芽阶段", tasks: ["庄园等级达到7级", "职业进阶为中级职业", "累计通关3次每日行动-普通模式", "装备战斗等级20级以上的武器或护甲"] },
  { name: "幼苗阶段", tasks: ["庄园等级达到10级", "任一异变核心升至3星", "累计通关1次每日行动-讨伐模式", "30-70级任一护甲专研等级达到10级"] },
  { name: "成熟阶段", tasks: ["庄园等级达到13级", "通关1次每周行动-雪线围猎", "48-70级任一护甲专研等级达到10级", "潜能养成度达到500分"] },
  { name: "结果阶段", tasks: ["庄园等级达到14级", "通关3次每周行动-讨伐模式", "通关2次每周行动-雪线围猎", "60至70级任一护甲专研等级达到15级"] },
];

// 每种模式下允许选择的状态（与后端 _allowed_statuses_for_mode 保持一致）
const MODE_STATUSES = {
  "正常模式": ["无状态"],
  "（7天）卡回归模式": ["登录状态", "离线状态"],
  "（6天）卡回归模式": ["登录状态", "离线状态"],
  "规律回归": ["登录状态", "离线状态"],
  "封号模式": ["封号状态", "封号倒计时"],
  "萌芽计划": ["萌芽计划"],
  "已购": ["无状态"],
};
function statusesForMode(mode) {
  return MODE_STATUSES[mode] || STATUSES;
}
function statusMaxDays(mode, status) {
  if (status === "登录状态" && (mode === "（6天）卡回归模式" || mode === "规律回归")) return 6;
  return STATUS_MAX_DAYS[status] || 0;
}
// 生成状态下拉选项，自动限制为该模式允许的状态，同时保留当前值以兼容历史数据
function statusOptionsFor(mode, current) {
  const allowed = new Set(statusesForMode(mode));
  if (current && !allowed.has(current)) allowed.add(current);
  return STATUSES.filter((s) => allowed.has(s)).map(
    (s) => `<option value="${esc(s)}" ${s === current ? "selected" : ""}>${esc(s)}</option>`
  ).join("");
}

// 会员服角色可选模式（与后端 change_vip_mode 的 mode_display 一致）
const VIP_MODES = ["未购", "已购", "封号", "删号"];
function vipModeValue(display) {
  if (display === "删号中" || display === "已删号") return "删号";
  return display;
}

// 导航区域及入口均按界面从上到下的显示顺序存放。
const NAV_SECTIONS = [
  {
    title: "窗口管理",
    items: [
      { key: "window_layout", label: "项目窗口布局", icon: "🪟" },
    ],
  },
  {
    title: "角色管理",
    items: [
      { key: "role", label: "角色管理", icon: "👥" },
      { key: "vip", label: "会员服角色", icon: "⭐" },
      { key: "group", label: "分组管理", icon: "📁" },
      { key: "banned", label: "封号角色", icon: "🚫" },
      { key: "sprout", label: "萌芽计划", icon: "🌱" },
      { key: "login", label: "登录管理", icon: "🕒" },
    ],
  },
  {
    title: "回归管理",
    items: [
      { key: "regression_role", label: "已回归角色", icon: "🎯" },
      { key: "regression_calendar", label: "回归日历", icon: "📆" },
    ],
  },
  {
    title: "金条信息管理",
    items: [
      { key: "gold_convert", label: "金条换算", icon: "🧮" },
      { key: "flow", label: "流水日历", icon: "📅" },
      { key: "server", label: "经典服金条信息", icon: "💰" },
      { key: "coop_server", label: "共创服金条信息", icon: "🤝" },
    ],
  },
  {
    title: "任务管理",
    items: [
      { key: "dungeon", label: "副本日历", icon: "📅" },
      { key: "weekly", label: "周常完成情况", icon: "✅" },
      { key: "completion", label: "周积分完成情况", icon: "📊" },
    ],
  },
  {
    title: "设置",
    items: [
      { key: "server_group", label: "服务器设置", icon: "🔗" },
      { key: "merge_batch", label: "合区批次", icon: "🧩" },
      { key: "settings", label: "设置", icon: "⚙️" },
    ],
  },
];

// 未设置启动页时的默认首页（已回归角色）
const DEFAULT_STARTUP_PAGE = "regression_role";

function navPageKeys() {
  const keys = new Set();
  for (const sec of NAV_SECTIONS) for (const it of sec.items) keys.add(it.key);
  return keys;
}

// 校验启动页设置：无效或未设置时回退到默认首页
function resolveStartupPage(value) {
  const v = String(value || "").trim();
  if (v && v !== "settings" && navPageKeys().has(v)) return v;
  return DEFAULT_STARTUP_PAGE;
}

// 设置页「启动页」下拉选项：按导航分组，排除「设置」本身
function startupPageOptions(selected) {
  const groups = [];
  for (const sec of NAV_SECTIONS) {
    const items = sec.items.filter((it) => it.key !== "settings");
    if (!items.length) continue;
    groups.push(`<optgroup label="${esc(sec.title)}">${
      items.map((it) => `<option value="${esc(it.key)}" ${it.key === selected ? "selected" : ""}>${esc(it.label)}</option>`).join("")
    }</optgroup>`);
  }
  return `<option value="" ${!selected ? "selected" : ""}>默认（已回归角色）</option>` + groups.join("");
}

const state = {
  page: "regression_calendar",
  search: "",
  roleStatus: "",
  roleServer: "",
  roleGroupFilter: "",
  vipStatus: "",
  regressionServer: "",
  sort: "name",
  groupBy: false,
  completionStage: "",
  flow: null,
  login: null,
  dungeon: null,
  dungeonMarkers: [],
  dungeonDraft: [],
  dungeonOriginal: [],
  dungeonConfigKey: "",
  dungeonLoading: false,
  bootstrap: null,
  lastData: null,
  lastSignature: "",
  expanded: new Set(),
  coopDraft: {},
  coopSearch: "",
  mergeType: "",
  mergeSearch: "",
  mergeHistory: false,
  gcRoleSearch: "",
  gcRoleId: null,
  groupEdit: null,
  roleGroupEdit: null,
  regressionRoleSort: "",
  roleSort: "",
  groupSort: "",
  groupStatus: "",
  weeklyServer: "",
  sproutCache: {},
  winSel: new Set(),
  winScheme: "",
  calcResult: null,
  calcInput: null,
  pendingExpand: 0,
  bg: null,
};

const $ = (sel) => document.querySelector(sel);
const content = () => $("#content");

function esc(value) {
  if (value === null || value === undefined) return "";
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function fmt(n) {
  const num = Number(n || 0);
  return num.toLocaleString("zh-CN");
}

// 用于内联 onclick 中的字符串参数，避免引号破坏 HTML/JS
function jsArg(value) {
  return esc(JSON.stringify(String(value === null || value === undefined ? "" : value)));
}

function signed(n) {
  const num = Number(n || 0);
  return (num > 0 ? "+" : "") + num.toLocaleString("zh-CN");
}

function apiCall(method, ...args) {
  if (!window.pywebview || !window.pywebview.api) {
    return Promise.reject(new Error("pywebview 尚未就绪"));
  }
  return window.pywebview.api[method](...args);
}

/* ---------------- Toast / Modal ---------------- */
let toastTimer = null;
function toast(message, isError) {
  const el = $("#toast");
  el.textContent = message;
  el.className = "toast show" + (isError ? " error" : "");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => (el.className = "toast"), 2200);
}

function showModal(title, bodyHtml, actions) {
  $("#modal-mask .modal").classList.remove("wide");
  $("#modal-title").textContent = title;
  $("#modal-body").innerHTML = bodyHtml;
  const bar = $("#modal-actions");
  bar.innerHTML = "";
  (actions || []).forEach((action) => {
    const btn = document.createElement("button");
    btn.className = action.cls || "btn";
    btn.textContent = action.label;
    btn.addEventListener("click", () => {
      if (action.onClick) action.onClick();
    });
    bar.appendChild(btn);
  });
  $("#modal-mask").classList.remove("hidden");
}

function closeModal() {
  $("#modal-mask").classList.add("hidden");
}

/* ---------------- 启动 ---------------- */
function renderNav() {
  const nav = $("#nav");
  nav.innerHTML = NAV_SECTIONS.map((section) => `<section class="nav-section">
    <div class="nav-section-title">${esc(section.title)}</div>
    ${section.items.map((p) => `<button class="nav-item" data-page="${p.key}">
      <span class="nav-icon">${p.icon}</span><span>${p.label}</span>
    </button>`).join("")}
  </section>`).join("");
  nav.querySelectorAll(".nav-item").forEach((btn) => {
    btn.addEventListener("click", () => switchPage(btn.dataset.page));
  });
}

function highlightNav() {
  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.page === state.page);
  });
}

/* ---------------- 主题（暗色 / 亮色 / 跟随系统 / 自定义背景） ---------------- */
const THEME_KEY = "theme_pref";
const THEME_BASE_KEY = "theme_base";
const BG_OPACITY_KEY = "custom_bg_opacity";
function getThemePref() {
  try { return localStorage.getItem(THEME_KEY) || "auto"; } catch (e) { return "auto"; }
}
function getBgOpacity() {
  let v = 0.9;
  try {
    const raw = localStorage.getItem(BG_OPACITY_KEY);
    if (raw !== null && raw !== "") v = Number(raw);
  } catch (e) {}
  if (!isFinite(v) || v <= 0) v = 0.9;
  return Math.min(0.9, Math.max(0.1, v));
}
function resolveTheme(pref) {
  if (pref === "dark" || pref === "light") return pref;
  if (pref === "custom") {
    try { return localStorage.getItem(THEME_BASE_KEY) === "dark" ? "dark" : "light"; } catch (e) { return "light"; }
  }
  try { return window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light"; } catch (e) { return "light"; }
}
function applyBackground() {
  const active = getThemePref() === "custom" && !!(state.bg && state.bg.dataUrl);
  try {
    document.body.classList.toggle("custom-bg", active);
    document.documentElement.classList.toggle("custom-bg", active);
  } catch (e) {}
  let img = document.getElementById("custom-bg-img");
  if (!img) {
    img = document.createElement("img");
    img.id = "custom-bg-img";
    img.alt = "";
    // 背景只铺满内容区，侧边栏/工具栏/状态栏不参与背景板
    img.style.cssText = "position:absolute;inset:0;width:100%;height:100%;object-fit:cover;object-position:center;z-index:0;pointer-events:none;opacity:0;transition:opacity .2s ease;";
  }
  const bgHost = document.querySelector(".stage-body") || document.querySelector(".stage") || document.querySelector(".main") || document.body;
  if (img.parentElement !== bgHost) bgHost.appendChild(img);
  if (active) {
    if (img.getAttribute("src") !== state.bg.dataUrl) img.setAttribute("src", state.bg.dataUrl);
    img.style.opacity = "1";
    document.body.style.setProperty("--surface-alpha", String(getBgOpacity()));
  } else {
    img.style.opacity = "0";
    document.body.style.removeProperty("--surface-alpha");
  }
}
function applyTheme() {
  try { document.documentElement.setAttribute("data-theme", resolveTheme(getThemePref())); } catch (e) {}
  applyBackground();
}
async function loadCustomBackground() {
  try {
    const res = await apiCall("get_background");
    state.bg = res && res.ok && res.data_url ? { dataUrl: res.data_url } : null;
  } catch (e) {
    state.bg = null;
  }
  applyBackground();
}
window.__applyTheme = applyTheme;

async function boot() {
  // 主题偏好持久化在本地配置中（webview 可能不保留 localStorage）
  try {
    const ui = await apiCall("get_ui_settings");
    if (ui && ui.ok) {
      if (ui.theme) localStorage.setItem(THEME_KEY, ui.theme);
      if (ui.opacity !== null && ui.opacity !== undefined) {
        const v = Number(ui.opacity);
        if (isFinite(v) && v > 0) localStorage.setItem(BG_OPACITY_KEY, String(v));
      }
    }
  } catch (e) {}
  applyTheme();
  await loadCustomBackground();
  try {
    const boot = await apiCall("get_bootstrap");
    if (!boot || !boot.ok) {
      content().innerHTML = `<div class="empty">启动失败：${esc(boot && boot.error)}</div>`;
      return;
    }
    state.bootstrap = boot;
    if (boot.version) $("#brand-version").textContent = boot.version;
    updateStatusBar(boot);
    renderNav();
    switchPage(resolveStartupPage(boot.startup_page));
  } catch (err) {
    content().innerHTML = `<div class="empty">初始化失败：${esc(err.message || err)}</div>`;
  }
}

function updateStatusBar(boot) {
  const status = (boot && boot.status) || {};
  $("#sb-login").textContent = "卡好回归: " + (status.login ?? "-") + " 人";
  $("#sb-sprout").textContent = "萌芽到期: " + (status.sprout ?? "-") + " 人";
  const today = status.today || [];
  $("#sb-today").textContent = "今日上线: " + today.length + " 人";
  const counts = boot && boot.counts;
  if (counts) {
    $("#counts").innerHTML =
      `角色 <b>${fmt(counts.total)}</b> · 经典 <b>${fmt(counts.classic)}</b> · 共创 <b>${fmt(counts.coop)}</b> · 会员 <b>${fmt(counts.vip)}</b>`;
  }
}

async function refreshBootstrap() {
  try {
    const boot = await apiCall("get_bootstrap");
    if (boot && boot.ok) {
      state.bootstrap = boot;
      updateStatusBar(boot);
    }
  } catch (err) {
    /* 忽略状态栏刷新失败 */
  }
}

/* ---------------- 自动刷新 ---------------- */
let lastInteraction = Date.now();

function markInteraction() {
  lastInteraction = Date.now();
}

async function autoRefreshTick() {
  if (!window.pywebview || !window.pywebview.api) return;
  if (document.visibilityState !== "visible") return;
  if (!$("#modal-mask").classList.contains("hidden")) return;
  if (state.page === "settings") return;
  if (state.groupEdit || state.roleGroupEdit || groupDrag) return;
  if (Date.now() - lastInteraction < 2500) return;
  const el = document.activeElement;
  if (el && ["INPUT", "SELECT", "TEXTAREA"].includes(el.tagName)) return;
  try {
    const data = await apiCall("get_page", state.page, buildParams());
    if (!data || !data.ok) return;
    const sig = JSON.stringify(data);
    if (sig === state.lastSignature) {
      refreshBootstrap();
      return;
    }
    state.lastSignature = sig;
    state.lastData = data;
    const view = content();
    const top = view.scrollTop;
    renderPage(data);
    view.scrollTop = top;
    refreshBootstrap();
  } catch (err) {
    /* 自动刷新失败时静默忽略 */
  }
}

function configureSearchForPage() {
  const input = $("#search-input");
  if (!input) return;
  const isFlow = state.page === "flow";
  input.placeholder = isFlow ? "搜索流水角色（支持模糊查询）" : "搜索角色 / 服务器 / 备注（支持模糊）";
  if (isFlow) {
    input.setAttribute("list", "flow-role-options");
    input.value = (state.flow && state.flow.search) || "";
  } else {
    input.removeAttribute("list");
    const list = document.getElementById("flow-role-options");
    if (list) list.innerHTML = "";
  }
}

function switchPage(key) {
  state.page = key;
  state.search = "";
  state.coopDraft = {};
  state.coopSearch = "";
  state.mergeType = "";
  state.mergeSearch = "";
  state.mergeHistory = false;
  state.gcRoleSearch = "";
  state.gcRoleId = null;
  state.completionStage = "";
  state.groupEdit = null;
  state.roleGroupEdit = null;
  $("#search-input").value = "";
  configureSearchForPage();
  highlightNav();
  loadPage();
}

function buildParams() {
  switch (state.page) {
    case "role":
      return { search: state.search, status: state.roleStatus, server: state.roleServer, sort: state.roleSort };
    case "vip":
      return { status: state.vipStatus };
    case "weekly":
      return { server: state.weeklyServer };
    case "regression_role":
      return { sort: state.regressionRoleSort, server: state.regressionServer };
    case "sprout":
      return { sprout_age: state.sproutAge || "" };
    case "regression_calendar":
      return state.regcal || {};
    case "merge_batch":
      return { include_history: state.mergeHistory ? 1 : 0 };
    case "group":
      return { sort: state.groupSort, status: state.groupStatus };
    case "dungeon":
      return state.dungeon || {};
    case "normal":
    case "banned":
      return { sort: state.sort };
    case "server":
    case "coop_server":
    case "completion":
      return { group_by: state.groupBy };
    case "flow":
      return state.flow || {};
    case "login":
      return state.login || {};
    default:
      return {};
  }
}

async function loadPage() {
  content().innerHTML = '<div class="loading">正在加载…</div>';
  try {
    const data = await apiCall("get_page", state.page, buildParams());
    if (!data || !data.ok) {
      content().innerHTML = `<div class="empty">加载失败：${esc((data && data.error) || "未知错误")}</div>`;
      return;
    }
    state.lastData = data;
    state.lastSignature = JSON.stringify(data);
    renderPage(data);
    refreshBootstrap();
  } catch (err) {
    content().innerHTML = `<div class="empty">加载失败：${esc(err.message || err)}</div>`;
  }
}

function renderPage(data) {
  const rendered = renderPageBody(data);
  promotePageHead();
  return rendered;
}

/* 把当前页的标题行提升到主界面标题条：与内容画布分离，避免自定义背景与主题影响标题可读性 */
function promotePageHead() {
  const bar = document.getElementById("stage-head");
  if (!bar) return;
  const head = content().querySelector(".page-head");
  bar.innerHTML = "";
  if (head) {
    bar.appendChild(head);
    bar.hidden = false;
  } else {
    bar.hidden = true;
  }
}

function renderPageBody(data) {
  switch (state.page) {
    case "normal": return renderNormal(data);
    case "regression_role": return renderRegressionRole(data);
    case "regression_calendar": return renderRegressionCalendar(data);
    case "banned": return renderBanned(data);
    case "role": return renderRole(data);
    case "group": return renderGroup(data);
    case "sprout": return renderSprout(data);
    case "server":
    case "coop_server": return renderServer(data);
    case "dungeon": return renderDungeon(data);
    case "weekly": return renderWeekly(data);
    case "completion": return renderCompletion(data);
    case "flow": return renderFlow(data);
    case "login": return renderLogin(data);
    case "gold_convert": return renderGoldConvert(data);
    case "vip": return renderVip(data);
    case "server_group": return renderServerGroup(data);
    case "merge_batch": return renderMergeBatch(data);
    case "window_layout": return renderWindowLayout(data);
    case "settings": return renderSettings(data);
    default:
      content().innerHTML = '<div class="empty">暂无内容</div>';
  }
}

/* ---------------- 回归布局 ---------------- */
// 模糊匹配：忽略大小写与空格，关键字按字符顺序出现即可命中
function fuzzyMatch(text, keyword) {
  const t = String(text || "").toLowerCase();
  const k = String(keyword || "").toLowerCase().replace(/\s+/g, "");
  if (!k) return true;
  if (t.includes(k)) return true;
  let i = 0;
  for (const ch of t) {
    if (ch === k[i]) i++;
    if (i >= k.length) return true;
  }
  return false;
}

function matchesSearch(item) {
  if (!state.search) return true;
  return [item.name, item.server, item.remark].some((v) => fuzzyMatch(v, state.search));
}

// 时间排序 chips：刚开始（剩余时间长→短） / 快结束（剩余时间短→长）
function timeChipsHTML(value, setter) {
  return [
    ["", "默认排序"],
    ["time_desc", "刚开始"],
    ["time_asc", "快结束"],
  ].map(([key, label]) =>
    `<button class="chip ${value === key ? "active" : ""}" onclick="${setter}('${key}')">${label}</button>`
  ).join("");
}

function renderNormal(data, title) {
  title = title || "回归布局";
  const columns = data.columns || [];
  const board = columns.map((col) => {
    const items = (col.items || []).filter(matchesSearch);
    return `<div class="board-col${state.page === "regression" ? " regression-col" : ""}">
      <div class="board-col-head" style="background:${col.color};color:${col.textColor}">
        <span>${esc(col.status)}</span><span class="cnt">${items.length}</span>
      </div>
      <div class="board-list${state.page === "regression" ? " regression-list" : ""}">
        ${items.length ? items.map(normalCard).join("") : '<div class="page-sub" style="padding:6px 2px">暂无</div>'}
      </div>
    </div>`;
  }).join("");

  const sortChips = [
    ["name", "按名称"], ["gold", "金条降序"],
  ].map(([key, label]) =>
    `<button class="chip ${state.sort === key ? "active" : ""}" onclick="App.setSort('${key}')">${label}</button>`
  ).join("");

  const groupOptions = (data.serverGroups || []).map((s) =>
    `<option value="group:${esc(s)}" ${state.regressionServer === `group:${s}` ? "selected" : ""}>${esc(s)}</option>`
  ).join("");
  const serverOptions = (data.servers || []).map((s) =>
    `<option value="server:${esc(s)}" ${state.regressionServer === `server:${s}` ? "selected" : ""}>${esc(s)}</option>`
  ).join("");
  const serverSelect = state.page === "regression"
    ? `<select class="select-mini" onchange="App.setRegressionServer(this.value)">
        <option value="" ${!state.regressionServer ? "selected" : ""}>全部服务器</option>
        ${groupOptions ? `<optgroup label="服务器组合">${groupOptions}</optgroup>` : ""}
        ${serverOptions ? `<optgroup label="单个服务器">${serverOptions}</optgroup>` : ""}
      </select>`
    : "";

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">${esc(title)}</h2>
      <span class="page-sub">总可用金条: ${fmt(data.totalAvailable)}</span>
      <div class="spacer"></div>
      ${serverSelect}
      <div class="chips">${sortChips}</div>
    </div>
    ${state.page === "regression" ? `<div class="chips filter-row">${timeChipsHTML(state.sort, "App.setSort")}</div>` : ""}
    <div class="board${state.page === "regression" ? " regression-board" : ""}">${board}</div>`;
}

/* 回归角色：展示当前处于“登录状态”的分组与角色，分组可双击折叠/展开成员 */
function renderRegressionRole(data) {
  const allRows = data.rows || [];
  const items = allRows.filter((r) =>
    matchesSearch(r) || (r.is_group && (r.members || []).some(matchesSearch))
  );
  const weeklyBtn = (r, key, done) =>
    `<button class="weekly-chip ${done ? "done" : ""}" onclick="App.toggleWeekly(${r.id},'${key}')">${done ? "已完成" : "未完成"}</button>`;
  const memberRowHtml = (r) => {
    const stateCls = roleRowStateClass(r);
    return `<tr class="group-member-row${stateCls ? " " + stateCls : ""}" ondblclick="App.openRoleMore(${r.id}, ${jsArg(r.name)}, false)" title="双击打开更多">
      <td><span class="tree-mark">└</span> <b>${esc(r.name)}</b>${r.trade_banned ? ' <span class="badge red">封交易</span>' : ""}</td>
      <td>${esc(r.server || "-")}</td>
      <td>${esc(r.remaining)}</td>
      <td class="num">${fmt(r.weekly)}</td>
      <td class="center">${weeklyBtn(r, "weekly_raid", r.raid)}</td>
      <td class="center">${weeklyBtn(r, "weekly_alliance", r.alliance)}</td>
      <td class="center">${weeklyBtn(r, "weekly_iron", r.iron)}</td>
      ${accountCellHtml(r.account, false)}
      <td class="channel-cell" title="${esc(r.channel || "")}">${esc(r.channel || "")}</td>
      <td class="remark-cell" title="${esc(r.remark)}">${esc(r.remark || "")}</td>
      <td><button class="btn small" onclick="App.openRoleTableMenu(${r.id}, ${jsArg(r.name)}, false)">更多</button></td>
    </tr>`;
  };
  const rowHtml = (r) => {
    if (r.is_group) {
      const members = r.members || [];
      const expanded = state.expanded.has(r.id);
      const stateCls = roleRowStateClass(r);
      const memberRows = expanded
        ? (members.length
          ? members.map(memberRowHtml).join("")
          : '<tr class="group-hint-row"><td colspan="11" class="page-sub">该分组暂无成员</td></tr>')
        : "";
      return `<tr class="group-parent${expanded ? " expanded" : ""}${stateCls ? " " + stateCls : ""}" ondblclick="App.toggleCard(${r.id})" title="双击展开 / 收起组内角色">
      <td><b>📁 ${esc(r.name)}</b> <span class="badge gray">${members.length} 人</span></td>
      <td></td>
      <td>${esc(r.remaining)}</td>
      <td class="num">${fmt(r.weekly)}</td>
      <td class="center page-sub">-</td>
      <td class="center page-sub">-</td>
      <td class="center page-sub">-</td>
      ${accountCellHtml(r.account, true)}
      <td class="channel-cell" title="${esc(r.channel || "")}">${esc(r.channel || "")}</td>
      <td class="remark-cell" title="${esc(r.remark)}">${esc(r.remark || "")}</td>
      <td><button class="btn small" onclick="App.openRoleTableMenu(${r.id}, ${jsArg(r.name)}, true)">更多</button></td>
    </tr>${memberRows}`;
    }
    const stateCls = roleRowStateClass(r);
    return `<tr class="role-row${stateCls ? " " + stateCls : ""}" ondblclick="App.openRoleMore(${r.id}, ${jsArg(r.name)}, false)" title="双击打开更多">
      <td><b>${esc(r.name)}</b>${r.trade_banned ? ' <span class="badge red">封交易</span>' : ""}</td>
      <td>${esc(r.server || "-")}</td>
      <td>${esc(r.remaining)}</td>
      <td class="num">${fmt(r.weekly)}</td>
      <td class="center">${weeklyBtn(r, "weekly_raid", r.raid)}</td>
      <td class="center">${weeklyBtn(r, "weekly_alliance", r.alliance)}</td>
      <td class="center">${weeklyBtn(r, "weekly_iron", r.iron)}</td>
      ${accountCellHtml(r.account, false)}
      <td class="channel-cell" title="${esc(r.channel || "")}">${esc(r.channel || "")}</td>
      <td class="remark-cell" title="${esc(r.remark)}">${esc(r.remark || "")}</td>
      <td><button class="btn small" onclick="App.openRoleTableMenu(${r.id}, ${jsArg(r.name)}, false)">更多</button></td>
    </tr>`;
  };
  const body = items.length
    ? items.map(rowHtml).join("")
    : '<tr><td colspan="11" class="center page-sub">暂无登录状态的角色</td></tr>';
  const sortHtml = `<div class="chips filter-row" style="margin-bottom:10px">${timeChipsHTML(state.regressionRoleSort, "App.setRegressionRoleSort")}</div>`;
  const groupOptions = (data.serverGroups || []).map((s) =>
    `<option value="group:${esc(s)}" ${state.regressionServer === `group:${s}` ? "selected" : ""}>${esc(s)}</option>`
  ).join("");
  const serverOptions = (data.servers || []).map((s) =>
    `<option value="server:${esc(s)}" ${state.regressionServer === `server:${s}` ? "selected" : ""}>${esc(s)}</option>`
  ).join("");
  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">已回归角色</h2>
      <span class="page-sub">当前登录状态下的分组与角色 · 共 ${items.length} 项 · 双击组合行展开成员 · 点击周常标签可切换完成状态</span>
      <div class="spacer"></div>
      <button class="btn reg-guide-btn" onclick="App.openRegressionModeGuide()">回归模式说明</button>
      <button class="btn reg-guide-btn" onclick="App.openRegressionTutorial()">卡回归教学</button>
      <select class="select-mini" onchange="App.setRegressionServer(this.value)">
        <option value="" ${!state.regressionServer ? "selected" : ""}>全部服务器</option>
        ${groupOptions ? `<optgroup label="服务器组合">${groupOptions}</optgroup>` : ""}
        ${serverOptions ? `<optgroup label="单个服务器">${serverOptions}</optgroup>` : ""}
      </select>
    </div>
    ${sortHtml}
    <div class="table-wrap reg-role-wrap">
      <table class="data">
        <thead><tr>
          <th>角色名</th><th>服务器</th><th>剩余时间</th><th class="num">周积分</th><th class="center">周本</th>
          <th class="center">联盟</th><th class="center">铁手</th><th>账号</th><th>渠道</th>
          <th>备注</th><th>操作</th>
        </tr></thead>
        <tbody>${body}</tbody>
      </table>
    </div>`;
  applyAccountMasks(content());
}

/* 回归日历：左侧日历（按天预测登录/离线人数），右侧上下两块（离线预测 / 登录预测） */
function renderRegressionCalendar(data, title, showServerFilter) {
  const days = data.days || [];
  const firstWeek = days.length ? days[0].week : 0;

  const cells = [];
  for (let i = 0; i < firstWeek; i++) {
    cells.push('<div class="calendar-cell empty-cell"></div>');
  }
  days.forEach((d) => {
    const cls = ["calendar-cell login-cell", d.is_today ? "today" : "", d.is_selected ? "selected" : ""]
      .filter(Boolean).join(" ");
    cells.push(`<div class="${cls}" onclick="App.regcalSelectDate('${d.date}')" title="${d.date}：登录 ${d.login_count} 人 / 离线 ${d.offline_count} 人">
      <div class="calendar-day">${d.day}</div>
      <div class="login-count ${d.login_count ? "" : "zero"}">${d.login_count ? d.login_count + " 登录" : "—"}</div>
      <div class="regcal-off">${d.offline_count ? d.offline_count + " 离线" : ""}</div>
    </div>`);
  });

  const table = (items, untilLabel, emptyText) => `<div class="table-wrap login-list">
    <table class="data">
      <thead><tr><th>角色</th><th>账号</th><th>服务器</th><th class="num">${untilLabel}</th><th class="num">剩余时间</th></tr></thead>
      <tbody>${items.length
        ? items.map((it) => `<tr><td>${esc(it.name)}</td>${accountCellHtml(it.account, false)}<td>${esc(it.server || "未知服务器")}</td><td class="num">${esc(it.until || "-")}</td><td class="num">${it.remaining_days ?? "-"}</td></tr>`).join("")
        : `<tr><td colspan="5" class="center page-sub">${emptyText}</td></tr>`}</tbody>
    </table>
  </div>`;

  const weekNames = ["周日", "周一", "周二", "周三", "周四", "周五", "周六"];
  let selectedLabel = data.selected || "";
  if (selectedLabel) {
    const selDate = new Date(selectedLabel + "T00:00:00");
    if (!isNaN(selDate.getTime())) selectedLabel += " " + weekNames[selDate.getDay()];
  }

  const groupOptions = (data.serverGroups || []).map((s) =>
    `<option value="group:${esc(s)}" ${state.regressionServer === `group:${s}` ? "selected" : ""}>${esc(s)}</option>`
  ).join("");
  const serverOptions = (data.servers || []).map((s) =>
    `<option value="server:${esc(s)}" ${state.regressionServer === `server:${s}` ? "selected" : ""}>${esc(s)}</option>`
  ).join("");
  const serverFilterHtml = showServerFilter
    ? `<select class="select-mini" onchange="App.setRegressionServer(this.value)">
        <option value="" ${!state.regressionServer ? "selected" : ""}>全部服务器</option>
        ${groupOptions ? `<optgroup label="服务器组合">${groupOptions}</optgroup>` : ""}
        ${serverOptions ? `<optgroup label="单个服务器">${serverOptions}</optgroup>` : ""}
      </select>`
    : "";

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">${esc(title || "回归日历")}</h2>
      <button class="btn small" onclick="App.regcalMonth(-1)">‹ 上月</button>
      <span class="page-sub" style="font-weight:600;color:#1f2937">${data.year} 年 ${data.month} 月</span>
      <button class="btn small" onclick="App.regcalMonth(1)">下月 ›</button>
      <button class="btn small" onclick="App.regcalToday()">今日</button>
      <div class="spacer"></div>
      ${serverFilterHtml}
      <button class="btn reg-guide-btn" onclick="App.openRegressionModeGuide()">回归模式说明</button>
      <button class="btn reg-guide-btn" onclick="App.openRegressionTutorial()">卡回归教学</button>
    </div>
    <div class="login-layout">
      <div class="calendar login-calendar">
        <div class="calendar-head">
          <div>周日</div><div>周一</div><div>周二</div><div>周三</div><div>周四</div><div>周五</div><div>周六</div>
        </div>
        <div class="calendar-grid">${cells.join("")}</div>
      </div>
      <div class="regcal-panels">
        <div class="regcal-selected-bar">
          <span class="rs-label">选中日期</span>
          <b>${esc(selectedLabel)}</b>
          ${data.is_today ? '<span class="badge red">今天</span>' : ""}
        </div>
        <div class="login-panel">
          <div class="login-panel-head"><b>离线状态</b><span class="page-sub">共 ${data.offline_total || 0} 个角色</span></div>
          ${table(data.offline_items || [], "预计登录", "当天没有离线角色")}
        </div>
        <div class="login-panel">
          <div class="login-panel-head"><b>登录状态</b><span class="page-sub">共 ${data.login_total || 0} 个角色</span></div>
          ${table(data.login_items || [], "预计转离线", "当天没有登录角色")}
        </div>
      </div>
    </div>
    <div class="page-sub" style="margin-top:10px">日历支持三种回归模式：7天/6天卡回归按固定周期推算；规律回归在离线15天后，于周四至周六进入登录，并在下周三0点转离线，其余时间顺延至周四。</div>`;
  applyAccountMasks(content());
  state.regcal = { year: data.year, month: data.month, date: data.selected };
}

/* 封号角色：横向 4 列网格，满了自动换行 */
function renderCardGrid(data, title, exportAction, exportLabel) {
  const items = (data.items || []).filter(matchesSearch);
  const cards = items.length
    ? items.map(normalCard).join("")
    : '<div class="empty">暂无角色</div>';
  const exportBtn = exportAction
    ? `<button class="btn" onclick="App.legacy('${exportAction}')">${esc(exportLabel)}</button>`
    : "";
  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">${esc(title)}</h2>
      <span class="page-sub">共 ${items.length} 项</span>
      <div class="spacer"></div>
      ${exportBtn}
    </div>
    <div class="card-grid">${cards}</div>`;
}

function renderBanned(data) {
  renderCardGrid(data, "封号角色", "export_banned", "导出封号/封交易角色");
}

function normalCard(item) {
  const classes = ["role-card"];
  if (item.is_coop) classes.push("coop");
  if (item.trade_banned) classes.push("trade-banned");
  if (item.group_id) classes.push("in-group");
  if (state.page === "regression") {
    if (item.status === "离线状态") classes.push("reg-offline");
    if (item.status === "登录状态") classes.push("reg-login");
  }
  const expanded = state.expanded.has(item.id);
  if (expanded) classes.push("expanded");

  const weekly = (item.weekly_lines || []).map((w) =>
    `<button class="weekly-chip ${w.done ? "done" : ""}" onclick="App.toggleWeekly(${item.id},'${w.key}')">${esc(w.label)} ${w.done ? "✓" : "✗"}</button>`
  ).join("");
  const readOnlyStatus = state.page === "banned";
  const statusOptions = statusOptionsFor(item.mode, item.status);

  const statusControl = item.group_id
    ? `<span class="badge gray" title="已在分组中，请到「分组管理」修改状态">分组中 · ${esc(item.status)}</span>`
    : readOnlyStatus
      ? `<span class="badge gray">${esc(item.status)}</span>`
      : `<select onchange="App.promptStatus(${item.id}, ${jsArg(item.mode)}, this.value, false)">${statusOptions}</select>`;

  const dblAction = item.is_group
    ? `App.toggleCard(${item.id})`
    : `App.openRoleMore(${item.id}, ${jsArg(item.name)}, false)`;
  return `<div class="${classes.join(" ")}" ondblclick="${dblAction}" title="双击打开更多">
    <div class="role-card-head">
      <span class="role-name" title="${esc(item.name)}">${esc(item.name)}${item.trade_banned ? ' <span class="badge red">封交易</span>' : ""}</span>
      <span class="role-remain">${esc(item.remaining)}</span>
    </div>
    <div class="role-meta">
      <span>💰 ${fmt(item.gold)}</span>
      <span>🏠 ${esc(item.manor)}</span>
      <span>📊 ${item.is_coop ? "--" : fmt(item.weekly)}</span>
    </div>
    ${expanded ? `<div class="role-detail">
        <div><span>服务器</span><b>${esc(item.server || "-")}</b></div>
        <div><span>当前模式</span><b>${esc(item.mode || "-")}</b></div>
        <div><span>备注</span><b>${esc(item.remark || "-")}</b></div>
      </div>` : ""}
    <div class="role-foot">
      ${statusControl}
      ${state.page === "regression_role"
        ? (item.group_id
            ? `<button class="btn small" onclick="App.jumpToGroup(${item.group_id})">组合</button>`
            : `<button class="btn small" disabled title="该角色未加入任何组合">组合</button>`)
        : ""}
      <button class="btn small" onclick="App.openRoleMenu(${item.id}, ${jsArg(item.name)}, false)">更多</button>
    </div>
    ${weekly ? `<div class="weekly-row">${weekly}</div>` : ""}
  </div>`;
}

/* ---------------- 角色管理 ---------------- */
// 账号显示：无论列宽如何，长账号只保留前四位和后四位；
// 邮箱账号保留完整的邮箱域名（如 @163.com），仅对非域名部分做同样处理。
// 复制时始终使用完整内容。
function maskAccountPart(value) {
  const text = String(value || "");
  if (text.length <= 8) return text;
  return text.slice(0, 4) + "***" + text.slice(-4);
}
function accountMask(value) {
  const text = String(value || "");
  if (!text) return "";
  const at = text.lastIndexOf("@");
  if (at > 0 && at < text.length - 1 && text.indexOf(".", at) > at) {
    return maskAccountPart(text.slice(0, at)) + text.slice(at);
  }
  return maskAccountPart(text);
}
function accountCellHtml(value, blankWhenEmpty) {
  const text = String(value || "");
  if (!text) return `<td class="account-cell">${blankWhenEmpty ? "" : "-"}</td>`;
  return `<td class="account-cell" title="点击复制账号" data-full="${esc(text)}" onclick="App.copyText(${jsArg(text)})"><span class="acct-text">${esc(accountMask(text))}</span></td>`;
}
// 渲染后统一刷新为脱敏显示（复制仍使用 data-full 中的完整账号）
function applyAccountMasks(root) {
  (root || document).querySelectorAll(".account-cell[data-full]").forEach((cell) => {
    const span = cell.querySelector(".acct-text");
    if (!span) return;
    span.textContent = accountMask(cell.dataset.full || "");
  });
}

// 角色管理行底色状态：封号 > 封交易 > 回归模式（登录/离线）
function roleRowStateClass(r) {
  if (!r) return "";
  const status = String(r.status || "");
  if (status === "封号状态" || status === "封号倒计时") return "row-banned";
  if (r.trade_banned) return "row-trade-banned";
  if (REGRESSION_MODES.includes(r.mode)) {
    if (status === "登录状态") return "row-reg-login";
    if (status === "离线状态") return "row-reg-offline";
  }
  return "";
}

function roleRowHtml(r, opts) {
  opts = opts || {};
  const modeOptions = MODES.map(
    (m) => `<option value="${esc(m)}" ${m === r.mode ? "selected" : ""}>${esc(m)}</option>`
  ).join("");
  const statusOptions = statusOptionsFor(r.mode, r.status);
  const stateCls = roleRowStateClass(r);
  const stateSuffix = stateCls ? " " + stateCls : "";
  const attrs = opts.drag
    ? ` data-role-id="${r.id}" data-group-id="${opts.groupId || ""}" class="drag-item group-member-row${stateSuffix}${opts.locked ? " locked-row" : ""}"`
    : ` class="role-row${stateSuffix}"`;
  const prefix = opts.child ? '<span class="tree-mark">└</span> ' : "";
  const grip = opts.locked ? '<span class="drag-grip" title="按住拖动排序">⠿</span> ' : "";
  return `<tr${attrs} ondblclick="App.openRoleMore(${r.id}, ${jsArg(r.name)}, false)" title="双击打开更多">
      <td>${grip}${prefix}<b>${esc(r.name)}</b>${r.trade_banned ? ' <span class="badge red">封交易</span>' : ""}</td>
      ${accountCellHtml(r.account, false)}
      <td class="channel-cell" title="${esc(r.channel || "")}">${esc(r.channel || "")}</td>
      <td>${esc(r.server || "-")}</td>
      <td><span class="badge ${r.server_type === "共创服" ? "blue" : "green"}">${esc(r.server_type)}</span></td>
      <td>${r.group_id
        ? `<span class="badge gray" title="分组角色不能单独修改模式，请到「分组管理」修改整组模式">${esc(r.mode)}</span>`
        : `<select class="select-mini" onchange="App.setMode(${r.id}, this.value)">${modeOptions}</select>`}</td>
      <td><select class="select-mini" onchange="App.promptStatus(${r.id}, ${jsArg(r.mode)}, this.value, false)">${statusOptions}</select></td>
      <td>${esc(r.remaining)}</td>
      <td class="num">${fmt(r.gold)}</td>
      <td class="num"><input class="input-mini" type="number" value="${r.weekly}" onchange="App.updateField(${r.id},'weekly_score',this.value)"></td>
      <td class="remark-cell" title="${esc(r.remark)}">${esc(r.remark || "")}</td>
      <td><button class="btn small" onclick="App.openRoleTableMenu(${r.id}, ${jsArg(r.name)}, false)">更多</button></td>
    </tr>`;
}

function groupRowHtml(r, editingId, lockOthers) {
  const editing = editingId === r.id;
  const expanded = state.expanded.has(r.id) || editing;
  const modeOptions = MODES.map(
    (m) => `<option value="${esc(m)}" ${m === r.mode ? "selected" : ""}>${esc(m)}</option>`
  ).join("");
  const statusOptions = statusOptionsFor(r.mode, r.status);
  const members = r.members || [];
  // 组内成员直接作为主表格中的行，列宽与组外角色完全一致；
  // 编辑模式下这些行可以长按上下拖动排序。
  const memberRows = expanded
    ? members.map((m) => roleRowHtml(m, { drag: true, locked: editing, groupId: r.id, child: true })).join("")
    : "";
  const dis = lockOthers ? "disabled" : "";
  const stateCls = roleRowStateClass(r);
  const rowCls = `group-parent${expanded ? " expanded" : ""}${stateCls ? " " + stateCls : ""}`;
  const hint = expanded && editing
    ? `<tr class="group-hint-row"><td colspan="12" class="page-sub">按住成员行上下拖动即可调整顺序，点「完成」退出编辑</td></tr>`
    : "";
  return `<tr class="${rowCls}" ${editing ? "" : `ondblclick="App.toggleCard(${r.id})"`} title="${editing ? "编辑排序中" : "双击展开 / 收起组合成员"}">
      <td><b>📁 ${esc(r.name)}</b> ${expanded ? `<span class="badge gray">${members.length} 人</span>` : ""}</td>
      ${accountCellHtml(r.account, true)}
      <td class="channel-cell" title="${esc(r.channel || "")}">${esc(r.channel || "")}</td>
      <td></td>
      <td><span class="badge gray">组</span></td>
      <td><select class="select-mini" ${dis} onchange="App.setMode(${r.id}, this.value)">${modeOptions}</select></td>
      <td><select class="select-mini" ${dis} onchange="App.promptStatus(${r.id}, ${jsArg(r.mode)}, this.value, true)">${statusOptions}</select></td>
      <td>${esc(r.remaining)}</td>
      <td class="num">${fmt(r.gold)}</td>
      <td class="num">${fmt(r.weekly)}</td>
      <td class="remark-cell" title="${esc(r.remark)}">${esc(r.remark || "")}</td>
      <td><button class="btn small" ${lockOthers && !editing ? "disabled" : ""} onclick="App.openRoleTableMenu(${r.id}, ${jsArg(r.name)}, true)">更多</button></td>
    </tr>${hint}${memberRows}`;
}

function renderRole(data) {
  const allRows = data.rows || [];
  // 「全部角色」下，已在分组中的角色只在分组内显示，不在外面重复出现；
  // 「只看分组」「不看分组」保持原有含义。
  const rows = state.roleGroupFilter === "only"
    ? allRows.filter((r) => r.is_group)
    : state.roleGroupFilter === "hide"
      ? allRows.filter((r) => !r.is_group)
      : allRows.filter((r) => r.is_group || !r.group_id);
  const statusChips = ["", ...STATUSES].map((s) =>
    `<button class="chip ${state.roleStatus === s ? "active" : ""}" onclick="App.setRoleStatus('${esc(s)}')">${esc(s || "全部状态")}</button>`
  ).join("");
  const groupChips = [["", "全部角色"], ["only", "只看分组"], ["hide", "不看分组"]].map(([key, label]) =>
    `<button class="chip ${state.roleGroupFilter === key ? "active" : ""}" onclick="App.setRoleGroupFilter('${key}')">${label}</button>`
  ).join("");

  const serverOptions = ["", ...(data.servers || [])].map(
    (s) => `<option value="${esc(s)}" ${state.roleServer === s ? "selected" : ""}>${esc(s || "全部服务器")}</option>`
  ).join("");

  let editingId = state.roleGroupEdit ? Number(state.roleGroupEdit) : 0;
  // 当前编辑的分组被筛选隐藏时自动退出编辑模式，避免按钮全部被锁死。
  if (editingId && !rows.some((r) => r.is_group && r.id === editingId)) {
    state.roleGroupEdit = null;
    editingId = 0;
  }
  const lockOthers = !!editingId;
  const body = rows.map((r) => (r.is_group ? groupRowHtml(r, editingId, lockOthers) : roleRowHtml(r))).join("");

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">角色管理</h2>
      <div class="spacer"></div>
      <button class="btn" onclick="App.openAccountBatch()">一键备注账号</button>
      <button class="btn" onclick="App.openPasswordBatch()">一键备注密码</button>
      <button class="btn" onclick="App.openChannelBatch()">一键备注渠道</button>
      <button class="btn primary" onclick="App.switchPage('regression_role')">查看已回归角色</button>
      <button class="btn reg-guide-btn" onclick="App.openRegressionModeGuide()">回归模式说明</button>
      <select class="select-mini" onchange="App.setRoleServer(this.value)">${serverOptions}</select>
    </div>
    <div class="chips" style="margin-bottom:6px">${statusChips}</div>
    <div class="chips" style="margin-bottom:10px">${groupChips}</div>
    <div class="chips filter-row" style="margin-bottom:10px">${timeChipsHTML(state.roleSort, "App.setRoleSort")}</div>
    <div class="table-wrap">
      <table class="data">
        <thead><tr>
          <th>名称</th><th>账号</th><th>渠道</th><th>服务器</th><th>服类型</th><th>模式</th><th>状态</th>
          <th>剩余数据</th><th class="num">金条</th><th class="num">周积分</th><th>备注</th><th>操作</th>
        </tr></thead>
        <tbody>${body || '<tr><td colspan="12" class="center page-sub">没有匹配的角色</td></tr>'}</tbody>
      </table>
    </div>`;
  applyAccountMasks(content());
  bindGroupDrag();
}

/* ---------------- 分组管理 ---------------- */
function renderGroup(data) {
  const groups = data.groups || [];
  const editingId = state.groupEdit ? Number(state.groupEdit) : 0;
  const lockOthers = !!editingId;

  const cards = groups.map((g) => {
    const members = g.members || [];
    const editing = editingId === g.id;
    // 编辑当前分组时，其余分组和本组的常规操作按钮全部禁用，直到退出编辑模式。
    const dis = (editing || (lockOthers && !editing)) ? "disabled" : "";
    const memberHtml = members.length
      ? members.map((m) => `<div class="group-member-card drag-item${editing ? " locked" : ""}" data-role-id="${m.id}">${normalCard(m)}</div>`).join("")
      : '<span class="page-sub">暂无成员</span>';
    return `<div class="card group-card${editing ? " editing" : ""}" data-group-id="${g.id}">
      <div class="group-head">
        <span class="name">📁 ${esc(g.name)}</span>
        <span class="badge gray">${members.length} 人</span>
        <span class="badge blue">${esc(g.status || "无状态")}</span>
        <span class="group-remain">${esc(g.remaining || "-")}</span>
        <div class="spacer"></div>
        <button class="btn small" ${dis} onclick="App.promptStatus(${g.id}, ${jsArg(g.mode)}, ${jsArg(g.status)}, true)">修改状态</button>
        <button class="btn small" ${dis} onclick="App.manageGroupMembers(${g.id}, ${jsArg(g.name)})">管理成员</button>
        <button class="btn small" ${dis} onclick="App.promptRenameGroup(${g.id}, ${jsArg(g.name)})">改名</button>
        <button class="btn small danger" ${dis} onclick="App.confirmDissolveGroup(${g.id}, ${jsArg(g.name)})">解散</button>
        <button class="btn small ${editing ? "primary" : ""}" ${lockOthers && !editing ? "disabled" : ""} onclick="App.toggleGroupEdit(${g.id})">${editing ? "完成" : "编辑"}</button>
      </div>
      <div class="group-members group-role-members${editing ? " editing" : ""}" data-group-id="${g.id}">${memberHtml}</div>
      <div class="group-edit-hint">${editing ? "按住角色卡片上下拖动即可调整顺序，完成后点「完成」退出编辑" : "按住角色卡片左右拖动即可调整组内顺序"}</div>
    </div>`;
  }).join("");

  // 状态筛选：使用后端返回的常规状态列表（Status.ALL），天然不含会员服（VIP_MODES）的状态。
  const statuses = data.statuses && data.statuses.length ? data.statuses : STATUSES;
  const statusChips = ["", ...statuses].map((s) =>
    `<button class="chip ${state.groupStatus === s ? "active" : ""}" onclick="App.setGroupStatus('${esc(s)}')">${esc(s || "全部状态")}</button>`
  ).join("");
  const sortHtml = `<div class="chips filter-row" style="margin-bottom:10px">${timeChipsHTML(state.groupSort, "App.setGroupSort")}</div>`;

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">分组管理</h2>
      <span class="page-sub">共 ${groups.length} 个分组</span>
      <div class="spacer"></div>
      <button class="btn reg-guide-btn" onclick="App.openRegressionModeGuide()">回归模式说明</button>
      <button class="btn primary" ${lockOthers ? "disabled" : ""} onclick="App.promptCreateGroup()">新建分组</button>
    </div>
    <div class="chips filter-row" style="margin-bottom:6px">${statusChips}</div>
    ${sortHtml}
    ${cards || '<div class="empty">还没有分组，点击「新建分组」创建，再为分组选择角色。</div>'}`;
  bindGroupDrag();

  // 从“回归角色”等页面跳转过来时，滚动定位到对应分组并高亮（分组管理默认即为展开状态）。
  if (state.pendingExpand) {
    const target = content().querySelector(`.group-card[data-group-id="${state.pendingExpand}"]`);
    if (target) {
      target.scrollIntoView({ behavior: "smooth", block: "center" });
      target.classList.add("group-flash");
      setTimeout(() => target.classList.remove("group-flash"), 1600);
    }
    state.pendingExpand = 0;
  }
}

// 分组内角色拖动排序：普通模式按左右位置重排，表格行按上下位置重排。
let groupDrag = null;
let groupPointer = null;

// 生成跟随鼠标的悬浮副本，拖动期间看起来像卡片被"拎"在指针上。
function createDragGhost(host) {
  const rect = host.getBoundingClientRect();
  const ghost = document.createElement("div");
  ghost.className = "drag-ghost";
  ghost.style.width = rect.width + "px";
  if (host.tagName === "TR") {
    const table = host.closest("table");
    const cloneTable = document.createElement("table");
    cloneTable.className = table ? table.className : "data";
    cloneTable.style.width = rect.width + "px";
    cloneTable.style.tableLayout = "fixed";
    const colgroup = document.createElement("colgroup");
    const headRow = table && table.querySelector("thead tr");
    const refCells = headRow ? headRow.children : host.children;
    Array.from(refCells).forEach((cell) => {
      const col = document.createElement("col");
      col.style.width = cell.getBoundingClientRect().width + "px";
      colgroup.appendChild(col);
    });
    cloneTable.appendChild(colgroup);
    const tbody = document.createElement("tbody");
    const rowClone = host.cloneNode(true);
    rowClone.classList.remove("dragging");
    tbody.appendChild(rowClone);
    cloneTable.appendChild(tbody);
    ghost.appendChild(cloneTable);
  } else {
    ghost.appendChild(host.cloneNode(true));
  }
  ghost.style.left = rect.left + "px";
  ghost.style.top = rect.top + "px";
  // 悬浮副本保持正常外观，不显示编辑模式的禁用态。
  if (ghost.firstElementChild) ghost.firstElementChild.classList.remove("locked", "locked-row");
  ghost.querySelectorAll(".locked, .locked-row").forEach((node) => {
    node.classList.remove("locked", "locked-row");
  });
  document.body.appendChild(ghost);
  return ghost;
}

function bindGroupDrag() {
  const view = content();
  if (!view || view._groupDragBound) return;
  view._groupDragBound = true;

  const moveDragged = (e) => {
    const { host, list, startX, startY, ghost, offsetX, offsetY } = groupDrag;
    const vertical = host.tagName === "TR" || list.classList.contains("editing");
    if (ghost) {
      ghost.style.left = (e.clientX - offsetX) + "px";
      ghost.style.top = (e.clientY - offsetY) + "px";
    }
    const dx = Math.abs(e.clientX - startX);
    const dy = Math.abs(e.clientY - startY);
    // 普通模式只允许左右拖动，表格行只允许上下拖动。
    if (vertical ? dx > dy : dy > dx) return;
    e.preventDefault();
    const el = document.elementFromPoint(e.clientX, e.clientY);
    const target = el && el.closest(".drag-item[data-role-id]");
    if (!target || target === host || target.parentElement !== list) return;
    // 只允许在同一分组内重排。
    if ((target.getAttribute("data-group-id") || "") !== (host.getAttribute("data-group-id") || "")) return;
    const rect = target.getBoundingClientRect();
    const after = vertical
      ? e.clientY > rect.top + rect.height / 2
      : e.clientX > rect.left + rect.width / 2;
    list.insertBefore(host, after ? target.nextSibling : target);
  };

  const beginDrag = (e) => {
    const c = groupPointer;
    if (!c || !document.body.contains(c.host)) return;
    const rect = c.host.getBoundingClientRect();
    const ghost = createDragGhost(c.host);
    groupDrag = {
      host: c.host,
      list: c.list,
      groupId: c.groupId,
      pointerId: c.pointerId,
      startX: c.startX,
      startY: c.startY,
      ghost,
      offsetX: e.clientX - rect.left,
      offsetY: e.clientY - rect.top,
    };
    c.host.classList.add("dragging");
    document.body.classList.add("drag-active");
    try { c.host.setPointerCapture(e.pointerId); } catch (err) {}
    groupPointer = null;
  };

  view.addEventListener("pointerdown", (e) => {
    if (e.button !== 0) return;
    if (e.target.closest("button, input, select, textarea, a")) return;
    const host = e.target.closest(".drag-item[data-role-id]");
    if (!host) return;
    const list = host.parentElement;
    if (!list) return;
    const groupId = host.getAttribute("data-group-id") || list.getAttribute("data-group-id");
    if (!groupId) return;
    // 角色管理中的拖动只在编辑模式下启用；分组管理始终可拖动。
    if (state.page !== "group" && Number(state.roleGroupEdit) !== Number(groupId)) return;
    groupPointer = {
      host, list, groupId,
      pointerId: e.pointerId,
      startX: e.clientX,
      startY: e.clientY,
    };
  });

  view.addEventListener("pointermove", (e) => {
    if (groupDrag) {
      if (e.pointerId === groupDrag.pointerId) moveDragged(e);
      return;
    }
    const c = groupPointer;
    if (!c || e.pointerId !== c.pointerId) return;
    const dx = Math.abs(e.clientX - c.startX);
    const dy = Math.abs(e.clientY - c.startY);
    // 移动超过阈值立即开始拖动，无需长按等待。
    if (dx < 4 && dy < 4) return;
    const vertical = c.host.tagName === "TR" || c.list.classList.contains("editing");
    if (vertical ? dx > dy : dy > dx) return;
    beginDrag(e);
    if (groupDrag) moveDragged(e);
  });

  const cleanup = () => {
    groupPointer = null;
    if (!groupDrag) return;
    const { host, ghost } = groupDrag;
    host.classList.remove("dragging");
    document.body.classList.remove("drag-active");
    if (ghost && ghost.parentNode) ghost.parentNode.removeChild(ghost);
    groupDrag = null;
  };

  const finish = () => {
    if (!groupDrag) {
      groupPointer = null;
      return;
    }
    const { host, list, groupId } = groupDrag;
    const hostGroup = host.getAttribute("data-group-id") || "";
    const ids = Array.from(list.querySelectorAll(".drag-item[data-role-id]"))
      .filter((el) => (el.getAttribute("data-group-id") || "") === hostGroup)
      .map((el) => Number(el.getAttribute("data-role-id")));
    cleanup();
    // 先同步本地数据，避免拖动后立刻重新渲染时顺序被旧数据覆盖。
    const data = state.lastData || {};
    const group = (data.groups || []).find((g) => g.id === Number(groupId))
      || (data.rows || []).find((r) => r.is_group && r.id === Number(groupId));
    if (group && Array.isArray(group.members)) {
      const map = new Map(group.members.map((m) => [m.id, m]));
      group.members = ids.map((id) => map.get(id)).filter(Boolean);
      state.lastSignature = JSON.stringify(state.lastData);
    }
    apiCall("reorder_group_members", Number(groupId), ids).catch(() => {});
  };
  view.addEventListener("pointerup", finish);
  view.addEventListener("pointercancel", cleanup);
}

/* ---------------- 萌芽计划 ---------------- */
// 当前阶段任务面板：右侧可勾选标签（勾选状态按 “阶段:任务序号” 存入角色）
function sproutStagePanel(roleId, stageIndex, tasks) {
  const stage = SPROUT_STAGES[stageIndex] || SPROUT_STAGES[0];
  const done = new Set(tasks || []);
  return `<div class="sprout-stage-title">${esc(stage.name)} · 待完成任务</div>
    <div class="sprout-tasks">${stage.tasks.map((t, i) => {
      const key = stageIndex + ":" + i;
      const checked = done.has(key);
      return `<button class="tag ${checked ? "done" : ""}" onclick="App.toggleSproutTask(${roleId}, '${key}')">
        <span class="tag-box">${checked ? "✓" : ""}</span>${esc(t)}
      </button>`;
    }).join("")}</div>`;
}

function sproutDetailHtml(r) {
  const progress = Math.max(0, Math.min(SPROUT_STAGES.length - 1, Number(r.progress || 0)));
  const labels = SPROUT_STAGES.map((s, i) =>
    `<span class="${i === progress ? "on" : ""}">${esc(s.name)}</span>`
  ).join("");
  return `<tr class="sprout-detail-row"><td colspan="6">
    <div class="sprout-detail">
      <div class="sprout-left">
        <div class="sprout-slider-head">当前进度：<b>${esc(SPROUT_STAGES[progress].name)}</b></div>
        <input type="range" class="sprout-slider" min="0" max="${SPROUT_STAGES.length - 1}" step="1" value="${progress}"
          oninput="App.previewSproutStage(${r.id}, this.value)" onchange="App.saveSproutProgress(${r.id}, this.value)">
        <div class="sprout-stage-labels" id="sprout-labels-${r.id}">${labels}</div>
      </div>
      <div class="sprout-right" id="sprout-tasks-${r.id}">${sproutStagePanel(r.id, progress, r.tasks)}</div>
    </div>
  </td></tr>`;
}

function renderSprout(data) {
  const rows = data.rows || [];
  // 缓存各角色的进度与勾选任务，供滑块/标签即时更新使用。
  state.sproutCache = {};
  const body = rows.map((r) => {
    state.sproutCache[r.id] = { progress: Number(r.progress || 0), tasks: (r.tasks || []).slice() };
    const expanded = state.expanded.has(r.id);
    return `<tr class="${expanded ? "expanded" : ""}" ondblclick="App.toggleCard(${r.id})" title="双击展开进度与任务">
    <td><b>${esc(r.name)}</b></td>
    <td>${esc(r.server)}</td>
    <td><span class="badge green">${esc(r.status)}</span></td>
    <td>${esc(r.elapsed)}</td>
    <td>${esc(r.remark)}</td>
    <td>
      <div class="row-actions">
        <button class="btn small" onclick="event.stopPropagation();App.promptEditRemark(${r.id}, ${jsArg(r.remark)})">编辑备注</button>
        <button class="btn small" onclick="event.stopPropagation();App.promptRename(${r.id}, ${jsArg(r.name)})">改名</button>
        <button class="btn small danger" onclick="event.stopPropagation();App.confirmDelete(${r.id}, ${jsArg(r.name)})">删除</button>
      </div>
    </td>
  </tr>${expanded ? sproutDetailHtml(r) : ""}`;
  }).join("");

  const filterHtml = `<div class="chips filter-row">${[
    ["", "全部"],
    ["lt15", "不足15天"],
    ["gte15", "15天以上（含15天）"],
  ].map(([value, label]) =>
    `<button class="chip ${(state.sproutAge || "") === value ? "active" : ""}" onclick="App.setSproutAge('${value}')">${label}</button>`
  ).join("")}</div>`;

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">萌芽计划</h2>
      <span class="page-sub">共 ${rows.length} 个角色 · 双击行展开进度与任务</span>
      <div class="spacer"></div>
      <button class="btn" onclick="App.legacy('export_sprout')">导出萌芽计划</button>
      <button class="btn" onclick="App.openSproutProcess()">萌芽计划流程</button>
    </div>
    ${filterHtml}
    <div class="table-wrap">
      <table class="data">
        <thead><tr><th>角色名称</th><th>服务器</th><th>状态</th><th>萌芽时间</th><th>导师（备注）</th><th>操作</th></tr></thead>
        <tbody>${body || '<tr><td colspan="6" class="center page-sub">暂无萌芽计划角色</td></tr>'}</tbody>
      </table>
    </div>`;
}

/* ---------------- 项目窗口布局（窗口管理） ---------------- */
function renderWindowLayout(data) {
  const windows = data.windows || [];
  const available = data.available;
  const names = data.layoutNames || [];
  const screen = data.screen || [0, 0, 1920, 1080];
  const calc = state.calcResult;
  const selCount = state.winSel.size;
  const ci = state.calcInput || {};
  const swVal = ci.sw || (screen[2] - screen[0] || 1920);
  const shVal = ci.sh || (screen[3] - screen[1] || 1080);
  const nVal = ci.n || (selCount || windows.length || 4);

  // 窗口以“标签式行”展示，点击即确认选中（高亮）
  const winTags = windows.map((w) => {
    const on = state.winSel.has(w.index);
    const sizeText = w.minimized ? "已最小化" : `${w.width}×${w.height}`;
    return `<button class="win-tag ${on ? "active" : ""}" onclick="App.toggleWinSel(${w.index})" title="${esc(w.title)}">
      <span class="win-tag-title">${esc(w.title)}</span>
      <span class="win-tag-size">${sizeText}</span>
    </button>`;
  }).join("");

  // 游戏以管理员权限运行时不提权就无法调整窗口（UIPI 拦截，表现为恢复 0/N）
  const adminBanner = data.isAdmin ? "" : `
    <div class="win-section" style="border:1px solid #f0b429;background:rgba(240,180,41,.08)">
      <div class="win-section-title">⚠ 未以管理员身份运行</div>
      <div class="page-sub">游戏窗口以管理员权限运行时，Windows 会拒绝普通权限进程移动/调整窗口，导致「恢复 0/N 个窗口」。</div>
      <div class="row-actions" style="margin-top:8px">
        <button class="btn primary" onclick="App.restartAsAdmin()">以管理员身份重启</button>
      </div>
    </div>`;

  const schemeOptions = names.map((n) =>
    `<option value="${esc(n)}" ${state.winScheme === n ? "selected" : ""}>${esc(n)}</option>`
  ).join("");

  const calcHtml = `
    <div class="win-section">
      <div class="win-section-title">布局计算器</div>
      <div class="inline-row">
        <label>屏幕宽 <input type="number" id="calc-sw" value="${swVal}" min="1"></label>
        <label>屏幕高 <input type="number" id="calc-sh" value="${shVal}" min="1"></label>
        <label>窗口数 <input type="number" id="calc-n" value="${nVal}" min="1"></label>
      </div>
      <div class="row-actions" style="margin-top:8px">
        <button class="btn" onclick="App.calcLayout()">计算</button>
        <button class="btn primary" id="calc-apply" ${calc && selCount ? "" : "disabled"} onclick="App.applyCalculated()">应用</button>
      </div>
      <div class="calc-result">${calc
        ? `${calc.rows} 行 × ${calc.cols} 列 · 窗口 ${calc.win_w}×${calc.win_h} · 间距 ${calc.h_spacing}px`
        : '<span class="page-sub">填写参数后点「计算」，并先在下方选中窗口，即可「应用」</span>'}</div>
    </div>`;

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">项目窗口布局</h2>
      <span class="page-sub">已选中 ${selCount} / ${windows.length} 个窗口${available ? "" : " · 未安装 pygetwindow，无法获取窗口"}</span>
      <div class="spacer"></div>
      <button class="btn" onclick="App.refreshWindows()">刷新列表</button>
      <button class="btn ghost" onclick="App.clearWinSel()">取消选中</button>
    </div>

    ${adminBanner}

    <div class="win-grid">
      <div class="win-section">
        <div class="win-section-title">明日之后窗口（点击标签确认选中）</div>
        <div class="win-tags">${winTags || '<span class="page-sub">未找到「明日之后」窗口</span>'}</div>
      </div>

      <div class="win-section">
        <div class="win-section-title">自定义尺寸与间距</div>
        <div class="inline-row">
          <label>宽度 <input type="number" id="win-w" value="800" min="1"></label>
          <label>高度 <input type="number" id="win-h" value="600" min="1"></label>
        </div>
        <div class="inline-row">
          <label>水平间距 <input type="number" id="win-hs" value="20" min="0"></label>
          <label>垂直间距 <input type="number" id="win-vs" value="20" min="0"></label>
        </div>
        <div class="inline-row">
          <label>方向
            <select id="win-dir" class="select-mini">
              <option>先水平后垂直</option>
              <option>先垂直后水平</option>
            </select>
          </label>
        </div>
        <div class="row-actions" style="margin-top:8px">
          <button class="btn primary" onclick="App.applyCustomLayout()">按自定义尺寸排列</button>
        </div>
        <div class="row-actions" style="margin-top:8px">
          <button class="btn" onclick="App.applyPreset('grid',2,2)">2×2 网格</button>
          <button class="btn" onclick="App.applyPreset('grid',3,3)">3×3 网格</button>
          <button class="btn" onclick="App.applyPreset('horizontal')">水平平铺</button>
          <button class="btn" onclick="App.applyPreset('vertical')">垂直平铺</button>
        </div>
      </div>
    </div>

    ${calcHtml}

    <div class="win-section">
      <div class="win-section-title">自定义布局方案</div>
      <div class="inline-row">
        <label>方案名称 <input type="text" id="win-scheme-name" placeholder="例如 方案1"></label>
        <button class="btn" onclick="App.saveScheme()">保存当前布局</button>
      </div>
      <div class="inline-row" style="margin-top:8px">
        <select id="win-scheme-select" class="select-mini" onchange="App.selectScheme(this.value)">
          <option value="">选择已保存方案</option>
          ${schemeOptions}
        </select>
        <button class="btn primary" ${state.winScheme ? "" : "disabled"} onclick="App.applyScheme()">应用方案</button>
        <button class="btn danger" ${state.winScheme ? "" : "disabled"} onclick="App.deleteScheme()">删除方案</button>
      </div>
    </div>`;
}

/* ---------------- 服务器金条信息 ---------------- */
function renderServer(data) {
  const title = state.page === "coop_server" ? "共创服金条信息" : "经典服金条信息";
  const exportAction = state.page === "coop_server" ? "export_coop_gold" : "export_classic_gold";
  const exportLabel = state.page === "coop_server" ? "导出共创服金条" : "导出经典服金条";
  const summary = data.summary || {};
  const rows = data.rows || [];
  const change = Number(summary.dailyChange || 0);

  const cards = rows.map((r) => {
    const cardKey = "srv:" + (r.key || r.name) + (r.is_group ? ":group" : "");
    const expanded = state.expanded.has(cardKey);
    const roles = r.roles || [];
    const roleRows = roles.map((m) => `<tr>
      <td>${esc(m.name)}</td>
      <td>${esc(m.server)}</td>
      <td>${esc(m.status)}${m.trade_banned ? ' <span class="badge amber">封交易</span>' : ""}</td>
      <td class="num">${fmt(m.gold)}</td>
    </tr>`).join("");

    return `<div class="card server-card ${expanded ? "expanded" : ""}" ondblclick="App.toggleCard(${jsArg(cardKey)})" title="双击展开 / 收起角色">
      <div class="server-head">
        <span class="chevron">${expanded ? "▾" : "▸"}</span>
        <span class="s-name">${esc(r.name)}</span>
        <span class="badge ${r.is_group ? "blue" : "gray"}">${fmt(r.total_roles)} 角色</span>
        ${r.trade_banned ? `<span class="badge amber">封交易 ${fmt(r.trade_banned)}</span>` : ""}
        ${r.banned ? `<span class="badge red">封号 ${fmt(r.banned)}</span>` : ""}
        <div class="spacer"></div>
        <span class="srv-metric">总金条 <b>${fmt(r.total_gold)}</b></span>
        <span class="srv-metric">可用 <b>${fmt(r.available_gold)}</b></span>
        <span class="srv-metric">比例 ${esc(r.rate)}</span>
      </div>
      ${expanded ? `<div class="server-roles">
        ${roles.length ? `<table class="data">
          <thead><tr><th>角色</th><th>服务器</th><th>状态</th><th class="num">金条</th></tr></thead>
          <tbody>${roleRows}</tbody>
        </table>` : '<div class="page-sub">该服务器暂无角色</div>'}
      </div>` : ""}
    </div>`;
  }).join("");

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">${title}</h2>
      <span class="page-sub">双击卡片展开对应服务器的角色</span>
      <div class="spacer"></div>
      <button class="btn" onclick="App.legacy('${exportAction}')">${esc(exportLabel)}</button>
      <div class="chips">
        <button class="chip ${state.groupBy ? "active" : ""}" onclick="App.toggleGroupBy()">按合区汇总</button>
      </div>
    </div>
    <div class="stat-cards">
      <div class="stat-card"><div class="label">总可用金条</div><div class="value">${fmt(summary.available)}</div></div>
      <div class="stat-card"><div class="label">日增量</div><div class="value ${change > 0 ? "up" : change < 0 ? "down" : ""}">${signed(change)}</div></div>
      <div class="stat-card"><div class="label">服务器 / 组合数</div><div class="value">${rows.length}</div></div>
    </div>
    ${cards || '<div class="empty">暂无数据</div>'}`;
}

/* ---------------- 周常完成情况 ---------------- */
function renderWeekly(data) {
  const stats = data.stats || { total: 0, raid: 0, alliance: 0, iron: 0 };
  const servers = data.servers || [];
  const sections = servers.map((srv) => `
    <div class="group-title"><span class="bar"></span>${esc(srv.name)}<span class="page-sub">${srv.members.length} 人</span></div>
    <div class="table-wrap">
      <table class="data">
        <thead><tr><th>角色</th><th class="center">周本</th><th class="center">联盟</th><th class="center">铁手</th></tr></thead>
        <tbody>
          ${srv.members.map((m) => `<tr>
            <td>${esc(m.name)}</td>
            <td class="center">${m.raid === null
              ? '<span class="badge gray" title="周积分上限为 360，不开放周本">-</span>'
              : `<button class="weekly-chip ${m.raid ? "done" : ""}" onclick="App.toggleWeekly(${m.id},'weekly_raid')">${m.raid ? "已完成" : "未完成"}</button>`}</td>
            <td class="center">${m.alliance === null
              ? '<span class="badge gray" title="周积分上限非 600，不开放联盟">-</span>'
              : `<button class="weekly-chip ${m.alliance ? "done" : ""}" onclick="App.toggleWeekly(${m.id},'weekly_alliance')">${m.alliance ? "已完成" : "未完成"}</button>`}</td>
            <td class="center">
              <button class="weekly-chip ${m.iron ? "done" : ""}" onclick="App.toggleWeekly(${m.id},'weekly_iron')">${m.iron ? "已完成" : "未完成"}</button>
            </td>
          </tr>`).join("")}
        </tbody>
      </table>
    </div>`).join("");

  const serverChips = [["", "全部服"], ["classic", "经典服"], ["coop", "共创服"]].map(([key, label]) =>
    `<button class="chip ${state.weeklyServer === key ? "active" : ""}" onclick="App.setWeeklyServer('${key}')">${label}</button>`
  ).join("");

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">周常完成情况</h2>
      <span class="page-sub">点击状态即可切换 · 队伍含经典服与共创服</span>
    </div>
    <div class="chips filter-row" style="margin-bottom:10px">${serverChips}</div>
    <div class="stat-cards">
      <div class="stat-card"><div class="label">周本完成</div><div class="value">${stats.raid} / ${stats.total}</div></div>
      <div class="stat-card"><div class="label">联盟完成</div><div class="value">${stats.alliance} / ${stats.total}</div></div>
      <div class="stat-card"><div class="label">铁手完成</div><div class="value">${stats.iron} / ${stats.total}</div></div>
    </div>
    ${sections || '<div class="empty">暂无可统计角色</div>'}`;
}

/* ---------------- 周积分完成情况 ---------------- */
/* ---------------- 小号补分策略（数据来源：积分.xlsx） ---------------- */
const SCORE_STRATEGY = {
  daily: [
    ["援助（40级前）", 20, 7, 140, "否", "否"],
    ["援助（40级后）", 30, 7, 210, "否", "车队"],
    ["讨伐日常副本（30级以后）", 20, 7, 140, "是", "组队"],
    ["讨伐日常副本（15级以后）", 15, 14, 210, "是", "组队"],
    ["整备突袭（十庄以下）", 3, 7, 21, "否", "否"],
    ["整备突袭（十到十二庄）", 4, 7, 28, "否", "否"],
    ["整备突袭（十四庄以上）", 5, 7, 35, "否", "否"],
    ["巡逻（困难）", 10, 7, 70, "否", "四人以上组队"],
    ["巡逻（普通）", 8, 7, 56, "否", "两人以上组队"],
    ["巡逻（简单）", 6, 7, 42, "否", "一人以上组队"],
    ["蓝潮（制作台）", 8, 7, 56, "否", "组队"],
    ["蓝潮（道具）", 16, 7, 112, "否", "组队"],
    ["蓝潮（全做）", 48, 7, 336, "否", "组队"],
    ["逃脱乐园", 2, 7, 14, "否", "组队"],
    ["舞会（做完）", 15, 7, 105, "否", "营地"],
    ["舞会（没做完）", 7, 7, 49, "否", "营地"],
    ["海钓", 5, 7, 35, "否", "否"],
    ["同居任务", 3, 7, 21, "否", "否"],
    ["车队任务（不推荐）", 3, 7, 21, "否", "否"],
  ],
  weekly: [
    ["讨伐周本（40级以后）", 40, 1, 40, "是", "组队"],
    ["普通周本（35级以后）", 35, 2, 70, "是", "组队"],
    ["普通联盟（82级以后）", 36, 1, 36, "否", "组队"],
    ["讨伐联盟（85级以后）", 50, 1, 50, "否", "组队"],
    ["铁手", 40, 1, 40, "否", "营地"],
    ["尸潮", 2, "18（十分钟内）", 36, "否", "否"],
    ["采集（80级以下）", 100, 1, 100, "否", "否"],
    ["采集（80级以上）", 120, 1, 120, "否", "否"],
    ["禁区宝箱", 12, 16, 192, "否", "否"],
  ],
};

/* 补分策略筛选：双倍与共享两个维度互相独立，切换其中一个不影响另一个 */
let strategyFilter = { double: "", share: "" };

function strategyMatches(row) {
  if (strategyFilter.double && row[4] !== strategyFilter.double) return false;
  if (strategyFilter.share) {
    const shareable = !!row[5] && row[5] !== "否";
    if (strategyFilter.share === "yes" && !shareable) return false;
    if (strategyFilter.share === "no" && shareable) return false;
  }
  return true;
}

function strategyFilterChips() {
  const chip = (group, value, label) => {
    const active = strategyFilter[group] === value;
    return `<button class="chip ${active ? "active" : ""}" onclick="App.setStrategyFilter('${group}','${value}')">${label}</button>`;
  };
  return '<span class="query-label">双倍</span>'
    + chip("double", "", "全部")
    + chip("double", "是", "是")
    + chip("double", "否", "否")
    + '<span class="query-label" style="margin-left:10px">共享</span>'
    + chip("share", "", "全部")
    + chip("share", "yes", "可共享")
    + chip("share", "no", "不可共享");
}

function strategyTableBody() {
  const daily = SCORE_STRATEGY.daily.filter(strategyMatches);
  const weekly = SCORE_STRATEGY.weekly.filter(strategyMatches);
  if (!daily.length && !weekly.length) {
    return '<tr><td colspan="6" class="center page-sub">没有匹配的补分方式</td></tr>';
  }
  const groupRow = (label) => `<tr class="strategy-group"><td colspan="6">${label}</td></tr>`;
  return (daily.length ? groupRow("日常类") + scoreStrategyRows(daily) : "")
    + (weekly.length ? groupRow("周常类") + scoreStrategyRows(weekly) : "");
}

function scoreStrategyRows(rows) {
  return rows.map((r) => `<tr>
    <td>${esc(r[0])}</td>
    <td class="num">${r[1]}</td>
    <td class="num">${r[2]}</td>
    <td class="num">${r[3]}</td>
    <td class="center">${esc(r[4])}</td>
    <td>${esc(r[5])}</td>
  </tr>`).join("");
}

function completionTable(servers) {
  return servers.map((srv) => `
    <div class="group-title"><span class="bar"></span>${esc(srv.name)}<span class="page-sub">${srv.members.length} 人</span></div>
    <div class="table-wrap">
      <table class="data">
        <thead><tr>
          <th>角色</th><th>状态</th><th class="num">周积分</th><th class="num">达标目标</th>
          <th class="center">是否达标</th><th class="num">还差</th>
        </tr></thead>
        <tbody>
          ${srv.members.map((m) => {
            const limit = Number(m.limit) || 0;
            const ratio = limit > 0 ? Number(m.score) / limit : 0;
            let badge = "green";
            let label = "已达标";
            if (!m.completed) {
              if (ratio >= 0.9) {
                badge = "yellow";
                label = "即将完成";
              } else if (ratio >= 0.5) {
                badge = "orange";
                label = "完成一半";
              } else {
                badge = "red";
                label = "未达标";
              }
            }
            const percent = limit > 0 ? Math.round(ratio * 100) : 0;
            return `<tr>
              <td>${esc(m.name)}</td>
              <td>${esc(m.status)}</td>
              <td class="num">${fmt(m.score)}</td>
              <td class="num">${fmt(m.limit)}</td>
              <td class="center"><span class="badge ${badge}" title="完成 ${percent}%">${label}</span></td>
              <td class="num">${fmt(m.diff)}</td>
            </tr>`;
          }).join("")}
        </tbody>
      </table>
    </div>`).join("");
}

function completionStageOf(m) {
  const limit = Number(m.limit) || 0;
  const ratio = limit > 0 ? Number(m.score) / limit : 0;
  if (m.completed) return "done";
  if (ratio >= 0.9) return "near";
  if (ratio >= 0.5) return "half";
  return "low";
}

function completionAllMembers(data) {
  if (data.group_by) {
    return (data.groups || []).flatMap((g) => (g.servers || []).flatMap((s) => s.members || []));
  }
  return (data.servers || []).flatMap((s) => s.members || []);
}

function completionStageChips(data) {
  const all = completionAllMembers(data);
  const count = (stage) => all.filter((m) => completionStageOf(m) === stage).length;
  const cur = state.completionStage || "";
  const defs = [
    ["", "全部", all.length],
    ["low", "未达标", count("low")],
    ["half", "完成一半", count("half")],
    ["near", "即将完成", count("near")],
    ["done", "已完成", count("done")],
  ];
  return defs.map(([key, label, n]) =>
    `<button class="chip ${cur === key ? "active" : ""}" onclick="App.setCompletionStage('${key}')">${label} ${n}</button>`
  ).join("");
}

function renderCompletion(data) {
  const stage = state.completionStage || "";
  const filterMembers = (members) => (stage ? members.filter((m) => completionStageOf(m) === stage) : members);
  const pickServers = (servers) => (servers || [])
    .map((s) => Object.assign({}, s, { members: filterMembers(s.members || []) }))
    .filter((s) => s.members.length);

  let sections = "";
  if (data.group_by) {
    sections = (data.groups || []).map((g) => {
      const servers = pickServers(g.servers);
      if (!servers.length) return "";
      const total = servers.reduce((n, s) => n + s.members.length, 0);
      const incomplete = servers.reduce(
        (n, s) => n + s.members.filter((m) => !m.completed).length, 0
      );
      return `<div class="group-title"><span class="bar"></span>${g.name === "未分组" ? "未分组" : "【组合】" + esc(g.name)}
        <span class="page-sub">${stage ? "筛选后" : "总"} ${total} 人 · 未完成 ${incomplete} 人</span></div>
      ${completionTable(servers)}`;
    }).join("");
  } else {
    const servers = pickServers(data.servers);
    sections = servers.length ? completionTable(servers) : "";
  }

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">周积分完成情况</h2>
      <div class="spacer"></div>
      <div class="chips">
        <button class="chip" onclick="App.showScoreStrategy()">补分策略</button>
        <button class="chip ${state.groupBy ? "active" : ""}" onclick="App.toggleGroupBy()">按合区汇总</button>
      </div>
    </div>
    <div class="query-row"><span class="query-label">完成度</span>${completionStageChips(data)}</div>
    ${sections || `<div class="empty">${stage ? "没有符合筛选的角色" : "暂无可统计角色"}</div>`}`;
}

/* ---------------- 副本日历 ---------------- */
function renderDungeon(data) {
  const days = data.days || [];
  const dungeons = data.dungeons || [];
  const loading = state.dungeonLoading || data.loading;
  const resetMarkers = state.dungeonConfigKey !== data.configKey;
  state.dungeonConfigKey = data.configKey;
  state.dungeonMarkers = dungeons.map((_, index) =>
    resetMarkers ? false : Boolean(state.dungeonMarkers[index])
  );
  state.dungeon = { year: data.year, month: data.month };

  const cells = [];
  if (dungeons.length) {
    const firstWeek = days.length ? days[0].week : 0;
    for (let i = 0; i < firstWeek; i++) {
      cells.push('<div class="calendar-cell empty-cell"></div>');
    }
    days.forEach((day) => {
      const index = day.dungeonIndex;
      const marked = index >= 0 && Boolean(state.dungeonMarkers[index]);
      const colors = data.markerColors || [];
      const color = colors.length ? colors[index % colors.length] : "#c8e6c9";
      cells.push(`<div class="calendar-cell dungeon-cell ${day.isToday ? "today" : ""} ${marked ? "marked" : ""}" ${marked ? `style="background:${esc(color)}"` : ""}>
        <div class="calendar-day">${day.day}</div>
        <span class="dungeon-name">${esc(day.dungeon)}</span>
        <div class="dungeon-meta">
          ${day.weekly ? `<span>周本：${esc(day.weekly)}</span>` : ""}
          ${day.alliance ? `<span>联盟：${esc(day.alliance)}</span>` : ""}
        </div>
      </div>`);
    });
  }

  const sourceText = loading
    ? "正在从 Gitee 拉取配置..."
    : data.loaded
      ? `配置源：Gitee | 每日副本 ${dungeons.length} 个 | 周本+联盟云端控制`
      : "配置加载失败，使用本地默认副本/周本/联盟配置";
  const disabled = loading ? "disabled" : "";
  const markerDisabled = loading || !dungeons.length ? "disabled" : "";
  const calendarBody = dungeons.length
    ? `<div class="calendar-grid">${cells.join("")}</div>`
    : '<div class="empty">正在加载配置或配置为空，请稍后或点击「重新拉取配置」</div>';

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">副本日历</h2>
      <button class="btn small" onclick="App.dungeonMonth(-1)" ${disabled}>‹ 上月</button>
      <span class="page-sub" style="font-weight:600;color:#1f2937">${data.year} 年 ${data.month} 月</span>
      <button class="btn small" onclick="App.dungeonMonth(1)" ${disabled}>下月 ›</button>
      <button class="btn small" onclick="App.dungeonToday()" ${disabled}>今日</button>
      <div class="spacer"></div>
      <button class="btn" onclick="App.openDungeonMarkers()" ${markerDisabled}>标记副本（多选）</button>
      <button class="btn" onclick="App.clearDungeonMarkers()" ${markerDisabled}>清除所有标记</button>
      <button class="btn" onclick="App.reloadDungeonConfig()" ${disabled}>重新拉取配置</button>
    </div>
    <div class="inline-row dungeon-source"><span>${esc(sourceText)}</span></div>
    <div class="calendar dungeon-calendar">
      <div class="calendar-head">
        <div>周日</div><div>周一</div><div>周二</div><div>周三</div><div>周四</div><div>周五</div><div>周六</div>
      </div>
      ${calendarBody}
    </div>
    <div class="page-sub dungeon-footer">每日副本 + 周本（3周轮换） + 联盟（4周轮换） | 多选标记高亮</div>`;
}

/* ---------------- 流水日历 ---------------- */
let flowSuggestionSeq = 0;
async function updateFlowSuggestions(keyword) {
  const list = document.getElementById("flow-role-options");
  if (!list) return;
  const value = (keyword || "").trim();
  const seq = ++flowSuggestionSeq;
  if (!value) {
    list.innerHTML = "";
    return;
  }
  try {
    const res = await apiCall("search_flow_roles", value);
    if (seq !== flowSuggestionSeq || state.page !== "flow") return;
    list.innerHTML = (res.items || []).map((r) =>
      `<option value="${esc(r.name)} (${esc(r.server)})">${esc(r.server)} · ${fmt(r.gold)} 金条</option>`
    ).join("");
  } catch (e) {}
}

function bindFlowRoleSearch() {
  const input = document.getElementById("flow-role-search");
  if (!input) return;
  let timer = null;
  input.addEventListener("input", () => {
    clearTimeout(timer);
    timer = setTimeout(() => updateFlowSuggestions(input.value), 180);
  });
  input.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      App.searchFlowRole(input.value);
    }
  });
}

function renderFlow(data) {
  const days = data.days || [];
  const firstWeek = days.length ? days[0].week : 0;
  const totals = data.today_totals || { classic: 0, coop: 0, vip: 0 };
  const selectedRole = data.role || null;
  const previous = state.flow || {};
  const searchValue = selectedRole ? (previous.search || selectedRole.name) : "";

  const options = (data.filters || []).map(
    (f) => `<option value="${esc(f)}" ${f === data.filter ? "selected" : ""}>${esc(f)}</option>`
  ).join("");

  const cells = [];
  for (let i = 0; i < firstWeek; i++) {
    cells.push('<div class="calendar-cell empty-cell"></div>');
  }
  days.forEach((d) => {
    let values = "";
    if (!d.isFuture) {
      if (selectedRole) {
        const value = d.role || 0;
        values = `<div class="${value > 0 ? "pos" : value < 0 ? "neg" : ""}">流水 ${signed(value)}</div>`;
      } else {
        values = `
          <div class="${d.classic > 0 ? "pos" : d.classic < 0 ? "neg" : ""}">经典 ${signed(d.classic)}</div>
          <div class="${d.coop > 0 ? "pos" : d.coop < 0 ? "neg" : ""}">共创 ${signed(d.coop)}</div>
          <div class="${d.vip > 0 ? "pos" : d.vip < 0 ? "neg" : ""}">会员 ${signed(d.vip)}</div>`;
      }
    }
    cells.push(`<div class="calendar-cell ${d.isToday ? "today" : ""}">
      <div class="calendar-day">${d.day}</div>
      <div class="calendar-values">${values}</div>
    </div>`);
  });

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">流水日历</h2>
      <button class="btn small" onclick="App.flowMonth(-1)">‹ 上月</button>
      <span class="page-sub" style="font-weight:600;color:#1f2937">${data.year} 年 ${data.month} 月</span>
      <button class="btn small" onclick="App.flowMonth(1)">下月 ›</button>
      <button class="btn small" onclick="App.flowToday()">今日</button>
      <div class="spacer"></div>
      <select class="select-mini" onchange="App.setFlowFilter(this.value)">${options}</select>
    </div>
    <div class="flow-role-bar card">
      <span class="flow-bar-label">角色流水查询</span>
      <input id="flow-role-search" class="input-mini" list="flow-role-options"
        placeholder="输入角色名或服务器，支持模糊搜索" value="${esc(searchValue)}">
      <button class="btn primary small" onclick="App.searchFlowRole(document.getElementById('flow-role-search').value)">查询</button>
      <button class="btn small" onclick="App.clearFlowRole()" ${selectedRole ? "" : "disabled"}>清除角色筛选</button>
      <span class="page-sub flow-current-role">${selectedRole ? `当前：${esc(selectedRole.name)}（${esc(selectedRole.server)}）` : "当前显示服务器汇总"}</span>
    </div>
    <div class="stat-cards">
      <div class="stat-card"><div class="label">本日经典服增量</div><div class="value ${totals.classic > 0 ? "up" : totals.classic < 0 ? "down" : ""}">${signed(totals.classic)}</div></div>
      <div class="stat-card"><div class="label">本日共创服增量</div><div class="value ${totals.coop > 0 ? "up" : totals.coop < 0 ? "down" : ""}">${signed(totals.coop)}</div></div>
      <div class="stat-card"><div class="label">本日会员服增量</div><div class="value ${totals.vip > 0 ? "up" : totals.vip < 0 ? "down" : ""}">${signed(totals.vip)}</div></div>
    </div>
    <div class="calendar">
      <div class="calendar-head">
        <div>周日</div><div>周一</div><div>周二</div><div>周三</div><div>周四</div><div>周五</div><div>周六</div>
      </div>
      <div class="calendar-grid">${cells.join("")}</div>
    </div>
    <div class="flow-export-bar card">
      <span class="flow-bar-label">导出近30天流水（含今天）</span>
      <button class="btn small" onclick="App.exportFlow('classic')">经典服</button>
      <button class="btn small" onclick="App.exportFlow('coop')">共创服</button>
      <button class="btn small" onclick="App.exportFlow('vip')">会员服</button>
      <button class="btn small" onclick="App.exportFlow('role')" ${selectedRole ? "" : "disabled"}>当前角色</button>
      <button class="btn small" onclick="App.exportFlow('filter')" ${data.filter && data.filter !== "全部" ? "" : "disabled"}>当前服务器/组合</button>
    </div>`;
  state.flow = {
    ...previous,
    year: data.year,
    month: data.month,
    filter: data.filter,
    role_id: selectedRole ? selectedRole.id : null,
    search: searchValue,
  };
  bindFlowRoleSearch();
}

/* ---------------- 登录管理 ---------------- */
function renderLogin(data) {
  const days = data.days || [];
  const firstWeek = days.length ? days[0].week : 0;
  const selected = data.selected || "";
  const items = data.items || [];

  const cells = [];
  for (let i = 0; i < firstWeek; i++) {
    cells.push('<div class="calendar-cell empty-cell"></div>');
  }
  days.forEach((d) => {
    const cls = ["calendar-cell login-cell", d.is_today ? "today" : "", d.is_selected ? "selected" : ""]
      .filter(Boolean).join(" ");
    cells.push(`<div class="${cls}" onclick="App.loginSelectDate('${d.date}')" title="${d.count} 个角色登录">
      <div class="calendar-day">${d.day}</div>
      <div class="login-count ${d.count ? "" : "zero"}">${d.count ? d.count + " 人" : "—"}</div>
    </div>`);
  });

  const rows = items.map((it) => `<tr>
    <td>${esc(it.name)}</td>
    <td>${esc(it.server || "未知服务器")}</td>
    <td class="num">${esc(it.time || "-")}</td>
  </tr>`).join("");

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">登录管理</h2>
      <button class="btn small" onclick="App.loginMonth(-1)">‹ 上月</button>
      <span class="page-sub" style="font-weight:600;color:#1f2937">${data.year} 年 ${data.month} 月</span>
      <button class="btn small" onclick="App.loginMonth(1)">下月 ›</button>
      <button class="btn small" onclick="App.loginToday()">今日</button>
      <div class="spacer"></div>
      <button class="btn" onclick="App.exportLogin()">导出当天登录角色</button>
    </div>
    <div class="login-layout">
      <div class="calendar login-calendar">
        <div class="calendar-head">
          <div>周日</div><div>周一</div><div>周二</div><div>周三</div><div>周四</div><div>周五</div><div>周六</div>
        </div>
        <div class="calendar-grid">${cells.join("")}</div>
      </div>
      <div class="login-panel">
        <div class="login-panel-head">
          <b>${esc(selected)}${data.is_today ? "（今天）" : ""}</b>
          <span class="page-sub">共 ${data.total || 0} 个角色</span>
        </div>
        <div class="table-wrap login-list">
          <table class="data">
            <thead><tr><th>角色</th><th>服务器</th><th class="num">最后在线</th></tr></thead>
            <tbody>${rows || '<tr><td colspan="3" class="center page-sub">当天没有登录记录</td></tr>'}</tbody>
          </table>
        </div>
      </div>
    </div>
    <div class="page-sub" style="margin-top:10px">点击日历中的日期查看当天登录情况；已不在数据库中的角色同样会显示。</div>`;
  state.login = { year: data.year, month: data.month, date: selected };
}

/* ---------------- 金条换算 ---------------- */
function gcRoleLabel(r) {
  return `${r.name} (${r.server}) · ${fmt(r.gold)} 金条`;
}
function gcRoleMatches(r, kw) {
  if (!kw) return true;
  return fuzzyMatch(r.name, kw) || fuzzyMatch(r.server, kw);
}
function renderGcRoleList() {
  const box = document.getElementById("gc-role-list");
  if (!box) return;
  const roles = ((state.lastData || {}).roles) || [];
  const kw = (state.gcRoleSearch || "").trim();
  const list = roles.filter((r) => gcRoleMatches(r, kw));
  if (!list.length) {
    box.innerHTML = `<div class="gc-role-empty">${kw ? "没有匹配的角色" : "暂无角色"}</div>`;
  } else {
    const shown = list.slice(0, 200);
    box.innerHTML = shown.map((r) =>
      `<div class="gc-role-item ${r.id === state.gcRoleId ? "selected" : ""}" onmousedown="App.pickGcRole(${r.id});return false;">${esc(r.name)} <span class="m-server">(${esc(r.server)})</span><span class="g-gold">${fmt(r.gold)}</span></div>`
    ).join("") + (list.length > 200 ? `<div class="gc-role-empty">仅显示前 200 个，继续输入可缩小范围</div>` : "");
  }
}
function renderGoldConvert(data) {
  const servers = data.servers || [];
  const groups = data.serverGroups || [];
  const roles = data.roles || [];
  const rates = data.rates || {};
  const groupOptions = groups.map(
    (s) => `<option value="group:${esc(s)}">${esc(s)}</option>`
  ).join("");
  const serverOptions = servers.map(
    (s) => `<option value="${esc(s)}">${esc(s)}</option>`
  ).join("");
  const selectedGc = roles.find((r) => r.id === state.gcRoleId);
  const gcInputValue = state.gcRoleId && selectedGc
    ? gcRoleLabel(selectedGc)
    : (state.gcRoleSearch || "");

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">金条换算</h2>
      <span class="page-sub">按服务器汇率换算金条价值，可标记服务器汇率</span>
      <div class="spacer"></div>
    </div>
    <div class="card settings-card">
      <div class="card-title">汇率换算</div>
      <div class="form-col">
        <div class="inline-row">
          <label>服务器</label>
          <select id="gc-server" onchange="App.gcOnServer()">
            <option value="">选择服务器或组合</option>
            ${groupOptions ? `<optgroup label="服务器组合">${groupOptions}</optgroup>` : ""}
            ${serverOptions ? `<optgroup label="单个服务器">${serverOptions}</optgroup>` : ""}
          </select>
          <label>汇率</label>
          <input type="number" id="gc-rate" min="0" step="0.01" placeholder="例如 100" oninput="App.gcCalc()">
          <button class="btn small" onclick="App.gcMarkRate()">标记汇率到服务器</button>
        </div>
        <div class="inline-row">
          <label>角色</label>
          <div class="gc-role-picker">
            <input id="gc-role-search" type="search" placeholder="输入角色名 / 服务器 模糊查找，回车或点击选择"
              value="${esc(gcInputValue)}"
              oninput="App.setGcRoleSearch(this.value)"
              onfocus="App.openGcRoleList()"
              onkeydown="App.gcRoleKeydown(event)"
              onblur="setTimeout(function(){App.closeGcRoleList();},160)">
            <div id="gc-role-list" class="gc-role-list" hidden></div>
          </div>
          <button class="btn small" onclick="App.gcFetchRole()">读取角色金条</button>
          <button class="btn small" onclick="App.gcFetchServer()">读取服务器金条</button>
        </div>
        <div class="inline-row">
          <label>金条数量</label>
          <input type="number" id="gc-gold" min="0" value="0" oninput="App.gcCalc()">
          <label>≈ 价值</label>
          <b id="gc-result">0</b>
          <span class="page-sub" id="gc-status"></span>
        </div>
      </div>
    </div>`;
  renderGcRoleList();
}

/* ---------------- 会员服角色 ---------------- */
function renderVip(data) {
  const rows = data.rows || [];
  const statusChips = ["", ...(data.statuses || VIP_MODES)].map((s) =>
    `<button class="chip ${state.vipStatus === s ? "active" : ""}" onclick="App.setVipStatus('${esc(s)}')">${esc(s || "全部状态")}</button>`
  ).join("");
  const countersHtml = (r) => {
    const counters = r.counters || {};
    return `<tr class="vip-detail-row"><td colspan="10"><div class="vip-counters">
      <span class="card-title" style="margin:0 0 6px 0">副本情况 <span class="page-sub" style="font-weight:400">（直接编辑，失焦自动保存）</span></span>
      <div class="inline-row">
        <label>日常副本 <input type="number" min="0" value="${counters.daily || 0}" onchange="App.updateVipCounter(${r.id},'daily',this.value)"></label>
        <label>周本 <input type="number" min="0" value="${counters.raid || 0}" onchange="App.updateVipCounter(${r.id},'raid',this.value)"></label>
        <label>联盟副本 <input type="number" min="0" value="${counters.alliance || 0}" onchange="App.updateVipCounter(${r.id},'alliance',this.value)"></label>
        <label>铁手副本 <input type="number" min="0" value="${counters.iron || 0}" onchange="App.updateVipCounter(${r.id},'iron',this.value)"></label>
      </div>
    </div></td></tr>`;
  };

  const rowHtml = (r, isChild) => {
    const expanded = state.expanded.has(r.id);
    const modeVal = vipModeValue(r.mode);
    // 会员服角色的模式切换不受分组影响：分组成员同样可单独切换模式
    const modeControl = r.is_group
      ? `<span class="badge gray">分组 · ${esc(r.mode)}</span>`
      : `<select class="select-mini" onchange="App.changeVipMode(${r.id}, this.value)">${
          VIP_MODES.map((m) => `<option value="${esc(m)}" ${m === modeVal ? "selected" : ""}>${esc(m)}</option>`).join("")
        }</select>`;
    const renewBtn = (!r.is_group && modeVal === "已购")
      ? `<button class="btn small" onclick="App.renewVip(${r.id}, ${r.vip_package ?? 0})">续费</button>`
      : "";
    const manageBtn = r.is_group
      ? `<button class="btn small" onclick="App.manageGroupMembers(${r.id}, ${jsArg(r.name)})">管理成员</button>`
      : "";
    const removeBtn = r.is_group
      ? `<button class="btn small danger" onclick="App.confirmDissolveGroup(${r.id}, ${jsArg(r.name)})">解散</button>`
      : `<button class="btn small danger" onclick="App.confirmDelete(${r.id}, ${jsArg(r.name)})">删除</button>`;
    // 分组双击展开成员；角色双击展开自身副本情况（与原功能一致）。
    const detail = (!r.is_group && expanded) ? countersHtml(r) : "";
    const title = r.is_group ? "双击展开 / 收起组内角色" : "双击展开 / 收起副本情况";
    const memberBadge = r.is_group && expanded
      ? ` <span class="badge gray">${(r.members || []).length} 人</span>`
      : "";
    return `<tr class="${expanded ? "expanded" : ""}" ondblclick="App.toggleCard(${r.id})" title="${title}">
      <td>${isChild ? '<span class="tree-mark">└</span> ' : ""}<b>${r.is_group ? "📁 " : ""}${esc(r.name)}</b>${memberBadge}</td>
      <td class="num">${esc(r.manor)}</td>
      ${accountCellHtml(r.account, !!r.is_group)}
      <td class="channel-cell" title="${esc(r.channel || "")}">${esc(r.channel || "")}</td>
      <td>${modeControl}</td>
      <td>${esc(r.remaining)}</td>
      <td class="num">${fmt(r.gold)}</td>
      <td class="num">${fmt(r.weekly)}</td>
      <td>${esc(r.remark)}</td>
      <td>
        <div class="row-actions">
          ${renewBtn}
          ${manageBtn}
          <button class="btn small" onclick="App.openRoleMore(${r.id}, ${jsArg(r.name)}, ${!!r.is_group})">更多</button>
          <button class="btn small" onclick="App.promptEditRemark(${r.id}, ${jsArg(r.remark)})">备注</button>
          <button class="btn small" onclick="App.promptRename(${r.id}, ${jsArg(r.name)})">改名</button>
          ${removeBtn}
        </div>
      </td>
    </tr>${detail}`;
  };

  const body = rows.map((r) => {
    if (!r.is_group) return rowHtml(r, false);
    const expanded = state.expanded.has(r.id);
    const children = expanded
      ? (r.members || []).map((m) => rowHtml(m, true)).join("")
      : "";
    return rowHtml(r, false) + children;
  }).join("");

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">会员服角色</h2>
      <span class="page-sub">共 ${rows.length} 项 · 双击分组展开角色，双击角色展开副本次数</span>
      <div class="spacer"></div>
      <button class="btn primary" onclick="App.promptCreateGroup(true)">新建分组</button>
      <button class="btn" onclick="App.openAccountBatch('vip')">一键备注账号</button>
      <button class="btn" onclick="App.openPasswordBatch('vip')">一键备注密码</button>
      <button class="btn" onclick="App.openChannelBatch('vip')">一键备注渠道</button>
      <button class="btn" onclick="App.legacy('export_vip')">导出会员服</button>
      <button class="btn" onclick="App.openTech()">科技</button>
    </div>
    <div class="vip-total-line">
      <span>当前会员服金条</span>
      <b>${fmt(data.vip_total_gold || 0)}</b>
      <span class="page-sub">全部已购角色合计</span>
    </div>
    <div class="chips" style="margin-bottom:10px">${statusChips}</div>
    <div class="table-wrap">
      <table class="data">
        <thead><tr><th>名称</th><th class="num">庄园</th><th>账号</th><th>渠道</th><th>模式</th><th>剩余</th><th class="num">金条</th><th class="num">周积分</th><th>备注</th><th>操作</th></tr></thead>
        <tbody>${body || '<tr><td colspan="10" class="center page-sub">暂无会员服角色</td></tr>'}</tbody>
      </table>
    </div>`;
  applyAccountMasks(content());
}

/* ---------------- 服务器组合 / 共创服标记 ---------------- */
function coopValue(name, fallback) {
  if (state.coopDraft && Object.prototype.hasOwnProperty.call(state.coopDraft, name)) {
    return !!state.coopDraft[name];
  }
  return !!fallback;
}

function coopRowHtml(server) {
  const checked = coopValue(server.name, server.coop);
  return `<label class="coop-row">
    <input type="checkbox" data-coop-server="${esc(server.name)}" ${checked ? "checked" : ""}
      onchange="App.toggleCoopDraft(this)">
    <span class="m-name">${esc(server.name)}</span>
    <span class="badge ${checked ? "blue" : "gray"}">${checked ? "共创服" : "经典服"}</span>
  </label>`;
}

function buildCoopList(data) {
  const keyword = (state.coopSearch || "").toLowerCase();
  const rows = (data.coopServers || [])
    .filter((s) => !keyword || fuzzyMatch(s.name, keyword))
    .map(coopRowHtml)
    .join("");
  return rows || '<div class="page-sub">暂无匹配的服务器</div>';
}

function refreshCoopList() {
  const list = $("#coop-list");
  if (list) list.innerHTML = buildCoopList(state.lastData || {});
}

/* 合区批次：展示查区导入的全部数据，可一键生成服务器组合 */
function mergeBatchCardHtml(b) {
  const applied = !!b.group;
  const types = b.types && b.types.length ? b.types : [b.type || "经典"];
  const typeLabels = types.join(" / ");
  const badgeCls = types.includes("共创") ? "blue" : "green";
  return `<div class="card group-card" data-batch-id="${esc(b.batch_id)}">
      <div class="group-head">
        <span class="name">🧩 ${esc(b.date || "未合区")} 合区批次</span>
        <span class="badge ${badgeCls}">${esc(typeLabels)}</span>
        <span class="badge gray">${b.servers.length} 个服务器</span>
        ${applied ? `<span class="badge green">已应用：${esc(b.group)}</span>` : ""}
        <div class="spacer"></div>
        ${applied
          ? `<button class="btn small" onclick="App.switchPage('server_group')">查看组合</button>`
          : `<button class="btn small primary" onclick="App.applyMergeBatch(${jsArg(b.batch_id)})">应用</button>`}
      </div>
      <div class="group-members">${b.servers.map((srv) =>
        `<span class="member-chip" title="${esc(srv)}">${esc(srv)}</span>`).join("")}</div>
    </div>`;
}

function mergeBatchTypes(b) {
  return b.types && b.types.length ? b.types : [b.type || "经典"];
}

function mergeBatchMatches(b) {
  const type = state.mergeType || "";
  const keyword = state.mergeSearch || "";
  if (type && !mergeBatchTypes(b).includes(type)) return false;
  if (keyword) {
    const hit = fuzzyMatch(b.date, keyword) || fuzzyMatch(b.group, keyword)
      || (b.servers || []).some((s) => fuzzyMatch(s, keyword));
    if (!hit) return false;
  }
  return true;
}

function mergeUnmergedMatches(item) {
  const type = state.mergeType || "";
  const keyword = state.mergeSearch || "";
  if (type && item.type !== type) return false;
  if (keyword && !fuzzyMatch(item.name, keyword)) return false;
  return true;
}

function buildMergeBatchList() {
  const data = state.lastData || {};
  const batches = (data.batches || []).filter(mergeBatchMatches);
  if (!batches.length) {
    return data.imported
      ? '<div class="page-sub" style="padding:8px 2px">没有匹配的合区批次</div>'
      : "";
  }
  return batches.map(mergeBatchCardHtml).join("");
}

function buildMergeUnmerged() {
  const data = state.lastData || {};
  const items = (data.unmerged || []).filter(mergeUnmergedMatches);
  if (!items.length) {
    return '<span class="page-sub">没有匹配的未合区服务器</span>';
  }
  return items.map((it) => `<span class="member-chip">${esc(it.name)}</span>`).join("");
}

function buildMergeTypeChips() {
  const data = state.lastData || {};
  const batches = data.batches || [];
  const count = (t) => batches.filter((b) => mergeBatchTypes(b).includes(t)).length;
  const cur = state.mergeType || "";
  const defs = [
    ["", "全部", batches.length],
    ["经典", "经典服", count("经典")],
    ["共创", "共创服", count("共创")],
    ["会员", "会员服", count("会员")],
  ];
  return defs.map(([key, label, n]) =>
    `<button class="chip ${cur === key ? "active" : ""}" onclick="App.setMergeType('${key}')">${label} ${n}</button>`
  ).join("");
}

function refreshMergeBatchView() {
  const filterRow = $("#merge-filter-row");
  if (filterRow) {
    const data = state.lastData || {};
    const historyChip = `<button class="chip ${state.mergeHistory ? "active" : ""}" onclick="App.toggleMergeHistory()">${
      state.mergeHistory ? "只看最新合区" : `显示历史批次 ${data.historyCount || 0}`}</button>`;
    filterRow.innerHTML = '<span class="query-label">类型筛选</span>'
      + buildMergeTypeChips()
      + historyChip
      + '<span class="page-sub">硬核服导入时已忽略</span>';
  }
  const listEl = $("#merge-batch-list");
  if (listEl) listEl.innerHTML = buildMergeBatchList();
  const unmergedEl = $("#merge-unmerged-list");
  if (unmergedEl) unmergedEl.innerHTML = buildMergeUnmerged();
  const unmergedCount = $("#merge-unmerged-count");
  if (unmergedCount) {
    const n = ((state.lastData && state.lastData.unmerged) || []).filter(mergeUnmergedMatches).length;
    unmergedCount.textContent = `共 ${n} 个`;
  }
  const info = $("#merge-match-info");
  if (info) {
    const keyword = state.mergeSearch || "";
    if (!keyword) {
      info.textContent = "";
    } else {
      const n = ((state.lastData && state.lastData.batches) || []).filter(mergeBatchMatches).length;
      info.textContent = n ? `匹配 ${n} 个批次，回车跳转首个` : "没有匹配的批次";
    }
  }
}

function renderMergeBatch(data) {
  const batches = data.batches || [];
  const appliedCount = batches.filter((b) => b.group).length;

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">合区批次</h2>
      <span class="page-sub">导入服务器 ${data.serverCount || 0} 个 · 批次 ${batches.length} 个${
        data.historyCount ? ` · 已折叠 ${data.historyCount} 个历史记录` : ""} · 已应用 ${appliedCount} 个${
        data.importedAt ? ` · 导入时间 ${esc(data.importedAt)}` : ""}</span>
      <div class="spacer"></div>
      <button class="btn" onclick="App.openUrl('https://mrcq.wangzi2.top/')">合区查询</button>
      <input type="file" id="catalog-file" accept=".json,application/json" style="display:none"
        onchange="App.importServerCatalog(this)">
      <button class="btn primary" onclick="document.getElementById('catalog-file').click()">查区数据导入</button>
    </div>
    <div class="query-row merge-search-row">
      <input id="merge-search" type="search" placeholder="搜索批次日期 / 服务器 / 组合（支持模糊）"
        value="${esc(state.mergeSearch || "")}"
        oninput="App.setMergeSearch(this.value)"
        onkeydown="if(event.key==='Enter'){event.preventDefault();App.jumpMergeBatch();}">
      <button class="btn small" onclick="App.jumpMergeBatch()">跳转</button>
      <span class="page-sub" id="merge-match-info"></span>
    </div>
    <div class="query-row" id="merge-filter-row"></div>
    ${data.imported ? "" : '<div class="empty">尚未导入查区数据，点击右上角「查区数据导入」。</div>'}
    <div class="merge-batch-list" id="merge-batch-list"></div>
    <div class="card settings-card" style="margin-top:12px">
      <div class="card-title">未合区服务器
        <span class="page-sub" id="merge-unmerged-count" style="font-weight:400"></span></div>
      <div class="group-members" id="merge-unmerged-list"></div>
    </div>`;
  refreshMergeBatchView();
}

function renderServerGroup(data) {
  const groups = data.groups || [];
  const unassigned = data.unassigned || [];
  const stats = data.stats || {};

  const groupCards = groups.map((g) => {
    const isCoop = g.type === "coop";
    const chips = g.servers.length
      ? g.servers.map((srv) => `<span class="member-chip" title="${esc(srv)}">${esc(srv)}<i
          onclick="App.removeGroupServer(${jsArg(srv)})" title="移出组合">×</i></span>`).join("")
      : '<span class="page-sub">暂无服务器</span>';
    return `<div class="card group-card">
      <div class="group-head">
        <span class="name">📁 ${esc(g.name)}</span>
        <span class="badge ${isCoop ? "blue" : "green"}">${isCoop ? "共创服组合" : "经典服组合"}</span>
        <span class="badge gray">${g.servers.length} 个服务器</span>
        <div class="spacer"></div>
        <button class="btn small" onclick="App.promptAddGroupServers(${jsArg(g.name)}, ${jsArg(g.type)})">添加服务器</button>
        <button class="btn small" onclick="App.promptMergeGroup(${jsArg(g.name)})">合并到此组合</button>
        <button class="btn small" onclick="App.promptRenameServerGroup(${jsArg(g.name)})">改名</button>
        <button class="btn small danger" onclick="App.confirmDeleteServerGroup(${jsArg(g.name)})">删除</button>
      </div>
      <div class="group-members">${chips}</div>
    </div>`;
  }).join("");

  const unassignedChips = unassigned.length
    ? unassigned.map((srv) => `<span class="member-chip">${esc(srv)}</span>`).join("")
    : '<span class="page-sub">全部服务器都已分配到组合</span>';

  content().innerHTML = `
    <div class="page-head">
      <h2 class="page-title">服务器设置</h2>
      <span class="page-sub">${stats.groups ?? groups.length} 个组合 · 已分配 ${stats.assigned ?? 0} 个服务器</span>
    </div>

    <div class="query-row">
      <span class="query-label">合区查询</span>
      <button class="btn small" onclick="App.openUrl('http://www.mengyugame.top/tools/server_merge_lookup.html')">线路二：梦羽AI</button>
      <button class="btn small" onclick="App.openUrl('https://mrcq.wangzi2.top/')">明日之后查区网</button>
    </div>

    <div class="server-settings-grid">
      <div class="server-settings-col">
        <div class="card settings-card">
          <div class="card-title">共创服标记</div>
          <div class="inline-row" style="margin-bottom:10px">
            <input id="coop-search" type="search" placeholder="搜索服务器"
              value="${esc(state.coopSearch || "")}" style="max-width:220px">
            <button class="btn small" onclick="App.setAllCoop(true)">全选</button>
            <button class="btn small" onclick="App.setAllCoop(false)">全不选</button>
            <span class="hint" style="color:var(--text-soft)">勾选后点「保存标记」生效</span>
            <div class="spacer"></div>
            <button class="btn primary" onclick="App.saveCoopMarkers()">保存标记</button>
          </div>
          <div class="coop-list" id="coop-list">${buildCoopList(data)}</div>
        </div>
      </div>

      <div class="server-settings-col">
        <div class="card settings-card">
          <div class="card-title" style="display:flex;align-items:center;gap:8px">
            <span>合区管理 <span class="page-sub" style="font-weight:400">共 ${groups.length} 个组合</span></span>
            <div class="spacer"></div>
            <button class="btn primary small" onclick="App.promptCreateServerGroup()">新建组合</button>
          </div>
          ${groupCards || '<div class="empty">还没有组合，点击「新建组合」创建。</div>'}
        </div>




        <div class="card settings-card" style="margin-top:12px">
          <div class="card-title">未分配服务器
            <span class="page-sub" style="font-weight:400">共 ${unassigned.length} 个</span></div>
          <div class="group-members">${unassignedChips}</div>
        </div>
      </div>
    </div>`;

  const searchInput = $("#coop-search");
  if (searchInput) {
    searchInput.addEventListener("input", () => {
      state.coopSearch = searchInput.value.trim();
      refreshCoopList();
    });
  }
}

/* ---------------- 设置 ---------------- */
function renderSettings(data) {
  const s = data.settings || {};
  const isOn = (v) => (v ? "checked" : "");
  const hotkeys = data.hotkeys || {};
  const labels = data.hotkeyLabels || [];
  const hotkeyRows = labels.map(([action, label]) => `
    <div class="form-row hotkey-row">
      <label>${esc(label)}</label>
      <input type="text" class="hotkey-input" data-hk="${action}" id="hk-${action}" value="${esc(hotkeys[action] || "")}" placeholder="未设置">
      <button class="btn small" data-hk-capture="${action}">捕获</button>
    </div>`).join("");

  content().innerHTML = `
    <div class="page-head"><h2 class="page-title">设置</h2></div>
    <div class="settings-grid">
    <div class="settings-col">
    <div class="card settings-card">
      <div class="form-row">
        <label>开机自启动</label>
        <label class="switch"><input type="checkbox" id="set-autostart" ${isOn(data.autostart)}><span></span></label>
        <span class="hint">开机后自动启动程序</span>
      </div>
      <div class="form-row">
        <label>隐藏控制台</label>
        <label class="switch"><input type="checkbox" id="set-hide-console" ${isOn(s.hide_console)}><span></span></label>
        <span class="hint">保存后立即生效</span>
      </div>
      <div class="form-row">
        <label>关闭窗口时询问</label>
        <label class="switch"><input type="checkbox" id="set-confirm-close" ${isOn(s.confirm_on_close)}><span></span></label>
        <span class="hint">询问最小化到托盘或退出</span>
      </div>
      <div class="form-row">
        <label>不询问时默认行为</label>
        <select id="set-close-action">
          <option value="minimize" ${s.default_close_action !== "exit" ? "selected" : ""}>最小化到系统托盘</option>
          <option value="exit" ${s.default_close_action === "exit" ? "selected" : ""}>直接退出程序</option>
        </select>
      </div>
      <div class="form-row">
        <label>自动检查更新</label>
        <label class="switch"><input type="checkbox" id="set-auto-update" ${isOn(s.auto_check_update)}><span></span></label>
      </div>
      <div class="form-row">
        <label>自启动提示</label>
        <label class="switch"><input type="checkbox" id="set-autostart-prompt" ${isOn(s.autostart_show_prompt)}><span></span></label>
      </div>
      <div class="form-actions">
        <button class="btn primary" id="save-settings">保存设置</button>
        <button class="btn" onclick="App.loadPage()">还原</button>
      </div>
    </div>

    <div class="settings-mini-group">
    <div class="card settings-card">
      <div class="card-title">外观主题</div>
      <div class="form-row">
        <label>主题</label>
        <div class="chips" style="margin:0">
          <button class="chip ${getThemePref() === "dark" ? "active" : ""}" onclick="App.setTheme('dark')">暗色</button>
          <button class="chip ${getThemePref() === "light" ? "active" : ""}" onclick="App.setTheme('light')">亮色</button>
          <button class="chip ${getThemePref() === "auto" ? "active" : ""}" onclick="App.setTheme('auto')">跟随系统</button>
          <button class="chip ${getThemePref() === "custom" ? "active" : ""}" onclick="App.setTheme('custom')">自定义</button>
          ${getThemePref() === "custom" ? `<button class="chip" onclick="App.changeBackground(false)">更换</button>` : ""}
        </div>
      </div>
      ${getThemePref() === "custom" && state.bg ? `
      <div class="form-row">
        <label>卡片不透明度</label>
        <input type="range" class="range" min="10" max="90" step="5" value="${Math.round(getBgOpacity() * 100)}" oninput="App.setBgOpacity(this.value); document.getElementById('bg-opacity-label').textContent = this.value + '%'">
        <span class="hint" id="bg-opacity-label">${Math.round(getBgOpacity() * 100)}%</span>
      </div>` : ""}
    </div>

    <div class="card settings-card">
      <div class="card-title">服务器管理</div>
      <div class="form-actions" style="margin-top:0">
        <button class="btn" onclick="App.switchPage('server_group')">合区（组合管理） / 共创服标记</button>
      </div>
    </div>
    </div>
    </div>

    <div class="settings-col">
    <div class="card settings-card">
      <div class="card-title">快捷键设置</div>
      ${hotkeyRows}
      <div class="form-actions">
        <button class="btn primary" id="save-hotkeys">保存快捷键</button>
        <button class="btn" id="clear-hotkeys">清空全部</button>
      </div>
    </div>

    <div class="card settings-card">
      <div class="card-title">数据迁移</div>
      <div class="form-actions" style="margin-top:0">
        <button class="btn" onclick="App.migrateImport()">导入</button>
        <button class="btn" onclick="App.migrateExport()">导出</button>
      </div>
      <div class="hint" style="margin-top:8px">支持 JSON / CSV，导出默认为 JSON</div>
    </div>

    <div class="card settings-card">
      <div class="card-title">启动页</div>
      <div class="form-row">
        <label>启动后默认打开</label>
        <select id="set-startup-page">${startupPageOptions(s.startup_page)}</select>
      </div>
      <div class="hint" style="margin-top:8px">未设置时默认打开「已回归角色」；选择后每次启动自动进入该页面</div>
      <div class="form-actions">
        <button class="btn primary" id="save-startup-page">保存启动页</button>
      </div>
    </div>
    </div>
    </div>`;

  $("#set-autostart").addEventListener("change", async (e) => {
    const res = await App.setAutostart(e.target.checked);
    if (!res.ok) {
      toast("设置失败: " + (res.error || ""), true);
      e.target.checked = !e.target.checked;
    } else {
      toast("开机自启动已" + (e.target.checked ? "启用" : "关闭"));
    }
  });

  $("#save-settings").addEventListener("click", async () => {
    const settings = {
      hide_console: $("#set-hide-console").checked,
      auto_check_update: $("#set-auto-update").checked,
      autostart_show_prompt: $("#set-autostart-prompt").checked,
      autostart: $("#set-autostart").checked,
      confirm_on_close: $("#set-confirm-close").checked,
      default_close_action: $("#set-close-action").value,
    };
    const res = await App.saveSettings(settings);
    if (res.ok) toast("设置已保存");
    else toast("保存失败: " + (res.error || ""), true);
  });

  document.querySelectorAll("[data-hk-capture]").forEach((btn) => {
    btn.addEventListener("click", () => App.captureHotkey(btn.dataset.hkCapture));
  });

  $("#save-hotkeys").addEventListener("click", async () => {
    const hotkeys = {};
    document.querySelectorAll("[data-hk]").forEach((el) => {
      hotkeys[el.dataset.hk] = el.value.trim();
    });
    const res = await apiCall("save_hotkeys", hotkeys);
    if (!res.ok) return toast("保存失败: " + (res.error || ""), true);
    if (res.warning) return toast(res.warning, true);
    toast("快捷键已保存");
  });

  $("#clear-hotkeys").addEventListener("click", async () => {
    const res = await apiCall("clear_hotkeys");
    if (!res.ok) return toast("清空失败: " + (res.error || ""), true);
    toast("已清空全部快捷键");
    loadPage();
  });

  $("#save-startup-page").addEventListener("click", async () => {
    const val = $("#set-startup-page").value;
    const res = await App.saveSettings({ startup_page: val });
    if (res && res.ok) toast("启动页已保存，下次启动生效");
    else toast("保存失败: " + ((res && res.error) || ""), true);
  });
}

/* ---------------- 操作 ---------------- */
// 在角色管理当前数据中按 id 查找角色（含组合成员）
function findRoleRow(id) {
  const rows = (state.lastData || {}).rows || [];
  const target = Number(id);
  const direct = rows.find((r) => Number(r.id) === target);
  if (direct) return direct;
  for (const r of rows) {
    if (Array.isArray(r.members)) {
      const member = r.members.find((m) => Number(m.id) === target);
      if (member) return member;
    }
  }
  return null;
}

// 一键备注账号 / 密码弹窗状态
let accountBatchState = { roles: [], selected: new Set(), keyword: "", mode: "account", typeFilter: "all" };

function renderAccountBatchList(jump) {
  const list = $("#acct-list");
  if (!list) return;
  const keyword = accountBatchState.keyword;
  const typeFilter = accountBatchState.typeFilter || "all";
  const isPassword = accountBatchState.mode === "password";
  const isChannel = accountBatchState.mode === "channel";
  const items = accountBatchState.roles.filter((r) => {
    if (typeFilter === "role" && r.is_group) return false;
    if (typeFilter === "group" && !r.is_group) return false;
    return !keyword || [r.name, r.server, r.account, r.password, r.channel].some((v) => fuzzyMatch(v, keyword));
  });
  const hitId = keyword && items.length ? items[0].id : 0;
  list.innerHTML = items.length
    ? items.map((r) => `<label class="acct-row${r.id === hitId ? " hit" : ""}" data-acct-row="${r.id}">
        <input type="checkbox" data-acct-id="${r.id}" ${accountBatchState.selected.has(r.id) ? "checked" : ""}>
        <span class="a-name">${r.is_group ? "📁 " : ""}${esc(r.name)}</span>
        <span class="a-server">${esc(r.is_group ? "分组" : (r.server || "-"))}</span>
        <span class="a-account">${isPassword
          ? (r.password ? "********" : "未备注")
          : isChannel
            ? (r.channel ? esc(r.channel) : "未备注")
            : (r.account ? esc(r.account) : "未备注")}</span>
      </label>`).join("")
    : '<div class="acct-empty">没有匹配的内容</div>';
  list.querySelectorAll("input[data-acct-id]").forEach((cb) => {
    cb.addEventListener("change", () => {
      const id = Number(cb.dataset.acctId);
      if (cb.checked) accountBatchState.selected.add(id);
      else accountBatchState.selected.delete(id);
      updateAccountBatchInfo();
    });
  });
  updateAccountBatchInfo();
  if (jump && hitId) {
    const hit = list.querySelector(".acct-row.hit");
    if (hit) {
      hit.scrollIntoView({ block: "center" });
      hit.classList.add("flash");
      setTimeout(() => hit.classList.remove("flash"), 900);
    }
  }
}

function updateAccountBatchInfo() {
  const info = $("#acct-info");
  if (info) info.textContent = `已选 ${accountBatchState.selected.size} 项`;
}

const App = {
  setSort(value) {
    state.sort = value;
    loadPage();
  },

  switchPage: switchPage,
  loadPage: loadPage,
  legacy: callLegacy,

  async openUrl(url) {
    const res = await apiCall("open_external", url);
    if (!res.ok) toast("打开链接失败: " + (res.error || ""), true);
  },

  /* 版本更换：两个下载线路 */
  openVersionDialog() {
    const links = [
      { label: "线路1：百度网盘", url: "https://pan.baidu.com/s/1pVar6YhL19tpFYVBjpi7TQ?pwd=4rvw" },
      { label: "线路2：夸克网盘", url: "https://pan.quark.cn/s/5060444b77d2" },
    ];
    const html = `<div class="version-links">${links
      .map(
        (l, i) => `<div class="version-line">
          <div class="version-name">${esc(l.label)}</div>
          <div class="version-url">${esc(l.url)}</div>
          <div class="version-btns">
            <button class="btn small" data-copy="${i}">复制链接</button>
            <button class="btn small primary" data-open="${i}">打开</button>
          </div>
        </div>`
      )
      .join("")}</div>`;
    showModal("版本更换", html, [{ label: "关闭", cls: "btn", onClick: closeModal }]);
    const modalBody = $("#modal-body");
    modalBody.querySelectorAll("[data-open]").forEach((b) => {
      b.addEventListener("click", () => App.openUrl(links[Number(b.dataset.open)].url));
    });
    modalBody.querySelectorAll("[data-copy]").forEach((b) => {
      b.addEventListener("click", () => {
        const url = links[Number(b.dataset.copy)].url;
        if (navigator.clipboard && navigator.clipboard.writeText) {
          navigator.clipboard.writeText(url).then(() => toast("链接已复制")).catch(() => toast("复制失败", true));
        } else {
          toast("当前环境不支持自动复制", true);
        }
      });
    });
  },

  /* 游戏下载站：用统一弹窗替代旧版 Tk 窗口 */
  openGameDownload() {
    const links = [
      { label: "主域名", url: "http://20070622.xyz" },
      { label: "备用域名", url: "http://20070622.de5.net" },
    ];
    const html = `<div class="version-links">${links
      .map(
        (l, i) => `<div class="version-line">
          <div class="version-name">${esc(l.label)}</div>
          <div class="version-url">${esc(l.url)}</div>
          <div class="version-btns">
            <button class="btn small primary" data-open="${i}">打开</button>
          </div>
        </div>`
      )
      .join("")}</div>`;
    showModal("游戏下载站", html, [{ label: "关闭", cls: "btn", onClick: closeModal }]);
    $("#modal-body").querySelectorAll("[data-open]").forEach((b) => {
      b.addEventListener("click", () => App.openUrl(links[Number(b.dataset.open)].url));
    });
  },

  /* 使用教程：内嵌 HTML 教程页 */
  openTutorial() {
    const page = window.__TUTORIAL_PAGE__ || "tutorial.html";
    showModal(
      "使用教程",
      `<iframe class="tutorial-frame" src="${esc(page)}" title="使用教程"></iframe>`,
      [{ label: "关闭", cls: "btn", onClick: closeModal }]
    );
  },

  /* 回归模式说明：三种回归模式的周期与切换规则 */
  openRegressionModeGuide() {
    showModal(
      "回归模式说明",
      `<div class="reg-tut-doc">
        <h3>三种回归模式</h3>
        <p>回归模式用于记录角色当前处于离线期还是登录期，并在「已回归角色」和「回归日历」中显示剩余时间及未来状态。</p>
        <h4>一、（7天）卡回归模式</h4>
        <ul>
          <li>离线状态持续 <b>15 天</b>，结束后进入登录状态。</li>
          <li>登录状态持续 <b>7 天</b>，结束后重新进入15天离线期。</li>
          <li>完整周期为22天，适合需要完整7天登录时间的角色。</li>
        </ul>
        <h4>二、（6天）卡回归模式</h4>
        <ul>
          <li>离线状态持续 <b>15 天</b>，结束后进入登录状态。</li>
          <li>登录状态持续 <b>6 天</b>，结束后重新进入15天离线期。</li>
          <li>完整周期为21天，与七天模式的区别仅是登录期少1天。</li>
        </ul>
        <h4>三、规律回归</h4>
        <ul>
          <li>每次先进入 <b>15 天离线期</b>。</li>
          <li>离线期在<b>周日至周三</b>结束时，不会立即登录，而是继续离线并顺延至<b>周四 03:00</b>。</li>
          <li>离线期在<b>周四、周五或周六</b>结束时，进入登录状态。</li>
          <li>无论从周四至周六的哪个时刻开始登录，都统一在<b>下周三 00:00</b>结束登录，再进入下一轮15天离线期。</li>
        </ul>
        <h4>四、状态操作</h4>
        <ul>
          <li>选择回归模式后，默认进入离线状态；可在「变更状态」中改为登录状态。</li>
          <li>「已经进入该状态天数」用于补录当前进度：离线最多15天；7天模式的登录最多7天；6天模式和规律回归的登录最多6天。</li>
          <li>分组切换模式或状态时，组内成员会同步更新。</li>
        </ul>
        <h4>五、回归日历</h4>
        <p>日历会根据三种模式的规则预测未来状态。点击日期后，右侧上方显示预计离线角色及预计登录日期，下方显示预计登录角色及预计转离线日期。</p>
      </div>`,
      [{ label: "关闭", cls: "btn", onClick: closeModal }]
    );
  },

  /* 卡回归教学：视频教学入口 + 文字版攻略 */
  openRegressionTutorial() {
    showModal(
      "卡回归教学",
      `<div class="reg-tut">
        <button class="reg-tut-video" onclick="App.openUrl('https://v.douyin.com/JnmzB22WQpw/')">
          <span class="rt-play">▶</span>
          <span class="rt-text"><b>视频教学</b><small>点击打开抖音观看</small></span>
        </button>
        <div class="reg-tut-doc">
          <h3>明日之后卡回归 小号赚金攻略</h3>
          <h4>一、核心思路：回归队</h4>
          <p>新版本援助整备周积分大幅削减，但借助回归队的双倍奖励buff，一个周本可获得70分，7个最低等级的讨伐日常本可获得280分，累计500分，且回归前7天可获得联盟会员体验资格，月卡无需花费1元。</p>
          <h4>二、打本周期规划</h4>
          <p class="rt-sub">1. 上线阶段（回归buff生效期）</p>
          <ul>
            <li><b>上线时间：</b>每周周四登录，此时回归的双倍奖励buff生效，持续7天。</li>
            <li><b>打本安排：</b>周四周五周六以及第二周的周日周一周二六天打三个周本（周本需在周日24点前打完），可获得220分。</li>
            <li>三天援助整备可获得90分，新版本铁手最高奖励固定为40分，选择最低级的铁手小号，进入后开一枪即可切号，大号10秒内可解决铁手，也可发世界援助让其他玩家帮忙。</li>
            <li>此时累计477分，可通过世界采集（挂机钓鱼或使用无人机）、舞会挂机等方式凑分，470分即可解锁80%的金条奖励；也可选择打两个普通联盟的金条boss，凑到517分后用舞会凑到525分，拿大部分奖励。</li>
          </ul>
          <p class="rt-sub">2. 下线阶段（封存期）</p>
          <ul>
            <li><b>下线时间：</b>第二周周四不能登录，进入小号卡回归的封存期。</li>
            <li><b>封存时长：</b>封存15天，等待下一周周四重启回归buff。</li>
          </ul>
          <h4>三、总结</h4>
          <ol>
            <li><b>小号周期：</b>一个小号的周期为21天，其中6天为劳动期（每周周四至下周二），15天为封存期。</li>
            <li><b>多开建议：</b>想要无缝衔接赚金条，需将小号分为三组轮流打本，且副本奖励为双倍，收益较高。</li>
          </ol>
          <p class="rt-author">——<a href="#" onclick="App.openUrl('https://v.douyin.com/ZhXT1aAm_QY/');return false;">云烟落晚丶</a></p>
        </div>
      </div>`,
      [{ label: "关闭", cls: "btn", onClick: closeModal }]
    );
  },

  /* ===== 导入在线角色（HTML 版，替代旧版 ImportWindowsDialog） ===== */
  openImportWindows() {
    importWinState = { windows: [], selected: {}, overwrite: false, addToGroup: false, asSprout: false, loading: true };
    importShowMain();
    this.importRefresh();
  },

  async importRefresh() {
    importWinState.loading = true;
    renderImportWindows();
    const res = await apiCall("import_enum_windows");
    if (!res.ok) {
      importWinState.loading = false;
      const w = $("#import-wrap");
      if (w) w.innerHTML = `<div class="import-empty">${esc(res.error || "枚举窗口失败")}</div>`;
      toast(res.error || "枚举窗口失败", true);
      return;
    }
    importWinState.windows = res.windows || [];
    importWinState.selected = {};
    importWinState.windows.forEach((w) => (importWinState.selected[w.hwnd] = false));
    importWinState.loading = false;
    renderImportWindows();
  },

  importDo() {
    const hwnds = importSelectedHwnds();
    if (!hwnds.length) return toast("请至少选择一个窗口", true);
    const titles = {};
    importWinState.windows.forEach((w) => (titles[String(w.hwnd)] = w.title));
    const params = {
      hwnds, titles,
      overwrite: importWinState.overwrite,
      add_to_group: importWinState.addToGroup,
      as_sprout: importWinState.asSprout,
    };
    if (importWinState.overwrite) {
      const w = importWinState.windows.find((x) => x.hwnd === hwnds[0]);
      apiCall("import_parse_title", w.title)
        .then((p) => {
          if (!p.ok || !p.role) return toast("窗口标题无法解析", true);
          return apiCall("import_list_override_roles", p.server, p.role).then((lr) => {
            if (!lr.ok) return toast(lr.error || "获取目标角色失败", true);
            if (!lr.roles.length) return toast(`服务器「${p.server}」下没有可覆盖的角色`, true);
            this.importPickOverride(lr.roles, p.role, p.server, params);
          });
        })
        .catch((e) => toast("操作失败: " + e.message, true));
      return;
    }
    if (importWinState.addToGroup) {
      apiCall("import_list_groups")
        .then((gr) => {
          if (!gr.ok) return toast(gr.error || "获取分组失败", true);
          this.importPickGroup(gr.groups || [], params);
        })
        .catch((e) => toast("操作失败: " + e.message, true));
      return;
    }
    this.importExecute(params);
  },

  importPickOverride(roles, roleName, server, params) {
    const items = roles
      .map((r) => `<label class="import-item"><input type="radio" name="imp-target" value="${r.id}"><span>${esc(r.display)}</span></label>`)
      .join("");
    showModal(
      `选择要覆盖的角色（${esc(roleName)} @ ${esc(server)}）`,
      `<input class="input" id="imp-target-search" placeholder="搜索角色…" style="margin-bottom:8px;width:100%"><div class="import-list" id="imp-target-list">${items}</div>`,
      [
        { label: "返回", cls: "btn", onClick: () => importShowMain() },
        {
          label: "确认覆盖", cls: "btn primary", onClick: () => {
            const sel = document.querySelector('input[name="imp-target"]:checked');
            if (!sel) return toast("请选择要覆盖的目标角色", true);
            params.target_role_id = Number(sel.value);
            this.importExecute(params);
          },
        },
      ]
    );
    const search = $("#imp-target-search");
    const apply = () => {
      const q = search.value.trim().toLowerCase();
      $("#imp-target-list").querySelectorAll(".import-item").forEach((it) => {
        it.style.display = !q || it.textContent.toLowerCase().includes(q) ? "" : "none";
      });
    };
    search.addEventListener("input", apply);
  },

  importPickGroup(groups, params) {
    const opts = groups.map((g) => `<option value="${g.id}">${esc(g.name)}</option>`).join("");
    showModal(
      "选择或创建组",
      `<div style="display:flex;flex-direction:column;gap:10px">
        <select class="input" id="imp-group-sel">${opts || `<option value="">（暂无分组）</option>`}</select>
        <input class="input" id="imp-new-group" placeholder="或输入新组名，留空则使用上方选择">
       </div>`,
      [
        { label: "返回", cls: "btn", onClick: () => importShowMain() },
        {
          label: "确定", cls: "btn primary", onClick: () => {
            const newName = $("#imp-new-group").value.trim();
            if (newName) {
              apiCall("import_create_group", newName)
                .then((r) => {
                  if (!r.ok) return toast(r.error || "创建组失败", true);
                  params.group_id = r.id;
                  this.importExecute(params);
                })
                .catch((e) => toast("创建组失败: " + e.message, true));
            } else {
              const id = $("#imp-group-sel").value;
              if (!id) return toast("请选择一个组或输入新组名", true);
              params.group_id = Number(id);
              this.importExecute(params);
            }
          },
        },
      ]
    );
  },

  importExecute(params) {
    apiCall("import_do", params)
      .then((res) => {
        if (!res) return toast("操作无响应", true);
        if (!res.ok) {
          if (res.need_confirm && res.need_confirm.length) {
            showModal(
              "角色已存在",
              `<div class="page-sub">以下角色已存在，是否覆盖其信息？</div>
               <div class="import-list">${res.need_confirm.map((n) => `<div class="import-item">${esc(n)}</div>`).join("")}</div>`,
              [
                { label: "取消", cls: "btn", onClick: closeModal },
                { label: "覆盖", cls: "btn primary", onClick: () => this.importExecute({ ...params, overwrite_existing: true }) },
              ]
            );
            return;
          }
          return toast(res.error || "导入失败", true);
        }
        toast(res.message || "导入完成");
        if (res.fail && res.fail.length) {
          showModal(
            "部分失败",
            `<div class="page-sub">成功 ${res.success.length} 个，失败 ${res.fail.length} 个：</div>
             <div class="import-list">${res.fail.map((f) => `<div class="import-item">${esc(f.name)}：${esc(f.error)}</div>`).join("")}</div>`,
            [{ label: "关闭", cls: "btn primary", onClick: () => { closeModal(); loadPage(); } }]
          );
          return;
        }
        closeModal();
        loadPage();
      })
      .catch((e) => toast("导入失败: " + e.message, true));
  },

  async migrateExport() {
    try {
      const res = await apiCall("migrate_export");
      if (!res.ok) return toast("导出失败: " + (res.error || ""), true);
      toast("已打开导出窗口，选择保存位置即可");
    } catch (e) {
      toast("导出失败: " + e.message, true);
    }
  },

  async migrateImport() {
    try {
      toast("请选择要导入的文件…");
      const res = await apiCall("migrate_import");
      if (!res.ok) return toast("导入失败: " + (res.error || ""), true);
      toast("导入完成，正在刷新…");
      loadPage();
    } catch (e) {
      toast("导入失败: " + e.message, true);
    }
  },

  setRoleStatus(value) {
    state.roleStatus = value;
    loadPage();
  },

  setRoleServer(value) {
    state.roleServer = value;
    loadPage();
  },

  setVipStatus(value) {
    state.vipStatus = value;
    loadPage();
  },

  setWeeklyServer(value) {
    state.weeklyServer = value;
    loadPage();
  },

  setRegressionServer(value) {
    state.regressionServer = value;
    loadPage();
  },

  setSproutAge(value) {
    state.sproutAge = value;
    loadPage();
  },

  setRoleGroupFilter(value) {
    state.roleGroupFilter = value;
    loadPage();
  },

  setRegressionRoleSort(value) {
    state.regressionRoleSort = value;
    loadPage();
  },

  setRoleSort(value) {
    state.roleSort = value;
    loadPage();
  },

  setGroupSort(value) {
    state.groupSort = value;
    loadPage();
  },

  setGroupStatus(value) {
    state.groupStatus = value;
    loadPage();
  },

  jumpToGroup(groupId) {
    const gid = Number(groupId) || 0;
    if (!gid) {
      toast("该角色未加入任何组合", true);
      return;
    }
    // 跳转分组管理：分组管理默认为展开状态，这里额外滚动定位并高亮目标组。
    state.pendingExpand = gid;
    state.expanded.add(gid);
    switchPage("group");
  },

  async setTheme(pref) {
    if (pref === "custom") {
      const current = document.documentElement.getAttribute("data-theme") === "dark" ? "dark" : "light";
      if (!state.bg) {
        const ok = await App.changeBackground(true);
        if (!ok) return;
      }
      try {
        localStorage.setItem(THEME_BASE_KEY, current);
        localStorage.setItem(THEME_KEY, "custom");
      } catch (e) {}
      apiCall("save_ui_settings", "custom", getBgOpacity()).catch(() => {});
      applyTheme();
      toast("已切换为自定义背景");
      loadPage();
      return;
    }
    try { localStorage.setItem(THEME_KEY, pref); } catch (e) {}
    apiCall("save_ui_settings", pref, getBgOpacity()).catch(() => {});
    applyTheme();
    const label = pref === "dark" ? "暗色" : pref === "light" ? "亮色" : "跟随系统";
    toast("主题已切换为：" + label);
    loadPage();
  },

  async changeBackground(silent) {
    const res = await apiCall("choose_background_image");
    if (!res.ok) {
      if (!res.canceled) toast("导入失败: " + (res.error || ""), true);
      return false;
    }
    state.bg = { dataUrl: res.data_url };
    applyBackground();
    if (!silent) toast("背景已更新");
    return true;
  },

  setBgOpacity(value) {
    const v = Math.min(90, Math.max(10, Number(value) || 90)) / 100;
    try { localStorage.setItem(BG_OPACITY_KEY, String(v)); } catch (e) {}
    apiCall("save_ui_settings", getThemePref(), v).catch(() => {});
    applyBackground();
  },

  toggleGroupBy() {
    state.groupBy = !state.groupBy;
    loadPage();
  },

  setCompletionStage(stage) {
    state.completionStage = stage || "";
    if (state.lastData) renderCompletion(state.lastData);
  },

  setFlowFilter(value) {
    state.flow = { ...(state.flow || {}), filter: value };
    loadPage();
  },

  async searchFlowRole(value) {
    let keyword = (value || "").trim();
    if (!keyword) {
      toast("请输入角色名或服务器", true);
      return;
    }
    let res = await apiCall("search_flow_roles", keyword);
    let items = res.items || [];
    if (!items.length && keyword.includes(" (")) {
      keyword = keyword.split(" (")[0];
      res = await apiCall("search_flow_roles", keyword);
      items = res.items || [];
    }
    if (!items.length) {
      toast("未找到匹配的角色", true);
      return;
    }
    const display = (value || "").trim();
    const chosen = items.find((r) => `${r.name} (${r.server})` === display)
      || items.find((r) => r.name === keyword)
      || items[0];
    state.flow = { ...(state.flow || {}), role_id: chosen.id, search: chosen.name };
    $("#search-input").value = chosen.name;
    loadPage();
  },

  clearFlowRole() {
    state.flow = { ...(state.flow || {}), role_id: null, search: "" };
    $("#search-input").value = "";
    const list = document.getElementById("flow-role-options");
    if (list) list.innerHTML = "";
    loadPage();
  },

  async exportFlow(type) {
    const flow = state.flow || {};
    const res = await apiCall("export_flow_csv", type, flow.role_id || null, flow.filter || "全部");
    if (res && res.ok) toast("请选择 CSV 保存位置");
    else toast((res && res.error) || "导出失败", true);
  },

  flowMonth(delta) {
    const base = state.flow || {};
    let year = base.year || new Date().getFullYear();
    let month = (base.month || new Date().getMonth() + 1) + delta;
    if (month < 1) {
      month = 12;
      year -= 1;
    } else if (month > 12) {
      month = 1;
      year += 1;
    }
    state.flow = { ...base, year, month, filter: base.filter || "全部" };
    loadPage();
  },

  flowToday() {
    const base = { ...(state.flow || {}) };
    delete base.year;
    delete base.month;
    state.flow = base;
    loadPage();
  },

  loginMonth(delta) {
    const base = state.login || {};
    let year = base.year || new Date().getFullYear();
    let month = (base.month || new Date().getMonth() + 1) + delta;
    if (month < 1) {
      month = 12;
      year -= 1;
    } else if (month > 12) {
      month = 1;
      year += 1;
    }
    state.login = { year, month, date: "" };
    loadPage();
  },

  loginSelectDate(date) {
    const base = state.login || {};
    const [year, month] = String(date).split("-").map(Number);
    state.login = { year: year || base.year, month: month || base.month, date };
    loadPage();
  },

  loginToday() {
    state.login = null;
    loadPage();
  },

  regcalMonth(delta) {
    const base = state.regcal || {};
    let year = base.year || new Date().getFullYear();
    let month = (base.month || new Date().getMonth() + 1) + delta;
    if (month < 1) {
      month = 12;
      year -= 1;
    } else if (month > 12) {
      month = 1;
      year += 1;
    }
    state.regcal = { year, month, date: "" };
    loadPage();
  },

  regcalSelectDate(date) {
    const base = state.regcal || {};
    const [year, month] = String(date).split("-").map(Number);
    state.regcal = { year: year || base.year, month: month || base.month, date };
    loadPage();
  },

  regcalToday() {
    state.regcal = null;
    loadPage();
  },

  async exportLogin() {
    const date = (state.login && state.login.date) || "";
    try {
      const res = await apiCall("export_login_csv", date);
      if (!res || !res.ok) toast((res && res.error) || "导出失败", true);
      else toast("已打开保存对话框");
    } catch (err) {
      toast("导出失败: " + (err.message || err), true);
    }
  },

  dungeonMonth(delta) {
    if (state.dungeonLoading) return;
    const base = state.dungeon || {};
    let year = base.year || new Date().getFullYear();
    let month = (base.month || new Date().getMonth() + 1) + delta;
    if (month < 1) {
      month = 12;
      year -= 1;
    } else if (month > 12) {
      month = 1;
      year += 1;
    }
    state.dungeon = { year, month };
    loadPage();
  },

  dungeonToday() {
    if (state.dungeonLoading) return;
    state.dungeon = null;
    loadPage();
  },

  async reloadDungeonConfig() {
    if (state.dungeonLoading) return;
    state.dungeonLoading = true;
    if (state.page === "dungeon" && state.lastData) renderDungeon(state.lastData);
    try {
      const res = await apiCall("reload_dungeon_config");
      if (!res.ok) {
        toast("配置拉取失败: " + (res.error || ""), true);
        return;
      }
      // 旧窗口每次成功拉取都会清空标记，即使配置内容没有变化。
      if (res.loaded) state.dungeonConfigKey = "";
      if (state.page === "dungeon") await loadPage();
      toast(res.loaded ? "配置已重新拉取" : "配置加载失败，使用现有配置", !res.loaded);
    } catch (err) {
      toast("配置拉取失败: " + (err.message || err), true);
    } finally {
      state.dungeonLoading = false;
      if (state.page === "dungeon" && state.lastData) renderDungeon(state.lastData);
    }
  },

  openDungeonMarkers() {
    const dungeons = (state.lastData && state.lastData.dungeons) || [];
    if (state.dungeonLoading || !dungeons.length) {
      toast("副本列表尚未加载，请稍后重试", true);
      return;
    }
    state.dungeonOriginal = [...state.dungeonMarkers];
    state.dungeonDraft = [...state.dungeonMarkers];
    const rows = dungeons.map((name, index) => `<label class="member-row dungeon-marker-row">
      <input type="checkbox" data-dungeon-marker="${index}" ${state.dungeonDraft[index] ? "checked" : ""} onchange="App.setDungeonMarker(${index}, this.checked)">
      <span>${esc(name)}</span>
    </label>`).join("");
    showModal(
      "多选标记副本",
      `<p class="page-sub" id="dungeon-marker-info" style="margin:0 0 8px">勾选需要高亮的副本，点击「确认标记」预览，完成后点击「确认并关闭」</p>
       <div class="member-list">${rows}</div>`,
      [
        { label: "全不选", cls: "btn", onClick: () => App.clearDungeonDraft() },
        { label: "确认标记（预览）", cls: "btn primary", onClick: () => App.previewDungeonMarkers() },
        { label: "确认并关闭", cls: "btn primary", onClick: () => App.confirmDungeonMarkers() },
        { label: "取消", cls: "btn", onClick: () => App.cancelDungeonMarkers() },
      ]
    );
  },

  setDungeonMarker(index, checked) {
    state.dungeonDraft[index] = checked;
  },

  clearDungeonDraft() {
    state.dungeonDraft = state.dungeonDraft.map(() => false);
    document.querySelectorAll("[data-dungeon-marker]").forEach((el) => { el.checked = false; });
    const info = $("#dungeon-marker-info");
    if (info) info.textContent = "已全不选，点击「确认标记」后生效";
  },

  previewDungeonMarkers() {
    state.dungeonMarkers = [...state.dungeonDraft];
    if (state.page === "dungeon" && state.lastData) renderDungeon(state.lastData);
    const info = $("#dungeon-marker-info");
    if (info) info.textContent = "已应用标记高亮，可继续调整";
  },

  confirmDungeonMarkers() {
    state.dungeonMarkers = [...state.dungeonDraft];
    closeModal();
    if (state.page === "dungeon" && state.lastData) renderDungeon(state.lastData);
  },

  cancelDungeonMarkers() {
    state.dungeonMarkers = [...state.dungeonOriginal];
    closeModal();
    if (state.page === "dungeon" && state.lastData) renderDungeon(state.lastData);
  },

  clearDungeonMarkers() {
    if (state.dungeonLoading || !state.dungeonMarkers.length) return;
    state.dungeonMarkers = state.dungeonMarkers.map(() => false);
    if (state.page === "dungeon" && state.lastData) renderDungeon(state.lastData);
    toast("所有标记已清除");
  },

  promptStatus(id, currentMode, currentStatus, isGroup) {
    const modeOptions = MODES.map(
      (m) => `<option value="${esc(m)}" ${m === currentMode ? "selected" : ""}>${esc(m)}</option>`
    ).join("");

    showModal(
      isGroup ? "变更组状态" : "变更角色状态",
      `<div class="form-col">
        <label>模式</label>
        <select id="st-mode">${modeOptions}</select>
        <label>状态</label>
        <select id="st-status">${statusOptionsFor(currentMode, currentStatus)}</select>
        <label>已经进入该状态天数</label>
        <div class="inline-row">
          <input type="number" id="st-days" min="0" max="30" value="0">
          <span class="hint" id="st-hint"></span>
        </div>
      </div>`,
      [
        {
          label: "取消",
          cls: "btn",
          onClick: () => {
            closeModal();
            loadPage();
          },
        },
        {
          label: "确认变更",
          cls: "btn primary",
          onClick: async () => {
            const mode = $("#st-mode").value;
            const status = $("#st-status").value;
            const days = parseInt($("#st-days").value || "0", 10) || 0;
            const maxDays = statusMaxDays(mode, status);
            if (maxDays > 0 && days > maxDays) {
              return toast(`${status} 的最大天数为 ${maxDays} 天`, true);
            }
            const res = await apiCall("change_status", id, mode, status, days);
            closeModal();
            if (!res.ok) return toast("变更失败: " + (res.error || ""), true);
            toast("状态已更新");
            loadPage();
          },
        },
      ]
    );

    const updateHint = () => {
      const status = $("#st-status").value;
      const maxDays = statusMaxDays($("#st-mode").value, status);
      $("#st-hint").textContent = maxDays > 0 ? `(最大 ${maxDays} 天)` : "(0-30 天)";
      $("#st-days").max = maxDays > 0 ? String(maxDays) : "30";
    };
    const modeDefaultStatus = {
      "正常模式": "无状态",
      "（7天）卡回归模式": "离线状态",
      "（6天）卡回归模式": "离线状态",
      "规律回归": "离线状态",
      "封号模式": "封号状态",
      "萌芽计划": "萌芽计划",
      "已购": "无状态",
    };
    const refreshStatusOptions = (mode) => {
      const sel = $("#st-status");
      const current = sel.value;
      const allowed = statusesForMode(mode);
      if (!allowed.includes(current)) {
        const def = modeDefaultStatus[mode];
        sel.value = allowed.includes(def) ? def : allowed[0];
      }
      sel.innerHTML = statusOptionsFor(mode, sel.value);
      updateHint();
    };
    $("#st-mode").addEventListener("change", () => refreshStatusOptions($("#st-mode").value));
    $("#st-status").addEventListener("change", updateHint);
    updateHint();
  },

  async setMode(id, mode) {
    const res = await apiCall("set_mode", id, mode);
    if (!res.ok) return toast("修改失败: " + (res.error || ""), true);
    toast("模式已更新");
    loadPage();
  },

  changeVipMode(id, mode) {
    if (mode === "已购") return this.promptVipPurchase(id);
    if (mode === "删号") return this.promptVipDelete(id);
    showModal("变更会员模式", `<p>确定将该角色设为「${esc(mode)}」吗？</p>`, [
      { label: "取消", cls: "btn", onClick: closeModal },
      {
        label: "确定",
        cls: "btn primary",
        onClick: async () => {
          const res = await apiCall("change_vip_mode", id, mode);
          closeModal();
          if (!res.ok) return toast("变更失败: " + (res.error || ""), true);
          toast("已更新");
          loadPage();
        },
      },
    ]);
  },

  promptVipPurchase(id) {
    showModal(
      "设为已购",
      `<div class="form-col">
        <label>套餐</label>
        <select id="vip-pkg">
          <option value="0">月卡 (30天)</option>
          <option value="1">季卡 (90天)</option>
          <option value="2">半年卡 (180天)</option>
        </select>
        <label>已用天数（剩余 = 套餐总天数 - 已用天数）</label>
        <input type="number" id="vip-pdays" min="0" value="0">
      </div>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "确定",
          cls: "btn primary",
          onClick: async () => {
            const pkg = $("#vip-pkg").value;
            const days = $("#vip-pdays").value;
            const res = await apiCall("change_vip_mode", id, "已购", pkg, days);
            closeModal();
            if (!res.ok) return toast("变更失败: " + (res.error || ""), true);
            toast("已设为已购");
            loadPage();
          },
        },
      ]
    );
  },

  promptVipDelete(id) {
    showModal(
      "设为删号",
      `<div class="form-col">
        <label>删号倒计时天数</label>
        <input type="number" id="vip-ddays" min="1" value="15">
      </div>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "确定",
          cls: "btn primary",
          onClick: async () => {
            const d = $("#vip-ddays").value;
            const res = await apiCall("change_vip_mode", id, "删号", 0, 0, d);
            closeModal();
            if (!res.ok) return toast("变更失败: " + (res.error || ""), true);
            toast("已设为删号");
            loadPage();
          },
        },
      ]
    );
  },

  renewVip(id, pkg) {
    const sel = pkg === 1 ? 1 : pkg === 2 ? 2 : 0;
    showModal(
      "续费",
      `<div class="form-col">
        <label>续费套餐</label>
        <select id="vip-renew-pkg">
          <option value="0" ${sel === 0 ? "selected" : ""}>月卡 (30天)</option>
          <option value="1" ${sel === 1 ? "selected" : ""}>季卡 (90天)</option>
          <option value="2" ${sel === 2 ? "selected" : ""}>半年卡 (180天)</option>
        </select>
        <span class="page-sub">有效期将延长对应套餐天数。</span>
      </div>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "续费",
          cls: "btn primary",
          onClick: async () => {
            const p = $("#vip-renew-pkg").value;
            const res = await apiCall("renew_vip", id, p);
            closeModal();
            if (!res.ok) return toast("续费失败: " + (res.error || ""), true);
            toast("续费成功，新到期：" + (res.expire || ""));
            loadPage();
          },
        },
      ]
    );
  },

  async updateVipCounter(id, field, value) {
    const res = await apiCall("update_vip_counter", id, field, value);
    if (!res.ok) toast("保存失败: " + (res.error || ""), true);
  },

  gcCalc() {
    const gold = Number($("#gc-gold") ? $("#gc-gold").value || 0 : 0);
    const rate = Number($("#gc-rate") ? $("#gc-rate").value || 0 : 0);
    const el = $("#gc-result");
    if (!el) return;
    if (Number.isNaN(gold) || Number.isNaN(rate)) {
      el.textContent = "请输入有效数字";
      return;
    }
    if (rate <= 0) {
      el.textContent = "汇率必须大于0";
      return;
    }
    const rmb = gold / rate;
    el.textContent = rmb.toLocaleString("zh-CN", { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + " 元";
  },

  gcOnServer() {
    const rates = (state.lastData || {}).rates || {};
    const srv = $("#gc-server").value;
    $("#gc-rate").value = rates[srv] != null ? rates[srv] : "";
    this.gcCalc();
  },

  setGcRoleSearch(value) {
    state.gcRoleSearch = value || "";
    state.gcRoleId = null;
    renderGcRoleList();
    this.openGcRoleList();
  },

  openGcRoleList() {
    const box = document.getElementById("gc-role-list");
    if (box) box.hidden = false;
  },

  closeGcRoleList() {
    const box = document.getElementById("gc-role-list");
    if (box) box.hidden = true;
  },

  pickGcRole(id) {
    const roles = ((state.lastData || {}).roles) || [];
    const r = roles.find((x) => x.id === id);
    if (!r) return;
    state.gcRoleId = id;
    state.gcRoleSearch = "";
    const input = document.getElementById("gc-role-search");
    if (input) input.value = gcRoleLabel(r);
    renderGcRoleList();
    this.closeGcRoleList();
    this.gcFetchRole();
  },

  gcRoleKeydown(ev) {
    if (ev.key === "Enter") {
      ev.preventDefault();
      const roles = ((state.lastData || {}).roles) || [];
      const kw = (state.gcRoleSearch || "").trim();
      const first = roles.find((r) => gcRoleMatches(r, kw));
      if (first) this.pickGcRole(first.id);
      else toast("没有匹配的角色", true);
    } else if (ev.key === "Escape") {
      this.closeGcRoleList();
    }
  },

  async gcFetchRole() {
    const id = state.gcRoleId;
    if (!id) return toast("请先搜索并选择一个角色", true);
    const res = await apiCall("get_role_gold", id);
    if (!res.ok) return toast("读取失败: " + (res.error || ""), true);
    $("#gc-gold").value = res.gold;
    this.gcCalc();
    $("#gc-status").textContent = `角色金条：${res.gold}`;
  },

  async gcFetchServer() {
    const srv = $("#gc-server").value;
    if (!srv) return toast("请先选择服务器或组合", true);
    const res = await apiCall("get_server_gold", srv);
    if (!res.ok) return toast("读取失败: " + (res.error || ""), true);
    $("#gc-gold").value = res.gold;
    this.gcCalc();
    const label = res.group ? `服务器组合「${res.group}」` : `服务器「${srv}」`;
    $("#gc-status").textContent = `${label}金条合计 ${res.gold}`;
  },

  async gcMarkRate() {
    const srv = $("#gc-server").value;
    const rate = $("#gc-rate").value;
    if (!srv) return toast("请先选择服务器或组合", true);
    if (rate === "" || Number(rate) < 0) return toast("请输入有效的汇率", true);
    const res = await apiCall("mark_server_rate", srv, rate);
    if (!res.ok) return toast("标记失败: " + (res.error || ""), true);
    toast(srv.startsWith("group:")
      ? `已标记汇率到组合「${srv.slice(6)}」（${res.count} 个服务器）`
      : "汇率已标记");
    loadPage();
  },

  async updateField(id, field, value) {
    const res = await apiCall("update_field", id, field, value);
    if (!res.ok) toast("保存失败: " + (res.error || ""), true);
    else toast("已保存");
  },

  async toggleWeekly(id, key) {
    const res = await apiCall("toggle_weekly", id, key);
    if (!res.ok) return toast("操作失败: " + (res.error || ""), true);
    const data = await apiCall("get_page", state.page, buildParams());
    if (data && data.ok) {
      state.lastData = data;
      renderPage(data);
      refreshBootstrap();
    }
  },

  async toggleTrade(id) {
    const res = await apiCall("toggle_trade_ban", id);
    if (!res.ok) return toast("操作失败: " + (res.error || ""), true);
    toast(res.value ? "已标记封交易" : "已解除封交易");
    loadPage();
  },

  promptRename(id, currentName) {
    showModal(
      "重命名",
      `<input type="text" id="rename-input" value="${esc(currentName)}">`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "确定",
          cls: "btn primary",
          onClick: async () => {
            const value = $("#rename-input").value.trim();
            if (!value) return toast("名称不能为空", true);
            const res = await apiCall("rename_role", id, value);
            closeModal();
            if (!res.ok) return toast("重命名失败: " + (res.error || ""), true);
            toast("已重命名");
            loadPage();
          },
        },
      ]
    );
    setTimeout(() => {
      const input = $("#rename-input");
      if (input) {
        input.focus();
        input.select();
      }
    }, 30);
  },

  promptEditRemark(id, currentRemark) {
    showModal(
      "编辑备注",
      `<input type="text" id="remark-input" value="${esc(currentRemark)}">`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "确定",
          cls: "btn primary",
          onClick: async () => {
            const value = $("#remark-input").value.trim();
            const res = await apiCall("update_field", id, "remark", value);
            closeModal();
            if (!res.ok) return toast("保存失败: " + (res.error || ""), true);
            toast("已保存");
            loadPage();
          },
        },
      ]
    );
    setTimeout(() => {
      const input = $("#remark-input");
      if (input) input.focus();
    }, 30);
  },

  showScoreStrategy() {
    strategyFilter = { double: "", share: "" };
    const body = `<div class="chips" id="strategy-filter" style="margin-bottom:10px">${strategyFilterChips()}</div>
      <div class="table-wrap"><table class="data strategy-table">
      <thead><tr>
        <th>活动</th><th class="num">分值</th><th class="num">次/周</th>
        <th class="num">总数/周</th><th class="center">是否双倍</th><th>能否共享（或共享条件）</th>
      </tr></thead>
      <tbody id="strategy-tbody">${strategyTableBody()}</tbody></table></div>`;
    showModal("小号补分策略", body, [
      { label: "关闭", cls: "btn primary", onClick: closeModal },
    ]);
    $("#modal-mask .modal").classList.add("wide");
  },

  setStrategyFilter(group, value) {
    strategyFilter[group] = value;
    const filter = $("#strategy-filter");
    if (filter) filter.innerHTML = strategyFilterChips();
    const tbody = $("#strategy-tbody");
    if (tbody) tbody.innerHTML = strategyTableBody();
  },

  promptWeeklyLimit(id, current) {
    const limits = [360, 430, 480, 510, 600];
    const cur = Number(current || 600);
    const body = `<p>选择该角色的周积分上限（默认 600）：</p>
      <div class="chips" style="margin-top:8px">
        ${limits.map((v) =>
          `<button class="chip ${v === cur ? "active" : ""}" data-limit="${v}">${v}</button>`
        ).join("")}
      </div>
      <p class="page-sub" style="margin-top:10px">上限为 360 时不对该角色开放「周本」；上限非 600 时不开放「联盟」。</p>`;
    showModal("周积分上限", body, [
      { label: "取消", cls: "btn", onClick: closeModal },
      {
        label: "确定",
        cls: "btn primary",
        onClick: async () => {
          const sel = document.querySelector("#modal-body .chip.active");
          const value = sel ? Number(sel.dataset.limit) : 600;
          const res = await apiCall("update_field", id, "weekly_limit", value);
          closeModal();
          if (!res.ok) return toast("保存失败: " + (res.error || ""), true);
          toast("已设置周积分上限为 " + value);
          loadPage();
        },
      },
    ]);
    // 点击选项切换高亮
    document.querySelectorAll("#modal-body .chip").forEach((chip) => {
      chip.addEventListener("click", () => {
        document.querySelectorAll("#modal-body .chip").forEach((c) => c.classList.remove("active"));
        chip.classList.add("active");
      });
    });
  },

  confirmDelete(id, name) {
    showModal(
      "删除确认",
      `<p>确定删除「${esc(name)}」吗？该操作不可撤销。</p>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "删除",
          cls: "btn danger",
          onClick: async () => {
            const res = await apiCall("delete_roles", [id]);
            closeModal();
            if (!res.ok) return toast("删除失败: " + (res.error || ""), true);
            toast("已删除");
            loadPage();
          },
        },
      ]
    );
  },

  legacy(name) {
    return callLegacy(name);
  },

  /* 萌芽计划流程：HTML 弹窗（内容与旧版流程窗口一致） */
  openSproutProcess() {
    const body = SPROUT_STAGES.map((st, i) => `
      <div class="sprout-stage-block">
        <div class="sprout-stage-name">${i + 1}. ${esc(st.name)}</div>
        <ol class="sprout-stage-list">${st.tasks.map((t) => `<li>${esc(t)}</li>`).join("")}</ol>
      </div>`).join("");
    showModal("萌芽计划流程说明", `<div class="sprout-process">${body}</div>`, [
      { label: "关闭", cls: "btn", onClick: closeModal },
    ]);
  },

  /* 萌芽计划进度滑块：预览当前阶段任务（不落库） */
  previewSproutStage(id, stage) {
    const cache = state.sproutCache[id] || { progress: 0, tasks: [] };
    const s = Number(stage) || 0;
    const right = document.getElementById("sprout-tasks-" + id);
    if (right) right.innerHTML = sproutStagePanel(id, s, cache.tasks);
    const labels = document.getElementById("sprout-labels-" + id);
    if (labels) Array.from(labels.children).forEach((el, i) => el.classList.toggle("on", i === s));
  },

  /* 萌芽计划进度滑块：松开后持久化阶段 */
  async saveSproutProgress(id, stage) {
    const s = Number(stage) || 0;
    if (state.sproutCache[id]) state.sproutCache[id].progress = s;
    const res = await apiCall("set_sprout_progress", id, s);
    if (!res || !res.ok) toast("保存进度失败", true);
  },

  /* 萌芽计划任务勾选：切换并持久化当前角色已勾选任务 */
  async toggleSproutTask(id, key) {
    const cache = state.sproutCache[id] || (state.sproutCache[id] = { progress: 0, tasks: [] });
    const tasks = cache.tasks || (cache.tasks = []);
    const idx = tasks.indexOf(key);
    if (idx >= 0) tasks.splice(idx, 1);
    else tasks.push(key);
    const stage = Number(String(key).split(":")[0]) || 0;
    const right = document.getElementById("sprout-tasks-" + id);
    if (right) right.innerHTML = sproutStagePanel(id, stage, tasks);
    const res = await apiCall("save_sprout_tasks", id, JSON.stringify(tasks));
    if (!res || !res.ok) toast("保存任务失败", true);
  },

  /* 庄园科技：HTML 弹窗，按等级分组、支持分类筛选（内容与旧版科技窗口一致） */
  openTech() {
    const cats = ["全部", "农业", "开垦", "厨艺"];
    const renderBody = (cat) => {
      const groups = {};
      TECH_DATA.forEach(([lvl, seq, name, desc, c]) => {
        if (cat !== "全部" && c !== cat) return;
        (groups[lvl] = groups[lvl] || []).push({ seq, name, desc });
      });
      const levels = Object.keys(groups).sort((a, b) => parseInt(a, 10) - parseInt(b, 10));
      const rows = levels.map((lvl) => {
        const cls = parseInt(lvl, 10) % 2 === 0 ? "tech-even" : "tech-odd";
        return `<tr class="tech-level ${cls}"><td colspan="3"><b>${esc(lvl)} 科技</b></td></tr>
          ${groups[lvl].map((t) => `<tr class="tech-item ${cls}">
            <td class="tech-seq">${t.seq}</td><td class="tech-name">${esc(t.name)}</td><td>${esc(t.desc)}</td>
          </tr>`).join("")}`;
      }).join("");
      return `<div class="chips" style="margin-bottom:8px">${cats.map((c) =>
        `<button class="chip ${c === cat ? "active" : ""}" data-cat="${esc(c)}">${c === "全部" ? "全部" : "仅" + c}</button>`
      ).join("")}</div>
      <div class="tech-wrap"><table class="data tech-table">
        <thead><tr><th>序号</th><th>科技名称</th><th>效果说明</th></tr></thead>
        <tbody>${rows || '<tr><td colspan="3" class="center page-sub">暂无</td></tr>'}</tbody>
      </table></div>`;
    };
    const bindChips = () => {
      document.querySelectorAll("#modal-body .chip").forEach((chip) => {
        chip.addEventListener("click", () => {
          $("#modal-body").innerHTML = renderBody(chip.dataset.cat);
          bindChips();
        });
      });
    };
    showModal("庄园科技一览", renderBody("全部"), [
      { label: "关闭", cls: "btn", onClick: closeModal },
    ]);
    bindChips();
  },

  /* ---------- 项目窗口布局 ---------- */
  _rerenderWin() {
    if (state.lastData) renderPage(state.lastData);
  },

  toggleWinSel(index) {
    const i = Number(index);
    if (state.winSel.has(i)) state.winSel.delete(i);
    else state.winSel.add(i);
    this._rerenderWin();
  },

  clearWinSel() {
    state.winSel.clear();
    this._rerenderWin();
  },

  refreshWindows() {
    state.calcResult = null;
    state.winSel.clear();
    loadPage();
  },

  async applyPreset(preset, rows, cols) {
    const indices = Array.from(state.winSel);
    const res = await apiCall("preset_windows", indices, preset, rows || 2, cols || 2);
    if (!res || !res.ok) {
      if (res && res.needAdmin) return this._promptAdmin(res.error);
      return toast("排列失败: " + ((res && res.error) || ""), true);
    }
    toast(`已排列 ${res.total} 个窗口`);
    loadPage();
  },

  async applyCustomLayout() {
    if (!state.winSel.size) return toast("请先点击标签选中要排列的窗口", true);
    const w = Number(($("#win-w") || {}).value || 0);
    const h = Number(($("#win-h") || {}).value || 0);
    const hs = Number(($("#win-hs") || {}).value || 0);
    const vs = Number(($("#win-vs") || {}).value || 0);
    const dir = ($("#win-dir") || {}).value || "先水平后垂直";
    const res = await apiCall("arrange_windows", Array.from(state.winSel), w, h, hs, vs, dir);
    if (!res || !res.ok) {
      if (res && res.needAdmin) return this._promptAdmin(res.error);
      return toast("排列失败: " + ((res && res.error) || ""), true);
    }
    toast(`已排列 ${res.success}/${res.total} 个窗口${res.trimmed ? "（超出屏幕已截断）" : ""}`);
    loadPage();
  },

  // 布局计算器：按旧版算法计算行列与窗口尺寸
  calcLayout() {
    const sw = Number(($("#calc-sw") || {}).value || 0);
    const sh = Number(($("#calc-sh") || {}).value || 0);
    const n = Number(($("#calc-n") || {}).value || 0);
    if (sw <= 0 || sh <= 0 || n <= 0) return toast("请输入有效的正整数参数", true);
    state.calcInput = { sw, sh, n };

    let cols = Math.max(1, Math.ceil(Math.sqrt((n * sw) / sh)));
    let rows = Math.max(1, Math.ceil(n / cols));
    while (rows * cols < n) {
      cols += 1;
      rows = Math.max(1, Math.ceil(n / cols));
    }
    // 优化行列组合：乘积最小且最接近 n
    let best = null;
    let bestExtra = null;
    for (let c = Math.max(1, Math.floor(Math.sqrt(n)) - 2); c <= Math.floor(Math.sqrt(n)) + 2; c += 1) {
      const r = Math.ceil(n / c);
      if (r < 1) continue;
      const prod = r * c;
      const extra = prod - n;
      if (extra < 0) continue;
      if (best === null || extra < bestExtra || (extra === bestExtra && Math.abs(r - c) < Math.abs(best[0] - best[1]))) {
        best = [r, c];
        bestExtra = extra;
      }
    }
    if (best) { rows = best[0]; cols = best[1]; }

    let spacing = 20;
    let winW = (sw - (cols - 1) * spacing) / cols;
    let winH = (sh - (rows - 1) * spacing) / rows;
    let iter = 20;
    while ((winW < 100 || winH < 100) && spacing > 5 && iter > 0) {
      spacing -= 2;
      winW = (sw - (cols - 1) * spacing) / cols;
      winH = (sh - (rows - 1) * spacing) / rows;
      iter -= 1;
    }
    if (winW < 80 || winH < 80) {
      spacing = 10;
      winW = (sw - (cols - 1) * spacing) / cols;
      winH = (sh - (rows - 1) * spacing) / rows;
    }
    state.calcResult = {
      rows, cols,
      win_w: Math.max(1, Math.floor(winW)),
      win_h: Math.max(1, Math.floor(winH)),
      h_spacing: Math.max(0, Math.floor(spacing)),
      v_spacing: Math.max(0, Math.floor(spacing)),
    };
    this._rerenderWin();
  },

  // 应用计算器结果：需已算出参数且已选中窗口
  async applyCalculated() {
    if (!state.calcResult) return toast("请先点击「计算」", true);
    if (!state.winSel.size) return toast("请先点击标签选中要排列的窗口", true);
    const c = state.calcResult;
    const res = await apiCall("arrange_windows", Array.from(state.winSel),
      c.win_w, c.win_h, c.h_spacing, c.v_spacing, "先水平后垂直");
    if (!res || !res.ok) {
      if (res && res.needAdmin) return this._promptAdmin(res.error);
      return toast("应用失败: " + ((res && res.error) || ""), true);
    }
    toast(`已应用计算布局，排列 ${res.success}/${res.total} 个窗口`);
    loadPage();
  },

  selectScheme(name) {
    state.winScheme = name || "";
    this._rerenderWin();
  },

  async saveScheme() {
    const name = (($("#win-scheme-name") || {}).value || "").trim();
    if (!name) return toast("请输入方案名称", true);
    const res = await apiCall("save_window_layout", name);
    if (!res || !res.ok) {
      if (res && res.needAdmin) return this._promptAdmin(res.error);
      return toast("保存失败: " + ((res && res.error) || ""), true);
    }
    state.winScheme = name;
    toast(res.skipped
      ? `已保存方案「${name}」，忽略 ${res.skipped} 个无法读取位置的窗口`
      : `已保存方案「${name}」`);
    loadPage();
  },

  async applyScheme() {
    if (!state.winScheme) return toast("请先选择方案", true);
    const res = await apiCall("apply_window_layout", state.winScheme);
    if (!res || !res.ok) {
      if (res && res.needAdmin) return this._promptAdmin(res.error);
      return toast("应用失败: " + ((res && res.error) || ""), true);
    }
    toast(res.skipped
      ? `已应用方案，恢复 ${res.success}/${res.total} 个窗口（${res.skipped} 条无效记录已忽略，请重新保存方案）`
      : `已应用方案，恢复 ${res.success}/${res.total} 个窗口`);
    loadPage();
  },

  // 权限不足时提示一键以管理员身份重启
  _promptAdmin(msg) {
    showModal("需要管理员权限",
      `<p>${esc(msg || "游戏窗口以管理员权限运行，签到器权限不足无法调整窗口。")}</p>
       <p class="page-sub">Windows 不允许低权限进程移动/调整管理员权限的窗口。重启时会弹出 UAC 确认框。</p>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        { label: "以管理员身份重启", cls: "btn primary", onClick: () => { closeModal(); this.restartAsAdmin(); } },
      ]);
  },

  async restartAsAdmin() {
    const res = await apiCall("restart_as_admin");
    if (!res || !res.ok) return toast("提权失败: " + ((res && res.error) || ""), true);
    if (res.already) return toast("当前已是管理员权限");
    toast("正在以管理员身份重启，请在弹出的 UAC 窗口点击「是」");
  },

  async deleteScheme() {
    if (!state.winScheme) return toast("请先选择方案", true);
    const name = state.winScheme;
    showModal("删除方案", `<p>确定删除布局方案「${esc(name)}」吗？</p>`, [
      { label: "取消", cls: "btn", onClick: closeModal },
      {
        label: "删除",
        cls: "btn danger",
        onClick: async () => {
          closeModal();
          const res = await apiCall("delete_window_layout", name);
          if (!res || !res.ok) return toast("删除失败", true);
          state.winScheme = "";
          toast("已删除方案");
          loadPage();
        },
      },
    ]);
  },

  toggleCard(id) {
    if (state.expanded.has(id)) state.expanded.delete(id);
    else state.expanded.add(id);
    if (!state.lastData) return;
    const view = content();
    const top = view.scrollTop;
    renderPage(state.lastData);
    view.scrollTop = top;
  },

  captureHotkey(action) {
    const input = document.getElementById("hk-" + action);
    if (!input) return;
    input.value = "";
    input.placeholder = "请按下快捷键…";
    input.classList.add("capturing");
    toast("请按下要设置的组合键，Esc 取消");
    const finish = (value) => {
      input.placeholder = "未设置";
      input.classList.remove("capturing");
      document.removeEventListener("keydown", handler, true);
      if (value) {
        input.value = value;
        toast("已捕获: " + value);
      }
    };
    const handler = (e) => {
      e.preventDefault();
      e.stopPropagation();
      if (e.key === "Escape") return finish("");
      if (["Control", "Alt", "Shift", "Meta"].includes(e.key)) return;
      const parts = [];
      if (e.ctrlKey) parts.push("ctrl");
      if (e.altKey) parts.push("alt");
      if (e.shiftKey) parts.push("shift");
      let key = e.key.toLowerCase();
      if (key === " ") key = "space";
      // 组合键不再强制包含 Ctrl / Alt / Shift，可只使用单个按键（如 F8）。
      parts.push(key);
      finish(parts.join("+"));
    };
    document.addEventListener("keydown", handler, true);
  },

  /* ---------------- 分组管理操作 ---------------- */
  toggleGroupEdit(id) {
    state.groupEdit = state.groupEdit === id ? null : id;
    if (state.lastData && state.page === "group") renderPage(state.lastData);
  },

  toggleRoleGroupEdit(id) {
    if (state.roleGroupEdit === id) {
      state.roleGroupEdit = null;
    } else {
      state.roleGroupEdit = id;
      state.expanded.add(id);
    }
    if (state.lastData && state.page === "role") renderPage(state.lastData);
  },

  promptCreateGroup(vip) {
    const isVip = !!vip;
    showModal(
      isVip ? "新建会员服分组" : "新建分组",
      `<input type="text" id="group-name-input" placeholder="输入分组名称">`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "创建",
          cls: "btn primary",
          onClick: async () => {
            const name = $("#group-name-input").value.trim();
            if (!name) return toast("组名不能为空", true);
            const res = await apiCall("create_group", name, isVip);
            closeModal();
            if (!res.ok) return toast("创建失败: " + (res.error || ""), true);
            toast(isVip ? "会员服分组已创建" : "分组已创建");
            loadPage();
          },
        },
      ]
    );
    setTimeout(() => {
      const input = $("#group-name-input");
      if (input) input.focus();
    }, 30);
  },

  promptRenameGroup(id, currentName) {
    showModal(
      "重命名分组",
      `<input type="text" id="group-rename-input" value="${esc(currentName)}">`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "确定",
          cls: "btn primary",
          onClick: async () => {
            const name = $("#group-rename-input").value.trim();
            if (!name) return toast("组名不能为空", true);
            const res = await apiCall("rename_group", id, name);
            closeModal();
            if (!res.ok) return toast("重命名失败: " + (res.error || ""), true);
            toast("已重命名");
            loadPage();
          },
        },
      ]
    );
    setTimeout(() => {
      const input = $("#group-rename-input");
      if (input) {
        input.focus();
        input.select();
      }
    }, 30);
  },

  confirmDissolveGroup(id, name) {
    showModal(
      "解散分组",
      `<p>确定解散分组「${esc(name)}」吗？解散后分组将被删除，组内角色会保留并移出分组。</p>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "解散",
          cls: "btn danger",
          onClick: async () => {
            const res = await apiCall("delete_group", id, false);
            closeModal();
            if (!res.ok) return toast("解散失败: " + (res.error || ""), true);
            toast("分组已解散，角色已保留");
            loadPage();
          },
        },
      ]
    );
  },

  manageGroupMembers(groupId, groupName) {
    const data = state.lastData || {};
    const candidates = data.candidates || [];
    const rows = candidates.map((c) => {
      const checked = c.group_id === groupId;
      const other = c.group_id && c.group_id !== groupId
        ? ' <span class="badge amber">已在其他分组</span>'
        : "";
      return `<label class="member-row">
        <input type="checkbox" value="${c.id}" ${checked ? "checked" : ""}>
        <span class="m-name">${esc(c.name)}</span>
        <span class="m-server">${esc(c.server)}</span>${other}
      </label>`;
    }).join("");

    showModal(
      `管理成员 - ${groupName}`,
      `<p class="page-sub" style="margin:0 0 8px">勾选要加入该分组的角色，取消勾选即移出该分组。</p>
       <div class="member-list" id="member-list">${rows || '<div class="page-sub">暂无可选角色</div>'}</div>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "保存",
          cls: "btn primary",
          onClick: async () => {
            const ids = Array.from(document.querySelectorAll("#member-list input:checked"))
              .map((el) => Number(el.value));
            const res = await apiCall("set_group_members", groupId, ids);
            closeModal();
            if (!res.ok) return toast("保存失败: " + (res.error || ""), true);
            toast(`已保存，共 ${ids.length} 名成员`);
            loadPage();
          },
        },
      ]
    );
  },

  async removeFromGroup(id) {
    const res = await apiCall("remove_from_group", id);
    if (!res.ok) return toast("移出失败: " + (res.error || ""), true);
    toast("已移出分组");
    loadPage();
  },

  /* ---------------- 服务器组合操作 ---------------- */
  _coopMap() {
    const map = {};
    ((state.lastData || {}).coopServers || []).forEach((s) => (map[s.name] = !!s.coop));
    return map;
  },

  _serverPicker(items) {
    if (!items.length) return '<div class="page-sub">没有可选的服务器</div>';
    return `<div class="member-list">${items.map((srv) => `
      <label class="member-row">
        <input type="checkbox" value="${esc(srv)}">
        <span class="m-name">${esc(srv)}</span>
      </label>`).join("")}</div>`;
  },

  promptCreateServerGroup() {
    const data = state.lastData || {};
    const coopMap = this._coopMap();
    const unassigned = data.unassigned || [];
    const build = (type) => this._serverPicker(
      unassigned.filter((srv) => !!coopMap[srv] === (type === "coop"))
    );

    showModal(
      "新建服务器组合",
      `<div class="form-col">
        <label>组合名称</label>
        <input type="text" id="sg-name" placeholder="输入组合名称">
        <label>组合类型</label>
        <select id="sg-type">
          <option value="classic">经典服组合</option>
          <option value="coop">共创服组合</option>
        </select>
        <label>选择服务器（可多选）</label>
        <div id="sg-list-wrap">${build("classic")}</div>
      </div>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "创建",
          cls: "btn primary",
          onClick: async () => {
            const name = $("#sg-name").value.trim();
            const type = $("#sg-type").value;
            const servers = Array.from(document.querySelectorAll("#sg-list-wrap input:checked")).map((el) => el.value);
            if (!name) return toast("组合名称不能为空", true);
            if (!servers.length) return toast("请至少选择一个服务器", true);
            const res = await apiCall("create_server_group", name, type, servers);
            closeModal();
            if (!res.ok) return toast("创建失败: " + (res.error || ""), true);
            toast(`组合「${name}」已创建`);
            loadPage();
          },
        },
      ]
    );
    $("#sg-type").addEventListener("change", () => {
      $("#sg-list-wrap").innerHTML = build($("#sg-type").value);
    });
    setTimeout(() => {
      const el = $("#sg-name");
      if (el) el.focus();
    }, 30);
  },

  promptAddGroupServers(name, type) {
    const data = state.lastData || {};
    const coopMap = this._coopMap();
    const items = (data.unassigned || []).filter((srv) => !!coopMap[srv] === (type === "coop"));

    showModal(
      `添加服务器 - ${name}`,
      `<p class="page-sub" style="margin:0 0 8px">只列出与该组合类型匹配的未分配服务器。</p>
       <div id="sg-add-wrap">${this._serverPicker(items)}</div>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "添加",
          cls: "btn primary",
          onClick: async () => {
            const servers = Array.from(document.querySelectorAll("#sg-add-wrap input:checked")).map((el) => el.value);
            if (!servers.length) return toast("请至少选择一个服务器", true);
            const res = await apiCall("add_server_group_members", name, servers);
            closeModal();
            if (!res.ok) return toast("添加失败: " + (res.error || ""), true);
            toast(`已添加 ${servers.length} 个服务器`);
            loadPage();
          },
        },
      ]
    );
  },

  promptRenameServerGroup(name) {
    showModal(
      "重命名组合",
      `<input type="text" id="sg-rename-input" value="${esc(name)}">`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "确定",
          cls: "btn primary",
          onClick: async () => {
            const value = $("#sg-rename-input").value.trim();
            if (!value) return toast("组合名称不能为空", true);
            const res = await apiCall("rename_server_group", name, value);
            closeModal();
            if (!res.ok) return toast("重命名失败: " + (res.error || ""), true);
            toast("已重命名");
            loadPage();
          },
        },
      ]
    );
    setTimeout(() => {
      const input = $("#sg-rename-input");
      if (input) {
        input.focus();
        input.select();
      }
    }, 30);
  },

  confirmDeleteServerGroup(name) {
    showModal(
      "删除组合",
      `<p>确定删除组合「${esc(name)}」吗？组内服务器会恢复为未分配状态。</p>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "删除",
          cls: "btn danger",
          onClick: async () => {
            const res = await apiCall("delete_server_group", name);
            closeModal();
            if (!res.ok) return toast("删除失败: " + (res.error || ""), true);
            toast("组合已删除");
            loadPage();
          },
        },
      ]
    );
  },

  promptMergeGroup(target) {
    const groups = (state.lastData || {}).groups || [];
    const current = groups.find((g) => g.name === target);
    if (!current) return toast("组合不存在", true);
    const others = groups.filter((g) => g.name !== target && g.type === current.type);
    if (!others.length) return toast("没有同类型的其他组合可合并", true);
    const options = others
      .map((g) => `<option value="${esc(g.name)}">${esc(g.name)}</option>`)
      .join("");

    showModal(
      `合并到「${target}」`,
      `<p class="page-sub" style="margin:0 0 8px">选择要合并进来的同类型组合，其服务器会全部移动到「${esc(target)}」，原组合被删除。</p>
       <select id="sg-merge-source">${options}</select>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "合并",
          cls: "btn primary",
          onClick: async () => {
            const source = $("#sg-merge-source").value;
            const res = await apiCall("merge_server_group", source, target);
            closeModal();
            if (!res.ok) return toast("合并失败: " + (res.error || ""), true);
            toast(`已将「${source}」合并到「${target}」`);
            loadPage();
          },
        },
      ]
    );
  },

  removeGroupServer(server) {
    showModal(
      "移出服务器",
      `<p>确定把服务器「${esc(server)}」从组合中移出吗？</p>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        {
          label: "移出",
          cls: "btn danger",
          onClick: async () => {
            const res = await apiCall("remove_server_group_member", server);
            closeModal();
            if (!res.ok) return toast("移出失败: " + (res.error || ""), true);
            toast("已移出组合");
            loadPage();
          },
        },
      ]
    );
  },

  toggleCoopDraft(el) {
    const name = el.dataset.coopServer;
    state.coopDraft[name] = el.checked;
    refreshCoopList();
  },

  setAllCoop(value) {
    ((state.lastData || {}).coopServers || []).forEach((s) => {
      state.coopDraft[s.name] = value;
    });
    refreshCoopList();
  },

  async saveCoopMarkers() {
    const data = state.lastData || {};
    const markers = {};
    (data.coopServers || []).forEach((s) => {
      markers[s.name] = coopValue(s.name, s.coop);
    });
    if (!Object.keys(markers).length) return toast("没有可保存的服务器", true);
    const res = await apiCall("save_coop_markers", markers);
    if (!res.ok) return toast("保存失败: " + (res.error || ""), true);
    state.coopDraft = {};
    toast(`已保存 ${res.count} 个服务器的标记`);
    loadPage();
  },

  setMergeType(type) {
    state.mergeType = type || "";
    refreshMergeBatchView();
  },

  toggleMergeHistory() {
    state.mergeHistory = !state.mergeHistory;
    loadPage();
  },

  setMergeSearch(value) {
    state.mergeSearch = (value || "").trim();
    refreshMergeBatchView();
  },

  jumpMergeBatch() {
    const list = $("#merge-batch-list");
    if (!list) return;
    const card = list.querySelector(".group-card");
    if (!card) return toast("没有匹配的批次", true);
    card.scrollIntoView({ behavior: "smooth", block: "center" });
    card.classList.remove("merge-flash");
    void card.offsetWidth;
    card.classList.add("merge-flash");
    setTimeout(() => card.classList.remove("merge-flash"), 1600);
  },

  async applyMergeBatch(batchId) {
    const res = await apiCall("apply_merge_batch", batchId);
    if (!res.ok) return toast("应用失败: " + (res.error || ""), true);
    toast(res.existed
      ? `该批次已有组合「${res.group}」`
      : `已创建组合「${res.group}」（${res.count} 个服务器）`);
    loadPage();
  },

  async importServerCatalog(input) {
    const file = input && input.files && input.files[0];
    if (!file) return;
    try {
      const text = await file.text();
      const res = await apiCall("import_server_catalog", text);
      input.value = "";
      if (!res.ok) return toast("导入失败: " + (res.error || ""), true);
      const types = res.types || {};
      toast(
        `导入完成：${res.servers} 个服务器，${res.batches} 个合区批次，忽略硬核 ${res.skipped_hardcore} 个` +
        `（经典 ${types["经典"] || 0} / 共创 ${types["共创"] || 0} / 会员 ${types["会员"] || 0}）`
      );
      loadPage();
    } catch (err) {
      input.value = "";
      toast("导入失败: " + err, true);
    }
  },

  async copyText(text, label) {
    const value = String(text || "");
    if (!value) return;
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(value);
      } else {
        throw new Error("clipboard unavailable");
      }
    } catch (err) {
      const ta = document.createElement("textarea");
      ta.value = value;
      ta.style.cssText = "position:fixed;top:0;left:0;width:1px;height:1px;opacity:0;";
      document.body.appendChild(ta);
      ta.select();
      try { document.execCommand("copy"); } catch (e2) {}
      document.body.removeChild(ta);
    }
    toast("已复制" + (label || "账号"));
  },

  /* 角色 / 组合「更多」：账号、密码、合区与可编辑备注 */
  openRoleTableMenu(id, name, isGroup) {
    return this.openRoleMore(id, name, isGroup);
  },

  async openRoleMore(id, name, isGroup) {
    showModal(
      `${isGroup ? "📁 " : ""}${name}`,
      '<div class="page-sub" style="padding:8px 0">正在加载…</div>',
      [{ label: "关闭", cls: "btn", onClick: closeModal }]
    );
    const res = await apiCall("get_role_detail", id);
    if (!$("#modal-body")) return;
    if (!res || !res.ok) {
      $("#modal-body").innerHTML = `<div class="empty">加载失败：${esc((res && res.error) || "未知错误")}</div>`;
      return;
    }
    this.renderRoleMore(res.role);
  },

  renderRoleMore(role) {
    const isGroup = !!role.is_group;
    const accountRow = `<div class="rm-line"><span class="rm-label">账号</span><span class="rm-copy" title="点击复制账号"
        onclick="App.copyText(${jsArg(role.account)})">${esc(role.account || "-")}</span></div>`;
    const gridItems = [
      ...(isGroup ? [["角色数量", Number(role.member_count || 0)]] : []),
      ["服务器", role.server || "-"],
      ["合区", role.server_group || "-"],
      ["状态", role.status || "-"],
      ["剩余时间", role.remaining || "-"],
      ["金条", fmt(role.gold)],
      ["周积分", fmt(role.weekly)],
    ].map(([label, value]) =>
      `<div class="rm-item"><span>${esc(label)}</span><b>${esc(value)}</b></div>`
    ).join("");
    const passwordRow = `<div class="rm-line"><span class="rm-label">密码</span><span class="rm-copy rm-pwd" title="点击复制密码"
        onclick="App.copyText(${jsArg(role.password)}, '密码')">${role.password ? "********" : "-"}</span></div>`;
    const actions = isGroup
      ? `<button class="btn small" data-act="rename">改名</button>
         <button class="btn small danger" data-act="dissolve">解散</button>
         <button class="btn small" data-act="edit">${Number(state.roleGroupEdit) === Number(role.id) ? "完成排序" : "编辑排序"}</button>`
      : `<button class="btn small" data-act="rename">改名</button>
         <button class="btn small" data-act="weekly">周积分上限</button>
         <button class="btn small" data-act="trade">${role.trade_banned ? "解除封交易" : "封交易"}</button>
         <button class="btn small danger" data-act="delete">删除</button>`;
    const body = `<div class="role-more">
      ${accountRow}
      <div class="rm-grid">${gridItems}</div>
      ${passwordRow}
      <div class="rm-remark">
        <span class="rm-label">备注</span>
        <textarea id="role-more-remark" rows="3">${esc(role.remark)}</textarea>
      </div>
      <div class="rm-actions">${actions}</div>
    </div>`;
    showModal(`${isGroup ? "📁 " : ""}${role.name}`, body, [
      { label: "关闭", cls: "btn", onClick: closeModal },
      { label: "保存备注", cls: "btn primary", onClick: () => this.saveRoleMoreRemark(role.id) },
    ]);
    $("#modal-body").querySelectorAll("[data-act]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const act = btn.dataset.act;
        closeModal();
        if (act === "rename") this.promptRename(role.id, role.name);
        else if (act === "weekly") this.promptWeeklyLimit(role.id, Number(role.weekly_limit || 600));
        else if (act === "trade") this.toggleTrade(role.id);
        else if (act === "delete") this.confirmDelete(role.id, role.name);
        else if (act === "dissolve") this.confirmDissolveGroup(role.id, role.name);
        else if (act === "edit") this.toggleRoleGroupEdit(role.id);
      });
    });
  },

  async saveRoleMoreRemark(id) {
    const input = $("#role-more-remark");
    if (!input) return;
    const res = await apiCall("update_field", id, "remark", input.value.trim());
    if (!res.ok) return toast("保存失败: " + (res.error || ""), true);
    toast("备注已保存");
    loadPage();
  },

  /* 一键备注账号 / 密码：多选角色（支持模糊搜索跳转）后批量写入 */
  openAccountBatch(scope) {
    return this.openSecretBatch("account", scope);
  },

  openPasswordBatch(scope) {
    return this.openSecretBatch("password", scope);
  },

  openChannelBatch(scope) {
    return this.openSecretBatch("channel", scope);
  },

  setAcctTypeFilter(type) {
    accountBatchState.typeFilter = type;
    document.querySelectorAll("#acct-type-chips .chip").forEach((chip) => {
      chip.classList.toggle("active", chip.dataset.acctType === type);
    });
    renderAccountBatchList(false);
  },

  async openSecretBatch(kind, scope) {
    const labels = { account: "账号", password: "密码", channel: "渠道" };
    const label = labels[kind] || "账号";
    accountBatchState = { roles: [], selected: new Set(), keyword: "", mode: kind, typeFilter: "all" };
    showModal(
      `一键备注${label}`,
      `<div class="acct-batch">
        <div class="acct-toolbar">
          <input type="text" id="acct-search" placeholder="搜索角色 / 服务器 / ${label}（支持模糊搜索）">
          <span class="page-sub" id="acct-info"></span>
        </div>
        <div class="chips" id="acct-type-chips" style="margin-bottom:8px">
          <button class="chip active" data-acct-type="all" onclick="App.setAcctTypeFilter('all')">全部</button>
          <button class="chip" data-acct-type="role" onclick="App.setAcctTypeFilter('role')">只看角色</button>
          <button class="chip" data-acct-type="group" onclick="App.setAcctTypeFilter('group')">只看组</button>
        </div>
        <div class="acct-list" id="acct-list"><div class="acct-empty">正在加载…</div></div>
        <div class="acct-footer">
          <label>${label} <input type="text" id="acct-value" placeholder="${kind === "channel" ? `选择或输入要备注的${label}` : `输入要备注的${label}`}"${kind === "channel" ? ' list="channel-options" autocomplete="off"' : ""}></label>
          ${kind === "channel" ? `<datalist id="channel-options">${CHANNEL_OPTIONS.map((v) => `<option value="${esc(v)}"></option>`).join("")}</datalist>` : ""}
        </div>
      </div>`,
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        { label: "保存备注", cls: "btn primary", onClick: () => this.saveSecretBatch() },
      ]
    );
    const search = $("#acct-search");
    search.addEventListener("input", () => {
      accountBatchState.keyword = search.value.trim();
      renderAccountBatchList(true);
    });
    search.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        renderAccountBatchList(true);
      }
    });
    const data = await apiCall("list_account_roles", scope === "vip" ? "vip" : "role");
    if (!$("#acct-list")) return;
    if (!data || !data.ok) {
      $("#acct-list").innerHTML = `<div class="acct-empty">加载失败：${esc((data && data.error) || "未知错误")}</div>`;
      return;
    }
    accountBatchState.roles = data.roles || [];
    renderAccountBatchList(false);
  },

  async saveSecretBatch() {
    const ids = Array.from(accountBatchState.selected);
    if (!ids.length) return toast("请先选择角色或组", true);
    const kind = accountBatchState.mode;
    const labels = { account: "账号", password: "密码", channel: "渠道" };
    const methods = {
      account: "set_role_accounts",
      password: "set_role_passwords",
      channel: "set_role_channels",
    };
    const input = $("#acct-value");
    const value = input ? input.value.trim() : "";
    const res = await apiCall(methods[kind] || methods.account, ids, value);
    if (!res.ok) return toast("保存失败: " + (res.error || ""), true);
    closeModal();
    toast(`已为 ${res.count} 项备注${labels[kind] || "账号"}`);
    loadPage();
  },

  openRoleMenu(id, name, isGroup) {
    return this.openRoleMore(id, name, isGroup);
  },

  async saveSettings(settings) {
    return apiCall("save_settings", settings);
  },

  async setAutostart(enable) {
    return apiCall("set_autostart", enable);
  },

  async resetWeekly() {
    const res = await apiCall("reset_weekly");
    closeModal();
    if (!res.ok) return toast("操作失败: " + (res.error || ""), true);
    toast("已清空周常与周积分" + (res.total != null ? "（" + res.total + " 个角色）" : ""));
    loadPage();
  },
};

/* ===== 导入在线角色：模块级状态与渲染（HTML 版） ===== */
let importWinState = { windows: [], selected: {}, overwrite: false, addToGroup: false, asSprout: false, loading: false };

function importSelectedCount() {
  return Object.values(importWinState.selected).filter(Boolean).length;
}
function importSelectedHwnds() {
  return importWinState.windows.filter((w) => importWinState.selected[w.hwnd]).map((w) => w.hwnd);
}
function importShowMain() {
  showModal(
    "导入在线角色",
    `<div class="import-wrap" id="import-wrap"></div>`,
    [{ label: "关闭", cls: "btn", onClick: closeModal }]
  );
  renderImportWindows();
}
function renderImportWindows() {
  const wrap = document.getElementById("import-wrap");
  if (!wrap) return;
  const total = importWinState.windows.length;
  const selCount = importSelectedCount();
  const overwriteDisabled = selCount !== 1;
  if (overwriteDisabled) importWinState.overwrite = false;
  const allSelected = total > 0 && selCount === total;
  const listHtml = importWinState.loading
    ? `<div class="import-empty">正在枚举窗口…</div>`
    : total
    ? importWinState.windows
        .map((w) => {
          const checked = importWinState.selected[w.hwnd] ? "checked" : "";
          return `<label class="import-item"><input type="checkbox" data-hwnd="${w.hwnd}" ${checked}><span class="title">${esc(w.title)}</span></label>`;
        })
        .join("")
    : `<div class="import-empty">未找到明日之后窗口</div>`;
  wrap.innerHTML = `
    <div class="import-left">
      <div class="import-toolbar">
        <button class="btn small" id="imp-refresh">刷新</button>
        <span class="page-sub">共 ${total} 个窗口，已选 ${selCount}</span>
      </div>
      <div class="import-list">${listHtml}</div>
    </div>
    <div class="import-right">
      <button class="btn" id="imp-reset">重置</button>
      <button class="btn" id="imp-selectall">${allSelected ? "全不选" : "全选"}</button>
      <label class="imp-check"><input type="checkbox" id="imp-overwrite" ${importWinState.overwrite ? "checked" : ""} ${overwriteDisabled ? "disabled" : ""}> 覆盖角色</label>
      <label class="imp-check"><input type="checkbox" id="imp-group" ${importWinState.addToGroup ? "checked" : ""} ${importWinState.overwrite ? "disabled" : ""}> 添加到组</label>
      <label class="imp-check"><input type="checkbox" id="imp-sprout" ${importWinState.asSprout ? "checked" : ""} ${importWinState.overwrite ? "disabled" : ""}> 导入为萌芽</label>
      <button class="btn primary" id="imp-add">添加</button>
    </div>`;
  wrap.querySelectorAll(".import-item input").forEach((cb) => {
    cb.addEventListener("change", () => {
      importWinState.selected[Number(cb.dataset.hwnd)] = cb.checked;
      renderImportWindows();
    });
  });
  const bind = (id, fn) => { const el = document.getElementById(id); if (el) el.addEventListener("click", fn); };
  bind("imp-refresh", () => App.importRefresh());
  bind("imp-reset", () => {
    Object.keys(importWinState.selected).forEach((k) => (importWinState.selected[k] = false));
    renderImportWindows();
  });
  bind("imp-selectall", () => {
    importWinState.windows.forEach((w) => (importWinState.selected[w.hwnd] = !allSelected));
    renderImportWindows();
  });
  const ov = document.getElementById("imp-overwrite");
  if (ov) ov.addEventListener("change", (e) => {
    importWinState.overwrite = e.target.checked;
    if (importWinState.overwrite) { importWinState.addToGroup = false; importWinState.asSprout = false; }
    renderImportWindows();
  });
  const gp = document.getElementById("imp-group");
  if (gp) gp.addEventListener("change", (e) => {
    importWinState.addToGroup = e.target.checked;
    if (importWinState.addToGroup) importWinState.overwrite = false;
    renderImportWindows();
  });
  const sp = document.getElementById("imp-sprout");
  if (sp) sp.addEventListener("change", (e) => {
    importWinState.asSprout = e.target.checked;
    if (importWinState.asSprout) importWinState.overwrite = false;
    renderImportWindows();
  });
  bind("imp-add", () => App.importDo());
}

window.App = App;

/* ---------------- 旧版弹窗按钮 ---------------- */
async function callLegacy(name) {
  const res = await apiCall("open_legacy", name);
  if (!res.ok) toast("打开失败: " + (res.error || ""), true);
  else toast("已打开原功能窗口");
}

function wireEvents() {
  ["pointerdown", "keydown", "change"].forEach((evt) => {
    document.addEventListener(evt, markInteraction, true);
  });

  // 从旧版弹窗（如导入在线角色）切回界面时立即刷新一次
  window.addEventListener("focus", () => {
    if (state.page !== "settings") autoRefreshTick();
  });

  document.querySelectorAll("[data-legacy]").forEach((btn) => {
    btn.addEventListener("click", () => callLegacy(btn.dataset.legacy));
  });

  const versionBtn = $("#btn-version");
  if (versionBtn) versionBtn.addEventListener("click", () => App.openVersionDialog());
  const tutorialBtn = $("#btn-tutorial");
  if (tutorialBtn) tutorialBtn.addEventListener("click", () => App.openTutorial());
  const importBtn = $("#btn-import");
  if (importBtn) importBtn.addEventListener("click", () => App.openImportWindows());

  $("#btn-refresh").addEventListener("click", () => {
    loadPage();
    refreshBootstrap();
    toast("已刷新");
  });

  $("#btn-reset-weekly").addEventListener("click", () => {
    showModal(
      "清空周常 / 周积分",
      "<p>确定要清空所有角色的周积分、周本、联盟、铁手完成状态吗？此操作不可撤销。</p>",
      [
        { label: "取消", cls: "btn", onClick: closeModal },
        { label: "确定清空", cls: "btn danger", onClick: () => App.resetWeekly() },
      ]
    );
  });

  let acctResizeTimer = null;
  window.addEventListener("resize", () => {
    clearTimeout(acctResizeTimer);
    acctResizeTimer = setTimeout(() => applyAccountMasks(content()), 150);
  });

  let searchTimer = null;
  $("#search-input").addEventListener("input", (e) => {    const value = e.target.value.trim();
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      if (state.page === "flow") {
        updateFlowSuggestions(value);
        return;
      }
      state.search = value;
      const boardPages = ["normal", "regression_role", "banned"];
      if (boardPages.includes(state.page) && state.lastData) {
        const view = content();
        const top = view.scrollTop;
        renderPage(state.lastData);
        view.scrollTop = top;
      } else if (state.page === "role") {
        loadPage();
      }
    }, 260);
  });

  $("#search-input").addEventListener("keydown", (e) => {
    if (state.page === "flow" && e.key === "Enter") {
      e.preventDefault();
      App.searchFlowRole(e.target.value);
    }
  });

  $("#modal-mask").addEventListener("click", (e) => {
    if (e.target === $("#modal-mask")) closeModal();
  });

  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeModal();
  });
}

/* ---------------- 入口 ---------------- */
function start() {
  wireEvents();
  try {
    window.matchMedia("(prefers-color-scheme: dark)").addEventListener("change", () => {
      if (getThemePref() === "auto") applyTheme();
    });
  } catch (e) {}
  boot();
  setInterval(autoRefreshTick, 5000);
}

if (window.pywebview && window.pywebview.api) {
  start();
} else {
  window.addEventListener("pywebviewready", start);
  // 兜底：3 秒后仍未就绪则提示
  setTimeout(() => {
    if (!window.pywebview) {
      content().innerHTML = '<div class="empty">未检测到 pywebview 接口，请通过 1.0.0.10.1.py 启动。</div>';
    }
  }, 3000);
}
