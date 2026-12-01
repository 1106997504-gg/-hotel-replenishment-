import {
  clearQueueForBatch,
  enqueueOperation,
  getBatch,
  getMeta,
  getQueueCount,
  listBatches,
  saveBatch,
  setMeta,
} from "./storage.js";
import { parseReplenishmentWorkbook } from "./excel.js";
import { CloudSync, mapRemoteStates } from "./sync.js";

const icons = {
  logo: `<svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M5 8.5 12 4l7 4.5v8.8L12 21l-7-3.7V8.5Z" stroke="currentColor" stroke-width="1.8"/><path d="m8.2 10.2 3.8 2.3 3.8-2.3M12 12.5V19" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>`,
  search: `<svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><circle cx="11" cy="11" r="6.5" stroke="currentColor" stroke-width="1.8"/><path d="m16 16 4 4" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>`,
  back: `<svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="m15 18-6-6 6-6" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>`,
  upload: `<svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M12 16V4m0 0L7.5 8.5M12 4l4.5 4.5M5 14v4.5A1.5 1.5 0 0 0 6.5 20h11a1.5 1.5 0 0 0 1.5-1.5V14" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>`,
  info: `<svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><circle cx="12" cy="12" r="8.5" stroke="currentColor" stroke-width="1.7"/><path d="M12 10.5V16M12 7.6v.1" stroke="currentColor" stroke-width="1.9" stroke-linecap="round"/></svg>`,
  check: `<svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="m5 12.5 4.3 4.3L19 7" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/></svg>`,
  note: `<svg viewBox="0 0 24 24" fill="none" aria-hidden="true"><path d="M5 5.5h14v10l-3.5 3.5H5V5.5Z" stroke="currentColor" stroke-width="1.7"/><path d="M15.5 19v-3.5H19M8 9h8M8 12.5h5" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/></svg>`,
};

const app = document.getElementById("app");
const dialog = document.getElementById("sheet-dialog");
const dialogContent = document.getElementById("dialog-content");
const toastElement = document.getElementById("toast");
const loading = document.getElementById("loading");
const loadingText = document.getElementById("loading-text");
const liveRegion = document.getElementById("live-region");
const cloud = new CloudSync();

const state = {
  batch: null,
  history: [],
  view: "home",
  tab: "items",
  filter: "active",
  query: "",
  selectedItem: null,
  selectedRoom: null,
  cloudConfig: null,
  session: null,
  syncStatus: "local",
  queueCount: 0,
  pendingDraft: null,
  displayName: "",
  deviceId: "",
  dialogOnClose: null,
  cloudBusy: false,
};

let toastTimer;
let authCleanup = null;
let searchRenderFrame = 0;

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function formatDate(dateString, includeYear = true) {
  if (!dateString) return "";
  const [year, month, day] = dateString.split("-");
  if (!year || !month || !day) return dateString;
  return includeYear ? `${year}年${Number(month)}月${Number(day)}日` : `${Number(month)}月${Number(day)}日`;
}

function formatDateTime(value) {
  if (!value) return "";
  const date = new Date(value);
  if (Number.isNaN(date.getTime())) return value;
  return new Intl.DateTimeFormat("zh-CN", {
    month: "numeric",
    day: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  }).format(date);
}

function formatQuantity(value) {
  return new Intl.NumberFormat("zh-CN", { maximumFractionDigits: 2 }).format(value);
}

function getDeviceId() {
  const existing = localStorage.getItem("replenishment-device-id");
  if (existing) return existing;
  const id = crypto.randomUUID();
  localStorage.setItem("replenishment-device-id", id);
  return id;
}

function getDisplayName() {
  return localStorage.getItem("replenishment-display-name") || "补货员";
}

function showToast(message) {
  window.clearTimeout(toastTimer);
  toastElement.textContent = message;
  toastElement.hidden = false;
  toastTimer = window.setTimeout(() => {
    toastElement.hidden = true;
  }, 2600);
}

function announce(message) {
  liveRegion.textContent = "";
  window.setTimeout(() => {
    liveRegion.textContent = message;
  }, 20);
}

function setLoading(isLoading, message = "正在处理…") {
  loadingText.textContent = message;
  loading.hidden = !isLoading;
}

function taskState(taskKey) {
  return state.batch?.states?.[taskKey] ?? {
    key: taskKey,
    status: "pending",
    exceptionType: "",
    note: "",
    updatedAt: "",
    updatedBy: "",
    deviceId: "",
  };
}

function taskByKey(taskKey) {
  return state.batch?.tasks.find((task) => task.key === taskKey);
}

function getStats(batch = state.batch) {
  if (!batch) {
    return {
      roomCount: 0,
      itemCount: 0,
      taskCount: 0,
      totalQuantity: 0,
      processed: 0,
      done: 0,
      exceptions: 0,
      pending: 0,
      percent: 0,
    };
  }

  let done = 0;
  let exceptions = 0;
  for (const task of batch.tasks) {
    const status = batch.states?.[task.key]?.status || "pending";
    if (status === "done") done += 1;
    if (status === "exception") exceptions += 1;
  }
  const taskCount = batch.tasks.length;
  const processed = done + exceptions;

  return {
    ...batch.stats,
    processed,
    done,
    exceptions,
    pending: taskCount - processed,
    percent: taskCount ? Math.round((processed / taskCount) * 100) : 0,
  };
}

function statsFromTasks(tasks) {
  return {
    roomCount: new Set(tasks.map((task) => task.room)).size,
    itemCount: new Set(tasks.map((task) => task.item)).size,
    taskCount: tasks.length,
    totalQuantity: tasks.reduce((sum, task) => sum + Number(task.quantity || 0), 0),
  };
}

function groupItems(batch = state.batch) {
  const map = new Map();
  for (const task of batch.tasks) {
    if (!map.has(task.item)) {
      map.set(task.item, {
        name: task.item,
        unit: task.unit,
        tasks: [],
        firstOrder: map.size,
      });
    }
    map.get(task.item).tasks.push(task);
  }

  return [...map.values()].map((group) => {
    let done = 0;
    let exceptions = 0;
    let pending = 0;
    let quantity = 0;
    for (const task of group.tasks) {
      quantity += task.quantity;
      const status = batch.states?.[task.key]?.status || "pending";
      if (status === "done") done += 1;
      else if (status === "exception") exceptions += 1;
      else pending += 1;
    }
    return {
      ...group,
      done,
      exceptions,
      pending,
      processed: done + exceptions,
      quantity,
      percent: Math.round(((done + exceptions) / group.tasks.length) * 100),
    };
  }).sort((a, b) => {
    const rankA = a.pending ? 0 : a.exceptions ? 1 : 2;
    const rankB = b.pending ? 0 : b.exceptions ? 1 : 2;
    return rankA - rankB || b.pending - a.pending || a.firstOrder - b.firstOrder;
  });
}

function groupRooms(batch = state.batch) {
  const map = new Map();
  for (const task of batch.tasks) {
    if (!map.has(task.room)) {
      map.set(task.room, {
        room: task.room,
        roomNumber: task.roomNumber,
        floor: task.floor,
        tasks: [],
      });
    }
    map.get(task.room).tasks.push(task);
  }

  return [...map.values()].map((group) => {
    let done = 0;
    let exceptions = 0;
    let pending = 0;
    for (const task of group.tasks) {
      const status = batch.states?.[task.key]?.status || "pending";
      if (status === "done") done += 1;
      else if (status === "exception") exceptions += 1;
      else pending += 1;
    }
    return {
      ...group,
      done,
      exceptions,
      pending,
      processed: done + exceptions,
      percent: Math.round(((done + exceptions) / group.tasks.length) * 100),
    };
  }).sort((a, b) => a.roomNumber - b.roomNumber);
}

function syncLabel() {
  const labels = {
    local: "本地模式",
    signed_out: "待登录同步",
    syncing: "正在同步",
    online: "云端实时",
    offline: navigator.onLine ? "同步异常" : "离线缓存",
    error: "同步异常",
  };
  return labels[state.syncStatus] || "未连接";
}

function syncDotClass() {
  if (state.syncStatus === "online") return "online";
  if (state.syncStatus === "syncing") return "syncing";
  if (["offline", "error"].includes(state.syncStatus)) return "offline";
  return "";
}

function statusPill(status, exceptionType = "") {
  if (status === "done") {
    return `<span class="status-pill done">${icons.check}已补</span>`;
  }
  if (status === "exception") {
    return `<span class="status-pill exception">${escapeHtml(exceptionType || "异常")}</span>`;
  }
  return `<span class="status-pill pending">待补</span>`;
}

function topbar() {
  return `
    <header class="topbar">
      <div class="brand">
        <div class="brand-mark">${icons.logo}</div>
        <div class="brand-copy">
          <p class="brand-title">补货助手</p>
          <p class="brand-subtitle"><span class="status-dot ${syncDotClass()}"></span>${syncLabel()}${state.queueCount ? ` · ${state.queueCount} 条待传` : ""}</p>
        </div>
      </div>
      <button class="top-action" type="button" data-action="open-batch-dialog">
        <span class="status-dot ${syncDotClass()}" aria-hidden="true"></span>
        批次
      </button>
    </header>
  `;
}

function renderWelcome() {
  const historyButton = state.history.length
    ? `<button class="btn btn-ghost btn-block" type="button" data-action="open-batch-dialog">查看历史批次</button>`
    : "";
  return `
    <div class="app-shell">
      ${topbar()}
      <main class="import-wrap">
        <section class="welcome-card">
          <p class="eyebrow" style="color:var(--brand-2)">酒店客房补货</p>
          <h1>把补货清单<br />装进手机</h1>
          <p>按物料逐个查看需要补充的房间，一次点按完成。进度会保存在本机；连接云端后，多台设备可实时共享。</p>
          <label class="drop-zone" id="drop-zone" for="batch-file">
            ${icons.upload}
            <span>
              <strong>选择补货工作簿</strong>
              <span>读取“房间明细”页，支持 .xlsx 文件</span>
            </span>
            <input id="batch-file" class="sr-only" type="file" accept=".xlsx,.xls" data-file-role="welcome" />
          </label>
          <div class="privacy-note">文件先在手机本地解析。连接云端后，仅同步房号、物料、补货状态和备注，不上传原始上报文字或住客信息。</div>
          <div class="bottom-actions">
            <button class="btn btn-primary btn-block" type="button" data-action="open-cloud-connection">${state.cloudConfig ? "检查云端连接" : "连接多设备同步"}</button>
            ${historyButton}
          </div>
        </section>
      </main>
    </div>
  `;
}

function renderHero() {
  const stats = getStats();
  return `
    <section class="hero" aria-label="补货总进度">
      <div class="hero-top">
        <div>
          <p class="eyebrow">当前批次 · ${escapeHtml(state.batch.batchDate.slice(0, 4))}年</p>
          <h1>${formatDate(state.batch.batchDate, false)}补货</h1>
        </div>
        <span class="hero-date">${stats.percent}%</span>
      </div>
      <div class="progress-number">
        <strong>${stats.processed}</strong>
        <span>/ ${stats.taskCount} 项已处理</span>
      </div>
      <div class="progress-track" role="progressbar" aria-label="补货处理进度" aria-valuemin="0" aria-valuemax="100" aria-valuenow="${stats.percent}">
        <div class="progress-fill" style="width:${stats.percent}%"></div>
      </div>
      <div class="hero-stats">
        <div class="hero-stat"><b>${stats.pending}</b><span>待补任务</span></div>
        <div class="hero-stat"><b>${stats.done}</b><span>正常完成</span></div>
        <div class="hero-stat"><b>${stats.exceptions}</b><span>异常项</span></div>
      </div>
    </section>
  `;
}

function renderTabs() {
  return `
    <div class="tabs" role="tablist" aria-label="视图切换">
      <button class="tab" type="button" role="tab" aria-selected="${state.tab === "items"}" data-action="switch-tab" data-tab="items">按物料补</button>
      <button class="tab" type="button" role="tab" aria-selected="${state.tab === "rooms"}" data-action="switch-tab" data-tab="rooms">按房间核对</button>
    </div>
  `;
}

function filterChips() {
  const options = [
    ["active", "待完成"],
    ["exception", "有异常"],
    ["all", "全部"],
    ["done", "已完成"],
  ];
  return `<div class="filter-row" aria-label="状态筛选">${options.map(([value, label]) => `
    <button class="filter-chip" type="button" data-action="set-filter" data-filter="${value}" aria-pressed="${state.filter === value}">${label}</button>
  `).join("")}</div>`;
}

function itemCard(group) {
  const statusClass = group.pending ? "" : group.exceptions ? "warning" : "complete";
  const remainingText = group.pending
    ? `剩 ${group.pending} 房`
    : group.exceptions
      ? `${group.exceptions} 项异常`
      : "已完成";
  return `
    <button class="item-card ${statusClass}" type="button" data-action="open-item" data-item="${escapeHtml(group.name)}">
      <div>
        <div class="item-name">${escapeHtml(group.name)}</div>
        <div class="item-meta">${group.tasks.length} 房 · 共 ${formatQuantity(group.quantity)} ${escapeHtml(group.unit)}</div>
      </div>
      <span class="item-remaining ${group.pending ? "" : group.exceptions ? "warning" : "done"}">${remainingText}</span>
      <div class="mini-progress" aria-hidden="true"><span style="width:${group.percent}%"></span></div>
    </button>
  `;
}

function roomCard(group) {
  const statusClass = group.pending ? "" : group.exceptions ? "warning" : "complete";
  const remainingText = group.pending
    ? `剩 ${group.pending} 项`
    : group.exceptions
      ? `${group.exceptions} 项异常`
      : "已完成";
  return `
    <button class="item-card room-card ${statusClass}" type="button" data-action="open-room" data-room="${escapeHtml(group.room)}">
      <div>
        <div class="item-name task-room">${escapeHtml(group.room)} 房</div>
        <div class="item-meta">${group.tasks.length} 项物料 · ${group.done} 项已补</div>
      </div>
      <span class="item-remaining ${group.pending ? "" : group.exceptions ? "warning" : "done"}">${remainingText}</span>
      <div class="mini-progress" aria-hidden="true"><span style="width:${group.percent}%"></span></div>
    </button>
  `;
}

function matchesFilter(entry) {
  if (state.filter === "active") return entry.pending > 0;
  if (state.filter === "exception") return entry.exceptions > 0;
  if (state.filter === "done") return entry.pending === 0 && entry.exceptions === 0;
  return true;
}

function renderHomeBody() {
  if (state.tab === "items") {
    const query = state.query.trim().toLocaleLowerCase("zh-CN");
    const groups = groupItems().filter((group) => {
      if (query && !group.name.toLocaleLowerCase("zh-CN").includes(query)) return false;
      return matchesFilter(group);
    });
    return `
      <div class="toolbar">
        <label class="search-field">
          ${icons.search}
          <span class="sr-only">搜索物料</span>
          <input id="main-search" type="search" inputmode="search" autocomplete="off" placeholder="搜索物料名称" value="${escapeHtml(state.query)}" />
        </label>
      </div>
      ${filterChips()}
      <div class="section-heading">
        <h2>${state.filter === "all" ? "全部物料" : state.filter === "exception" ? "异常物料" : state.filter === "done" ? "已完成物料" : "待完成物料"}</h2>
        <p>${groups.length} 类</p>
      </div>
      ${groups.length
        ? `<div class="list-stack">${groups.map(itemCard).join("")}</div>`
        : `<div class="empty-state"><strong>没有符合条件的物料</strong><span>切换上方筛选或清空搜索。</span></div>`}
    `;
  }

  const query = state.query.trim();
  const groups = groupRooms().filter((group) => {
    if (query && !group.room.includes(query)) return false;
    return matchesFilter(group);
  });
  return `
    <div class="toolbar">
      <label class="search-field">
        ${icons.search}
        <span class="sr-only">搜索房号</span>
        <input id="main-search" type="search" inputmode="numeric" autocomplete="off" placeholder="搜索房号" value="${escapeHtml(state.query)}" />
      </label>
    </div>
    ${filterChips()}
    <div class="section-heading">
      <h2>房间核对</h2>
      <p>${groups.length} 间</p>
    </div>
    ${groups.length
      ? `<div class="list-stack room-grid">${groups.map(roomCard).join("")}</div>`
      : `<div class="empty-state"><strong>没有符合条件的房间</strong><span>切换上方筛选或清空搜索。</span></div>`}
  `;
}

function renderHome() {
  return `
    <div class="app-shell">
      ${topbar()}
      ${renderHero()}
      ${renderTabs()}
      <main id="main-content">${renderHomeBody()}</main>
      ${state.batch.lastAction ? renderUndoBar() : ""}
    </div>
  `;
}

function taskActions(task) {
  const current = taskState(task.key);
  const status = current.status;
  const noteButton = `<button class="btn btn-ghost btn-small" type="button" data-action="open-note" data-task-key="${escapeHtml(task.key)}">${icons.note}${current.note ? "修改备注" : "备注"}</button>`;

  if (status === "pending") {
    return `
      <div class="task-actions">
        <button class="btn btn-primary" type="button" data-action="mark-done" data-task-key="${escapeHtml(task.key)}">${icons.check}已补</button>
        <button class="btn btn-warning btn-small" type="button" data-action="open-exception" data-task-key="${escapeHtml(task.key)}">标记异常</button>
        ${noteButton}
      </div>
    `;
  }

  if (status === "done") {
    return `
      <div class="task-actions">
        <button class="btn btn-success" type="button" disabled>${icons.check}完成于 ${formatDateTime(current.updatedAt)}</button>
        <button class="btn btn-ghost btn-small" type="button" data-action="reset-task" data-task-key="${escapeHtml(task.key)}">撤销</button>
        ${noteButton}
      </div>
    `;
  }

  return `
    <div class="task-actions">
      <button class="btn btn-warning btn-small" type="button" data-action="open-exception" data-task-key="${escapeHtml(task.key)}">修改异常</button>
      <button class="btn btn-ghost btn-small" type="button" data-action="reset-task" data-task-key="${escapeHtml(task.key)}">撤销</button>
      ${noteButton}
    </div>
  `;
}

function renderTaskCard(task, mode) {
  const current = taskState(task.key);
  const extraClass = current.status === "done" ? "done" : current.status === "exception" ? "exception" : "";
  const title = mode === "item" ? `${escapeHtml(task.room)} 房` : escapeHtml(task.item);
  const meta = mode === "item"
    ? `应补 ${formatQuantity(task.quantity)} ${escapeHtml(task.unit)}`
    : `应补 ${formatQuantity(task.quantity)} ${escapeHtml(task.unit)}`;
  const updateMeta = current.updatedAt
    ? ` · ${escapeHtml(current.updatedBy || "其他设备")} ${formatDateTime(current.updatedAt)}`
    : "";

  return `
    <article class="task-card ${extraClass}">
      <div class="task-main">
        <div>
          <div class="task-title ${mode === "item" ? "task-room" : ""}">${title}</div>
          <div class="task-meta">${meta}${updateMeta}</div>
        </div>
        ${statusPill(current.status, current.exceptionType)}
      </div>
      ${current.note ? `<p class="task-note">${escapeHtml(current.note)}</p>` : ""}
      ${taskActions(task)}
    </article>
  `;
}

function renderItemDetail() {
  const group = groupItems().find((entry) => entry.name === state.selectedItem);
  if (!group) {
    state.view = "home";
    return renderHome();
  }
  const floorMap = new Map();
  for (const task of group.tasks) {
    if (!floorMap.has(task.floor)) floorMap.set(task.floor, []);
    floorMap.get(task.floor).push(task);
  }
  const floors = [...floorMap.entries()].sort((a, b) => a[0] - b[0]);
  return `
    <div class="app-shell detail-shell">
      ${topbar()}
      <main>
        <div class="back-row"><button class="back-button" type="button" data-action="go-home">${icons.back}返回</button></div>
        <p class="eyebrow" style="color:var(--brand-2)">按物料补货</p>
        <h1 class="detail-title">${escapeHtml(group.name)}</h1>
        <p class="detail-subtitle">共 ${formatQuantity(group.quantity)} ${escapeHtml(group.unit)}，送到 ${group.tasks.length} 个房间</p>
        <div class="detail-summary">
          <div class="summary-box"><b>${group.pending}</b><span>待补房间</span></div>
          <div class="summary-box"><b>${group.done}</b><span>正常完成</span></div>
          <div class="summary-box"><b>${group.exceptions}</b><span>异常</span></div>
        </div>
        ${floors.map(([floor, tasks]) => `
          <section class="floor-section">
            <div class="floor-heading"><span>${floor}F</span><span>${tasks.filter((task) => taskState(task.key).status === "pending").length} 间待补</span></div>
            <div class="list-stack">${tasks.map((task) => renderTaskCard(task, "item")).join("")}</div>
          </section>
        `).join("")}
        <div class="bottom-actions">
          <button class="btn btn-primary btn-block" type="button" data-action="next-item">${icons.check}下一项物料</button>
        </div>
      </main>
      ${state.batch.lastAction ? renderUndoBar() : ""}
    </div>
  `;
}

function renderRoomDetail() {
  const group = groupRooms().find((entry) => entry.room === state.selectedRoom);
  if (!group) {
    state.view = "home";
    return renderHome();
  }
  return `
    <div class="app-shell detail-shell">
      ${topbar()}
      <main>
        <div class="back-row"><button class="back-button" type="button" data-action="go-home">${icons.back}返回</button></div>
        <p class="eyebrow" style="color:var(--brand-2)">房间核对 · ${group.floor}F</p>
        <h1 class="detail-title task-room">${escapeHtml(group.room)} 房</h1>
        <p class="detail-subtitle">共 ${group.tasks.length} 项物料，补完或标为异常后自动完成</p>
        <div class="detail-summary">
          <div class="summary-box"><b>${group.pending}</b><span>待补项目</span></div>
          <div class="summary-box"><b>${group.done}</b><span>正常完成</span></div>
          <div class="summary-box"><b>${group.exceptions}</b><span>异常</span></div>
        </div>
        ${group.pending === 0
          ? `<div class="sync-note ${group.exceptions ? "warning" : ""}">${icons.info}<span>${group.exceptions ? `本房间已处理完毕，仍有 ${group.exceptions} 项缺货或损坏。` : "本房间所有物料已补齐。"}</span></div>`
          : ""}
        <div class="list-stack">${group.tasks.map((task) => renderTaskCard(task, "room")).join("")}</div>
        <div class="bottom-actions">
          <button class="btn btn-primary btn-block" type="button" data-action="next-room">下一间房</button>
        </div>
      </main>
      ${state.batch.lastAction ? renderUndoBar() : ""}
    </div>
  `;
}

function renderUndoBar() {
  const task = taskByKey(state.batch.lastAction?.key);
  if (!task) return "";
  return `
    <div class="undo-bar">
      <span>刚刚更新：${escapeHtml(state.view === "item" ? `${task.room} 房` : task.item)}</span>
      <button type="button" data-action="undo-last">撤销</button>
    </div>
  `;
}

function render() {
  const scrollY = window.scrollY;
  if (!state.batch) {
    app.innerHTML = renderWelcome();
  } else if (state.view === "item") {
    app.innerHTML = renderItemDetail();
  } else if (state.view === "room") {
    app.innerHTML = renderRoomDetail();
  } else {
    app.innerHTML = renderHome();
  }
  window.requestAnimationFrame(() => window.scrollTo(0, scrollY));
}

function renderMainContentOnly() {
  const container = document.getElementById("main-content");
  if (!container) {
    render();
    return;
  }
  const active = document.activeElement;
  const selectionStart = active?.id === "main-search" ? active.selectionStart : null;
  container.innerHTML = renderHomeBody();
  const nextInput = document.getElementById("main-search");
  if (nextInput) {
    nextInput.focus({ preventScroll: true });
    if (selectionStart !== null) nextInput.setSelectionRange(selectionStart, selectionStart);
  }
}

function dialogHeader(title, subtitle = "") {
  return `
    <div class="dialog-header">
      <div><h2>${title}</h2>${subtitle ? `<p>${subtitle}</p>` : ""}</div>
      <button class="dialog-close" type="button" data-dialog-close aria-label="关闭">×</button>
    </div>
  `;
}

function openDialog(html, onClose = null) {
  state.dialogOnClose = onClose;
  dialogContent.innerHTML = html;
  if (!dialog.open) dialog.showModal();
  window.setTimeout(() => {
    const focusable = dialog.querySelector("input:not(.sr-only), textarea, button");
    focusable?.focus();
  }, 0);
}

function closeDialog() {
  if (dialog.open) dialog.close();
  state.pendingDraft = null;
  const callback = state.dialogOnClose;
  state.dialogOnClose = null;
  callback?.();
}

function cloudSummaryHtml() {
  if (!state.cloudConfig) {
    return `
      <div class="sync-note warning">${icons.info}<span>当前是本地模式，只能在这台设备上保存进度。连接云端后，多台设备可实时共享勾选、异常和备注。</span></div>
      <button class="btn btn-primary btn-block" type="button" data-action="open-cloud-connection">配置云端同步</button>
    `;
  }
  if (!state.session) {
    return `
      <div class="sync-note">${icons.info}<span>云端项目已配置，但尚未登录。登录后才会开始实时同步。</span></div>
      <button class="btn btn-primary btn-block" type="button" data-action="open-cloud-login">登录云端账号</button>
    `;
  }
  return `
    <div class="sync-note">${icons.info}<span>已登录 ${escapeHtml(state.session.user.email || "云端账号")}，当前状态：${syncLabel()}${state.queueCount ? `，${state.queueCount} 条记录等待补传` : ""}。</span></div>
    <button class="btn btn-ghost btn-block" type="button" data-action="sign-out">退出云端账号</button>
  `;
}

function historyHtml() {
  if (!state.history.length) return `<p class="field-hint">还没有历史批次。</p>`;
  return `<div class="sheet-list">${state.history.map((batch) => {
    const stats = getStats(batch);
    return `
      <button class="sheet-row ${state.batch?.id === batch.id ? "current" : ""}" type="button" data-action="activate-batch" data-batch-id="${batch.id}">
        <span><strong>${formatDate(batch.batchDate)}</strong><span>${stats.roomCount} 房 · ${stats.processed}/${stats.taskCount} 项</span></span>
        <span>${state.batch?.id === batch.id ? "当前" : "打开"}</span>
      </button>
    `;
  }).join("")}</div>`;
}

function openBatchDialog() {
  openDialog(`
    ${dialogHeader("批次与同步", "管理云端连接、导入新清单和查看历史进度。")}
    <section>
      <div class="section-heading"><h3>多设备同步</h3></div>
      ${cloudSummaryHtml()}
    </section>
    <section>
      <div class="section-heading"><h3>当前批次</h3></div>
      ${state.batch ? `
        <div class="stat-grid">
          <div class="summary-box"><b>${formatDate(state.batch.batchDate, false)}</b><span>${escapeHtml(state.batch.batchDate.slice(0, 4))}年 · 补货日期</span></div>
          <div class="summary-box"><b>${getStats().processed}/${getStats().taskCount}</b><span>已处理 / 总任务</span></div>
        </div>
        <div class="form-grid">
          <button class="btn btn-primary btn-block" type="button" data-action="export-csv">导出进度 CSV</button>
          <label class="btn btn-block" for="batch-file-dialog">${icons.upload}导入另一批次</label>
          <input id="batch-file-dialog" class="sr-only" type="file" accept=".xlsx,.xls" data-file-role="dialog" />
        </div>
      ` : `<p class="field-hint">尚未导入批次。</p>`}
    </section>
    <section>
      <div class="section-heading"><h3>操作人名称</h3></div>
      <div class="field">
        <label for="operator-name">本机显示名称</label>
        <input id="operator-name" value="${escapeHtml(state.displayName)}" maxlength="20" autocomplete="name" />
        <p class="field-hint">同步备注和状态时，其他设备会看到这个名称。</p>
      </div>
      <button class="btn btn-block" type="button" data-action="save-operator-name">保存名称</button>
    </section>
    <section>
      <div class="section-heading"><h3>历史批次</h3><p>切换后进度自动保存</p></div>
      ${historyHtml()}
    </section>
  `);
}

function openCloudConnectionDialog(message = "") {
  openDialog(`
    ${dialogHeader("连接云端同步", "先创建一个 Supabase 免费项目，再填入项目地址和公开密钥。")}
    ${message ? `<div class="sync-note warning">${icons.info}<span>${escapeHtml(message)}</span></div>` : ""}
    <form id="cloud-config-form" class="form-grid">
      <div class="field">
        <label for="cloud-url">Project URL</label>
        <input id="cloud-url" type="url" inputmode="url" autocomplete="url" required placeholder="https://xxxx.supabase.co" value="${escapeHtml(state.cloudConfig?.url || "")}" />
      </div>
      <div class="field">
        <label for="cloud-key">Anon public key</label>
        <textarea id="cloud-key" autocomplete="off" spellcheck="false" required placeholder="粘贴 Supabase 的 anon public key">${escapeHtml(state.cloudConfig?.anonKey || "")}</textarea>
        <p class="field-hint">只能填写 anon public key。不要输入 service_role key。</p>
      </div>
      <div class="dialog-actions">
        <button class="btn btn-ghost" type="button" data-dialog-close>取消</button>
        <button class="btn btn-primary" type="submit">保存并检查</button>
      </div>
    </form>
  `);
}

function openCloudLoginDialog(message = "") {
  openDialog(`
    ${dialogHeader("登录共享账号", "所有需要协同的手机使用同一个 Supabase 账号登录。")}
    ${message ? `<div class="sync-note warning">${icons.info}<span>${escapeHtml(message)}</span></div>` : ""}
    <form id="cloud-login-form" class="form-grid">
      <div class="field">
        <label for="login-email">邮箱</label>
        <input id="login-email" type="email" inputmode="email" autocomplete="username" required placeholder="hotel@example.com" />
      </div>
      <div class="field">
        <label for="login-password">密码</label>
        <input id="login-password" type="password" autocomplete="current-password" required minlength="6" />
      </div>
      <div class="field">
        <label for="login-name">本机操作人名称</label>
        <input id="login-name" maxlength="20" required value="${escapeHtml(state.displayName)}" placeholder="例如：前台小王" />
      </div>
      <div class="dialog-actions">
        <button class="btn btn-ghost" type="button" data-dialog-close>稍后</button>
        <button class="btn btn-primary" type="submit">登录并同步</button>
      </div>
    </form>
  `);
}

function openImportPreview(result) {
  state.pendingDraft = result.draft;
  const existing = result.draft ? state.history.find((batch) => batch.id === result.draft.id) : null;
  if (!result.ok) {
    openDialog(`
      ${dialogHeader("清单未通过校验", `共发现 ${result.errorCount || result.errors.length} 个问题，请修正后重新导入。`)}
      <ul class="validation-list">${result.errors.map((error) => `<li>${escapeHtml(error)}</li>`).join("")}</ul>
      <div class="dialog-actions"><button class="btn" type="button" data-dialog-close>关闭</button></div>
    `);
    return;
  }

  const stats = existing ? getStats(existing) : {
    ...result.draft.stats,
    processed: 0,
  };
  openDialog(`
    ${dialogHeader(existing ? "恢复已有批次" : "确认导入清单", existing ? "相同数据已存在，将直接恢复上次进度。" : "请确认文件读取结果。")}
    <div class="stat-grid">
      <div class="summary-box"><b>${formatDate(result.draft.batchDate, false)}</b><span>${escapeHtml(result.draft.batchDate.slice(0, 4))}年 · 补货日期</span></div>
      <div class="summary-box"><b>${result.draft.stats.roomCount}</b><span>房间数</span></div>
      <div class="summary-box"><b>${result.draft.stats.itemCount}</b><span>物料种类</span></div>
      <div class="summary-box"><b>${result.draft.stats.taskCount}</b><span>房间—物料任务</span></div>
    </div>
    <div class="sync-note">${icons.info}<span>合计 ${formatQuantity(result.draft.stats.totalQuantity)} 件。${existing ? `该批次已处理 ${stats.processed}/${stats.taskCount} 项。` : "启用后，每次点按都会自动保存。"}</span></div>
    ${result.warnings.length ? `<div class="sync-note warning">${icons.info}<span>${result.warnings.map(escapeHtml).join("<br>")}</span></div>` : ""}
    <div class="dialog-actions">
      <button class="btn btn-ghost" type="button" data-dialog-close>取消</button>
      <button class="btn btn-primary" type="button" data-action="confirm-import">${existing ? "恢复本批次" : "启用本批次"}</button>
    </div>
  `);
}

function openExceptionDialog(task) {
  const current = taskState(task.key);
  openDialog(`
    ${dialogHeader("标记异常", `${task.room} 房 · ${task.item}`)}
    <form id="exception-form" class="form-grid" data-task-key="${escapeHtml(task.key)}">
      <div class="field">
        <span class="field-label">异常类型</span>
        <label class="sheet-row"><span><strong>缺货</strong><span>当前库存不足</span></span><input type="radio" name="exception-type" value="缺货" ${current.exceptionType === "缺货" || !current.exceptionType ? "checked" : ""} /></label>
        <label class="sheet-row"><span><strong>损坏</strong><span>设备或用品损坏</span></span><input type="radio" name="exception-type" value="损坏" ${current.exceptionType === "损坏" ? "checked" : ""} /></label>
        <label class="sheet-row"><span><strong>暂跳</strong><span>本次暂不处理</span></span><input type="radio" name="exception-type" value="暂跳" ${current.exceptionType === "暂跳" ? "checked" : ""} /></label>
      </div>
      <div class="field">
        <label for="exception-note">备注（可选）</label>
        <textarea id="exception-note" maxlength="500" placeholder="例如：仓库缺货，预计明天补齐">${escapeHtml(current.note || "")}</textarea>
        <p class="field-hint">备注会与异常状态一起同步到其他设备。</p>
      </div>
      <div class="dialog-actions">
        <button class="btn btn-ghost" type="button" data-dialog-close>取消</button>
        <button class="btn btn-warning" type="submit">保存异常</button>
      </div>
    </form>
  `);
}

function openNoteDialog(task) {
  const current = taskState(task.key);
  openDialog(`
    ${dialogHeader(current.note ? "修改备注" : "添加备注", `${task.room} 房 · ${task.item}`)}
    <form id="note-form" class="form-grid" data-task-key="${escapeHtml(task.key)}">
      <div class="field">
        <label for="note-content">备注内容</label>
        <textarea id="note-content" maxlength="500" autofocus placeholder="输入补货说明、库存位置或交接事项">${escapeHtml(current.note || "")}</textarea>
        <p class="field-hint">最多 500 字。清空内容并保存可删除备注。</p>
      </div>
      <div class="dialog-actions">
        <button class="btn btn-ghost" type="button" data-dialog-close>取消</button>
        <button class="btn btn-primary" type="submit">保存备注</button>
      </div>
    </form>
  `);
}

async function handleFile(file) {
  if (!file) return;
  setLoading(true, "正在读取补货清单…");
  try {
    const result = await parseReplenishmentWorkbook(file);
    setLoading(false);
    openImportPreview(result);
  } catch (error) {
    setLoading(false);
    openDialog(`
      ${dialogHeader("无法读取文件", "请确认文件是有效的 Excel 工作簿。")}
      <div class="sync-note warning">${icons.info}<span>${escapeHtml(error.message || "文件解析失败。")}</span></div>
      <div class="dialog-actions"><button class="btn" type="button" data-dialog-close>关闭</button></div>
    `);
  }
}

async function confirmImport() {
  const draft = state.pendingDraft;
  if (!draft) return;
  closeDialog();
  const existing = await getBatch(draft.id);
  const batch = existing || draft;
  await saveBatch(batch);
  await setMeta("activeBatchId", batch.id);
  state.batch = batch;
  state.history = await listBatches();
  state.view = "home";
  state.tab = "items";
  state.filter = "active";
  state.query = "";
  state.selectedItem = null;
  state.selectedRoom = null;
  render();
  showToast(existing ? "已恢复本批次进度" : "补货清单已导入");
  announce("补货清单已启用");
  connectCloudForBatch();
}

async function activateBatch(batchId) {
  const batch = await getBatch(batchId);
  if (!batch) return;
  closeDialog();
  state.batch = batch;
  state.view = "home";
  state.tab = "items";
  state.filter = "active";
  state.query = "";
  await setMeta("activeBatchId", batch.id);
  render();
  connectCloudForBatch();
}

function previousSnapshot(current) {
  return {
    status: current.status,
    exceptionType: current.exceptionType || "",
    note: current.note || "",
  };
}

async function applyTaskUpdate(task, fields, message) {
  const current = taskState(task.key);
  const previous = previousSnapshot(current);
  const next = {
    key: task.key,
    status: fields.status ?? current.status ?? "pending",
    exceptionType: fields.exceptionType ?? "",
    note: fields.note ?? current.note ?? "",
    updatedAt: new Date().toISOString(),
    updatedBy: state.displayName,
    deviceId: state.deviceId,
  };

  state.batch.states ||= {};
  state.batch.states[task.key] = next;
  state.batch.lastAction = {
    key: task.key,
    previous,
    appliedAt: next.updatedAt,
  };
  await saveBatch(state.batch);
  render();
  showToast(message);
  announce(message);
  syncTask(next);
}

async function syncTask(nextState) {
  if (!cloud.isConfigured()) {
    state.syncStatus = "local";
    return;
  }
  if (!state.session) {
    await queueTask(nextState);
    state.syncStatus = "signed_out";
    updateSyncIndicator();
    return;
  }

  state.syncStatus = "syncing";
  updateSyncIndicator();
  try {
    const cloudId = await cloud.uploadTask(state.batch, nextState);
    if (cloudId && state.batch.cloudId !== cloudId) {
      state.batch.cloudId = cloudId;
      await saveBatch(state.batch);
    }
    state.syncStatus = navigator.onLine ? "online" : "offline";
  } catch {
    await queueTask(nextState);
    state.syncStatus = "offline";
  }
  updateSyncIndicator();
}

async function queueTask(taskStateToQueue) {
  await enqueueOperation({
    type: "upsert_task",
    batchKey: state.batch.id,
    batch: {
      id: state.batch.id,
      batchDate: state.batch.batchDate,
      sourceName: state.batch.sourceName,
      tasks: state.batch.tasks,
    },
    state: taskStateToQueue,
  });
  state.queueCount = await getQueueCount();
}

async function syncBatchToCloud() {
  if (!cloud.isConfigured()) {
    state.syncStatus = "local";
    return;
  }
  if (!state.session) {
    state.syncStatus = "signed_out";
    return;
  }
  if (!state.batch) {
    state.syncStatus = navigator.onLine ? "online" : "offline";
    return;
  }
  if (!navigator.onLine) {
    state.syncStatus = "offline";
    updateSyncIndicator();
    return;
  }

  state.syncStatus = "syncing";
  updateSyncIndicator();
  try {
    state.batch.cloudId = await cloud.uploadBatch(state.batch);
    await cloud.flushOutbox((completed, total) => {
      showToast(`正在补传 ${completed}/${total} 条记录`);
    });
    const remoteRows = await cloud.fetchStates(state.batch.cloudId);
    mergeRemoteStates(mapRemoteStates(remoteRows));
    await saveBatch(state.batch);
    state.queueCount = await getQueueCount();
    await cloud.subscribeToBatch(
      state.batch,
      handleRemoteState,
      (status) => {
        state.syncStatus = status === "online" ? "online" : "offline";
        updateSyncIndicator();
      },
    );
    state.syncStatus = "online";
  } catch (error) {
    console.warn("Cloud sync failed", error);
    state.syncStatus = navigator.onLine ? "error" : "offline";
  }
  updateSyncIndicator();
  renderIfDialogClosed();
}

async function refreshRemoteBatches() {
  if (!cloud.isConfigured() || !state.session) return false;
  const rows = await cloud.listBatches();
  const localBatches = await listBatches();
  const localById = new Map(localBatches.map((batch) => [batch.id, batch]));
  let changed = false;

  for (const row of rows) {
    const existing = localById.get(row.batch_key);
    if (existing) {
      existing.cloudId = row.id;
      if (!existing.stats && Array.isArray(row.tasks)) existing.stats = statsFromTasks(row.tasks);
      await saveBatch(existing);
      changed = true;
      continue;
    }

    const tasks = Array.isArray(row.tasks) ? row.tasks : [];
    if (!tasks.length) continue;
    const importedBatch = {
      id: row.batch_key,
      batchDate: row.batch_date,
      sourceName: row.source_name || "",
      importedAt: row.created_at || new Date().toISOString(),
      tasks,
      states: {},
      lastAction: null,
      stats: statsFromTasks(tasks),
      cloudId: row.id,
    };
    await saveBatch(importedBatch);
    localById.set(importedBatch.id, importedBatch);
    changed = true;
  }

  if (rows[0] && !state.batch) {
    const latest = localById.get(rows[0].batch_key);
    if (latest) {
      state.batch = latest;
      await setMeta("activeBatchId", latest.id);
      state.view = "home";
    }
  }

  if (changed) state.history = await listBatches();
  return Boolean(rows[0]);
}

function mergeRemoteStates(remoteStates) {
  if (!state.batch) return;
  state.batch.states ||= {};
  for (const [key, remote] of Object.entries(remoteStates)) {
    const local = state.batch.states[key];
    const remoteTime = Date.parse(remote.updatedAt || 0);
    const localTime = Date.parse(local?.updatedAt || 0);
    if (!local || remoteTime >= localTime) {
      state.batch.states[key] = remote;
    }
  }
}

function handleRemoteState(remoteState) {
  if (!state.batch || !taskByKey(remoteState.key)) return;
  const local = taskState(remoteState.key);
  const remoteTime = Date.parse(remoteState.updatedAt || 0);
  const localTime = Date.parse(local.updatedAt || 0);
  if (remoteTime < localTime) return;
  state.batch.states ||= {};
  state.batch.states[remoteState.key] = remoteState;
  saveBatch(state.batch).catch(console.error);
  if (remoteState.deviceId !== state.deviceId) {
    showToast(`另一台设备更新了 ${taskByKey(remoteState.key).room} 房`);
  }
  renderIfDialogClosed();
}

function renderIfDialogClosed() {
  if (!dialog.open) render();
}

function updateSyncIndicator() {
  const subtitle = document.querySelector(".brand-subtitle");
  if (!subtitle) return;
  subtitle.innerHTML = `<span class="status-dot ${syncDotClass()}"></span>${syncLabel()}${state.queueCount ? ` · ${state.queueCount} 条待传` : ""}`;
  const buttonDots = document.querySelectorAll(".top-action .status-dot");
  buttonDots.forEach((dot) => {
    dot.className = `status-dot ${syncDotClass()}`;
  });
}

async function connectCloudForBatch() {
  if (!cloud.isConfigured() || state.cloudBusy) return;
  state.cloudBusy = true;
  try {
    const session = await cloud.getSession();
    state.session = session;
    if (session) {
      if (!state.batch) await refreshRemoteBatches();
      if (state.batch && !state.history.some((batch) => batch.id === state.batch.id)) {
        state.batch = await getBatch(state.batch.id) || state.batch;
      }
      if (state.batch) await syncBatchToCloud();
      else state.syncStatus = "online";
    }
    else state.syncStatus = "signed_out";
  } catch (error) {
    console.warn("Unable to read cloud session", error);
    state.syncStatus = "error";
  } finally {
    state.cloudBusy = false;
    updateSyncIndicator();
  }
}

async function setupCloud(config) {
  state.cloudConfig = config;
  await setMeta("cloudConfig", config);
  authCleanup?.();
  cloud.configure(config);
  authCleanup = cloud.onAuthStateChange(async (session) => {
    state.session = session;
    if (session) {
      await connectCloudForBatch();
      closeDialog();
      showToast("云端同步已连接");
    } else {
      state.syncStatus = state.cloudConfig ? "signed_out" : "local";
      updateSyncIndicator();
    }
  });
  await connectCloudForBatch();
  renderIfDialogClosed();
}

async function importFromDialog(file) {
  if (dialog.open) closeDialog();
  await handleFile(file);
}

function csvEscape(value) {
  const text = String(value ?? "");
  return `"${text.replaceAll('"', '""')}"`;
}

function exportCsv() {
  if (!state.batch) return;
  const rows = [
    ["批次日期", "房号", "楼层", "物品名称", "单位", "应补数量", "处理状态", "异常类型", "备注", "处理人", "处理时间"],
  ];
  for (const task of state.batch.tasks) {
    const current = taskState(task.key);
    const statusText = {
      pending: "待补",
      done: "已补",
      exception: "异常",
    }[current.status] || "待补";
    rows.push([
      state.batch.batchDate,
      task.room,
      `${task.floor}F`,
      task.item,
      task.unit,
      task.quantity,
      statusText,
      current.exceptionType || "",
      current.note || "",
      current.updatedBy || "",
      current.updatedAt ? new Date(current.updatedAt).toLocaleString("zh-CN", { hour12: false }) : "",
    ]);
  }
  const csv = `\uFEFF${rows.map((row) => row.map(csvEscape).join(",")).join("\r\n")}`;
  const url = URL.createObjectURL(new Blob([csv], { type: "text/csv;charset=utf-8" }));
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = `酒店补货记录_${state.batch.batchDate}.csv`;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  URL.revokeObjectURL(url);
  showToast("进度记录已导出");
}

function nextPendingItem() {
  const groups = groupItems().filter((group) => group.pending > 0);
  if (!groups.length) {
    state.view = "home";
    state.filter = "all";
    render();
    showToast("所有物料都已处理");
    return;
  }
  const index = groups.findIndex((group) => group.name === state.selectedItem);
  const next = groups[(index + 1) % groups.length];
  state.selectedItem = next.name;
  state.view = "item";
  render();
}

function nextPendingRoom() {
  const groups = groupRooms().filter((group) => group.pending > 0);
  if (!groups.length) {
    state.view = "home";
    state.tab = "rooms";
    state.filter = "all";
    render();
    showToast("所有房间都已处理");
    return;
  }
  const index = groups.findIndex((group) => group.room === state.selectedRoom);
  const next = groups[(index + 1) % groups.length];
  state.selectedRoom = next.room;
  state.view = "room";
  render();
}

async function undoLastAction() {
  if (!state.batch?.lastAction) return;
  const task = taskByKey(state.batch.lastAction.key);
  if (!task) return;
  const previous = state.batch.lastAction.previous;
  const current = taskState(task.key);
  const next = {
    ...current,
    status: previous.status || "pending",
    exceptionType: previous.exceptionType || "",
    note: previous.note || "",
    updatedAt: new Date().toISOString(),
    updatedBy: state.displayName,
    deviceId: state.deviceId,
  };
  state.batch.states[task.key] = next;
  state.batch.lastAction = null;
  await saveBatch(state.batch);
  render();
  showToast("已撤销上一步");
  syncTask(next);
}

async function executeAction(actionElement) {
  const { action } = actionElement.dataset;
  if (action === "switch-tab") {
    state.tab = actionElement.dataset.tab;
    state.query = "";
    state.filter = "active";
    render();
    return;
  }
  if (action === "set-filter") {
    state.filter = actionElement.dataset.filter;
    render();
    return;
  }
  if (action === "open-item") {
    state.selectedItem = actionElement.dataset.item;
    state.view = "item";
    render();
    return;
  }
  if (action === "open-room") {
    state.selectedRoom = actionElement.dataset.room;
    state.view = "room";
    render();
    return;
  }
  if (action === "go-home") {
    state.view = "home";
    render();
    return;
  }
  if (action === "mark-done") {
    const task = taskByKey(actionElement.dataset.taskKey);
    if (task) await applyTaskUpdate(task, { status: "done", exceptionType: "" }, `${task.room} 房 ${task.item} 已补`);
    return;
  }
  if (action === "reset-task") {
    const task = taskByKey(actionElement.dataset.taskKey);
    if (task) await applyTaskUpdate(task, { status: "pending", exceptionType: "" }, "已恢复为待补");
    return;
  }
  if (action === "open-exception") {
    const task = taskByKey(actionElement.dataset.taskKey);
    if (task) openExceptionDialog(task);
    return;
  }
  if (action === "open-note") {
    const task = taskByKey(actionElement.dataset.taskKey);
    if (task) openNoteDialog(task);
    return;
  }
  if (action === "undo-last") {
    await undoLastAction();
    return;
  }
  if (action === "next-item") {
    nextPendingItem();
    return;
  }
  if (action === "next-room") {
    nextPendingRoom();
    return;
  }
  if (action === "open-batch-dialog") {
    openBatchDialog();
    return;
  }
  if (action === "open-cloud-connection") {
    openCloudConnectionDialog();
    return;
  }
  if (action === "open-cloud-login") {
    openCloudLoginDialog();
    return;
  }
  if (action === "confirm-import") {
    await confirmImport();
    return;
  }
  if (action === "activate-batch") {
    await activateBatch(actionElement.dataset.batchId);
    return;
  }
  if (action === "export-csv") {
    exportCsv();
    return;
  }
  if (action === "save-operator-name") {
    const input = document.getElementById("operator-name");
    const displayName = input?.value.trim();
    if (!displayName) {
      showToast("请输入操作人名称");
      return;
    }
    state.displayName = displayName;
    localStorage.setItem("replenishment-display-name", displayName);
    showToast("操作人名称已保存");
    return;
  }
  if (action === "sign-out") {
    try {
      await cloud.signOut();
      state.session = null;
      state.syncStatus = "signed_out";
      closeDialog();
      render();
      showToast("已退出云端账号");
    } catch (error) {
      showToast(error.message || "退出失败");
    }
  }
}

document.addEventListener("click", async (event) => {
  if (event.target.closest("[data-dialog-close]")) {
    closeDialog();
    return;
  }
  const actionElement = event.target.closest("[data-action]");
  if (actionElement) await executeAction(actionElement);
});

document.addEventListener("input", (event) => {
  if (event.target.id !== "main-search") return;
  state.query = event.target.value;
  window.cancelAnimationFrame(searchRenderFrame);
  searchRenderFrame = window.requestAnimationFrame(renderMainContentOnly);
});

document.addEventListener("change", async (event) => {
  if (event.target.matches("[data-file-role]") && event.target.files?.[0]) {
    const file = event.target.files[0];
    if (event.target.dataset.fileRole === "dialog") {
      await importFromDialog(file);
    } else {
      await handleFile(file);
    }
  }
});

document.addEventListener("submit", async (event) => {
  event.preventDefault();
  const form = event.target;

  if (form.id === "exception-form") {
    const task = taskByKey(form.dataset.taskKey);
    if (!task) return;
    const exceptionType = new FormData(form).get("exception-type") || "缺货";
    const note = document.getElementById("exception-note")?.value.trim() || "";
    closeDialog();
    await applyTaskUpdate(task, { status: "exception", exceptionType, note }, `${task.room} 房已标记异常`);
    return;
  }

  if (form.id === "note-form") {
    const task = taskByKey(form.dataset.taskKey);
    if (!task) return;
    const note = document.getElementById("note-content")?.value.trim() || "";
    closeDialog();
    await applyTaskUpdate(task, { note }, note ? "备注已保存" : "备注已删除");
    return;
  }

  if (form.id === "cloud-config-form") {
    const url = document.getElementById("cloud-url").value.trim().replace(/\/+$/, "");
    const anonKey = document.getElementById("cloud-key").value.trim();
    if (!url.startsWith("https://") || !anonKey) {
      openCloudConnectionDialog("项目地址必须以 https:// 开头，并填写 anon public key。");
      return;
    }
    setLoading(true, "正在检查云端连接…");
    try {
      await setupCloud({ url, anonKey });
      setLoading(false);
      openCloudLoginDialog();
    } catch (error) {
      setLoading(false);
      openCloudConnectionDialog(error.message || "云端连接失败，请检查项目地址和密钥。");
    }
    return;
  }

  if (form.id === "cloud-login-form") {
    const email = document.getElementById("login-email").value.trim();
    const password = document.getElementById("login-password").value;
    const displayName = document.getElementById("login-name").value.trim();
    state.displayName = displayName || "补货员";
    localStorage.setItem("replenishment-display-name", state.displayName);
    setLoading(true, "正在登录云端…");
    try {
      await cloud.signIn(email, password);
      setLoading(false);
      closeDialog();
      await connectCloudForBatch();
      render();
      showToast("登录成功，正在同步");
    } catch (error) {
      setLoading(false);
      openCloudLoginDialog(error.message || "登录失败，请检查邮箱和密码。");
    }
  }
});

window.addEventListener("online", async () => {
  if (state.session) await connectCloudForBatch();
  updateSyncIndicator();
});

window.addEventListener("offline", () => {
  if (state.cloudConfig) {
    state.syncStatus = "offline";
    updateSyncIndicator();
  }
});

document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "visible" && state.session) {
    connectCloudForBatch();
  }
});

dialog.addEventListener("close", () => {
  const callback = state.dialogOnClose;
  state.dialogOnClose = null;
  callback?.();
});

async function setupDragAndDrop() {
  document.addEventListener("dragover", (event) => {
    const zone = event.target.closest("#drop-zone");
    if (!zone) return;
    event.preventDefault();
    zone.classList.add("dragging");
  });
  document.addEventListener("dragleave", (event) => {
    const zone = event.target.closest("#drop-zone");
    if (!zone) return;
    zone.classList.remove("dragging");
  });
  document.addEventListener("drop", async (event) => {
    const zone = event.target.closest("#drop-zone");
    if (!zone) return;
    event.preventDefault();
    zone.classList.remove("dragging");
    const file = event.dataTransfer?.files?.[0];
    if (file) await handleFile(file);
  });
}

async function initialize() {
  state.deviceId = getDeviceId();
  state.displayName = getDisplayName();
  const builtInConfig = window.REPLENISHMENT_CONFIG;
  const runtimeConfig = builtInConfig?.supabaseUrl && builtInConfig?.supabaseAnonKey
    ? { url: builtInConfig.supabaseUrl, anonKey: builtInConfig.supabaseAnonKey }
    : null;
  state.cloudConfig = (await getMeta("cloudConfig")) || runtimeConfig;
  state.queueCount = await getQueueCount();
  state.history = await listBatches();
  const activeBatchId = await getMeta("activeBatchId");
  state.batch = (await getBatch(activeBatchId)) || state.history[0] || null;

  if (state.cloudConfig) {
    cloud.configure(state.cloudConfig);
    authCleanup = cloud.onAuthStateChange(async (session) => {
      state.session = session;
      if (session) await connectCloudForBatch();
      else {
        state.syncStatus = "signed_out";
        updateSyncIndicator();
      }
    });
    try {
      const session = await cloud.getSession();
      state.session = session;
    } catch {
      state.session = null;
    }
  }

  render();
  await setupDragAndDrop();

  if (state.cloudConfig && state.session) {
    connectCloudForBatch();
  } else if (state.cloudConfig) {
    state.syncStatus = "signed_out";
    updateSyncIndicator();
  }

  if ("serviceWorker" in navigator) {
    navigator.serviceWorker.register("./service-worker.js").catch((error) => {
      console.warn("Service worker registration failed", error);
    });
  }
}

initialize().catch((error) => {
  console.error(error);
  app.innerHTML = `
    <div class="app-shell">
      <div class="welcome-card">
        <h1>页面无法启动</h1>
        <p>${escapeHtml(error.message || "请刷新页面后重试。")}</p>
        <button class="btn btn-primary btn-block" type="button" onclick="location.reload()">重新加载</button>
      </div>
    </div>
  `;
});
