const currentSort = { column: null, order: "desc" };
let confirmCallback = null;
let realtimeConfig = null;
let lastRelevantSignature = null;
let snapshotTimer = null;
let liveBannerTimer = null;
window.pageRefreshHandler = null;

function numberFormat(value, decimals = 0) {
  const num = Number(value || 0);
  return num.toLocaleString("id-ID", {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

function currency(value) {
  return `Rp ${numberFormat(value || 0, 0)}`;
}

function shortCurrency(value) {
  const num = Number(value || 0);
  if (Math.abs(num) >= 1_000_000_000) return `Rp ${(num / 1_000_000_000).toFixed(1)} M`;
  if (Math.abs(num) >= 1_000_000) return `Rp ${(num / 1_000_000).toFixed(1)} jt`;
  return `Rp ${numberFormat(num, 0)}`;
}

function escapeHtml(value) {
  return String(value ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function getQueryParam(name, fallback = "") {
  const url = new URL(window.location.href);
  const value = url.searchParams.get(name);
  return value === null || value === "" ? fallback : value;
}

function setQueryParam(name, value) {
  const url = new URL(window.location.href);
  if (!value || value === "all") {
    url.searchParams.delete(name);
  } else {
    url.searchParams.set(name, value);
  }
  window.history.replaceState({}, "", url);
}

function syncSelectValue(selectId, value, fallback = "all") {
  const select = document.getElementById(selectId);
  if (!select) return;
  const hasOption = [...select.options].some(option => option.value === value);
  select.value = hasOption ? value : fallback;
}

function countByProject(rows, key = "project_code") {
  const counts = {};
  (rows || []).forEach(row => {
    const code = String(row?.[key] || "").trim();
    if (!code) return;
    counts[code] = (counts[code] || 0) + 1;
  });
  return counts;
}

function renderProjectExplorer(containerId, projects, activeProject, onSelect, config = {}) {
  const container = document.getElementById(containerId);
  if (!container) return;
  const list = Array.isArray(projects) ? projects.filter(project => project?.project_code) : [];
  const allLabel = config.allLabel || "Semua Project";
  const emptyMessage = config.emptyMessage || "Belum ada project yang tersedia.";
  const countMap = config.countMap || {};
  const countSuffix = config.countSuffix || "data";
  const showCounts = Object.keys(countMap).length > 0;

  if (!list.length) {
    container.innerHTML = `<div class="project-browser-empty">${escapeHtml(emptyMessage)}</div>`;
    return;
  }

  const cards = [
    {
      project_code: "all",
      project_name: allLabel,
      status: "",
      count: Object.values(countMap).reduce((total, value) => total + Number(value || 0), 0),
    },
    ...list.map(project => ({
      ...project,
      count: countMap[project.project_code] || 0,
    })),
  ];

  container.innerHTML = cards.map(project => {
    const code = project.project_code || "all";
    const isActive = code === (activeProject || "all");
    const title = code === "all" ? allLabel : project.project_name || project.project_code;
    const meta = code === "all"
      ? "Lihat semua project sekaligus"
      : `${project.project_code}${project.status ? ` • ${project.status}` : ""}`;
    return `
      <button
        class="project-pill-card ${isActive ? "active" : ""}"
        type="button"
        data-project="${escapeHtml(code)}"
        aria-pressed="${isActive ? "true" : "false"}"
      >
        <span class="project-pill-title">${escapeHtml(title)}</span>
        <span class="project-pill-meta">${escapeHtml(meta)}</span>
        ${showCounts ? `<span class="project-pill-count">${escapeHtml(`${numberFormat(project.count || 0)} ${countSuffix}`)}</span>` : ``}
      </button>
    `;
  }).join("");

  container.querySelectorAll("[data-project]").forEach(button => {
    button.addEventListener("click", () => onSelect(button.dataset.project || "all"));
  });
}

function statusBadge(value) {
  const status = String(value || "-");
  const map = {
    "Draft": "slate",
    "Issued": "blue",
    "Partial Delivery": "amber",
    "Completed": "green",
    "Cancelled": "red",
    "Scheduled": "slate",
    "On Delivery": "blue",
    "Delivered": "green",
    "Delayed": "red",
    "IN": "green",
    "OUT": "red",
    "ADJUSTMENT": "blue",
    "RETURN": "amber",
    "Active": "green",
    "On Hold": "amber",
    "Below Minimum": "red",
    "Stock OK": "green",
    "Overdue": "red",
    "Expected today": "amber",
    "ETA within 7 days": "blue",
    "ETA within 14 days": "slate",
    "ETA beyond 14 days": "slate",
    "Delivery date not set": "slate",
    "Delivery date format invalid": "red",
    "Available": "green",
    "Not Available": "slate",
  };
  const tone = map[status] || "slate";
  return `<span class="status-badge ${tone}">${escapeHtml(status)}</span>`;
}

function toast(message, type = "success") {
  const container = document.getElementById("toast-container");
  const el = document.createElement("div");
  el.className = `toast ${type}`;
  el.textContent = message;
  container.appendChild(el);
  setTimeout(() => {
    el.remove();
  }, 3200);
}

function showUpdateBanner(message = "New changes have been loaded.") {
  const banner = document.getElementById("live-update-banner");
  const text = document.getElementById("live-update-text");
  if (!banner || !text) return;
  text.textContent = message;
  banner.hidden = false;
  banner.setAttribute("aria-hidden", "false");
  banner.classList.remove("hidden");
  clearTimeout(liveBannerTimer);
  liveBannerTimer = setTimeout(() => {
    banner.classList.add("hidden");
    banner.hidden = true;
    banner.setAttribute("aria-hidden", "true");
  }, 2800);
}

function openConfirm(cb) {
  confirmCallback = cb;
  const dialog = document.getElementById("confirm-dialog");
  dialog.hidden = false;
  dialog.setAttribute("aria-hidden", "false");
  dialog.classList.remove("hidden");
}

function closeConfirm() {
  const dialog = document.getElementById("confirm-dialog");
  dialog.classList.add("hidden");
  dialog.hidden = true;
  dialog.setAttribute("aria-hidden", "true");
  confirmCallback = null;
}

document.addEventListener("click", event => {
  if (event.target.id === "confirm-ok-btn" && confirmCallback) {
    confirmCallback();
    closeConfirm();
  }
  if (event.target.id === "confirm-dialog") {
    closeConfirm();
  }
});

document.addEventListener("keydown", event => {
  if (event.key === "Escape") {
    closeConfirm();
  }
});

function sortTableColumn(column, callback) {
  if (currentSort.column === column) {
    currentSort.order = currentSort.order === "asc" ? "desc" : "asc";
  } else {
    currentSort.column = column;
    currentSort.order = "asc";
  }
  callback();
}

function updateLiveClock() {
  const now = new Date();
  const time = now.toLocaleTimeString(undefined, { hour: "2-digit", minute: "2-digit", second: "2-digit" });
  const date = now.toLocaleDateString(undefined, {
    weekday: "long",
    day: "2-digit",
    month: "long",
    year: "numeric",
  });
  const tz = Intl.DateTimeFormat().resolvedOptions().timeZone;
  const offsetMinutes = -now.getTimezoneOffset();
  const sign = offsetMinutes >= 0 ? "+" : "-";
  const absOffset = Math.abs(offsetMinutes);
  const hours = String(Math.floor(absOffset / 60)).padStart(2, "0");
  const minutes = String(absOffset % 60).padStart(2, "0");
  const zoneLabel = `${tz} | UTC${sign}${hours}:${minutes}`;

  const sidebarClock = document.getElementById("sidebar-clock");
  const sidebarDate = document.getElementById("sidebar-date");
  const sidebarZone = document.getElementById("sidebar-zone");
  const topClock = document.getElementById("topbar-clock");
  const topDate = document.getElementById("topbar-date");
  const topZone = document.getElementById("topbar-zone");

  if (sidebarClock) sidebarClock.textContent = time;
  if (sidebarDate) sidebarDate.textContent = date;
  if (sidebarZone) sidebarZone.textContent = zoneLabel;
  if (topClock) topClock.textContent = time;
  if (topDate) topDate.textContent = date;
  if (topZone) topZone.textContent = zoneLabel;
}

updateLiveClock();
setInterval(updateLiveClock, 1000);

function setLastSyncLabel(message) {
  const el = document.getElementById("last-sync-label");
  if (el) el.textContent = message;
}

function buildRelevantSignature(snapshot, keys) {
  if (!snapshot || !snapshot.signatures) return "";
  return keys.map(key => snapshot.signatures[key] || "").join("||");
}

async function fetchSystemSnapshot() {
  const response = await fetch("/api/system/snapshot", { cache: "no-store" });
  return response.json();
}

function registerRealtimePage(keys, loader, intervalMs = 8000) {
  realtimeConfig = { keys, loader, intervalMs };
  if (snapshotTimer) {
    clearInterval(snapshotTimer);
  }

  fetchSystemSnapshot()
    .then(snapshot => {
      lastRelevantSignature = buildRelevantSignature(snapshot, keys);
      setLastSyncLabel(`Last check ${new Date().toLocaleTimeString()}`);
    })
    .catch(() => {
      setLastSyncLabel("Snapshot unavailable");
    });

  snapshotTimer = setInterval(async () => {
    try {
      const snapshot = await fetchSystemSnapshot();
      const nextSignature = buildRelevantSignature(snapshot, keys);
      const editing = document.querySelector(".row-editing");
      if (lastRelevantSignature === null) {
        lastRelevantSignature = nextSignature;
      } else if (nextSignature !== lastRelevantSignature) {
        if (editing) {
          setLastSyncLabel("Change detected, sync paused while editing");
          return;
        }
        lastRelevantSignature = nextSignature;
        await loader();
        showUpdateBanner("New data from the latest records has been loaded.");
      }
      setLastSyncLabel(`Last check ${new Date().toLocaleTimeString()}`);
    } catch (error) {
      setLastSyncLabel("Sync paused");
    }
  }, intervalMs);
}

async function refreshCurrentView() {
  const refreshButton = document.querySelector(".btn-refresh");
  if (refreshButton) refreshButton.disabled = true;
  try {
    if (typeof window.pageRefreshHandler === "function") {
      await window.pageRefreshHandler();
      setLastSyncLabel(`Refreshed ${new Date().toLocaleTimeString()}`);
      showUpdateBanner("Current page has been refreshed.");
      toast("View refreshed successfully.", "success");
      return;
    }
    window.location.reload();
  } catch (error) {
    toast(error?.message || "Failed to refresh this page.", "error");
  } finally {
    if (refreshButton) refreshButton.disabled = false;
  }
}
