const POLL_INTERVAL_MS = 5000;
const COLUMNS = ["docket_number", "client_name", "direction", "parcel_type", "date", "exam_name"];
const DIRECTION_LABELS = { sent: "Sent", received: "Received" };

let currentDockets = [];
let previousDocketIds = new Set();
let sortKey = "date";
let sortAsc = false;
let lastUpdatedAt = null;

const tbody = document.getElementById("dockets-body");
const emptyState = document.getElementById("empty-state");
const searchInput = document.getElementById("search");
const lastUpdatedEl = document.getElementById("last-updated");

function badgeSpan(value, kind) {
  const span = document.createElement("span");
  const normalized = String(value ?? "").toLowerCase();
  span.className = `badge badge-${kind}-${normalized || "unknown"}`;
  span.textContent = kind === "direction" ? (DIRECTION_LABELS[normalized] ?? value ?? "") : (value ?? "");
  return span;
}

function render() {
  const query = searchInput.value.trim().toLowerCase();

  let rows = currentDockets.filter((docket) =>
    COLUMNS.some((key) => String(docket[key] ?? "").toLowerCase().includes(query))
  );

  rows.sort((a, b) => {
    const left = String(a[sortKey] ?? "");
    const right = String(b[sortKey] ?? "");
    const cmp = left.localeCompare(right);
    return sortAsc ? cmp : -cmp;
  });

  tbody.innerHTML = "";
  for (const docket of rows) {
    const tr = document.createElement("tr");
    if (docket.id != null && !previousDocketIds.has(docket.id)) {
      tr.classList.add("row-new");
    }
    for (const key of COLUMNS) {
      const td = document.createElement("td");
      if (key === "direction") {
        td.appendChild(badgeSpan(docket[key], "direction"));
      } else if (key === "parcel_type") {
        td.appendChild(badgeSpan(docket[key], "parcel"));
      } else {
        td.textContent = docket[key] ?? "";
      }
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }

  if (currentDockets.length === 0) {
    emptyState.textContent = "No dockets yet. Waiting for new emails...";
    emptyState.hidden = false;
  } else if (rows.length === 0) {
    emptyState.textContent = "No dockets match your search.";
    emptyState.hidden = false;
  } else {
    emptyState.hidden = true;
  }

  renderStats();
}

function todayIso() {
  const now = new Date();
  const yyyy = now.getFullYear();
  const mm = String(now.getMonth() + 1).padStart(2, "0");
  const dd = String(now.getDate()).padStart(2, "0");
  return `${yyyy}-${mm}-${dd}`;
}

function renderStats() {
  const today = todayIso();
  const total = currentDockets.length;
  const sentToday = currentDockets.filter((d) => d.direction === "sent" && d.date === today).length;
  const receivedToday = currentDockets.filter((d) => d.direction === "received" && d.date === today).length;
  const hddCount = currentDockets.filter((d) => (d.parcel_type ?? "").toLowerCase() === "hdd").length;
  const docCount = currentDockets.filter((d) => (d.parcel_type ?? "").toLowerCase() === "documents").length;

  document.getElementById("stat-total").textContent = total;
  document.getElementById("stat-sent-today").textContent = sentToday;
  document.getElementById("stat-received-today").textContent = receivedToday;
  document.getElementById("stat-hdd-doc").textContent = `${hddCount} / ${docCount}`;
}

function updateLastUpdatedLabel() {
  if (lastUpdatedAt === null) {
    lastUpdatedEl.textContent = "Waiting for first update...";
    return;
  }
  const seconds = Math.max(0, Math.round((Date.now() - lastUpdatedAt) / 1000));
  lastUpdatedEl.textContent = seconds <= 1 ? "Updated just now" : `Updated ${seconds}s ago`;
}

async function fetchDockets() {
  try {
    const response = await fetch("/api/dockets");
    if (!response.ok) return;
    currentDockets = await response.json();
    render();
    previousDocketIds = new Set(currentDockets.map((d) => d.id));
    lastUpdatedAt = Date.now();
    updateLastUpdatedLabel();
  } catch (err) {
    console.error("Failed to fetch dockets", err);
  }
}

document.querySelectorAll("th[data-key]").forEach((th) => {
  th.addEventListener("click", () => {
    const key = th.dataset.key;
    if (sortKey === key) {
      sortAsc = !sortAsc;
    } else {
      sortKey = key;
      sortAsc = true;
    }
    render();
  });
});

searchInput.addEventListener("input", render);
setInterval(updateLastUpdatedLabel, 1000);

fetchDockets();
setInterval(fetchDockets, POLL_INTERVAL_MS);

// --- Login (cosmetic only) ---
// This gates the portal's *view* for the demo; it is not real authentication.
// The API underneath remains unprotected, same as the rest of this prototype.
const LOGIN_STORAGE_KEY = "docketPortalUserName";
const loginOverlay = document.getElementById("login-overlay");
const loginForm = document.getElementById("login-form");
const appRoot = document.getElementById("app");
const userBadge = document.getElementById("user-badge");

function showApp(name) {
  loginOverlay.hidden = true;
  appRoot.hidden = false;
  userBadge.textContent = `Logged in as ${name} · Admin`;
}

const savedName = sessionStorage.getItem(LOGIN_STORAGE_KEY);
if (savedName) {
  showApp(savedName);
}

loginForm.addEventListener("submit", (event) => {
  event.preventDefault();
  const name = document.getElementById("login-name").value.trim() || "Guest";
  sessionStorage.setItem(LOGIN_STORAGE_KEY, name);
  showApp(name);
});

// --- Theme toggle (persisted across visits, unlike the login) ---
const THEME_STORAGE_KEY = "docketPortalTheme";
const themeToggle = document.getElementById("theme-toggle");

function applyTheme(theme) {
  if (theme === "dark") {
    document.documentElement.setAttribute("data-theme", "dark");
    themeToggle.textContent = "☀️";
  } else {
    document.documentElement.removeAttribute("data-theme");
    themeToggle.textContent = "🌙";
  }
}

applyTheme(localStorage.getItem(THEME_STORAGE_KEY) || "light");

themeToggle.addEventListener("click", () => {
  const next = document.documentElement.getAttribute("data-theme") === "dark" ? "light" : "dark";
  localStorage.setItem(THEME_STORAGE_KEY, next);
  applyTheme(next);
});
