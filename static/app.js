const POLL_INTERVAL_MS = 5000;
const COLUMNS = ["docket_number", "client_name", "direction", "parcel_type", "date", "exam_name"];

let currentDockets = [];
let sortKey = "date";
let sortAsc = false;

const tbody = document.getElementById("dockets-body");
const emptyState = document.getElementById("empty-state");
const searchInput = document.getElementById("search");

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
    for (const key of COLUMNS) {
      const td = document.createElement("td");
      td.textContent = docket[key] ?? "";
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
}

async function fetchDockets() {
  try {
    const response = await fetch("/api/dockets");
    if (!response.ok) return;
    currentDockets = await response.json();
    render();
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

fetchDockets();
setInterval(fetchDockets, POLL_INTERVAL_MS);
