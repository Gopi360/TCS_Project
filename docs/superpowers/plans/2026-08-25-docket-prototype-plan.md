# Docket Tracking Prototype Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a working prototype that watches an Outlook inbox for docket-related emails, extracts docket details, stores them in SQLite, and shows them live in a responsive read-only web portal with CSV export — demo-ready for the manager pitch.

**Architecture:** Four independently-testable Python modules under `app/` (classifier, extractor, db, watcher) plus a FastAPI app (`app/main.py`) that serves both a JSON API and a static HTML/CSS/JS portal. The Outlook watcher runs as a separate long-lived process (COM/MAPI polling, no UI simulation) that writes into the same SQLite file the API reads from. The browser polls the API every few seconds so new dockets appear automatically during the live demo.

**Tech Stack:** Python 3, FastAPI, Uvicorn, SQLite (stdlib `sqlite3`), pywin32 (Outlook COM), plain HTML/CSS/JS (no frontend framework), pytest + httpx (TestClient) for automated tests.

**Spec:** `docs/superpowers/specs/2026-08-24-docket-prototype-design.md`

## Global Constraints

- No UI-click automation for Outlook — COM/MAPI only (pywin32), never simulated clicks/keystrokes (spec §3, §"Key constraints").
- Watcher never sends, replies to, or modifies mail — read-only with respect to Outlook (spec §3).
- Watcher must never reprocess the same email twice — track by EntryID (spec §3).
- Poll interval must be configurable; default ~15s for the live demo, dial-able to ~15min for realistic day-to-day use (spec §3).
- Classifier: match requires a docket-shaped token AND at least one contextual keyword (docket/parcel/HDD/exam/shipment); non-matching mail is skipped silently — not stored, not shown, no error raised (spec §3).
- Data model is exactly the one-table `dockets` schema in spec §4 — no status/lifecycle field, no client/user table, no auth.
- No auth/login, no add/edit/delete through the UI, no PostgreSQL/Docker/CI — SQLite + plain HTML/CSS/JS only (spec §2, §6).
- Frontend is a single responsive page (mobile/tablet/desktop), no framework, sortable/searchable table, Export button, live-updating via browser polling (spec §6).
- Extraction uses labeled-line regex/template matching against the drafted sample email in spec §5, kept as its own module isolated from classification/storage so the real format can be swapped in later.
- Per the user's global dev profile (`~/.claude/CLAUDE.md`): work happens on a feature branch, never directly on `main`; every external/API call (here: the Outlook COM calls in the watcher) gets try/except; commits use conventional prefixes (`feat:`, `test:`, `docs:`) at natural per-task checkpoints — both already reflected in this plan's task steps.

---

## File Structure

```
E:\TCS PROJECT\
  requirements.txt
  README.md                    # how to run the prototype for the demo (Task 7)
  app\
    __init__.py
    config.py                  # DB path, poll interval, classifier patterns
    db.py                      # SQLite schema + insert/list functions
    classifier.py               # classify_email()
    extractor.py                # extract_fields()
    main.py                     # FastAPI app: API endpoints + static mount
    watcher.py                  # Outlook COM polling loop
  static\
    index.html
    style.css
    app.js
  tests\
    __init__.py
    conftest.py
    test_db.py
    test_classifier.py
    test_extractor.py
    test_api.py
```

- `config.py` centralizes the values other modules must agree on (DB path, poll interval, docket token pattern, keyword list) so tests can monkeypatch them without touching module internals.
- `db.py`, `classifier.py`, `extractor.py` have zero dependencies on each other or on FastAPI/Outlook — each is independently unit-testable per spec §7.
- `watcher.py` is the only module that imports `win32com` — keeps the COM dependency isolated so the rest of the app can be tested on any machine.

---

### Task 1: Project scaffolding, config, and SQLite storage module

**Files:**
- Create: `requirements.txt`
- Create: `app/__init__.py`
- Create: `app/config.py`
- Create: `app/db.py`
- Test: `tests/__init__.py`
- Test: `tests/test_db.py`

**Interfaces:**
- Produces: `config.DB_PATH` (pathlib.Path), `config.POLL_INTERVAL_SECONDS` (int), `config.DOCKET_TOKEN_PATTERN` (str regex), `config.CONTEXT_KEYWORDS` (tuple[str])
- Produces: `db.init_db(db_path=None) -> None`, `db.get_connection(db_path=None) -> sqlite3.Connection`, `db.insert_docket(fields: dict, db_path=None) -> int`, `db.list_dockets(db_path=None) -> list[dict]`

- [x] **Step 1: Create the project skeleton and requirements file**

Create `requirements.txt`:

```
fastapi
uvicorn[standard]
pywin32
pytest
httpx
```

Create empty `app/__init__.py` and empty `tests/__init__.py`.

Install dependencies:

Run: `pip install -r requirements.txt`

- [x] **Step 2: Write `app/config.py`**

```python
from pathlib import Path

DB_PATH = Path(__file__).resolve().parent.parent / "dockets.db"

# Demo speed; dial back to 900 (~15 min) for realistic day-to-day polling.
POLL_INTERVAL_SECONDS = 15

# Matches docket-shaped tokens like "DKT-2026-00456".
DOCKET_TOKEN_PATTERN = r"\bDKT-\d{4}-\d{5}\b"

CONTEXT_KEYWORDS = ("docket", "parcel", "hdd", "exam", "shipment")
```

- [x] **Step 3: Write the failing test for `db.init_db`**

Create `tests/test_db.py`:

```python
from app import db


def test_init_db_creates_dockets_table(tmp_path):
    db_path = tmp_path / "test.db"

    db.init_db(db_path)

    conn = db.get_connection(db_path)
    cursor = conn.execute(
        "SELECT name FROM sqlite_master WHERE type='table' AND name='dockets'"
    )
    assert cursor.fetchone() is not None
    conn.close()
```

- [x] **Step 4: Run test to verify it fails**

Run: `pytest tests/test_db.py -v`
Expected: FAIL with `ModuleNotFoundError` or `AttributeError` (no `db` module / no `init_db` yet).

- [x] **Step 5: Write `app/db.py`**

```python
import sqlite3

from . import config

SCHEMA = """
CREATE TABLE IF NOT EXISTS dockets (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    docket_number TEXT NOT NULL,
    client_name TEXT,
    direction TEXT,
    parcel_type TEXT,
    date TEXT,
    exam_name TEXT,
    source_email_subject TEXT,
    received_at TEXT NOT NULL
)
"""


def _resolve_path(db_path):
    return db_path or config.DB_PATH


def init_db(db_path=None):
    conn = sqlite3.connect(_resolve_path(db_path))
    conn.execute("PRAGMA journal_mode=WAL")
    conn.execute(SCHEMA)
    conn.commit()
    conn.close()


def get_connection(db_path=None):
    conn = sqlite3.connect(_resolve_path(db_path))
    conn.row_factory = sqlite3.Row
    return conn


def insert_docket(fields: dict, db_path=None) -> int:
    conn = get_connection(db_path)
    cursor = conn.execute(
        """
        INSERT INTO dockets
            (docket_number, client_name, direction, parcel_type, date,
             exam_name, source_email_subject, received_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            fields.get("docket_number"),
            fields.get("client_name"),
            fields.get("direction"),
            fields.get("parcel_type"),
            fields.get("date"),
            fields.get("exam_name"),
            fields.get("source_email_subject"),
            fields.get("received_at"),
        ),
    )
    conn.commit()
    new_id = cursor.lastrowid
    conn.close()
    return new_id


def list_dockets(db_path=None) -> list:
    conn = get_connection(db_path)
    rows = conn.execute(
        "SELECT * FROM dockets ORDER BY received_at DESC"
    ).fetchall()
    conn.close()
    return [dict(row) for row in rows]
```

- [x] **Step 6: Run test to verify it passes**

Run: `pytest tests/test_db.py -v`
Expected: PASS

- [x] **Step 7: Write and run the insert/list roundtrip test**

Add to `tests/test_db.py`:

```python
def test_insert_and_list_docket(tmp_path):
    db_path = tmp_path / "test.db"
    db.init_db(db_path)
    fields = {
        "docket_number": "DKT-2026-00456",
        "client_name": "ABC Testing Services",
        "direction": "sent",
        "parcel_type": "HDD",
        "date": "2026-08-24",
        "exam_name": "B.Tech CSE Semester Exam",
        "source_email_subject": "Docket Confirmation \u2013 DKT-2026-00456",
        "received_at": "2026-08-25T09:00:00",
    }

    new_id = db.insert_docket(fields, db_path)

    assert new_id == 1
    rows = db.list_dockets(db_path)
    assert len(rows) == 1
    assert rows[0]["docket_number"] == "DKT-2026-00456"
    assert rows[0]["client_name"] == "ABC Testing Services"
    assert rows[0]["direction"] == "sent"
```

Run: `pytest tests/test_db.py -v`
Expected: PASS (both tests)

- [x] **Step 8: Commit**

```bash
git add requirements.txt app/__init__.py app/config.py app/db.py tests/__init__.py tests/test_db.py
git commit -m "feat: add config and SQLite storage module for docket prototype"
```

---

### Task 2: Classifier module

**Files:**
- Create: `app/classifier.py`
- Test: `tests/test_classifier.py`

**Interfaces:**
- Consumes: `config.DOCKET_TOKEN_PATTERN`, `config.CONTEXT_KEYWORDS`
- Produces: `classifier.classify_email(subject: str, body: str) -> bool`

- [x] **Step 1: Write the failing tests**

Create `tests/test_classifier.py`:

```python
from app.classifier import classify_email

SAMPLE_SUBJECT = "Docket Confirmation \u2013 DKT-2026-00456"
SAMPLE_BODY = """This is to confirm dispatch of the following parcel:
Docket Number: DKT-2026-00456
Exam: B.Tech CSE Semester Exam
Parcel Type: HDD
Direction: Sent to Client
Client: ABC Testing Services
Date: 24-Aug-2026
"""


def test_classify_matches_docket_email():
    assert classify_email(SAMPLE_SUBJECT, SAMPLE_BODY) is True


def test_classify_rejects_unrelated_email():
    assert classify_email("Team lunch Friday", "Let's grab lunch at noon on Friday.") is False


def test_classify_rejects_keyword_without_docket_token():
    assert classify_email("Parcel update", "Your parcel is on the way, no reference number yet.") is False


def test_classify_rejects_token_without_keyword():
    assert classify_email("Reference DKT-2026-00456", "Please review the attached report.") is False
```

- [x] **Step 2: Run tests to verify they fail**

Run: `pytest tests/test_classifier.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'app.classifier'`

- [x] **Step 3: Write `app/classifier.py`**

```python
import re

from . import config

_TOKEN_RE = re.compile(config.DOCKET_TOKEN_PATTERN, re.IGNORECASE)


def classify_email(subject: str, body: str) -> bool:
    text = f"{subject}\n{body}"
    has_token = _TOKEN_RE.search(text) is not None
    has_keyword = any(keyword in text.lower() for keyword in config.CONTEXT_KEYWORDS)
    return has_token and has_keyword
```

- [x] **Step 4: Run tests to verify they pass**

Run: `pytest tests/test_classifier.py -v`
Expected: PASS (all 4 tests)

- [x] **Step 5: Commit**

```bash
git add app/classifier.py tests/test_classifier.py
git commit -m "feat: add docket email classifier"
```

---

### Task 3: Extractor module

**Files:**
- Create: `app/extractor.py`
- Test: `tests/test_extractor.py`

**Interfaces:**
- Consumes: none (pure regex against email text)
- Produces: `extractor.extract_fields(subject: str, body: str, received_at: datetime) -> dict` returning keys `docket_number, client_name, direction, parcel_type, date, exam_name, source_email_subject, received_at` (all strings; `date` and `received_at` are ISO-formatted strings)

- [x] **Step 1: Write the failing tests**

Create `tests/test_extractor.py`:

```python
from datetime import datetime

from app.extractor import extract_fields

SAMPLE_SUBJECT = "Docket Confirmation \u2013 DKT-2026-00456"
SAMPLE_BODY = """This is to confirm dispatch of the following parcel:
Docket Number: DKT-2026-00456
Exam: B.Tech CSE Semester Exam
Parcel Type: HDD
Direction: Sent to Client
Client: ABC Testing Services
Date: 24-Aug-2026
"""


def test_extract_fields_from_sample_template():
    received_at = datetime(2026, 8, 25, 9, 0, 0)

    result = extract_fields(SAMPLE_SUBJECT, SAMPLE_BODY, received_at)

    assert result["docket_number"] == "DKT-2026-00456"
    assert result["client_name"] == "ABC Testing Services"
    assert result["direction"] == "sent"
    assert result["parcel_type"] == "HDD"
    assert result["date"] == "2026-08-24"
    assert result["exam_name"] == "B.Tech CSE Semester Exam"
    assert result["source_email_subject"] == SAMPLE_SUBJECT
    assert result["received_at"] == "2026-08-25T09:00:00"


def test_extract_fields_falls_back_to_received_date_when_date_missing():
    body_without_date = SAMPLE_BODY.replace("Date: 24-Aug-2026\n", "")
    received_at = datetime(2026, 8, 25, 9, 0, 0)

    result = extract_fields(SAMPLE_SUBJECT, body_without_date, received_at)

    assert result["date"] == "2026-08-25"


def test_extract_fields_recognizes_received_direction():
    body = SAMPLE_BODY.replace("Direction: Sent to Client", "Direction: Received from Client")
    received_at = datetime(2026, 8, 25, 9, 0, 0)

    result = extract_fields(SAMPLE_SUBJECT, body, received_at)

    assert result["direction"] == "received"
```

- [x] **Step 2: Run tests to verify they fail**

Run: `pytest tests/test_extractor.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'app.extractor'`

- [x] **Step 3: Write `app/extractor.py`**

```python
import re
from datetime import datetime

_FIELD_PATTERNS = {
    "docket_number": re.compile(r"Docket Number:\s*(\S+)", re.IGNORECASE),
    "exam_name": re.compile(r"Exam:\s*(.+)", re.IGNORECASE),
    "parcel_type": re.compile(r"Parcel Type:\s*(\S+)", re.IGNORECASE),
    "direction_raw": re.compile(r"Direction:\s*(.+)", re.IGNORECASE),
    "client_name": re.compile(r"Client:\s*(.+)", re.IGNORECASE),
    "date_raw": re.compile(r"Date:\s*(.+)", re.IGNORECASE),
}


def _find(text: str, key: str):
    match = _FIELD_PATTERNS[key].search(text)
    return match.group(1).strip() if match else None


def _parse_direction(raw):
    if not raw:
        return None
    lowered = raw.lower()
    if "sent" in lowered:
        return "sent"
    if "received" in lowered:
        return "received"
    return None


def _parse_date(raw):
    if not raw:
        return None
    try:
        return datetime.strptime(raw.strip(), "%d-%b-%Y").date()
    except ValueError:
        return None


def extract_fields(subject: str, body: str, received_at: datetime) -> dict:
    date_value = _parse_date(_find(body, "date_raw")) or received_at.date()

    return {
        "docket_number": _find(body, "docket_number"),
        "client_name": _find(body, "client_name"),
        "direction": _parse_direction(_find(body, "direction_raw")),
        "parcel_type": _find(body, "parcel_type"),
        "date": date_value.isoformat(),
        "exam_name": _find(body, "exam_name"),
        "source_email_subject": subject,
        "received_at": received_at.isoformat(timespec="seconds"),
    }
```

- [x] **Step 4: Run tests to verify they pass**

Run: `pytest tests/test_extractor.py -v`
Expected: PASS (all 3 tests)

- [x] **Step 5: Commit**

```bash
git add app/extractor.py tests/test_extractor.py
git commit -m "feat: add docket field extractor"
```

---

### Task 4: FastAPI app — list and export endpoints

**Files:**
- Create: `app/main.py`
- Create: `static/index.html` (placeholder, replaced fully in Task 5)
- Test: `tests/conftest.py`
- Test: `tests/test_api.py`

**Interfaces:**
- Consumes: `db.init_db`, `db.insert_docket`, `db.list_dockets`, `config.DB_PATH`
- Produces: `main.app` (FastAPI instance) with `GET /api/dockets` (JSON list) and `GET /api/dockets/export` (CSV download)

- [x] **Step 1: Write the shared temp-db fixture**

Create `tests/conftest.py`:

```python
import pytest

from app import config, db


@pytest.fixture
def temp_db(tmp_path, monkeypatch):
    db_path = tmp_path / "test.db"
    monkeypatch.setattr(config, "DB_PATH", db_path)
    db.init_db()
    return db_path
```

This works because `app/db.py` looks up `config.DB_PATH` at call time (via `_resolve_path`), not at import time, so monkeypatching the attribute before a call takes effect.

- [x] **Step 2: Write a placeholder static page so the static mount has something to serve**

Create `static/index.html`:

```html
<!doctype html>
<title>Docket Portal</title>
<p>Loading...</p>
```

- [x] **Step 3: Write the failing test for the empty dockets list**

Create `tests/test_api.py`:

```python
import importlib

from fastapi.testclient import TestClient


def _client():
    import app.main as main
    importlib.reload(main)
    return TestClient(main.app)


def test_list_dockets_empty(temp_db):
    client = _client()

    response = client.get("/api/dockets")

    assert response.status_code == 200
    assert response.json() == []
```

- [x] **Step 4: Run test to verify it fails**

Run: `pytest tests/test_api.py -v`
Expected: FAIL with `ModuleNotFoundError: No module named 'app.main'`

- [x] **Step 5: Write `app/main.py`**

```python
import csv
import io
from pathlib import Path

from fastapi import FastAPI
from fastapi.responses import StreamingResponse
from fastapi.staticfiles import StaticFiles

from . import db

STATIC_DIR = Path(__file__).resolve().parent.parent / "static"

app = FastAPI()
db.init_db()

EXPORT_FIELDNAMES = [
    "docket_number",
    "client_name",
    "direction",
    "parcel_type",
    "date",
    "exam_name",
    "received_at",
]


@app.get("/api/dockets")
def get_dockets():
    return db.list_dockets()


@app.get("/api/dockets/export")
def export_dockets():
    rows = db.list_dockets()
    output = io.StringIO()
    writer = csv.DictWriter(output, fieldnames=EXPORT_FIELDNAMES, extrasaction="ignore")
    writer.writeheader()
    writer.writerows(rows)
    output.seek(0)
    return StreamingResponse(
        iter([output.getvalue()]),
        media_type="text/csv",
        headers={"Content-Disposition": "attachment; filename=dockets.csv"},
    )


app.mount("/", StaticFiles(directory=STATIC_DIR, html=True), name="static")
```

Note: API routes are declared before the `app.mount("/", ...)` catch-all so `/api/dockets` and `/api/dockets/export` are matched first.

- [x] **Step 6: Run test to verify it passes**

Run: `pytest tests/test_api.py -v`
Expected: PASS

- [x] **Step 7: Write and run the populated-list and export tests**

Add to `tests/test_api.py`:

```python
from app import db

SAMPLE_FIELDS = {
    "docket_number": "DKT-2026-00456",
    "client_name": "ABC Testing Services",
    "direction": "sent",
    "parcel_type": "HDD",
    "date": "2026-08-24",
    "exam_name": "B.Tech CSE Semester Exam",
    "source_email_subject": "Docket Confirmation \u2013 DKT-2026-00456",
    "received_at": "2026-08-25T09:00:00",
}


def test_list_dockets_returns_stored_record(temp_db):
    db.insert_docket(SAMPLE_FIELDS)
    client = _client()

    response = client.get("/api/dockets")

    assert response.status_code == 200
    body = response.json()
    assert len(body) == 1
    assert body[0]["docket_number"] == "DKT-2026-00456"


def test_export_returns_csv_with_docket_row(temp_db):
    db.insert_docket(SAMPLE_FIELDS)
    client = _client()

    response = client.get("/api/dockets/export")

    assert response.status_code == 200
    assert response.headers["content-type"].startswith("text/csv")
    assert "DKT-2026-00456" in response.text
    assert "docket_number" in response.text.splitlines()[0]
```

Run: `pytest tests/test_api.py -v`
Expected: PASS (all 3 tests)

- [x] **Step 8: Commit**

```bash
git add app/main.py static/index.html tests/conftest.py tests/test_api.py
git commit -m "feat: add FastAPI list/export endpoints for dockets"
```

---

### Task 5: Responsive portal frontend

**Files:**
- Modify: `static/index.html` (replace placeholder)
- Create: `static/style.css`
- Create: `static/app.js`

**Interfaces:**
- Consumes: `GET /api/dockets` (JSON array of docket objects with keys `id, docket_number, client_name, direction, parcel_type, date, exam_name, received_at`), `GET /api/dockets/export` (CSV download link)
- Produces: a browser-visible portal; no new Python interfaces

- [x] **Step 1: Replace `static/index.html` with the full page structure**

```html
<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Docket Portal</title>
  <link rel="stylesheet" href="/style.css" />
</head>
<body>
  <header class="topbar">
    <h1>Docket Tracking</h1>
    <div class="controls">
      <input id="search" type="search" placeholder="Search dockets..." aria-label="Search dockets" />
      <a id="export-link" class="export-btn" href="/api/dockets/export">Export CSV</a>
    </div>
  </header>

  <main>
    <div class="table-wrap">
      <table id="dockets-table">
        <thead>
          <tr>
            <th data-key="docket_number">Docket #</th>
            <th data-key="client_name">Client</th>
            <th data-key="direction">Direction</th>
            <th data-key="parcel_type">Parcel Type</th>
            <th data-key="date">Date</th>
            <th data-key="exam_name">Exam</th>
          </tr>
        </thead>
        <tbody id="dockets-body">
        </tbody>
      </table>
      <p id="empty-state" hidden>No dockets yet. Waiting for new emails...</p>
    </div>
  </main>

  <script src="/app.js"></script>
</body>
</html>
```

- [x] **Step 2: Write `static/style.css`**

```css
:root {
  color-scheme: light;
  --border: #d7dce1;
  --header-bg: #1f2d3d;
  --header-fg: #ffffff;
  --row-alt: #f6f8fa;
  --accent: #2f6fed;
}

* { box-sizing: border-box; }

body {
  margin: 0;
  font-family: system-ui, -apple-system, "Segoe UI", sans-serif;
  color: #1f2933;
  background: #fbfcfd;
}

.topbar {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 1rem;
  padding: 1rem 1.5rem;
  background: var(--header-bg);
  color: var(--header-fg);
}

.topbar h1 {
  font-size: 1.25rem;
  margin: 0;
}

.controls {
  display: flex;
  gap: 0.75rem;
  align-items: center;
  flex-wrap: wrap;
}

#search {
  padding: 0.4rem 0.6rem;
  border-radius: 4px;
  border: 1px solid var(--border);
  min-width: 200px;
}

.export-btn {
  background: var(--accent);
  color: #fff;
  text-decoration: none;
  padding: 0.45rem 0.9rem;
  border-radius: 4px;
  font-size: 0.9rem;
}

main {
  padding: 1rem;
}

.table-wrap {
  overflow-x: auto;
  border: 1px solid var(--border);
  border-radius: 6px;
}

table {
  width: 100%;
  border-collapse: collapse;
  min-width: 640px;
}

th, td {
  text-align: left;
  padding: 0.6rem 0.8rem;
  border-bottom: 1px solid var(--border);
  white-space: nowrap;
}

th {
  cursor: pointer;
  user-select: none;
  background: #eef2f6;
}

tbody tr:nth-child(even) {
  background: var(--row-alt);
}

#empty-state {
  padding: 1.5rem;
  text-align: center;
  color: #6b7785;
}

@media (max-width: 640px) {
  .topbar {
    flex-direction: column;
    align-items: stretch;
  }
  #search {
    min-width: 0;
    width: 100%;
  }
}
```

- [x] **Step 3: Write `static/app.js`**

```javascript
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

  emptyState.hidden = rows.length !== 0;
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
```

- [x] **Step 4: Manually verify the portal in a browser**

Run: `uvicorn app.main:app --reload`

Open `http://127.0.0.1:8000/` in a browser. Confirm:
- The page loads with the "No dockets yet" empty state.
- Insert a row directly (`python -c "from app import db; db.insert_docket({'docket_number':'DKT-2026-00001','client_name':'Test Client','direction':'sent','parcel_type':'HDD','date':'2026-08-25','exam_name':'Demo Exam','source_email_subject':'test','received_at':'2026-08-25T10:00:00'})"`), then confirm it appears in the table within 5 seconds without a manual page refresh.
- Column headers sort ascending/descending on click.
- The search box filters rows.
- The "Export CSV" link downloads a CSV containing the row.
- Resize the browser to a narrow (mobile) width and confirm the layout stays usable (search box stacks, table scrolls horizontally instead of overflowing the page).

- [x] **Step 5: Commit**

```bash
git add static/index.html static/style.css static/app.js
git commit -m "feat: build responsive live-updating docket portal frontend"
```

---

### Task 6: Outlook watcher (COM/MAPI, read-only, no UI simulation)

**Files:**
- Create: `app/watcher.py`

**Interfaces:**
- Consumes: `classifier.classify_email`, `extractor.extract_fields`, `db.init_db`, `db.insert_docket`, `config.POLL_INTERVAL_SECONDS`
- Produces: `watcher.run(poll_interval=None)` — a blocking loop; `watcher.get_inbox_items()` — returns a live Outlook `Items` collection sorted newest-first

This module is not unit-tested (spec §7 — it depends on a live Outlook session); it is verified manually in Step 3 below.

- [x] **Step 1: Write `app/watcher.py`**

```python
import time

import win32com.client

from . import config, db
from .classifier import classify_email
from .extractor import extract_fields


def get_inbox_items():
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    inbox = outlook.GetDefaultFolder(6)  # olFolderInbox
    items = inbox.Items
    items.Sort("[ReceivedTime]", True)
    return items


def _process_item(item):
    subject = item.Subject or ""
    body = item.Body or ""
    received_at = item.ReceivedTime

    if not classify_email(subject, body):
        return None

    fields = extract_fields(subject, body, received_at)
    db.insert_docket(fields)
    return fields


def run(poll_interval=None):
    poll_interval = poll_interval or config.POLL_INTERVAL_SECONDS
    db.init_db()

    try:
        items = get_inbox_items()
    except Exception as exc:
        print(f"Could not connect to Outlook via COM: {exc}")
        raise

    seen_ids = set()
    first = items.GetFirst()
    if first is not None:
        seen_ids.add(first.EntryID)

    print(f"Watcher started. Polling every {poll_interval}s. No UI automation is used.")

    while True:
        try:
            items = get_inbox_items()
            new_items = []
            item = items.GetFirst()
            while item is not None and item.EntryID not in seen_ids:
                new_items.append(item)
                item = items.GetNext()

            for item in reversed(new_items):
                seen_ids.add(item.EntryID)
                try:
                    fields = _process_item(item)
                    if fields:
                        print(f"Stored docket {fields['docket_number']} from '{item.Subject}'")
                except Exception as exc:
                    print(f"Skipped one email due to a processing error: {exc}")
        except Exception as exc:
            print(f"Watcher poll failed, will retry next cycle: {exc}")

        time.sleep(poll_interval)


if __name__ == "__main__":
    run()
```

Design notes for the implementer:
- `GetDefaultFolder(6)` is `olFolderInbox` — this is the standard pywin32/Outlook constant, no import needed beyond `win32com.client`.
- The watcher records the EntryID of the newest email already in the inbox at startup as a baseline, so it never processes historical backlog — only mail that arrives after it starts.
- `seen_ids` is in-memory only (resets on restart), which matches the spec's requirement ("never reprocesses the same message twice") for the lifetime of a single demo/run; no persistence to disk is required by the spec.
- Non-matching mail is skipped silently by returning `None` from `_process_item` — no error, no log noise beyond the print for matches.
- Every Outlook COM call is wrapped in try/except (per the user's global "every API call needs try/catch" rule): a per-item processing error is logged and skipped without killing the loop, and a per-poll-cycle error is logged and retried on the next cycle rather than crashing the whole watcher process.

- [x] **Step 2: Static sanity check (no live Outlook required)**

Run: `python -c "import app.watcher"`
Expected: no import errors (confirms `win32com` is installed and the module is syntactically valid). This does not exercise Outlook itself.

- [x] **Step 3: Manual live verification (requires Outlook running on this machine)**

1. Start the API in one terminal: `uvicorn app.main:app --reload`
2. Start the watcher in a second terminal: `python -m app.watcher`
3. Send yourself a test email (from another account, or via Outlook's own "New Email") using the template from spec §5:
   ```
   Subject: Docket Confirmation - DKT-2026-00789

   This is to confirm dispatch of the following parcel:
   Docket Number: DKT-2026-00789
   Exam: B.Tech CSE Semester Exam
   Parcel Type: HDD
   Direction: Sent to Client
   Client: XYZ Testing Services
   Date: 25-Aug-2026
   ```
4. Within `POLL_INTERVAL_SECONDS` (15s default), confirm the watcher terminal prints `Stored docket DKT-2026-00789 ...` and the browser portal (open to `http://127.0.0.1:8000/`) shows the new row without a manual refresh.
5. Send a second, unrelated email (e.g. subject "Lunch tomorrow?", no docket token/keywords) and confirm it does **not** appear in the portal and the watcher prints nothing for it.
6. Confirm Outlook itself never gains focus, no windows pop up, and no cursor/keyboard activity occurs — only background COM calls.

- [x] **Step 4: Commit**

```bash
git add app/watcher.py
git commit -m "feat: add read-only Outlook COM watcher for docket emails"
```

---

### Task 7: Run instructions and end-to-end demo checklist

**Files:**
- Create: `README.md`

**Interfaces:**
- Consumes: nothing new (documents Tasks 1-6's entry points)
- Produces: nothing new (operational doc for running the demo)

- [x] **Step 1: Write `README.md`**

```markdown
# Docket Tracking Prototype

Prototype that watches an Outlook inbox for docket-related emails, extracts
docket details, and shows them live in a web portal. See
`docs/superpowers/specs/2026-08-24-docket-prototype-design.md` for the full
design and `docs/superpowers/plans/2026-08-25-docket-prototype-plan.md` for
how it was built.

## Setup

```
pip install -r requirements.txt
```

Requires Outlook to be installed and signed in on this machine (the watcher
talks to it via COM/MAPI — no separate credentials needed).

## Running the demo

Two processes run side by side:

1. **API + portal:**
   ```
   uvicorn app.main:app --reload
   ```
   Open `http://127.0.0.1:8000/` in a browser.

2. **Outlook watcher** (in a separate terminal):
   ```
   python -m app.watcher
   ```

Send a test email matching the format in spec section 5 (subject + labeled
lines for Docket Number / Exam / Parcel Type / Direction / Client / Date).
Within ~15 seconds it should appear in the portal table automatically.

## Running the automated tests

```
pytest
```

Covers the classifier, extractor, storage, and API layers. The Outlook
watcher itself is verified manually (see the plan's Task 6, Step 3) since it
depends on a live Outlook session.

## What's not built yet

Auth/login, add/edit/delete, docket status/lifecycle, admin audit log,
PostgreSQL/Docker/CI, and Excel migration are deferred to Phase 2 — see
spec section 8.
```

- [x] **Step 2: Run the full automated test suite as a final check**

Run: `pytest -v`
Expected: PASS (all tests from Tasks 1-4: db, classifier, extractor, api)

- [x] **Step 3: Commit**

```bash
git add README.md
git commit -m "docs: add run instructions and demo checklist for docket prototype"
```

---

## Self-Review Notes

- **Spec coverage:** §2 scope items (Outlook watching, classification, extraction, SQLite storage, responsive portal, CSV/Excel export) map to Tasks 6, 2, 3, 1, 5, 4 respectively. §3 architecture's four components map 1:1 to `watcher.py`/`classifier.py`/`extractor.py`/`main.py`+`db.py`. §4 data model is implemented verbatim in Task 1's `SCHEMA`. §5's sample template is the literal fixture used in Tasks 2-3 tests and the Task 6 manual check. §6 API/portal requirements (list/export endpoints, no auth, responsive, sortable/searchable, live polling) are covered in Tasks 4-5. §7 testing approach (unit tests for extractor/classifier, API tests, manual watcher verification) is followed exactly. §8 Phase 2 items are deliberately not built anywhere in this plan.
- **CSV vs. Excel export:** spec §6 says "CSV/Excel export" — implemented as a CSV download (Task 4), which opens directly in Excel. This avoids adding an `openpyxl` dependency for a prototype where the spec's own priority is speed over exhaustiveness; flagged here rather than silently assumed.
- **Placeholder scan:** no TBD/TODO markers; every step has runnable code and exact commands.
- **Type consistency:** `db.insert_docket`/`list_dockets` field names match `extractor.extract_fields`'s output keys match the `dockets` table columns match the frontend's `COLUMNS` array (`docket_number, client_name, direction, parcel_type, date, exam_name` plus `received_at`/`source_email_subject` used elsewhere) — verified consistent across Tasks 1, 3, 4, 5.
