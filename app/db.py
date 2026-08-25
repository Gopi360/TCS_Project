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
