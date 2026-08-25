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
    conn = None
    try:
        conn = sqlite3.connect(_resolve_path(db_path))
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute(SCHEMA)
        conn.commit()
    except Exception as exc:
        print(f"db.init_db failed: {exc}")
        raise
    finally:
        if conn is not None:
            conn.close()


def get_connection(db_path=None):
    try:
        conn = sqlite3.connect(_resolve_path(db_path))
        conn.row_factory = sqlite3.Row
        return conn
    except Exception as exc:
        print(f"db.get_connection failed: {exc}")
        raise


def insert_docket(fields: dict, db_path=None) -> int:
    conn = get_connection(db_path)
    try:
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
        return cursor.lastrowid
    except Exception as exc:
        print(f"db.insert_docket failed: {exc}")
        raise
    finally:
        conn.close()


def list_dockets(db_path=None) -> list:
    conn = get_connection(db_path)
    try:
        rows = conn.execute(
            "SELECT * FROM dockets ORDER BY received_at DESC"
        ).fetchall()
        return [dict(row) for row in rows]
    except Exception as exc:
        print(f"db.list_dockets failed: {exc}")
        raise
    finally:
        conn.close()
