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
        "source_email_subject": "Docket Confirmation – DKT-2026-00456",
        "received_at": "2026-08-25T09:00:00",
    }

    new_id = db.insert_docket(fields, db_path)

    assert new_id == 1
    rows = db.list_dockets(db_path)
    assert len(rows) == 1
    assert rows[0]["docket_number"] == "DKT-2026-00456"
    assert rows[0]["client_name"] == "ABC Testing Services"
    assert rows[0]["direction"] == "sent"
