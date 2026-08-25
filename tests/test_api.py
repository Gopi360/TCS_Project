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


from app import db

SAMPLE_FIELDS = {
    "docket_number": "DKT-2026-00456",
    "client_name": "ABC Testing Services",
    "direction": "sent",
    "parcel_type": "HDD",
    "date": "2026-08-24",
    "exam_name": "B.Tech CSE Semester Exam",
    "source_email_subject": "Docket Confirmation – DKT-2026-00456",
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
