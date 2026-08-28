from datetime import datetime

from app.extractor import extract_fields

SAMPLE_SUBJECT = "Docket Confirmation – DKT-2026-00456"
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


def test_extract_fields_finds_docket_number_from_subject_when_labeled_there():
    subject_with_label = "Docket Number: DKT-2026-00999"
    body_without_docket_number_line = "Client: ABC Testing Services\nExam: B.Tech CSE Semester Exam\n"
    received_at = datetime(2026, 8, 25, 9, 0, 0)

    result = extract_fields(subject_with_label, body_without_docket_number_line, received_at)

    assert result["docket_number"] == "DKT-2026-00999"
