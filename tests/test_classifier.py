from app.classifier import classify_email

SAMPLE_SUBJECT = "Docket Confirmation – DKT-2026-00456"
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
