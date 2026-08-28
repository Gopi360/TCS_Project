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
    text = f"{subject}\n{body}"
    date_value = _parse_date(_find(text, "date_raw")) or received_at.date()

    return {
        "docket_number": _find(text, "docket_number"),
        "client_name": _find(text, "client_name"),
        "direction": _parse_direction(_find(text, "direction_raw")),
        "parcel_type": _find(text, "parcel_type"),
        "date": date_value.isoformat(),
        "exam_name": _find(text, "exam_name"),
        "source_email_subject": subject,
        "received_at": received_at.isoformat(timespec="seconds"),
    }
