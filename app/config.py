from pathlib import Path

DB_PATH = Path(__file__).resolve().parent.parent / "dockets.db"

# Demo speed; dial back to 900 (~15 min) for realistic day-to-day polling.
POLL_INTERVAL_SECONDS = 15

# Matches docket-shaped tokens like "DKT-2026-00456".
DOCKET_TOKEN_PATTERN = r"\bDKT-\d{4}-\d{5}\b"

CONTEXT_KEYWORDS = ("docket", "parcel", "hdd", "exam", "shipment")
