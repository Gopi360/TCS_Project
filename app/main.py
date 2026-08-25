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
    csv_content = "﻿" + output.getvalue()
    return StreamingResponse(
        iter([csv_content]),
        media_type="text/csv",
        headers={"Content-Disposition": "attachment; filename=dockets.csv"},
    )


app.mount("/", StaticFiles(directory=STATIC_DIR, html=True), name="static")
