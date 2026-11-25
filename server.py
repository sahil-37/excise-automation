#!/usr/bin/env python3
"""
Review UI for the cigarette excise invoice extractor.

    python3 server.py              # then open http://127.0.0.1:8000

Upload a month's invoice PDFs, see what was extracted from each one, click
through to the page image with the extracted values boxed in place, and
download a filled Schedule A.

Uploads live in a temporary directory for the life of one session; nothing is
written back into the month folders.
"""

import datetime as dt
import io
import os
import shutil
import tempfile
import uuid
import zipfile

import fitz
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, Response

import ecig
import extract_invoices as ex

app = FastAPI(title="Cigarette Excise — Schedule A review")

# session id -> {"dir": path, "records": [Extracted], "month": int|None}
SESSIONS = {}

HERE = os.path.dirname(os.path.abspath(__file__))


def _iso(d):
    return d.strftime("%Y-%m-%d") if d else None


def status_of(rec, cancelled, dup_of=None):
    if rec.is_credit:
        return "credit"
    if str(rec.invoice_no) in cancelled:
        return "reversed"
    if rec.no_cigarettes:
        return "excluded"
    if dup_of:
        return "duplicate"
    if not rec.ok:
        return "review"
    return "ok"


def serialize(rec, status, dup_of=None):
    return {
        "file": rec.name,
        "vendor": rec.vendor or "Unknown",
        "invoice_no": str(rec.invoice_no) if rec.invoice_no else None,
        "invoice_date": _iso(rec.invoice_date),
        "received_date": _iso(rec.received_date),
        "delivery_date": _iso(rec.delivery_date),
        "cigarettes": rec.cigarettes,
        "status": status,
        "notes": rec.notes,
        "sources": rec.sources,
        "pages": rec.pages,
        "duplicate_of": dup_of,
    }


def build_payload(sess):
    records = sess["records"]
    cancelled = {str(r.cancels) for r in records if r.is_credit and r.cancels}

    seen = {}
    dup_map = {}
    for r in records:
        if not r.ok or str(r.invoice_no) in cancelled:
            continue
        key = (r.vendor, str(r.invoice_no))
        if key in seen:
            dup_map[r.name] = seen[key]
        else:
            seen[key] = r.name

    items = [
        serialize(r, status_of(r, cancelled, dup_map.get(r.name)), dup_map.get(r.name))
        for r in records
    ]

    # Month-boundary warnings reuse the CLI's logic so both agree.
    included = [
        r
        for r in records
        if r.ok and str(r.invoice_no) not in cancelled and r.name not in dup_map
    ]
    boundary, out_of_month = {}, set()
    if sess.get("month"):
        for r, why, severity in ex.check_month_boundary(included, sess["month"]):
            boundary[r.name] = why
            if severity == "hard":
                out_of_month.add(r.name)
    for it in items:
        it["boundary"] = boundary.get(it["file"])
        it["out_of_month"] = it["file"] in out_of_month
        if it["out_of_month"] and it["status"] == "ok":
            it["status"] = "outside"
    sess["out_of_month"] = out_of_month

    by_vendor = {}
    for it in items:
        if it["status"] == "ok":
            by_vendor.setdefault(it["vendor"], {"count": 0, "cigarettes": 0})
            by_vendor[it["vendor"]]["count"] += 1
            by_vendor[it["vendor"]]["cigarettes"] += it["cigarettes"] or 0

    return {
        "items": items,
        "totals": {
            "files": len(items),
            "included": sum(1 for i in items if i["status"] == "ok"),
            "cigarettes": sum(
                i["cigarettes"] or 0 for i in items if i["status"] == "ok"
            ),
            "by_vendor": by_vendor,
        },
        "month": sess.get("month"),
    }


@app.get("/", response_class=HTMLResponse)
def index():
    with open(os.path.join(HERE, "ui.html")) as fh:
        return fh.read()


@app.post("/api/upload")
async def upload(files: list[UploadFile] = File(...), month: str = Form("")):
    sid = uuid.uuid4().hex
    tmp = tempfile.mkdtemp(prefix="excise_")
    saved = []

    for up in files:
        name = os.path.basename(up.filename or "")
        data = await up.read()
        if name.lower().endswith(".zip"):
            # Accept a zip of invoices as well as individual files.
            try:
                with zipfile.ZipFile(io.BytesIO(data)) as zf:
                    for member in zf.namelist():
                        base = os.path.basename(member)
                        if not base.lower().endswith(".pdf"):
                            continue
                        dest = os.path.join(tmp, base)
                        with zf.open(member) as src, open(dest, "wb") as out:
                            shutil.copyfileobj(src, out)
                        saved.append(dest)
            except zipfile.BadZipFile:
                raise HTTPException(400, f"{name} is not a readable zip")
            continue
        if not name.lower().endswith(".pdf"):
            continue
        if "MassTaxConnect" in name:
            continue  # stamp purchases belong to Schedule 1
        dest = os.path.join(tmp, name)
        with open(dest, "wb") as out:
            out.write(data)
        saved.append(dest)

    if not saved:
        shutil.rmtree(tmp, ignore_errors=True)
        raise HTTPException(400, "no PDF invoices found in the upload")

    records = []
    for path in sorted(saved):
        try:
            rec = ex.extract(path)
        except Exception as exc:
            rec = ex.Extracted(path)
            rec.notes.append(f"could not read: {exc}")
        doc = fitz.open(path)
        rec.pages = len(doc)
        doc.close()
        records.append(rec)

    m = None
    if month.strip():
        try:
            m = int(month)
        except ValueError:
            m = None
    if m is None:
        # Fall back to the most common received month across the batch.
        months = [r.received_date.month for r in records if r.received_date]
        if months:
            m = max(set(months), key=months.count)

    SESSIONS[sid] = {"dir": tmp, "records": records, "month": m}
    payload = build_payload(SESSIONS[sid])
    payload["session"] = sid
    return JSONResponse(payload)


@app.get("/api/page")
def page_image(session: str, file: str, page: int = 0, dpi: int = 130):
    """Render one page of an uploaded PDF as a PNG."""
    sess = SESSIONS.get(session)
    if not sess:
        raise HTTPException(404, "session expired - please re-upload")
    path = os.path.join(sess["dir"], os.path.basename(file))
    if not os.path.exists(path):
        raise HTTPException(404, "file not found")
    doc = fitz.open(path)
    if not 0 <= page < len(doc):
        doc.close()
        raise HTTPException(404, "page out of range")
    pix = doc[page].get_pixmap(dpi=dpi)
    png = pix.tobytes("png")
    size = {"w": doc[page].rect.width, "h": doc[page].rect.height}
    doc.close()
    return Response(
        png,
        media_type="image/png",
        headers={
            "X-Page-Width": str(size["w"]),
            "X-Page-Height": str(size["h"]),
            "Cache-Control": "no-store",
        },
    )


@app.get("/api/pdf")
def raw_pdf(session: str, file: str):
    """Serve the original PDF, for opening full-size in a new tab."""
    sess = SESSIONS.get(session)
    if not sess:
        raise HTTPException(404, "session expired - please re-upload")
    path = os.path.join(sess["dir"], os.path.basename(file))
    if not os.path.exists(path):
        raise HTTPException(404, "file not found")
    return FileResponse(path, media_type="application/pdf")


@app.post("/api/export")
def export(session: str = Form(...), template: UploadFile = File(None)):
    """Write the included rows into a Schedule A template and return it."""
    sess = SESSIONS.get(session)
    if not sess:
        raise HTTPException(404, "session expired - please re-upload")

    records = sess["records"]
    cancelled = {str(r.cancels) for r in records if r.is_credit and r.cancels}
    seen, included = set(), []
    for r in records:
        if not r.ok or str(r.invoice_no) in cancelled:
            continue
        key = (r.vendor, str(r.invoice_no))
        if key in seen:
            continue
        seen.add(key)
        included.append(r)

    # Invoices whose filed dates land in another month belong to that month's
    # return. Recomputed here rather than read from the session, so the export
    # does not depend on a payload having been built first.
    if sess.get("month"):
        drop = {
            r.name
            for r, _why, sev in ex.check_month_boundary(included, sess["month"])
            if sev == "hard"
        }
        included = [r for r in included if r.name not in drop]

    if not included:
        raise HTTPException(400, "nothing to export")

    if template is None:
        raise HTTPException(400, "please choose a TemplateFormCT xlsx to fill")

    tpl_path = os.path.join(sess["dir"], "_template.xlsx")
    with open(tpl_path, "wb") as out:
        out.write(template.file.read())

    out_path = os.path.join(sess["dir"], "ScheduleA_filled.xlsx")
    try:
        ex.write_schedule_a(tpl_path, included, out_path)
    except KeyError:
        raise HTTPException(400, "that workbook has no 'Schedule A' sheet")

    stamp = dt.date.today().strftime("%Y%m%d")
    return FileResponse(
        out_path,
        filename=f"ScheduleA_filled_{stamp}.xlsx",
        media_type=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
    )


@app.post("/api/ecig")
def ecig_fill(dump: UploadFile = File(...), template: UploadFile = File(...)):
    """Fill the e-cigarette template from a sales dump (Schedule C / B-2)."""
    tmp = tempfile.mkdtemp(prefix="ecig_")
    dump_path = os.path.join(tmp, "dump.csv")
    tpl_path = os.path.join(tmp, "template.xlsx")
    with open(dump_path, "wb") as fh:
        fh.write(dump.file.read())
    with open(tpl_path, "wb") as fh:
        fh.write(template.file.read())

    stamp = dt.date.today().strftime("%b_%Y")
    out_path = os.path.join(tmp, f"{stamp}_ecigs.xlsx")
    try:
        res = ecig.fill(dump_path, tpl_path, out_path)
    except SystemExit as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        raise HTTPException(400, f"could not fill the template: {exc}")

    return FileResponse(
        out_path,
        filename=os.path.basename(out_path),
        media_type=(
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        ),
        headers={
            "X-Schedule-C": str(res["schedule_c"]),
            "X-Schedule-B2": str(res["schedule_b2"]),
            "X-Skipped": str(res["skipped"]),
            "X-Total": str(res["total"]),
        },
    )


if __name__ == "__main__":
    import uvicorn

    uvicorn.run(app, host="127.0.0.1", port=8000)
