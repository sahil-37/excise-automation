#!/usr/bin/env python3
"""
Extract cigarette purchase data from vendor invoice PDFs and fill
Schedule A of the Massachusetts Form CT-1 template.

Usage:
    python3 extract_invoices.py "cigarettes sep 26"            # report only
    python3 extract_invoices.py "cigarettes sep 26" --write    # fill the xlsx

Reads every PDF in <folder>/done (and loose PDFs in <folder>), identifies the
vendor, pulls invoice number / dates / total cigarettes, and writes the rows
into the "Schedule A" sheet of the TemplateFormCT-*.xlsx found in <folder>.

Credit memos are never written as purchases: they are reported separately so
they can be handled by hand.
"""

import argparse
import datetime as dt
import glob
import os
import re
import shutil
import sys

import fitz  # PyMuPDF
import openpyxl

# Vendor names exactly as they must appear in the "From whom purchased" column.
VENDOR_ITG = "ITG Brands"
VENDOR_PM = "PhilipMorris USA "   # trailing space matches the existing sheets
VENDOR_RJR = "RJReynolds"
VENDOR_SFNTC = "Santa Fe Natural"

DATE_RE = re.compile(r"\b(\d{2}/\d{2}/\d{4})\b")


class Extracted:
    """One invoice's worth of data, or a problem that needs a human."""

    def __init__(self, path):
        self.path = path
        self.name = os.path.basename(path)
        self.vendor = None
        self.invoice_no = None
        self.invoice_date = None
        self.received_date = None
        self.cigarettes = None
        self.is_credit = False
        self.cancels = None      # invoice number this credit memo reverses
        self.delivery_date = None
        self.no_cigarettes = False  # fee-only or non-cigarette (OTP) document
        self.notes = []
        # Where each value was read from, for the review UI's highlights:
        # field -> {"page": int, "bbox": [x0, y0, x1, y1], "text": str}
        self.sources = {}
        self.pages = 1
        # Every date printed on the invoice, label -> datetime. Only the
        # invoice/received dates are filed; the rest are kept so the month
        # check can see an order or ship date sitting in another month.
        self.all_dates = {}

    def mark(self, field, page_no, word):
        """Record the page and bounding box a value was read from."""
        self.sources[field] = {
            "page": page_no,
            "bbox": [round(c, 2) for c in word[:4]],
            "text": word[4],
        }

    @property
    def ok(self):
        return (
            not self.is_credit
            and self.vendor
            and self.invoice_no
            and self.invoice_date
            and self.cigarettes
        )

    def __repr__(self):
        return f"<{self.name} {self.vendor} {self.invoice_no} {self.cigarettes}>"


def parse_date(s):
    return dt.datetime.strptime(s, "%m/%d/%Y")


def page_lines(page, ndigits=0):
    """Group a page's words into lines keyed by rounded y, each sorted by x."""
    lines = {}
    for x0, y0, x1, y1, text, *_ in page.get_text("words"):
        lines.setdefault(round(y0, ndigits), []).append((x0, text))
    return {y: [t for _, t in sorted(ws)] for y, ws in lines.items()}


def value_below(page, label_words, xlo, xhi, max_dy=30, want_word=False):
    """
    Find `label_words` (consecutive words on one line) and return the first
    numeric token appearing below it within the x-window xlo..xhi.

    Coordinate-based rather than text-order based: the PDFs' internal text
    order is not stable, but the printed layout is.
    """
    words = page.get_text("words")
    anchors = []
    for i, w in enumerate(words):
        if w[4] != label_words[0]:
            continue
        seq = [w]
        ok = True
        for want in label_words[1:]:
            nxt = next(
                (
                    v
                    for v in words
                    if v[4] == want
                    and abs(v[1] - w[1]) < 3
                    and v[0] > seq[-1][0]
                    and v[0] - seq[-1][2] < 25
                ),
                None,
            )
            if not nxt:
                ok = False
                break
            seq.append(nxt)
        if ok:
            anchors.append(seq[0])
    for a in anchors:
        cands = [
            (v[1], v[0], v[4])
            for v in words
            if a[1] + 2 < v[1] < a[1] + max_dy and xlo <= v[0] <= xhi
        ]
        for y, x, tok in sorted(cands):
            cleaned = tok.replace(",", "")
            if re.fullmatch(r"\d+(\.\d+)?", cleaned):
                word = next(
                    w
                    for w in words
                    if w[4] == tok and abs(w[0] - x) < 0.6 and abs(w[1] - y) < 0.6
                )
                return (cleaned, word) if want_word else cleaned
    return (None, None) if want_word else None


def detect_credit(text):
    """
    Decide whether a document is a credit/return rather than a purchase.

    Returns (reason, cancelled_invoice_no). A credit memo shows its quantities
    as positive numbers just like a real invoice, so it must be identified from
    these markers - otherwise a refund gets filed as a purchase.
    """
    u = text.upper()
    cancels = None
    m = re.search(r"CANCELS INVOICE\s+(\d+)", u)
    if m:
        cancels = m.group(1)
    for marker in ("CREDIT MEMO", "CREDIT NOTE", "CREDIT INVOICE"):
        if marker in u:
            return marker.title(), cancels
    if cancels:
        return f"Cancels invoice {cancels}", cancels
    if "NET CREDIT WILL BE TRANSFERRED" in u:
        return "Net credit transfer", cancels
    return None, cancels


def detect_non_cigarette(text):
    """
    Return a reason if the document carries no stampable cigarettes.

    Two real cases appear in these folders: Philip Morris "Under Min Fee"
    charges (a fee, no product) and Santa Fe roll-your-own pouches billed by
    weight (other tobacco products, which do not belong on Schedule A).
    """
    u = text.upper()
    if "UNDER MIN FEE" in u:
        return "Under Min Fee charge - no cigarettes"
    return None


# --------------------------------------------------------------------------
# Vendor-specific parsers
# --------------------------------------------------------------------------

def parse_itg(doc, text, rec):
    """ITG Brands / Commonwealth Brands (INV_LORL_*.pdf)."""
    rec.vendor = VENDOR_ITG
    # These invoices print four dates close together - Invoice Date, Billing
    # Date, Order Date and Cust Order Date - and in every file seen so far the
    # order date is EARLIER than the invoice date. Column B wants the invoice
    # date, so anchor on the "Invoice No. / Date:" label specifically and never
    # take a loose date match.
    m = re.search(r"Invoice No\. / Date:\s*\n?\s*(\d+)\s+(\d{2}/\d{2}/\d{4})", text)
    if m:
        rec.invoice_no = m.group(1)
        rec.invoice_date = parse_date(m.group(2))
        for field, token in (("invoice_no", m.group(1)), ("invoice_date", m.group(2))):
            for w in doc[0].get_text("words"):
                if w[4] == token:
                    rec.mark(field, 0, w)
                    break
    for lbl, pat in (
        ("billing", r"Billing Date:\s*\n?\s*(\d{2}/\d{2}/\d{4})"),
        ("order", r"Order No\. / Date:\s*\n?\s*\d+\s+(\d{2}/\d{2}/\d{4})"),
        ("cust order", r"Cust Order Date:\s*\n?\s*(\d{2}/\d{2}/\d{4})"),
    ):
        hit = re.search(pat, text)
        if hit:
            rec.all_dates[lbl] = parse_date(hit.group(1))

    # The totals header is stacked two deep ("Total Quantity" above
    # "Total Cigarettes"), so anchor on the "Cigarettes" label itself and read
    # only its own column - a wider window picks up the case count instead.
    page = doc[-1]
    anchor = next(
        (w for w in page.get_text("words") if w[4] == "Cigarettes"), None
    )
    if anchor:
        val, word = value_below(
            page, ["Cigarettes"], anchor[0] - 15, anchor[2] + 15, want_word=True
        )
        if val:
            rec.cigarettes = int(float(val))
            rec.mark("cigarettes", len(doc) - 1, word)
    # Delivery/received: fall back to the invoice date.
    rec.received_date = rec.invoice_date


def parse_pm(doc, text, rec):
    """Philip Morris USA (Invoice_<timestamp>.pdf)."""
    rec.vendor = VENDOR_PM
    # Philip Morris labels the invoice date "Date of Document"; the separate
    # "Delivery Date" is handled below as the received date, never as column B.
    m = re.search(
        r"Date of Document\s+Invoice Number\s*\n\s*(\d{2}/\d{2}/\d{4})\s+(\d+)", text
    )
    if m:
        rec.invoice_date = parse_date(m.group(1))
        rec.invoice_no = m.group(2)
        for field, token in (("invoice_date", m.group(1)), ("invoice_no", m.group(2))):
            for w in doc[-1].get_text("words"):
                if w[4] == token:
                    rec.mark(field, len(doc) - 1, w)
                    break
    # "Total Cigarettes" (not "Total 20S Cigarettes") with value on next line.
    page = doc[-1]
    lines = page_lines(page)
    for y in sorted(lines):
        if lines[y] == ["Total", "Cigarettes"]:
            for y2 in sorted(k for k in lines if k > y):
                toks = [t.replace(",", "") for t in lines[y2]]
                nums = [t for t in toks if re.fullmatch(r"\d+", t)]
                if nums:
                    rec.cigarettes = int(nums[0])
                    raw = f"{rec.cigarettes:,}"
                    for w in page.get_text("words"):
                        if w[4] in (raw, nums[0]) and abs(w[1] - y2) < 1.5:
                            rec.mark("cigarettes", len(doc) - 1, w)
                            break
                    break
            break
    # PM invoices carry an explicit delivery date, which is when the goods were
    # actually received. (Some past months used the invoice date here instead -
    # see --received-date.)
    m = re.search(r"Delivery Date:\s*(\d{2}/\d{2}/\d{4})", text)
    if m:
        rec.delivery_date = parse_date(m.group(1))
        rec.received_date = rec.delivery_date
        rec.all_dates["delivery"] = rec.delivery_date
        for pno, page in enumerate(doc):
            hit = [w for w in page.get_text("words") if w[4] == m.group(1)]
            if hit:
                rec.mark("received_date", pno, hit[0])
                break
    else:
        rec.received_date = rec.invoice_date


def parse_rjr_family(doc, text, rec):
    """R.J. Reynolds and Santa Fe Natural (Invoice_<digits>.pdf)."""
    if "SFNTC" in text:
        rec.vendor = VENDOR_SFNTC
    elif "RJRT" in text or "REYNOLDS" in text.upper():
        rec.vendor = VENDOR_RJR
    else:
        rec.notes.append("vendor not recognised (no RJRT/SFNTC marker)")

    # The header reads ACCOUNT NO. | INVOICE DATE | INVOICE NO. with the values
    # on the line beneath. Locate it by position: these PDFs emit their text in
    # inconsistent order, so reading the raw stream picks up the wrong fields.
    #
    # These invoices also carry SHIPDATE and ORDER DATE lower down, and the
    # order date is typically days earlier. Reading the header column by
    # position is what keeps column B on the invoice date.
    page = doc[0]
    words = page.get_text("words")
    hdr = next(
        (
            w
            for w in words
            if w[4] == "INVOICE" and any(
                v[4] == "DATE" and abs(v[1] - w[1]) < 3 and 0 < v[0] - w[2] < 30
                for v in words
            )
        ),
        None,
    )
    if hdr:
        below = [
            (w[1], w[0], w[4])
            for w in words
            if hdr[1] + 2 < w[1] < hdr[1] + 25
        ]
        for yy, xx, tok in sorted(below):
            if re.fullmatch(r"\d{2}/\d{2}/\d{4}", tok):
                rec.invoice_date = parse_date(tok)
                for w in words:
                    if w[4] == tok and abs(w[0] - xx) < 0.6 and abs(w[1] - yy) < 0.6:
                        rec.mark("invoice_date", 0, w)
                        break
                break
        # The invoice number is the right-most long number on that same line.
        nums = sorted(
            (w for w in below if re.fullmatch(r"\d{9,}", w[2])),
            key=lambda w: w[1],
        )
        if nums:
            rec.invoice_no = nums[-1][2]
            for w in words:
                if w[4] == nums[-1][2] and abs(w[0] - nums[-1][1]) < 0.6:
                    rec.mark("invoice_no", 0, w)
                    break

    if not (rec.invoice_no and rec.invoice_date):
        m = re.search(
            r"ACCOUNT NO\.\s*\n\s*INVOICE DATE\s*\n\s*INVOICE NO\.\s*\n"
            r"\s*(\d+)\s*\n\s*(\d{2}/\d{2}/\d{4})\s*\n\s*(\d+)",
            text,
        )
        if m:
            rec.invoice_date = rec.invoice_date or parse_date(m.group(2))
            rec.invoice_no = rec.invoice_no or m.group(3)

    # Shipdate and Order Date sit in a labelled band lower down. Both are
    # collected so the month check can see an order placed in the prior month.
    for label_seq, name in ((("SHIPDATE",), "ship"), (("ORDER", "DATE"), "order")):
        anchors = [
            x
            for x in words
            if x[4] == label_seq[0]
            and (
                len(label_seq) == 1
                or any(
                    v[4] == label_seq[1]
                    and abs(v[1] - x[1]) < 3
                    and 0 < v[0] - x[2] < 30
                    for v in words
                )
            )
        ]
        for a in anchors:
            hit = [
                x
                for x in words
                if a[1] + 2 < x[1] < a[1] + 25
                and abs(x[0] - a[0]) < 40
                and re.fullmatch(r"\d{2}/\d{2}/\d{4}", x[4])
            ]
            if hit:
                rec.all_dates[name] = parse_date(hit[0][4])
                break

    # Quantity is in THOUSANDS of cigarettes, in the "THOUSAND CIGT" column of
    # the totals block.
    #
    # Multi-page invoices print that box on EVERY page but fill it in only on
    # the last one - earlier pages carry an empty box and the line items run on
    # under "* BROUGHT FORWARD *". So walk the pages backwards and take the
    # first value found: that is the grand total, not a per-page subtotal.
    #
    # The column's x-position shifts between documents, so measure the window
    # from the label's own position rather than hardcoding it.
    thousands = None
    for pno in range(len(doc) - 1, -1, -1):
        page = doc[pno]
        label = next(
            (w for w in page.get_text("words") if w[4] == "CIGT"), None
        )
        if not label:
            continue
        val, word = value_below(
            page,
            ["THOUSAND", "CIGT"],
            label[0] - 35,
            label[2] + 35,
            max_dy=40,
            want_word=True,
        )
        if val:
            thousands = float(val)
            rec.mark("cigarettes", pno, word)
            if len(doc) > 1:
                rec.notes.append(
                    f"{len(doc)}-page invoice; total read from last page"
                )
            break
    if thousands is not None:
        rec.cigarettes = int(round(thousands * 1000))

    rec.received_date = rec.invoice_date


def extract(path):
    rec = Extracted(path)
    doc = fitz.open(path)
    text = "".join(p.get_text() for p in doc)

    reason, cancels = detect_credit(text)
    rec.cancels = cancels
    if reason:
        rec.is_credit = True
        rec.notes.append(f"CREDIT: {reason}")

    nocig = detect_non_cigarette(text)
    if nocig:
        rec.no_cigarettes = True
        rec.notes.append(nocig)

    # Pick the parser from what the invoice says, not what the file is called:
    # a portal download may arrive renamed (inv.pdf, invoice(3).pdf), and the
    # filename is only a fallback when the text is unexpectedly unreadable.
    base = rec.name
    if "Commonwealth Brands" in text or "Invoice No. / Date:" in text:
        kind = "itg"
    elif "Date of Document" in text or "PhilipMorris" in text.replace(" ", ""):
        kind = "pm"
    elif "RJRT" in text or "SFNTC" in text or "THOUSAND CIGT" in text:
        kind = "rjr"
    elif base.startswith("INV_LORL"):
        kind = "itg"
    elif re.match(r"Invoice_\d{4}-\d{2}-\d{2}T", base):
        kind = "pm"
    elif re.match(r"Invoice_\d+\.pdf$", base):
        kind = "rjr"
    else:
        kind = None

    try:
        if kind == "itg":
            parse_itg(doc, text, rec)
        elif kind == "pm":
            parse_pm(doc, text, rec)
        elif kind == "rjr":
            parse_rjr_family(doc, text, rec)
        else:
            rec.notes.append("unrecognised invoice layout")
    except Exception as exc:  # keep going; report the bad file
        rec.notes.append(f"parse error: {exc}")
    finally:
        doc.close()

    # An invoice that parsed cleanly but carries no cigarette total sold only
    # other tobacco products (e.g. roll-your-own pouches billed by weight).
    # Those do not belong on Schedule A. An invoice that mixes pouches with
    # cigarettes still has a total, so it is kept with that count.
    if (
        not rec.no_cigarettes
        and not rec.cigarettes
        and rec.vendor
        and rec.invoice_no
        and rec.invoice_date
    ):
        rec.no_cigarettes = True
        rec.notes.append("no cigarette total on invoice (other tobacco products)")

    # Cross-check the invoice number against the filename, where the filename
    # carries one. The two come from independent sources (the vendor's download
    # name vs the printed header), so a disagreement means the header was
    # misread and the row should not be trusted.
    if rec.invoice_no:
        m = re.match(r"Invoice_(\d+)\.pdf$", rec.name)
        from_name = None
        if m:
            from_name = m.group(1)
        elif rec.name.startswith("INV_LORL"):
            from_name = rec.name.rsplit("_", 1)[1].split(".")[0].lstrip("0")
        if from_name and str(rec.invoice_no) != from_name:
            rec.notes.append(
                f"invoice number {rec.invoice_no} disagrees with filename "
                f"{from_name} - check the header"
            )

    return rec


# --------------------------------------------------------------------------
# Spreadsheet output
# --------------------------------------------------------------------------

HEADER_ROW = 2
FIRST_DATA_ROW = 3


def find_template(folder):
    cands = [
        p
        for p in glob.glob(os.path.join(folder, "TemplateFormCT*.xlsx"))
        if "ref" not in os.path.basename(p).lower()
        and not os.path.basename(p).startswith("~$")
    ]
    if not cands:
        return None
    # Prefer the month-specific file over any other.
    cands.sort(key=lambda p: len(os.path.basename(p)))
    return cands[0]


KNOWN_VENDORS = {VENDOR_ITG, VENDOR_PM, VENDOR_RJR, VENDOR_SFNTC}


def write_schedule_a(template, records, outpath):
    wb = openpyxl.load_workbook(template)
    ws = wb["Schedule A"]

    # Rows for vendors we do not read from PDFs (JTI, Liggett and any other
    # paper invoice) are typed in by hand - keep them and re-append below.
    manual = []
    for row in ws.iter_rows(
        min_row=FIRST_DATA_ROW, max_row=max(ws.max_row, FIRST_DATA_ROW), max_col=6
    ):
        vals = [c.value for c in row]
        if any(v is not None for v in vals):
            vendor = (vals[3] or "").strip()
            if vendor and vendor not in {v.strip() for v in KNOWN_VENDORS}:
                manual.append(vals)
        for cell in row:
            cell.value = None

    # Group by vendor, then by invoice number, matching the existing layout.
    order = [VENDOR_ITG, VENDOR_PM, VENDOR_RJR, VENDOR_SFNTC]
    records = sorted(
        records,
        key=lambda r: (
            order.index(r.vendor) if r.vendor in order else len(order),
            r.invoice_date or dt.datetime.min,
        ),
    )

    row = FIRST_DATA_ROW
    for r in records:
        ws.cell(row=row, column=1, value=r.received_date).number_format = "m/d/yyyy"
        ws.cell(row=row, column=2, value=r.invoice_date).number_format = "m/d/yyyy"
        ws.cell(row=row, column=3, value=int(r.invoice_no))
        ws.cell(row=row, column=4, value=r.vendor)
        ws.cell(row=row, column=5, value=r.cigarettes)
        row += 1

    written = row - FIRST_DATA_ROW

    # Put the hand-entered rows back at the bottom.
    for vals in manual:
        for col, val in enumerate(vals, start=1):
            cell = ws.cell(row=row, column=col, value=val)
            if isinstance(val, dt.datetime):
                cell.number_format = "m/d/yyyy"
        row += 1

    wb.save(outpath)
    return written, len(manual)



MONTHS = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6, "july": 7,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def filing_month(folder):
    """
    Guess the filing month from the folder name, e.g. "cigarettes sep 26" -> 9.

    Used only for the month-boundary sanity check; returns None if unsure.
    """
    name = os.path.basename(folder).lower()
    for key in sorted(MONTHS, key=len, reverse=True):
        if re.search(rf"\b{key}", name):
            return MONTHS[key]
    return None


def check_month_boundary(records, month):
    """
    Flag invoices whose dates do not all sit inside the filing month.

    A purchase is reported in the month it was RECEIVED, so an invoice dated
    30 Sep but received 1 Oct belongs to the October filing. Every date printed
    on the invoice is checked, not just the two that get filed: an order placed
    29 Jun against a 1 Jul invoice is worth seeing before the return goes in.
    The user filters this when downloading; this is a second pair of eyes.
    """
    out = []
    for r in records:
        reasons = []

        # The dates that are actually filed decide the month.
        for name, value in (
            ("received", r.received_date),
            ("invoice", r.invoice_date),
        ):
            if value and value.month != month:
                reasons.append(f"{name} {value:%m/%d} is outside the filing month")

        if (
            not reasons
            and r.invoice_date
            and r.received_date
            and r.invoice_date.month != r.received_date.month
        ):
            reasons.append(
                f"invoice {r.invoice_date:%m/%d} and received "
                f"{r.received_date:%m/%d} fall in different months"
            )

        # The remaining dates do not change the filing, so they are mentioned
        # only as context once something above is already in question.
        others = sorted(
            f"{label} {value:%m/%d}"
            for label, value in r.all_dates.items()
            if value and value.month != month
        )
        if reasons and others:
            reasons.append("also outside this month: " + ", ".join(others))
        elif others and not reasons:
            reasons.append(
                "filed dates are in this month, but " + ", ".join(others)
            )

        if reasons:
            # "hard" means a date that is actually filed falls outside the
            # month, so the invoice belongs to another return. A "soft" flag is
            # only an order or billing date from the previous month, which is
            # normal and does not move the purchase.
            hard = any("outside the filing month" in x for x in reasons) or any(
                "different months" in x for x in reasons
            )
            out.append((r, "; ".join(reasons), "hard" if hard else "soft"))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("folder", help="month folder, e.g. 'cigarettes sep 26'")
    ap.add_argument(
        "--write", action="store_true", help="write results into the xlsx template"
    )
    ap.add_argument(
        "--out", help="output xlsx path (default: <template>_filled.xlsx)"
    )
    ap.add_argument(
        "--keep-out-of-month",
        action="store_true",
        help="keep invoices whose filed dates fall outside the filing month "
        "(by default they are excluded, as they belong to another return)",
    )
    ap.add_argument(
        "--received-date",
        choices=["delivery", "invoice"],
        default="delivery",
        help="what to put in the Received Date column: the delivery date "
        "printed on the invoice (default), or the invoice date",
    )
    args = ap.parse_args()

    folder = args.folder.rstrip("/")
    if not os.path.isdir(folder):
        sys.exit(f"no such folder: {folder}")

    pdfs = sorted(glob.glob(os.path.join(folder, "done", "*.pdf")))
    pdfs += sorted(glob.glob(os.path.join(folder, "*.pdf")))
    pdfs = [p for p in pdfs if "MassTaxConnect" not in os.path.basename(p)]
    if not pdfs:
        sys.exit(f"no invoice PDFs found under {folder}")

    records = [extract(p) for p in pdfs]

    if args.received_date == "invoice":
        for r in records:
            if r.invoice_date:
                r.received_date = r.invoice_date

    good = [r for r in records if r.ok]
    credits = [r for r in records if r.is_credit]
    nocigs = [r for r in records if r.no_cigarettes and not r.is_credit]
    bad = [
        r
        for r in records
        if not r.ok and not r.is_credit and not r.no_cigarettes
    ]

    # Duplicate invoice numbers (same invoice saved twice, e.g. in done/ and loose)
    seen = {}
    dups = []
    unique = []
    for r in good:
        key = (r.vendor, str(r.invoice_no))
        if key in seen:
            dups.append((r, seen[key]))
        else:
            seen[key] = r
            unique.append(r)

    # A credit memo reverses the invoice it cancels, so drop that original too:
    # the pair nets to zero and neither belongs on Schedule A.
    cancelled = {str(r.cancels) for r in credits if r.cancels}
    reversed_out = [r for r in unique if str(r.invoice_no) in cancelled]
    unique = [r for r in unique if str(r.invoice_no) not in cancelled]

    month = filing_month(folder)
    boundary = check_month_boundary(unique, month) if month else []
    out_of_month = [b for b in boundary if b[2] == "hard"]

    if out_of_month and not args.keep_out_of_month:
        drop = {id(b[0]) for b in out_of_month}
        unique = [r for r in unique if id(r) not in drop]

    print(f"=== {folder} ===")
    print(f"PDFs scanned:        {len(pdfs)}")
    print(f"Purchases extracted: {len(unique)}")
    print(f"Credit memos:        {len(credits)}")
    print(f"Reversed by credit:  {len(reversed_out)}")
    print(f"Non-cigarette docs:  {len(nocigs)}")
    print(f"Duplicates skipped:  {len(dups)}")
    print(f"Needs review:        {len(bad)}")
    print()

    by_vendor = {}
    for r in unique:
        by_vendor.setdefault(r.vendor, []).append(r)
    print(f"{'Vendor':<20}{'Invoices':>9}{'Cigarettes':>14}")
    total = 0
    for v in sorted(by_vendor):
        n = sum(x.cigarettes for x in by_vendor[v])
        total += n
        print(f"{v:<20}{len(by_vendor[v]):>9}{n:>14,}")
    print(f"{'TOTAL':<20}{len(unique):>9}{total:>14,}")
    print()

    print("Invoice detail:")
    print(
        f"  {'Received':<11}{'Inv date':<11}{'Invoice no':<13}{'Vendor':<20}{'Cigs':>9}"
    )
    for r in sorted(unique, key=lambda r: (r.vendor or "", r.invoice_date)):
        print(
            f"  {r.received_date:%m/%d/%Y} {r.invoice_date:%m/%d/%Y} "
            f"{str(r.invoice_no):<13}{r.vendor:<20}{r.cigarettes:>9,}"
            + ("   <- " + "; ".join(r.notes) if r.notes else "")
        )

    if credits:
        print("\n*** CREDIT MEMOS - excluded from Schedule A, please verify ***")
        for r in credits:
            qty = f"{r.cigarettes:,} cigs" if r.cigarettes else "qty n/a"
            print(f"  {r.name}: invoice {r.invoice_no} ({qty}) - {'; '.join(r.notes)}")
        if reversed_out:
            print("  also removed the originals these credits cancel:")
            for r in reversed_out:
                print(
                    f"    invoice {r.invoice_no} {r.vendor} "
                    f"{r.cigarettes:,} cigs ({r.name})"
                )

    if nocigs:
        print("\nNon-cigarette documents - correctly excluded from Schedule A:")
        for r in nocigs:
            print(f"  {r.name}: invoice {r.invoice_no} - {'; '.join(r.notes)}")

    if dups:
        print("\nDuplicate invoice numbers (kept the first):")
        for r, first in dups:
            print(f"  {r.name} duplicates {first.name} (invoice {r.invoice_no})")

    if out_of_month:
        verb = "kept (--keep-out-of-month)" if args.keep_out_of_month else "EXCLUDED"
        print(f"\n*** OUTSIDE THE FILING MONTH - {verb} ***")
        for r, why, _ in out_of_month:
            print(f"  invoice {r.invoice_no} {r.vendor.strip()}: {why} ({r.name})")
        if not args.keep_out_of_month:
            print("  these belong to another month's return")

    soft = [b for b in boundary if b[2] == "soft"]
    if soft:
        print("\nOrder/billing dates from another month - kept, for information:")
        for r, why, _ in soft:
            print(f"  invoice {r.invoice_no} {r.vendor.strip()}: {why}")

    if bad:
        print("\n*** NEEDS REVIEW - not written ***")
        for r in bad:
            print(
                f"  {r.name}: vendor={r.vendor} inv={r.invoice_no} "
                f"date={r.invoice_date} cigs={r.cigarettes} {'; '.join(r.notes)}"
            )

    if args.write:
        template = find_template(folder)
        if not template:
            sys.exit("no TemplateFormCT*.xlsx found in folder")
        out = args.out or template.replace(".xlsx", "_filled.xlsx")
        if os.path.abspath(out) == os.path.abspath(template):
            shutil.copy2(template, template + ".bak")
            print(f"\nbacked up original to {template}.bak")
        n, kept = write_schedule_a(template, unique, out)
        print(f"\nwrote {n} rows to Schedule A of {out}")
        if kept:
            print(f"kept {kept} hand-entered row(s) for paper invoices")
        print("Remember to add any paper invoices (JTI, Liggett, etc.) by hand.")
    else:
        print("\n(report only - rerun with --write to fill the template)")


if __name__ == "__main__":
    main()
