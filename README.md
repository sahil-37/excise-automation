# Excise Return Prep

Automates the monthly Massachusetts tobacco excise return for a wholesale
distributor. Vendor invoices arrive as PDFs from four manufacturers, each in a
different layout; the figures have to be transcribed into the state's Form CT-1
workbook by the 20th of the following month. This reads the PDFs, pulls the
four values the return needs, and fills the schedule — with a review UI that
shows each number boxed on the page it came from.

Validated against four months already filed by hand: **111 of 111 rows match on
cigarette count and vendor.**

![Invoice overview](docs/screenshots/01-overview.png)

## Why it is not just "parse the PDF"

Most of the work is in the cases where a naive reading is confidently wrong.

**Credit memos look identical to purchases.** A credit for a cancelled order
prints its quantities as *positive* numbers — reading it as an invoice adds a
174,000-cigarette purchase that never happened. They are caught by their
markers, and when one names the invoice it cancels, that original is removed
too, so the pair nets to zero.

**Multi-page invoices print the totals box on every page but fill it only on
the last.** Page 1 shows an empty box, and the line items continue under
`* BROUGHT FORWARD *`. Reading page 1 finds nothing; summing the line items
double-counts the carried-forward rows.

![Multi-page invoice](docs/screenshots/03-multipage.png)

*Page 2 of a two-page invoice. `144.0` under THOUSAND CIGT is boxed; the
adjacent case count and ship weight are not.*

**Every vendor prints several dates and they disagree.** ITG shows four within
a few lines of each other — invoice, billing, order, cust order. The order date
differs from the invoice date in **all 62** ITG invoices and **all 38**
RJR/Santa Fe ones, often falling in the previous month. Each date is anchored
to its own printed label.

**The text layer is not in reading order.** These PDFs emit text in an
inconsistent sequence — one vendor's files list every label in one block and
every value in another — so values are located by *position on the page*, with
each column window measured from its own header. Position is what stays stable
across months.

**Units differ by vendor.** ITG and Philip Morris print a cigarette count;
RJR and Santa Fe print thousands, so `24.00` means 24,000.

## Verification you can see

Every extracted value is drawn as a box on the page it was read from, using the
coordinates the parser actually used — not a text search after the fact. So a
glance confirms the right field was taken.

![Highlighted invoice](docs/screenshots/02-highlight-itg.png)

*Invoice number and invoice date boxed; the Billing Date and Order Date
immediately below are left alone. At the foot, Total Cigarettes is boxed and
Total Quantity is not.*

Nothing is dropped silently. Credit memos, the invoices they reverse,
duplicates, fee-only documents, other-tobacco invoices and anything that fails
to parse all collect under **Set aside**, each with its reason and its own
viewable page.

![Set aside](docs/screenshots/04-set-aside.png)

## Filing-month rule

A purchase belongs to the month it was **received**, so an invoice dated 30 Sep
received 1 Oct belongs to the October return. Every date on the invoice is
read, and the check distinguishes two cases:

- **Excluded** — a date that gets filed (invoice or received) is outside the
  month, so the invoice belongs to another return.
- **Noted** — only an order or billing date is outside. Routine (ordered 31
  Aug, invoiced 1 Sep), so the invoice is kept and the dates are listed.

Without that distinction one month would have lost two legitimate invoices
whose order dates fell in the prior month. If the wrong month is selected the
return comes out empty rather than quietly wrong.

## Running it

```bash
pip install -r requirements.txt
python server.py          # then open http://127.0.0.1:8000
```

Drop in a month's invoice PDFs (or a zip), pick the filing month, press
Extract, then **Fill template** to download the completed workbook.

Command line, for the same thing without the UI:

```bash
python extract_invoices.py "cigarettes oct 26"           # report only
python extract_invoices.py "cigarettes oct 26" --write   # fill the template
```

The report is the point — read it before writing anything.

### E-cigarettes

A second return, filed from a sales-system CSV export rather than PDFs. Rows
are split by state: Massachusetts to Schedule C, everything else to Schedule
B-2. Verified against a filed month: **1,782 cells identical, 0 different.**

![E-cigarette tab](docs/screenshots/06-ecig-tab.png)

```bash
python ecig.py "oct ecig dump.csv" "Template E-Cigs.xlsx"
```

### Downloading invoices

```bash
python fetch_invoices.py "cigarettes oct 26" --vendor itg
```

Opens a browser with a saved profile. **You sign in yourself** — the script
never handles credentials and types nothing into the page. Every PDF the portal
serves is captured, including ones that open in a viewer tab. Logging in is
deliberately not automated: scripting three separate vendor portals would mean
storing credentials and would break silently when a site changes, which is the
worst failure mode for a tax filing.

`--audit` reports what a folder holds per vendor and flags unusual gaps,
measured against each vendor's own rhythm — ITG invoices near-daily, Philip
Morris weekly, Santa Fe irregularly, so a fixed "every weekday" rule would be
all false alarms.

![Dark theme](docs/screenshots/05-dark-theme.png)

## How it was validated

Cross-checked against four months of returns already prepared by hand:

| Check | Result |
|---|---|
| Cigarette count | 111 / 111 |
| Vendor | 111 / 111 |
| Invoice date | 110 / 111 |
| Invoice no. vs filename (independent sources) | 100 / 100 |
| Date field coverage | every date on all 126 invoices |
| E-cig schedule vs filed return | 1,782 cells, 0 differences |

The single invoice-date difference is a typo in the hand-filled sheet (it reads
5/17; the invoice reads 5/27), confirmed by opening the PDF.

Two bugs surfaced only because output was diffed against real filed returns
rather than eyeballed: quantities were being written as **text** instead of
numbers, so the schedule's totals would not have added up; and the parser was
chosen by **filename**, so an invoice saved under a different name silently
produced nothing.

## Layout

| File | |
|---|---|
| `extract_invoices.py` | PDF parsing, vendor rules, exclusions, Schedule A output |
| `server.py` | FastAPI backend — upload, page rendering, export |
| `ui.html` | Review interface |
| `ecig.py` | E-cigarette schedules from the CSV export |
| `fetch_invoices.py` | Browser-assisted download and folder audit |

Python 3.11+, PyMuPDF, openpyxl, FastAPI, pandas. No OCR — every invoice has a
real text layer, so values are read directly, which is both faster and more
reliable than recognising digits in a quantity.

## Notes

Invoices, filled returns and sales exports are business records and are not in
this repository. The screenshots use sample invoices in which the distributor's
name, address, account and licence numbers, every reference number (invoice,
order, purchase order, bill of lading) and every price are made up.

Written for one distributor's filing workflow. The vendor rules match the four
manufacturers' invoice layouts as they stand; a new vendor or a changed layout
is reported for review rather than guessed at.
