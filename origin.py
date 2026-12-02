"""
origin.py - Check Origin (Flask Blueprint, mounted at /origin)
=============================================================
Self-contained: this file carries a clone of every function in app.py
(PKG counter parsers, Excel builder, background jobs, combine) PLUS the new
Check Origin logic, so it never imports from app.py (no circular imports).

Hook it up in app.py with just two lines:

    from origin import origin_bp
    app.register_blueprint(origin_bp)

Routes (all under /origin):
    GET  /origin                      page with 3 tabs
    POST /origin/check                Check Origin (new)
    POST /origin/count                Count PKG   (clone of /count)
    GET  /origin/status/<job_id>      job progress (both of the above)
    GET  /origin/download/<id>        Excel report
    POST /origin/combine              Combine PDFs (clone of /combine)
    GET  /origin/download_combine/<id>
"""

import os
import re
import io
import gc
import uuid
import shutil
import threading
from collections import OrderedDict
from combinepdf import combine

from flask import Blueprint, request, render_template, send_file, jsonify
import pdfplumber
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

origin_bp = Blueprint("origin", __name__, url_prefix="/origin")

# Same uploads folder as app.py, so files are shared/cleaned together.
UPLOAD_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

# ---------------------------------------------------------------------------
# BACKGROUND JOB STORE (PKG Counter)
# ---------------------------------------------------------------------------
# Large batches of PDFs can take longer to process than Render's/gunicorn's
# request timeout allows. Rather than making the browser hold one huge HTTP
# request open the whole time (which is what was timing out), /count now
# returns almost immediately with a job_id, a background thread does the
# actual parsing, and the browser polls /count/status/<job_id> for progress.
#
# JOBS is a plain in-memory dict. This is fine as long as the app runs as a
# single gunicorn worker (see the Start Command note above) - if you ever
# scale to multiple workers/instances, move this to Redis or a database so
# all workers can see the same job state.
JOBS = {}
JOBS_LOCK = threading.Lock()


def _set_job(job_id, **kwargs):
    with JOBS_LOCK:
        JOBS[job_id].update(kwargs)


def _process_count_job(job_id, saved_files):
    """
    Runs in a background thread. saved_files is a list of
    (temp_path, original_filename) tuples already written to disk by the
    /count route (so the HTTP request itself can return immediately).

    Two-phase processing:
      1. Parse every file individually (PKL or INV, auto-detected) into a
         lightweight "parsed" dict - this never fails because two files
         are related to each other, only because a single file is
         unreadable.
      2. build_merged_entries() groups those parsed files by shipment
         (Invoice No., or a fallback ID from the filename) and merges any
         matching PKL + INV pair into one entry before Excel/preview
         building happens.
    """
    parsed_files = []
    preview_errors = {}
    total = len(saved_files)

    try:
        for idx, (temp_path, filename) in enumerate(saved_files, start=1):
            _set_job(job_id, status="processing",
                     progress_done=idx - 1, progress_total=total,
                     current_file=filename)
            try:
                doc_type = detect_doc_type(temp_path)
                if doc_type == "invoice":
                    records, header = parse_invoice(temp_path)
                    parsed_files.append({
                        "type": "invoice",
                        "filename": filename,
                        "ship_to": header["ship_to"],
                        "invoice_no": header["invoice_no"],
                        "records": records,
                    })
                else:
                    records, packages, ship_to, invoice_no = parse_packing_list(
                        temp_path)
                    summary, package_names = summarize_by_name(records)
                    parsed_files.append({
                        "type": "packing_list",
                        "filename": filename,
                        "ship_to": ship_to,
                        "invoice_no": invoice_no,
                        "summary": summary,
                        "packages": packages,
                        "package_names": package_names,
                    })
            except Exception as file_err:
                # Don't let one bad/unreadable PDF kill the whole batch -
                # record it and keep going.
                preview_errors[filename] = str(file_err)
            finally:
                try:
                    os.remove(temp_path)
                except OSError:
                    pass
                # Release pdfplumber's internal buffers for this file
                # before moving on, so memory doesn't climb across a big
                # batch.
                gc.collect()

        _set_job(job_id, progress_done=total)

        all_results = build_merged_entries(parsed_files)

        if not all_results and not preview_errors:
            _set_job(job_id, status="error",
                     error="No valid PDF data extracted.")
            return

        preview = []
        for filename, err in preview_errors.items():
            preview.append({"filename": filename, "error": err})

        grand_pkg = 0
        grand_nw = 0.0
        grand_gw = 0.0
        grand_amount = 0.0

        for filename, summary, packages, package_names, ship_to, invoice_amount in all_results:
            total_nw = sum(p["nw"] for p in packages.values())
            total_gw = sum(p["gw"] for p in packages.values())

            preview.append({
                "filename": filename,
                "ship_to": ship_to,
                "items": [
                    {"itemno": r["itemno"],
                        "desc": display_name(r["custitem"], r["desc"]),
                        "pkg": r["count"], "qty": r["total_qty"],
                        "unit_price": r.get("unit_price", ""),
                        "amount": r.get("amount", "")}
                    for r in summary
                ],
                "packages": [
                    {"cml": p["cml"], "name": package_names.get(key, ""),
                     "nw": p["nw"], "gw": p["gw"]}
                    for key, p in packages.items()
                ],
                "total_pkg": len(packages),
                "total_nw": round(total_nw, 3),
                "total_gw": round(total_gw, 3),
                "total_amount": round(invoice_amount, 2),
            })

            grand_pkg += len(packages)
            grand_nw += total_nw
            grand_gw += total_gw
            grand_amount += invoice_amount

        excel_buffer = build_excel(all_results)
        report_id = uuid.uuid4().hex
        report_path = os.path.join(UPLOAD_DIR, f"{report_id}.xlsx")
        with open(report_path, "wb") as out:
            out.write(excel_buffer.getvalue())

        _set_job(
            job_id,
            status="done",
            preview=preview,
            download_id=report_id,
            grand_total_pkg=grand_pkg,
            grand_total_nw=round(grand_nw, 3),
            grand_total_gw=round(grand_gw, 3),
            grand_total_amount=round(grand_amount, 2),
        )
    except Exception as e:
        _set_job(job_id, status="error", error=str(e))


# ---------------------------------------------------------------------------
# PDF PARSING (PKG Counter) - Packing List template
# ---------------------------------------------------------------------------

# CML No.   Volume(m3)   Net Weight(kg)   Gross Weight(kg)
# Strict form: CML No. is immediately followed by the three numbers, with
# nothing else in between, e.g. "STG002608060339 0.005 1.200 1.525"
CML_RE = re.compile(
    r'^(?P<cml>\S+)\s+(?P<vol>[\d.]+)\s+(?P<nw>[\d.,]+)\s+(?P<gw>[\d.,]+)$')

# Looser CML line variant: some templates (e.g. DENSO's "Return Style Code"
# layout) put a free-text field between the CML No. and the trailing
# Volume/Net Weight/Gross Weight numbers, e.g.:
#   "DTG0T11C607240160 PLASTIC PACKAGING (Plastic Slipsheet) 1.156 170.000 170.000"
# This is only tried after CML_RE *and* the item/model line patterns below
# have all failed to match, so it can never swallow an item/model line.
CML_RE_LOOSE = re.compile(
    r'^(?P<cml>\S+)\s+.+?\s+(?P<vol>[\d.]+)\s+(?P<nw>[\d.,]+)\s+(?P<gw>[\d.,]+)$')

# "Normal" template: Customer Order No. Item No. PKG UNIT QTY Total N/W(kg) No. of Cartons
# all on one line, and the order no. looks like "...K123".
ORDER_RE = re.compile(
    r'^(?P<order>\S+K\d+)\s+(?P<itemno>\S+)\s+(?P<unit>\S+)\s+'
    r'(?P<qty>[\d,]+)\s+(?P<totalnw>[\d.,]+)\s+(?P<cartons>\d+)$'
)

# Some templates (e.g. DENSO (Thailand)) put Item No. / UNIT / QTY / Total N/W
# on their own line with NO order number and NO cartons value, e.g.:
#   "TG022108-00509B pcs 60 1.200"
# The Customer Order No. then shows up on the FOLLOWING line together with
# the Description (Customer Item No. is left blank), e.g.:
#   "TG022108-0050 SWITCH THERMO"
ITEM_LINE_RE = re.compile(
    r'^(?P<itemno>\S+)\s+(?P<unit>\S+)\s+(?P<qty>[\d,]+)\s+(?P<totalnw>[\d.,]+)$'
)
ORDER_DESC_RE = re.compile(r'^(?P<order>\S+)\s+(?P<desc>.+)$')

# "Return Style Code" template: Model line has an extra per-unit N/W(kg)
# column before the Total N/W(kg), e.g. "N73T pcs 10 16.700 167.000", with
# only a plain description following (no order/customer-item number), e.g.
# "PLASTIC PACKAGING". Item No. is left blank in this template, so "Model"
# (e.g. "N73T") is used as the item number.
MODEL_LINE_RE = re.compile(
    r'^(?P<itemno>\S+)\s+(?P<unit>\S+)\s+(?P<qty>[\d,]+)\s+'
    r'(?P<nw_unit>[\d.,]+)\s+(?P<totalnw>[\d.,]+)$'
)

# "KN127314-3110 TUBE" -> custitem + desc, both on the same line.
# Require the first token to contain a digit so it looks like an item code
# (otherwise a plain description like "SWITCH THERMO" would get wrongly
# split into custitem="SWITCH" desc="THERMO").
DESC_RE = re.compile(r'^(?P<custitem>\S*\d\S*)\s+(?P<desc>.+)$')

HEADER_PREFIXES = (
    "CML No.", "Customer Order No.", "Customer Item No.",
    "Page", "Total Package", "Model",
    "Phone", "Fax", "Tel", "Tel.", "Email",
)

# Marker used to find the "Ship to" company name on page 1.
SHIP_TO_MARKER_RE = re.compile(r'Ship\s*to', re.IGNORECASE)
COMPANY_HINT_RE = re.compile(r'CO\.,?\s*LTD', re.IGNORECASE)

# "Invoice No." line on the cover page - present on both packing lists and
# invoices in this document family, and is the primary key used to match a
# PKL to its INV. Anchored to line-start so it doesn't match "Ref Invoice
# No." (which has no value on the same line in these templates anyway).
INVOICE_NO_RE = re.compile(r'^Invoice No\.\s*(\S+)')


def extract_ship_to(first_page_text):
    """
    Detects the "Ship to" company / factory name from the raw text of a
    packing list's (or invoice's) first page.

    pdfplumber often merges the "Sold to"/"Consignee" and "Ship to" table
    columns onto the same line (since they sit at the same y-position in
    the PDF), e.g.:

        Ship to Document Information DENSO (THAILAND) CO., LTD.
        DENSO (THAILAND) CO., LTD. Document Type NORMAL ...

    So instead of taking a whole line, we find the "Ship to" marker and
    then grab text up to (and including) the *first* "CO., LTD." style
    company suffix that follows it - that's the factory name, and it
    stops before any of the following merged-in text.

    Returns the company name (e.g. "DENSO (THAILAND) CO., LTD.") or
    "Unknown" if it can't be found, so a PDF with an unrecognised layout
    still gets grouped (under "Unknown") instead of crashing the report.
    """
    text = " ".join(first_page_text.split()
                    )  # collapse all whitespace/newlines

    m = SHIP_TO_MARKER_RE.search(text)
    if not m:
        return "Unknown"

    tail = text[m.end():]
    # "Document Information" is the merged-in column header next to "Ship to" - drop it.
    tail = re.sub(r'^\s*Document Information\s*',
                  '', tail, flags=re.IGNORECASE)

    company_match = re.match(r'\s*(.*?CO\.,?\s*LTD\.?)', tail, re.IGNORECASE)
    if company_match:
        return company_match.group(1).strip()

    return "Unknown"


def extract_invoice_no(first_page_text):
    """Finds the "Invoice No." value on a cover page. Works the same way
    for both packing lists and invoices, since both carry this field."""
    for raw_line in first_page_text.split("\n"):
        m = INVOICE_NO_RE.match(raw_line.strip())
        if m:
            return m.group(1)
    return "Unknown"


def parse_packing_list(pdf_path):
    """
    Parses a packing list PDF exactly as before (CML No. / PKG / weight
    breakdown) - the only addition is also reading the "Invoice No." off
    the cover page, so this shipment can be matched to its invoice later.

    Returns (records, packages, ship_to, invoice_no)

    records    - one dict per order line (used for the item summary sheet).
                 Always has both "custitem" and "desc" filled in as best
                 as possible (desc may be "" if truly not found anywhere).
    packages   - OrderedDict keyed by CML No., each value:
                 {"cml": ..., "vol": float, "nw": float, "gw": float}
                 (used for the combined PKG weight sheet)
    ship_to    - detected Ship To company / factory name (string), used
                 to group the PKG Summary sheet by factory.
    invoice_no - detected Invoice No. (string, "Unknown" if not found),
                 used to match this packing list to its invoice.
    """
    lines = []
    ship_to = "Unknown"
    invoice_no = "Unknown"
    with pdfplumber.open(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf.pages):
            text = page.extract_text() or ""
            if page_idx == 0:
                ship_to = extract_ship_to(text)
                invoice_no = extract_invoice_no(text)
            for raw_line in text.split("\n"):
                line = raw_line.strip()
                if not line:
                    continue
                if line.startswith(HEADER_PREFIXES):
                    continue
                lines.append(line)
            # pdfplumber caches each page's parsed layout objects (chars,
            # lines, images, etc.) for the lifetime of the `pdf` object.
            # On multi-page PDFs that adds up fast - release it as soon as
            # we're done reading this page's text.
            page.flush_cache()

    records = []
    packages = OrderedDict()
    cur_cml = None
    pending_order = None

    i = 0
    n = len(lines)
    while i < n:
        line = lines[i]

        m = CML_RE.match(line)
        if m:
            cur_cml = m.group("cml")
            packages[cur_cml] = {
                "cml": cur_cml,
                "vol": float(m.group("vol")),
                "nw": float(m.group("nw").replace(",", "")),
                "gw": float(m.group("gw").replace(",", "")),
            }
            i += 1
            continue

        m = ORDER_RE.match(line)
        if m:
            pending_order = m.groupdict()
            i += 1
            continue

        # Template variant: Model line with an extra per-unit N/W(kg) column,
        # e.g. "N73T pcs 10 16.700 167.000", followed by a plain description
        # line with no order/customer-item number, e.g. "PLASTIC PACKAGING".
        m = MODEL_LINE_RE.match(line)
        if m:
            info = m.groupdict()
            info.pop("nw_unit", None)
            info["cartons"] = "0"
            info["order"] = ""
            pending_order = info
            i += 1
            continue

        # Template variant: item info (itemno/unit/qty/totalnw) on its own
        # line, no order no. and no cartons - the order no. + description
        # come together on the next line.
        m = ITEM_LINE_RE.match(line)
        if m:
            item_info = m.groupdict()
            item_info["cartons"] = "0"
            item_info["order"] = ""
            consumed_next = False
            if i + 1 < n:
                nxt = lines[i + 1]
                if not CML_RE.match(nxt) and not CML_RE_LOOSE.match(nxt) and not ORDER_RE.match(nxt) \
                        and not MODEL_LINE_RE.match(nxt) and not ITEM_LINE_RE.match(nxt):
                    om = ORDER_DESC_RE.match(nxt)
                    if om:
                        item_info["order"] = om.group("order")
                        rec = dict(item_info)
                        rec["cml"] = cur_cml
                        rec["custitem"] = ""
                        rec["desc"] = om.group("desc").strip()
                        records.append(rec)
                        i += 2
                        consumed_next = True
            if not consumed_next:
                # No matching order/desc line followed - fall back to the
                # normal pending_order flow so we still capture something
                # instead of dropping the item.
                pending_order = item_info
                i += 1
            continue

        # Loose CML line (CML No. + free-text return style code + vol/nw/gw).
        # Only tried after the strict CML_RE and every item/model/order
        # pattern above have failed, so it can't accidentally swallow an
        # item or model line.
        m = CML_RE_LOOSE.match(line)
        if m:
            cur_cml = m.group("cml")
            packages[cur_cml] = {
                "cml": cur_cml,
                "vol": float(m.group("vol")),
                "nw": float(m.group("nw").replace(",", "")),
                "gw": float(m.group("gw").replace(",", "")),
            }
            i += 1
            continue

        if pending_order is not None:
            custitem = ""
            desc = ""

            m = DESC_RE.match(line)
            if m:
                custitem = m.group("custitem")
                desc = m.group("desc").strip()
                i += 1
            elif " " not in line:
                custitem = line
                i += 1
                if i < n:
                    nxt = lines[i]
                    if not CML_RE.match(nxt) and not CML_RE_LOOSE.match(nxt) and not ORDER_RE.match(nxt) \
                            and not MODEL_LINE_RE.match(nxt) and not ITEM_LINE_RE.match(nxt) \
                            and not nxt.startswith(HEADER_PREFIXES):
                        desc = nxt.strip()
                        i += 1
            else:
                desc = line.strip()
                i += 1

            rec = dict(pending_order)
            rec["cml"] = cur_cml
            rec["custitem"] = custitem
            rec["desc"] = desc
            records.append(rec)
            pending_order = None
            continue

        i += 1

    return records, packages, ship_to, invoice_no


def display_name(custitem, desc):
    desc = (desc or "").strip()
    if desc:
        return desc
    return (custitem or "").strip() or "(unknown)"


def summarize_by_name(records):
    cml_groups = OrderedDict()
    for r in records:
        cml_groups.setdefault(r["cml"], []).append(r)

    summary = OrderedDict()
    package_names = OrderedDict()

    for cml, lines in cml_groups.items():
        within = OrderedDict()
        for r in lines:
            key = (r["itemno"], r["desc"])
            if key not in within:
                within[key] = {
                    "itemno": r["itemno"], "desc": r["desc"], "custitem": r["custitem"],
                    "unit": r["unit"], "qty": 0, "netweight": 0.0,
                }
            within[key]["qty"] += int(r["qty"].replace(",", ""))
            within[key]["netweight"] += float(r["totalnw"].replace(",", ""))

        winner_key = max(within.keys(), key=lambda k: within[k]["netweight"])
        winner = within[winner_key]
        package_names[cml] = display_name(winner["custitem"], winner["desc"])

        for key, data in within.items():
            if key not in summary:
                summary[key] = {
                    "itemno": data["itemno"], "custitem": data["custitem"],
                    "desc": data["desc"], "unit": data["unit"],
                    "count": 0, "total_qty": 0,
                }
            summary[key]["total_qty"] += data["qty"]
            if key == winner_key:
                summary[key]["count"] += 1

    return list(summary.values()), package_names


# ---------------------------------------------------------------------------
# PDF PARSING (PKG Counter) - Invoice (INV) template
# ---------------------------------------------------------------------------
#
# DENSO-style invoices consist of:
#   - a cover page with Invoice No., Ship to, No. of PKG, Net/Gross Weight,
#     Volume, and a Total Amount (Net Amount + Freight + Insurance).
#   - one or more "INVOICE ATTACHED SHEET" pages listing line items, each
#     spread across a fixed 3-line group as pdfplumber extracts it:
#       Row A: "<Customer Order No. or Model>  <Customer Item No. or dims>  <Country>"
#       Row B: "<Description>  <Currency>"
#       Row C: "[Item No.]  <Unit>  <Qty>  <Unit Price>  <Amount>"
#     (Item No. on Row C is only present in some templates - when it's
#     missing, the first token of Row A doubles as the item code, mirroring
#     the same kind of "data lives in a different column depending on
#     template" fallback used in the packing-list parser above.)

# Lines to ignore on "INVOICE ATTACHED SHEET" pages - table headers,
# pagination, and the trailing "Total QTY ... Total Amount ..." line.
INVOICE_LINE_SKIP_PREFIXES = (
    "Page", "INVOICE ATTACHED SHEET", "Invoice No.", "Customer Order No.",
    "No.", "Description", "Model", "Item No.", "Total QTY",
)

# Row C: optional Item No., then Unit (letters only) Qty UnitPrice Amount.
# Anchored start-to-end so it can't accidentally match a header/footer line
# that happens to contain some of these tokens.
ITEM_PRICE_RE = re.compile(
    r'^(?:(?P<lineno>\d+)\s+)?(?:(?P<itemno>\S+)\s+)?(?P<unit>[A-Za-z]+)\s+(?P<qty>[\d,]+)\s+'
    r'(?P<unitprice>[\d.,]+)\s+(?P<amount>[\d.,]+)$'
)

PKG_COUNT_RE = re.compile(r'No\. of PKG\s+(\d+)')
NET_WEIGHT_RE = re.compile(r'Net Weight\s*\(kg\)\s+([\d,.]+)')
GROSS_WEIGHT_RE = re.compile(r'Gross Weight\s*\(kg\)\s+([\d,.]+)')
VOLUME_RE = re.compile(r'Volume\s*\(m3\)\s+([\d,.]+)')
# The cover page's own Total Amount line, e.g. "Total Amount USD 1,035.90".
# Anchored to the start of the line so it never matches the "Total QTY ...
# Total Amount ..." footer line on the attached-sheet pages.
TOTAL_AMOUNT_RE = re.compile(
    r'^Total Amount\s+(?P<cur>[A-Z]{3})\s+(?P<amt>[\d,.]+)$')


def detect_doc_type(pdf_path):
    """
    Cheap check of a PDF's first couple of pages to decide which parser to
    use. Packing lists have a "CML No." column (per-pallet weight
    breakdown); invoices don't have that, but do have "Unit Price" /
    "Total Amount". Falls back to "packing_list" (the original, default
    behaviour of this app) if neither marker is clearly detected.
    """
    try:
        with pdfplumber.open(pdf_path) as pdf:
            sample_text = ""
            for page in pdf.pages[:2]:
                sample_text += (page.extract_text() or "") + "\n"
                page.flush_cache()
    except Exception:
        return "packing_list"

    if "CML No." in sample_text:
        return "packing_list"
    if "Unit Price" in sample_text and "Total Amount" in sample_text:
        return "invoice"
    return "packing_list"


def parse_invoice(pdf_path):
    """
    Parses a DENSO-style INVOICE PDF.

    Returns (records, header):
      records - one dict per line item:
                {itemno, order, custitem, desc, country, unit, qty,
                 unit_price, amount}
      header  - {invoice_no, ship_to, pkg_count, net_weight, gross_weight,
                 volume, currency, total_amount}
    """
    header = {
        "invoice_no": "Unknown", "ship_to": "Unknown", "pkg_count": 0,
        "net_weight": 0.0, "gross_weight": 0.0, "volume": 0.0,
        "currency": "USD", "total_amount": 0.0,
    }
    item_lines = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf.pages):
            text = page.extract_text() or ""

            if page_idx == 0:
                header["ship_to"] = extract_ship_to(text)
                header["invoice_no"] = extract_invoice_no(text)
                for raw_line in text.split("\n"):
                    line = raw_line.strip()
                    if not line:
                        continue

                    m = PKG_COUNT_RE.search(line)
                    if m:
                        header["pkg_count"] = int(m.group(1))
                        continue
                    m = NET_WEIGHT_RE.search(line)
                    if m:
                        header["net_weight"] = float(
                            m.group(1).replace(",", ""))
                        continue
                    m = GROSS_WEIGHT_RE.search(line)
                    if m:
                        header["gross_weight"] = float(
                            m.group(1).replace(",", ""))
                        continue
                    m = VOLUME_RE.search(line)
                    if m:
                        header["volume"] = float(m.group(1).replace(",", ""))
                        continue
                    m = TOTAL_AMOUNT_RE.match(line)
                    if m:
                        header["currency"] = m.group("cur")
                        header["total_amount"] = float(
                            m.group("amt").replace(",", ""))
                        continue
            else:
                for raw_line in text.split("\n"):
                    line = raw_line.strip()
                    if not line:
                        continue
                    if line.startswith(INVOICE_LINE_SKIP_PREFIXES):
                        continue
                    item_lines.append(line)

            page.flush_cache()

    records = []
    # Item rows come in fixed triples: [order/model + country],
    # [description + currency], [itemno? + unit + qty + unit price + amount]
    for i in range(0, len(item_lines) - 2, 3):
        row_a, row_b, row_c = item_lines[i], item_lines[i + 1], item_lines[i + 2]

        m = ITEM_PRICE_RE.match(row_c)
        if not m:
            # Layout didn't match what we expected for this triple - skip
            # it rather than mis-attributing numbers to the wrong item.
            continue

        a_tokens = row_a.rsplit(" ", 1)
        country = a_tokens[1] if len(a_tokens) == 2 else ""
        a_rest = a_tokens[0] if len(a_tokens) == 2 else row_a
        a_parts = a_rest.split(None, 1)
        order = a_parts[0] if a_parts else ""
        custitem = a_parts[1] if len(a_parts) > 1 else ""

        b_tokens = row_b.rsplit(" ", 1)
        desc = b_tokens[0] if len(b_tokens) == 2 else row_b

        # Some templates leave Item No. blank on Row C - in that case the
        # first token of Row A (e.g. a Model code like "N60T") is the item
        # identifier instead.
        itemno = m.group("itemno") or order

        records.append({
            "itemno": itemno,
            "order": order,
            "custitem": custitem,
            "desc": desc.strip(),
            "country": country,
            "unit": m.group("unit"),
            "qty": int(m.group("qty").replace(",", "")),
            "unit_price": float(m.group("unitprice").replace(",", "")),
            "amount": float(m.group("amount").replace(",", "")),
        })

    return records, header


# ---------------------------------------------------------------------------
# MATCHING - combine a packing list and its invoice into one entry
# ---------------------------------------------------------------------------

# Fallback shipment ID when a PDF's "Invoice No." field can't be found: the
# longest run of 5+ digits in the filename. DENSO's own naming convention
# (e.g. "INV_TG0_651599_20260813094815.pdf") embeds the invoice number
# there too, so this still lets a PKL and INV match up even if one
# template doesn't carry an explicit "Invoice No." line.
FILENAME_ID_RE = re.compile(r'(\d{5,})')


def _shipment_key(parsed_file):
    invoice_no = parsed_file.get("invoice_no")
    if invoice_no and invoice_no != "Unknown":
        return f'inv:{invoice_no}'
    m = FILENAME_ID_RE.search(parsed_file["filename"])
    if m:
        return f'fname:{m.group(1)}'
    return f'file:{id(parsed_file)}'


def summarize_invoice_only(records):
    """
    Builds the same (rows, packages, package_names) shape used for packing
    lists, for an invoice that has no matching PKL - so nothing is lost,
    it just gets its own sheet instead of being merged into one. Each line
    item becomes one row/one pseudo-"package" (vol/nw/gw left at 0, since
    an invoice alone doesn't report per-item weight), carrying its own
    Unit Price / Amount.
    """
    rows = []
    packages = OrderedDict()
    package_names = OrderedDict()

    for idx, r in enumerate(records):
        rows.append({
            "itemno": r["itemno"], "custitem": r["custitem"], "desc": r["desc"],
            "unit": r["unit"], "count": 1, "total_qty": r["qty"],
            "unit_price": r["unit_price"], "amount": r["amount"],
        })
        key = f'{r["itemno"]}#{idx}'
        packages[key] = {"cml": r["itemno"],
                         "vol": 0.0, "nw": 0.0, "gw": 0.0}
        package_names[key] = r["desc"] or r["itemno"]

    return rows, packages, package_names


def build_merged_entries(parsed_files):
    """
    Groups parsed PKL/INV files by shipment (see _shipment_key) and merges
    each matching PKL + INV pair into ONE entry: the packing list's normal
    item/package data, with Unit Price + Amount added to each item row by
    matching Item No. against the invoice's line items (summed if the
    invoice lists the same item more than once, e.g. under two different
    Customer Order Nos.).

    Returns all_results: list of
        (filename, summary_rows, packages, package_names, ship_to, invoice_amount)
    - the same shape build_excel() and the preview builder expect.
    invoice_amount is the shipment's total invoiced value (for the PKG
    Summary subtotal row); it's 0 for a PKL with no matching invoice.
    """
    groups = OrderedDict()
    for pf in parsed_files:
        groups.setdefault(_shipment_key(pf), []).append(pf)

    all_results = []

    for key, items in groups.items():
        pl_items = [p for p in items if p["type"] == "packing_list"]
        inv_items = [p for p in items if p["type"] == "invoice"]

        if pl_items:
            # One sheet per shipment: base it on the packing list (if more
            # than one PKL somehow shares a shipment key, only the first is
            # used - that shouldn't normally happen).
            base = pl_items[0]
            summary = [dict(row) for row in base["summary"]]
            packages = base["packages"]
            package_names = base["package_names"]
            ship_to = base["ship_to"]
            if ship_to == "Unknown" and inv_items:
                ship_to = inv_items[0]["ship_to"]

            invoice_by_itemno = OrderedDict()
            invoice_amount = 0.0
            for inv in inv_items:
                for r in inv["records"]:
                    agg = invoice_by_itemno.setdefault(
                        r["itemno"], {"qty": 0, "amount": 0.0})
                    agg["qty"] += r["qty"]
                    agg["amount"] += r["amount"]
                    invoice_amount += r["amount"]

            for row in summary:
                match = invoice_by_itemno.get(row["itemno"])
                if match:
                    row["unit_price"] = round(
                        match["amount"] / match["qty"], 4) if match["qty"] else 0
                    row["amount"] = round(match["amount"], 2)
                else:
                    row["unit_price"] = ""
                    row["amount"] = ""

            all_results.append(
                (base["filename"], summary, packages, package_names,
                 ship_to, invoice_amount))
        else:
            # No matching packing list - keep the invoice(s) as their own
            # sheet(s) so the data still shows up somewhere.
            for inv in inv_items:
                summary, packages, package_names = summarize_invoice_only(
                    inv["records"])
                invoice_amount = sum(r["amount"] for r in inv["records"])
                all_results.append(
                    (inv["filename"], summary, packages, package_names,
                     inv["ship_to"], invoice_amount))

    return all_results


# ---------------------------------------------------------------------------
# EXCEL EXPORT (PKG Counter)
# ---------------------------------------------------------------------------

def safe_sheet_name(name, used_names):
    base = re.sub(r'[\\/*?:\[\]]', "_", name)[:31]
    candidate = base
    i = 1
    while candidate in used_names:
        suffix = f"_{i}"
        candidate = base[: 31 - len(suffix)] + suffix
        i += 1
    used_names.add(candidate)
    return candidate


def style_header(ws, headers, header_fill, header_font):
    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")


def autosize(ws, headers, rows_as_strs):
    for col_idx, header in enumerate(headers, start=1):
        max_len = len(header)
        for row in rows_as_strs:
            max_len = max(max_len, len(row[col_idx - 1]))
        ws.column_dimensions[get_column_letter(col_idx)].width = max_len + 4


def build_excel(all_results):
    """
    all_results: list of tuples
        (pdf_name, item_rows, packages, package_names, ship_to, invoice_amount)

    item_rows may carry "unit_price"/"amount" (blank string if no matching
    invoice was found for that item) - that's the only content change to
    the per-shipment item sheet vs. before: two extra columns, Unit Price
    and Amount. invoice_amount (the shipment's total invoiced value) feeds
    the Amount (USD) column on the PKG Summary subtotal row.
    """
    wb = Workbook()
    wb.remove(wb.active)

    used_names = set()
    header_fill = PatternFill(start_color="305496",
                              end_color="305496", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    sub_fill = PatternFill(start_color="D9E1F2",
                           end_color="D9E1F2", fill_type="solid")
    sub_font = Font(bold=True)
    factory_fill = PatternFill(start_color="8EA9DB",
                               end_color="8EA9DB", fill_type="solid")
    factory_font = Font(bold=True)
    section_fill = PatternFill(start_color="203864",
                               end_color="203864", fill_type="solid")
    section_font = Font(bold=True, color="FFFFFF")
    grand_fill = PatternFill(start_color="305496",
                             end_color="305496", fill_type="solid")
    grand_font = Font(bold=True, color="FFFFFF")

    item_headers = ["Item No.", "Customer Item No.", "Description", "Unit",
                    "PKG (Count)", "Total Qty", "Unit Price", "Amount"]

    # ---- Per-shipment item summary sheets ----
    for pdf_name, rows, packages, package_names, ship_to, invoice_amount in all_results:
        base_title = os.path.splitext(pdf_name)[0]
        sheet_title = safe_sheet_name(base_title, used_names)
        ws = wb.create_sheet(title=sheet_title)
        style_header(ws, item_headers, header_fill, header_font)
        for row in rows:
            desc_display = display_name(row["custitem"], row["desc"])
            ws.append([
                row["itemno"], row["custitem"], desc_display,
                row["unit"], row["count"], row["total_qty"],
                row.get("unit_price", ""), row.get("amount", ""),
            ])
        row_strs = [
            [row["itemno"], row["custitem"], display_name(row["custitem"], row["desc"]),
             row["unit"], str(row["count"]), str(row["total_qty"]),
             (f'{row["unit_price"]:.4f}' if isinstance(row.get("unit_price"), (int, float)) else ""),
             (f'{row["amount"]:.2f}' if isinstance(row.get("amount"), (int, float)) else "")]
            for row in rows
        ]
        autosize(ws, item_headers, row_strs)
        ws.freeze_panes = "A2"

    # ---- PKG Summary sheet, grouped by Ship To (factory), then shipment ----
    # Column G (Amount (USD)) is the only new column vs. the original app -
    # it carries each shipment's total invoiced amount on the Subtotal
    # row (blank on individual CML/package rows, since price isn't known
    # at that granularity).
    pkg_headers = ["Ship To", "Invoice", "CML No.", "Description",
                   "Net Weight (kg)", "Gross Weight (kg)", "Amount (USD)"]
    ws_pkg = wb.create_sheet(title="PKG Summary")
    style_header(ws_pkg, pkg_headers, header_fill, header_font)

    # Group results by detected Ship To, preserving first-seen order.
    grouped_by_ship_to = OrderedDict()
    for pdf_name, rows, packages, package_names, ship_to, invoice_amount in all_results:
        grouped_by_ship_to.setdefault(ship_to, []).append(
            (pdf_name, packages, package_names, invoice_amount))

    pkg_row_strs = []
    grand_nw = 0.0
    grand_gw = 0.0
    grand_amount = 0.0
    grand_pkg_count = 0

    for ship_to, items in grouped_by_ship_to.items():
        # --- Factory section header row ---
        section_row_idx = ws_pkg.max_row + 1
        ws_pkg.append([f"Ship To: {ship_to}", "", "", "", "", "", ""])
        ws_pkg.merge_cells(start_row=section_row_idx, start_column=1,
                           end_row=section_row_idx, end_column=len(pkg_headers))
        for col_idx in range(1, len(pkg_headers) + 1):
            cell = ws_pkg.cell(row=section_row_idx, column=col_idx)
            cell.fill = section_fill
            cell.font = section_font
        pkg_row_strs.append([f"Ship To: {ship_to}", "", "", "", "", "", ""])

        ship_nw = 0.0
        ship_gw = 0.0
        ship_amount = 0.0
        ship_pkg_count = 0

        for pdf_name, packages, package_names, invoice_amount in items:
            invoice_label = os.path.splitext(pdf_name)[0]
            inv_nw = 0.0
            inv_gw = 0.0

            for key, pkg in packages.items():
                name = package_names.get(key, "")
                ws_pkg.append([ship_to, invoice_label, pkg["cml"], name,
                               pkg["nw"], pkg["gw"], ""])
                pkg_row_strs.append(
                    [ship_to, invoice_label, pkg["cml"], name,
                     f'{pkg["nw"]:.3f}', f'{pkg["gw"]:.3f}', ""])
                inv_nw += pkg["nw"]
                inv_gw += pkg["gw"]

            sub_row_idx = ws_pkg.max_row + 1
            ws_pkg.append([ship_to, invoice_label,
                           f"Subtotal ({len(packages)} pkg)", "",
                           round(inv_nw, 3), round(inv_gw, 3),
                           round(invoice_amount, 2) if invoice_amount else ""])
            for col_idx in range(1, len(pkg_headers) + 1):
                cell = ws_pkg.cell(row=sub_row_idx, column=col_idx)
                cell.fill = sub_fill
                cell.font = sub_font
            pkg_row_strs.append(
                [ship_to, invoice_label, f"Subtotal ({len(packages)} pkg)", "",
                 f"{inv_nw:.3f}", f"{inv_gw:.3f}",
                 f"{invoice_amount:.2f}" if invoice_amount else ""])

            ship_nw += inv_nw
            ship_gw += inv_gw
            ship_amount += invoice_amount
            ship_pkg_count += len(packages)

        # --- Factory (Ship To) subtotal row ---
        factory_row_idx = ws_pkg.max_row + 1
        ws_pkg.append(["", f"{ship_to} Total ({ship_pkg_count} pkg)", "", "",
                       round(ship_nw, 3), round(ship_gw, 3),
                       round(ship_amount, 2) if ship_amount else ""])
        for col_idx in range(1, len(pkg_headers) + 1):
            cell = ws_pkg.cell(row=factory_row_idx, column=col_idx)
            cell.fill = factory_fill
            cell.font = factory_font
        pkg_row_strs.append(
            ["", f"{ship_to} Total ({ship_pkg_count} pkg)", "", "",
             f"{ship_nw:.3f}", f"{ship_gw:.3f}",
             f"{ship_amount:.2f}" if ship_amount else ""])

        grand_nw += ship_nw
        grand_gw += ship_gw
        grand_amount += ship_amount
        grand_pkg_count += ship_pkg_count

    # --- Grand total row across all factories ---
    grand_row_idx = ws_pkg.max_row + 1
    ws_pkg.append(["", f"Grand Total ({grand_pkg_count} pkg)", "", "",
                   round(grand_nw, 3), round(grand_gw, 3),
                   round(grand_amount, 2) if grand_amount else ""])
    for col_idx in range(1, len(pkg_headers) + 1):
        cell = ws_pkg.cell(row=grand_row_idx, column=col_idx)
        cell.fill = grand_fill
        cell.font = grand_font
    pkg_row_strs.append(
        ["", f"Grand Total ({grand_pkg_count} pkg)", "", "",
         f"{grand_nw:.3f}", f"{grand_gw:.3f}",
         f"{grand_amount:.2f}" if grand_amount else ""])

    autosize(ws_pkg, pkg_headers, pkg_row_strs)
    ws_pkg.freeze_panes = "A2"

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer



# ---------------------------------------------------------------------------
# CHECK ORIGIN (/origin)
# ---------------------------------------------------------------------------
# A third tool, reached from the "Check Origin" button on the other pages.
# The Check Origin page carries a clone of EVERY function in this app:
#
#   Check Origin  - NEW. Reads the "Country of Origin" column (and the
#                   origin criterion / RVC % / HS code) on every invoice
#                   line and flags lines that need a second look.
#   Count PKG     - clone of "/"         -> /origin/count ...
#   Combine PDFs  - clone of "/combine"  -> /origin/combine ...
#
# The clones call the exact same parsing / Excel / combine helpers as the
# original pages (nothing is re-implemented), so both pages always behave
# the same. Count PKG here additionally appends the origin sheets to its
# Excel report whenever invoices are part of the batch.

# Origin criteria printed next to the country on Row A of an invoice line,
# e.g. "716K81 KN422137-2900 RVC 47.69% CAMBODIA" or "... CTH CAMBODIA".
ORIGIN_ROW_A_RE = re.compile(
    r'^(?P<order>\S+)\s+(?P<custitem>\S+)\s+'
    r'(?:(?P<criterion>RVC\s*[\d.]+\s*%|CTH|CTSH|CC|WO|PE|PSR)\s+)?'
    r'(?P<country>[A-Za-z][A-Za-z .,()\-\']*)$'
)
RVC_PCT_RE = re.compile(r'RVC\s*([\d.]+)\s*%', re.IGNORECASE)
HS_CODE_RE = re.compile(r'^\d{4,10}(?:\.\d+)*$')

DEFAULT_MIN_RVC = 40.0

# Country names that can be printed on an invoice line. Used to FIND the
# origin country when the line layout is not the usual
# "<order> <cust item> <criterion> <COUNTRY>" (e.g. a missing order/item no.).
KNOWN_COUNTRIES = {c.upper() for c in [
    "Afghanistan", "Albania", "Algeria", "Argentina", "Armenia", "Australia",
    "Austria", "Azerbaijan", "Bahrain", "Bangladesh", "Belarus", "Belgium",
    "Bhutan", "Bolivia", "Bosnia and Herzegovina", "Brazil", "Brunei",
    "Brunei Darussalam", "Bulgaria", "Cambodia", "Canada", "Chile", "China",
    "P.R. China", "PR China", "People's Republic of China", "Colombia",
    "Costa Rica", "Croatia", "Cyprus", "Czech Republic", "Czechia", "Denmark",
    "Ecuador", "Egypt", "Estonia", "Finland", "France", "Georgia", "Germany",
    "Greece", "Hong Kong", "Hungary", "Iceland", "India", "Indonesia", "Iran",
    "Iraq", "Ireland", "Israel", "Italy", "Japan", "Jordan", "Kazakhstan",
    "Kenya", "Korea", "South Korea", "Korea, Republic of",
    "Republic of Korea", "Kuwait", "Laos", "Lao PDR",
    "Lao People's Democratic Republic", "Latvia", "Lebanon", "Lithuania",
    "Luxembourg", "Macau", "Macao", "Malaysia", "Malta", "Mexico", "Mongolia",
    "Morocco", "Myanmar", "Nepal", "Netherlands", "New Zealand", "Nigeria",
    "Norway", "Oman", "Pakistan", "Panama", "Peru", "Philippines", "Poland",
    "Portugal", "Qatar", "Romania", "Russia", "Russian Federation",
    "Saudi Arabia", "Serbia", "Singapore", "Slovakia", "Slovenia",
    "South Africa", "Spain", "Sri Lanka", "Sweden", "Switzerland", "Taiwan",
    "Taiwan, Province of China", "Thailand", "Turkey", "Turkiye", "Ukraine",
    "United Arab Emirates", "UAE", "United Kingdom", "UK", "United States",
    "United States of America", "USA", "U.S.A.", "Uruguay", "Uzbekistan",
    "Venezuela", "Vietnam", "Viet Nam",
]}


def detect_country(text):
    """Looks for a known country name at the END of an invoice row-A text.
    Returns it in upper case, or '' when none is found."""
    tokens = [t for t in re.split(r"\s+", (text or "").upper().strip()) if t]
    for n in range(min(6, len(tokens)), 0, -1):
        cand = " ".join(tokens[-n:]).strip(" ,;:")
        if cand in KNOWN_COUNTRIES:
            return cand
    return ""


def parse_invoice_origin(pdf_path):
    """
    Reads one INVOICE PDF and returns (lines, header) where every entry of
    `lines` is one invoice line with its origin data:
        {order, custitem, itemno, desc, hs_code, criterion, rvc,
         country, unit, qty, unit_price, amount, raw_a}
    Uses the same 3-row item layout as parse_invoice(), but keeps the
    Country of Origin / criterion / HS code that parse_invoice() drops.
    """
    header = {"invoice_no": "Unknown", "ship_to": "Unknown"}
    item_lines = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf.pages):
            text = page.extract_text() or ""
            if page_idx == 0:
                header["ship_to"] = extract_ship_to(text)
                header["invoice_no"] = extract_invoice_no(text)
            else:
                for raw_line in text.split("\n"):
                    line = raw_line.strip()
                    if not line or line.startswith(INVOICE_LINE_SKIP_PREFIXES):
                        continue
                    item_lines.append(line)
            page.flush_cache()

    lines = []
    for i in range(0, len(item_lines) - 2, 3):
        row_a, row_b, row_c = item_lines[i], item_lines[i + 1], item_lines[i + 2]
        mc = ITEM_PRICE_RE.match(row_c)
        if not mc:
            continue

        ma = ORIGIN_ROW_A_RE.match(row_a)
        if ma:
            order, custitem = ma.group("order"), ma.group("custitem")
            criterion = (ma.group("criterion") or "").strip()
            country = " ".join(ma.group("country").split()).upper()
            # the pattern accepted something that is not a real country
            # (or nothing): look for a known country name instead
            if country not in KNOWN_COUNTRIES:
                country = detect_country(row_a) or country
        else:
            # layout not recognised (e.g. order / customer item no. missing):
            # still try to find the country, and the criterion, in the line
            order, custitem = row_a.split(None, 1)[0], ""
            country = detect_country(row_a)
            m_crit = re.search(
                r"(RVC\s*[\d.]+\s*%|\bCTH\b|\bCTSH\b|\bCC\b|\bWO\b|\bPE\b|\bPSR\b)", row_a)
            criterion = m_crit.group(1) if m_crit else ""

        rvc = None
        m_rvc = RVC_PCT_RE.search(criterion)
        if m_rvc:
            rvc = float(m_rvc.group(1))

        # Row B: "<Description> <HS_CODE> <Cur.>"
        b_tokens = row_b.split()
        hs_code = ""
        if b_tokens and re.fullmatch(r'[A-Z]{3}', b_tokens[-1]):
            b_tokens = b_tokens[:-1]
        if b_tokens and HS_CODE_RE.match(b_tokens[-1]):
            hs_code = b_tokens[-1]
            b_tokens = b_tokens[:-1]

        lines.append({
            "order": order,
            "custitem": custitem,
            "itemno": mc.group("itemno") or order,
            "desc": " ".join(b_tokens),
            "hs_code": hs_code,
            "criterion": criterion,
            "rvc": rvc,
            "country": country,
            "unit": mc.group("unit"),
            "qty": int(mc.group("qty").replace(",", "")),
            "unit_price": float(mc.group("unitprice").replace(",", "")),
            "amount": float(mc.group("amount").replace(",", "")),
            "raw_a": row_a,
        })
    return lines, header


# ---------------------------------------------------------------------------
# CASEMARK EXCEL (optional input of the Check Origin tab)
# ---------------------------------------------------------------------------
# The casemark workbook has one sheet per invoice (sheet name = invoice no.),
# each with a header row like:
#   NO. | SHIPPER | INVOICE_NO | CONSIGNEE | ORIGIN COUNTRY | CDC NO. | ...
#   ITEM_DESCRIPTION | QTY | UNIT | PKG | NET_WEIGHT | GROSS_WEIGHT | FOB AMOUNT
# (the JPY sheets have the header on row 2 and an extra AMOUNT (JPY) column).
# Other tabs (Verify cut stock, INV, Loading plan, ...) are ignored because
# they don't have both an INVOICE_NO and an "ORIGIN COUNTRY" column.

CASEMARK_SKIP_DESC = {"FREIGHT", "INSURANCE", "GRAND TOTAL"}


def _norm_text(v):
    return " ".join(str(v).split()).upper() if v is not None else ""


def _norm_invoice(v):
    """654215, 654215.0 and '654215 ' all become '654215'."""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def _to_float(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def parse_casemark_excel(path):
    """
    Reads a casemark workbook. Returns:
      {"records": [ {sheet, invoice_no, country, cdc, desc, qty, unit, pkg,
                     net_weight, gross_weight, amount}, ... ],
       "sheets": [names that were read],
       "ignored": [names of tabs that aren't casemark invoice sheets]}
    Cached values are used (data_only) so formula cells like the CIF
    column don't matter.
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    records, sheets, ignored = [], [], []
    try:
        for ws in wb.worksheets:
            if any(w in ws.title.upper() for w in ("SAMPLE", "TEMPLATE")):
                ignored.append(ws.title)
                continue
            rows = ws.iter_rows(values_only=True)
            header_idx = None
            header_row = None
            buffered = []
            for r_i, row in enumerate(rows):
                buffered.append(row)
                if r_i < 3:
                    names = [_norm_text(c) for c in row]
                    if "INVOICE_NO" in names and "ORIGIN COUNTRY" in names:
                        header_idx, header_row = r_i, names
                if r_i >= 2 and header_idx is None:
                    break
                if header_idx is not None:
                    break
            if header_idx is None:
                ignored.append(ws.title)
                continue

            def col(*cands, startswith=False):
                for i, n in enumerate(header_row):
                    for c in cands:
                        if (n.startswith(c) if startswith else n == c):
                            return i
                return None

            c_inv = col("INVOICE_NO")
            c_org = col("ORIGIN COUNTRY")
            c_cdc = col("CDC NO.")
            c_desc = col("ITEM_DESCRIPTION")
            c_qty = col("QTY")
            c_unit = col("UNIT")
            c_pkg = col("PKG")
            c_nw = col("NET_WEIGHT")
            c_gw = col("GROSS_WEIGHT")
            c_amt = col("FOB AMOUNT", startswith=True)
            if c_amt is None:
                c_amt = col("AMOUNT", startswith=True)

            def get(row, i):
                return row[i] if i is not None and i < len(row) else None

            # the rest of the sheet (rows after the header)
            body = list(rows)
            sheet_count = 0
            for row in body:
                if any(_norm_text(c) == "GRAND TOTAL" for c in row):
                    break                      # end of this invoice's table
                inv = _norm_invoice(get(row, c_inv))
                desc = _norm_text(get(row, c_desc))
                if not inv or not desc or desc in CASEMARK_SKIP_DESC:
                    continue
                records.append({
                    "sheet": ws.title,
                    "invoice_no": inv,
                    "country": _norm_text(get(row, c_org)),
                    "cdc": _norm_text(get(row, c_cdc)),
                    "desc": desc,
                    "qty": _to_float(get(row, c_qty)),
                    "unit": _norm_text(get(row, c_unit)),
                    "pkg": _to_float(get(row, c_pkg)),
                    "net_weight": _to_float(get(row, c_nw)),
                    "gross_weight": _to_float(get(row, c_gw)),
                    "amount": _to_float(get(row, c_amt)),
                })
                sheet_count += 1
            if sheet_count:
                sheets.append(ws.title)
            else:
                ignored.append(ws.title)
    finally:
        wb.close()
    return {"records": records, "sheets": sheets, "ignored": ignored}


def _loose_desc(v):
    """Description key that ignores case, spaces and punctuation, so
    'BRACKET SUB-ASSY, RH' and 'BRACKET SUB ASSY RH' count as the same item."""
    return re.sub(r"[^A-Z0-9]", "", _norm_text(v))


def match_casemark(lines_by_file, casemark):
    """
    Compares every invoice-PDF line with the casemark of the same invoice no.
    and item description, ONE ORIGIN COUNTRY AT A TIME.

    The same item name can appear many times on one invoice (3-4 lines) and
    with different origins. So nothing is paired one-to-one any more:
      * casemark rows are grouped by (invoice, item, origin country) and
        their qty is summed;
      * invoice lines are grouped the same way (qty summed);
      * a line is matched against the casemark group of ITS OWN country, so
        the same name with a different origin is still collected and checked
        separately.

    Returns (results, unmatched):
      results   - {id(line): {"country", "status", "cm_qty", "inv_qty"}}
                  status: "Matched" / "Qty differs" / "Not match" /
                          "Not in casemark"
                  (country = casemark country; "A / B" if the casemark lists
                   the item under several countries and none is the line's)
      unmatched - casemark (invoice, item, country) groups that no uploaded
                  invoice line used
    """
    # casemark: (invoice, item) -> {country: group}
    cm = OrderedDict()
    for rec in casemark["records"]:
        key = (rec["invoice_no"], _loose_desc(rec["desc"]))
        g = cm.setdefault(key, OrderedDict()).setdefault(rec["country"], {
            "invoice_no": rec["invoice_no"], "desc": rec["desc"],
            "country": rec["country"], "qty": 0.0, "amount": 0.0,
            "sheet": rec["sheet"], "_used": False})
        g["qty"] += rec["qty"] or 0.0
        g["amount"] += rec["amount"] or 0.0

    # invoice: (invoice, item, country) -> total qty
    inv_qty = {}
    all_lines = [(f, ln) for f in lines_by_file for ln in f["lines"]]
    for f, ln in all_lines:
        k = (f["invoice_no"], _loose_desc(ln["desc"]), ln["country"])
        inv_qty[k] = inv_qty.get(k, 0.0) + ln["qty"]

    uploaded_invoices = {f["invoice_no"] for f in lines_by_file}
    results = {}
    for f, ln in all_lines:
        item = _loose_desc(ln["desc"])
        groups = cm.get((f["invoice_no"], item))
        if not groups:
            results[id(ln)] = {"country": "", "status": "Not in casemark",
                               "cm_qty": None, "inv_qty": ln["qty"]}
            continue
        if ln["country"] and ln["country"] in groups:
            g = groups[ln["country"]]
            g["_used"] = True
            mine = inv_qty[(f["invoice_no"], item, ln["country"])]
            ok = abs(g["qty"] - mine) < 1e-6
            results[id(ln)] = {"country": g["country"],
                               "status": "Matched" if ok else "Qty differs",
                               "cm_qty": g["qty"], "inv_qty": mine}
        elif ln["country"]:
            # casemark has this item, but not under this line's country
            for g in groups.values():
                g["_used"] = True
            results[id(ln)] = {
                "country": " / ".join(c or "(blank)" for c in groups),
                "status": "Not match", "cm_qty": None, "inv_qty": ln["qty"]}
        else:
            # invoice line has NO country: can never be a match
            for g in groups.values():
                g["_used"] = True
            results[id(ln)] = {
                "country": " / ".join(c or "(blank)" for c in groups),
                "status": "Not match", "cm_qty": None, "inv_qty": ln["qty"]}

    unmatched = [g for groups in cm.values() for g in groups.values()
                 if not g["_used"] and g["invoice_no"] in uploaded_invoices]
    return results, unmatched


def check_origin_line(line, min_rvc):
    """Returns a list of human-readable issues for one invoice line
    (empty list = line passes every check)."""
    issues = []
    country = line["country"]
    if not country:
        issues.append("Missing country of origin")
    if line["rvc"] is not None and line["rvc"] < min_rvc:
        issues.append(f"RVC {line['rvc']:g}% is below {min_rvc:g}%")
    return issues


def build_origin_report(origin_files, min_rvc, casemark=None):
    """
    origin_files: list of {"filename", "invoice_no", "ship_to", "lines"}.
    casemark:     optional result of parse_casemark_excel(). When given, every
                  invoice line is also compared with the casemark's ORIGIN
                  COUNTRY for the same invoice no. / description / qty.
    Returns (rows, summary):
      rows    - one dict per invoice line, with status / issues attached
      summary - {total_lines, ok_lines, flagged_lines, by_country: [...],
                 casemark: {...} (only when a casemark was given),
                 casemark_only: [...]}
    """
    cm_results, cm_unmatched = ({}, [])
    if casemark:
        cm_results, cm_unmatched = match_casemark(origin_files, casemark)

    rows = []
    for f in origin_files:
        for ln in f["lines"]:
            issues = check_origin_line(ln, min_rvc)
            cm_country, cm_status, cm_diff = "", "", False
            if casemark:
                cm = cm_results.get(id(ln), {})
                cm_country, cm_status = cm.get("country", ""), cm.get("status", "")
                if cm_status == "Not in casemark":
                    issues.append("Not found in casemark")
                else:
                    if cm_status == "Qty differs":
                        issues.append(f"Qty {cm['inv_qty']:g} differs from casemark ({cm['cm_qty']:g}) for this item / origin")
                    if not cm_country:
                        issues.append("Casemark has no origin country")
                    elif cm_status == "Not match":
                        cm_diff = True
                        if ln["country"]:
                            issues.append(f"Origin {ln['country']} differs from casemark ({cm_country})")
                        else:
                            issues.append(f"Invoice origin is missing - casemark says {cm_country}")
            rows.append({
                "filename": f["filename"],
                "invoice_no": f["invoice_no"],
                "ship_to": f["ship_to"],
                **ln,
                "cm_country": cm_country,
                "cm_status": cm_status,
                "cm_diff": cm_diff,
                "status": "CHECK" if issues else "OK",
                "issues": "; ".join(issues),
            })

    by_country = OrderedDict()
    for r in rows:
        key = r["country"] or "(missing)"
        d = by_country.setdefault(
            key, {"country": key, "lines": 0, "qty": 0, "amount": 0.0, "flagged": 0})
        d["lines"] += 1
        d["qty"] += r["qty"]
        d["amount"] += r["amount"]
        d["flagged"] += 1 if r["status"] == "CHECK" else 0
    for d in by_country.values():
        d["amount"] = round(d["amount"], 2)

    flagged = sum(1 for r in rows if r["status"] == "CHECK")
    summary = {
        "total_lines": len(rows),
        "ok_lines": len(rows) - flagged,
        "flagged_lines": flagged,
        "by_country": list(by_country.values()),
    }

    if casemark:
        pdf_invoices = {f["invoice_no"] for f in origin_files}
        cm_invoices = OrderedDict((r["invoice_no"], True) for r in casemark["records"])
        summary["casemark"] = {
            "records": len(casemark["records"]),
            "sheets": len(casemark["sheets"]),
            "matched": sum(1 for r in rows if r["cm_status"] == "Matched"),
            "qty_differs": sum(1 for r in rows if r["cm_status"] == "Qty differs"),
            "not_in_casemark": sum(1 for r in rows if r["cm_status"] == "Not in casemark"),
            "origin_differs": sum(1 for r in rows if r["cm_diff"]),
            "only_in_casemark": len(cm_unmatched),
            "invoices_without_pdf": [i for i in cm_invoices if i not in pdf_invoices],
        }
        summary["casemark_only"] = [
            {"invoice_no": c["invoice_no"], "desc": c["desc"], "country": c["country"],
             "qty": c["qty"], "amount": c["amount"], "sheet": c["sheet"]}
            for c in cm_unmatched]
    return rows, summary


def add_origin_sheets(wb, rows, summary):
    """Appends the 'Origin Check' (every line), 'Origin Summary' (per
    country) and - when a casemark was used - 'Casemark Only' sheets to an
    openpyxl workbook."""
    header_fill = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")
    bad_fill = PatternFill(start_color="FDE2E1", end_color="FDE2E1", fill_type="solid")
    ok_fill = PatternFill(start_color="E3F4EA", end_color="E3F4EA", fill_type="solid")
    has_cm = bool(summary.get("casemark"))

    # --- every invoice line ---
    ws = wb.create_sheet("Origin Check")
    headers = ["Invoice No.", "Ship To", "Order No.", "Customer Item No.",
               "Item No.", "Description", "Country of Origin"]
    if has_cm:
        headers += ["Casemark Country", "Casemark Match"]
    headers += ["Qty", "Unit Price", "Amount", "Status", "Issues"]
    status_col = headers.index("Status") + 1
    style_header(ws, headers, header_fill, header_font)
    strs = []
    for r in rows:
        values = [r["invoice_no"], r["ship_to"], r["order"], r["custitem"],
                  r["itemno"], r["desc"], r["country"] or "(not found)"]
        if has_cm:
            values += [r["cm_country"], r["cm_status"]]
        values += [r["qty"], r["unit_price"], r["amount"], r["status"], r["issues"]]
        ws.append(values)
        ws.cell(row=ws.max_row, column=status_col).fill = (
            bad_fill if r["status"] == "CHECK" else ok_fill)
        if has_cm and r["cm_status"] != "Matched":
            ws.cell(row=ws.max_row, column=headers.index("Casemark Match") + 1).fill = bad_fill
        if has_cm and r["cm_country"] and r["country"] != r["cm_country"]:
            ws.cell(row=ws.max_row, column=headers.index("Casemark Country") + 1).fill = bad_fill
        strs.append([str(v) for v in values])
    autosize(ws, headers, strs)
    ws.freeze_panes = "A2"

    # --- per country ---
    ws2 = wb.create_sheet("Origin Summary")
    headers2 = ["Country of Origin", "Lines", "Qty", "Amount", "Flagged Lines"]
    style_header(ws2, headers2, header_fill, header_font)
    strs2 = []
    for d in summary["by_country"]:
        values = [d["country"], d["lines"], d["qty"], d["amount"], d["flagged"]]
        ws2.append(values)
        strs2.append([str(v) for v in values])
    total = ["Total", summary["total_lines"],
             sum(d["qty"] for d in summary["by_country"]),
             round(sum(d["amount"] for d in summary["by_country"]), 2),
             summary["flagged_lines"]]
    ws2.append(total)
    for c in range(1, len(headers2) + 1):
        ws2.cell(row=ws2.max_row, column=c).font = Font(bold=True)
    strs2.append([str(v) for v in total])
    autosize(ws2, headers2, strs2)
    ws2.freeze_panes = "A2"

    # --- casemark lines that no invoice PDF line matched ---
    if has_cm:
        ws3 = wb.create_sheet("Casemark Only")
        headers3 = ["Invoice No.", "Description", "Origin Country (casemark)",
                    "Qty", "FOB Amount", "Casemark Sheet"]
        style_header(ws3, headers3, header_fill, header_font)
        strs3 = []
        for c in summary.get("casemark_only", []):
            values = [c["invoice_no"], c["desc"], c["country"], c["qty"],
                      c["amount"], c["sheet"]]
            ws3.append(values)
            strs3.append([str(v) for v in values])
        for inv in summary["casemark"]["invoices_without_pdf"]:
            values = [inv, "(no invoice PDF uploaded for this casemark sheet)", "", "", "", ""]
            ws3.append(values)
            strs3.append([str(v) for v in values])
        autosize(ws3, headers3, strs3)
        ws3.freeze_panes = "A2"


def build_origin_excel(rows, summary):
    """Stand-alone workbook used by the Check Origin tab."""
    wb = Workbook()
    wb.remove(wb.active)
    add_origin_sheets(wb, rows, summary)
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


def _read_origin_settings(form):
    try:
        min_rvc = float(form.get("min_rvc") or DEFAULT_MIN_RVC)
    except ValueError:
        min_rvc = DEFAULT_MIN_RVC
    return min_rvc


def _process_origin_check_job(job_id, saved_files, min_rvc,
                              casemark_path=None):
    """Background job for the Check Origin tab (same job/polling pattern as
    _process_count_job). Non-invoice PDFs are reported, not silently dropped."""
    origin_files = []
    preview_errors = {}
    total = len(saved_files)
    casemark = None
    try:
        if casemark_path:
            _set_job(job_id, status="processing", progress_done=0,
                     progress_total=total, current_file="casemark Excel")
            try:
                casemark = parse_casemark_excel(casemark_path)
            except Exception as cm_err:
                _set_job(job_id, status="error",
                         error=f"Could not read the casemark Excel: {cm_err}")
                for temp_path, _name in saved_files:
                    try:
                        os.remove(temp_path)
                    except OSError:
                        pass
                return
            if not casemark["records"]:
                _set_job(job_id, status="error", error=(
                    "No casemark lines found. The Excel needs sheets with "
                    "INVOICE_NO and ORIGIN COUNTRY columns."))
                for temp_path, _name in saved_files:
                    try:
                        os.remove(temp_path)
                    except OSError:
                        pass
                return

        for idx, (temp_path, filename) in enumerate(saved_files, start=1):
            _set_job(job_id, status="processing", progress_done=idx - 1,
                     progress_total=total, current_file=filename)
            try:
                if detect_doc_type(temp_path) != "invoice":
                    preview_errors[filename] = (
                        "Not an invoice - origin is only printed on invoices "
                        "(packing lists are skipped).")
                    continue
                lines, header = parse_invoice_origin(temp_path)
                if not lines:
                    preview_errors[filename] = "No invoice lines found."
                    continue
                origin_files.append({
                    "filename": filename,
                    "invoice_no": header["invoice_no"],
                    "ship_to": header["ship_to"],
                    "lines": lines,
                })
            except Exception as file_err:
                preview_errors[filename] = str(file_err)
            finally:
                try:
                    os.remove(temp_path)
                except OSError:
                    pass
                gc.collect()

        _set_job(job_id, progress_done=total)

        if not origin_files and not preview_errors:
            _set_job(job_id, status="error", error="No valid invoice data extracted.")
            return

        rows, summary = build_origin_report(
            origin_files, min_rvc, casemark)
        report_id = uuid.uuid4().hex
        with open(os.path.join(UPLOAD_DIR, f"{report_id}.xlsx"), "wb") as out:
            out.write(build_origin_excel(rows, summary).getvalue())

        _set_job(
            job_id, status="done", download_id=report_id,
            min_rvc=min_rvc,
            summary=summary,
            rows=[{k: r[k] for k in (
                "filename", "invoice_no", "order", "custitem", "itemno",
                "desc", "hs_code", "criterion", "country", "cm_country",
                "cm_status", "qty", "amount", "status", "issues")} for r in rows],
            has_casemark=bool(casemark),
            errors=[{"filename": f, "error": e} for f, e in preview_errors.items()],
        )
    except Exception as e:
        _set_job(job_id, status="error", error=str(e))
    finally:
        if casemark_path:
            try:
                os.remove(casemark_path)
            except OSError:
                pass


def _process_origin_count_job(job_id, saved_files):
    """Clone of _process_count_job for the Check Origin page. Runs the very
    same count, then (when invoices are in the batch) adds the origin sheets
    to the Excel report. The saved files are kept until both passes finish."""
    keep = [(p, n) for p, n in saved_files]
    origin_files = []
    for temp_path, filename in keep:
        try:
            if detect_doc_type(temp_path) == "invoice":
                lines, header = parse_invoice_origin(temp_path)
                if lines:
                    origin_files.append({
                        "filename": filename, "invoice_no": header["invoice_no"],
                        "ship_to": header["ship_to"], "lines": lines})
        except Exception:
            pass  # the count pass below reports unreadable files
        gc.collect()

    _process_count_job(job_id, saved_files)  # deletes the temp files

    with JOBS_LOCK:
        job = dict(JOBS.get(job_id, {}))
    if job.get("status") != "done" or not origin_files:
        return
    try:
        rows, summary = build_origin_report(
            origin_files, DEFAULT_MIN_RVC)
        path = os.path.join(UPLOAD_DIR, f"{job['download_id']}.xlsx")
        wb = load_workbook(path)
        add_origin_sheets(wb, rows, summary)
        wb.save(path)
        _set_job(job_id, origin_summary=summary)
    except Exception as e:
        _set_job(job_id, origin_error=str(e))


def _save_uploaded_pdfs(files):
    saved = []
    for f in files:
        if not f.filename.lower().endswith(".pdf"):
            continue
        temp_path = os.path.join(UPLOAD_DIR, f"{uuid.uuid4().hex}_{f.filename}")
        f.save(temp_path)
        saved.append((temp_path, f.filename))
    return saved


def _start_job(target, saved_files, *extra):
    job_id = uuid.uuid4().hex
    with JOBS_LOCK:
        JOBS[job_id] = {"status": "queued", "progress_done": 0,
                        "progress_total": len(saved_files), "current_file": None}
    threading.Thread(target=target, args=(job_id, saved_files, *extra),
                     daemon=True).start()
    return job_id


# ---------------------------------------------------------------------------
# ROUTES - Check Origin (blueprint, prefix /origin)
# ---------------------------------------------------------------------------

@origin_bp.route("")
@origin_bp.route("/")
def origin_page():
    return render_template("origin.html",
                           default_rvc=DEFAULT_MIN_RVC)


@origin_bp.route("/ping")
def origin_ping():
    """Open /origin/ping to confirm this blueprint is registered."""
    return "origin blueprint OK"


# -- Check Origin (new) ------------------------------------------------------

@origin_bp.route("/check", methods=["POST"])
def origin_check():
    files = request.files.getlist("pdfs")
    if not files or files[0].filename == "":
        return jsonify({"error": "No files uploaded."}), 400
    saved_files = _save_uploaded_pdfs(files)
    if not saved_files:
        return jsonify({"error": "No valid PDF files uploaded."}), 400
    min_rvc = _read_origin_settings(request.form)

    # Optional casemark Excel (one sheet per invoice, with ORIGIN COUNTRY).
    casemark_path = None
    cm_file = request.files.get("casemark")
    if cm_file and cm_file.filename:
        if not cm_file.filename.lower().endswith((".xlsx", ".xlsm")):
            for temp_path, _name in saved_files:
                try:
                    os.remove(temp_path)
                except OSError:
                    pass
            return jsonify({"error": "The casemark must be an Excel file (.xlsx or .xlsm)."}), 400
        casemark_path = os.path.join(UPLOAD_DIR, f"{uuid.uuid4().hex}_casemark.xlsx")
        cm_file.save(casemark_path)

    job_id = _start_job(_process_origin_check_job, saved_files,
                        min_rvc, casemark_path)
    return jsonify({"job_id": job_id, "total_files": len(saved_files)})


# -- Count PKG (clone of "/count") -------------------------------------------

@origin_bp.route("/count", methods=["POST"])
def origin_count_pkg():
    files = request.files.getlist("pdfs")
    if not files or files[0].filename == "":
        return jsonify({"error": "No files uploaded."}), 400
    saved_files = _save_uploaded_pdfs(files)
    if not saved_files:
        return jsonify({"error": "No valid PDF files uploaded."}), 400
    job_id = _start_job(_process_origin_count_job, saved_files)
    return jsonify({"job_id": job_id, "total_files": len(saved_files)})


@origin_bp.route("/status/<job_id>")
def origin_status(job_id):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
    if job is None:
        return jsonify({"error": "Unknown job ID."}), 404
    return jsonify(job)


@origin_bp.route("/download/<report_id>")
def origin_download(report_id):
    report_path = os.path.join(UPLOAD_DIR, f"{report_id}.xlsx")
    if not os.path.isfile(report_path):
        return "Report not found or expired.", 404
    return send_file(
        report_path, as_attachment=True,
        download_name="Origin_Report.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# -- Combine PDFs (clone of "/combine") --------------------------------------

@origin_bp.route("/combine", methods=["POST"])
def origin_combine_pdfs():
    files = request.files.getlist("pdfs")
    if not files or files[0].filename == "":
        return jsonify({"error": "No files uploaded."}), 400

    batch_id = uuid.uuid4().hex
    batch_folder = os.path.join(UPLOAD_DIR, f"combine_{batch_id}")
    os.makedirs(batch_folder, exist_ok=True)

    for f in files:
        if f.filename.lower().endswith(".pdf"):
            f.save(os.path.join(batch_folder, os.path.basename(f.filename)))

    output_path = os.path.join(UPLOAD_DIR, f"combined_{batch_id}.pdf")
    try:
        result = combine(batch_folder, output_path)
    except ValueError as e:
        shutil.rmtree(batch_folder, ignore_errors=True)
        return jsonify({"error": str(e)}), 400
    shutil.rmtree(batch_folder, ignore_errors=True)

    return jsonify({
        "invoice_count": result["invoice_count"],
        "details": result["details"],
        "unclassified": result["unclassified"],
        "download_id": f"combined_{batch_id}",
    })


@origin_bp.route("/download_combine/<download_id>")
def origin_download_combine(download_id):
    file_path = os.path.join(UPLOAD_DIR, f"{download_id}.pdf")
    if not os.path.isfile(file_path):
        return "File not found or expired.", 404
    return send_file(
        file_path, as_attachment=True,
        download_name="combined_output.pdf", mimetype="application/pdf")
