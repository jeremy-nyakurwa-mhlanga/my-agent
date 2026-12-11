# doc_tool.py: meeting minutes, invoices and quotations as Word files. The layout is fixed in code and
# the agent supplies only the content. On invoices and quotations every amount is calculated here in
# code from quantity and unit price, so the model never does the arithmetic. Nothing is saved until
# the user approves.
import io
import os
import re
import uuid
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import streamlit as st
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from word_tool import (FILES_FOLDER, NAVY, ACCENT, BAND, LINE, GREY, NAME_RE, _rgb, _shade, _bottom_border,
                       _table_borders, _repeat_header, _free_name)

PLACEHOLDER_RE = re.compile(r"\[[^\]\n]{1,60}\]")
CENT = Decimal("0.01")
MAX_ITEMS = 40
MAX_LINE = 600


def _today():
    return datetime.now().strftime("%d %B %Y").lstrip("0")


def _clean(value):
    return " ".join(str(value or "").split())


def _lines(values):
    return [_clean(v) for v in (values or []) if _clean(v)]


def _markdown(texts):
    return any("**" in t or t.lstrip().startswith(("#", "•", "- ")) for t in texts)


# ---------- shared layout ----------

def _new_doc():
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, side, Cm(2))
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(4)
    normal.paragraph_format.line_spacing = 1.1
    return doc


def _para(doc, text="", bold=False, size=None, color=None, after=None, before=None, align=None, italic=False):
    p = doc.add_paragraph()
    if text:
        r = p.add_run(text)
        r.bold, r.italic = bold, italic
        if size:
            r.font.size = Pt(size)
        if color:
            r.font.color.rgb = _rgb(color)
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    if before is not None:
        p.paragraph_format.space_before = Pt(before)
    if align:
        p.alignment = align
    return p


def _heading(doc, text):
    h = _para(doc, text.upper(), bold=True, size=11, color=NAVY, before=10, after=4)
    _bottom_border(h, NAVY, 6)
    h.paragraph_format.keep_with_next = True
    return h


def _table(doc, header, rows, widths, right=(), bold_last=0):
    # header: list of names; rows: list of lists of text; widths in cm; right: column indexes aligned right;
    # bold_last: how many final rows are totals (bold, no banding)
    table = doc.add_table(rows=1, cols=len(header))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _table_borders(table, LINE)

    def fill(cell, text, bold=False, color=None, col=0):
        cell.text = ""
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.space_before = Pt(2)
        if col in right:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = p.add_run(text)
        run.font.size = Pt(10)
        run.bold = bold
        if color:
            run.font.color.rgb = _rgb(color)

    for c, name in enumerate(header):
        cell = table.rows[0].cells[c]
        cell.width = Cm(widths[c])
        _shade(cell, NAVY)
        fill(cell, name, bold=True, color="FFFFFF", col=c)
    _repeat_header(table.rows[0])
    for r, row in enumerate(rows):
        total_row = r >= len(rows) - bold_last
        cells = table.add_row().cells
        for c in range(len(header)):
            cells[c].width = Cm(widths[c])
            if total_row:
                _shade(cells[c], BAND)
            elif r % 2 == 1:
                _shade(cells[c], "FAFAFA")
            fill(cells[c], row[c] if c < len(row) else "", bold=total_row, col=c)
    return table


def _finish(doc):
    buffer = io.BytesIO()
    doc.save(buffer)
    data = buffer.getvalue()
    Document(io.BytesIO(data))  # must open again, or the file is not valid
    return data


# ---------- meeting minutes ----------

def check_minutes(spec):
    problems = []
    if not NAME_RE.fullmatch(spec.get("output_name") or ""):
        problems.append("output_name must be a plain file name ending in .docx")
    if not spec["meeting_title"]:
        problems.append("meeting_title is required")
    if not spec["items"] and not spec["actions"]:
        problems.append("the minutes need at least one agenda item or one action")
    if len(spec["items"]) > MAX_ITEMS or len(spec["actions"]) > MAX_ITEMS:
        problems.append(f"too many items (maximum {MAX_ITEMS})")
    texts = [spec["meeting_title"]] + [i["topic"] for i in spec["items"]]
    for i in spec["items"]:
        texts += i["discussion"] + i["decisions"]
    texts += [a["action"] for a in spec["actions"]]
    if any(len(t) > MAX_LINE for t in texts):
        problems.append("one point is too long; keep each point to one or two sentences")
    if _markdown(texts):
        problems.append("plain text only: no markdown and no bullet characters (bullets are added in code)")
    return problems


def minutes_warnings(spec):
    warnings = []
    texts = [spec["meeting_title"], spec["date"], spec["location"], spec["next_meeting"]] + spec["attendees"]
    for i in spec["items"]:
        texts += [i["topic"]] + i["discussion"] + i["decisions"]
    for a in spec["actions"]:
        texts += [a["action"], a["owner"], a["due"]]
    holes = [h for t in texts for h in PLACEHOLDER_RE.findall(t)]
    if holes:
        warnings.append("Unfilled placeholders to complete before sending: " + ", ".join(dict.fromkeys(holes)))
    if not spec["attendees"]:
        warnings.append("No attendees are listed.")
    if not spec["date"]:
        warnings.append("No meeting date was given, so today's date is used. Check it.")
    loose = [a["action"][:50] for a in spec["actions"] if not a["owner"] or not a["due"]]
    if loose:
        warnings.append("Actions with no owner or no due date (they tend not to get done): " + " | ".join(loose[:6]))
    if not any(i["decisions"] for i in spec["items"]) and not spec["actions"]:
        warnings.append("The minutes record no decisions and no actions. Check nothing was missed.")
    warnings.append("Minutes are a record of what was said. Check names, decisions and dates against your own "
                    "notes before sending them to anyone.")
    return warnings


def minutes_text(spec):
    out = [spec["meeting_title"], "Minutes of meeting", "",
           "Date: " + (spec["date"] or _today())]
    for label, key in (("Time", "time"), ("Location", "location"), ("Chair", "chair"), ("Minutes by", "note_taker")):
        if spec[key]:
            out.append(f"{label}: {spec[key]}")
    if spec["attendees"]:
        out.append("Attendees: " + ", ".join(spec["attendees"]))
    if spec["apologies"]:
        out.append("Apologies: " + ", ".join(spec["apologies"]))
    for n, item in enumerate(spec["items"], 1):
        out += ["", f"{n}. {item['topic']}"]
        out += ["   - " + d for d in item["discussion"]]
        out += ["   Decision: " + d for d in item["decisions"]]
    if spec["actions"]:
        out += ["", "ACTIONS"]
        out += [f"   - {a['action']} | Owner: {a['owner'] or '?'} | Due: {a['due'] or '?'}" for a in spec["actions"]]
    if spec["next_meeting"]:
        out += ["", "Next meeting: " + spec["next_meeting"]]
    return "\n".join(out)


def build_minutes(spec):
    doc = _new_doc()
    bar = _para(doc, after=6)
    _bottom_border(bar, ACCENT, 24)
    _para(doc, spec["meeting_title"], bold=True, size=20, color=NAVY, after=0)
    _para(doc, "Minutes of meeting", size=11, color=GREY, after=8)
    details = [("Date", spec["date"] or _today()), ("Time", spec["time"]), ("Location", spec["location"]),
               ("Chair", spec["chair"]), ("Minutes by", spec["note_taker"]),
               ("Attendees", ", ".join(spec["attendees"])), ("Apologies", ", ".join(spec["apologies"]))]
    for label, value in details:
        if value:
            p = _para(doc, after=1)
            p.add_run(label + ": ").bold = True
            p.add_run(value)
    if spec["items"]:
        _heading(doc, "Discussion")
        for n, item in enumerate(spec["items"], 1):
            t = _para(doc, f"{n}. {item['topic']}", bold=True, before=6, after=2)
            t.paragraph_format.keep_with_next = True
            for point in item["discussion"]:
                doc.add_paragraph(point, style="List Bullet").paragraph_format.space_after = Pt(1)
            for decision in item["decisions"]:
                p = _para(doc, after=2)
                p.paragraph_format.left_indent = Cm(0.63)
                r = p.add_run("Decision: ")
                r.bold = True
                r.font.color.rgb = _rgb(NAVY)
                p.add_run(decision)
    if spec["actions"]:
        _heading(doc, "Actions")
        rows = [[a["action"], a["owner"] or "Not assigned", a["due"] or "No date"] for a in spec["actions"]]
        _table(doc, ["Action", "Owner", "Due"], rows, [8.6, 3.8, 4.6])  # Due is wide enough for a full date
    if spec["next_meeting"]:
        p = _para(doc, before=10)
        p.add_run("Next meeting: ").bold = True
        p.add_run(spec["next_meeting"])
    return _finish(doc)


def propose_minutes(output_name, meeting_title, items, actions=None, date="", time="", location="", chair="",
                    note_taker="", attendees=None, apologies=None, next_meeting=""):
    spec = {
        "type": "minutes", "output_name": output_name, "meeting_title": _clean(meeting_title),
        "date": _clean(date), "time": _clean(time), "location": _clean(location), "chair": _clean(chair),
        "note_taker": _clean(note_taker), "attendees": _lines(attendees), "apologies": _lines(apologies),
        "next_meeting": _clean(next_meeting),
        "items": [{"topic": _clean(i.get("topic")), "discussion": _lines(i.get("discussion")),
                   "decisions": _lines(i.get("decisions"))} for i in (items or []) if _clean(i.get("topic"))],
        "actions": [{"action": _clean(a.get("action")), "owner": _clean(a.get("owner")), "due": _clean(a.get("due"))}
                    for a in (actions or []) if _clean(a.get("action"))],
    }
    problems = check_minutes(spec)
    if problems:
        return "Not proposed. Fix these and propose again: " + "; ".join(problems)
    try:
        build_minutes(spec)
    except Exception as e:
        return "Not proposed: the minutes could not be built and nothing was saved. Error: " + str(e)[:600]
    return _queue(spec, minutes_warnings(spec), minutes_text(spec), "minutes")


# ---------- invoices and quotations ----------

def _money(value):
    try:
        d = Decimal(str(value).replace(",", "").strip())
    except (InvalidOperation, ValueError):
        return None
    return d if d.is_finite() else None


def _fmt(amount, currency):
    return f"{currency} {amount.quantize(CENT, rounding=ROUND_HALF_UP):,.2f}"


def _qty(q):
    return f"{q.normalize():f}" if q != q.to_integral() else str(int(q))


def calculate(spec):
    # Every amount is worked out here. Rounding is to 2 decimals, half up, on each line and on the tax.
    lines = []
    subtotal = Decimal("0")
    for item in spec["items"]:
        total = (item["quantity"] * item["unit_price"]).quantize(CENT, rounding=ROUND_HALF_UP)
        lines.append({**item, "total": total})
        subtotal += total
    discount = min(spec["discount"], subtotal)
    taxable = subtotal - discount
    tax = (taxable * spec["tax_percent"] / Decimal("100")).quantize(CENT, rounding=ROUND_HALF_UP)
    return {"lines": lines, "subtotal": subtotal, "discount": discount, "taxable": taxable, "tax": tax,
            "total": taxable + tax}


def check_invoice(spec, raw_items):
    problems = []
    if not NAME_RE.fullmatch(spec.get("output_name") or ""):
        problems.append("output_name must be a plain file name ending in .docx")
    if spec["kind"] not in ("invoice", "quotation"):
        problems.append("kind must be invoice or quotation")
    if not spec["seller_name"]:
        problems.append("seller_name is required (who the document is from)")
    if not spec["client_name"]:
        problems.append("client_name is required (who it is for)")
    if not re.fullmatch(r"[A-Z]{3}", spec["currency"]):
        problems.append("currency must be a three-letter code such as AED, USD or ZWG")
    if not raw_items:
        problems.append("at least one item is required")
    if len(raw_items) > MAX_ITEMS:
        problems.append(f"too many items (maximum {MAX_ITEMS})")
    for n, item in enumerate(raw_items, 1):
        q, p = _money(item.get("quantity", 1)), _money(item.get("unit_price"))
        if not _clean(item.get("description")):
            problems.append(f"item {n} has no description")
        if q is None or q <= 0:
            problems.append(f"item {n}: quantity must be a number above zero")
        if p is None or p < 0:
            problems.append(f"item {n}: unit_price must be a number, zero or above (never a calculated total)")
    if spec["tax_percent"] is None or not (Decimal("0") <= spec["tax_percent"] <= Decimal("100")):
        problems.append("tax_percent must be a number from 0 to 100")
    if spec["discount"] is None or spec["discount"] < 0:
        problems.append("discount must be an amount of zero or above")
    texts = [i.get("description", "") for i in raw_items] + spec["notes"] + spec["payment_details"]
    if _markdown([str(t) for t in texts]):
        problems.append("plain text only: no markdown and no bullet characters")
    return problems


def invoice_warnings(spec, calc):
    warnings = []
    word = "invoice" if spec["kind"] == "invoice" else "quotation"
    texts = ([spec["seller_name"], spec["client_name"], spec["number"], spec["second_date"]] + spec["seller_lines"]
             + spec["client_lines"] + spec["notes"] + spec["payment_details"] + [i["description"] for i in spec["items"]])
    holes = [h for t in texts for h in PLACEHOLDER_RE.findall(t)]
    if holes:
        warnings.append("Unfilled placeholders to complete before sending: " + ", ".join(dict.fromkeys(holes)))
    if not spec["number"]:
        warnings.append(f"The {word} has no number. Give each one a unique number so it can be tracked.")
    if not spec["second_date"]:
        warnings.append("No due date was given." if spec["kind"] == "invoice"
                        else "No 'valid until' date was given, so the client cannot tell how long the price holds.")
    if not spec["seller_lines"]:
        warnings.append("No address or contact details are shown for the sender.")
    if spec["kind"] == "invoice" and not spec["payment_details"]:
        warnings.append("No payment details are shown, so the client will not know how to pay.")
    if spec["tax_percent"] == 0:
        warnings.append("No tax is added. If you must charge tax (for example VAT), give the rate and your tax "
                        "registration number.")
    elif not any(re.search(r"\b(TRN|VAT|tax)\b", l, re.I) for l in spec["seller_lines"]):
        warnings.append("Tax is charged but no tax registration number is shown in the sender details.")
    if spec["discount"] > calc["subtotal"]:
        warnings.append("The discount was larger than the subtotal, so it was limited to the subtotal.")
    zero = [i["description"][:40] for i in spec["items"] if i["unit_price"] == 0]
    if zero:
        warnings.append("Items priced at zero: " + " | ".join(zero))
    warnings.append(f"The totals were calculated by the app from quantity and unit price. Check every price, the "
                    f"tax rate and the client's details yourself. This is a document layout, not tax or legal advice.")
    return warnings


def invoice_text(spec, calc):
    cur = spec["currency"]
    title = "INVOICE" if spec["kind"] == "invoice" else "QUOTATION"
    out = [title + (" " + spec["number"] if spec["number"] else ""), "Date: " + (spec["date"] or _today())]
    if spec["second_date"]:
        out.append(("Due: " if spec["kind"] == "invoice" else "Valid until: ") + spec["second_date"])
    out += ["", "From: " + spec["seller_name"]] + ["      " + l for l in spec["seller_lines"]]
    out += ["To:   " + spec["client_name"]] + ["      " + l for l in spec["client_lines"]] + [""]
    for l in calc["lines"]:
        out.append(f"- {l['description']}: {_qty(l['quantity'])} x {_fmt(l['unit_price'], cur)} = {_fmt(l['total'], cur)}")
    out += ["", "Subtotal: " + _fmt(calc["subtotal"], cur)]
    if calc["discount"]:
        out.append("Discount: -" + _fmt(calc["discount"], cur))
    if spec["tax_percent"]:
        out.append(f"{spec['tax_label']} ({_qty(spec['tax_percent'])}%): " + _fmt(calc["tax"], cur))
    out.append("TOTAL: " + _fmt(calc["total"], cur))
    if spec["payment_details"]:
        out += ["", "Payment details:"] + ["  " + l for l in spec["payment_details"]]
    if spec["notes"]:
        out += ["", "Notes:"] + ["  " + l for l in spec["notes"]]
    return "\n".join(out)


def build_invoice(spec):
    calc = calculate(spec)
    cur = spec["currency"]
    doc = _new_doc()
    title = "INVOICE" if spec["kind"] == "invoice" else "QUOTATION"
    _para(doc, spec["seller_name"], bold=True, size=16, color=NAVY, after=0)
    last = None
    for line in spec["seller_lines"]:
        last = _para(doc, line, size=9.5, color=GREY, after=0)
    bar = last if last is not None else _para(doc, after=0)
    _bottom_border(bar, ACCENT, 12)
    bar.paragraph_format.space_after = Pt(12)

    _para(doc, title, bold=True, size=20, color=NAVY, after=2)
    facts = [("Number", spec["number"]), ("Date", spec["date"] or _today()),
             ("Due" if spec["kind"] == "invoice" else "Valid until", spec["second_date"])]
    for label, value in facts:
        if value:
            p = _para(doc, after=0)
            p.add_run(label + ": ").bold = True
            p.add_run(value)
    _para(doc, "Bill to" if spec["kind"] == "invoice" else "Prepared for", bold=True, color=NAVY, before=10, after=1)
    _para(doc, spec["client_name"], bold=True, after=0)
    for line in spec["client_lines"]:
        _para(doc, line, after=0)
    _para(doc, after=6)

    rows = [[l["description"], _qty(l["quantity"]), _fmt(l["unit_price"], cur), _fmt(l["total"], cur)]
            for l in calc["lines"]]
    totals = [["", "", "Subtotal", _fmt(calc["subtotal"], cur)]]
    if calc["discount"]:
        totals.append(["", "", "Discount", "-" + _fmt(calc["discount"], cur)])
    if spec["tax_percent"]:
        totals.append(["", "", f"{spec['tax_label']} ({_qty(spec['tax_percent'])}%)", _fmt(calc["tax"], cur)])
    totals.append(["", "", "Total", _fmt(calc["total"], cur)])
    _table(doc, ["Description", "Qty", "Unit price", "Amount"], rows + totals, [8.2, 1.6, 3.6, 3.6],
           right=(1, 2, 3), bold_last=len(totals))

    if spec["payment_details"]:
        _heading(doc, "Payment details")
        for line in spec["payment_details"]:
            _para(doc, line, after=1)
    if spec["notes"]:
        _heading(doc, "Notes")
        for line in spec["notes"]:
            _para(doc, line, after=1)
    return _finish(doc)


def propose_invoice(kind, output_name, seller_name, client_name, items, currency, number="", date="",
                    due_or_valid_until="", seller_lines=None, client_lines=None, tax_label="VAT", tax_percent=0,
                    discount=0, notes=None, payment_details=None):
    raw_items = items or []
    spec = {
        "type": "invoice", "kind": kind, "output_name": output_name, "seller_name": _clean(seller_name),
        "client_name": _clean(client_name), "currency": _clean(currency).upper(), "number": _clean(number),
        "date": _clean(date), "second_date": _clean(due_or_valid_until), "seller_lines": _lines(seller_lines),
        "client_lines": _lines(client_lines), "tax_label": _clean(tax_label) or "VAT",
        "tax_percent": _money(tax_percent if tax_percent not in ("", None) else 0),
        "discount": _money(discount if discount not in ("", None) else 0),
        "notes": _lines(notes), "payment_details": _lines(payment_details), "items": [],
    }
    problems = check_invoice(spec, raw_items)
    if problems:
        return "Not proposed. Fix these and propose again: " + "; ".join(dict.fromkeys(problems))
    spec["items"] = [{"description": _clean(i["description"]), "quantity": _money(i.get("quantity", 1)),
                      "unit_price": _money(i["unit_price"])} for i in raw_items]
    try:
        build_invoice(spec)
    except Exception as e:
        return "Not proposed: the document could not be built and nothing was saved. Error: " + str(e)[:600]
    calc = calculate(spec)
    word = "invoice" if kind == "invoice" else "quotation"
    return _queue(spec, invoice_warnings(spec, calc), invoice_text(spec, calc), word,
                  extra=(f" The app calculated the total as {_fmt(calc['total'], spec['currency'])}. Quote that "
                         "figure exactly if you mention it; never calculate amounts yourself."))


# ---------- approval box ----------

def _queue(spec, warnings, text, word, extra=""):
    pending = [p for p in st.session_state.get("pending_docs", []) if p["spec"]["output_name"] != spec["output_name"]]
    pending.append({"id": uuid.uuid4().hex, "spec": spec, "warnings": warnings, "text": text, "word": word})
    st.session_state.pending_docs = pending
    reply = (f"The {word} was built as a test and is now proposed to the user, who can read it in full. Nothing is "
             f"saved until they approve it. Say it is proposed, not created.{extra}")
    shown = [w for w in warnings[:-1]]  # the last warning is the standing reminder to check the document
    if shown:
        reply += ("\n\nThe user will see these warnings: " + " || ".join(shown) + ". Fix what you can with details "
                  "the user gave you, then propose again with the same output_name. Never invent a detail to "
                  "clear a warning; tell the user what is missing.")
    return reply


def _build(spec):
    return build_minutes(spec) if spec["type"] == "minutes" else build_invoice(spec)


def save_doc(spec, also_pdf=False):
    try:
        data = _build(spec)
        name = _free_name(spec["output_name"])
        path = os.path.join(FILES_FOLDER, name)
        with open(path, "wb") as f:
            f.write(data)
        pdf_name = ""
        if also_pdf:
            from pdf_tool import docx_to_pdf
            pdf_name = _free_name(os.path.splitext(name)[0] + ".pdf")
            docx_to_pdf(path, os.path.join(FILES_FOLDER, pdf_name))
        return True, "", name, pdf_name
    except Exception as e:
        return False, str(e)[:600], spec["output_name"], ""


def show_pending_docs():
    for p in list(st.session_state.get("pending_docs", [])):
        with st.container(border=True):
            st.write(f"**{p['word'].capitalize()} proposed.** It will be saved to my-files as "
                     f"{p['spec']['output_name']}. If that name is taken, a numbered name is used.")
            st.text_area("Read it all before approving", value=p["text"], height=360, disabled=True,
                         key="doc_view" + p["id"])
            for warning in p["warnings"]:
                st.warning(warning)
            c1, c2, c3 = st.columns(3)
            word_only = c1.button("Approve (save Word file)", key="docok" + p["id"])
            with_pdf = c2.button("Approve and also save PDF", key="docpdf" + p["id"])
            if word_only or with_pdf:
                st.session_state.pending_docs.remove(p)  # off the list before the slow save: no double saves
                st.session_state.last_doc_result = save_doc(p["spec"], also_pdf=with_pdf)
                st.rerun()
            if c3.button("Decline", key="docno" + p["id"]):
                st.session_state.pending_docs.remove(p)
                st.rerun()


def show_last_doc_result():
    result = st.session_state.get("last_doc_result")
    if not result:
        return
    ok, message, name, pdf_name = result
    if not ok:
        st.error("The document could not be saved: " + message)
        return
    st.success(f"Saved to my-files as {name}" + (f" and {pdf_name}." if pdf_name else "."))
    for file_name, mime, label in (
            (name, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "Download (Word)"),
            (pdf_name, "application/pdf", "Download (PDF)")):
        path = os.path.join(FILES_FOLDER, file_name) if file_name else ""
        if path and os.path.exists(path):
            with open(path, "rb") as f:
                st.download_button(label, f.read(), file_name=file_name, mime=mime, key="dl_doc_" + file_name)
