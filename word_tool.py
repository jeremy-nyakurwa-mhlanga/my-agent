# word_tool.py: builds Word reports. The layout is fixed in code, so the agent only supplies content.
import os
import re
import io
import csv
import uuid
from datetime import datetime
import streamlit as st
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

FILES_FOLDER = os.path.abspath("my-files")

NAVY = "151A2D"
ACCENT = "D946EF"
BAND = "F3F4F6"
LINE = "D1D5DB"
GREY = "6B7280"

NAME_RE = re.compile(r"[\w\-. ]+\.docx")
MAX_SECTIONS = 12
MAX_TABLE_ROWS = 25
MAX_TABLE_COLS = 8
MAX_TEXT = 4000  # characters in one paragraph


def _rgb(hex_color):
    return RGBColor.from_string(hex_color)


def _source_file(name, extensions):
    # Only plain file names inside my-files are allowed
    base = os.path.basename(name or "")
    if not base or base != name or not base.lower().endswith(extensions):
        return None
    path = os.path.join(FILES_FOLDER, base)
    return path if os.path.isfile(path) else None


def _read_csv(path, limit=5000):
    with open(path, newline="", encoding="utf-8-sig") as f:
        rows = []
        for row in csv.reader(f):
            rows.append(row)
            if len(rows) >= limit:
                break
    return rows


def _to_float(text):
    cleaned = str(text).replace("$", "").replace(",", "").replace("%", "").strip()
    try:
        return float(cleaned)
    except ValueError:
        return None


def _format_cell(text, percent=False):
    value = _to_float(text)
    if value is None:
        return str(text)
    if percent:
        return f"{value:,.1f}"
    if float(value).is_integer() and "." not in str(text):
        return f"{value:,.0f}"
    if abs(value) >= 1000:
        return f"{value:,.0f}"
    return f"{value:,.2f}"


# ---------- checks ----------

def check_spec(spec):
    problems = []
    if not NAME_RE.fullmatch(spec.get("output_name") or ""):
        problems.append("output_name must be a plain file name ending in .docx")
    if not (spec.get("title") or "").strip():
        problems.append("the report needs a title")
    sections = spec.get("sections")
    if not isinstance(sections, list) or not sections:
        problems.append("the report needs at least one section")
        return problems
    if len(sections) > MAX_SECTIONS:
        problems.append(f"too many sections (maximum {MAX_SECTIONS})")
    for i, sec in enumerate(sections, 1):
        if not isinstance(sec, dict) or not (sec.get("heading") or "").strip():
            problems.append(f"section {i} needs a heading")
            continue
        for text in list(sec.get("paragraphs") or []) + list(sec.get("bullets") or []):
            if len(str(text)) > MAX_TEXT:
                problems.append(f"section {i}: one paragraph is too long; split it")
            if "**" in str(text) or str(text).lstrip().startswith("#"):
                problems.append(f"section {i}: use plain text, no markdown symbols such as ** or #")
        if sec.get("table_csv"):
            path = _source_file(sec["table_csv"], (".csv",))
            if not path:
                problems.append(f"section {i}: table file {sec['table_csv']} was not found in my-files")
            else:
                rows = _read_csv(path)
                if len(rows) < 2:
                    problems.append(f"section {i}: {sec['table_csv']} has no data rows")
                elif len(rows) - 1 > MAX_TABLE_ROWS or len(rows[0]) > MAX_TABLE_COLS:
                    problems.append(f"section {i}: {sec['table_csv']} is too big for a table "
                                    f"(maximum {MAX_TABLE_ROWS} rows and {MAX_TABLE_COLS} columns); "
                                    "use a smaller summary file")
        if sec.get("image") and not _source_file(sec["image"], (".png", ".jpg", ".jpeg")):
            problems.append(f"section {i}: picture {sec['image']} was not found in my-files")
    for name in spec.get("source_files") or []:
        if not _source_file(name, (".csv",)):
            problems.append(f"source file {name} was not found in my-files")
    return problems


def _numbers_in(text):
    found = []
    for token in re.findall(r"[-+]?\$?\d[\d,]*(?:\.\d+)?%?", text):
        raw = token.replace("$", "").replace(",", "").replace("%", "")
        try:
            value = float(raw)
        except ValueError:
            continue
        decimals = len(raw.split(".")[1]) if "." in raw else 0
        marked = ("$" in token) or ("%" in token) or ("," in token) or decimals > 0
        if not marked and (1900 <= abs(value) <= 2100 or abs(value) < 100):
            continue  # years, dates and small counts
        found.append((token, value, decimals))
    return found


def unmatched_numbers(spec):
    # Numbers in the written text that cannot be found in the source CSV files.
    # This is a warning for the user, not proof that a number is right.
    names = set(spec.get("source_files") or [])
    for sec in spec.get("sections", []):
        if sec.get("table_csv"):
            names.add(sec["table_csv"])
    source_values = []
    for name in names:
        path = _source_file(name, (".csv",))
        if path:
            for row in _read_csv(path):
                for cell in row:
                    v = _to_float(cell)
                    if v is not None:
                        source_values.append(v)
    flags = []
    for sec in spec.get("sections", []):
        for text in list(sec.get("paragraphs") or []) + list(sec.get("bullets") or []):
            for token, value, decimals in _numbers_in(str(text)):
                tolerance = 0.5 * 10 ** (-decimals) + 1e-9
                ok = any(abs(value - c) <= tolerance or abs(value - c * 100) <= tolerance
                         for c in source_values)
                if not ok and token not in flags:
                    flags.append(token)
    return flags[:15]


CLAIM_RE = re.compile(
    r"\b(every (?:year|month|quarter)|each (?:year|month|quarter)|consistently|always|never|"
    r"the only|only (?:loss|month|year)|on record|all[- ]time|"
    r"because|due to|driven by|caused by|as a result of|pressure)\b", re.I)


def claims_to_check(spec):
    # Wording that claims a pattern or a cause. The app cannot test these, so it shows them to the user.
    found = []
    for sec in spec.get("sections", []):
        if "suggest" in (sec.get("heading") or "").lower():
            continue  # ideas to investigate belong here
        for text in list(sec.get("paragraphs") or []) + list(sec.get("bullets") or []):
            for m in CLAIM_RE.finditer(str(text)):
                start = max(0, m.start() - 35)
                snippet = str(text)[start:m.end() + 35].strip()
                if snippet not in found:
                    found.append("..." + snippet + "...")
    return found[:10]


# ---------- document building ----------

def _shade(cell, hex_color):
    props = cell._tc.get_or_add_tcPr()
    shade = OxmlElement("w:shd")
    shade.set(qn("w:val"), "clear")
    shade.set(qn("w:color"), "auto")
    shade.set(qn("w:fill"), hex_color)
    props.append(shade)


def _bottom_border(paragraph, hex_color, size=18):
    props = paragraph._p.get_or_add_pPr()
    borders = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(size))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), hex_color)
    borders.append(bottom)
    props.append(borders)


def _table_borders(table, hex_color):
    props = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement("w:" + side)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), hex_color)
        borders.append(el)
    props.append(borders)


def _repeat_header(row):
    props = row._tr.get_or_add_trPr()
    flag = OxmlElement("w:tblHeader")
    flag.set(qn("w:val"), "true")
    props.append(flag)


def _field(paragraph, code, size=9):
    run = paragraph.add_run()
    run.font.size = Pt(size)
    run.font.color.rgb = _rgb(GREY)
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = code
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(begin)
    run._r.append(instr)
    run._r.append(end)


def _setup_styles(doc):
    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    for side in ("left_margin", "right_margin", "top_margin", "bottom_margin"):
        setattr(section, side, Cm(2))
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.15
    for name, size, before in (("Heading 1", 16, 16), ("Heading 2", 13, 10)):
        style = doc.styles[name]
        style.font.name = "Calibri"
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = _rgb(NAVY)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(6)
        style.paragraph_format.keep_with_next = True
    title = doc.styles["Title"]
    title.font.name = "Calibri"
    title.font.size = Pt(26)
    title.font.bold = True
    title.font.color.rgb = _rgb(NAVY)
    title.paragraph_format.space_after = Pt(2)
    ppr = title.element.get_or_add_pPr()
    for border in ppr.findall(qn("w:pBdr")):
        ppr.remove(border)  # the default Title style draws a blue line; we use our own accent bar
    footer_style = doc.styles["Footer"]
    footer_style.font.size = Pt(9)
    footer_style.font.color.rgb = _rgb(GREY)


def _add_table(doc, rows, caption):
    header, body = rows[0], rows[1:]
    count = len(header)
    table = doc.add_table(rows=1, cols=count)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    _table_borders(table, LINE)
    numeric = []
    for c in range(count):
        cells = [r[c] for r in body if c < len(r) and r[c].strip()]
        numeric.append(bool(cells) and all(_to_float(v) is not None for v in cells))
    usable = 17.0
    first = usable * 0.3 if count > 2 else usable / count
    rest = (usable - first) / (count - 1) if count > 1 else usable
    widths = [first] + [rest] * (count - 1)

    def fill(cell, text, bold=False, color=None, align=None, size=10):
        cell.text = ""
        paragraph = cell.paragraphs[0]
        paragraph.paragraph_format.space_after = Pt(2)
        paragraph.paragraph_format.space_before = Pt(2)
        if align:
            paragraph.alignment = align
        run = paragraph.add_run(text)
        run.font.size = Pt(size)
        run.bold = bold
        if color:
            run.font.color.rgb = _rgb(color)

    for c, name in enumerate(header):
        cell = table.rows[0].cells[c]
        cell.width = Cm(widths[c])
        _shade(cell, NAVY)
        fill(cell, name, bold=True, color="FFFFFF",
             align=WD_ALIGN_PARAGRAPH.RIGHT if numeric[c] else None)
    _repeat_header(table.rows[0])
    for r, row in enumerate(body):
        cells = table.add_row().cells
        for c in range(count):
            text = row[c] if c < len(row) else ""
            cells[c].width = Cm(widths[c])
            if r % 2 == 1:
                _shade(cells[c], BAND)
            fill(cells[c], _format_cell(text, "%" in header[c]) if numeric[c] else text,
                 align=WD_ALIGN_PARAGRAPH.RIGHT if numeric[c] else None)
    if caption:
        note = doc.add_paragraph()
        run = note.add_run(caption)
        run.italic = True
        run.font.size = Pt(9)
        run.font.color.rgb = _rgb(GREY)
    else:
        doc.add_paragraph()


def build_report(spec):
    # Returns (docx bytes, outline lines, unmatched numbers)
    doc = Document()
    _setup_styles(doc)

    bar = doc.add_paragraph()
    _bottom_border(bar, ACCENT, 24)
    bar.paragraph_format.space_after = Pt(8)
    doc.add_paragraph(spec["title"], style="Title")
    if spec.get("subtitle"):
        sub = doc.add_paragraph()
        run = sub.add_run(spec["subtitle"])
        run.font.size = Pt(12)
        run.font.color.rgb = _rgb(GREY)
    date = doc.add_paragraph()
    run = date.add_run("Prepared on " + datetime.now().strftime("%d %B %Y"))
    run.font.size = Pt(9)
    run.font.color.rgb = _rgb(GREY)

    outline = [spec["title"]]
    for sec in spec["sections"]:
        doc.add_heading(sec["heading"], level=1).paragraph_format.keep_with_next = True
        paragraphs = [str(p) for p in (sec.get("paragraphs") or [])]
        bullets = [str(b) for b in (sec.get("bullets") or [])]
        for text in paragraphs:
            doc.add_paragraph(text)
        for text in bullets:
            doc.add_paragraph(text, style="List Bullet")
        parts = []
        if paragraphs:
            parts.append(f"{len(paragraphs)} paragraph(s)")
        if bullets:
            parts.append(f"{len(bullets)} bullet(s)")
        if sec.get("table_csv"):
            rows = _read_csv(_source_file(sec["table_csv"], (".csv",)))
            _add_table(doc, rows, sec.get("table_caption", ""))
            parts.append(f"table from {sec['table_csv']} ({len(rows) - 1} rows)")
        if sec.get("image"):
            doc.add_picture(_source_file(sec["image"], (".png", ".jpg", ".jpeg")), width=Cm(16))
            doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
            doc.paragraphs[-1].paragraph_format.keep_with_next = True  # keep the picture with its caption
            if sec.get("image_caption"):
                cap = doc.add_paragraph()
                cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = cap.add_run(sec["image_caption"])
                run.italic = True
                run.font.size = Pt(9)
                run.font.color.rgb = _rgb(GREY)
            parts.append(f"picture {sec['image']}")
        outline.append("  " + sec["heading"] + ": " + ", ".join(parts))

    footer = doc.sections[0].footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = footer.add_run(spec["title"] + "   |   Page ")
    run.font.size = Pt(9)
    run.font.color.rgb = _rgb(GREY)
    _field(footer, "PAGE")
    run = footer.add_run(" of ")
    run.font.size = Pt(9)
    run.font.color.rgb = _rgb(GREY)
    _field(footer, "NUMPAGES")

    buffer = io.BytesIO()
    doc.save(buffer)
    data = buffer.getvalue()
    Document(io.BytesIO(data))  # must open again, or the file is not valid
    return data, outline, unmatched_numbers(spec)


# ---------- agent tool and approval box ----------

def propose_report(title, subtitle, output_name, sections, source_files=None):
    spec = {"title": title, "subtitle": subtitle or "", "output_name": output_name,
            "sections": sections, "source_files": source_files or []}
    problems = check_spec(spec)
    if problems:
        return "Not proposed. Fix these and propose again: " + "; ".join(problems)
    try:
        data, outline, flags = build_report(spec)
    except Exception as e:
        return ("Not proposed: the document could not be built, so the user has not seen it and nothing "
                "was saved. Error: " + str(e)[:600])
    pending = [p for p in st.session_state.get("pending_reports", []) if p["spec"]["output_name"] != output_name]
    claims = claims_to_check(spec)
    pending.append({"id": uuid.uuid4().hex, "spec": spec, "outline": outline, "flags": flags, "claims": claims})
    st.session_state.pending_reports = pending
    text = ("The report was built as a test and is now proposed to the user. Nothing is saved to my-files until "
            "they approve it. Say it is proposed, not created. Outline:\n" + "\n".join(outline))
    if flags:
        text += ("\n\nThese numbers in your written text were NOT found in the source files: " + ", ".join(flags)
                 + ". The user will see this warning. If one is your own calculation, say so in the text "
                   "('calculated from the dashboard figures'); if it is a mistake, fix it and propose again "
                   "with the same output_name. Tell the user about any that remain.")
    if claims:
        text += ("\n\nThese phrases claim a pattern or a cause. The user will see them as a warning: "
                 + " | ".join(claims) + ". Keep one only if you checked it in the data you read in this chat; "
                 "otherwise reword it to what the numbers show, or move it to Suggestions, and propose again "
                 "with the same output_name. Tell the user about any that remain.")
    return text


def _free_name(name):
    base, ext = os.path.splitext(name)
    candidate, n = name, 2
    while os.path.exists(os.path.join(FILES_FOLDER, candidate)):
        candidate = f"{base}_{n}{ext}"
        n += 1
    return candidate


def save_report(spec):
    try:
        data, _, _ = build_report(spec)
        name = _free_name(spec["output_name"])
        with open(os.path.join(FILES_FOLDER, name), "wb") as f:
            f.write(data)
        return True, "Saved.", name
    except Exception as e:
        return False, str(e)[:600], spec["output_name"]


def show_pending_reports():
    for p in list(st.session_state.get("pending_reports", [])):
        with st.container(border=True):
            st.write(f"**Word report proposed:** {p['spec']['title']}")
            st.write(f"Will be saved to my-files as {p['spec']['output_name']}. If that name is taken, "
                     "a numbered name is used, so nothing is replaced.")
            st.text("\n".join(p["outline"]))
            if p["flags"]:
                st.warning("These numbers in the text were not found in the source files. Check them "
                           "before using the report: " + ", ".join(p["flags"]))
            if p.get("claims"):
                st.warning("The text claims a pattern or a cause here. The app cannot check these, so compare "
                           "them with your data before using the report: " + " | ".join(p["claims"]))
            c1, c2 = st.columns(2)
            if c1.button("Approve (save Word report)", key="rpok" + p["id"]):
                ok, message, name = save_report(p["spec"])
                st.session_state.pending_reports.remove(p)
                st.session_state.last_report_result = (ok, message, name)
                st.rerun()
            if c2.button("Decline", key="rpno" + p["id"]):
                st.session_state.pending_reports.remove(p)
                st.rerun()


def show_last_report_result():
    result = st.session_state.get("last_report_result")
    if not result:
        return
    ok, message, name = result
    if ok:
        st.success(f"Report saved to my-files as {name}.")
        path = os.path.join(FILES_FOLDER, name)
        if os.path.exists(path):
            with open(path, "rb") as f:
                st.download_button("Download report", f.read(), file_name=name,
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                   key="dl_report_" + name)
    else:
        st.error("The report could not be saved: " + message)
