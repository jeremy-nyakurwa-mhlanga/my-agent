# cv_tool.py: builds a CV as a Word file. The layout is fixed in code and is safe for screening systems:
# one column, standard headings, contact details in the body (not the page header), real Word bullets,
# no tables, text boxes, icons or photos. The agent supplies only the content.
import io
import os
import re
import uuid
import streamlit as st
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_TAB_ALIGNMENT
from word_tool import FILES_FOLDER, NAVY, GREY, NAME_RE, _rgb, _bottom_border, _free_name
from letter_tool import (EXPERIENCE_RE, PLACEHOLDER_RE, MAX_ATTEMPTS, blocking_problems, verify_match,
                         _numbers, _source_text)

STANDARD_HEADINGS = {"profile", "summary", "education", "experience", "work experience", "projects", "skills",
                     "certificates", "certifications", "languages", "additional information", "achievements",
                     "volunteering", "leadership", "awards", "interests"}
MAX_SECTIONS = 9
MAX_ITEMS = 8
MAX_BULLETS = 6
MAX_BULLET = 300
WORD_TARGET = 550   # a graduate CV over this rarely fits one page
WORD_LIMIT = 900    # over this it will not fit two pages
PHOTO_TYPES = (".png", ".jpg", ".jpeg")
DATED_HEADINGS = {"education", "experience", "work experience"}
PERSONAL_RE = re.compile(r"\b(passport|national id|id number|identity number|date of birth|d\.o\.b|marital status|"
                         r"religion)\b", re.I)
COMPANY_RE = re.compile(r"\b(?:[A-Z][\w'’&-]* +){1,3}(?:Technology|Technologies|Limited|Ltd|LLC|Group|Bank|"
                        r"Holdings|Solutions|Consulting|Partners)\b")


def _texts(spec):
    out = [spec.get("headline", ""), spec.get("profile", "")]
    for sec in spec.get("sections", []):
        for item in sec.get("items", []):
            out += [item.get("title", ""), item.get("detail", ""), item.get("dates", "")]
            out += [str(b) for b in item.get("bullets", [])]
    return [str(t) for t in out if str(t).strip()]


def _body_words(spec):
    return sum(len(t.split()) for t in _texts(spec))


def check_cv(spec):
    problems = []
    if not NAME_RE.fullmatch(spec.get("output_name") or ""):
        problems.append("output_name must be a plain file name ending in .docx")
    if not (spec.get("full_name") or "").strip():
        problems.append("full_name is required")
    if not spec.get("contact_lines"):
        problems.append("contact_lines are required (in the body, so screening systems can read them)")
    sections = spec.get("sections")
    if not isinstance(sections, list) or not sections:
        problems.append("the CV needs at least one section")
        return problems
    if len(sections) > MAX_SECTIONS:
        problems.append(f"too many sections (maximum {MAX_SECTIONS})")
    for sec in sections:
        heading = str(sec.get("heading", "")).strip()
        if not heading:
            problems.append("every section needs a heading")
        items = sec.get("items") or []
        if not items:
            problems.append(f"section '{heading}' is empty")
        if len(items) > MAX_ITEMS:
            problems.append(f"section '{heading}' has too many items (maximum {MAX_ITEMS})")
        for item in items:
            if len(item.get("bullets") or []) > MAX_BULLETS:
                problems.append(f"an item in '{heading}' has more than {MAX_BULLETS} bullets")
            for b in item.get("bullets") or []:
                if len(str(b)) > MAX_BULLET:
                    problems.append(f"a bullet in '{heading}' is too long; keep each bullet to one or two lines")
    for text in _texts(spec) + list(spec.get("contact_lines", [])):
        if "**" in text or text.lstrip().startswith(("#", "•", "-")):
            problems.append("plain text only: no markdown, and no bullet characters (bullets are added in code)")
    if _body_words(spec) > WORD_LIMIT:
        problems.append(f"the CV is {_body_words(spec)} words; cut it to under {WORD_LIMIT}")
    for name in spec.get("source_files") or []:
        if not _source_text(name):
            problems.append(f"source file {name} was not found in my-files (use .txt, .md or .docx)")
    if spec.get("photo_file") and not _photo_path(spec["photo_file"]):
        problems.append(f"photo_file {spec['photo_file']} was not found in my-files (.png or .jpg). Ask the user to "
                        "attach their photo with the + button, or leave photo_file empty")
    return list(dict.fromkeys(problems))


def _photo_path(name):
    base = os.path.basename(name or "")
    if not base or base != name or not base.lower().endswith(PHOTO_TYPES):
        return None
    path = os.path.join(FILES_FOLDER, base)
    return path if os.path.isfile(path) else None


def cv_blocking(spec):
    # Errors the agent fixes itself before the user sees the CV: stock phrases, and institution names,
    # degree titles, dates or company names that are not in the source files.
    pseudo = {"paragraphs": _texts(spec), "subject": "", "source_files": spec.get("source_files") or []}
    problems = blocking_problems(pseudo)
    sources = "\n".join(filter(None, (_source_text(n) for n in spec.get("source_files") or [])))
    if sources:
        from letter_tool import _norm
        ns = _norm(sources)
        for m in COMPANY_RE.finditer("\n".join(_texts(spec))):
            if _norm(m.group(0)) not in ns:
                problems.append(f"the company name '{m.group(0)}' is not in the source files; spell it exactly as the "
                                "user's documents do, or ask the user")
    for text in _texts(spec) + list(spec.get("contact_lines", [])):
        if PERSONAL_RE.search(text):
            problems.append("remove ID numbers, passport details, date of birth, marital status and religion unless "
                            "the user asked for them in this chat")
            break
    return list(dict.fromkeys(problems))


def cv_warnings(spec):
    warnings = []
    holes = [h for t in _texts(spec) + list(spec.get("contact_lines", [])) for h in PLACEHOLDER_RE.findall(t)]
    if holes:
        warnings.append("Unfilled placeholders to complete before sending: " + ", ".join(dict.fromkeys(holes)))
    words = _body_words(spec)
    if words > WORD_TARGET:
        warnings.append(f"The CV is {words} words, so it will probably run onto a second page. That is fine if every "
                        "line is real proof; cut anything that is not.")
    undated = [str(i.get("title") or s.get("heading")) for s in spec.get("sections", [])
               if str(s.get("heading", "")).strip().lower() in DATED_HEADINGS
               for i in s.get("items", []) if not str(i.get("dates", "")).strip()]
    if undated:
        warnings.append("Recruiters look at titles, companies and dates first. These entries have no dates: "
                        + ", ".join(undated))
    if spec.get("photo_file"):
        warnings.append("This CV includes a photo. Use this version only for a job you send directly to a person "
                        "(for example a UAE email application). Do not upload it to an online portal or "
                        "screening system; use a version without the photo there.")
    odd = [s.get("heading") for s in spec.get("sections", []) if str(s.get("heading", "")).strip().lower()
           not in STANDARD_HEADINGS]
    if odd:
        warnings.append("Non-standard section headings can confuse screening systems: " + ", ".join(odd))
    if not spec.get("source_files"):
        warnings.append("No source files were given, so names, dates and numbers could not be checked.")
    sources = "\n".join(filter(None, (_source_text(n) for n in spec.get("source_files") or [])))
    if sources:
        missing = sorted({n for t in _texts(spec) for n in _numbers(t)} - _numbers(sources))
        if missing:
            warnings.append("Numbers in the CV that were not found in the source files: " + ", ".join(missing))
    claims = []
    for t in _texts(spec):
        for m in EXPERIENCE_RE.finditer(t):
            s = "..." + t[max(0, m.start() - 30):m.end() + 30].strip() + "..."
            if s not in claims:
                claims.append(s)
    if claims:
        warnings.append("Experience or skill claims. Keep only what is true and can be shown: " + " | ".join(claims[:8]))
    rows = verify_match(spec)
    if spec.get("match_report") and any(r["Status"].startswith("Quote NOT") for r in rows):
        warnings.append("Some evidence quotes were not found in your files. Do not rely on those rows.")
    return warnings


def plain_text(spec):
    lines = (["[Photo: " + spec["photo_file"] + "]"] if spec.get("photo_file") else []) + \
        [spec["full_name"], " | ".join(spec.get("contact_lines", []))]
    if spec.get("headline"):
        lines.append(spec["headline"])
    if spec.get("profile"):
        lines += ["", spec["profile"]]
    for sec in spec["sections"]:
        lines += ["", str(sec["heading"]).upper()]
        for item in sec.get("items", []):
            head = item.get("title", "")
            if item.get("dates"):
                head += "    " + item["dates"]
            if head.strip():
                lines.append(head)
            if item.get("detail"):
                lines.append(item["detail"])
            lines += ["  - " + str(b) for b in item.get("bullets", [])]
    return "\n".join(lines)


def build_cv(spec):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(1.8)
    section.top_margin = section.bottom_margin = Cm(1.5)
    text_width = Cm(21 - 3.6)
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(2)
    normal.paragraph_format.line_spacing = 1.05

    def para(text="", bold=False, italic=False, size=None, color=None, after=None, before=None):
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
        return p

    photo = _photo_path(spec.get("photo_file") or "")
    if photo:
        # Small headshot, right-aligned above the name. Screening software ignores images.
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        pp = doc.add_paragraph()
        pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        pp.paragraph_format.space_after = Pt(0)
        pp.add_run().add_picture(photo, width=Cm(2.6))
    para(spec["full_name"], bold=True, size=18, color=NAVY, after=1)
    para(" | ".join(spec.get("contact_lines", [])), size=9.5, color=GREY, after=2)
    if spec.get("headline"):
        para(spec["headline"], bold=True, size=10.5, after=2)
    if spec.get("profile"):
        para(spec["profile"], after=2, before=4)

    for sec in spec["sections"]:
        h = para(str(sec["heading"]).upper(), bold=True, size=11, color=NAVY, before=9, after=3)
        _bottom_border(h, NAVY, 6)
        h.paragraph_format.keep_with_next = True
        for item in sec.get("items", []):
            if item.get("title") or item.get("dates"):
                p = para(after=0, before=3)
                p.paragraph_format.tab_stops.add_tab_stop(text_width, WD_TAB_ALIGNMENT.RIGHT)
                p.paragraph_format.keep_with_next = True
                r = p.add_run(item.get("title", ""))
                r.bold = True
                if item.get("dates"):
                    d = p.add_run("\t" + item["dates"])
                    d.font.color.rgb = _rgb(GREY)
            if item.get("detail"):
                dp = para(item["detail"], italic=True, color=GREY, after=1)
                dp.paragraph_format.keep_with_next = bool(item.get("bullets"))
            for b in item.get("bullets", []):
                bp = doc.add_paragraph(str(b), style="List Bullet")
                bp.paragraph_format.space_after = Pt(1)

    buffer = io.BytesIO()
    doc.save(buffer)
    data = buffer.getvalue()
    Document(io.BytesIO(data))  # must open again, or the file is not valid
    return data


# ---------- agent tool and approval box ----------

def propose_cv(output_name, full_name, contact_lines, sections, headline="", profile="", source_files=None,
               match_report=None, photo_file=""):
    spec = {"output_name": output_name, "full_name": full_name, "contact_lines": contact_lines or [],
            "headline": headline or "", "profile": profile or "", "sections": sections or [],
            "source_files": source_files or [], "match_report": match_report or [],
            "photo_file": photo_file or ""}
    problems = check_cv(spec)
    if problems:
        return "Not proposed. Fix these and propose again: " + "; ".join(problems)
    try:
        build_cv(spec)
    except Exception as e:
        return "Not proposed: the CV could not be built and nothing was saved. Error: " + str(e)[:600]
    warnings = cv_warnings(spec)
    blocking = cv_blocking(spec)
    attempts = st.session_state.get("cv_attempts", {})
    if blocking and attempts.get(output_name, 0) < MAX_ATTEMPTS:
        attempts[output_name] = attempts.get(output_name, 0) + 1
        st.session_state.cv_attempts = attempts
        return ("Not proposed yet. The user has not seen this CV. Fix these, then call propose_cv again with the "
                "same output_name: " + "; ".join(blocking))
    if blocking:
        warnings = ["The agent could not fix these problems after several tries. Check them yourself: "
                    + "; ".join(blocking)] + warnings
    attempts.pop(output_name, None)
    st.session_state.cv_attempts = attempts
    pending = [p for p in st.session_state.get("pending_cvs", []) if p["spec"]["output_name"] != output_name]
    pending.append({"id": uuid.uuid4().hex, "spec": spec, "warnings": warnings, "match": verify_match(spec)})
    st.session_state.pending_cvs = pending
    text = ("The CV was built as a test and is now proposed to the user, who can read it in full. Nothing is saved "
            "until they approve it. Say it is proposed, not created.")
    if warnings:
        text += ("\n\nThe user will see these warnings: " + " || ".join(warnings) + ". Fix what you can with facts "
                 "from the source files, then propose again with the same output_name. Tell the user about any "
                 "warning that remains.")
    return text


def save_cv(spec, also_pdf=False):
    try:
        data = build_cv(spec)
        name = _free_name(spec["output_name"])
        path = os.path.join(FILES_FOLDER, name)
        with open(path, "wb") as f:
            f.write(data)
        message, pdf_name = "Saved.", ""
        if also_pdf:
            from pdf_tool import docx_to_pdf, page_count
            pdf_name = _free_name(os.path.splitext(name)[0] + ".pdf")
            pdf_path = os.path.join(FILES_FOLDER, pdf_name)
            docx_to_pdf(path, pdf_path)
            pages = page_count(pdf_path)
            message = f"Also saved as {pdf_name} ({pages} page{'s' if pages != 1 else ''})."
            if pages > 2:
                message += " That is more than two pages: ask the agent to cut it."
        return True, message, name, pdf_name
    except Exception as e:
        return False, str(e)[:600], spec["output_name"], ""


def show_pending_cvs():
    for p in list(st.session_state.get("pending_cvs", [])):
        with st.container(border=True):
            st.write(f"**CV proposed.** It will be saved to my-files as {p['spec']['output_name']}. If that name is "
                     "taken, a numbered name is used, so nothing is replaced.")
            st.text_area("Read the whole CV before approving", value=plain_text(p["spec"]), height=420,
                         disabled=True, key="cv_view" + p["id"])
            if p.get("match"):
                st.write("**Job requirements and your evidence**")
                st.table(p["match"])
            for warning in p["warnings"]:
                st.warning(warning)
            c1, c2, c3 = st.columns(3)
            word_only = c1.button("Approve (save Word CV)", key="cvok" + p["id"])
            with_pdf = c2.button("Approve and also save PDF", key="cvpdf" + p["id"])
            if word_only or with_pdf:
                # Take the CV off the waiting list BEFORE the slow save, so a second click while
                # Word is converting cannot save it twice.
                st.session_state.pending_cvs.remove(p)
                result = save_cv(p["spec"], also_pdf=with_pdf)
                st.session_state.last_cv_result = result
                st.rerun()
            if c3.button("Decline", key="cvno" + p["id"]):
                st.session_state.pending_cvs.remove(p)
                st.rerun()


def show_last_cv_result():
    result = st.session_state.get("last_cv_result")
    if not result:
        return
    ok, message, name, pdf_name = result
    if not ok:
        st.error("The CV could not be saved: " + message)
        return
    st.success(f"CV saved to my-files as {name}." + ("" if message == "Saved." else " " + message))
    path = os.path.join(FILES_FOLDER, name)
    if os.path.exists(path):
        with open(path, "rb") as f:
            st.download_button("Download CV (Word)", f.read(), file_name=name,
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                               key="dl_cv_" + name)
    pdf_path = os.path.join(FILES_FOLDER, pdf_name) if pdf_name else ""
    if pdf_path and os.path.exists(pdf_path):
        with open(pdf_path, "rb") as f:
            st.download_button("Download CV (PDF)", f.read(), file_name=pdf_name, mime="application/pdf",
                               key="dl_cvpdf_" + pdf_name)
