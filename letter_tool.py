# letter_tool.py: builds Word letters and cover letters. The layout is fixed in code.
import os
import re
import io
import uuid
import unicodedata
from datetime import datetime
import streamlit as st
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from word_tool import FILES_FOLDER, GREY, NAVY, ACCENT, NAME_RE, _rgb, _bottom_border, _free_name, _source_file

KINDS = ("cover_letter", "formal_letter")
MAX_PARAGRAPHS = 10
MAX_TEXT = 3000
WORD_LIMIT = {"cover_letter": 350, "formal_letter": 450}  # body words; above this it will not fit one page well
PLACEHOLDER_RE = re.compile(r"\[[^\]\n]{1,60}\]")
EXPERIENCE_RE = re.compile(
    r"\b(\d+\+?\s+years?|expert|extensive|proven track record|award[- ]winning|certified|fluent|"
    r"led a team|managed a team|top performer|exceeded)\b", re.I)


def _source_text(name):
    path = _source_file(name, (".txt", ".md", ".docx"))
    if not path:
        return None
    if path.lower().endswith(".docx"):
        doc = Document(path)
        parts = [p.text for p in doc.paragraphs]
        for table in doc.tables:
            for row in table.rows:
                parts.extend(cell.text for cell in row.cells)
        return "\n".join(parts)[:200000]
    with open(path, encoding="utf-8", errors="ignore") as f:
        return f.read()[:200000]


def _body_texts(spec):
    return [str(t) for t in spec.get("paragraphs", [])]


def _all_texts(spec):
    texts = _body_texts(spec)
    for key in ("subject", "salutation", "closing", "sign_off_name", "enclosures", "sender_name", "date"):
        if spec.get(key):
            texts.append(str(spec[key]))
    texts += [str(x) for x in spec.get("sender_lines", []) + spec.get("recipient_lines", [])]
    return texts


def check_letter(spec):
    problems = []
    if not NAME_RE.fullmatch(spec.get("output_name") or ""):
        problems.append("output_name must be a plain file name ending in .docx")
    if spec.get("kind") not in KINDS:
        problems.append("kind must be cover_letter or formal_letter")
    for key in ("sender_name", "salutation", "closing", "sign_off_name"):
        if not (spec.get(key) or "").strip():
            problems.append(f"{key} is required")
    paragraphs = spec.get("paragraphs")
    if not isinstance(paragraphs, list) or not paragraphs:
        problems.append("the letter needs at least one paragraph")
    elif len(paragraphs) > MAX_PARAGRAPHS:
        problems.append(f"too many paragraphs (maximum {MAX_PARAGRAPHS})")
    for text in _all_texts(spec):
        if len(text) > MAX_TEXT:
            problems.append("one paragraph is too long; split it")
        if "**" in text or text.lstrip().startswith("#"):
            problems.append("use plain text, no markdown symbols such as ** or #")
    for name in spec.get("source_files") or []:
        if not _source_file(name, (".txt", ".md", ".docx")):
            problems.append(f"source file {name} was not found in my-files (use .txt, .md or .docx)")
    return list(dict.fromkeys(problems))


def _numbers(text):
    out = set()
    for token in re.findall(r"\$?\d[\d,]*(?:\.\d+)?%?", text):
        raw = token.replace("$", "").replace(",", "").replace("%", "")
        try:
            value = float(raw)
        except ValueError:
            continue
        marked = "$" in token or "%" in token or "." in raw  # decimals such as a GPA are checked too
        if not marked and (1900 <= value <= 2100 or value < 10):
            continue  # years and small counts
        out.add(raw.rstrip("0").rstrip(".") if "." in raw else raw)
    return out


def letter_warnings(spec):
    # Things the user must look at before sending. None of these prove anything is wrong.
    warnings = []
    holes = []
    for text in _all_texts(spec):
        holes += PLACEHOLDER_RE.findall(text)
    if holes:
        warnings.append("Unfilled placeholders to complete before sending: " + ", ".join(dict.fromkeys(holes)))
    words = sum(len(t.split()) for t in _body_texts(spec))
    limit = WORD_LIMIT.get(spec.get("kind"), 450)
    if words > limit:
        warnings.append(f"The body is {words} words. Over about {limit} it may not fit on one page.")
    if spec.get("kind") == "cover_letter":
        if not spec.get("source_files"):
            warnings.append("No source files were given, so names, dates and numbers could not be checked against "
                            "your documents.")
        rows = verify_match(spec)
        if not rows:
            warnings.append("No requirement match report was given, so there is no check that each requirement "
                            "in the job ad is backed by your files.")
        elif any(r["Status"].startswith("Quote NOT") for r in rows):
            warnings.append("Some evidence quotes were not found in your files. Do not rely on those rows.")
    sources = "\n".join(filter(None, (_source_text(n) for n in spec.get("source_files") or [])))
    if sources:
        known = _numbers(sources)
        missing = sorted({n for t in _body_texts(spec) for n in _numbers(t)} - known)
        if missing:
            warnings.append("Numbers in the letter that were not found in the source files: " + ", ".join(missing))
    claims = []
    for text in _body_texts(spec):
        for m in EXPERIENCE_RE.finditer(text):
            snippet = "..." + text[max(0, m.start() - 30):m.end() + 30].strip() + "..."
            if snippet not in claims:
                claims.append(snippet)
    if claims:
        warnings.append("Experience or skill claims. Keep only what is true and can be shown: " + " | ".join(claims[:8]))
    return warnings



CLICHES = [
    "passionate about", "hard-working", "hardworking", "hard working", "team player", "fast-paced", "dynamic",
    "go-getter", "results-driven", "results driven", "think outside the box", "perfect fit", "ideal candidate",
    "strong foundation", "proven track record", "eager to begin", "i believe i would be", "excited to apply",
    "self-motivated", "detail-oriented", "synergy", "in today's", "highly motivated", "quick learner",
]
MONTHS = "January|February|March|April|May|June|July|August|September|October|November|December"
DATE_RE = re.compile(r"\b(?:\d{1,2}\s+)?(?:" + MONTHS + r")\s+\d{4}\b")
# Spaces only (never line breaks), so a name cannot run from one line into the next.
INSTITUTION_RE = re.compile(
    r"\b(?:[A-Z][\w'\u2019.-]* +){0,5}?(?:(?:University|College|Institute|Business School|Academy|Polytechnic|School)\b *)+"
    r"(?:of +[A-Z][\w'\u2019.-]*)?")
_DEG = r"(?:BBA|BSc|BA|MBA|MSc|BEng|MEng)"
# The words after "in" may not include another degree, so "BBA in X BBA in Y" checks both titles.
DEGREE_RE = re.compile(r"\b" + _DEG + r" +in +((?:(?!" + _DEG + r"\b)[A-Za-z&]+ +){1,4}(?!" + _DEG + r"\b)[A-Za-z&]+)")
MAX_ATTEMPTS = 3


def _norm(text):
    text = unicodedata.normalize("NFKD", str(text))
    text = "".join(c for c in text if not unicodedata.combining(c)).lower().replace("&", " and ")
    return re.sub(r"[^a-z0-9]+", " ", text).strip()


def _sources_norm(spec):
    texts = [_source_text(n) for n in spec.get("source_files") or []]
    return _norm("\n".join(t for t in texts if t))


def blocking_problems(spec):
    # Errors the agent can fix itself. The letter is not shown to the user until they are fixed.
    problems = []
    body = " ".join(_body_texts(spec)).lower()
    found = [c for c in CLICHES if c in body]
    if found:
        problems.append("rewrite without these stock phrases, using a specific true example instead: "
                        + ", ".join(found))
    sources = _sources_norm(spec)
    if sources:
        text = "\n".join(_body_texts(spec) + [spec.get("subject", "")])
        for m in INSTITUTION_RE.finditer(text):
            name = m.group(0).strip()
            if len(name.split()) >= 2 and _norm(name) not in sources:
                problems.append(f"the institution '{name}' is not in the source files; use the name exactly as "
                                "the user's documents show it, or ask the user")
        for m in DEGREE_RE.finditer(text):
            words = m.group(1).split()[:3]
            phrase = _norm(m.group(0).split(" in ")[0] + " in " + " ".join(words))
            if phrase not in sources:
                problems.append(f"the degree title '{m.group(0).strip()}' is not in the source files; use the title "
                                "exactly as the user's documents show it, or ask the user")
        for m in DATE_RE.finditer(text):
            if _norm(m.group(0)) not in sources:
                problems.append(f"the date '{m.group(0)}' is not in the source files; use only dates the user gave, "
                                "or ask the user")
    return list(dict.fromkeys(problems))


def verify_match(spec):
    # Checks each claimed piece of evidence against the source files.
    sources = _sources_norm(spec)
    rows = []
    for item in spec.get("match_report") or []:
        requirement = str(item.get("requirement", "")).strip()
        evidence = str(item.get("evidence", "")).strip()
        if not requirement:
            continue
        if not evidence:
            status = "No evidence. The letter must not claim this"
        elif len(_norm(evidence)) >= 10 and _norm(evidence) in sources:
            status = "Supported by your files"
        else:
            status = "Quote NOT found in your files. Do not rely on it"
        rows.append({"Requirement": requirement, "Evidence": evidence or "-", "Status": status})
    return rows


def plain_text(spec):
    lines = [spec["sender_name"]] + list(spec.get("sender_lines", [])) + [""]
    lines += [spec.get("date") or datetime.now().strftime("%d %B %Y").lstrip("0"), ""]
    if spec.get("recipient_lines"):
        lines += list(spec["recipient_lines"]) + [""]
    if spec.get("subject"):
        lines += [spec["subject"], ""]
    lines += [spec["salutation"], ""]
    for text in spec["paragraphs"]:
        lines += [text, ""]
    lines += [spec["closing"], "", spec["sign_off_name"]]
    if spec.get("enclosures"):
        lines += ["", "Enclosures: " + spec["enclosures"]]
    return "\n".join(lines)


def build_letter(spec):
    doc = Document()
    section = doc.sections[0]
    section.page_width, section.page_height = Cm(21), Cm(29.7)
    section.left_margin = section.right_margin = Cm(2.5)
    section.top_margin = section.bottom_margin = Cm(2)
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(11)
    normal.paragraph_format.space_after = Pt(8)
    normal.paragraph_format.line_spacing = 1.1

    def add(text, bold=False, size=None, color=None, after=None, align=None):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.bold = bold
        if size:
            run.font.size = Pt(size)
        if color:
            run.font.color.rgb = _rgb(color)
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        if align:
            p.alignment = align
        return p

    last = add(spec["sender_name"], bold=True, size=16, color=NAVY, after=2)
    for line in spec.get("sender_lines", []):
        last = add(line, size=10, color=GREY, after=0)
    _bottom_border(last, ACCENT, 12)
    last.paragraph_format.space_after = Pt(16)

    add(spec.get("date") or datetime.now().strftime("%d %B %Y").lstrip("0"), after=12)
    recipient = spec.get("recipient_lines", [])
    for i, line in enumerate(recipient):
        add(line, after=12 if i == len(recipient) - 1 else 0)
    if spec.get("subject"):
        add(spec["subject"], bold=True, after=10)
    add(spec["salutation"], after=8)
    for text in spec["paragraphs"]:
        add(text)
    add(spec["closing"], after=30)
    add(spec["sign_off_name"], bold=True, after=8)
    if spec.get("enclosures"):
        add("Enclosures: " + spec["enclosures"], size=9, color=GREY)

    buffer = io.BytesIO()
    doc.save(buffer)
    data = buffer.getvalue()
    Document(io.BytesIO(data))  # must open again, or the file is not valid
    return data


# ---------- agent tool and approval box ----------

def propose_letter(kind, output_name, sender_name, sender_lines, recipient_lines, date, subject,
                   salutation, paragraphs, closing, sign_off_name, enclosures="", source_files=None, match_report=None):
    spec = {"kind": kind, "output_name": output_name, "sender_name": sender_name,
            "sender_lines": sender_lines or [], "recipient_lines": recipient_lines or [],
            "date": date or "", "subject": subject or "", "salutation": salutation,
            "paragraphs": paragraphs, "closing": closing, "sign_off_name": sign_off_name,
            "enclosures": enclosures or "", "source_files": source_files or [], "match_report": match_report or []}
    problems = check_letter(spec)
    if problems:
        return "Not proposed. Fix these and propose again: " + "; ".join(problems)
    try:
        build_letter(spec)
    except Exception as e:
        return "Not proposed: the letter could not be built and nothing was saved. Error: " + str(e)[:600]
    warnings = letter_warnings(spec)
    blocking = blocking_problems(spec)
    attempts = st.session_state.get("letter_attempts", {})
    if blocking and attempts.get(output_name, 0) < MAX_ATTEMPTS:
        attempts[output_name] = attempts.get(output_name, 0) + 1
        st.session_state.letter_attempts = attempts
        return ("Not proposed yet. The user has not seen this letter. Fix these, then call propose_letter again "
                "with the same output_name: " + "; ".join(blocking))
    if blocking:
        warnings = ["The agent could not fix these problems after several tries. Check them yourself: "
                    + "; ".join(blocking)] + warnings
    attempts.pop(output_name, None)
    st.session_state.letter_attempts = attempts
    pending = [p for p in st.session_state.get("pending_letters", []) if p["spec"]["output_name"] != output_name]
    pending.append({"id": uuid.uuid4().hex, "spec": spec, "warnings": warnings, "match": verify_match(spec)})
    st.session_state.pending_letters = pending
    text = ("The letter was built as a test and is now proposed to the user, who can read it in full. Nothing is "
            "saved until they approve it. Say it is proposed, not created.")
    if warnings:
        text += ("\n\nThe user will see these warnings: " + " || ".join(warnings) + ". Fix what you can: replace "
                 "placeholders only with facts the user gave you, and remove any claim you cannot support. Then "
                 "propose again with the same output_name. Tell the user about any warning that remains.")
    return text


def save_letter(spec):
    try:
        data = build_letter(spec)
        name = _free_name(spec["output_name"])
        with open(os.path.join(FILES_FOLDER, name), "wb") as f:
            f.write(data)
        return True, "Saved.", name
    except Exception as e:
        return False, str(e)[:600], spec["output_name"]


def show_pending_letters():
    for p in list(st.session_state.get("pending_letters", [])):
        with st.container(border=True):
            label = "Cover letter" if p["spec"]["kind"] == "cover_letter" else "Letter"
            st.write(f"**{label} proposed.** It will be saved to my-files as {p['spec']['output_name']}. "
                     "If that name is taken, a numbered name is used, so nothing is replaced.")
            st.text_area("Read the whole letter before approving", value=plain_text(p["spec"]),
                         height=380, disabled=True, key="lt_view" + p["id"])
            if p.get("match"):
                st.write("**Job requirements and your evidence**")
                st.table(p["match"])
            for warning in p["warnings"]:
                st.warning(warning)
            c1, c2, c3 = st.columns(3)
            keep = c2.button("Approve and keep as a good example", key="ltgood" + p["id"],
                             help="Also saves the text as good_letter_....txt, so future letters can follow its "
                                  "tone and structure. Its facts are never reused; facts come from evidence.md.")
            if c1.button("Approve (save Word letter)", key="ltok" + p["id"]) or keep:
                ok, message, name = save_letter(p["spec"])
                if ok and keep:
                    from learning_tool import save_good_example
                    example = save_good_example(name, plain_text(p["spec"]))
                    message = f"Saved. Also kept as a good example: {example}"
                st.session_state.pending_letters.remove(p)
                st.session_state.last_letter_result = (ok, message, name)
                st.rerun()
            if c3.button("Decline", key="ltno" + p["id"]):
                st.session_state.pending_letters.remove(p)
                st.rerun()


def show_last_letter_result():
    result = st.session_state.get("last_letter_result")
    if not result:
        return
    ok, message, name = result
    if ok:
        st.success(f"Letter saved to my-files as {name}." + (" " + message if message != "Saved." else ""))
        path = os.path.join(FILES_FOLDER, name)
        if os.path.exists(path):
            with open(path, "rb") as f:
                st.download_button("Download letter", f.read(), file_name=name,
                                   mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                   key="dl_letter_" + name)
    else:
        st.error("The letter could not be saved: " + message)
