# learning_tool.py: the learning loop for letters.
# Lessons are about HOW to write (openings, order, tone, length), never facts about the user.
# Facts live only in evidence.md. Every lesson waits for the user's approval before it is saved.
import os
import re
import uuid
import difflib
from datetime import datetime
import streamlit as st
import pypdf
from docx import Document
from word_tool import FILES_FOLDER, _source_file

LESSONS_FILE = os.path.join(FILES_FOLDER, "letter_lessons.md")
GOOD_PREFIX = "good_letter_"
SOURCES = ("your_correction", "your_edit", "your_letters", "web_research")
EVIDENCE_FILE = os.path.join(FILES_FOLDER, "evidence.md")
REVIEW_HEADING = "## Added from letter reviews (approved by the user)"
MAX_REVIEW_FILES = 6
MAX_LESSON = 300
MAX_LESSONS = 40
FACT_RE = re.compile(r"\d|@|\+\d|\b(?:January|February|March|April|May|June|July|August|September|October|"
                     r"November|December)\b")
LESSONS_HEADER = (
    "# Letter lessons\n"
    "How to write letters well. Style only: openings, order, tone, length, what to leave out.\n"
    "Facts about the user live only in evidence.md. If a lesson ever conflicts with evidence.md or the letter\n"
    "rules, evidence.md and the rules win. Each lesson was approved by the user.\n\n"
)


def _keep_pending():
    # Waiting proposals are kept in a file, so a restart does not lose them
    from pending_store import save_pending
    save_pending()


CV_LESSONS_FILE = os.path.join(FILES_FOLDER, "cv_lessons.md")
CV_LESSONS_HEADER = (
    "# CV lessons\n"
    "How to build CVs well: what to include, order, wording of bullets, length. Style only.\n"
    "Facts about the user live only in evidence.md. If a lesson ever conflicts with evidence.md or the CV\n"
    "rules, evidence.md and the rules win. Each lesson was approved by the user.\n\n"
)
APPLIES = ("letters", "cvs")


def _lessons_file(applies_to="letters"):
    return CV_LESSONS_FILE if applies_to == "cvs" else LESSONS_FILE


def read_lessons(applies_to="letters"):
    path = _lessons_file(applies_to)
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as f:
        return [line[2:].strip() for line in f if line.startswith("- ")]


def _norm(text):
    return re.sub(r"[^a-z0-9 ]+", "", str(text).lower()).strip()


def _similar(a, b):
    return difflib.SequenceMatcher(None, _norm(a), _norm(b)).ratio()


# ---------- tool: propose a lesson ----------

def propose_letter_lesson(lesson, why, source, source_url="", applies_to="letters"):
    # Despite the name, this proposes a lesson for letters OR for CVs (applies_to)
    lesson = " ".join(str(lesson or "").split())
    why = " ".join(str(why or "").split())
    applies_to = applies_to or "letters"
    problems = []
    if applies_to not in APPLIES:
        problems.append("applies_to must be letters or cvs")
        applies_to = "letters"
    if source not in SOURCES:
        problems.append("source must be your_correction, your_edit, your_letters or web_research")
    if not lesson:
        problems.append("the lesson is empty")
    if len(lesson) > MAX_LESSON:
        problems.append(f"keep the lesson under {MAX_LESSON} characters: one clear instruction")
    if source == "web_research" and not str(source_url).startswith("http"):
        problems.append("a web_research lesson needs the source_url of the page it came from")
    if FACT_RE.search(lesson):
        problems.append("the lesson contains a number, date, email or phone number. Lessons are about how to "
                        "write, not facts about the user. Facts go in evidence.md. Reword it as a general rule "
                        "(for example 'use at most two grades', not a specific grade)")
    for old in read_lessons(applies_to):
        if _similar(old.split(" (source:")[0], lesson) > 0.8:
            problems.append(f"an approved lesson already says this: '{old}'. Do not propose it again")
            break
    pending = st.session_state.get("pending_lessons", [])
    if any(_similar(p["lesson"], lesson) > 0.8 and p.get("applies_to", "letters") == applies_to for p in pending):
        problems.append("this lesson is already waiting for the user's approval")
    if len(read_lessons(applies_to)) >= MAX_LESSONS:
        problems.append(f"there are already {MAX_LESSONS} lessons. Tell the user the list is full and suggest "
                        "which old lessons could be merged or removed")
    if problems:
        return "Not proposed: " + "; ".join(problems)
    pending.append({"id": uuid.uuid4().hex, "lesson": lesson, "why": why, "source": source,
                    "url": str(source_url or ""), "applies_to": applies_to})
    st.session_state.pending_lessons = pending
    _keep_pending()
    kind = "CVs" if applies_to == "cvs" else "letters"
    return (f"The lesson for {kind} is proposed to the user. It is NOT saved until they approve it. Say it is "
            f"proposed. Propose only lessons likely to help future {kind}, not one-off changes.")


def save_lesson(p):
    applies_to = p.get("applies_to", "letters")
    path = _lessons_file(applies_to)
    new = not os.path.exists(path)
    label = {"your_correction": "your correction", "your_edit": "your edit", "your_letters": "your own letters",
             "web_research": "web"}[p["source"]]
    source = label + (" " + p["url"] if p["url"] else "") + ", " + datetime.now().strftime("%d %b %Y")
    with open(path, "a", encoding="utf-8") as f:
        if new:
            f.write(CV_LESSONS_HEADER if applies_to == "cvs" else LESSONS_HEADER)
        f.write(f"- {p['lesson']} (source: {source})\n")


def show_pending_lessons():
    for p in list(st.session_state.get("pending_lessons", [])):
        cv = p.get("applies_to", "letters") == "cvs"
        name, kind = ("cv_lessons.md", "CV") if cv else ("letter_lessons.md", "letter")
        with st.container(border=True):
            st.write(f"**{kind.capitalize() if cv is False else kind} lesson proposed.** If you approve, it is added "
                     f"to {name} and used for every future {kind}.")
            st.info(p["lesson"])
            if p["why"]:
                st.caption("Why: " + p["why"])
            if p["url"]:
                st.caption("From: " + p["url"])
            st.caption(f"Approve only if it should apply to every future {kind}, not just this one.")
            c1, c2 = st.columns(2)
            if c1.button("Approve lesson", key="lsok" + p["id"]):
                save_lesson(p)
                st.session_state.pending_lessons.remove(p)
                st.session_state.flash = f"Lesson saved to {name}."
                st.rerun()
            if c2.button("Decline", key="lsno" + p["id"]):
                st.session_state.pending_lessons.remove(p)
                st.rerun()


# ---------- good examples ----------

def save_good_example(output_name, letter_text):
    base = os.path.splitext(os.path.basename(output_name))[0]
    name = GOOD_PREFIX + base + ".txt"
    path, n = os.path.join(FILES_FOLDER, name), 2
    while os.path.exists(path):
        name = f"{GOOD_PREFIX}{base}_{n}.txt"
        path, n = os.path.join(FILES_FOLDER, name), n + 1
    with open(path, "w", encoding="utf-8") as f:
        f.write("Good example letter, approved by the user. Use it for tone and structure only. Its facts "
                "may be out of date: take facts only from evidence.md.\n\n" + letter_text)
    return name


def good_examples():
    names = [n for n in os.listdir(FILES_FOLDER) if n.startswith(GOOD_PREFIX) and n.endswith(".txt")]
    names.sort(key=lambda n: os.path.getmtime(os.path.join(FILES_FOLDER, n)), reverse=True)
    return names


# ---------- tool: compare the user's edited letter with the agent's version ----------

def _letter_text(name):
    path = _source_file(name, (".docx", ".txt", ".md", ".pdf"))
    if not path:
        return None
    if path.lower().endswith(".docx"):
        return "\n".join(p.text for p in Document(path).paragraphs)
    if path.lower().endswith(".pdf"):
        return "\n".join(page.extract_text() or "" for page in pypdf.PdfReader(path).pages)
    with open(path, encoding="utf-8", errors="ignore") as f:
        return f.read()


def _sentences(text):
    # Each line on its own (heading lines stay separate), then each sentence within a line
    out = []
    for line in text.splitlines():
        out += [s.strip() for s in re.split(r"(?<=[.!?])\s+", line.strip()) if s.strip()]
    return out


def compare_letter_edit(original_file, edited_file):
    a, b = _letter_text(original_file), _letter_text(edited_file)
    if a is None or b is None:
        missing = original_file if a is None else edited_file
        return (f"Could not read {missing}. Both files must be in my-files (.docx, .pdf, .txt or .md). Ask the "
                "user to attach the edited letter with the + button.")
    sa, sb = _sentences(a), _sentences(b)
    lines = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, sa, sb, autojunk=False).get_opcodes():
        if op == "equal":
            continue
        if op in ("replace", "delete"):
            lines += ["REMOVED: " + s for s in sa[i1:i2]]
        if op in ("replace", "insert"):
            lines += ["ADDED: " + s for s in sb[j1:j2]]
    if not lines:
        return "The two letters have the same sentences. There is nothing to learn from this edit."
    report = "\n".join(lines)[:12000]
    return ("Sentences the user changed (REMOVED = your version, ADDED = the user's version):\n" + report +
            "\n\nNow: 1) Tell the user in plain words what they changed and what it suggests about how they "
            "like letters written. 2) For changes that would apply to future letters (style, order, tone, "
            "length, what to leave out), call propose_letter_lesson with source your_edit, one lesson per call, "
            "at most three. 3) If a change corrects a FACT (a name, date, title or number), do not make it a "
            "lesson: tell the user, and offer to update evidence.md with write_file.")


# ---------- tool: review letters (the user's own or the agent's) ----------
# Code does the mechanical checks; the agent does the judging, using the review rules in letter_brief.py.

COMPANY_RE = re.compile(r"\b(?:[A-Z][\w'\u2019&-]* +){1,3}(?:Technology|Technologies|Limited|Ltd|LLC|Group|Bank|"
                        r"Holdings|Solutions|Consulting|Partners)\b")


def _body(text):
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    start = next((i for i, l in enumerate(lines) if l.lower().startswith("dear")), -1)
    body = lines[start + 1:] if start >= 0 else lines
    end = next((i for i, l in enumerate(body) if re.match(r"(yours|sincerely|kind regards|best regards|regards)",
                                                           l, re.I)), len(body))
    return " ".join(body[:end])


def review_letters(filenames):
    from letter_tool import CLICHES, INSTITUTION_RE, DEGREE_RE, _norm as lnorm
    names = list(dict.fromkeys(filenames or []))[:MAX_REVIEW_FILES]
    if not names:
        return "Give one or more letter file names in my-files (.docx, .pdf, .txt or .md)."
    evidence = _letter_text("evidence.md") or ""
    ev = lnorm(evidence)
    out = []
    for name in names:
        text = _letter_text(name)
        if text is None:
            out.append(f"### {name}\nCould not read this file. It must be in my-files (.docx, .pdf, .txt, .md).")
            continue
        body = _body(text)
        sentences = [s for s in re.split(r"(?<=[.!?])\s+", body) if s.strip()]
        low = body.lower()
        cliches = [c for c in CLICHES if c in low]
        not_in_evidence = []
        for rx in (INSTITUTION_RE, COMPANY_RE, DEGREE_RE):
            for m in rx.finditer(text):
                found = m.group(0).strip()
                if len(found.split()) >= 2 and lnorm(found) not in ev and found not in not_in_evidence:
                    not_in_evidence.append(found)
        numbers = sorted({n for n in re.findall(r"\b\d[\d,.]*%?", body)} -
                         set(re.findall(r"\b\d[\d,.]*%?", evidence)))
        repeats = sorted({w for w in re.findall(r"\b[a-z]{6,}\b", low) if low.count(" " + w + " ") >= 3})
        out.append("\n".join([
            f"### {name}",
            f"Body words: {len(body.split())} (about 250 to 350 fits one page)",
            "Opening (first two sentences): " + " ".join(sentences[:2]),
            "Stock phrases found: " + (", ".join(cliches) or "none"),
            "Names, companies or degree titles NOT in evidence.md (check spelling or whether they are new facts): "
            + (", ".join(not_in_evidence) or "none"),
            "Numbers NOT in evidence.md: " + (", ".join(numbers) or "none"),
            "Words used three or more times: " + (", ".join(repeats) or "none"),
            "Full body:\n" + body[:4000],
        ]))
    return ("MECHANICAL CHECKS (from code; these are leads, not verdicts):\n\n" + "\n\n".join(out) +
            "\n\nNow review the letters by the REVIEWING LETTERS rules: judge each one, rank them with reasons, "
            "list the factual slips and inconsistencies against evidence.md and between letters, then propose "
            "what to learn (evidence additions, lessons, good examples), each through its approval tool.")


# ---------- tool: add a confirmed fact or story to evidence.md (append only, user approves) ----------

def propose_evidence_addition(text, from_file):
    text = str(text or "").strip()
    if not text:
        return "Not proposed: the text is empty."
    if len(text) > 1200:
        return "Not proposed: keep one addition under 1200 characters (one story or fact per call)."
    if re.search(r"\b(passport|national id|id number|date of birth)\b", text, re.I):
        return "Not proposed: never put ID numbers, passport details or a date of birth in evidence.md."
    pending = st.session_state.get("pending_evidence", [])
    pending.append({"id": uuid.uuid4().hex, "text": text, "from": str(from_file or "")})
    st.session_state.pending_evidence = pending
    _keep_pending()
    return ("Proposed to the user. It is NOT added to evidence.md until they approve it. Only propose facts the "
            "user's own letters or documents state, and say which file each came from.")


def save_evidence_addition(p):
    with open(EVIDENCE_FILE, encoding="utf-8") as f:
        current = f.read()
    entry = f"- {p['text']} (from {p['from'] or 'the user'}, approved {datetime.now().strftime('%d %b %Y')})\n"
    if REVIEW_HEADING not in current:
        entry = "\n" + REVIEW_HEADING + "\n" + entry
    with open(EVIDENCE_FILE, "a", encoding="utf-8") as f:
        f.write(entry)


# ---------- tool: keep one of the user's letters as a good example (user approves) ----------

def propose_good_example(filename, why):
    text = _letter_text(filename)
    if text is None:
        return f"Not proposed: could not read {filename} in my-files."
    pending = st.session_state.get("pending_examples", [])
    if any(p["file"] == filename for p in pending):
        return "Already waiting for the user's approval."
    pending.append({"id": uuid.uuid4().hex, "file": filename, "why": str(why or ""), "text": text})
    st.session_state.pending_examples = pending
    _keep_pending()
    return "Proposed to the user. It is NOT kept as an example until they approve it."


def show_pending_learning():
    show_pending_lessons()
    for p in list(st.session_state.get("pending_evidence", [])):
        with st.container(border=True):
            st.write("**Add to evidence.md?** Future letters may use this as a fact.")
            st.info(p["text"])
            if p["from"]:
                st.caption("From: " + p["from"])
            st.caption("Approve only if it is true and you are happy for employers to read it.")
            c1, c2 = st.columns(2)
            if c1.button("Approve (add to evidence.md)", key="evok" + p["id"]):
                save_evidence_addition(p)
                st.session_state.pending_evidence.remove(p)
                st.session_state.flash = "Added to evidence.md."
                st.rerun()
            if c2.button("Decline", key="evno" + p["id"]):
                st.session_state.pending_evidence.remove(p)
                st.rerun()
    for p in list(st.session_state.get("pending_examples", [])):
        with st.container(border=True):
            st.write(f"**Keep {p['file']} as a good example?** Future letters follow its tone and structure, "
                     "never its facts.")
            if p["why"]:
                st.caption("Why: " + p["why"])
            c1, c2 = st.columns(2)
            if c1.button("Approve (keep as example)", key="exok" + p["id"]):
                name = save_good_example(p["file"], p["text"])
                st.session_state.pending_examples.remove(p)
                st.session_state.flash = f"Kept as a good example: {name}"
                st.rerun()
            if c2.button("Decline", key="exno" + p["id"]):
                st.session_state.pending_examples.remove(p)
                st.rerun()
