# pdf_tool.py: turns Word files into PDFs (using Microsoft Word, so the layout is exact and the text stays
# selectable), and joins Word files, PDFs and images into ONE PDF in the order the user approves.
# Nothing is saved until the user clicks Approve.
import os
import re
import uuid
import tempfile
import threading
import streamlit as st
import pymupdf
from word_tool import FILES_FOLDER, _free_name

PDF_NAME_RE = re.compile(r"[\w\-. ]+\.pdf")
PART_TYPES = (".docx", ".pdf", ".png", ".jpg", ".jpeg")
MAX_PARTS = 8
MAX_PAGES = 20
ID_WORDS = re.compile(r"(passport|national[\s_-]*id|\bid\b|identity|emirates[\s_-]*id)", re.I)
_word_lock = threading.Lock()  # Word can only do one conversion at a time


def docx_to_pdf(docx_path, pdf_path):
    import pythoncom
    import win32com.client
    with _word_lock:
        pythoncom.CoInitialize()
        word = None
        try:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            doc = word.Documents.Open(os.path.abspath(docx_path), ReadOnly=True, AddToRecentFiles=False)
            try:
                doc.ExportAsFixedFormat(os.path.abspath(pdf_path), 17)  # 17 = PDF
            finally:
                doc.Close(False)
        finally:
            if word is not None:
                word.Quit()
            pythoncom.CoUninitialize()


def page_count(path):
    with pymupdf.open(path) as d:
        return d.page_count


def _part_path(name):
    base = os.path.basename(name or "")
    if not base or base != name or not base.lower().endswith(PART_TYPES):
        return None
    path = os.path.join(FILES_FOLDER, base)
    return path if os.path.isfile(path) else None


def build_bundle(parts):
    # Returns (pdf bytes, list of (part, pages)). Raises on failure; nothing is written to my-files.
    out = pymupdf.open()
    counts = []
    with tempfile.TemporaryDirectory() as tmp:
        for name in parts:
            path = _part_path(name)
            if not path:
                raise ValueError(f"{name} is not in my-files")
            low = path.lower()
            if low.endswith(".docx"):
                pdf_path = os.path.join(tmp, uuid.uuid4().hex + ".pdf")
                docx_to_pdf(path, pdf_path)
                with pymupdf.open(pdf_path) as src:
                    out.insert_pdf(src)
                    counts.append((name, src.page_count))
            elif low.endswith(".pdf"):
                with pymupdf.open(path) as src:
                    out.insert_pdf(src)
                    counts.append((name, src.page_count))
            else:
                # An image (for example a scanned ID): one A4 page, image fitted inside the margins
                page = out.new_page(width=595, height=842)
                margin = 36
                page.insert_image(pymupdf.Rect(margin, margin, 595 - margin, 842 - margin), filename=path,
                                  keep_proportion=True)
                counts.append((name, 1))
        if out.page_count > MAX_PAGES:
            raise ValueError(f"the PDF would have {out.page_count} pages (limit {MAX_PAGES})")
        data = out.tobytes(garbage=3, deflate=True)
    out.close()
    return data, counts


# ---------- agent tool and approval box ----------

def propose_pdf(parts, output_name, note=""):
    parts = [str(p) for p in (parts or [])]
    problems = []
    if not PDF_NAME_RE.fullmatch(output_name or ""):
        problems.append("output_name must be a plain file name ending in .pdf")
    if not parts:
        problems.append("give at least one file")
    if len(parts) > MAX_PARTS:
        problems.append(f"at most {MAX_PARTS} files")
    for name in parts:
        if not _part_path(name):
            problems.append(f"{name} was not found in my-files (allowed: .docx, .pdf, .png, .jpg). Ask the user to "
                            "attach it with the + button")
    if problems:
        return "Not proposed. Fix these: " + "; ".join(dict.fromkeys(problems))
    pending = [p for p in st.session_state.get("pending_pdfs", []) if p["output_name"] != output_name]
    pending.append({"id": uuid.uuid4().hex, "parts": parts, "output_name": output_name, "note": str(note or "")})
    st.session_state.pending_pdfs = pending
    has_id = any(ID_WORDS.search(os.path.splitext(n)[0]) for n in parts)
    text = ("The PDF is proposed to the user with the files in this order. Nothing is built or saved until they "
            "approve it. Say it is proposed.")
    if has_id:
        text += (" It includes an identity document: remind the user to send it only to an employer whose advert "
                 "they have checked on the employer's official site, and never read out or repeat ID numbers.")
    return text


def show_pending_pdfs():
    for p in list(st.session_state.get("pending_pdfs", [])):
        with st.container(border=True):
            st.write(f"**PDF proposed:** {p['output_name']}. These files are joined into one PDF, in this order:")
            for i, name in enumerate(p["parts"], 1):
                st.write(f"{i}. {name}")
            if p["note"]:
                st.caption(p["note"])
            if any(ID_WORDS.search(os.path.splitext(n)[0]) for n in p["parts"]):
                st.warning("This PDF includes an identity document. Send it only to an employer whose advert you "
                           "have checked on the employer's official site.")
            st.caption("Word files are converted with Microsoft Word (a few seconds each). Nothing is replaced: "
                       "if the name is taken, a numbered name is used.")
            c1, c2 = st.columns(2)
            if c1.button("Approve (build and save PDF)", key="pdfok" + p["id"]):
                # Off the waiting list BEFORE the slow build, so a second click cannot build it twice
                st.session_state.pending_pdfs.remove(p)
                try:
                    data, counts = build_bundle(p["parts"])
                    name = _free_name(p["output_name"])
                    with open(os.path.join(FILES_FOLDER, name), "wb") as f:
                        f.write(data)
                    st.session_state.last_pdf_result = (True, name, counts)
                except Exception as e:
                    st.session_state.last_pdf_result = (False, p["output_name"], str(e)[:600])
                st.rerun()
            if c2.button("Decline", key="pdfno" + p["id"]):
                st.session_state.pending_pdfs.remove(p)
                st.rerun()


def show_last_pdf_result():
    result = st.session_state.get("last_pdf_result")
    if not result:
        return
    ok, name, detail = result
    if not ok:
        st.error(f"The PDF {name} could not be built, and nothing was saved: {detail}")
        return
    pages = ", ".join(f"{n} ({c} page{'s' if c != 1 else ''})" for n, c in detail)
    st.success(f"PDF saved to my-files as {name}: {pages}. Open it and check every page before sending.")
    path = os.path.join(FILES_FOLDER, name)
    if os.path.exists(path):
        with open(path, "rb") as f:
            st.download_button("Download PDF", f.read(), file_name=name, mime="application/pdf",
                               key="dl_pdf_" + name)
