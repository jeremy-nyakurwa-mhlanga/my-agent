# privacy_guard.py: stops private details leaving through a web address (Phase 37).
# A web page or email with hidden instructions could try to make the agent open an address that carries the
# user's details to someone else's server. Opening the page would be enough to leak them. So before the agent
# opens a page:
#   - an address containing any of the user's personal details always needs the user's approval;
#   - an address carrying extra data (after "?" or "#", or a very long coded part) needs approval unless the
#     user has trusted that site for this session.
# Web searches run on Anthropic's servers, so they cannot be stopped in advance; they are checked afterwards
# and the user is warned if one contained personal details.
import os
import re
import uuid
from urllib.parse import urlparse, unquote_plus
import streamlit as st

FILES_FOLDER = os.path.abspath("my-files")
SOURCES = [os.path.join(FILES_FOLDER, "evidence.md"), os.path.abspath("memory.md")]
EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+")
PHONE_RE = re.compile(r"\+?\d[\d\s()-]{7,}\d")
LONG_NUMBER_RE = re.compile(r"\b\d{6,}\b")
_cache = {"key": None, "terms": None}


def personal_terms():
    # Emails, phone numbers, name parts and long ID-style numbers, read from evidence.md and memory.md.
    key = tuple(os.path.getmtime(p) if os.path.exists(p) else 0 for p in SOURCES)
    if _cache["key"] == key:
        return _cache["terms"]
    text = ""
    for p in SOURCES:
        if os.path.exists(p):
            with open(p, encoding="utf-8", errors="ignore") as f:
                text += f.read() + "\n"
    terms = {"emails": set(), "phones": set(), "names": set(), "numbers": set()}
    for e in EMAIL_RE.findall(text):
        terms["emails"].add(e.lower())
        terms["emails"].add(e.split("@")[0].lower())  # the part before @ identifies the user too
    for p in PHONE_RE.findall(text):
        digits = re.sub(r"\D", "", p)
        if len(digits) >= 9:
            terms["phones"].add(digits[-9:])  # last 9 digits match with or without the country code
    m = re.search(r"^Name:\s*(.+)$", text, re.M)
    if m:
        for part in re.split(r"[\s-]+", m.group(1)):
            if len(part) >= 4:
                terms["names"].add(part.lower())
    for n in LONG_NUMBER_RE.findall(text):
        if not (1900 <= int(n[:4]) <= 2100 and len(n) in (6, 8)):  # skip dates like 202611
            terms["numbers"].add(n)
    _cache.update(key=key, terms=terms)
    return terms


def find_personal(text):
    # Returns a list of plain descriptions of the personal details found in the text (never the details)
    t = unquote_plus(str(text or "")).lower()
    digits = re.sub(r"\D", "", t)
    terms = personal_terms()
    found = []
    if any(e in t for e in terms["emails"]):
        found.append("your email address")
    if any(p in digits for p in terms["phones"]):
        found.append("your phone number")
    if any(re.search(r"(?<![a-z])" + re.escape(n) + r"(?![a-z])", t) for n in terms["names"]):
        found.append("your name")
    if any(n in t for n in terms["numbers"]):
        found.append("a number from your documents")
    return found


def check_url(url):
    # Returns (reasons_needing_approval, has_personal_details)
    parsed = urlparse(url)
    personal = find_personal(url)
    reasons = ["it contains " + p for p in personal]
    domain = (parsed.hostname or "").lower()
    trusted = domain in st.session_state.get("trusted_sites", set())
    if not trusted:
        if parsed.query:
            reasons.append("it carries extra data after the '?'")
        if parsed.fragment and "=" in parsed.fragment:
            reasons.append("it carries extra data after the '#'")
        if any(len(seg) > 60 for seg in parsed.path.split("/")):
            reasons.append("it contains a long coded part")
    return reasons, bool(personal)


def gate(url, open_page):
    # Called instead of opening a page directly. Opens it if safe or already approved; otherwise asks.
    if url in st.session_state.get("approved_urls", set()):
        return open_page(url)
    reasons, personal = check_url(url)
    if not reasons:
        return open_page(url)
    pending = [p for p in st.session_state.get("pending_urls", []) if p["url"] != url]
    pending.append({"id": uuid.uuid4().hex, "url": url, "reasons": reasons, "personal": personal})
    st.session_state.pending_urls = pending
    return ("Not opened yet. This address needs the user's approval because " + "; ".join(reasons) + ". It is "
            "shown to the user now. End your reply with one short line saying you are waiting for approval. "
            "If the user approves, you will be told and can call read_webpage again with the same address. Never "
            "put the user's personal details into a web address yourself.")


def show_pending_urls():
    for p in list(st.session_state.get("pending_urls", [])):
        with st.container(border=True):
            st.write("**Open this web page?** The agent wants to open:")
            st.code(p["url"], language=None)
            st.warning("It needs your approval because " + "; ".join(p["reasons"]) + ". Opening a page sends the "
                       "whole address to that website. Approve only if you expected this page.")
            domain = (urlparse(p["url"]).hostname or "").lower()
            c1, c2, c3 = st.columns(3)
            if c1.button("Open this page", key="urlok" + p["id"]):
                _approve(p, trust_site=False)
            if not p["personal"] and c2.button(f"Open, and trust {domain} for now", key="urltrust" + p["id"]):
                _approve(p, trust_site=True)
            if c3.button("Decline", key="urlno" + p["id"]):
                st.session_state.pending_urls.remove(p)
                st.session_state.queued_message = "I declined opening that web page. Do not open it."
                st.rerun()


def _approve(p, trust_site):
    st.session_state.setdefault("approved_urls", set()).add(p["url"])
    if trust_site:
        st.session_state.setdefault("trusted_sites", set()).add((urlparse(p["url"]).hostname or "").lower())
    st.session_state.pending_urls.remove(p)
    st.session_state.queued_message = f"I approved opening {p['url']}. Open it now."
    st.rerun()


def check_searches(content_blocks):
    # After a reply: warn the user if any web search query contained personal details
    for b in content_blocks or []:
        if getattr(b, "type", "") == "server_tool_use" and getattr(b, "name", "") == "web_search":
            query = (getattr(b, "input", None) or {}).get("query", "")
            found = find_personal(query)
            if found:
                st.session_state.setdefault("privacy_warnings", []).append(
                    f"A web search included {', '.join(found)}: \"{query[:120]}\". Searches go to a search "
                    "provider. If you did not ask for this, start a New chat.")
