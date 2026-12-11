# pending_store.py: keeps proposals that are waiting for the user's approval in a file, so they survive an app
# restart, a browser refresh, a new browser tab and New chat.
# Kept: proposals that only create a file on this PC (letters, CVs, decks, minutes and invoices, PDFs, reports,
# dashboards, text files) and the research and learning proposals. NOT kept: emails, Gmail drafts, calendar
# events, web forms, web-address approvals and question buttons. Those act on other people or outside services,
# so a stale one must never reappear later; they are approved in the session where they were made.
# The file is encrypted with Windows' DPAPI (readable only by this Windows user on this PC), because the
# proposals hold personal content. (Phase 43)
import os
import json
import base64
import hashlib
from decimal import Decimal
import streamlit as st

PENDING_FILE = "pending_proposals.dpapi"
OLD_PLAIN_FILE = "pending_proposals.json"
_LABEL = "my-agent pending proposals"
KEYS = ("pending_research", "pending_lessons", "pending_evidence", "pending_examples",
        "pending", "pending_letters", "pending_cvs", "pending_docs", "pending_decks", "pending_pdfs",
        "pending_reports", "pending_scripts")
MAX_DONE = 2000  # ids of approved or declined proposals remembered, so another tab cannot bring one back


# ---------- encoding: proposals hold bytes (slide pictures, PowerPoint files) and exact money amounts ----------

def _default(o):
    if isinstance(o, (bytes, bytearray)):
        return {"__b64__": base64.b64encode(bytes(o)).decode("ascii")}
    if isinstance(o, Decimal):
        return {"__dec__": str(o)}
    if isinstance(o, (set, tuple)):
        return list(o)
    raise TypeError(f"cannot keep a {type(o).__name__} in a waiting proposal")


def _hook(d):
    if "__b64__" in d and len(d) == 1:
        return base64.b64decode(d["__b64__"])
    if "__dec__" in d and len(d) == 1:
        return Decimal(d["__dec__"])
    return d


# ---------- the encrypted file ----------

def _read():
    import win32crypt
    if os.path.exists(PENDING_FILE):
        try:
            with open(PENDING_FILE, "rb") as f:
                text = win32crypt.CryptUnprotectData(f.read(), None, None, None, 0)[1].decode("utf-8")
            data = json.loads(text, object_hook=_hook)
            return data if isinstance(data, dict) else {}
        except Exception:
            return {}
    if os.path.exists(OLD_PLAIN_FILE):  # the earlier plain-text file: read once, then it is replaced
        try:
            with open(OLD_PLAIN_FILE, encoding="utf-8") as f:
                old = json.load(f)
            return {"lists": {k: v for k, v in old.items() if isinstance(v, list)}, "done": []}
        except (OSError, ValueError):
            return {}
    return {}


def _write(data):
    import win32crypt
    text = json.dumps(data, default=_default)
    digest = hashlib.sha256(text.encode("utf-8")).hexdigest()
    if st.session_state.get("_pending_digest") == digest and os.path.exists(PENDING_FILE):
        return  # nothing changed since this session last wrote it
    blob = win32crypt.CryptProtectData(text.encode("utf-8"), _LABEL, None, None, None, 0)
    tmp = PENDING_FILE + ".tmp"
    with open(tmp, "wb") as f:
        f.write(blob)
    os.replace(tmp, PENDING_FILE)  # written whole or not at all
    st.session_state["_pending_digest"] = digest
    if os.path.exists(OLD_PLAIN_FILE):
        os.remove(OLD_PLAIN_FILE)  # the encrypted file now holds everything


def _id(item):
    return item.get("id") if isinstance(item, dict) else None


# ---------- used by the app ----------

def load_pending():
    # Once per browser session: bring back whatever is waiting (from a restart, another tab or before a refresh)
    if st.session_state.get("_pending_loaded"):
        return
    data = _read()
    done = set(data.get("done", []))
    lists = data.get("lists", {})
    for key in KEYS:
        mine = st.session_state.get(key) or []
        kept = [i for i in lists.get(key, []) if _id(i) not in done]
        ids = {_id(i) for i in mine}
        st.session_state[key] = list(mine) + [i for i in kept if _id(i) is None or _id(i) not in ids]
    st.session_state["_pending_ids"] = {_id(i) for k in KEYS for i in st.session_state[k] if _id(i)}
    st.session_state["_pending_loaded"] = True


def save_pending():
    # Merges this session's waiting proposals with the file: anything this session approved or declined since the
    # last save is recorded as done (and leaves every tab); anything another tab added is picked up here.
    data = _read()
    done = list(data.get("done", []))
    done_set = set(done)
    now_ids = {_id(i) for k in KEYS for i in (st.session_state.get(k) or []) if _id(i)}
    for gone in st.session_state.get("_pending_ids", set()) - now_ids:
        if gone not in done_set:
            done.append(gone)
            done_set.add(gone)
    done = done[-MAX_DONE:]
    lists = data.get("lists", {})
    merged = {}
    for key in KEYS:
        mine = [i for i in (st.session_state.get(key) or []) if _id(i) not in done_set]
        ids = {_id(i) for i in mine}
        others = [i for i in lists.get(key, []) if _id(i) and _id(i) not in done_set and _id(i) not in ids]
        merged[key] = mine + others
        st.session_state[key] = merged[key]
    st.session_state["_pending_ids"] = {_id(i) for k in KEYS for i in merged[k] if _id(i)}
    _write({"lists": merged, "done": done})


def waiting_count():
    return sum(len(st.session_state.get(key, [])) for key in KEYS)
