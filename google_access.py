import os
import json
import base64
import email.utils
from email.message import EmailMessage
from datetime import datetime, timedelta, timezone
from google.auth.exceptions import RefreshError
from google.auth.transport.requests import Request
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build

SCOPES = [
    "https://www.googleapis.com/auth/gmail.readonly",
    "https://www.googleapis.com/auth/gmail.compose",
    "https://www.googleapis.com/auth/gmail.send",
    "https://www.googleapis.com/auth/calendar.events",
]
CREDENTIALS_FILE = "credentials.json"
TOKEN_FILE = "token.json"
# The Google sign-in and app secret are stored encrypted with Windows' built-in protection (DPAPI): only
# this Windows user on this PC can read them, so a copied file is useless anywhere else. Old plain-text
# files are encrypted and removed the first time they are read. (Phase 37)
CREDENTIALS_ENC = "credentials.dpapi"
TOKEN_ENC = "token.dpapi"
_DPAPI_LABEL = "my-agent google"


def _encrypt_to(path, text):
    import win32crypt
    blob = win32crypt.CryptProtectData(text.encode("utf-8"), _DPAPI_LABEL, None, None, None, 0)
    tmp = path + ".tmp"
    with open(tmp, "wb") as f:
        f.write(blob)
    os.replace(tmp, path)


def _decrypt_from(path):
    import win32crypt
    with open(path, "rb") as f:
        return win32crypt.CryptUnprotectData(f.read(), None, None, None, 0)[1].decode("utf-8")


def _read_secret(plain_path, enc_path):
    # Returns the secret's JSON, moving an old plain-text file into the encrypted file if needed
    if os.path.exists(enc_path):
        return json.loads(_decrypt_from(enc_path))
    if os.path.exists(plain_path):
        with open(plain_path, encoding="utf-8") as f:
            text = f.read()
        _encrypt_to(enc_path, text)
        if _decrypt_from(enc_path) == text:  # only remove the plain file once the encrypted copy reads back
            os.remove(plain_path)
        return json.loads(text)
    return None


def get_credentials():
    creds = None
    if os.path.exists(CREDENTIALS_FILE):
        _read_secret(CREDENTIALS_FILE, CREDENTIALS_ENC)  # encrypt the app secret and remove the plain file
    info = _read_secret(TOKEN_FILE, TOKEN_ENC)
    if info:
        creds = Credentials.from_authorized_user_info(info, SCOPES)
    # If the saved sign-in lacks a permission we now need, sign in again
    if creds and not creds.has_scopes(SCOPES):
        creds = None
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            try:
                creds.refresh(Request())
            except RefreshError:
                # The saved sign-in has expired or was revoked (in Google's Testing mode this
                # happens every 7 days). Keep the encrypted copy aside, then sign in again below.
                os.replace(TOKEN_ENC, "token_expired.dpapi")
                creds = None
        if not creds or not creds.valid:
            # Opens a browser window to sign in
            client_config = _read_secret(CREDENTIALS_FILE, CREDENTIALS_ENC)
            if not client_config:
                raise RuntimeError("Google is not set up: credentials.dpapi (or credentials.json) is missing.")
            flow = InstalledAppFlow.from_client_config(client_config, SCOPES)
            creds = flow.run_local_server(port=0)
        _encrypt_to(TOKEN_ENC, creds.to_json())
    return creds


def get_unread_emails(max_results=10):
    creds = get_credentials()
    gmail = build("gmail", "v1", credentials=creds)
    result = gmail.users().messages().list(
        userId="me", q="is:unread", maxResults=max_results
    ).execute()
    messages = result.get("messages", [])
    if not messages:
        return "No unread emails."
    lines = []
    for m in messages:
        msg = gmail.users().messages().get(
            userId="me", id=m["id"], format="metadata",
            metadataHeaders=["From", "Subject", "Date"],
        ).execute()
        headers = {h["name"]: h["value"] for h in msg["payload"]["headers"]}
        lines.append(
            f"ThreadId: {m['threadId']} | From: {headers.get('From', '?')} "
            f"| Subject: {headers.get('Subject', '?')} "
            f"| Date: {headers.get('Date', '?')} | Snippet: {msg.get('snippet', '')}"
        )
    return "\n".join(lines)


def get_upcoming_events(days=7, max_results=20):
    creds = get_credentials()
    calendar = build("calendar", "v3", credentials=creds)
    now = datetime.now(timezone.utc)
    result = calendar.events().list(
        calendarId="primary",
        timeMin=now.isoformat(),
        timeMax=(now + timedelta(days=days)).isoformat(),
        singleEvents=True,
        orderBy="startTime",
        maxResults=max_results,
    ).execute()
    events = result.get("items", [])
    if not events:
        return f"No events in the next {days} days."
    lines = []
    for e in events:
        start = e["start"].get("dateTime", e["start"].get("date"))
        lines.append(f"{start} | {e.get('summary', '(no title)')}")
    return "\n".join(lines)


def create_draft(to, subject, body, thread_id=None):
    # Saves a draft in Gmail. It does NOT send anything.
    creds = get_credentials()
    gmail = build("gmail", "v1", credentials=creds)
    msg = EmailMessage()
    msg["To"] = to
    msg["Subject"] = subject
    msg.set_content(body)
    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("utf-8")
    message = {"raw": raw}
    if thread_id:
        message["threadId"] = thread_id  # keeps the draft inside an existing conversation
    draft = gmail.users().drafts().create(userId="me", body={"message": message}).execute()
    return draft["id"]


def send_email(to, subject, body, thread_id=None):
    # Sends a real email. Only called after the user approves in the app.
    creds = get_credentials()
    gmail = build("gmail", "v1", credentials=creds)
    msg = EmailMessage()
    msg["To"] = to
    msg["Subject"] = subject
    msg.set_content(body)
    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("utf-8")
    message = {"raw": raw}
    if thread_id:
        message["threadId"] = thread_id
    sent = gmail.users().messages().send(userId="me", body=message).execute()
    return sent.get("id", "")


def get_known_recipients(limit=100):
    # Addresses you have already emailed, taken from your Sent folder
    creds = get_credentials()
    gmail = build("gmail", "v1", credentials=creds)
    result = gmail.users().messages().list(userId="me", q="in:sent", maxResults=limit).execute()
    seen = set()
    for m in result.get("messages", []):
        msg = gmail.users().messages().get(
            userId="me", id=m["id"], format="metadata", metadataHeaders=["To", "Cc"]
        ).execute()
        for h in msg.get("payload", {}).get("headers", []):
            for _, addr in email.utils.getaddresses([h["value"]]):
                if addr:
                    seen.add(addr.lower())
    return seen


def create_event(title, start, duration_minutes=30, description="", timezone_name="Asia/Dubai"):
    # Adds an event to your primary calendar. Does not invite anyone.
    creds = get_credentials()
    calendar = build("calendar", "v3", credentials=creds)
    start_dt = datetime.fromisoformat(start)
    end_dt = start_dt + timedelta(minutes=int(duration_minutes or 30))
    body = {
        "summary": title,
        "description": description or "",
        "start": {"dateTime": start_dt.isoformat(), "timeZone": timezone_name},
        "end": {"dateTime": end_dt.isoformat(), "timeZone": timezone_name},
    }
    event = calendar.events().insert(calendarId="primary", body=body).execute()
    return event.get("htmlLink", "")