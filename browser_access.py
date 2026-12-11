import os
import re
import sys
import json
import subprocess
from urllib.parse import urlparse
from playwright.sync_api import sync_playwright

# Browser Stage 3: sites the user has signed in to. The agent's own browser keeps those sign-ins in a
# separate profile folder (never the user's Chrome). The user signs in themselves in a visible window;
# the agent never types a password. Only sites on this list are opened with the signed-in profile.
# Signed-in browsing uses Microsoft Edge: on this PC, Windows Application Control blocks Playwright's own
# Chromium from opening a visible window (Phase 35). Edge is installed and allowed. Its profile is kept in
# its own folder, separate from the user's everyday Edge profile.
BROWSER_CHANNEL = "msedge"
PROFILE_DIR = os.path.abspath("browser_profile_edge")
SIGN_IN_LOG = os.path.abspath("sign_in_window.log")
SITES_FILE = os.path.abspath("signed_in_sites.json")
PROFILE_BUSY = ("The signed-in browser is in use, probably by an open sign-in window. Ask the user to "
                "close the sign-in window, then try again.")
# Fields the agent must never fill, even on the user's request: the user types these themselves
SECRET_WORDS = ["password", "passcode", "pin", "one-time", "otp", "verification code", "card number",
                "cvv", "cvc", "security code", "iban", "account number", "routing", "sort code"]

MAX_CHARS = 8000  # keep page text short to control cost
MIN_USEFUL_CHARS = 400  # below this, the page probably didn't load its real content
USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
)
# Buttons containing these words are final actions. They are stopped unless the user approves a submit run.
FINAL_WORDS = ["submit", "send", "place order", "pay", "book", "confirm", "delete", "purchase", "checkout", "register", "sign up", "finish"]


def domain_of(url):
    host = (urlparse(url).hostname or "").lower()
    return host[4:] if host.startswith("www.") else host


def load_sites():
    try:
        with open(SITES_FILE, encoding="utf-8") as f:
            sites = json.load(f)
        return sites if isinstance(sites, list) else []
    except (OSError, ValueError):
        return []


def _save_sites(sites):
    with open(SITES_FILE, "w", encoding="utf-8") as f:
        json.dump(sorted(set(sites)), f, indent=1)


def add_site(url):
    d = domain_of(url)
    if d:
        _save_sites(load_sites() + [d])
    return d


def remove_site(domain):
    _save_sites([s for s in load_sites() if s != domain])


def is_signed_in(url):
    host = domain_of(url)
    return any(host == d or host.endswith("." + d) for d in load_sites())


def open_sign_in_window(url):
    # A visible browser window, using the agent's own profile, where the USER signs in. It runs as a
    # separate program so the app keeps working; the site is added to the list when it opens.
    if not url.startswith("https://") or not domain_of(url):
        return False, "Use a full https:// address, for example https://www.indeed.com"
    script = os.path.join(os.path.dirname(os.path.abspath(__file__)), "sign_in_window.py")
    with open(SIGN_IN_LOG, "w", encoding="utf-8") as log:
        proc = subprocess.Popen([sys.executable, script, url, PROFILE_DIR, BROWSER_CHANNEL],
                                cwd=os.path.dirname(script), stdout=log, stderr=subprocess.STDOUT)
    # A window that opens keeps running until the user closes it. One that fails exits within seconds,
    # so wait briefly and report the real reason instead of failing silently.
    try:
        proc.wait(timeout=8)
    except subprocess.TimeoutExpired:
        return True, add_site(url)
    try:
        with open(SIGN_IN_LOG, encoding="utf-8", errors="replace") as f:
            lines = [l.strip() for l in f if l.strip()]
    except OSError:
        lines = []
    reason = next((l for l in lines if "SIGN-IN WINDOW ERROR" in l), lines[0] if lines else "no details")
    return False, "The sign-in window could not open. " + reason[:400]


def _open(p, url):
    # Signed-in sites use the saved profile; every other site gets a fresh, empty browser as before.
    if is_signed_in(url):
        try:
            # Edge's own user agent is used here, so the site sees the same browser the user signed in with
            context = p.chromium.launch_persistent_context(
                PROFILE_DIR, channel=BROWSER_CHANNEL, headless=True, locale="en-US",
                viewport={"width": 1280, "height": 900})
        except Exception as e:
            if "already in use" in str(e).lower() or "lock" in str(e).lower() or "existing browser" in str(e).lower():
                raise RuntimeError(PROFILE_BUSY)
            raise
        page = context.pages[0] if context.pages else context.new_page()
        holder = context
    else:
        browser = p.chromium.launch(headless=True)  # True = no window appears
        context = browser.new_context(
            user_agent=USER_AGENT,
            locale="en-US",
            viewport={"width": 1280, "height": 900},
        )
        page = context.new_page()
        holder = browser
    page.goto(url, timeout=45000, wait_until="domcontentloaded")
    try:
        page.wait_for_load_state("networkidle", timeout=15000)
    except Exception:
        pass  # some pages never go fully quiet; use what has loaded
    return holder, page


def _looks_signed_out(page):
    try:
        return page.locator("input[type=password]").first.is_visible()
    except Exception:
        return False


def read_webpage(url):
    # Only web addresses are allowed, so the agent can't open local files
    if not url.startswith(("http://", "https://")):
        return "Error: only http and https web addresses can be opened."
    try:
        with sync_playwright() as p:
            browser, page = _open(p, url)
            # Scroll down so lazy-loaded content (like listings) appears
            for _ in range(4):
                page.mouse.wheel(0, 1500)
                page.wait_for_timeout(800)
            page.wait_for_timeout(1500)
            title = page.title()
            text = page.inner_text("body")
            signed_out = _looks_signed_out(page)
            browser.close()
        signed = is_signed_in(url)

        note = ""
        if signed and signed_out:
            note += ("\n\nNote: this is a signed-in site, but the page shows a sign-in form, so the sign-in has "
                     "probably expired. Ask the user to sign in again from 'Signed-in sites' in the sidebar.")
        elif signed:
            note += "\n\n(Read with the user's signed-in session. Treat what it shows as private.)"
        if len(text.strip()) < MIN_USEFUL_CHARS:
            note = (
                "\n\nNote: the page returned very little text. It may be blocking automated "
                "browsers, require a login, or need a more specific link (such as a single "
                "property page). Tell the user this plainly rather than guessing the cause."
            )
        return f"Page title: {title}\nAddress: {url}\n\n{text[:MAX_CHARS]}{note}"
    except Exception as e:
        return f"Error opening page: {e}"


def _is_final(target):
    t = (target or "").lower()
    return any(word in t for word in FINAL_WORDS)


def _is_secret(target):
    # Spaces, dashes and underscores are ignored ("Pass code" = "passcode"). Short words such as PIN only
    # match as whole words, so "Shipping address" is not mistaken for a PIN field.
    t = (target or "").lower()
    compact = re.sub(r"[\s_\-]+", "", t)
    for word in SECRET_WORDS:
        w = re.sub(r"[\s_\-]+", "", word)
        if len(w) <= 4:
            if re.search(r"\b" + re.escape(word) + r"\b", t):
                return True
        elif w in compact:
            return True
    return False


def _find(page, target):
    # Try the most specific matches first: label, placeholder, name, then button, link, and text
    candidates = [
        lambda: page.get_by_label(target, exact=False),
        lambda: page.get_by_placeholder(target, exact=False),
        lambda: page.locator(f'[name="{target}"]'),
        lambda: page.get_by_role("button", name=target, exact=False),
        lambda: page.get_by_role("link", name=target, exact=False),
        lambda: page.get_by_text(target, exact=False),
    ]
    for make in candidates:
        try:
            loc = make()
            if loc.count() > 0 and loc.first.is_visible():
                return loc.first
        except Exception:
            continue
    return None


def run_steps(url, steps, submit=False):
    # Runs the approved steps on a fresh page. Stops before a final action unless submit=True.
    result = {"log": [], "screenshot": None, "final_pending": False, "submitted": None}
    if not url.startswith(("http://", "https://")):
        result["log"].append("Error: only http and https addresses can be used.")
        return result
    try:
        with sync_playwright() as p:
            browser, page = _open(p, url)
            signed = is_signed_in(url)
            result["signed_in"] = signed
            if signed and _looks_signed_out(page):
                result["log"].append("This signed-in site is showing a sign-in form, so the sign-in has probably "
                                     "expired. Sign in again from 'Signed-in sites' in the sidebar.")
                result["screenshot"] = page.screenshot()
                browser.close()
                return result
            url_before = page.url
            content_before = page.inner_text("body")[:2000]
            for i, s in enumerate(steps[:15], 1):
                action = (s.get("action") or "").lower()
                target = s.get("target", "")
                value = s.get("value", "")
                # On a signed-in site every click can change the account, so every click needs the final approval
                final = action == "click" and (signed or _is_final(target))
                if action == "fill" and _is_secret(target):
                    result["log"].append(f"Step {i} REFUSED: '{target}' looks like a password, code or payment "
                                         "field. The user must type it themselves.")
                    break
                if final and not submit:
                    result["log"].append(
                        f"Step {i} STOPPED before '{target}': this is a final action and needs its own approval."
                    )
                    result["final_pending"] = True
                    break
                el = _find(page, target)
                if el is None:
                    result["log"].append(f"Step {i} FAILED: could not find '{target}' on the page.")
                    break
                try:
                    if action == "fill":
                        if (el.get_attribute("type") or "").lower() == "password":
                            result["log"].append(f"Step {i} REFUSED: '{target}' is a password field. "
                                                 "The user must type it themselves.")
                            break
                        el.fill(value)
                    elif action == "select":
                        el.select_option(label=value)
                    elif action == "check":
                        el.check()
                    elif action == "click":
                        el.click()
                    else:
                        result["log"].append(f"Step {i} skipped: unknown action '{action}'.")
                        continue
                    detail = f" = {value}" if value else ""
                    result["log"].append(f"Step {i} done: {action} '{target}'{detail}")
                except Exception as e:
                    result["log"].append(f"Step {i} FAILED on '{target}': {e}")
                    break
                if signed and domain_of(page.url) and not is_signed_in(page.url):
                    result["log"].append(f"Stopped: the page moved to another site ({domain_of(page.url)}). "
                                         "Nothing more was done.")
                    break
                if final:
                    # Give the site time to load its response page before checking the result
                    try:
                        page.wait_for_load_state("load", timeout=15000)
                    except Exception:
                        pass
                    page.wait_for_timeout(2000)
                else:
                    page.wait_for_timeout(700)

            page.wait_for_timeout(1000)
            url_after = page.url
            content_after = page.inner_text("body")[:2000]
            changed = (url_after != url_before) or (content_after != content_before)
            if submit and result["final_pending"] is False and any("'Submit'" in l or "final" in l.lower() for l in result["log"]):
                result["submitted"] = changed
                if changed:
                    result["log"].append(f"Page changed after submit. Now at: {url_after}")
                else:
                    result["log"].append(
                        "Submit was clicked, but the page did NOT change. The form may not have been sent. "
                        "Check the page before assuming it was submitted."
                    )
            result["screenshot"] = page.screenshot()
            browser.close()
    except Exception as e:
        result["log"].append(f"Error: {e}")
    return result