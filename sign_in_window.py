# sign_in_window.py: opens a visible browser window with the agent's own profile, so the USER can sign in
# to a site themselves. The agent never sees or types the password; only the site's sign-in cookie is kept
# in the profile folder. The window stays open until the user closes it.
# Started by the app:  python sign_in_window.py <https address> <profile folder> [browser channel]
# Microsoft Edge is used because Windows Application Control on this PC blocks Playwright's own Chromium.
import sys
import time
from playwright.sync_api import sync_playwright


def main():
    url, profile = sys.argv[1], sys.argv[2]
    channel = sys.argv[3] if len(sys.argv) > 3 else "msedge"
    with sync_playwright() as p:
        try:
            # Keep Edge's normal security sandbox on (Playwright turns it off by default, which also shows
            # an "unsupported command-line flag" warning bar)
            context = p.chromium.launch_persistent_context(profile, channel=channel, headless=False,
                                                           no_viewport=True, ignore_default_args=["--no-sandbox"])
        except Exception as e:
            text = str(e)
            if "already in use" in text.lower() or "existing browser" in text.lower():
                reason = "Another sign-in window, or the agent itself, is using the browser. Close it and try again."
            elif "Application Control" in text:
                reason = "Windows Application Control blocked the browser."
            else:
                reason = text.splitlines()[0][:300]
            print("SIGN-IN WINDOW ERROR:", reason, flush=True)
            sys.exit(1)
        print("SIGN-IN WINDOW OPEN", flush=True)
        page = context.pages[0] if context.pages else context.new_page()
        try:
            page.goto(url, timeout=60000)
        except Exception as e:
            print("Page did not finish loading:", str(e).splitlines()[0][:200], flush=True)
        # Wait until the user closes every tab of this window, checking once a second
        while True:
            try:
                if not context.pages:
                    break
                time.sleep(1)
            except Exception:
                break
        try:
            context.close()
        except Exception:
            pass


if __name__ == "__main__":
    main()
