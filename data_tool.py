import os
import re
import sys
import time
import uuid
import base64
import shutil
import subprocess
import tempfile
import streamlit as st

FILES_FOLDER = os.path.abspath("my-files")

TEST_TIME_LIMIT_SECONDS = 30    # a test run longer than this is treated as stuck
FINAL_TIME_LIMIT_SECONDS = 300  # the approved run gets more time for larger files
MAX_FAILED_TESTS = 4            # after this many failed tests in a row, the agent must explain and ask

# Only these libraries may be imported by a dashboard script
ALLOWED_MODULES = ("pandas", "plotly", "numpy", "json", "math", "statistics", "datetime")

# Text that is never allowed in a dashboard script
BLOCKED_TEXT = [
    "subprocess", "socket", "requests", "urllib", "http.", "shutil", "ctypes", "pickle",
    "os.system", "os.remove", "os.unlink", "os.rmdir", "os.environ", "eval(", "exec(",
    "__import__", "open(", "..", "~", "c:\\", "/etc", "/users",
    "://", "\\\\", "getenv", "environ", "chr(92)",  # web addresses, network shares, secrets (Phase 37)
]

IMPORT_RE = re.compile(r"^\s*(?:import|from)\s+([A-Za-z_][\w\.]*)", re.MULTILINE)

# Executive canvas style: added to every dashboard script before it runs.
# The page has a header bar, KPI cards, and a chart panel, all built from named values in the script:
# TITLE, SUBTITLE, PERIOD, KPIS, and SMALL_KPIS. During the test run, it also saves a picture of the chart.
HOUSE_STYLE = '''
import os
import sys
import html as _html
import plotly.graph_objects as _go
from plotly.subplots import make_subplots as _make_subplots
_original_write_html = _go.Figure.write_html

# Colour themes. The script picks one with THEME = "light" | "dark" | "grey" | "midnight".
# light, dark and grey use one tested chart palette (blue, orange, aqua, yellow, magenta, green) on the
# surface it was tested against, so neighbouring colours stay distinguishable, including for most
# colour-blind readers. "midnight" is the original purple style.
_THEMES = {
    "light": dict(
        template="plotly_white", page="#f9f9f7", bar="#fcfcfb", card="#fcfcfb", border="rgba(11,11,11,0.10)",
        ink="#0b0b0b", ink2="#52514e", muted="#898781", grid="#e1e0d9", axis="#c3c2b7",
        logo_a="#2a78d6", logo_b="#184f95", pill_bg="#f0efec", pill_border="#e1e0d9", pill_ink="#52514e",
        good_bg="#e3f3e3", good_ink="#006300", bad_bg="#fbe9e9", bad_ink="#b02a2a",
        hover_bg="#ffffff", hover_border="#c3c2b7", kpi="ink", pie_ink=None,
        series=["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300"]),
    "dark": dict(
        template="plotly_dark", page="#0d0d0d", bar="#1a1a19", card="#1a1a19", border="rgba(255,255,255,0.10)",
        ink="#f0efec", ink2="#c3c2b7", muted="#898781", grid="#2c2c2a", axis="#383835",
        logo_a="#3987e5", logo_b="#184f95", pill_bg="#262624", pill_border="#383835", pill_ink="#c3c2b7",
        good_bg="#10260f", good_ink="#0ca30c", bad_bg="#2e1414", bad_ink="#e66767",
        hover_bg="#262624", hover_border="#52514e", kpi="ink", pie_ink=None,
        series=["#3987e5", "#d95926", "#199e70", "#c98500", "#d55181", "#0ca30c"]),
    "grey": dict(
        template="plotly_white", page="#e4e6e9", bar="#fcfcfb", card="#fcfcfb", border="rgba(11,11,11,0.12)",
        ink="#15171a", ink2="#4a4f57", muted="#7b818a", grid="#e1e0d9", axis="#b6bac1",
        logo_a="#4a4f57", logo_b="#15171a", pill_bg="#eceef0", pill_border="#d3d6da", pill_ink="#4a4f57",
        good_bg="#e3f3e3", good_ink="#006300", bad_bg="#fbe9e9", bad_ink="#b02a2a",
        hover_bg="#ffffff", hover_border="#b6bac1", kpi="ink", pie_ink=None,
        series=["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300"]),
    # Coloured themes: a tinted page with the same near-white cards and chart colours as "light"
    "ocean": dict(
        template="plotly_white", page="#e6eff9", bar="#fcfcfb", card="#fcfcfb", border="rgba(13,54,107,0.14)",
        ink="#0d2743", ink2="#3d5573", muted="#7889a0", grid="#e1e0d9", axis="#b9c6d6",
        logo_a="#2a78d6", logo_b="#0d366b", pill_bg="#dce9f9", pill_border="#b7d3f6", pill_ink="#184f95",
        good_bg="#e3f3e3", good_ink="#006300", bad_bg="#fbe9e9", bad_ink="#b02a2a",
        hover_bg="#ffffff", hover_border="#b9c6d6", kpi="ink", pie_ink=None,
        series=["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300"]),
    "forest": dict(
        template="plotly_white", page="#e5f0e9", bar="#fcfcfb", card="#fcfcfb", border="rgba(13,74,48,0.14)",
        ink="#0f2a1e", ink2="#3f5a4c", muted="#788c81", grid="#e1e0d9", axis="#b7c8bd",
        logo_a="#1baf7a", logo_b="#0d5c3f", pill_bg="#d8ecdf", pill_border="#b5d9c3", pill_ink="#0d5c3f",
        good_bg="#e3f3e3", good_ink="#006300", bad_bg="#fbe9e9", bad_ink="#b02a2a",
        hover_bg="#ffffff", hover_border="#b7c8bd", kpi="ink", pie_ink=None,
        series=["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300"]),
    "sand": dict(
        template="plotly_white", page="#f2eadc", bar="#fcfcfb", card="#fcfcfb", border="rgba(92,62,20,0.16)",
        ink="#2b2012", ink2="#5e4f3a", muted="#8e8271", grid="#e1e0d9", axis="#cfc3ad",
        logo_a="#eb6834", logo_b="#9c3f17", pill_bg="#ecdfc9", pill_border="#dcc9a8", pill_ink="#6b4a1f",
        good_bg="#e3f3e3", good_ink="#006300", bad_bg="#fbe9e9", bad_ink="#b02a2a",
        hover_bg="#ffffff", hover_border="#cfc3ad", kpi="ink", pie_ink=None,
        series=["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300"]),
    # Dark blue. Uses the dark chart colours; this exact card colour was not run through the palette checker.
    "navy": dict(
        template="plotly_dark", page="#0a1322", bar="#111d31", card="#111d31", border="rgba(255,255,255,0.10)",
        ink="#f0efec", ink2="#c9d3e0", muted="#8b98ab", grid="#1e2c45", axis="#2c3d5a",
        logo_a="#3987e5", logo_b="#9085e9", pill_bg="#18294a", pill_border="#2c3d5a", pill_ink="#b7d3f6",
        good_bg="#10260f", good_ink="#0ca30c", bad_bg="#2e1414", bad_ink="#e66767",
        hover_bg="#18294a", hover_border="#3d5573", kpi="ink", pie_ink=None,
        series=["#3987e5", "#d95926", "#199e70", "#c98500", "#d55181", "#0ca30c"]),
    "midnight": dict(
        template="plotly_dark", page="#0B0F1A", bar="#131827", card="#151A2D", border="#232A44",
        ink="#F9FAFB", ink2="#E5E7EB", muted="#9CA3AF", grid="rgba(255,255,255,0.07)",
        axis="rgba(255,255,255,0.15)",
        logo_a="#D946EF", logo_b="#8B5CF6", pill_bg="#2A1640", pill_border="#3B2A55", pill_ink="#E9D5FF",
        good_bg="#0F2E22", good_ink="#4ADE80", bad_bg="#3A1620", bad_ink="#F87171",
        hover_bg="#0F172A", hover_border="#D946EF", kpi="accent", pie_ink="#F9FAFB",
        # Purple-led order of the tested dark colours, chosen with palette_check.py on this card colour
        series=["#d55181", "#0ca30c", "#9085e9", "#c98500", "#3987e5", "#199e70"]),
}
_THEME_ALIASES = {"white": "light", "black": "dark", "gray": "grey", "purple": "midnight",
                  "default": "midnight", "blue": "ocean", "green": "forest", "beige": "sand",
                  "warm": "sand", "dark blue": "navy", "navy blue": "navy"}


def _theme():
    main = sys.modules.get("__main__")
    name = str(getattr(main, "THEME", "") or "midnight").strip().lower()
    name = _THEME_ALIASES.get(name, name)
    return _THEMES.get(name, _THEMES["midnight"])


_CANVAS_CSS_TEMPLATE = """
<style>
* { box-sizing: border-box; }
body { margin:0; background:%(page)s; color:%(ink2)s; font-family: Segoe UI, Arial, sans-serif; }
.app { max-width:1400px; margin:0 auto; padding:24px; }
.topbar { display:flex; align-items:center; justify-content:space-between; background:%(bar)s;
  border:1px solid %(border)s; border-radius:14px; padding:14px 20px; margin-bottom:20px; }
.brand { display:flex; align-items:center; gap:12px; }
.logo { width:36px; height:36px; border-radius:10px; background:linear-gradient(135deg,%(logo_a)s,%(logo_b)s); }
.brand h1 { margin:0; font-size:20px; font-weight:700; color:%(ink)s; }
.brand p { margin:2px 0 0 0; font-size:12px; color:%(muted)s; }
.pill { border:1px solid %(pill_border)s; background:%(pill_bg)s; color:%(pill_ink)s; border-radius:10px; padding:8px 14px; font-size:13px; }
.grid4 { display:grid; grid-template-columns:repeat(4,1fr); gap:16px; margin-bottom:16px; }
.card { background:%(card)s; border:1px solid %(border)s; border-radius:14px; padding:18px; }
.kpi-top { display:flex; justify-content:space-between; align-items:center; }
.kpi-label { font-size:13px; color:%(muted)s; }
.badge { font-size:12px; padding:3px 8px; border-radius:8px; }
.good { background:%(good_bg)s; color:%(good_ink)s; }
.bad { background:%(bad_bg)s; color:%(bad_ink)s; }
.kpi-value { font-size:30px; font-weight:700; margin:12px 0 6px 0; color:%(ink)s; }
.kpi-note { font-size:12px; color:%(muted)s; }
.small { text-align:center; padding:14px; }
.small .kpi-value { font-size:24px; margin:6px 0 0 0; }
.small .kpi-label { font-size:12px; text-transform:uppercase; letter-spacing:0.5px; }
.panel { background:%(card)s; border:1px solid %(border)s; border-radius:14px; padding:16px; margin-top:16px; }
</style>
"""

def executive_figure(x, bars, line=None, bar_name="Sales", line_name="Profit",
                     parts_labels=None, parts_values=None,
                     trend_title="Trend over time", parts_title="Share by category"):
    # Builds the standard executive chart panel, so the agent only supplies the numbers.
    # Left: the bars over time; with a second measure, its line goes in its OWN chart underneath, on its own
    # scale and sharing the time axis. Two measures are never drawn on two y-scales in one chart, because the
    # two scales can be stretched to make any relationship look true. Right: a donut chart.
    x = list(x)
    has_donut = parts_labels is not None and parts_values is not None
    has_line = line is not None
    if trend_title == "Trend over time" and has_line:
        trend_title = bar_name + " over time"
    titles = [trend_title] + ([parts_title] if has_donut else []) + ([line_name + " over time"] if has_line else [])
    rows = 2 if has_line else 1
    if has_donut:
        specs = [[{}, {"type": "domain", "rowspan": rows}]] + ([[{}, None]] if has_line else [])
        fig = _make_subplots(rows=rows, cols=2, column_widths=[0.62, 0.38], specs=specs, shared_xaxes=True,
                             vertical_spacing=0.12, subplot_titles=titles)
    else:
        fig = _make_subplots(rows=rows, cols=1, shared_xaxes=True, vertical_spacing=0.12, subplot_titles=titles)
    fig.add_trace(_go.Bar(x=x, y=list(bars), name=bar_name), row=1, col=1)
    if has_line:
        fig.add_trace(_go.Scatter(x=x, y=list(line), name=line_name, mode="lines+markers"), row=2, col=1)
    if has_donut:
        fig.add_trace(_go.Pie(labels=list(parts_labels), values=list(parts_values), hole=0.55,
                              name=parts_title, sort=False, direction="clockwise"), row=1, col=2)
    fig.update_layout(height=680 if has_line else 520)
    step = max(1, len(x) // 12)  # show about 12 labels at most
    fig.update_xaxes(type="category", tickmode="linear", dtick=step, tickangle=-30)
    if has_line:
        fig.update_xaxes(showticklabels=False, row=1, col=1)  # the shared time labels sit under the lower chart
    return fig

def _apply_canvas_style(fig):
    t = _theme()
    fig.update_layout(
        template=t["template"],
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Segoe UI, Arial, sans-serif", size=13, color=t["ink2"]),
        title=dict(x=0.02, xanchor="left", font=dict(size=18, color=t["ink"])),
        showlegend=True,
        legend=dict(orientation="h", yanchor="bottom", y=1.12, xanchor="left", x=0,
                    font=dict(color=t["ink2"])),
        colorway=t["series"],
        hoverlabel=dict(bgcolor=t["hover_bg"], bordercolor=t["hover_border"], font=dict(color=t["ink"])),
        hovermode="x unified",
        margin=dict(t=120, l=60, r=30, b=70),
    )
    fig.update_annotations(font=dict(color=t["ink"], size=16))
    seen_names = set()
    for trace in fig.data:
        if trace.type == "pie":
            # slices take the theme colours in order, with a thin gap in the card colour between them
            trace.update(showlegend=False, textinfo="label+percent", insidetextorientation="horizontal",
                         marker=dict(colors=t["series"], line=dict(color=t["card"], width=2)))
            if t["pie_ink"]:
                trace.update(textfont=dict(color=t["pie_ink"]))
            continue
        name = getattr(trace, "name", None)
        if name:
            # each series name appears in the legend only once, even if two charts use it
            trace.showlegend = name not in seen_names
            seen_names.add(name)
        if trace.type == "scatter":
            trace.update(line=dict(width=3), marker=dict(size=7))
        if trace.type == "bar":
            trace.update(marker_line_width=0)
    # One series needs no legend: the chart title already names it
    named = {getattr(tr, "name", None) for tr in fig.data if tr.type != "pie" and getattr(tr, "name", None)}
    if len(named) <= 1:
        fig.update_layout(showlegend=False, margin=dict(t=80, l=60, r=30, b=70))
    fig.update_xaxes(showgrid=False, linecolor=t["axis"], tickfont=dict(color=t["muted"]))
    fig.update_yaxes(gridcolor=t["grid"], zerolinecolor=t["axis"], tickfont=dict(color=t["muted"]))
    return fig

def _save_preview(fig):
    folder = os.environ.get("DASHBOARD_IMAGE_DIR")
    if not folder:
        return
    try:
        count = len([n for n in os.listdir(folder) if n.endswith(".png")])
        picture = _go.Figure(fig)
        picture.update_layout(paper_bgcolor=_theme()["card"], plot_bgcolor=_theme()["card"])
        picture.write_image(os.path.join(folder, "chart_" + str(count + 1) + ".png"),
                            width=1200, height=650, scale=1)
    except Exception:
        pass  # the preview is optional; never stop the dashboard over it

def _save_chart_png(fig, html_path):
    # Final run only: save the chart as a picture next to the dashboard, for Word reports
    if os.environ.get("DASHBOARD_IMAGE_DIR"):
        return
    try:
        picture = _go.Figure(fig)
        picture.update_layout(paper_bgcolor=_theme()["card"], plot_bgcolor=_theme()["card"])
        picture.write_image(os.path.splitext(html_path)[0] + "_chart.png", width=1200, height=650, scale=1)
    except Exception:
        pass  # the picture is optional; never stop the dashboard over it

def _esc(value):
    return _html.escape(str(value))

def _kpi_colour(index):
    # Headline numbers are plain text colour, except in the midnight theme, which colours them
    t = _theme()
    return t["series"][index % len(t["series"])] if t["kpi"] == "accent" else t["ink"]

def _kpi_card(item, index):
    accent = _kpi_colour(index)
    delta = item.get("delta", "")
    good = item.get("good", True)
    badge = ""
    if delta:
        badge = "<span class='badge " + ("good" if good else "bad") + "'>" + _esc(delta) + "</span>"
    return ("<div class='card'><div class='kpi-top'><span class='kpi-label'>" + _esc(item.get("label", "")) +
            "</span>" + badge + "</div><div class='kpi-value' style='color:" + accent + "'>" +
            _esc(item.get("value", "")) + "</div><div class='kpi-note'>" + _esc(item.get("note", "")) +
            "</div></div>")

def _small_tile(item, index):
    accent = _kpi_colour(index)
    return ("<div class='card small'><div class='kpi-label'>" + _esc(item.get("label", "")) +
            "</div><div class='kpi-value' style='color:" + accent + "'>" + _esc(item.get("value", "")) +
            "</div></div>")

def _build_page(fig, main):
    kpis = getattr(main, "KPIS", None) or []
    small = getattr(main, "SMALL_KPIS", None) or []
    title = getattr(main, "TITLE", None) or fig.layout.title.text or "Dashboard"
    subtitle = getattr(main, "SUBTITLE", "") or ""
    period = getattr(main, "PERIOD", "") or ""
    header = ("<div class='topbar'><div class='brand'><div class='logo'></div><div><h1>" + _esc(title) +
              "</h1><p>" + _esc(subtitle) + "</p></div></div>")
    if period:
        header += "<span class='pill'>" + _esc(period) + "</span>"
    header += "</div>"
    top_html = ""
    if kpis:
        top_html = "<div class='grid4'>" + "".join(_kpi_card(k, i) for i, k in enumerate(kpis)) + "</div>"
    small_html = ""
    if small:
        small_html = "<div class='grid4'>" + "".join(_small_tile(k, i) for i, k in enumerate(small)) + "</div>"
    chart = fig.to_html(full_html=False, include_plotlyjs=True)
    return ("<!DOCTYPE html><html><head><meta charset='utf-8'><title>" + _esc(title) + "</title>" +
            (_CANVAS_CSS_TEMPLATE % _theme()) + "</head><body><div class='app'>" + header + top_html + small_html +
            "<div class='panel'>" + chart + "</div></div></body></html>")

def _styled_write_html(self, *args, **kwargs):
    _apply_canvas_style(self)
    _save_preview(self)
    path = args[0] if args else kwargs.get("file")
    main = sys.modules.get("__main__")
    if path and main is not None:
        page = _build_page(self, main)
        with open(path, "w", encoding="utf-8") as f:
            f.write(page)
        _save_chart_png(self, path)
        return None
    return _original_write_html(self, *args, **kwargs)

_go.Figure.write_html = _styled_write_html

'''


# Network guard: added after the house style and before the agent's script. It uses Python's audit hooks,
# which cannot be removed once installed, so it holds however the script is written. It blocks every
# internet connection and name lookup except to this PC itself (the chart picture tool talks to its own
# browser over a local connection), any file on a network share or network drive, and starting programs
# other than the chart picture browser. Local files in the working folder are unaffected. (Phase 37)
NETWORK_GUARD = r'''
import sys as _gsys, os as _gos, ipaddress as _gip, ctypes as _gct

def _g_is_local(host):
    if host is None or host in ("", b""):
        return True
    host = host.decode() if isinstance(host, bytes) else str(host)
    if host.lower() == "localhost":
        return True
    try:
        return _gip.ip_address(host.split("%")[0]).is_loopback
    except ValueError:
        return False

# Which drive letters are network drives, worked out once before the guard starts
_g_remote_drives = set()
try:
    for _gl in "ABCDEFGHIJKLMNOPQRSTUVWXYZ":
        if _gct.windll.kernel32.GetDriveTypeW(_gl + ":\\") == 4:  # 4 = network drive
            _g_remote_drives.add(_gl)
except Exception:
    pass

def _g_is_network_path(p):
    if isinstance(p, int) or p is None:
        return False
    try:
        s = _gos.fsdecode(p).replace("/", "\\")
    except Exception:
        return False
    if s.startswith("\\\\?\\") or s.startswith("\\\\.\\"):
        s = s[4:]
        if s.upper().startswith("UNC\\"):
            return True
    elif s.startswith("\\\\"):
        return True
    return len(s) >= 2 and s[1] == ":" and s[0].upper() in _g_remote_drives

_G_BROWSERS = ("chrome", "chrome.exe", "msedge", "msedge.exe", "chromium", "chromium.exe", "headless_shell.exe",
               "chrome-headless-shell.exe")

def _g_guard(event, args):
    if event in ("socket.connect", "socket.connect_ex", "socket.sendto", "socket.sendmsg"):
        addr = args[1] if len(args) > 1 else None
        host = addr[0] if isinstance(addr, tuple) and addr else addr
        if not _g_is_local(host):
            raise PermissionError("Blocked: dashboard scripts cannot use the internet.")
    elif event in ("socket.getaddrinfo", "socket.gethostbyname", "socket.gethostbyname_ex", "socket.gethostbyaddr"):
        if args and not _g_is_local(args[0]):
            raise PermissionError("Blocked: dashboard scripts cannot look up internet addresses.")
    elif event == "open":
        if args and _g_is_network_path(args[0]):
            raise PermissionError("Blocked: dashboard scripts cannot open files on a network share or drive.")
    elif event == "subprocess.Popen":
        exe = args[0] if args else None
        argv = args[1] if len(args) > 1 else None
        first = exe or (argv[0] if isinstance(argv, (list, tuple)) and argv else argv)
        first = _gos.fsdecode(first).strip() if first else ""
        if not exe and isinstance(argv, (str, bytes)):
            # One command line: take the program part (quoted, or up to the first space)
            first = first[1:first.find('"', 1)] if first.startswith('"') else first.split(" ")[0]
        name = _gos.path.basename(first).lower()
        if name not in _G_BROWSERS:
            raise PermissionError("Blocked: dashboard scripts cannot start other programs.")
    elif event in ("os.system", "os.startfile", "os.spawn", "os.exec", "os.posix_spawn", "webbrowser.open"):
        raise PermissionError("Blocked: dashboard scripts cannot start other programs.")

_gsys.addaudithook(_g_guard)
'''

# Environment variables that hold secrets are never passed to a dashboard script
SECRET_ENV_WORDS = ("KEY", "TOKEN", "SECRET", "PASSWORD", "CREDENTIAL")


def check_script(script, output_name):
    problems = []
    if not re.fullmatch(r"[\w\-. ]+\.html", output_name or ""):
        problems.append("the output name must be a plain file name ending in .html")
    for module in IMPORT_RE.findall(script or ""):
        if not any(module == a or module.startswith(a + ".") for a in ALLOWED_MODULES):
            problems.append(f"importing '{module}' is not allowed")
    lower = (script or "").lower()
    for word in BLOCKED_TEXT:
        if word in lower:
            problems.append(f"'{word}' is not allowed")
    if "write_html" not in lower:
        problems.append("the script must save the dashboard with write_html")
    return problems


def _run_in_folder(script, output_name, folder, timeout, image_dir=None):
    # Runs the script inside the given folder, with closed input and a time limit.
    # The style is added first, and the script file is kept in a separate temporary folder.
    env = {k: v for k, v in os.environ.items() if not any(w in k.upper() for w in SECRET_ENV_WORDS)}
    if image_dir:
        env["DASHBOARD_IMAGE_DIR"] = image_dir
    else:
        env.pop("DASHBOARD_IMAGE_DIR", None)
    with tempfile.TemporaryDirectory() as scripts:
        path = os.path.join(scripts, "dashboard_script.py")
        with open(path, "w", encoding="utf-8") as f:
            f.write(HOUSE_STYLE + NETWORK_GUARD + script)
        try:
            done = subprocess.run(
                [sys.executable, path],
                cwd=folder,
                stdin=subprocess.DEVNULL,  # the script cannot wait for keyboard input
                capture_output=True,
                text=True,
                timeout=timeout,
                env=env,
            )
        except subprocess.TimeoutExpired as e:
            partial = e.stdout
            if isinstance(partial, bytes):
                partial = partial.decode("utf-8", "replace")
            return False, (f"No result after {timeout} seconds, so the script was stopped as stuck.\n"
                           f"Output before it stopped:\n{(partial or '')[-1500:]}")
    if done.returncode != 0:
        return False, "The script failed with this error:\n" + (done.stderr or "")[-3000:]
    if not os.path.exists(os.path.join(folder, output_name)):
        return False, f"The script finished but did not create {output_name}."
    return True, (done.stdout or "")[-3000:] or "Dashboard created."


def test_script(script, output_name):
    # Runs the script on a copy of the data files, so the test writes nothing to my-files.
    # Returns the chart pictures as well, for the agent to check.
    with tempfile.TemporaryDirectory() as tmp:
        data_dir = os.path.join(tmp, "data")
        image_dir = os.path.join(tmp, "previews")
        os.makedirs(data_dir)
        os.makedirs(image_dir)
        for name in os.listdir(FILES_FOLDER):
            src = os.path.join(FILES_FOLDER, name)
            if os.path.isfile(src) and name.lower().endswith((".csv", ".xlsx", ".xls")):
                shutil.copy(src, data_dir)
        start = time.time()
        ok, message = _run_in_folder(script, output_name, data_dir, TEST_TIME_LIMIT_SECONDS, image_dir)
        seconds = round(time.time() - start, 1)
        images = []
        for name in sorted(os.listdir(image_dir)):
            if name.endswith(".png"):
                with open(os.path.join(image_dir, name), "rb") as f:
                    images.append(f.read())
        return ok, message, seconds, images


def propose_dashboard(title, audience, output_name, script):
    problems = check_script(script, output_name)
    if problems:
        return "Not proposed. Fix these and propose again: " + "; ".join(problems)
    failures = st.session_state.get("dashboard_test_failures", 0)
    if failures >= MAX_FAILED_TESTS:
        return ("Not proposed: this script failed its test run several times in a row. "
                "Stop trying. Explain the problem to the user in plain words and ask what they want changed.")
    ok, message, seconds, images = test_script(script, output_name)
    if not ok:
        st.session_state.dashboard_test_failures = failures + 1
        return ("Not proposed: the test run failed, so the user has not seen it and nothing was saved. "
                "Read the error, fix the script, and call propose_dashboard again.\n\n" + message)
    st.session_state.dashboard_test_failures = 0
    # A newer version with the same output name replaces the older one
    st.session_state.pending_scripts = [
        p for p in st.session_state.pending_scripts if p["output_name"] != output_name
    ]
    st.session_state.pending_scripts.append({
        "id": uuid.uuid4().hex,
        "title": title,
        "audience": audience,
        "output_name": output_name,
        "script": script,
    })
    text = (f"Test run passed in {seconds} seconds on a copy of the data. The dashboard is now proposed to "
            "the user, and nothing is saved until they approve it. Say it is tested and proposed, not created. "
            f"Output from the test:\n{message[-800:]}")
    if not images:
        return text + ("\n\nVisual check unavailable: the chart pictures could not be made. "
                       "Tell the user the layout was not checked visually.")
    blocks = [{"type": "text", "text": text}]
    for img in images:
        blocks.append({
            "type": "image",
            "source": {
                "type": "base64",
                "media_type": "image/png",
                "data": base64.standard_b64encode(img).decode("ascii"),
            },
        })
    blocks.append({"type": "text", "text": (
        "Check the chart picture above. It shows the chart panel only; the header and KPI cards are built from "
        "the values in the script, so check those values against the printed output. Look for: legends present "
        "and labelled, text that is hard to read against the dark background, overlapping or cut-off text, "
        "readable titles and axis labels, and numbers that match the printed output. If anything is wrong, fix "
        "the script and call propose_dashboard again with the same output_name; the new version replaces this "
        "one. If everything is right, say the dashboard is tested and proposed."
    )})
    return blocks


def _snapshot():
    # Records each file in my-files and when it last changed
    snap = {}
    for name in os.listdir(FILES_FOLDER):
        try:
            snap[name] = os.path.getmtime(os.path.join(FILES_FOLDER, name))
        except OSError:
            pass
    return snap


def run_script(script, output_name, timeout=FINAL_TIME_LIMIT_SECONDS):
    # Runs the approved script for real. Returns (ok, message, csv_files_created_or_changed)
    problems = check_script(script, output_name)
    if problems:
        return False, "Blocked before running:\n- " + "\n- ".join(problems), []
    before = _snapshot()
    ok, message = _run_in_folder(script, output_name, FILES_FOLDER, timeout)
    if not ok:
        return False, message, []
    after = _snapshot()
    csv_files = sorted(
        name for name, changed in after.items()
        if name.lower().endswith(".csv") and (name not in before or before[name] != changed)
    )
    return True, message, csv_files


def show_last_script_result():
    result = st.session_state.get("last_script_result")
    if not result:
        return
    ok, message, output_name, csv_files = result
    if ok:
        st.success(f"Dashboard saved to my-files as {output_name}.")
        path = os.path.join(FILES_FOLDER, output_name)
        if os.path.exists(path):
            with open(path, "rb") as f:
                st.download_button("Download dashboard", f.read(), file_name=output_name,
                                   mime="text/html", key="dl_html_" + output_name)
        for name in csv_files:
            csv_path = os.path.join(FILES_FOLDER, name)
            if os.path.exists(csv_path):
                with open(csv_path, "rb") as f:
                    st.download_button(f"Download numbers: {name}", f.read(), file_name=name,
                                       mime="text/csv", key="dl_csv_" + name)
        if message:
            st.code(message, language=None)
    else:
        st.error(message)
    if st.button("Dismiss result", key="dismiss_result"):
        st.session_state.last_script_result = None
        st.rerun()