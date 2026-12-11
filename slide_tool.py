# slide_tool.py: PowerPoint decks built in code. The agent supplies the content (audience, goal, slides); the
# layout, colours and charts are built here. Charts are drawn with Plotly from a CSV in my-files (the numbers are
# worked out here with pandas, never typed by the model) or from values the user gave. Client colours are checked
# with palette_check.py before they are used on charts. Every deck is opened in PowerPoint and turned into slide
# pictures, so both the agent and the user can look at it before anything is saved. Nothing is saved until the
# user approves.
import io
import os
import re
import math
import uuid
import tempfile
import threading
import streamlit as st
import pandas as pd
import plotly.graph_objects as go
import pymupdf
from lxml import etree
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from word_tool import FILES_FOLDER, _free_name
import palette_check as pc

DECK_NAME_RE = re.compile(r"[\w\-. ]+\.pptx")
HEX_RE = re.compile(r"#?[0-9a-fA-F]{6}")
PLACEHOLDER_RE = re.compile(r"\[[^\]\n]{1,60}\]")
ID_WORDS = re.compile(r"(passport|national[\s_-]*id|\bid\b|identity|emirates[\s_-]*id|visa)", re.I)
FONT = "Segoe UI"
W, H = 13.333, 7.5                       # 16:9, inches
LEFT, RIGHT, TOP, BOTTOM = 0.6, 12.733, 1.75, 6.8
MAX_SLIDES = 25
# Words that claim something about the data; on a slide with no chart or table they need proof
CLAIM_RE = re.compile(r"\b(most|least|highest|lowest|biggest|smallest|largest|top|best|worst|lose|loses|losing|"
                      r"loss|losses|grow|grew|growth|more than|less than|fewer|doubled?|halved?|fastest|slowest)\b", re.I)
TITLE_W = RIGHT - LEFT - 0.3  # usable title width in inches
_ppt_lock = threading.Lock()             # PowerPoint can only do one conversion at a time

LAYOUTS = ("title", "section", "points", "big_numbers", "chart", "chart_points", "comparison", "steps", "quote",
           "table", "image", "closing")
CHART_TYPES = ("bar", "bar_horizontal", "line", "donut", "scatter3d", "surface3d")
TRANSITIONS = ("none", "fade", "morph")

# ---------- colour themes (the same eight as the dashboards, so decks and dashboards match) ----------
_LIGHT_SERIES = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100", "#e87ba4", "#008300"]
_DARK_SERIES = ["#3987e5", "#d95926", "#199e70", "#c98500", "#d55181", "#0ca30c"]
THEMES = {
    "light": dict(dark=False, page="#f9f9f7", card="#fcfcfb", border="#e1e0d9", ink="#0b0b0b", ink2="#52514e",
                  muted="#6f6e69", grid="#e1e0d9", axis="#c3c2b7", accent="#2a78d6", accent2="#184f95",
                  series=_LIGHT_SERIES),
    "dark": dict(dark=True, page="#0d0d0d", card="#1a1a19", border="#383835", ink="#f0efec", ink2="#c3c2b7",
                 muted="#9c9a93", grid="#2c2c2a", axis="#383835", accent="#3987e5", accent2="#184f95",
                 series=_DARK_SERIES),
    "grey": dict(dark=False, page="#e4e6e9", card="#fcfcfb", border="#d3d6da", ink="#15171a", ink2="#4a4f57",
                 muted="#666b73", grid="#e1e0d9", axis="#b6bac1", accent="#4a4f57", accent2="#15171a",
                 series=_LIGHT_SERIES),
    "ocean": dict(dark=False, page="#e6eff9", card="#fcfcfb", border="#b9c6d6", ink="#0d2743", ink2="#3d5573",
                  muted="#5d6f87", grid="#e1e0d9", axis="#b9c6d6", accent="#2a78d6", accent2="#0d366b",
                  series=_LIGHT_SERIES),
    "forest": dict(dark=False, page="#e5f0e9", card="#fcfcfb", border="#b7c8bd", ink="#0f2a1e", ink2="#3f5a4c",
                   muted="#5c7064", grid="#e1e0d9", axis="#b7c8bd", accent="#0d5c3f", accent2="#1baf7a",
                   series=_LIGHT_SERIES),
    "sand": dict(dark=False, page="#f2eadc", card="#fcfcfb", border="#dcc9a8", ink="#2b2012", ink2="#5e4f3a",
                 muted="#6f6352", grid="#e1e0d9", axis="#cfc3ad", accent="#9c3f17", accent2="#eb6834",
                 series=_LIGHT_SERIES),
    "navy": dict(dark=True, page="#0a1322", card="#111d31", border="#2c3d5a", ink="#f0efec", ink2="#c9d3e0",
                 muted="#8b98ab", grid="#1e2c45", axis="#2c3d5a", accent="#3987e5", accent2="#9085e9",
                 series=_DARK_SERIES),
    "midnight": dict(dark=True, page="#0B0F1A", card="#151A2D", border="#232A44", ink="#F9FAFB", ink2="#E5E7EB",
                     muted="#9CA3AF", grid="#232A44", axis="#2f3654", accent="#D946EF", accent2="#8B5CF6",
                     series=["#d55181", "#0ca30c", "#9085e9", "#c98500", "#3987e5", "#199e70"]),
}
ALIASES = {"white": "light", "black": "dark", "gray": "grey", "purple": "midnight", "default": "light",
           "blue": "ocean", "green": "forest", "beige": "sand", "warm": "sand", "dark blue": "navy",
           "navy blue": "navy"}


def _hex(c):
    c = str(c or "").strip()
    return ("#" + c.lstrip("#")).lower() if HEX_RE.fullmatch(c) else None


def _best_text_on(fill, theme):
    # Text on a coloured fill. Everything placed on the accent is large (14pt bold or bigger), where 3:1 is the
    # readable minimum, so white is kept whenever it reaches 3:1 (it looks cleaner on brand colours); otherwise
    # whichever of white or near-black reads better.
    dark_ink = "#0b0b0b"
    a, b = pc.contrast("#ffffff", fill), pc.contrast(dark_ink, fill)
    if a >= 3.0:
        return "#ffffff", a
    return ("#ffffff", a) if a >= b else (dark_ink, b)


def resolve_theme(name, brand_colours=None, brand_base=""):
    # Returns (theme dict, warnings). Client colours become the accent; they are used on charts only if they
    # pass the same colour checks as the built-in palettes, against this theme's card colour.
    warnings = []
    key = ALIASES.get(str(name or "").strip().lower(), str(name or "").strip().lower())
    brand = [c for c in (_hex(x) for x in (brand_colours or [])) if c]
    if not key or key not in THEMES:
        key = "dark" if (brand and str(brand_base).lower() == "dark") else "light"
    t = dict(THEMES[key])
    t["name"] = key
    if brand:
        t["name"] = key + " + client colours"
        t["accent"] = brand[0]
        t["accent2"] = brand[1] if len(brand) > 1 else brand[0]
        mode = "dark" if t["dark"] else "light"
        lo, hi = pc.BAND[mode]
        reasons = {}
        for c in brand:
            light, chroma = pc.oklch(c)
            if light < lo:
                reasons[c] = "too dark for chart marks on this background"
            elif light > hi:
                reasons[c] = "too light to see against the cards"
            elif chroma < pc.CHROMA_FLOOR:
                reasons[c] = "too muted (reads close to grey at chart size)"
        usable = [c for c in brand if c not in reasons]
        chosen = []
        for c in usable:
            if all(pc.deltaE(c, d) >= pc.NORMAL_FLOOR for d in chosen):
                chosen.append(c)
        for c in t["series"]:  # fill up with the tested colours that are clearly different from the brand ones
            if len(chosen) >= 6:
                break
            if all(pc.deltaE(c, d) >= pc.NORMAL_FLOOR for d in chosen):
                chosen.append(c)
        _, ok = pc.validate(chosen[:6], mode, t["card"])
        why = "; ".join(f"{c} is {r}" for c, r in reasons.items())
        if usable and ok:
            t["series"] = chosen[:6]
            if reasons:
                warnings.append("Client colours are used in the charts where they pass the colour checks. Used for "
                                "headings and accents only: " + why + ".")
        else:
            warnings.append("The client colours are used for headings, section slides and accents. Charts keep the "
                            "tested chart colours: " + (why if why else "the client colours are too close to each "
                            "other to tell chart series apart, including for colour-blind readers") + ".")
    t["on_accent"], ratio = _best_text_on(t["accent"], t)
    if ratio < 3.0:
        warnings.append(f"Text on the accent colour {t['accent']} is hard to read (contrast {ratio:.1f}:1, needs "
                        "3:1 for large text). Consider a darker or lighter client colour as the first one.")
    # Accent-coloured numbers and headings only where they are readable on the cards; otherwise plain ink
    t["accent_text"] = t["accent"] if pc.contrast(t["accent"], t["card"]) >= 4.5 else t["ink"]
    return t, warnings


# ---------- chart data: worked out here, never typed by the model ----------

def _csv(name):
    base = os.path.basename(str(name or ""))
    if not base or base != name or not base.lower().endswith(".csv"):
        raise ValueError("file must be the plain name of a .csv file in my-files")
    path = os.path.join(FILES_FOLDER, base)
    if not os.path.isfile(path):
        raise ValueError(f"{base} is not in my-files")
    try:
        return pd.read_csv(path)
    except UnicodeDecodeError:
        return pd.read_csv(path, encoding="latin-1")  # files saved from Excel are often not UTF-8


def _need(df, cols):
    missing = [c for c in cols if c and c not in df.columns]
    if missing:
        raise ValueError("column(s) not found: " + ", ".join(missing) + ". Columns in the file: "
                         + ", ".join(map(str, df.columns[:40])))


def _numbers(values, what):
    out = []
    for v in values:
        try:
            f = float(str(v).replace(",", ""))
        except ValueError:
            raise ValueError(f"{what}: '{v}' is not a number")
        if not math.isfinite(f):
            raise ValueError(f"{what}: '{v}' is not a number")
        out.append(f)
    return out


def chart_data(chart):
    # Returns dict(kind, labels, series=[{name, values}], points (3D), z (surface), source, typed)
    kind = chart.get("type")
    if kind not in CHART_TYPES:
        raise ValueError("chart type must be one of " + ", ".join(CHART_TYPES))
    agg = (chart.get("agg") or "sum").lower()
    if agg not in ("sum", "mean", "count", "none", "max", "min"):
        raise ValueError("agg must be sum, mean, count, max, min or none")
    file = chart.get("file")
    out = {"kind": kind, "typed": not file, "source": "", "labels": [], "series": [], "points": [], "z": None}
    if file:
        df = _csv(file)
        x, z, group = chart.get("x"), chart.get("z"), chart.get("group")
        ys = chart.get("y") or []
        ys = [ys] if isinstance(ys, str) else list(ys)
        if kind == "scatter3d":
            if len(ys) != 1 or not x or not z:
                raise ValueError("scatter3d needs x, one y and z columns")
            _need(df, [x, ys[0], z, group])
            d = df.dropna(subset=[x, ys[0], z])
            raw_agg = (chart.get("agg") or "none").lower()
            if raw_agg not in ("none", "count"):
                # totals: one point per x value (and per group), e.g. each category at each discount level
                keys = [group, x] if group else [x]
                d = d.groupby(keys, as_index=False)[[ys[0], z]].agg(raw_agg)
                out["aggregated"] = raw_agg
                if len(d) > 300:
                    raise ValueError(f"{len(d)} totals is too many points for a 3D chart (maximum 300)")
            else:
                limit = 800 if chart.get("spin") else 2000  # a moving cloud is drawn many times: fewer points
                if len(d) > limit:
                    d = d.sample(limit, random_state=1)
                    out["source"] = f"({limit:,} rows sampled) "
            groups = d.groupby(group) if group else [("", d)]
            for name, part in list(groups)[:6]:
                out["points"].append({"name": str(name), "x": _numbers(part[x], x), "y": _numbers(part[ys[0]], ys[0]),
                                      "z": _numbers(part[z], z)})
            out["axis"] = (x, ys[0], z)
            if out.get("aggregated"):
                out["source"] += f"{file}: {raw_agg} of {ys[0]} and {z} for each {x}" + (f" and {group}" if group else "")
            else:
                out["source"] += f"{file}: {x}, {ys[0]} and {z} per row" + (f", by {group}" if group else "")
            return out
        if kind == "surface3d":
            if len(ys) != 1 or not x or not z:
                raise ValueError("surface3d needs x, one y and z columns")
            _need(df, [x, ys[0], z])
            grid = df.pivot_table(index=ys[0], columns=x, values=z, aggfunc=agg if agg != "none" else "mean")
            out["z"] = [[None if pd.isna(v) else float(v) for v in row] for row in grid.values.tolist()]
            out["labels"] = [str(c) for c in grid.columns]
            out["ylabels"] = [str(i) for i in grid.index]
            out["axis"] = (x, ys[0], z)
            out["source"] = f"{file}: {agg} of {z} by {x} and {ys[0]}"
            return out
        if not x:
            raise ValueError("x (the label column) is required")
        _need(df, [x, group] + ys)
        d = df.copy()
        period = (chart.get("period") or "").lower()
        if period:
            dates = pd.to_datetime(d[x], errors="coerce", dayfirst=bool(chart.get("dayfirst")))
            if dates.isna().mean() > 0.2:
                raise ValueError(f"period was set but {x} does not hold dates")
            fmt = {"month": "%Y-%m", "quarter": None, "year": "%Y"}.get(period, "missing")
            if fmt == "missing":
                raise ValueError("period must be month, quarter or year")
            d[x] = dates.dt.to_period("Q").astype(str) if period == "quarter" else dates.dt.strftime(fmt)
        per = chart.get("per")
        if per:
            # a ratio worked out here, never by the model: for each label, the sum of y divided by the sum of per,
            # as a percentage (profit per sales = profit margin). Sums are divided, not averages of row ratios.
            if kind == "donut":
                raise ValueError("a ratio cannot be shown as a donut (the parts would not add up to a whole)")
            if len(ys) != 1 or agg != "sum":
                raise ValueError("per needs exactly one y column and agg sum (the ratio is sum of y / sum of per)")
            _need(df, [per])
            for col in (ys[0], per):
                d[col] = pd.to_numeric(d[col], errors="coerce")
            keys = [x, group] if group else [x]
            sums = d.groupby(keys)[[ys[0], per]].sum()
            ratio = sums[ys[0]] / sums[per].where(sums[per] != 0) * 100
            table = ratio.unstack(group) if group else ratio.to_frame(f"{ys[0]} as % of {per}")
            out["ratio"] = f"{ys[0]} as % of {per}"
        elif agg == "count":
            if group:
                table = d.groupby([x, group]).size().unstack(group)
            else:
                table = d.groupby(x).size().to_frame("Count")
        else:
            if not ys:
                raise ValueError("y (the value column or columns) is required unless agg is count")
            for col in ys:
                d[col] = pd.to_numeric(d[col], errors="coerce")
            if group:
                if len(ys) != 1:
                    raise ValueError("with group, give exactly one y column")
                table = d.pivot_table(index=x, columns=group, values=ys[0],
                                      aggfunc=agg if agg != "none" else "sum")
            elif agg == "none":
                table = d.set_index(x)[ys]
            else:
                table = d.groupby(x)[ys].agg(agg)
        if agg == "count":
            table = table.fillna(0)  # no rows really is a count of 0
        # otherwise a missing combination (no orders of this category at this discount) stays missing:
        # drawn as a gap, never as a value of 0, which would claim those orders broke even
        sort = (chart.get("sort") or ("x" if period or kind == "line" else "value_desc")).lower()
        if sort == "value_desc":
            table = table.loc[table.sum(axis=1).sort_values(ascending=False).index]
        elif sort == "value_asc":
            table = table.loc[table.sum(axis=1).sort_values(ascending=True).index]
        else:
            table = table.sort_index()
        top = chart.get("top")
        if top and len(table) > int(top):
            ranked = table.loc[table.sum(axis=1).sort_values(ascending=False).index]
            keep, rest = ranked.iloc[:int(top)].copy(), ranked.iloc[int(top):]
            if kind == "donut" and agg in ("sum", "count"):
                keep.loc["Other"] = rest.sum()  # the rest of the whole, so the donut still adds up
                table = keep
            else:
                table = keep if sort == "value_desc" else table.loc[[i for i in table.index if i in keep.index]]
        out["labels"] = [str(i) for i in table.index]
        out["series"] = [{"name": str(c), "values": [None if pd.isna(v) else float(v) for v in table[c]]}
                         for c in table.columns]
        what = ("count of rows" if agg == "count" else out["ratio"] + " (sum of " + ys[0] + " / sum of " + per + ")"
                if out.get("ratio") else f"{agg} of {', '.join(ys)}")
        out["source"] = f"{file}: {what} by {x}" + (f" and {group}" if group else "") + (f" per {period}" if period else "")
    else:
        if kind == "surface3d":
            zm = chart.get("z_matrix") or []
            out["z"] = [_numbers(row, "z_matrix") for row in zm]
            if not out["z"] or len({len(r) for r in out["z"]}) != 1:
                raise ValueError("z_matrix must be a list of equal-length rows of numbers")
            out["labels"] = [str(v) for v in (chart.get("labels") or range(1, len(out["z"][0]) + 1))]
            out["ylabels"] = [str(v) for v in range(1, len(out["z"]) + 1)]
            out["axis"] = (chart.get("x_title") or "x", chart.get("y_title") or "y", chart.get("z_title") or "z")
            return out
        if kind == "scatter3d":
            for s in chart.get("series") or []:
                pts = s.get("points") or []
                out["points"].append({"name": str(s.get("name") or ""),
                                      "x": _numbers([p[0] for p in pts], "point x"),
                                      "y": _numbers([p[1] for p in pts], "point y"),
                                      "z": _numbers([p[2] for p in pts], "point z")})
            if not out["points"]:
                raise ValueError("scatter3d typed data needs series with points [[x, y, z], ...]")
            out["axis"] = (chart.get("x_title") or "x", chart.get("y_title") or "y", chart.get("z_title") or "z")
            return out
        labels = [str(v) for v in (chart.get("labels") or [])]
        series = chart.get("series") or []
        if not labels or not series:
            raise ValueError("a chart needs either file and columns, or labels and series typed from the user's figures")
        for s in series:
            vals = _numbers(s.get("values") or [], f"series {s.get('name', '')}")
            if len(vals) != len(labels):
                raise ValueError(f"series {s.get('name', '')} has {len(vals)} values for {len(labels)} labels")
            out["series"].append({"name": str(s.get("name") or ""), "values": vals})
        out["labels"] = labels
        out["source"] = "figures typed into the chart"
    limits = {"bar": 20, "bar_horizontal": 20, "line": 60, "donut": 7}
    if len(out["labels"]) > limits[kind]:
        raise ValueError(f"{len(out['labels'])} labels is too many for a {kind} chart (maximum {limits[kind]}); "
                         "use top, a period, or a different chart")
    if len(out["series"]) > 6:
        raise ValueError(f"{len(out['series'])} series is too many (maximum 6); filter the data or use top")
    if kind == "donut" and len(out["series"]) != 1:
        raise ValueError("a donut shows one series only (parts of one whole)")
    if kind == "donut" and any(v is not None and v < 0 for v in out["series"][0]["values"]):
        raise ValueError("a donut cannot show negative values")
    return out


def data_facts(data):
    # Every figure the deck may quote: the values, each one's share of its series total, totals, and the change
    # from first to last. The agent quotes only these; the app checks the slide text against them.
    facts, lines = [], []
    for label in data.get("labels") or []:  # numeric labels (discount 0.3, year 2016) may be quoted too
        try:
            facts.append(float(str(label).replace(",", "")))
        except ValueError:
            pass
    for s in data["series"]:
        known = [v for v in s["values"] if v is not None]
        if not known:
            continue
        total = sum(known)
        if data.get("ratio"):  # percentages: no total, no shares (adding margins means nothing)
            facts += known + [max(known), min(known)]
            pairs = [f"{l} no data" if v is None else f"{l} {v:.1f}%" for l, v in zip(data["labels"], s["values"])]
            lines.append(f"{s['name'] or data['ratio']}: " + "; ".join(pairs[:25]) + ". These are percentages "
                         "worked out by the app; quote them as written (rounded to whole or one decimal).")
            continue
        facts += known + [total, max(known), min(known)]
        # a share of the total only means something when nothing is negative (losses make shares pass 100%)
        shares_ok = bool(total) and min(known) >= 0
        facts += [v / total * 100 for v in known] if shares_ok else []
        pairs = [f"{l} no data" if v is None else f"{l} {v:,.2f}" + (f" ({v / total * 100:.1f}%)" if shares_ok else "")
                 for l, v in zip(data["labels"], s["values"])]
        vals = known
        line = (f"{s['name'] or 'values'}: " + "; ".join(pairs[:25]) + (" ..." if len(pairs) > 25 else "")
                + f". Total {total:,.2f}.")
        if data["kind"] == "line" and len(vals) > 1:
            first_i = next(i for i, v in enumerate(s["values"]) if v is not None)
            last_i = max(i for i, v in enumerate(s["values"]) if v is not None)
            change = vals[-1] - vals[0]
            facts.append(change)
            line += f" Change {data['labels'][first_i]} to {data['labels'][last_i]}: {change:+,.2f}"
            if vals[0]:
                pct = change / abs(vals[0]) * 100
                facts.append(pct)
                line += f" ({pct:+.1f}%)"
            line += "."
        lines.append(line)
    if data["series"] and len(data["series"]) > 1 and not data.get("ratio"):
        for i, label in enumerate(data["labels"]):
            facts.append(sum(s["values"][i] for s in data["series"] if s["values"][i] is not None))
    for p in data.get("points") or []:
        if data.get("aggregated"):  # totals are figures the slides may quote
            facts += p["x"] + p["y"] + p["z"]
            pts = "; ".join(f"({a:,.2f}, {b:,.2f}, {c:,.2f})" for a, b, c in list(zip(p["x"], p["y"], p["z"]))[:15])
            lines.append(f"{p['name'] or 'points'} ({data['aggregated']} as x, y, z): {pts}"
                         + (" ..." if len(p["x"]) > 15 else ""))
        else:  # single points of a 3D cloud are not figures to quote, so they are not added to the facts
            lines.append(f"{p['name'] or 'points'}: {len(p['x'])} points")
    if data.get("z"):
        flat = [v for row in data["z"] for v in row if v is not None]
        facts += flat[:2000]
        if flat:
            lines.append(f"surface: {len(data['z'])} x {len(data['z'][0])} grid, from {min(flat):,.2f} to {max(flat):,.2f}")
    return facts, lines


# ---------- chart pictures ----------

def _mix(a, b, t):
    ra, rb = pc.hex2srgb(a), pc.hex2srgb(b)
    return "#" + "".join(f"{round((x + (y - x) * t) * 255):02x}" for x, y in zip(ra, rb))


def chart_figure(chart, data, t):
    fmt_pre, fmt_suf = chart.get("prefix") or "", chart.get("suffix") or ""
    if data.get("ratio"):
        fmt_pre, fmt_suf = "", "%"  # a ratio is shown as a percentage, never as money
    font = dict(family=FONT + ", Arial, sans-serif", size=24, color=t["ink2"])
    fig = go.Figure()
    kind = data["kind"]
    single = len(data["series"]) == 1
    if kind in ("bar", "bar_horizontal"):
        horizontal = kind == "bar_horizontal"
        labels = list(reversed(data["labels"])) if horizontal else data["labels"]
        for i, s in enumerate(data["series"]):
            vals = list(reversed(s["values"])) if horizontal else s["values"]
            show_text = single and len(labels) <= 12
            colour = t["series"][i % 6]
            if single and any(v is not None and v < 0 for v in vals):
                # gains and losses: losses take the second chart colour, so the split reads at a glance
                colour = [t["series"][1] if v is not None and v < 0 else t["series"][0] for v in vals]
            fig.add_bar(x=vals if horizontal else labels, y=labels if horizontal else vals, name=s["name"],
                        orientation="h" if horizontal else "v", marker_color=colour,
                        marker_cornerradius=6, marker_line_width=0,
                        text=["" if v is None else f"{fmt_pre}{v:,.0f}{fmt_suf}" if abs(v) >= 100
                              else f"{fmt_pre}{v:,.1f}{fmt_suf}" for v in vals] if show_text else None,
                        textposition="outside", textfont=dict(color=t["ink2"], size=22), cliponaxis=False)
        fig.update_layout(barmode="group", bargap=0.35, bargroupgap=0.08)
    elif kind == "line":
        for i, s in enumerate(data["series"]):
            fig.add_scatter(x=data["labels"], y=s["values"], name=s["name"], mode="lines+markers"
                            if len(data["labels"]) <= 24 else "lines", line=dict(width=4, color=t["series"][i % 6]),
                            marker=dict(size=11, color=t["series"][i % 6], line=dict(color=t["card"], width=2)))
    elif kind == "donut":
        fig.add_pie(labels=data["labels"], values=data["series"][0]["values"], hole=0.58, sort=False,
                    direction="clockwise", marker=dict(colors=t["series"] + [t["muted"]],
                                                       line=dict(color=t["card"], width=4)),
                    textinfo="label+percent", textposition="outside", textfont=dict(size=22, color=t["ink2"]),
                    showlegend=False)
    elif kind == "scatter3d":
        joined = bool(data.get("aggregated"))  # totals: each group's points joined in order of x, like a 3D line
        for i, p in enumerate(data["points"]):
            few = sum(len(q["x"]) for q in data["points"]) <= 150
            colour = t["series"][i % 6]
            pts = sorted(zip(p["x"], p["y"], p["z"])) if joined else list(zip(p["x"], p["y"], p["z"]))
            xs, ys, zs = (list(v) for v in zip(*pts)) if pts else ([], [], [])
            # the group's name sits at the end of its line, so no one has to match colours to the legend
            # no names written inside the 3D scene: tested, they overlap and get cut off as the chart turns.
            # The joined lines and the legend tell the groups apart; the 2D chart before it carries the proof.
            fig.add_scatter3d(x=xs, y=ys, z=zs, name=p["name"],
                              mode="lines+markers" if joined else "markers",
                              line=dict(color=colour, width=7) if joined else None,
                              marker=dict(size=9 if joined else (11 if few else 6), color=colour, opacity=0.95,
                                          line=dict(color=t["card"], width=0.5)))
    elif kind == "surface3d":
        # sequential: one hue, low values close to the background, high values stand out (lighter on dark themes)
        far = "#ffffff" if t["dark"] else "#000000"
        scale = [[0, _mix(t["card"], t["accent"], 0.25)], [0.5, t["accent"]], [1, _mix(t["accent"], far, 0.45)]]
        fig.add_surface(z=data["z"], x=data["labels"], y=data["ylabels"], colorscale=scale, showscale=False)
    axis = dict(showgrid=False, linecolor=t["axis"], tickfont=dict(color=t["muted"], size=22),
                title_font=dict(color=t["ink2"], size=22), zeroline=False, automargin=True)
    vaxis = dict(gridcolor=t["grid"], tickfont=dict(color=t["muted"], size=22), zerolinecolor=t["axis"],
                 title_font=dict(color=t["ink2"], size=22), tickprefix=fmt_pre, ticksuffix=fmt_suf,
                 separatethousands=True, automargin=True)
    fig.update_layout(paper_bgcolor=t["card"], plot_bgcolor=t["card"], font=font, colorway=t["series"],
                      # generous fixed margins: picture export does not always grow them for long tick labels
                      margin=dict(l=280 if kind == "bar_horizontal" else 130, r=50,
                                  t=80 if len(data["series"]) > 1 or data["points"] else 50,
                                  b=110 if chart.get("x_title") else 80),
                      showlegend=(len(data["series"]) > 1 or len(data["points"]) > 1),
                      legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="left", x=0,
                                  font=dict(color=t["ink2"], size=22)))
    if kind in ("bar", "line"):
        fig.update_xaxes(**axis, title_text=chart.get("x_title") or None, type="category")
        fig.update_yaxes(**vaxis, title_text=chart.get("y_title") or None)
    elif kind == "bar_horizontal":
        labels = list(reversed(data["labels"]))
        many = len(labels) > 10
        fig.update_yaxes(**{**axis, "tickfont": dict(color=t["muted"], size=17 if many else 22)},
                         title_text=chart.get("y_title") or None, type="category",
                         tickmode="array", tickvals=labels)  # every label shown, never every other one
        fig.update_xaxes(**vaxis, title_text=chart.get("x_title") or None)
    elif kind in ("scatter3d", "surface3d"):
        names = data.get("axis") or ("x", "y", "z")
        # few, short tick labels: rotated 3D text turns to scribble when there are many
        ax3 = dict(backgroundcolor=t["card"], gridcolor=t["grid"], zerolinecolor=t["axis"], showbackground=True,
                   nticks=4, tickfont=dict(color=t["muted"], size=15),
                   title_font=dict(color=t["ink2"], size=19))
        fig.update_layout(scene=dict(xaxis=dict(**ax3, title_text=chart.get("x_title") or names[0]),
                                     yaxis=dict(**ax3, title_text=chart.get("y_title") or names[1]),
                                     zaxis=dict(**ax3, title_text=chart.get("z_title") or names[2]),
                                     domain=dict(x=[0, 1], y=[0, 1]), aspectmode="manual",
                                     aspectratio=dict(x=1.6, y=1.2, z=0.85),
                                     camera=dict(eye=dict(x=1.35, y=1.4, z=0.8), center=dict(x=0, y=0, z=-0.3))),
                          margin=dict(l=0, r=0, t=60 if len(data["points"]) > 1 else 0, b=0))
    return fig


def chart_png(chart, data, t, w_in, h_in):
    return chart_figure(chart, data, t).to_image(format="png", width=int(w_in * 120), height=int(h_in * 120), scale=2)


SPINS = ("sway", "turn")
_EYE_R, _EYE_A, _EYE_Z = math.hypot(1.35, 1.4), math.atan2(1.4, 1.35), 0.8  # the static 3D view
_CENTER = {"x": 0, "y": 0, "z": -0.3}  # aim a little low, so the chart sits higher in the card
_SPIN_R = _EYE_R * 1.1  # a moving chart sits a little further back, so no angle cuts off a label


def _angles(spin):
    # Camera angles around the chart, and the time per frame in milliseconds
    if spin == "turn":
        return [_EYE_A + 2 * math.pi * k / 16 for k in range(16)], 160
    # 25 degrees each way: enough to show depth, small enough that labels stay readable
    return [_EYE_A + math.radians(25) * math.sin(2 * math.pi * k / 16) for k in range(16)], 140


def _views_in_one_picture(fig, unique, width, height, band):
    # Draws every camera angle as its own copy of the 3D scene in ONE picture, then cuts it into frames.
    # Each picture costs about 2 seconds to start on this PC, so one picture for all angles is much quicker.
    cols = 4
    rows = math.ceil(len(unique) / cols)
    scene = fig.layout.scene.to_plotly_json()
    grid = go.Figure()
    for k, a in enumerate(unique):
        r, c = divmod(k, cols)
        name = "scene" if k == 0 else f"scene{k + 1}"
        for tr in fig.data:
            grid.add_trace(tr.to_plotly_json() | {"scene": name, "showlegend": False})
        top = 1 - r / rows - (band / height) / rows
        grid.layout[name] = {**scene, "domain": {"x": [c / cols, (c + 1) / cols], "y": [1 - (r + 1) / rows, top]},
                             "camera": {"eye": {"x": _SPIN_R * math.cos(a), "y": _SPIN_R * math.sin(a), "z": _EYE_Z},
                                        "center": _CENTER}}
    grid.update_layout(paper_bgcolor=fig.layout.paper_bgcolor, margin=dict(l=0, r=0, t=0, b=0), showlegend=False)
    from PIL import Image
    big = Image.open(io.BytesIO(grid.to_image(format="png", width=width * cols, height=height * rows, scale=1)))
    big = big.convert("RGB")
    out = {}
    for k, a in enumerate(unique):
        r, c = divmod(k, cols)
        out[a] = big.crop((c * width, r * height, (c + 1) * width, (r + 1) * height))
    return out


def chart_gif(chart, data, t, w_in, h_in):
    # A 3D chart that moves by itself in the slideshow: an animated GIF of the same chart seen from a camera
    # moving around it. sway: about 25 degrees each way and back; turn: a full circle. The first frame is the
    # static view, so the PDF and the slide preview show the normal picture.
    import warnings
    from PIL import Image
    fig = chart_figure(chart, data, t)
    angles, delay = _angles(chart.get("spin"))
    angles = [round(a, 5) for a in angles]
    unique = list(dict.fromkeys(angles))  # a sway passes each angle twice: draw it once
    width, height = int(w_in * 100), int(h_in * 100)
    has_legend = len(data.get("points") or []) > 1
    band = 60 if has_legend else 0
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        try:
            views = _views_in_one_picture(fig, unique, width, height, band)
            if has_legend:  # the legend is drawn once and laid over the top of every frame
                still = Image.open(io.BytesIO(fig.to_image(format="png", width=width, height=height, scale=1)))
                strip = still.convert("RGB").crop((0, 0, width, band))
                for v in views.values():
                    v.paste(strip, (0, 0))
        except Exception:
            views = {}  # fall back to one picture per angle (slower, same result)
            for a in unique:
                fig.update_layout(scene_camera=dict(eye=dict(x=_SPIN_R * math.cos(a), y=_SPIN_R * math.sin(a),
                                                             z=_EYE_Z), center=_CENTER))
                views[a] = Image.open(io.BytesIO(fig.to_image(format="png", width=width, height=height,
                                                              scale=1))).convert("RGB")
    frames = [views[a] for a in angles]
    first = frames[0].quantize(colors=192, method=Image.Quantize.MEDIANCUT)
    pal = [first] + [f.quantize(palette=first) for f in frames[1:]]  # one shared palette: no colour flicker
    buffer = io.BytesIO()
    pal[0].save(buffer, format="GIF", save_all=True, append_images=pal[1:], duration=delay, loop=0, optimize=True,
                disposal=1)
    return buffer.getvalue()


# ---------- slide building blocks ----------

def _rgb(c):
    return RGBColor.from_string(c.lstrip("#").upper())


def _name(shape, name):
    shape._element.xpath("./*[1]/p:cNvPr")[0].set("name", name)
    return shape


def _rect(slide, x, y, w, h, fill, line=None, rounded=False, name=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE,
                               Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        s.adjustments[0] = 0.06
    s.fill.solid()
    s.fill.fore_color.rgb = _rgb(fill)
    if line:
        s.line.color.rgb = _rgb(line)
        s.line.width = Pt(1)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    if name:
        _name(s, name)
    return s


def _fit(texts, w_in, h_in, start, minimum, gap_pt=8):
    # Largest font size (pt) at which the texts are estimated to fit the box; also says if even the smallest fails
    for size in range(start, minimum - 1, -1):
        per_line = max(1.0, w_in * 72 / (size * 0.53))
        lines = sum(max(1, math.ceil(len(t) / per_line)) for t in texts)
        if lines * size * 1.22 / 72 + len(texts) * gap_pt / 72 <= h_in:
            return size, True
    return minimum, False


def _title_lines(title):
    # How many lines a content-slide title takes at the size the frame will use
    if not title:
        return 0
    size, _ = _fit([title], TITLE_W, 1.1, 30, 22, gap_pt=0)
    return max(1, math.ceil(len(title) / max(1.0, TITLE_W * 72 / (size * 0.53))))


def _points_height(texts, w_in, size, gap_pt=10):
    # Estimated height in inches of these texts at this size (same estimate as _fit)
    per_line = max(1.0, w_in * 72 / (size * 0.53))
    lines = sum(max(1, math.ceil(len(t) / per_line)) for t in texts)
    return lines * size * 1.22 / 72 + len(texts) * gap_pt / 72


def _text(slide, x, y, w, h, paras, size, color, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
          italic=False, name=None, bullet=None, gap=8):
    # paras: list of strings, or of (text, overrides) pairs
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    for i, item in enumerate(paras):
        text, o = (item, {}) if isinstance(item, str) else item
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(gap)
        r = p.add_run()
        r.text = text
        f = r.font
        f.name = FONT
        f.size = Pt(o.get("size", size))
        f.bold = o.get("bold", bold)
        f.italic = italic
        f.color.rgb = _rgb(o.get("color", color))
        if bullet:
            ppr = p._p.get_or_add_pPr()
            ppr.set("marL", str(int(Inches(0.38))))
            ppr.set("indent", str(-int(Inches(0.38))))
            ns = "http://schemas.openxmlformats.org/drawingml/2006/main"
            clr = etree.SubElement(ppr, f"{{{ns}}}buClr")
            etree.SubElement(clr, f"{{{ns}}}srgbClr").set("val", bullet.lstrip("#").upper())
            etree.SubElement(ppr, f"{{{ns}}}buSzPct").set("val", "80000")
            etree.SubElement(ppr, f"{{{ns}}}buFont").set("typeface", "Arial")
            etree.SubElement(ppr, f"{{{ns}}}buChar").set("char", "■")
    if name:
        _name(box, name)
    return box


def _transition(slide, kind):
    if kind == "none":
        return
    p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    if kind == "fade":
        xml = f'<p:transition xmlns:p="{p}" spd="med"><p:fade/></p:transition>'
    else:  # morph: shapes with the same name glide between slides; older PowerPoint falls back to a fade
        xml = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
               '<mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">'
               f'<p:transition xmlns:p="{p}" spd="slow"><p159:morph option="byObject"/></p:transition></mc:Choice>'
               f'<mc:Fallback><p:transition xmlns:p="{p}" spd="slow"><p:fade/></p:transition></mc:Fallback>'
               '</mc:AlternateContent>')
    slide._element.append(etree.fromstring(xml))


class _Deck:
    def __init__(self, spec, theme):
        self.spec, self.t = spec, theme
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(W), Inches(H)
        self.fit_problems = []
        self.number = 0

    def new(self, background=None):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[6])
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = _rgb(background or self.t["page"])
        self.number += 1
        return s

    def frame(self, slide, spec):
        # Accent bar, takeaway title, optional subtitle, footer and slide number. Returns the content top.
        t = self.t
        top = TOP
        if spec.get("title"):
            _rect(slide, LEFT, 0.55, 0.09, 0.78, t["accent"], name="!!Accent")
            size, ok = _fit([spec["title"]], TITLE_W, 1.1, 30, 22, gap_pt=0)
            if not ok:
                self.fit_problems.append(f"slide {self.number}: the title is too long to fit; shorten it")
            _text(slide, LEFT + 0.25, 0.38, RIGHT - LEFT - 0.25, 1.12, [spec["title"]], size, t["ink"], bold=True,
                  anchor=MSO_ANCHOR.MIDDLE, name="!!Title", gap=0)
            if _title_lines(spec["title"]) > 1:
                top += 0.25  # a two-line title gets more room before the content
        if spec.get("subtitle"):
            _text(slide, LEFT + 0.25, top - 0.25, RIGHT - LEFT - 0.25, 0.45, [spec["subtitle"]], 16, t["muted"],
                  gap=0)
            top += 0.3
        footer = self.spec.get("footer")
        if footer:
            _text(slide, LEFT, 6.98, 9, 0.35, [footer], 11, t["muted"], gap=0, name="!!Footer")
        _text(slide, RIGHT - 1.2, 6.98, 1.2, 0.35, [str(self.number)], 11, t["muted"], align=PP_ALIGN.RIGHT, gap=0,
              name="!!Number")
        return top

    def card(self, slide, x, y, w, h):
        return _rect(slide, x, y, w, h, self.t["card"], line=self.t["border"], rounded=True)

    def points(self, slide, x, y, w, h, points, start=22, minimum=15):
        if not points:
            return
        size, ok = _fit(points, w - 0.45, h, start, minimum, gap_pt=10)
        if not ok:
            self.fit_problems.append(f"slide {self.number}: the points do not fit; cut words or points")
        _text(slide, x, y, w, h, points, size, self.t["ink2"], bullet=self.t["accent"], gap=10)

    def picture(self, slide, png, x, y, w, h):
        from PIL import Image
        img = Image.open(io.BytesIO(png))
        ratio = img.width / img.height
        pw, ph = (w, w / ratio) if w / ratio <= h else (h * ratio, h)
        slide.shapes.add_picture(io.BytesIO(png), Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw),
                                 Inches(ph))


def _source_line(deck, slide, data):
    if data and data["source"]:
        _text(slide, LEFT, 6.62, RIGHT - LEFT, 0.32, ["Source: " + data["source"]], 11, deck.t["muted"], gap=0)


def build_slide(deck, s, datasets):
    t, kind = deck.t, s["layout"]
    if kind in ("title", "closing"):
        slide = deck.new()
        _rect(slide, 0, 0, 0.35, H, t["accent"], name="!!Accent")
        _rect(slide, 0.35, 0, 0.08, H, t["accent2"])
        size, ok = _fit([s["title"]], 11.2, 2.0, 44, 30, gap_pt=0)
        if not ok:
            deck.fit_problems.append(f"slide {deck.number}: the title is too long to fit; shorten it")
        _text(slide, 1.1, 1.5, 11.2, 2.1, [s["title"]], size, t["ink"], bold=True, anchor=MSO_ANCHOR.BOTTOM,
              name="!!Title", gap=0)
        y = 3.8
        if s.get("subtitle"):
            _text(slide, 1.1, y, 11.2, 0.9, [s["subtitle"]], 22, t["ink2"], gap=0)
            y += 1.0
        if kind == "closing" and s.get("points"):
            deck.points(slide, 1.1, y, 11.2, 6.4 - y, s["points"], start=20, minimum=15)
        byline = [v for v in (s.get("presenter"), s.get("date")) if v]
        if byline:
            _text(slide, 1.1, 6.4, 11.2, 0.5, ["  ·  ".join(byline)], 16, t["muted"], gap=0)
        return slide
    if kind == "section":
        slide = deck.new(background=t["accent"])
        _rect(slide, LEFT, 3.0, 1.2, 0.08, t["on_accent"], name="!!Accent")
        _text(slide, LEFT, 3.25, 11.5, 1.6, [s["title"]], 40, t["on_accent"], bold=True, name="!!Title", gap=0)
        if s.get("subtitle"):
            _text(slide, LEFT, 4.85, 11.5, 0.8, [s["subtitle"]], 20, t["on_accent"], gap=0)
        return slide
    slide = deck.new()
    top = deck.frame(slide, s)
    height = BOTTOM - top
    if kind == "points":
        start = 26 if len(s["points"]) <= 3 else 24
        w = RIGHT - LEFT - 0.6
        size, _ = _fit(s["points"], w - 0.45, height - 0.1, start, 15, gap_pt=14)
        need = _points_height(s["points"], w - 0.45, size, gap_pt=14) + 0.2
        # a short list sits a little above the middle of the space instead of leaving the bottom half empty
        y = top + 0.1 + max(0.0, (height - 0.1 - need) * 0.4)
        _text(slide, LEFT + 0.25, y, w, need + 0.3, s["points"], size, t["ink2"], bullet=t["accent"], gap=14)
    elif kind == "big_numbers":
        items = s["numbers"]
        n = len(items)
        gap = 0.3
        w = (RIGHT - LEFT - gap * (n - 1)) / n
        ch = 2.75 if any(item.get("note") for item in items) else 2.2  # only as tall as the content
        y = top + 0.15
        for i, item in enumerate(items):
            x = LEFT + i * (w + gap)
            deck.card(slide, x, y, w, ch)
            vs, ok = _fit([item["value"]], w - 0.4, 1.1, 54 if n <= 2 else 44, 26, gap_pt=0)
            if not ok:
                deck.fit_problems.append(f"slide {deck.number}: the number '{item['value']}' is too long")
            _text(slide, x + 0.25, y + 0.3, w - 0.5, 1.15, [item["value"]], vs, t["accent_text"], bold=True,
                  anchor=MSO_ANCHOR.BOTTOM, gap=0)
            _text(slide, x + 0.25, y + 1.5, w - 0.5, 0.6, [item["label"]], 17, t["ink"], bold=True, gap=0)
            if item.get("note"):
                _text(slide, x + 0.25, y + 2.05, w - 0.5, ch - 2.15, [item["note"]], 13, t["muted"], gap=0)
        if s.get("points"):
            deck.points(slide, LEFT + 0.25, y + ch + 0.3, RIGHT - LEFT - 0.6, BOTTOM - (y + ch + 0.3), s["points"],
                        start=18, minimum=14)
    elif kind in ("chart", "chart_points"):
        data = datasets[id(s)]
        w = RIGHT - LEFT if kind == "chart" else 7.7
        ch_h = height - 0.35
        deck.card(slide, LEFT, top, w, ch_h)
        if s["chart"].get("spin") in SPINS:
            png = chart_gif(s["chart"], data, t, w - 0.3, ch_h - 0.3)
        else:
            png = chart_png(s["chart"], data, t, w - 0.3, ch_h - 0.3)
        deck.picture(slide, png, LEFT + 0.15, top + 0.15, w - 0.3, ch_h - 0.3)
        _source_line(deck, slide, data)
        if kind == "chart_points":
            deck.points(slide, LEFT + w + 0.35, top + 0.1, RIGHT - (LEFT + w + 0.35), ch_h - 0.1, s["points"],
                        start=20, minimum=14)
    elif kind == "comparison":
        gap = 0.4
        w = (RIGHT - LEFT - gap) / 2
        # cards as tall as the longer side needs (not the whole slide), so short lists do not float in space
        need = max(_points_height(side["points"], w - 1.05, 19) for side in (s["left"], s["right"]))
        ch = min(height - 0.1, max(2.6, 1.45 + need + 0.35))
        for i, side in enumerate((s["left"], s["right"])):
            x = LEFT + i * (w + gap)
            deck.card(slide, x, top, w, ch)
            _rect(slide, x + 0.3, top + 0.32, 0.9, 0.08, t["accent"] if i == 0 else t["accent2"])
            _text(slide, x + 0.3, top + 0.5, w - 0.6, 0.6, [side["heading"]], 22, t["ink"], bold=True, gap=0)
            deck.points(slide, x + 0.3, top + 1.2, w - 0.6, ch - 1.4, side["points"], start=19, minimum=14)
    elif kind == "steps":
        items = s["steps"]
        n = len(items)
        gap = 0.25
        w = (RIGHT - LEFT - gap * (n - 1)) / n
        need = max(_points_height([x.get("text") or ""], w - 0.5, 16, gap_pt=0) for x in items)
        ch = min(height - 0.2, max(3.0, 2.15 + need + 0.4))
        for i, step in enumerate(items):
            x = LEFT + i * (w + gap)
            deck.card(slide, x, top + 0.1, w, ch)
            circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x + 0.25), Inches(top + 0.35), Inches(0.62),
                                            Inches(0.62))
            circle.fill.solid()
            circle.fill.fore_color.rgb = _rgb(t["accent"])
            circle.line.fill.background()
            circle.shadow.inherit = False
            tf = circle.text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(i + 1)
            r.font.size, r.font.bold, r.font.name = Pt(20), True, FONT
            r.font.color.rgb = _rgb(t["on_accent"])
            hs, _ = _fit([step["heading"]], w - 0.5, 0.95, 19, 14, gap_pt=0)
            _text(slide, x + 0.25, top + 1.15, w - 0.5, 0.95, [step["heading"]], hs, t["ink"], bold=True, gap=0)
            if step.get("text"):
                ts, ok = _fit([step["text"]], w - 0.5, ch - 2.2, 16, 12, gap_pt=0)
                if not ok:
                    deck.fit_problems.append(f"slide {deck.number}: step {i + 1} text is too long")
                _text(slide, x + 0.25, top + 2.15, w - 0.5, ch - 2.2, [step["text"]], ts, t["ink2"], gap=0)
    elif kind == "quote":
        qs, ok = _fit([s["quote"]], RIGHT - LEFT - 1.8, height - 1.4, 34, 20, gap_pt=0)
        if not ok:
            deck.fit_problems.append(f"slide {deck.number}: the quote is too long")
        qh = _points_height([s["quote"]], RIGHT - LEFT - 1.8, qs, gap_pt=0)
        qy = top + (height - 0.9 - qh) / 2  # centred in the space above the attribution
        _text(slide, LEFT + 0.2, qy - 0.55, 1.5, 1.4, ["“"], 110, t["accent_text"], bold=True, gap=0)
        _text(slide, LEFT + 1.4, qy, RIGHT - LEFT - 1.8, qh + 0.3, [s["quote"]], qs, t["ink"], italic=True, gap=0)
        if s.get("quote_by"):
            _text(slide, LEFT + 1.4, qy + qh + 0.35, RIGHT - LEFT - 1.8, 0.5, ["— " + s["quote_by"]], 18,
                  t["muted"], gap=0)
    elif kind == "table":
        cols, rows = s["table"]["columns"], s["table"]["rows"]
        row_h = min(0.6, (height - 0.2) / (len(rows) + 1))
        shape = slide.shapes.add_table(len(rows) + 1, len(cols), Inches(LEFT), Inches(top + 0.1),
                                       Inches(RIGHT - LEFT), Inches(row_h * (len(rows) + 1)))
        table = shape.table
        numeric = [all(re.fullmatch(r"[\s\-+$€£%A-Z]*[\d,.]+[\s%kKmMbn]*", str(r[c]) if c < len(r) else "")
                       for r in rows) for c in range(len(cols))]
        for c, name in enumerate(cols):
            cell = table.cell(0, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb(t["accent"])
            _cell(cell, name, 15, t["on_accent"], True, PP_ALIGN.RIGHT if numeric[c] else PP_ALIGN.LEFT)
        for r, row in enumerate(rows, 1):
            for c in range(len(cols)):
                cell = table.cell(r, c)
                cell.fill.solid()
                cell.fill.fore_color.rgb = _rgb(t["card"] if r % 2 else t["page"])
                _cell(cell, str(row[c]) if c < len(row) else "", 14, t["ink2"], False,
                      PP_ALIGN.RIGHT if numeric[c] else PP_ALIGN.LEFT)
    elif kind == "image":
        path = os.path.join(FILES_FOLDER, s["image"])
        with open(path, "rb") as f:
            png = f.read()
        cap = 0.45 if s.get("caption") else 0
        deck.picture(slide, png, LEFT, top, RIGHT - LEFT, height - cap)
        if cap:
            _text(slide, LEFT, BOTTOM - 0.4, RIGHT - LEFT, 0.4, [s["caption"]], 13, t["muted"],
                  align=PP_ALIGN.CENTER, gap=0)
    return slide


def _cell(cell, text, size, color, bold, align):
    cell.margin_left = cell.margin_right = Inches(0.12)
    p = cell.text_frame.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size, r.font.bold, r.font.name = Pt(size), bold, FONT
    r.font.color.rgb = _rgb(color)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE


def build_deck(spec):
    # Returns (pptx bytes, fit problems)
    theme, _ = resolve_theme(spec["theme"], spec["brand_colours"], spec["brand_base"])
    deck = _Deck(spec, theme)
    datasets = {id(s): chart_data(s["chart"]) for s in spec["slides"] if s.get("chart")}
    for s in spec["slides"]:
        slide = build_slide(deck, s, datasets)
        if s.get("notes"):
            slide.notes_slide.notes_text_frame.text = s["notes"]
        if deck.number > 1:
            _transition(slide, spec["transition"])
    buffer = io.BytesIO()
    deck.prs.save(buffer)
    data = buffer.getvalue()
    Presentation(io.BytesIO(data))  # must open again, or the file is not valid
    return data, deck.fit_problems


# ---------- PowerPoint: PDF and slide pictures ----------

def _powerpoint_open():
    # True if PowerPoint is already running (opened by the user). PowerPoint only ever runs one copy, so the
    # agent then shares the user's PowerPoint and must never close it.
    import subprocess
    try:
        out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq POWERPNT.EXE", "/NH"], capture_output=True,
                             text=True, timeout=10, creationflags=0x08000000).stdout
        return "POWERPNT.EXE" in out.upper()
    except Exception:
        return True  # unsure: behave as if it is open, so it is never closed


class PowerPointBusy(Exception):
    pass


def _start_powerpoint():
    # Windows keeps a cache of PowerPoint's programming interface (win32com "gen_py"). If that cache is ever left
    # half-written, every conversion fails with "has no attribute CLSIDToClassMap". It is only a cache: clear it
    # and try once more. (Found 9 December 2026.)
    import shutil
    import win32com
    import win32com.client
    try:
        return win32com.client.DispatchEx("PowerPoint.Application")
    except AttributeError:
        shutil.rmtree(win32com.__gen_path__, ignore_errors=True)
        return win32com.client.DispatchEx("PowerPoint.Application")


def pptx_to_pdf(pptx_path, pdf_path):
    import pythoncom
    import win32com.client
    with _ppt_lock:
        pythoncom.CoInitialize()
        app = None
        was_running = _powerpoint_open()
        users_powerpoint = was_running
        try:
            app = _start_powerpoint()
            if was_running:
                # It is the user's only if it shows on screen or has presentations open; a hidden, empty copy is
                # one the agent started a moment ago that is still closing, and may be closed again.
                try:
                    users_powerpoint = bool(app.Visible) or app.Presentations.Count > 0
                except Exception:
                    users_powerpoint = True  # cannot tell: leave it open
            try:
                pres = app.Presentations.Open(os.path.abspath(pptx_path), True, False, False)  # read-only, no window
            except Exception as e:
                if users_powerpoint:
                    raise PowerPointBusy(
                        "PowerPoint is open on your screen and is busy (often a notice, such as the subscription "
                        "notice, is waiting for a click). Click the notice away or close PowerPoint, then ask again."
                    ) from e
                raise
            try:
                pres.SaveAs(os.path.abspath(pdf_path), 32)  # 32 = PDF
            finally:
                pres.Close()
        finally:
            # Only close PowerPoint if the agent started it; never close the user's own presentations
            if app is not None and not users_powerpoint:
                app.Quit()
            pythoncom.CoUninitialize()


def render(pptx_bytes):
    # Opens the deck in PowerPoint itself (proving it is a valid file) and returns (pdf bytes, slide pngs)
    with tempfile.TemporaryDirectory() as tmp:
        src, pdf = os.path.join(tmp, "deck.pptx"), os.path.join(tmp, "deck.pdf")
        with open(src, "wb") as f:
            f.write(pptx_bytes)
        pptx_to_pdf(src, pdf)
        with open(pdf, "rb") as f:
            pdf_bytes = f.read()
    pngs = []
    with pymupdf.open(stream=pdf_bytes, filetype="pdf") as d:
        for page in d:
            pngs.append(page.get_pixmap(dpi=60).tobytes("png"))
    return pdf_bytes, pngs


# ---------- checks ----------

_NUM_RE = re.compile(r"(?<![\w.])(\d[\d,]*(?:\.\d+)?)\s*(%|percent|k\b|m\b|bn\b|million|billion|thousand)?", re.I)
_MULT = {"k": 1e3, "thousand": 1e3, "m": 1e6, "million": 1e6, "bn": 1e9, "billion": 1e9}


def text_numbers(text):
    for m in _NUM_RE.finditer(text or ""):
        raw = m.group(1).rstrip(".,")
        if not raw or not re.fullmatch(r"\d{1,3}(,\d{3})*(\.\d+)?|\d+(\.\d+)?", raw):
            continue
        value = float(raw.replace(",", ""))
        decimals = len(raw.split(".")[1]) if "." in raw else 0
        suffix = (m.group(2) or "").lower()
        mult = _MULT.get(suffix, 1)
        if not suffix and decimals == 0 and (value <= 10 or 1900 <= value <= 2100):
            continue  # small counts and years are not checked
        yield raw + (m.group(2) or ""), value * mult, 0.5 * 10 ** -decimals * mult


def _evidence_numbers():
    path = os.path.join(FILES_FOLDER, "evidence.md")
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as f:
        return [v for _, v, _ in text_numbers(f.read())]


def slide_texts(s):
    texts = [s.get("title", ""), s.get("subtitle", ""), s.get("quote", ""), s.get("quote_by", ""),
             s.get("caption", ""), s.get("presenter", ""), s.get("date", "")]
    texts += s.get("points") or []
    for n in s.get("numbers") or []:
        texts += [n.get("value", ""), n.get("label", ""), n.get("note", "")]
    for side in (s.get("left"), s.get("right")):
        if side:
            texts += [side.get("heading", "")] + (side.get("points") or [])
    for st_ in s.get("steps") or []:
        texts += [st_.get("heading", ""), st_.get("text", "")]
    if s.get("table"):
        texts += s["table"].get("columns") or []
        texts += [str(c) for row in s["table"].get("rows") or [] for c in row]
    return [str(x) for x in texts if x]


def check_deck(spec):
    problems = []
    if not DECK_NAME_RE.fullmatch(spec["output_name"] or ""):
        problems.append("output_name must be a plain file name ending in .pptx")
    if not spec["audience"]:
        problems.append("audience is required: who will see it and what they care about")
    if not spec["goal"]:
        problems.append("goal is required: what the audience should think or do afterwards")
    if spec["transition"] not in TRANSITIONS:
        problems.append("transition must be none, fade or morph")
    bad = [c for c in spec["brand_colours"] if not _hex(c)]
    if bad:
        problems.append("brand_colours must be hex codes such as #0A6E5C: " + ", ".join(map(str, bad)))
    slides = spec["slides"]
    if not 1 <= len(slides) <= MAX_SLIDES:
        problems.append(f"a deck needs 1 to {MAX_SLIDES} slides")
    if sum(1 for s in slides if (s.get("chart") or {}).get("spin")) > 3:
        problems.append("at most 3 moving 3D charts per deck (each takes 10 to 30 seconds to make)")
    for n, s in enumerate(slides, 1):
        lay = s.get("layout")
        where = f"slide {n}"
        if lay not in LAYOUTS:
            problems.append(f"{where}: layout must be one of " + ", ".join(LAYOUTS))
            continue
        if not s.get("title") and lay != "quote":
            problems.append(f"{where}: title is required")
        if len(s.get("title", "")) > 110:
            problems.append(f"{where}: title is over 110 characters; a takeaway title is one short sentence")
        pts = s.get("points") or []
        if len(pts) > 5:
            problems.append(f"{where}: {len(pts)} points; use 5 at most (one idea per slide; detail goes in notes)")
        if any(len(p) > 160 for p in pts):
            problems.append(f"{where}: a point is over 160 characters; keep each to one short line of thought")
        need = {"points": "points", "chart": "chart", "chart_points": "chart", "big_numbers": "numbers",
                "comparison": "left", "steps": "steps", "quote": "quote", "table": "table", "image": "image"}
        if lay in need and not s.get(need[lay]):
            problems.append(f"{where}: layout {lay} needs {need[lay]}")
        if lay == "chart_points" and not pts:
            problems.append(f"{where}: chart_points needs points beside the chart")
        if lay == "big_numbers" and not 1 <= len(s.get("numbers") or []) <= 4:
            problems.append(f"{where}: big_numbers takes 1 to 4 numbers")
        if lay == "comparison" and not (s.get("left") and s.get("right")):
            problems.append(f"{where}: comparison needs left and right")
        if lay == "steps" and not 2 <= len(s.get("steps") or []) <= 6:
            problems.append(f"{where}: steps takes 2 to 6 steps")
        if lay == "table" and s.get("table"):
            cols, rows = s["table"].get("columns") or [], s["table"].get("rows") or []
            if not cols or not rows or len(cols) > 6 or len(rows) > 8:
                problems.append(f"{where}: a table needs 1 to 6 columns and 1 to 8 rows; put the rest in an appendix")
        if lay == "image" and s.get("image"):
            base = os.path.basename(s["image"])
            if base != s["image"] or not base.lower().endswith((".png", ".jpg", ".jpeg")) \
                    or not os.path.isfile(os.path.join(FILES_FOLDER, base)):
                problems.append(f"{where}: image must be the plain name of a .png or .jpg file in my-files")
        spin = (s.get("chart") or {}).get("spin")
        if spin and (spin not in SPINS or s["chart"].get("type") not in ("scatter3d", "surface3d")):
            problems.append(f"{where}: spin is sway or turn, and only for scatter3d and surface3d charts")
        if s.get("chart"):
            try:
                chart_data(s["chart"])
            except Exception as e:
                problems.append(f"{where} chart: {e}")
        if len(s.get("notes", "")) > 1500:
            problems.append(f"{where}: speaker notes are over 1500 characters")
        texts = slide_texts(s)
        if any("**" in x or x.lstrip().startswith(("#", "•", "- ")) for x in texts):
            problems.append(f"{where}: plain text only, no markdown or bullet characters (bullets are added in code)")
    return problems


def deck_warnings(spec, theme_warnings, fit_problems, facts):
    w = list(theme_warnings) + fit_problems
    allowed = facts + _evidence_numbers()
    unknown = []
    for s in spec["slides"]:
        for text in slide_texts(s):
            for raw, value, prec in text_numbers(text):
                # slide text writes a loss without its minus sign ("a loss of $40,075"), so sizes are compared
                pct = raw.endswith("%") or raw.lower().endswith("percent")
                if not any(abs(value - abs(a)) <= prec + 1e-9
                           # "20%" may be a 0.2 in the data (a discount level written as a percentage)
                           or (pct and abs(value / 100 - abs(a)) <= prec / 100 + 1e-12) for a in allowed):
                    unknown.append(raw)
    if unknown:
        w.append("Numbers on the slides that are not in the chart data or your evidence file. Check each one came "
                 "from you or your documents: " + ", ".join(dict.fromkeys(unknown)))
    holes = [h for s in spec["slides"] for x in slide_texts(s) + [s.get("notes", "")] for h in PLACEHOLDER_RE.findall(x)]
    if holes:
        w.append("Unfilled placeholders: " + ", ".join(dict.fromkeys(holes)))
    labels = [f"{n} ('{s['title']}')" for n, s in enumerate(spec["slides"], 1)
              if s.get("layout") not in ("title", "section", "closing", "quote") and len(s.get("title", "").split()) <= 3]
    if labels:
        w.append("These titles only name a topic. A takeaway title tells the audience what to conclude (for "
                 "example 'Technology brings in a third of sales', not 'Sales'): slide " + ", slide ".join(labels))
    if spec["deck_type"] in ("data", "pitch"):
        unproven = [str(n) for n, s in enumerate(spec["slides"], 1)
                    if n > 2 and s.get("layout") in ("points", "comparison", "steps")
                    and CLAIM_RE.search(" ".join(slide_texts(s)))]
        if unproven:
            w.append("Slide " + ", ".join(unproven) + " makes claims about the data (most, least, lose, grow...) with "
                     "no chart or table on it. The audience will ask how we know: show it as a chart from the file.")
    wrapped = [str(n) for n, s in enumerate(spec["slides"], 1)
               if s.get("layout") not in ("title", "section", "closing", "quote") and _title_lines(s.get("title", "")) > 1]
    if wrapped:
        w.append("The title runs onto two lines on slide " + ", ".join(wrapped) + ". Shorter titles read faster; aim "
                 "for one line (about 55 characters).")
    typed = [n for n, s in enumerate(spec["slides"], 1) if s.get("chart") and not s["chart"].get("file")]
    if typed:
        w.append("Charts on slide " + ", ".join(map(str, typed)) + " use figures typed in, not read from a file. "
                 "Check every value against your source.")
    if any(s.get("chart", {}).get("type") in ("scatter3d", "surface3d") for s in spec["slides"]):
        w.append("3D charts show shape and clusters well but make exact values hard to read. Keep a 2D chart or a "
                 "table for anything the audience must compare precisely.")
    if spec["deck_type"] in ("pitch", "personal") and sum(1 for s in spec["slides"] if s.get("notes")) < len(spec["slides"]) / 2:
        w.append("Most slides have no speaker notes. For a live pitch, notes on what to say help a lot.")
    images = [s["image"] for s in spec["slides"] if s.get("image") and ID_WORDS.search(s["image"])]
    if images:
        w.append("An image looks like an identity document: " + ", ".join(images) + ". Never put ID documents in a deck.")
    moving = [str(n) for n, s in enumerate(spec["slides"], 1) if (s.get("chart") or {}).get("spin")]
    if moving:
        w.append("The 3D chart on slide " + ", ".join(moving) + " moves by itself in the slideshow (an animated "
                 "picture). The previews and the PDF show it standing still.")
    if spec["transition"] == "morph":
        w.append("Morph needs PowerPoint 2019 or Microsoft 365 (older versions show a fade). The PDF shows no motion.")
    if spec["deck_type"] == "personal":
        w.append("Personal deck: every fact about you must match evidence.md. Check dates, titles and figures.")
    w.append("Check every slide before presenting or sending it.")
    return w


def outline(spec):
    out = [f"Audience: {spec['audience']}", f"Goal: {spec['goal']}", ""]
    for n, s in enumerate(spec["slides"], 1):
        out.append(f"{n}. [{s['layout']}] {s.get('title', '')}")
        if s.get("subtitle"):
            out.append("   " + s["subtitle"])
        for x in slide_texts(s)[1:]:
            if x != s.get("subtitle"):
                out.append("   - " + x)
        if s.get("chart"):
            c = s["chart"]
            out.append(f"   Chart: {c.get('type')} from " + (c.get("file") or "typed figures"))
        if s.get("notes"):
            out.append("   Notes: " + s["notes"])
    return "\n".join(out)


# ---------- the tool ----------

def _clean(v):
    return " ".join(str(v or "").split())


def _clean_slide(s):
    s = dict(s or {})
    for k in ("layout", "title", "subtitle", "quote", "quote_by", "caption", "image", "presenter", "date"):
        if k in s:
            s[k] = _clean(s[k])
    s["notes"] = str(s.get("notes") or "").strip()
    s["points"] = [_clean(p) for p in (s.get("points") or []) if _clean(p)]
    if s.get("numbers"):
        s["numbers"] = [{k: _clean(n.get(k)) for k in ("value", "label", "note")} for n in s["numbers"]]
    for side in ("left", "right"):
        if s.get(side):
            s[side] = {"heading": _clean(s[side].get("heading")),
                       "points": [_clean(p) for p in (s[side].get("points") or []) if _clean(p)]}
    if s.get("steps"):
        s["steps"] = [{"heading": _clean(x.get("heading")), "text": _clean(x.get("text"))} for x in s["steps"]]
    return s


def propose_deck(output_name, audience, goal, slides, deck_type="general", theme="light", brand_colours=None,
                 brand_base="", transition="none", footer=""):
    spec = {"output_name": output_name, "audience": _clean(audience), "goal": _clean(goal),
            "deck_type": deck_type if deck_type in ("data", "pitch", "personal", "general") else "general",
            "theme": _clean(theme), "brand_colours": list(brand_colours or []), "brand_base": _clean(brand_base),
            "transition": _clean(transition or "none").lower(), "footer": _clean(footer),
            "slides": [_clean_slide(s) for s in (slides or [])]}
    problems = check_deck(spec)
    if problems:
        return "Not proposed. Fix these and propose again: " + "; ".join(dict.fromkeys(problems))
    theme_dict, theme_warnings = resolve_theme(spec["theme"], spec["brand_colours"], spec["brand_base"])
    facts, fact_lines = [], []
    for n, s in enumerate(spec["slides"], 1):
        if s.get("chart"):
            f, lines = data_facts(chart_data(s["chart"]))
            facts += f
            fact_lines += [f"Slide {n}: " + l for l in lines]
    try:
        pptx_bytes, fit_problems = build_deck(spec)
        pdf_bytes, pngs = render(pptx_bytes)
    except PowerPointBusy as e:
        return ("Not proposed yet: " + str(e) + " Tell the user exactly this in one or two sentences; the deck itself "
                "is fine, so propose it again unchanged once they say PowerPoint is free.")
    except Exception as e:
        return "Not proposed: the deck could not be built or opened in PowerPoint, and nothing was saved. Error: " + str(e)[:600]
    warnings = deck_warnings(spec, theme_warnings, fit_problems, facts)
    pending = [p for p in st.session_state.get("pending_decks", []) if p["spec"]["output_name"] != output_name]
    pending.append({"id": uuid.uuid4().hex, "spec": spec, "pptx": pptx_bytes, "pdf": pdf_bytes, "pngs": pngs,
                    "warnings": warnings, "text": outline(spec), "theme": theme_dict["name"]})
    st.session_state.pending_decks = pending
    text = (f"The deck ({len(pngs)} slides, theme {theme_dict['name']}) was built, opened in PowerPoint and is now "
            "proposed to the user with a picture of every slide. Nothing is saved until they approve. Say it is "
            "proposed, not created.")
    if fact_lines:
        text += ("\n\nChart figures worked out by the app (quote only these, exactly; never calculate):\n"
                 + "\n".join(fact_lines))
    shown = warnings[:-1]
    if shown:
        text += ("\n\nThe user will see these warnings: " + " || ".join(shown) + ". Fix what you can and propose "
                 "again with the same output_name. Never invent a figure or a fact to clear a warning.")
    blocks = [{"type": "text", "text": text}]
    import base64
    for n, png in enumerate(pngs[:15], 1):
        blocks.append({"type": "text", "text": f"Slide {n}:"})
        blocks.append({"type": "image", "source": {"type": "base64", "media_type": "image/png",
                                                   "data": base64.standard_b64encode(png).decode("ascii")}})
    blocks.append({"type": "text", "text": (
        "Look at every slide picture. Check: text cut off, overflowing its box or overlapping; anything hard to read "
        "against its background; chart labels and legends readable; each title states the takeaway; slides not "
        "crowded. If anything is wrong, fix it and call propose_deck again with the same output_name. Then tell the "
        "user in two or three sentences what the deck contains and any warning that remains.")})
    return blocks


def save_deck(p, also_pdf=False):
    try:
        name = _free_name(p["spec"]["output_name"])
        with open(os.path.join(FILES_FOLDER, name), "wb") as f:
            f.write(p["pptx"])
        pdf_name = ""
        if also_pdf:
            pdf_name = _free_name(os.path.splitext(name)[0] + ".pdf")
            with open(os.path.join(FILES_FOLDER, pdf_name), "wb") as f:
                f.write(p["pdf"])
        return True, "", name, pdf_name
    except Exception as e:
        return False, str(e)[:600], p["spec"]["output_name"], ""


def show_pending_decks():
    for p in list(st.session_state.get("pending_decks", [])):
        with st.container(border=True):
            st.write(f"**PowerPoint deck proposed** ({len(p['pngs'])} slides, theme {p['theme']}). It will be saved "
                     f"to my-files as {p['spec']['output_name']}. If that name is taken, a numbered name is used.")
            cols = st.columns(3)
            for i, png in enumerate(p["pngs"]):
                cols[i % 3].image(png, caption=f"Slide {i + 1}", width="stretch")
            with st.expander("Outline and speaker notes"):
                st.text_area("Outline", value=p["text"], height=320, disabled=True, key="deck_view" + p["id"])
            for warning in p["warnings"]:
                st.warning(warning)
            c1, c2, c3 = st.columns(3)
            only = c1.button("Approve (save PowerPoint)", key="deckok" + p["id"])
            with_pdf = c2.button("Approve and also save PDF", key="deckpdf" + p["id"])
            if only or with_pdf:
                st.session_state.pending_decks.remove(p)  # off the list before saving: no double saves
                st.session_state.last_deck_result = save_deck(p, also_pdf=with_pdf)
                st.rerun()
            if c3.button("Decline", key="deckno" + p["id"]):
                st.session_state.pending_decks.remove(p)
                st.rerun()


def show_last_deck_result():
    result = st.session_state.get("last_deck_result")
    if not result:
        return
    ok, message, name, pdf_name = result
    if not ok:
        st.error("The deck could not be saved: " + message)
        return
    st.success(f"Saved to my-files as {name}" + (f" and {pdf_name}." if pdf_name else "."))
    for file_name, mime, label in (
            (name, "application/vnd.openxmlformats-officedocument.presentationml.presentation", "Download (PowerPoint)"),
            (pdf_name, "application/pdf", "Download (PDF)")):
        path = os.path.join(FILES_FOLDER, file_name) if file_name else ""
        if path and os.path.exists(path):
            with open(path, "rb") as f:
                st.download_button(label, f.read(), file_name=file_name, mime=mime, key="dl_deck_" + file_name)
