# test_themes.py: checks every dashboard colour theme with palette_check.py (the colour checker).
# Run it after changing any theme colour:  python test_themes.py
# A theme passes when its chart colours pass every hard check on the card they are drawn on, both for
# neighbouring colours (bars, lines) and for the first three colours against each other (the donut).
import re
import sys
from palette_check import validate

sys.stdout.reconfigure(encoding="utf-8", errors="replace")
src = open("data_tool.py", encoding="utf-8").read()
block = src[src.index("_THEMES = {"):src.index("_THEME_ALIASES")]
themes = eval(block.split("=", 1)[1].replace("dict(", "dict("), {"dict": dict})

failed = 0
for name, t in themes.items():
    mode = "dark" if t["template"] == "plotly_dark" else "light"
    report, ok = validate(t["series"], mode, t["card"], "adjacent")
    donut, ok3 = validate(t["series"][:3], mode, t["card"], "all")
    warn = [d for n, s, d in report if s == "relief"]
    status = "PASS" if ok and ok3 else "FAIL"
    failed += status == "FAIL"
    print(f"{status} {name:9} ({mode}, card {t['card']})" + (f"  note: {warn[0][:60]}..." if warn else ""))
    if status == "FAIL":
        for n, s, d in report + donut:
            if s in (False, "fail"):
                print("      ", n, d)
print("ALL THEMES PASS" if not failed else f"{failed} THEME(S) FAIL")
sys.exit(1 if failed else 0)
