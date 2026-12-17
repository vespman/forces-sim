"""Compare web-page model (via Node) with spreadsheet formulas (via `formulas`) for test cases."""
import json
import re
import subprocess
import sys
import tempfile
import os
from pathlib import Path
import formulas
from openpyxl import load_workbook

root = Path(__file__).resolve().parent.parent
html = (root / "index.html").read_text(encoding="utf-8")
model = re.search(r"// MODEL-START(.*?)// MODEL-END", html, re.S).group(1)

CASES = [
    dict(mass=40, crr=0.08, theta=10, alpha=40, height=1.75, k=0.55, mode="push", power=100, fmax=150, fapp=100),
    dict(mass=35, crr=0.1, theta=-20, alpha=35, height=1.65, k=0.55, mode="push", power=120, fmax=150, fapp=30),
    dict(mass=45, crr=0.06, theta=0, alpha=50, height=1.9, k=0.5, mode="pull", power=80, fmax=150, fapp=60),
    dict(mass=50, crr=0.12, theta=15, alpha=30, height=1.7, k=0.6, mode="pull", power=150, fmax=150, fapp=120),
]
js = model + "\nconst cases=" + json.dumps(CASES) + ";console.log(JSON.stringify(cases.map(compute)));"
page = json.loads(subprocess.check_output(["node", "-e", js], text=True))

KEYS = {"F": "F", "Fx": "Fx", "Fn": "Fn", "Fwx": "Fwx", "Fwy": "Fwy", "N": "N", "Fr": "Fr",
        "v": "v", "Phuman": "Phuman", "Pmech": "Pmech", "Fnet": "Fnet", "acc": "acc", "L": "L"}
xlsx = root / "lawn_mower_forces.xlsx"
labels = {}
wb0 = load_workbook(xlsx)
ws0 = wb0["Model"]
import importlib.util
spec = importlib.util.spec_from_file_location("mk", root / "tools" / "make_xlsx.py")
# map keys -> rows by reading the generator's definitions without re-saving
src = (root / "tools" / "make_xlsx.py").read_text(encoding="utf-8")
ns = {}
exec(src.split("wb = Workbook()")[0], ns)
row = 5 + len(ns["INPUTS"])
rowof = {}
for it in ns["CALCS"]:
    if it[0] != "--":
        rowof[it[0]] = row
    row += 1
inrow = {k[0]: 5 + n for n, k in enumerate(ns["INPUTS"])}

worst = 0.0
for n, (case, expect) in enumerate(zip(CASES, page)):
    wb = load_workbook(xlsx)
    ws = wb["Model"]
    for k, v in case.items():
        ws.cell(inrow[k], 2, v)
    tmp = Path(tempfile.mkdtemp()) / "t.xlsx"
    wb.save(tmp)
    sol = formulas.ExcelModel().loads(str(tmp)).finish().calculate()
    for key, pk in KEYS.items():
        ref = f"'[{tmp.name}]MODEL'!B{rowof[key]}"
        got = float(sol[ref].value[0, 0])
        diff = abs(got - expect[pk])
        worst = max(worst, diff)
        if diff > 1e-6:
            print("MISMATCH case", n, key, got, expect[pk])
    print(f"case {n}: F={expect['F']:.3f} N={expect['N']:.3f} v={expect['v']:.3f} OK")
print("max abs diff", worst)
sys.exit(1 if worst > 1e-6 else 0)
