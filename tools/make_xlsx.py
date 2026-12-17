"""Generate lawn_mower_forces.xlsx (live formulas, Google Sheets compatible)."""
import re
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation

# (key, label, value, unit, note)
INPUTS = [
    ("mass", "Mower mass m", 40, "kg", "Input"),
    ("crr", "Rolling resistance coeff. Crr", 0.08, "-", "Input (grass 0.05-0.15)"),
    ("theta", "Hill angle θ (+ uphill, - downhill)", 10, "deg", "Input"),
    ("alpha", "Handle angle α above surface", 40, "deg", "Input"),
    ("height", "Human height H", 1.75, "m", "Input"),
    ("k", "Grip height ratio k", 0.55, "-", "Input"),
    ("mode", "Push or pull (type push / pull)", "push", "-", "Input (dropdown)"),
    ("power", "Sustained human push power", 100, "W", "Input"),
    ("fmax", "Max comfortable handle force", 150, "N", "Input"),
    ("fapp", "Applied handle force (net-force check)", 100, "N", "Input"),
    ("g", "Gravity g", 9.81, "m/s²", "Constant"),
    ("axle", "Axle / handle pivot height", 0.10, "m", "Constant"),
    ("walk", "Walking speed per metre of height", 0.65, "m/s per m", "Constant"),
]
# ("--", header) or (key, label, formula template, unit, note); {key} -> cell ref
CALCS = [
    ("--", "Signs & geometry"),
    ("s", "Push/pull sign s", '=IF({mode}="push",1,-1)', "-", "+1 push, -1 pull"),
    ("W", "Weight W", "={mass}*{g}", "N", "m·g"),
    ("grip", "Grip height", "={k}*{height}", "m", "k·H"),
    ("L", "Handle length L", "=({grip}-{axle})/SIN(RADIANS({alpha}))", "m", "(grip-axle)/sinα"),
    ("--", "Gravity on the slope"),
    ("Wpar", "Gravity along slope W∥", "={W}*SIN(RADIANS({theta}))", "N", "W·sinθ"),
    ("Wperp", "Gravity normal to slope W⊥", "={W}*COS(RADIANS({theta}))", "N", "W·cosθ"),
    ("--", "Handle force"),
    ("denom", "Denominator", "=COS(RADIANS({alpha}))-{s}*{crr}*SIN(RADIANS({alpha}))", "-", "cosα - s·Crr·sinα"),
    ("F", "Required handle force F", "=({Wpar}+{crr}*{Wperp})/{denom}", "N", "(W∥+Crr·W⊥)/denom"),
    ("Fx", "Handle comp. along slope Fx", "={F}*COS(RADIANS({alpha}))", "N", "F·cosα"),
    ("Fn", "Handle comp. normal (into slope) Fn", "={s}*{F}*SIN(RADIANS({alpha}))", "N", "s·F·sinα"),
    ("Fwx", "Handle comp. horizontal (ground)", "={Fx}*COS(RADIANS({theta}))+{Fn}*SIN(RADIANS({theta}))", "N", "Fx·cosθ+Fn·sinθ"),
    ("Fwy", "Handle comp. vertical (ground, + up)", "={Fx}*SIN(RADIANS({theta}))-{Fn}*COS(RADIANS({theta}))", "N", "Fx·sinθ-Fn·cosθ"),
    ("--", "Normal force & rolling resistance"),
    ("N", "Normal force N", "={Wperp}+{Fn}", "N", "W⊥+Fn"),
    ("Fr", "Rolling resistance Fr", "={crr}*{N}", "N", "Crr·N"),
    ("balance", "Check: Fx - W∥ - Fr (should be 0)", "={Fx}-{Wpar}-{Fr}", "N", ""),
    ("--", "Speed & power"),
    ("vwalk", "Walking-speed limit", "={walk}*{height}", "m/s", "0.65·H"),
    ("v", "Mowing speed v", "=IF({Fx}>0,MIN({vwalk},{power}/{Fx}),{vwalk})", "m/s", "min(limit, P/Fx)"),
    ("mph", "Mowing speed", "={v}*2.23694", "mph", ""),
    ("Phuman", "Human power", "=MAX({Fx},0)*{v}", "W", "max(Fx,0)·v"),
    ("Pmech", "Useful mechanical power", "=({Wpar}+{Fr})*{v}", "W", "(W∥+Fr)·v"),
    ("--", "Net-force check with applied force"),
    ("Fnet", "Net force along slope",
     "={fapp}*COS(RADIANS({alpha}))-{Wpar}-{crr}*MAX({Wperp}+{s}*{fapp}*SIN(RADIANS({alpha})),0)", "N", ""),
    ("acc", "Acceleration", "={Fnet}/{mass}", "m/s²", "Fnet/m"),
    ("--", "Flags"),
    ("ok", "Within comfortable force limit?", '=IF(ABS({F})<={fmax},"OK","TOO HIGH")', "-", ""),
    ("hold", "Operator holding mower back?", '=IF({F}<0,"YES","no")', "-", ""),
]

wb = Workbook()
ws = wb.active
ws.title = "Model"
ws["A1"] = "Lawn Mower Hill Forces - live model"
ws["A1"].font = Font(bold=True, size=14)
ws["A2"] = "Edit yellow cells; everything else recalculates. +x = travel direction; θ>0 uphill."
hdr = PatternFill("solid", fgColor="DFEAD9")
yel = PatternFill("solid", fgColor="FFF2A8")
refs = {}
row = 4
for c, t in enumerate(["Quantity", "Value", "Unit", "Formula / note"], 1):
    ws.cell(row, c, t).font = Font(bold=True)
    ws.cell(row, c).fill = hdr
row += 1
for key, label, val, unit, note in INPUTS:
    ws.cell(row, 1, label)
    ws.cell(row, 2, val).fill = yel
    ws.cell(row, 3, unit)
    ws.cell(row, 4, note)
    refs[key] = f"$B${row}"
    row += 1
dv = DataValidation(type="list", formula1='"push,pull"', allow_blank=False)
ws.add_data_validation(dv)
dv.add(refs["mode"].replace("$", ""))
r2 = row
for item in CALCS:
    if item[0] != "--":
        refs[item[0]] = f"$B${r2}"
    r2 += 1
for item in CALCS:
    if item[0] == "--":
        ws.cell(row, 1, item[1]).font = Font(bold=True)
        for c in range(1, 5):
            ws.cell(row, c).fill = hdr
    else:
        key, label, tpl, unit, note = item
        ws.cell(row, 1, label)
        ws.cell(row, 2, re.sub(r"\{(\w+)\}", lambda m: refs[m.group(1)], tpl))
        ws.cell(row, 2).number_format = "0.000"
        ws.cell(row, 3, unit)
        ws.cell(row, 4, note)
    row += 1
for col, w in zip("ABCD", (44, 14, 12, 28)):
    ws.column_dimensions[col].width = w

out = sys.argv[1] if len(sys.argv) > 1 else "lawn_mower_forces.xlsx"
wb.save(out)
print("saved", out)
