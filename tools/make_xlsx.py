"""Generate lawn_mower_forces.xlsx (live formulas, Google Sheets compatible)."""
import re
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation

# (key, label, value, unit, note)
INPUTS = [
    ("mass", "Mower mass m", 40, "kg", "Input"),
    ("crr", "Rolling resistance Crr (0.05 short grass - 0.10 tall grass)", 0.10, "-", "Input (0.05-0.10)"),
    ("theta", "Hill angle θ (+ uphill, - downhill)", 10, "deg", "Input"),
    ("alpha", "Handle angle α above surface", 40, "deg", "Input"),
    ("mode", "Push or pull (type push / pull)", "push", "-", "Input (dropdown)"),
    ("fh", "Handle comp. horizontal Fh (ground frame, + travel dir.)", 160, "N", "Input"),
    ("g", "Gravity g", 9.81, "m/s²", "Constant"),
    ("d", "Stroke distance d", 1, "m", "Constant (speed estimate)"),
    ("vrec", "Walking speed for recommended Fh", 1, "m/s", "Constant"),
]
# ("--", header) or (key, label, formula template, unit, note); {key} -> cell ref
CALCS = [
    ("--", "Signs & geometry"),
    ("s", "Push/pull sign s", '=IF({mode}="push",1,-1)', "-", "+1 push, -1 pull"),
    ("W", "Weight W", "={mass}*{g}", "N", "m·g"),
    ("--", "Gravity on the slope"),
    ("Wpar", "Gravity along slope W∥", "={W}*SIN(RADIANS({theta}))", "N", "W·sinθ"),
    ("Wperp", "Gravity normal to slope W⊥", "={W}*COS(RADIANS({theta}))", "N", "W·cosθ"),
    ("--", "Handle force from applied Fh"),
    ("hden", "Horizontal factor", "=COS(RADIANS({alpha}))*COS(RADIANS({theta}))+{s}*SIN(RADIANS({alpha}))*SIN(RADIANS({theta}))", "-", "cosα·cosθ+s·sinα·sinθ"),
    ("F", "Handle force along handle F", "=IF(ABS({hden})<0.000000001,0,{fh}/{hden})", "N", "Fh/factor"),
    ("Fx", "Handle comp. along slope Fx", "={F}*COS(RADIANS({alpha}))", "N", "F·cosα"),
    ("Fn", "Handle comp. normal (into slope) Fn", "={s}*{F}*SIN(RADIANS({alpha}))", "N", "s·F·sinα"),
    ("Fwy", "Handle comp. vertical (ground, + up)", "={Fx}*SIN(RADIANS({theta}))-{Fn}*COS(RADIANS({theta}))", "N", "Fx·sinθ-Fn·cosθ"),
    ("--", "Normal force, rolling resistance, net force"),
    ("N", "Normal force N", "={Wperp}+{Fn}", "N", "W⊥+Fn"),
    ("Fr", "Rolling resistance Fr", "={crr}*{N}", "N", "Crr·N"),
    ("Fnet", "Net force along slope Fnet", "={Fx}-{Wpar}-{Fr}", "N", "Fx-W∥-Fr"),
    ("--", "Reference: equilibrium (constant speed)"),
    ("denom", "Denominator", "=COS(RADIANS({alpha}))-{s}*{crr}*SIN(RADIANS({alpha}))", "-", "cosα - s·Crr·sinα"),
    ("Freq", "Equilibrium handle force F", "=({Wpar}+{crr}*{Wperp})/{denom}", "N", "(W∥+Crr·W⊥)/denom"),
    ("Fhreq", "Equilibrium horizontal Fh", "={Freq}*{hden}", "N", "F·factor"),
    ("--", "Recommended Fh for walking speed vrec"),
    ("Frec", "Handle force F for vrec", "=({Wpar}+{crr}*{Wperp}+{mass}*{vrec}^2/(2*{d}))/{denom}", "N", "(W∥+Crr·W⊥+m·v²/2d)/denom"),
    ("Fhrec", "Recommended horizontal Fh", "={Frec}*{hden}", "N", "F·factor"),
    ("--", "Speed"),
    ("a", "Acceleration a", "={Fnet}/{mass}", "m/s²", "Fnet/m"),
    ("v", "Mowing speed v", "=SIGN({a})*SQRT(2*ABS({a})*{d})", "m/s", "sign(a)·sqrt(2·|a|·d); negative = rolling backward"),
    ("mph", "Mowing speed", "={v}*2.23694", "mph", ""),
    ("--", "Results (forces, then speed)"),
    ("rW", "Weight W", "={W}", "N", ""),
    ("rWpar", "Gravity along slope W∥", "={Wpar}", "N", ""),
    ("rWperp", "Gravity normal W⊥", "={Wperp}", "N", ""),
    ("rFh", "Applied horizontal Fh", "={fh}", "N", ""),
    ("rF", "Handle force along handle F", "={F}", "N", ""),
    ("rFx", "Handle along slope Fx", "={Fx}", "N", ""),
    ("rFn", "Handle normal Fn (into slope)", "={Fn}", "N", ""),
    ("rFwy", "Handle vertical (ground)", "={Fwy}", "N", ""),
    ("rN", "Normal force N", "={N}", "N", ""),
    ("rFr", "Rolling resistance Fr", "={Fr}", "N", ""),
    ("rFnet", "Net force along slope Fnet", "={Fnet}", "N", ""),
    ("rFreq", "Equilibrium handle force F (ref.)", "={Freq}", "N", ""),
    ("rFhreq", "Equilibrium horizontal Fh (ref.)", "={Fhreq}", "N", ""),
    ("rFhrec", "Recommended Fh for 1 m/s", "={Fhrec}", "N", ""),
    ("rv", "Mowing speed (- = rolling backward)", "={v}", "m/s", ""),
    ("rmph", "Mowing speed", "={mph}", "mph", ""),
    ("--", "Status"),
    ("status1", "Net force status", '=IF(ABS({Fnet})<0.05,"Balanced: constant speed",IF({Fnet}<0,"Mower will roll backward unless Fh is adjusted to "&TEXT({Fhreq},"0.0")&" N","Fh is enough to move forward; Fh = "&TEXT({Fhreq},"0.0")&" N holds constant speed"))', "-", ""),
    ("status2", "If released (Fh = 0)", '=IF(ABS({Wpar})>{crr}*{Wperp},"Rolls away "&IF({Wpar}>0,"backward","forward")&" (downhill); hold with Fh = "&TEXT({Fhreq},"0.0")&" N","Stays put")', "-", ""),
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




