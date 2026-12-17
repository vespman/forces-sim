# Lawn Mower Hill Forces Simulator

Estimates handle force, normal force, rolling resistance and an estimated speed for pushing or pulling a lawn mower up or down a hill. Live-updating, no animation.

## Files
- `index.html` – self-contained page (open in a browser; no build). Four landscape columns that fit the viewport height without page scroll (stacked on narrow screens): inputs, force diagrams (simple force-arrow FBD + detailed diagram), step-by-step calculations, and a results list (forces plus speed).
- `lawn_mower_forces.xlsx` – same model with live formulas (only `IF, SIN, COS, RADIANS, ABS, MAX`).
- `tools/make_xlsx.py` – regenerates the workbook (`pip install openpyxl`).
- `tools/verify.py` – compares page model vs spreadsheet formulas on 4 cases (`pip install openpyxl formulas`; needs Node).

## Google Sheets import
A Google Sheet could not be created directly, so import the workbook: Drive → **New → File upload** → `lawn_mower_forces.xlsx` → **Open with Google Sheets** (or Sheets: **File → Import → Upload**). Edit the yellow cells; everything else recalculates. Push/Pull has a dropdown.

## Physics assumptions
- +x is travel direction along the slope; hill angle θ positive uphill, negative downhill. Steady speed; no air drag or blade load.
- W = m·g (g = 9.81); W∥ = W·sinθ, W⊥ = W·cosθ.
- Handle force F is along the handle at angle α to the slope surface. Fx = F·cosα along the slope; Fn = s·F·sinα normal, s = +1 push (presses into ground, raises N), −1 pull (lifts, lowers N). Ground-frame horizontal/vertical components are also shown.
- N = W⊥ + Fn; rolling resistance Fr = Crr·N.
- Balance Fx = W∥ + Fr gives **F = (W∥ + Crr·W⊥) / (cosα − s·Crr·sinα)**. Negative F = operator holds the mower back (steep downhill). Denominator ≤ 0 means jamming.
- Speed v = vmax·max(0, 1 − |F|/Fmax) with vmax (default 1.4 m/s) and Fmax (default 250 N, max comfortable handle force) as inputs; a simple heuristic, not a biomechanical model.
- The handle is drawn at a fixed nominal length; human height is not modelled. Power is not modelled.

## Verification
`python tools/verify.py` – page (Node) and spreadsheet (formulas) agree to <1e-6 on uphill push, downhill push, flat pull and uphill pull cases (e.g. 10°, 40 kg, Crr 0.08, α 40°: F ≈ 138.6 N, N ≈ 475.5 N).


