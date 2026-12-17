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
- +x is travel direction along the slope; hill angle θ positive uphill, negative downhill. No air drag or blade load.
- W = m·g (g = 9.81); W∥ = W·sinθ, W⊥ = W·cosθ.
- The **applied horizontal handle component Fh** (ground frame, + in the travel direction) is the input and drives everything. The handle force along the handle is **F = Fh / (cosα·cosθ + s·sinα·sinθ)**, with s = +1 push (presses into ground, raises N), −1 pull (lifts, lowers N). Fx = F·cosα along the slope; Fn = s·F·sinα normal; vertical (ground) = Fx·sinθ − Fn·cosθ. Negative Fh = operator holds the mower back.
- N = W⊥ + Fn; rolling resistance Fr = Crr·N; net force along the slope **Fnet = Fx − W∥ − Fr**.
- Reference only: the constant-speed (Fnet = 0) handle force is F = (W∥ + Crr·W⊥) / (cosα − s·Crr·sinα), with equilibrium Fh = F·(cosα·cosθ + s·sinα·sinθ).
- Speed: a = Fnet/m; v = min(vmax, √(2·max(0,a)·d)) with a fixed stroke distance d = 1 m (the speed reached after accelerating over one stroke); 0 when Fnet ≤ 0. vmax (default 1.4 m/s) is an input. A simple heuristic, not a biomechanical model.- The handle is drawn at a fixed nominal length; human height is not modelled. Power is not modelled.

## Verification
`python tools/verify.py` – page (Node) and spreadsheet (formulas) agree to <1e-6 on uphill push, downhill push, flat pull and uphill pull cases (e.g. 10°, 40 kg, Crr 0.08, α 40°, Fh 130 N: F ≈ 150 N, N ≈ 483 N).


