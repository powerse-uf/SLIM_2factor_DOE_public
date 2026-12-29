#!/usr/bin/env python3
"""
slim_ccd.py - face-centered central composite design (CCD) for traveling-wave (TW) separations on a SLIM.

Optimizes TW frequency and TW amplitude for the separation of two compounds (an isomer pair, for
example). Responses: drift-time difference (dt), peak width (FWHM) of each compound, and resolution
Rs = 1.18 * |dt| / (FWHM_1 + FWHM_2), plus signal.

Workflow (four commands):
  1. design    write a randomized Excel run sheet (13 runs = 3x3 grid + 5 center replicates,
               plus optional validation runs), with SLIM hardware, surfing and frame checks
  2. (run the SLIM in run order; export the extracted drift spectrum of each compound)
  3. extract   read the exported drift-spectrum CSVs, pick the peak of each compound, and fill the
               run sheet; saves a plot of every pick so you can check it. (Or type values by hand.)
  4. analyze   fit a full quadratic model per response, ANOVA, lack of fit, R2/Q2, contour maps,
               the optimum with a 95% confidence interval, and a check of the validation runs
  simulate     fill a sheet with fake data to try the pipeline (never use for real conclusions)

Quick start
  python slim_ccd.py design  --compounds fructose allose --freq 30 35 40 --amp 8 10 12.5 \\
                             --frame-ms 1000 --out ccd_run_sheet.xlsx
  python slim_ccd.py extract --sheet ccd_run_sheet.xlsx --data exports/ --out ccd_filled.xlsx
  python slim_ccd.py analyze --sheet ccd_filled.xlsx --outdir ccd_results

Run any command with -h for every option. Requires Python 3.9+ and
  numpy pandas scipy statsmodels patsy matplotlib openpyxl

Modeling notes
  * Frequency and amplitude are coded on a LOG scale by default, because TW drift time scales
    as a power law (t ~ f^a / A^b; low-field theory a = 1, b = 2). Use --scale linear to change.
  * dt, the FWHMs and drift times are modeled as ln(response); Rs is computed from the modeled dt
    and FWHMs (more precise than fitting Rs directly, which is also reported as a cross-check).
  * The IMS frame is held constant for every run, so signal compares directly between runs.
  * The reported optimum is rounded to a settable value (0.1 V, 0.1 kHz; --settable-decimals) and all
    predictions are evaluated at that rounded setting.
"""
import argparse
import glob
import itertools
import json
import math
import os
import re
import sys
from datetime import datetime

import numpy as np
import pandas as pd

VERSION = "1.7"

# ---------------------------------------------------------------------------------------------------
# RUNNING FROM PYCHARM (or any IDE "Run" button) WITHOUT TYPING ARGUMENTS
# The Run button starts the script with no arguments. If that happens, the script uses RUN_ARGS below.
# Uncomment ONE line (or write your own), edit the file names, and press Run.
# Paths are relative to PyCharm's working directory (by default, the folder this script is in).
# Arguments typed on the command line or in Run > Edit Configurations > Parameters take priority.
# ---------------------------------------------------------------------------------------------------
RUN_ARGS = [
    # "design", "--compounds", "fructose", "allose", "--freq", "30", "35", "40", "--amp", "8", "10", "12.5",
    #     "--frame-ms", "1000", "--out", "ccd_run_sheet.xlsx",
    # "extract", "--sheet", "ccd_run_sheet.xlsx", "--data", "exports", "--out", "ccd_filled.xlsx",
    # "analyze", "--sheet", "ccd_filled.xlsx", "--outdir", "ccd_results",
    # "simulate", "--sheet", "ccd_run_sheet.xlsx", "--out", "ccd_SIMULATED.xlsx",
]


# ============================================================================ helpers
def code(v, lv, scale):
    """Natural units -> coded units (-1, 0, +1 at the low, middle, high level)."""
    lo, mid, hi = lv
    v = np.asarray(v, float)
    if scale == "log":
        return (np.log(v) - np.log(mid)) / ((np.log(hi) - np.log(lo)) / 2)
    return (v - mid) / ((hi - lo) / 2)


def decode(x, lv, scale):
    """Coded units -> natural units (inverse of code)."""
    lo, mid, hi = lv
    x = np.asarray(x, float)
    if scale == "log":
        return mid * np.exp(x * (np.log(hi) - np.log(lo)) / 2)
    return mid + x * (hi - lo) / 2


def resp_cols(c1, c2):
    return [f"t_{c1}_ms", f"fwhm_{c1}_ms", f"area_{c1}", f"t_{c2}_ms", f"fwhm_{c2}_ms", f"area_{c2}"]


def read_meta(sheet):
    info = pd.read_excel(sheet, sheet_name="design_info")
    row = info.loc[info["item"] == "_meta (do not edit)", "value"]
    if row.empty:
        sys.exit("The design_info sheet has no _meta row. Make the sheet with 'slim_ccd.py design'.")
    return json.loads(row.iloc[0])


def write_sheet(df, info, path, entry_cols):
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill, Font, Alignment
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, sheet_name="run_sheet", index=False)
        info.to_excel(w, sheet_name="design_info", index=False)
    wb = load_workbook(path)
    ws = wb["run_sheet"]
    hdr = {c.value: c.column for c in ws[1]}
    yellow, blue, red = (PatternFill("solid", fgColor=c) for c in ("FFF2CC", "DDEBF7", "F8CBAD"))
    for c in ws[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for r in range(2, ws.max_row + 1):
        for n in entry_cols:
            if n in hdr:
                ws.cell(r, hdr[n]).fill = yellow
        for n in ("freq_kHz", "amp_V", "frame_ms", "acquire_first"):
            if n in hdr:
                ws.cell(r, hdr[n]).fill = blue
        for n in ("surf_check", "frame_check"):
            if n in hdr and str(ws.cell(r, hdr[n]).value).startswith("RISK"):
                ws.cell(r, hdr[n]).fill = red
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = max(9, min(24, len(str(col[0].value)) + 2))
    ws.freeze_panes = "C2"
    wi = wb["design_info"]
    wi.column_dimensions["A"].width = 26
    wi.column_dimensions["B"].width = 110
    for c in wi[1]:
        c.font = Font(bold=True)
    wb.save(path)


# ============================================================================ design
def cmd_design(a):
    c1, c2 = a.compounds
    for name, lv in (("--freq", a.freq), ("--amp", a.amp)):
        if not (lv[0] < lv[1] < lv[2]):
            sys.exit(f"{name} levels must be increasing: LOW MID HIGH")
    if a.freq[2] > a.freq_max:
        sys.exit(f"Highest frequency {a.freq[2]} kHz is above the SLIM limit ({a.freq_max} kHz).")
    if a.amp[0] < a.amp_min or a.amp[2] > a.amp_max:
        sys.exit(f"Amplitude levels must stay inside {a.amp_min}-{a.amp_max} V.")
    for f, A in a.extra:
        if f > a.freq_max or not (a.amp_min <= A <= a.amp_max):
            sys.exit(f"Validation run {f:g} kHz / {A:g} V is outside the SLIM limits.")

    rng = np.random.default_rng(a.seed)
    grid = [p for p in itertools.product([-1, 0, 1], repeat=2) if p != (0, 0)]
    rng.shuffle(grid)
    # spread the center replicates evenly through the run order (first and last run included),
    # so drift over the session shows up in the center points instead of in the factor effects
    n = len(grid) + a.centers
    pos = set(np.round(np.linspace(0, n - 1, a.centers)).astype(int)) if a.centers else set()
    rows, g = [], iter(grid)
    for i in range(n):
        rows.append((0, 0) if i in pos else next(g))
    df = pd.DataFrame(rows, columns=["x_freq", "x_amp"]).astype(float)
    df["point_type"] = np.where((df.x_freq == 0) & (df.x_amp == 0), "center",
                                np.where((df.x_freq != 0) & (df.x_amp != 0), "corner", "face"))
    df["freq_kHz"] = df.x_freq.map({-1.0: a.freq[0], 0.0: a.freq[1], 1.0: a.freq[2]})
    df["amp_V"] = df.x_amp.map({-1.0: a.amp[0], 0.0: a.amp[1], 1.0: a.amp[2]})
    if a.extra:
        ex = pd.DataFrame(a.extra, columns=["freq_kHz", "amp_V"])
        ex["point_type"] = "validation (not fitted)"
        ex["x_freq"] = code(ex.freq_kHz, a.freq, a.scale)
        ex["x_amp"] = code(ex.amp_V, a.amp, a.scale)
        df = pd.concat([df, ex], ignore_index=True)
    df.insert(0, "run_order", np.arange(1, len(df) + 1))

    # which compound is acquired first at each setting: randomized, balanced
    first = np.array([c1, c2] * (len(df) // 2 + 1))[:len(df)]
    rng.shuffle(first)
    df["acquire_first"] = first
    df["acquire_second"] = np.where(first == c1, c2, c1)

    df["A_over_f"] = (df.amp_V / df.freq_kHz).round(3)
    df["surf_check"] = np.where(df.A_over_f <= a.max_a_over_f, "OK",
                                f"RISK: A/f above {a.max_a_over_f} (surfing)")
    df["frame_ms"] = int(a.frame_ms)
    df["cycle_time_ms"] = int(a.frame_ms + a.release_ms)
    if a.ref_t_ms:
        t = a.ref_t_ms * (df.freq_kHz / a.ref_freq) ** a.exp_freq * (a.ref_amp / df.amp_V) ** a.exp_amp
        df["pred_last_peak_ms"] = (t * a.last_peak_ratio).round(0)
        df["frame_check"] = np.where(df.pred_last_peak_ms * a.frame_margin <= a.frame_ms, "OK",
                                     "RISK: last peak may fall outside the frame")
    entry = resp_cols(c1, c2) + [f"clock_{c1}", f"clock_{c2}", "data_file", "notes"]
    for c in entry:
        df[c] = np.nan if c in resp_cols(c1, c2) else ""

    fixed = dict(kv.split("=", 1) for kv in a.fixed)
    meta = {"version": VERSION, "compounds": [c1, c2], "freq": a.freq, "amp": a.amp, "scale": a.scale,
            "freq_max": a.freq_max, "amp_min": a.amp_min, "amp_max": a.amp_max,
            "max_a_over_f": a.max_a_over_f, "frame_ms": a.frame_ms, "release_ms": a.release_ms,
            "fixed": fixed}
    info = pd.DataFrame({"item": [
        "design", "runs", "compounds", "factors", "coding", "IMS frame", "SLIM limits", "surfing limit",
        "fixed conditions", "how to run", "created", "_meta (do not edit)"], "value": [
        "2-factor face-centered central composite (TW frequency x TW amplitude)",
        f"{len(df)} ({len(grid)} grid + {a.centers} center replicates + {len(a.extra)} validation)",
        f"{c1}, {c2} (acquired back-to-back at each setting, order in acquire_first)",
        f"freq_kHz {a.freq}; amp_V {a.amp}",
        f"{a.scale} scale for both factors",
        f"{int(a.frame_ms)} ms for every run; cycle time = frame + {a.release_ms} ms release",
        f"frequency <= {a.freq_max} kHz, amplitude {a.amp_min}-{a.amp_max} V",
        f"A/f <= {a.max_a_over_f} V/kHz",
        "; ".join(f"{k} = {v}" for k, v in fixed.items()) or "(none entered)",
        "Run in run_order. Set the TW frequency and amplitude, then acquire both compounds back to back "
        "(acquire_first, then acquire_second). Export the extracted drift spectrum of each acquisition and "
        "fill the yellow columns with 'slim_ccd.py extract' or by hand (apex time, FWHM, area). "
        "Name each acquisition so it contains the compound name and ends in _<run_order>, "
        f"e.g. DOE_{c1}_7.d.",
        datetime.now().strftime("%Y-%m-%d %H:%M"), json.dumps(meta)]})
    write_sheet(df, info, a.out, entry)
    show = ["run_order", "point_type", "freq_kHz", "amp_V", "acquire_first", "A_over_f", "surf_check"]
    if "frame_check" in df:
        show += ["pred_last_peak_ms", "frame_check"]
    print(df[show].to_string(index=False))
    print(f"\nWrote {a.out}: {len(df)} runs, frame {int(a.frame_ms)} ms.")
    risky = (df.surf_check != "OK").sum() + (df.get("frame_check", pd.Series(dtype=str)).astype(str)
                                             .str.startswith("RISK").sum())
    if risky:
        print(f"Check the {risky} flagged run(s) before going to the instrument.")


# ============================================================================ extract
HDR = re.compile(r"Drift Spectrum.*?- (\d{4}-\d{2}-\d{2})[ -](\d{2}\.\d{2}\.\d{2})-(.+?)(?:\.d)?\s*$")


def read_export(path):
    """Read an exported drift-spectrum CSV (UTF-16 or UTF-8). Returns one dict per trace."""
    raw = open(path, "rb").read()
    for enc in ("utf-16", "utf-8-sig", "latin-1"):
        try:
            txt = raw.decode(enc)
            if "Drift Spectrum" in txt or "," in txt:
                break
        except UnicodeDecodeError:
            continue
    traces, cur = [], None
    for line in txt.splitlines():
        line = line.strip()
        if "Drift Spectrum" in line:
            m = HDR.search(line)
            name = m.group(3) if m else os.path.splitext(os.path.basename(path))[0]
            when = datetime.strptime(f"{m.group(1)} {m.group(2)}", "%Y-%m-%d %H.%M.%S") if m else None
            cur = {"name": name, "time": when, "file": os.path.basename(path), "x": [], "y": []}
            traces.append(cur)
        elif line and line[0].isdigit() and cur is not None:
            parts = line.split(",")
            if len(parts) >= 3:
                cur["x"].append(float(parts[1])); cur["y"].append(float(parts[2]))
    for t in traces:
        x, y = np.array(t["x"]), np.array(t["y"])
        t["x"], t["y"] = x[x > 0], y[x > 0]
    return traces


def regrid(x, y):
    """Exports skip zero-count stretches; rebuild an evenly spaced axis with the zeros filled in."""
    step = np.median(np.diff(x))
    grid = np.arange(x.min(), x.max() + step / 2, step)
    yy = np.zeros_like(grid)
    yy[np.clip(np.round((x - grid[0]) / step).astype(int), 0, len(grid) - 1)] = y
    return grid, yy


# ---------------------------------------------------------------------------- smoothing
# The trace is smoothed only to locate peaks and their half-height points. Reported widths are corrected
# for whatever the chosen filter does to a peak, using a calibration computed for that filter and bin width.
SMOOTHING = {"method": "sg", "window": 5, "order": 2}      # Savitzky-Golay, 5 points, 2nd order (default)


def set_smoothing(method="sg", window=5, order=2):
    if method == "sg":
        if window % 2 == 0 or window < 3:
            sys.exit("--sg-window must be an odd number >= 3")
        if order >= window:
            sys.exit("--sg-order must be smaller than --sg-window")
    SMOOTHING.update(method=method, window=int(window), order=int(order))
    _CAL.clear()


def smoothing_label():
    m = SMOOTHING["method"]
    return {"sg": f"Savitzky-Golay {SMOOTHING['window']}-point, order {SMOOTHING['order']}",
            "boxcar3": "3-point moving average", "none": "none"}[m]


def smoothing_kernel():
    m = SMOOTHING["method"]
    if m == "sg":
        from scipy.signal import savgol_coeffs
        return savgol_coeffs(SMOOTHING["window"], SMOOTHING["order"])
    if m == "boxcar3":
        return np.ones(3) / 3
    return np.array([1.0])


def smooth(y):
    h = smoothing_kernel()
    return np.convolve(y, h[::-1], mode="same")


def _half_width(x, ys, i, lo, hi, level_frac=0.5):
    """Apex height (cubic spline) and the level-crossings on either side, bounded by lo..hi.
    Returns (left, right, height, left_bounded, right_bounded)."""
    from scipy.interpolate import CubicSpline
    from scipy.optimize import brentq
    step = x[1] - x[0]

    def cross_linear(level, side):
        j = i
        if side < 0:
            while j > lo and ys[j] > level:
                j -= 1
            if ys[j] > level:
                return x[j], True, j
            return x[j] + (level - ys[j]) / (ys[j + 1] - ys[j]) * step, False, j
        while j < hi and ys[j] > level:
            j += 1
        if ys[j] > level:
            return x[j], True, j
        return x[j - 1] + (ys[j - 1] - level) / (ys[j - 1] - ys[j]) * step, False, j

    h = float(ys[i])
    if hi - lo >= 4:
        try:
            cs = CubicSpline(x[lo:hi + 1], ys[lo:hi + 1])
            fine = np.linspace(x[max(i - 1, lo)], x[min(i + 1, hi)], 41)
            h = max(h, float(cs(fine).max()))
            lev = level_frac * h
            (lx, b1, jl), (rx, b2, jr) = cross_linear(lev, -1), cross_linear(lev, 1)
            l50 = lx if b1 else brentq(lambda v: cs(v) - lev, x[jl], x[jl + 1])
            r50 = rx if b2 else brentq(lambda v: cs(v) - lev, x[jr - 1], x[jr])
            return l50, r50, h, b1, b2
        except Exception:
            h = float(ys[i])
    (l50, b1, _), (r50, b2, _) = cross_linear(level_frac * h, -1), cross_linear(level_frac * h, 1)
    return l50, r50, h, b1, b2


_CAL = {}


def fwhm_calibration(step):
    """Measured-vs-true FWHM for noise-free Gaussians sampled at this bin width, smoothed with the current filter
    and measured exactly as real peaks are (averaged over sub-bin positions). Used to invert the measurement."""
    key = (SMOOTHING["method"], SMOOTHING["window"], SMOOTHING["order"], round(float(step), 6))
    if key in _CAL:
        return _CAL[key]
    true = np.geomspace(0.8, 60.0, 160)
    meas = []
    for fw in true:
        sig = fw / 2.3548
        vals = []
        for ph in np.linspace(0, 1, 8, endpoint=False):
            half = max(40 * step, 6 * fw)
            x = np.arange(-half, half + step / 2, step) + ph * step
            ys = smooth(np.exp(-0.5 * (x / sig) ** 2))
            i = int(np.argmax(ys))
            l50, r50, *_ = _half_width(x, ys, i, 0, len(ys) - 1)
            vals.append(r50 - l50)
        meas.append(np.mean(vals))
    meas = np.maximum.accumulate(np.array(meas))       # guard monotonicity for the inversion
    _CAL[key] = (meas, true)
    return _CAL[key]


def peak_metrics(x, y, ys, i, peaks):
    """Metrics of the peak at grid index i, measured on the smoothed trace ys (see SMOOTHING).

    apex      parabola through the top 3 smoothed points
    height    apex of a cubic spline through the smoothed trace
    FWHM      half-height crossings of that spline (stopped at the valley to a neighbouring peak), then corrected
              for the chosen filter with a Gaussian calibration at the actual bin width (fwhm_calibration), so the
              reported FWHM is that of the unsmoothed peak. (v1.3 used an analytic correction valid only for the
              3-point average; v1.2 and earlier used none.)
    area      raw counts x bin width between the 5%-height points
    """
    step = x[1] - x[0]
    off = 0.0
    if 0 < i < len(ys) - 1:
        p0, p1, p2 = ys[i - 1], ys[i], ys[i + 1]
        den = p0 - 2 * p1 + p2
        off = 0.5 * (p0 - p2) / den if den != 0 else 0.0
    t = x[i] + off * step
    left = [p for p in peaks if p < i]
    right = [p for p in peaks if p > i]
    lo = left[-1] + int(np.argmin(ys[left[-1]:i + 1])) if left else 0
    hi = i + int(np.argmin(ys[i:right[0] + 1])) if right else len(ys) - 1
    l50, r50, h, b1, b2 = _half_width(x, ys, i, max(lo, 0), min(hi, len(ys) - 1))
    fwhm_s = r50 - l50
    meas, true = fwhm_calibration(step)
    fwhm = float(np.interp(fwhm_s, meas, true)) if fwhm_s >= meas[0] else float(fwhm_s)
    l5, r5, *_ = _half_width(x, ys, i, max(lo, 0), min(hi, len(ys) - 1), level_frac=0.05)
    m = (x >= l5) & (x <= r5)
    return {"t": t, "height": h, "fwhm": fwhm, "fwhm_smoothed": fwhm_s, "fwhm_bounded_by_valley": b1 or b2,
            "area": float(y[m].sum() * step), "at_frame_end": (x[-1] - t) < 3 * step and not right}


def pick_peak(x, y, rule, min_height, window):
    from scipy.signal import find_peaks
    ys = smooth(y)
    pk, _ = find_peaks(ys, prominence=0.05 * ys.max(), distance=3)
    if window:
        pk = pk[(x[pk] >= window[0]) & (x[pk] <= window[1])]
    if len(pk) == 0:
        return None, pk, ys
    big = pk[ys[pk] >= min_height * ys[pk].max()]
    i = {"tallest": pk[np.argmax(ys[pk])], "first": big.min(), "last": big.max()}[rule]
    return i, pk, ys


def cmd_extract(a):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    set_smoothing(a.smooth, a.sg_window, a.sg_order)
    print(f"Smoothing: {smoothing_label()} (widths corrected for it by calibration)")
    meta = read_meta(a.sheet)
    comps = meta["compounds"]
    df = pd.read_excel(a.sheet, sheet_name="run_sheet")
    for c in [f"clock_{c}" for c in comps] + ["data_file", "notes"]:
        df[c] = df[c].astype(object).where(df[c].notna(), "")   # empty text columns load as float
    info = pd.read_excel(a.sheet, sheet_name="design_info")
    rules = {c: "tallest" for c in comps}
    for kv in a.peak:
        k, v = kv.split("=")
        if k not in comps or v not in ("tallest", "first", "last"):
            sys.exit(f"--peak {kv}: use COMPOUND=tallest|first|last with a compound from the sheet {comps}")
        rules[k] = v
    windows = {}
    for kv in a.window:
        k, v = kv.split("=")
        lo, hi = (float(s) for s in v.split(":"))
        windows[k] = (lo, hi)
    files = sorted(sum([glob.glob(os.path.join(p, "*.csv")) if os.path.isdir(p) else [p] for p in a.data], []))
    if not files:
        sys.exit("No CSV files found.")
    runrx = re.compile(a.run_regex)
    found, picks = {}, []
    for f in files:
        for t in read_export(f):
            comp = next((c for c in comps if c.lower() in t["name"].lower()), None)
            m = runrx.search(t["name"])
            if comp is None or m is None:
                print(f"  skipped trace '{t['name']}' in {t['file']} (no compound name or run number)")
                continue
            run = int(m.group(1))
            if (run, comp) in found:
                print(f"  warning: run {run} {comp} found twice; keeping the later file {t['file']}")
            found[(run, comp)] = t
    os.makedirs(a.plots, exist_ok=True)
    runs = sorted({r for r, _ in found})
    nc = 3
    fig, axes = plt.subplots(math.ceil(len(runs) / nc), nc, figsize=(15, 3.2 * math.ceil(len(runs) / nc)),
                             squeeze=False, constrained_layout=True)
    for ax, run in zip(axes.ravel(), runs):
        if run not in set(df.run_order):
            print(f"  run {run} is not in the sheet; skipped")
            continue
        r = df.index[df.run_order == run][0]
        for comp, col in zip(comps, ("tab:blue", "tab:orange")):
            if (run, comp) not in found:
                print(f"  run {run}: no {comp} trace")
                continue
            t = found[(run, comp)]
            x, y = regrid(t["x"], t["y"])
            i, pk, ys = pick_peak(x, y, rules[comp], a.min_height, windows.get(comp))
            if i is None:
                print(f"  run {run} {comp}: no peak found")
                continue
            p = peak_metrics(x, y, ys, i, list(pk))
            df.loc[r, f"t_{comp}_ms"] = round(p["t"], 3)
            df.loc[r, f"fwhm_{comp}_ms"] = round(p["fwhm"], 3)
            df.loc[r, f"area_{comp}"] = round(p["area"], 1)
            df.loc[r, f"clock_{comp}"] = t["time"].strftime("%Y-%m-%d %H:%M:%S") if t["time"] else ""
            df.loc[r, "data_file"] = (str(df.loc[r, "data_file"]) + " " if str(df.loc[r, "data_file"]) not in ("", "nan") else "") + t["name"]
            if p["at_frame_end"]:
                df.loc[r, "notes"] = f"{comp} peak cut by the end of the frame"
            if p["fwhm_bounded_by_valley"]:
                df.loc[r, "notes"] = (str(df.loc[r, "notes"]) + f" {comp} FWHM limited by an overlapping peak").strip()
            picks.append({"run": run, "compound": comp, "rule": rules[comp],
                          **{k: p[k] for k in ("t", "fwhm", "fwhm_smoothed", "area")},
                          "n_peaks_found": len(pk), "file": t["file"]})
            ax.plot(x, y / y.max(), color=col, lw=1, label=comp)
            ax.plot(p["t"], p["height"] / y.max(), "v", color=col, ms=8)
        row = df.loc[r]
        ax.set_title(f"run {run}: {row.freq_kHz:g} kHz / {row.amp_V:g} V", fontsize=9)
        ts = [row.get(f"t_{c}_ms") for c in comps]
        ts = [v for v in ts if pd.notna(v)]
        if ts:
            ax.set_xlim(0.75 * min(ts), 1.6 * max(ts))
        ax.legend(fontsize=7)
    for ax in axes.ravel()[len(runs):]:
        ax.axis("off")
    fig.savefig(os.path.join(a.plots, "peak_picks.png"), dpi=110)
    entry = resp_cols(*comps) + [f"clock_{c}" for c in comps] + ["data_file", "notes"]
    note = f"slim_ccd.py {VERSION}; smoothing {smoothing_label()}; FWHM corrected by Gaussian calibration at the bin width"
    info = info[info["item"] != "peak extraction"]
    meta_row = info[info["item"] == "_meta (do not edit)"]
    info = pd.concat([info[info["item"] != "_meta (do not edit)"],
                      pd.DataFrame({"item": ["peak extraction"], "value": [note]}), meta_row], ignore_index=True)
    write_sheet(df, info, a.out, entry)
    P = pd.DataFrame(picks)
    P["smoothing"] = smoothing_label()
    P.to_csv(os.path.join(a.plots, "peak_picks.csv"), index=False)
    print(P.round(3).to_string(index=False))
    miss = df[df[resp_cols(*comps)].isna().any(axis=1)].run_order.tolist()
    print(f"\nWrote {a.out}. Check {a.plots}/peak_picks.png (triangle = picked peak).")
    if miss:
        print(f"Runs still missing values: {miss}")


# ============================================================================ analyze
def quad(y):
    return f"{y} ~ x_freq + x_amp + x_freq:x_amp + I(x_freq**2) + I(x_amp**2)"


def lack_of_fit(m, d):
    from scipy import stats
    key = d.x_freq.round(6).astype(str) + "|" + d.x_amp.round(6).astype(str)
    y = m.model.endog
    pe = sum(((y[key.values == k] - y[key.values == k].mean()) ** 2).sum() for k in key.unique())
    dfpe = int(len(key) - key.nunique())
    dflof = int(m.df_resid) - dfpe
    if dfpe == 0 or dflof <= 0 or pe == 0:
        return np.nan
    F = ((m.ssr - pe) / dflof) / (pe / dfpe)
    return 1 - stats.f.cdf(F, dflof, dfpe)


def q2(m):
    h = m.get_influence().hat_matrix_diag
    y = m.model.endog
    return 1 - float(((m.resid / (1 - h)) ** 2).sum()) / float(((y - y.mean()) ** 2).sum())


def cmd_analyze(a):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    import patsy
    import statsmodels.api as sm
    import statsmodels.formula.api as smf

    meta = read_meta(a.sheet)
    c1, c2 = meta["compounds"]
    FL, AL, sc = meta["freq"], meta["amp"], meta["scale"]
    max_af = a.max_a_over_f or meta["max_a_over_f"]
    fmax = meta["freq_max"]
    os.makedirs(a.outdir, exist_ok=True)

    df = pd.read_excel(a.sheet, sheet_name="run_sheet")
    df = df.dropna(subset=[f"t_{c1}_ms", f"t_{c2}_ms", f"fwhm_{c1}_ms", f"fwhm_{c2}_ms"]).copy()
    df["x_freq"] = code(df.freq_kHz, FL, sc)
    df["x_amp"] = code(df.amp_V, AL, sc)
    df["dt_ms"] = (df[f"t_{c2}_ms"] - df[f"t_{c1}_ms"]).abs()
    df["Rs_observed"] = 1.18 * df.dt_ms / (df[f"fwhm_{c1}_ms"] + df[f"fwhm_{c2}_ms"])
    df["y_dt"] = np.log(df.dt_ms.clip(lower=1e-3))
    df["y_w1"], df["y_w2"] = np.log(df[f"fwhm_{c1}_ms"]), np.log(df[f"fwhm_{c2}_ms"])
    df["y_tlate"] = np.log(df[[f"t_{c1}_ms", f"t_{c2}_ms"]].max(axis=1))
    df["y_Rs"] = df.Rs_observed
    has_area = df[[f"area_{c1}", f"area_{c2}"]].notna().all(axis=1).all()
    if has_area:
        df["y_a1"], df["y_a2"] = np.log(df[f"area_{c1}"]), np.log(df[f"area_{c2}"])
    is_val = df.point_type.astype(str).str.startswith("validation")
    D, V = df[~is_val].copy(), df[is_val].copy()
    if len(D) < 9:
        sys.exit(f"Only {len(D)} complete design runs; the quadratic model needs at least 9 (13 recommended).")

    # Width transform: ln(FWHM) or FWHM itself. 'auto' keeps the one that predicts left-out runs better (Q2).
    TR = {"y_dt": "log", "y_tlate": "log"}
    width_q2 = {}
    for k, col in (("y_w1", f"fwhm_{c1}_ms"), ("y_w2", f"fwhm_{c2}_ms")):
        q_log = q2(smf.ols(quad("v"), data=D.assign(v=np.log(D[col]))).fit())
        q_lin = q2(smf.ols(quad("v"), data=D.assign(v=D[col])).fit())
        width_q2[k] = {"log": q_log, "linear": q_lin}
        TR[k] = a.width_model if a.width_model != "auto" else ("linear" if q_lin > q_log else "log")
        for frame in (df, D, V):
            frame[k] = np.log(frame[col]) if TR[k] == "log" else frame[col]
    INV = {k: (np.exp if TR[k] == "log" else (lambda v: v)) for k in TR}
    lw = lambda k, c: f"{'ln ' if TR[k] == 'log' else ''}FWHM {c}"

    R = {"y_dt": "ln dt", "y_w1": lw("y_w1", c1), "y_w2": lw("y_w2", c2), "y_tlate": "ln latest drift time"}
    if has_area:
        R.update({"y_a1": f"ln area {c1}", "y_a2": f"ln area {c2}"})
    R["y_Rs"] = "Rs (direct fit, cross-check)"
    M, fit, coef, anova = {}, [], [], []
    for y, lab in R.items():
        m = smf.ols(quad(y), data=D).fit()
        M[y] = m
        fit.append({"response": lab, "n": int(m.nobs), "R2": m.rsquared, "adj_R2": m.rsquared_adj,
                    "Q2 (predicted R2)": q2(m), "model_p": m.f_pvalue, "lack_of_fit_p": lack_of_fit(m, D),
                    "resid_SD": np.sqrt(m.scale)})
        coef.append(pd.DataFrame({"response": lab, "term": m.params.index, "coef (coded)": m.params.values,
                                  "std_err": m.bse.values, "p": m.pvalues.values}))
        av = sm.stats.anova_lm(m, typ=2).reset_index().rename(columns={"index": "source"})
        av.insert(0, "response", lab)
        anova.append(av)
    FIT, COEF, ANOVA = pd.DataFrame(fit), pd.concat(coef), pd.concat(anova)

    # predictions and parametric-bootstrap CI of Rs from the dt and FWHM models
    rng = np.random.default_rng(1)
    keys = ["y_dt", "y_w1", "y_w2"]
    dfr = {k: float(M[k].df_resid) for k in keys}
    sig = {k: float(np.sqrt(M[k].scale)) for k in keys}

    def t_draws(k, n):
        # multivariate t with the residual df: normal draws under-cover with only ~7 residual df
        z = rng.multivariate_normal(np.zeros(len(M[k].params)), M[k].cov_params().values, n)
        return M[k].params.values + z * np.sqrt(dfr[k] / rng.chisquare(dfr[k], n))[:, None]

    boot = {k: t_draws(k, a.boot) for k in keys}
    rhs = quad("y").split("~")[1]
    exog_names = M["y_dt"].model.exog_names

    def xmat(G):
        return np.asarray(patsy.dmatrix(rhs, G[["x_freq", "x_amp"]], return_type="dataframe")[exog_names])

    def predict(G):
        G = G.copy()
        G["dt_ms"] = np.exp(M["y_dt"].predict(G))
        G[f"fwhm_{c1}_ms"] = INV["y_w1"](M["y_w1"].predict(G))
        G[f"fwhm_{c2}_ms"] = INV["y_w2"](M["y_w2"].predict(G))
        G["t_latest_ms"] = np.exp(M["y_tlate"].predict(G))
        G["Rs_pred"] = 1.18 * G.dt_ms / (G[f"fwhm_{c1}_ms"] + G[f"fwhm_{c2}_ms"])
        if has_area:
            G["signal_rel"] = np.minimum(np.exp(M["y_a1"].predict(G)) / D[f"area_{c1}"].max(),
                                         np.exp(M["y_a2"].predict(G)) / D[f"area_{c2}"].max())
        return G

    def rs_ci(G):
        X = xmat(G)
        s = {k: INV[k](X @ boot[k].T) for k in keys}
        rs = 1.18 * s["y_dt"] / (s["y_w1"] + s["y_w2"])
        return np.percentile(rs, [2.5, 97.5], axis=1).T

    def rs_pi_mean(G, n_new):
        """95% prediction interval for the MEAN Rs of n_new new back-to-back pairs at each setting in G
        (model uncertainty + run-to-run noise of the new runs, residual noise t-distributed)."""
        X = xmat(G)
        out = []
        for k_row in range(len(X)):
            vals = 0.0
            for _ in range(n_new):
                e = {k: sig[k] * rng.standard_t(dfr[k], a.boot) for k in keys}
                s_ = {k: INV[k](X[k_row] @ boot[k].T + e[k]) for k in keys}
                vals = vals + 1.18 * s_["y_dt"] / (s_["y_w1"] + s_["y_w2"])
            out.append(np.percentile(vals / n_new, [2.5, 97.5]))
        return np.array(out)

    # grid in natural units spanning exactly low..high of each factor (levels need not be symmetric)
    sp = np.geomspace if sc == "log" else np.linspace
    G = pd.DataFrame(list(itertools.product(sp(FL[0], FL[2], a.grid), sp(AL[0], AL[2], a.grid))),
                     columns=["freq_kHz", "amp_V"])
    G["x_freq"], G["x_amp"] = code(G.freq_kHz, FL, sc), code(G.amp_V, AL, sc)
    G = predict(G)
    G["A_over_f"] = G.amp_V / G.freq_kHz
    ok = (G.A_over_f <= max_af) & (G.freq_kHz <= fmax + 1e-9)
    if not ok.any():
        sys.exit("No point of the design space satisfies the surfing and frequency limits.")
    best = G[ok].loc[G[ok].Rs_pred.idxmax()]
    w = np.array(a.weights, float)
    if len(w) == 3:                      # old order RS SPEED SIGNAL (v1.5 and earlier): no narrowness term
        w = np.array([w[0], 0.0, w[1], w[2]])
    use_sig = has_area and w[3] > 0
    rs_hi = a.rs_target if a.rs_target is not None else float(best.Rs_pred)

    G["fwhm_mean_ms"] = (G[f"fwhm_{c1}_ms"] + G[f"fwhm_{c2}_ms"]) / 2
    okv = ok.values
    W_ok, T_ok = G.fwhm_mean_ms.values[okv], G.t_latest_ms.values[okv]

    def desir(rs, wid, tl, sigr=None, inside=None):
        """Derringer desirability (weighted geometric mean). Rs ramps from --rs-min (0) to the target (1);
        narrowness = mean FWHM of the two peaks, best (1) to worst (0) over the allowed region; speed = latest
        drift time, same scaling. Points below --rs-min or outside the limits get 0."""
        inside = np.ones(len(rs), bool) if inside is None else inside
        dR = np.clip((rs - a.rs_min) / max(rs_hi - a.rs_min, 1e-9), 0, 1)
        dN = np.clip((W_ok.max() - wid) / max(np.ptp(W_ok), 1e-12), 0, 1)
        dT = np.clip((T_ok.max() - tl) / max(np.ptp(T_ok), 1e-12), 0, 1)
        lg = w[0] * np.log(dR + 1e-12) + w[1] * np.log(dN + 1e-12) + w[2] * np.log(dT + 1e-12)
        ws = w[:3].sum()
        if use_sig:
            lg, ws = lg + w[3] * np.log(np.clip(sigr, 0, 1) + 1e-12), ws + w[3]
        return np.where(inside & (rs >= a.rs_min), np.exp(lg / max(ws, 1e-12)), 0.0)

    G["desirability"] = desir(G.Rs_pred.values, G.fwhm_mean_ms.values, G.t_latest_ms.values,
                              G.signal_rel.values if use_sig else None, okv)

    def settable(row):
        """Round a grid optimum to a value you can type into the instrument (--settable-decimals, default 0.1 V and
        0.1 kHz) and re-evaluate every prediction there. Rounds toward the inside if rounding would cross a limit."""
        q = 10.0 ** -a.settable_decimals
        f = round(float(row.freq_kHz) / q) * q
        A = round(float(row.amp_V) / q) * q
        f = min(max(f, FL[0]), FL[2], fmax)
        A = min(max(A, AL[0]), AL[2])
        if A / f > max_af + 1e-12:
            A = math.floor(max_af * f / q) * q
        S = pd.DataFrame({"freq_kHz": [round(f, a.settable_decimals)], "amp_V": [round(A, a.settable_decimals)]})
        S["x_freq"], S["x_amp"] = code(S.freq_kHz, FL, sc), code(S.amp_V, AL, sc)
        S = predict(S)
        S["A_over_f"] = S.amp_V / S.freq_kHz
        S["fwhm_mean_ms"] = (S[f"fwhm_{c1}_ms"] + S[f"fwhm_{c2}_ms"]) / 2
        S["desirability"] = desir(S.Rs_pred.values, S.fwhm_mean_ms.values, S.t_latest_ms.values,
                                  S.signal_rel.values if use_sig else None)
        S["grid_freq_kHz"], S["grid_amp_V"] = float(row.freq_kHz), float(row.amp_V)
        return S.iloc[0]

    bestD_grid = G.loc[G.desirability.idxmax()]
    best_grid = G.loc[best.name]
    bestD, best = settable(bestD_grid), settable(best_grid)
    # The RECOMMENDED setting is the desirability optimum (resolution + narrow peaks by default); the max-Rs
    # point is reported alongside it. On a flat Rs ridge the max-Rs point is usually a corner and not
    # meaningfully better in Rs, while the desirability optimum also gives the narrowest peaks.
    OPT = pd.DataFrame([bestD, best], index=["recommended", "maximum Rs"])
    OPT[["Rs_low95", "Rs_high95"]] = rs_ci(OPT)
    good = G[ok & (G.Rs_pred >= best_grid.Rs_pred - a.near)]

    # Selection bias ("winner's curse") and location uncertainty of the optimum, by parametric bootstrap:
    # simulate new data sets from the fitted models + residual noise, refit, re-optimize, and compare the
    # re-optimized prediction with the original fitted surface at the re-optimized point.
    Xd = xmat(D)
    Gc = G[ok].iloc[:: max(1, len(G[ok]) // 1600)].reset_index(drop=True)
    Xg = xmat(Gc)
    fitted = {k: Xd @ M[k].params.values for k in keys}
    def rs_of(beta, X_):
        return 1.18 * INV["y_dt"](X_ @ beta["y_dt"]) / (INV["y_w1"](X_ @ beta["y_w1"]) + INV["y_w2"](X_ @ beta["y_w2"]))
    rs_orig_g = rs_of({k: M[k].params.values for k in keys}, Xg)
    tl_g = Gc.t_latest_ms.values
    sig_g = Gc.signal_rel.values if use_sig else None
    def desir_c(rs, wid):
        dR = np.clip((rs - a.rs_min) / max((a.rs_target if a.rs_target is not None else rs.max()) - a.rs_min, 1e-9), 0, 1)
        dN = np.clip((wid.max() - wid) / max(np.ptp(wid), 1e-12), 0, 1)
        dT = np.clip((tl_g.max() - tl_g) / max(np.ptp(tl_g), 1e-12), 0, 1)
        lg = w[0] * np.log(dR + 1e-12) + w[1] * np.log(dN + 1e-12) + w[2] * np.log(dT + 1e-12)
        ws = w[:3].sum()
        if use_sig:
            lg, ws = lg + w[3] * np.log(np.clip(sig_g, 0, 1) + 1e-12), ws + w[3]
        return np.where(rs >= a.rs_min, np.exp(lg / max(ws, 1e-12)), 0.0)
    optim, optimD, locs = [], [], []
    for _ in range(a.opt_boot):
        bstar = {k: np.linalg.lstsq(Xd, fitted[k] + sig[k] * rng.standard_normal(len(Xd)), rcond=None)[0] for k in keys}
        rs_star = rs_of(bstar, Xg)
        wid_star = (INV["y_w1"](Xg @ bstar["y_w1"]) + INV["y_w2"](Xg @ bstar["y_w2"])) / 2
        j = int(np.argmax(rs_star))
        optim.append(rs_star[j] - rs_orig_g[j])
        jd = int(np.argmax(desir_c(rs_star, wid_star)))
        optimD.append(rs_star[jd] - rs_orig_g[jd])
        locs.append((Gc.freq_kHz[jd], Gc.amp_V[jd]))
    optimism = float(np.mean(optim)) if optim else 0.0
    optimismD = float(np.mean(optimD)) if optimD else 0.0
    locs = np.array(locs) if locs else np.array([[bestD.freq_kHz, bestD.amp_V]])
    adj = np.array([optimismD, optimism])
    OPT["Rs_selection_adjusted"] = OPT.Rs_pred - adj
    pi = rs_pi_mean(OPT, a.confirm_n)
    OPT[f"PI95_mean_of_{a.confirm_n}_low"] = pi[:, 0] - adj
    OPT[f"PI95_mean_of_{a.confirm_n}_high"] = pi[:, 1] - adj
    loc_rng = {"freq_5": float(np.percentile(locs[:, 0], 5)), "freq_95": float(np.percentile(locs[:, 0], 95)),
               "amp_5": float(np.percentile(locs[:, 1], 5)), "amp_95": float(np.percentile(locs[:, 1], 95))}

    # Predictions at user-chosen settings (pre-specified, so no selection-bias adjustment)
    PRED = None
    if a.predict:
        PRED = pd.DataFrame(a.predict, columns=["freq_kHz", "amp_V"])
        PRED["x_freq"], PRED["x_amp"] = code(PRED.freq_kHz, FL, sc), code(PRED.amp_V, AL, sc)
        PRED = predict(PRED)
        PRED["A_over_f"] = PRED.amp_V / PRED.freq_kHz
        PRED[["Rs_low95", "Rs_high95"]] = rs_ci(PRED)
        pp = rs_pi_mean(PRED, a.confirm_n)
        PRED[f"PI95_mean_of_{a.confirm_n}_low"], PRED[f"PI95_mean_of_{a.confirm_n}_high"] = pp[:, 0], pp[:, 1]
        cx = code(PRED.freq_kHz, FL, sc), code(PRED.amp_V, AL, sc)
        PRED["inside_design"] = (np.abs(cx[0]) <= np.abs(code(np.array([FL[0], FL[2]]), FL, sc)).max() + 1e-9) & \
                                (PRED.freq_kHz >= FL[0]) & (PRED.freq_kHz <= FL[2]) & (PRED.amp_V >= AL[0]) & (PRED.amp_V <= AL[2])

    # Robustness of the recommendation: (1) the other width transform, (2) leaving out each design run
    Xopt = xmat(OPT.iloc[[0]])
    alt = {}
    for k, col in (("y_w1", f"fwhm_{c1}_ms"), ("y_w2", f"fwhm_{c2}_ms")):
        other = "linear" if TR[k] == "log" else "log"
        yv = np.log(D[col].values) if other == "log" else D[col].values
        alt[k] = (np.linalg.lstsq(Xd, yv, rcond=None)[0], other)
    def rs_alt(X_):
        w = [np.exp(X_ @ b) if t == "log" else X_ @ b for b, t in (alt["y_w1"], alt["y_w2"])]
        return 1.18 * INV["y_dt"](X_ @ M["y_dt"].params.values) / (w[0] + w[1])
    ra = rs_alt(Xg)
    wa = [np.exp(Xg @ b) if t == "log" else Xg @ b for b, t in (alt["y_w1"], alt["y_w2"])]
    ja = int(np.argmax(desir_c(ra, (wa[0] + wa[1]) / 2)))
    robust = {"alt_transform": {k: alt[k][1] for k in alt}, "alt_opt": (float(Gc.freq_kHz[ja]), float(Gc.amp_V[ja]), float(ra[ja])),
              "alt_rs_at_opt": float(rs_alt(Xopt)[0])}
    loo_at, loo_loc = [], []
    yv = {k: D[k].values for k in keys}
    for i in range(len(Xd)):
        keep = np.arange(len(Xd)) != i
        bi = {k: np.linalg.lstsq(Xd[keep], yv[k][keep], rcond=None)[0] for k in keys}
        loo_at.append(float(rs_of(bi, Xopt)[0]))
        rg = rs_of(bi, Xg)
        jj = int(np.argmax(desir_c(rg, (INV["y_w1"](Xg @ bi["y_w1"]) + INV["y_w2"](Xg @ bi["y_w2"])) / 2)))
        loo_loc.append((float(Gc.freq_kHz[jj]), float(Gc.amp_V[jj])))
    robust["loo_rs_at_opt"] = (min(loo_at), max(loo_at))
    robust["loo_amp"] = (min(v[1] for v in loo_loc), max(v[1] for v in loo_loc))
    robust["loo_freq"] = (min(v[0] for v in loo_loc), max(v[0] for v in loo_loc))

    # observed vs predicted at every tested setting, including validation runs
    obs = df.groupby(["freq_kHz", "amp_V", "point_type"], as_index=False).agg(
        Rs_observed=("Rs_observed", "mean"), Rs_sd=("Rs_observed", "std"), n=("Rs_observed", "size"),
        dt_observed=("dt_ms", "mean"))
    obs.loc[obs.point_type != "center", "point_type"] = np.where(
        obs.point_type[obs.point_type != "center"].str.startswith("validation"), "validation", "design")
    obs["x_freq"], obs["x_amp"] = code(obs.freq_kHz, FL, sc), code(obs.amp_V, AL, sc)
    P = predict(obs[["x_freq", "x_amp"]])
    obs["Rs_predicted"], obs["dt_predicted"] = P.Rs_pred.values, P.dt_ms.values
    obs[["Rs_low95", "Rs_high95"]] = rs_ci(obs)
    obs["inside_CI"] = (obs.Rs_observed >= obs.Rs_low95) & (obs.Rs_observed <= obs.Rs_high95)

    cen = D[D.point_type == "center"]
    # physics check: dt ~ f^a A^-b
    phys = smf.ols("np.log(dt_ms) ~ np.log(freq_kHz) + np.log(amp_V)", data=D).fit()

    # ---------------- outputs
    xl = os.path.join(a.outdir, "ccd_analysis.xlsx")
    cols = ["freq_kHz", "amp_V", "A_over_f", "Rs_pred", "Rs_low95", "Rs_high95", "Rs_selection_adjusted",
            f"PI95_mean_of_{a.confirm_n}_low", f"PI95_mean_of_{a.confirm_n}_high", "dt_ms",
            f"fwhm_{c1}_ms", f"fwhm_{c2}_ms", "fwhm_mean_ms", "t_latest_ms", "desirability"] + ([
            "signal_rel"] if has_area else []) + ["grid_freq_kHz", "grid_amp_V"]
    with pd.ExcelWriter(xl, engine="openpyxl") as wr:
        FIT.round(4).to_excel(wr, sheet_name="model_fit", index=False)
        COEF.round(5).to_excel(wr, sheet_name="coefficients", index=False)
        ANOVA.round(5).to_excel(wr, sheet_name="anova", index=False)
        OPT[cols].round(3).to_excel(wr, sheet_name="optimum")
        obs.round(3).to_excel(wr, sheet_name="observed_vs_predicted", index=False)
        if PRED is not None:
            PRED.drop(columns=["x_freq", "x_amp"]).round(3).to_excel(wr, sheet_name="predictions", index=False)
        good[["freq_kHz", "amp_V", "A_over_f", "Rs_pred", "dt_ms", "t_latest_ms"]].round(3).to_excel(wr, sheet_name="near_optimal_region", index=False)
        pd.DataFrame({"term": phys.params.index, "exponent": phys.params.values,
                      "ci_low": phys.conf_int()[0].values, "ci_high": phys.conf_int()[1].values,
                      "low-field theory": ["", "+1", "-2"]}).round(3).to_excel(wr, sheet_name="physics_check", index=False)
        pd.DataFrame({"item": ["coding", "Rs", "CI", "optimum"], "value": [
            f"{sc}: x = (ln v - ln mid) / ((ln hi - ln lo)/2)" if sc == "log" else "linear: x = (v - mid)/((hi - lo)/2)",
            "1.18*|dt|/(FWHM1+FWHM2), from the modeled ln dt and ln FWHMs",
            f"95% parametric bootstrap from the coefficient covariance ({a.boot} draws)",
            f"rounded to {a.settable_decimals} decimal(s) and re-evaluated there; grid_freq_kHz / grid_amp_V = "
            f"unrounded grid optimum"]}).to_excel(wr, sheet_name="notes", index=False)
        df.to_excel(wr, sheet_name="data", index=False)

    n = a.grid
    fq, am = G.freq_kHz.values.reshape(n, n), G.amp_V.values.reshape(n, n)
    panels = [("dt_ms", f"Δt {c2} − {c1} (ms)", "Blues", "%.1f"),
              (f"fwhm_{c1}_ms", f"FWHM {c1} (ms)", "Greens", "%.1f"),
              (f"fwhm_{c2}_ms", f"FWHM {c2} (ms)", "Oranges", "%.1f"),
              ("Rs_pred", "Rs (from modeled Δt and FWHMs)", "viridis", "%.2f"),
              ("t_latest_ms", "latest drift time (ms)", "Purples", "%.0f")]
    if has_area:
        panels.append(("signal_rel", "signal, weaker compound (rel.)", "magma", "%.2f"))
    fig, axes = plt.subplots(2, 3, figsize=(17, 10), constrained_layout=True)
    src = {"dt_ms": "y_dt", f"fwhm_{c1}_ms": "y_w1", f"fwhm_{c2}_ms": "y_w2", "t_latest_ms": "y_tlate",
           "signal_rel": "y_a1"}
    fa = f".{a.settable_decimals}f"
    for ax, (col, title, cmap, fmt) in zip(axes.ravel(), panels):
        if col == "signal_rel" and min(M["y_a1"].f_pvalue, M["y_a2"].f_pvalue) > 0.05:
            title += "\nNOT significant (p > 0.05): signal does not depend on the settings"
        elif col in src and M[src[col]].f_pvalue > 0.05:
            title += "\nNOT significant (p > 0.05)"
        Z = G[col].values.reshape(n, n)
        cs = ax.contourf(fq, am, Z, levels=16, cmap=cmap)
        ax.clabel(ax.contour(fq, am, Z, levels=8, colors="k", linewidths=0.5), fmt=fmt, fontsize=7)
        fig.colorbar(cs, ax=ax)
        bad = ((am / fq) > max_af).astype(float)
        if bad.any():
            ax.contourf(fq, am, bad, levels=[0.5, 1.5], colors="none", hatches=["//"])
            ax.contour(fq, am, bad, levels=[0.5], colors="r", linewidths=1.5, linestyles=":")
        ax.scatter(D.freq_kHz, D.amp_V, c="w", edgecolors="k", s=50, zorder=3)
        if col == "Rs_pred":
            ax.scatter(best.freq_kHz, best.amp_V, marker="*", s=280, c="w", edgecolors="k", zorder=4, clip_on=False,
                       label=f"max Rs {best.Rs_pred:.2f} at {best.freq_kHz:{fa}} kHz / {best.amp_V:{fa}} V")
            ax.scatter(bestD.freq_kHz, bestD.amp_V, marker="D", s=90, c="gold", edgecolors="k", zorder=4, clip_on=False,
                       label=f"RECOMMENDED {bestD.freq_kHz:{fa}} kHz / {bestD.amp_V:{fa}} V (Rs {bestD.Rs_pred:.2f}, FWHM {bestD.fwhm_mean_ms:.2f} ms)")
            ax.legend(fontsize=7, loc="lower left")
        if sc == "log":
            ax.set_xscale("log"); ax.set_yscale("log"); ax.minorticks_off()
        ax.set_xticks(FL); ax.set_xticklabels([f"{v:g}" for v in FL])
        ax.set_yticks(AL); ax.set_yticklabels([f"{v:g}" for v in AL])
        ax.set_xlabel("TW frequency (kHz)"); ax.set_ylabel("TW amplitude (V)"); ax.set_title(title)
    for ax in axes.ravel()[len(panels):]:
        ax.axis("off")
    fig.suptitle(f"Face-centered CCD, {c1}/{c2}: response surfaces (hatched = A/f > {max_af}, surfing risk)")
    fig.savefig(os.path.join(a.outdir, "ccd_response_surfaces.png"), dpi=140)
    plt.close(fig)

    fig, axes = plt.subplots(1, 4, figsize=(18, 4.3), constrained_layout=True)
    pv = predict(V[["x_freq", "x_amp"]]) if len(V) else None
    for ax, (y, o, p) in zip(axes[:3], [("y_dt", "dt_ms", "dt_ms"), ("y_w1", f"fwhm_{c1}_ms", f"fwhm_{c1}_ms"),
                                         ("y_w2", f"fwhm_{c2}_ms", f"fwhm_{c2}_ms")]):
        m = M[y]
        ax.scatter(INV[y](m.fittedvalues), INV[y](m.model.endog), edgecolors="k", label="design runs")
        if pv is not None:
            ax.scatter(pv[p], V[o], marker="*", s=150, c="r", edgecolors="k", label="validation")
        lo, hi = ax.get_xlim(); ax.plot([lo, hi], [lo, hi], "k--", lw=1)
        ax.set_title(f"{R[y].replace('ln ', '')} (ms)\nR²={m.rsquared:.3f}  Q²={q2(m):.3f}", fontsize=10)
        ax.set_xlabel("predicted"); ax.set_ylabel("observed"); ax.legend(fontsize=7)
    ax = axes[3]
    xs = np.arange(len(obs))
    ax.errorbar(xs, obs.Rs_predicted, yerr=[obs.Rs_predicted - obs.Rs_low95, obs.Rs_high95 - obs.Rs_predicted],
                fmt="o", color="grey", capsize=3, label="predicted ±95% CI")
    ax.scatter(xs, obs.Rs_observed, c=np.where(obs.point_type == "validation", "r", "C0"), edgecolors="k",
               zorder=3, s=50, label="observed (red = validation)")
    ax.set_xticks(xs); ax.set_xticklabels([f"{f:g}/{v:g}" for f, v in zip(obs.freq_kHz, obs.amp_V)], rotation=60, fontsize=8)
    ax.set_ylabel("Rs"); ax.set_title("Rs predicted vs observed"); ax.legend(fontsize=7)
    fig.savefig(os.path.join(a.outdir, "ccd_diagnostics.png"), dpi=140)
    plt.close(fig)

    # ---------------- text report
    L = []
    L.append(f"Face-centered CCD analysis  ({c1} vs {c2})   sheet: {a.sheet}")
    L.append(f"Design runs fitted: {len(D)} ({len(cen)} center replicates); validation runs: {len(V)}")
    if len(cen) > 1:
        L.append(f"Center replicates: Rs {cen.Rs_observed.mean():.3f} ± {cen.Rs_observed.std():.3f} (SD); "
                 f"drift-time CV {c1} {100 * cen[f't_{c1}_ms'].std() / cen[f't_{c1}_ms'].mean():.2f}%, "
                 f"{c2} {100 * cen[f't_{c2}_ms'].std() / cen[f't_{c2}_ms'].mean():.2f}%")
        drift = max(100 * cen[f"t_{c}_ms"].std() / cen[f"t_{c}_ms"].mean() for c in (c1, c2))
        if drift > 1.0:
            L.append("  WARNING: center drift times vary by more than 1%; instrument drift may bias the models.")
    L.append("\nModel fit (full quadratic, coded factors):")
    L.append(FIT.round(4).to_string(index=False))
    if (FIT.set_index("response").loc[R["y_dt"], "Q2 (predicted R2)"]) < 0.5:
        L.append("  WARNING: the dt model predicts poorly (Q2 < 0.5).")
    L.append(f"\nPhysics check: dt ~ f^{phys.params.iloc[1]:.2f} * A^{phys.params.iloc[2]:.2f}  (low-field theory f^1 A^-2)")
    L.append("\nWidth models: " + ", ".join(
        f"{c} FWHM {TR[k]} (Q2 log {width_q2[k]['log']:.3f}, linear {width_q2[k]['linear']:.3f})"
        for k, c in (("y_w1", c1), ("y_w2", c2))) + f"  [--width-model {a.width_model}]")
    L.append(f"\nOptimum inside the design (A/f <= {max_af}, f <= {fmax} kHz), rounded to settable values:")
    L.append(OPT[cols].round(3).to_string())
    L.append(f"\nSettings predicted within {a.near} of the maximum Rs: f {good.freq_kHz.min():.1f}-{good.freq_kHz.max():.1f} kHz, "
             f"A {good.amp_V.min():.1f}-{good.amp_V.max():.1f} V, A/f {good.A_over_f.min():.2f}-{good.A_over_f.max():.2f}")
    for nm in ("x_freq", "x_amp"):
        if best[nm] >= G[nm].max() - 0.03 or best[nm] <= G[nm].min() + 0.03:
            L.append(f"  Note: the maximum Rs is on the edge of the tested {nm[2:]} range; the true optimum may lie outside it.")
    for nm in ("x_freq", "x_amp"):
        if bestD[nm] >= G[nm].max() - 0.03 or bestD[nm] <= G[nm].min() + 0.03:
            L.append(f"  Note: the recommended setting is on the edge of the tested {nm[2:]} range (inside the box, so it is "
                     f"interpolated, not extrapolated; going beyond it would need new design runs).")
    L.append("\nObserved vs predicted Rs:")
    L.append(obs[["freq_kHz", "amp_V", "point_type", "n", "Rs_observed", "Rs_predicted", "Rs_low95", "Rs_high95", "inside_CI"]]
             .round(3).to_string(index=False))
    o = OPT.loc["recommended"]
    L.append(f"\nUncertainty of the optimum (parametric bootstrap, {a.opt_boot} re-fits):")
    L.append(f"  location of the recommended setting (5-95%): frequency {loc_rng['freq_5']:.1f}-{loc_rng['freq_95']:.1f} kHz, "
             f"amplitude {loc_rng['amp_5']:.1f}-{loc_rng['amp_95']:.1f} V")
    L.append(f"  selection bias: choosing the optimum from a fitted surface is optimistic by about {optimismD:.3f} in Rs "
             f"(max-Rs point: {optimism:.3f}); selection-adjusted Rs at the recommended setting = {o.Rs_selection_adjusted:.2f}")
    if PRED is not None:
        L.append("\nPredictions at your settings (--predict; pre-specified, so no selection adjustment):")
        for r_ in PRED.itertuples():
            L.append(f"  {r_.freq_kHz:g} kHz / {r_.amp_V:g} V (A/f {r_.A_over_f:.3f}{'' if r_.inside_design else ', OUTSIDE the design: extrapolated'}): "
                     f"Rs {r_.Rs_pred:.2f} (95% CI {r_.Rs_low95:.2f}-{r_.Rs_high95:.2f}); mean of {a.confirm_n} new pairs expected in "
                     f"{getattr(r_, f'PI95_mean_of_{a.confirm_n}_low'):.2f}-{getattr(r_, f'PI95_mean_of_{a.confirm_n}_high'):.2f}")
    L.append("\nRobustness of the recommended setting:")
    L.append(f"  other width transform ({robust['alt_transform']['y_w1']}/{robust['alt_transform']['y_w2']}): "
             f"Rs {robust['alt_rs_at_opt']:.2f} at the recommended setting; its own recommended setting is "
             f"{robust['alt_opt'][0]:.1f} kHz / {robust['alt_opt'][1]:.1f} V (Rs {robust['alt_opt'][2]:.2f})")
    L.append(f"  leaving out each design run in turn: Rs at the recommended setting {robust['loo_rs_at_opt'][0]:.2f}-"
             f"{robust['loo_rs_at_opt'][1]:.2f}; refitted recommendation moves within {robust['loo_freq'][0]:.0f}-"
             f"{robust['loo_freq'][1]:.0f} kHz, {robust['loo_amp'][0]:.1f}-{robust['loo_amp'][1]:.1f} V")
    L.append(f"\nRECOMMENDED setting (use for confirmation and final runs): {o.freq_kHz:{fa}} kHz / {o.amp_V:{fa}} V "
             f"(A/f {o.A_over_f:.3f}); predicted Rs {o.Rs_pred:.2f}, mean FWHM {o.fwhm_mean_ms:.2f} ms "
             f"({c1} {o[f'fwhm_{c1}_ms']:.2f}, {c2} {o[f'fwhm_{c2}_ms']:.2f}), latest peak {o.t_latest_ms:.0f} ms.")
    L.append(f"  Criterion: desirability with weights Rs {w[0]:g}, narrow peaks {w[1]:g}, speed {w[2]:g}, signal {w[3]:g}; "
             f"Rs ramp {a.rs_min:g} -> {rs_hi:.2f}.")
    L.append(f"  Maximum predicted Rs is {best.Rs_pred:.2f} at {best.freq_kHz:{fa}} kHz / {best.amp_V:{fa}} V "
             f"(mean FWHM {best.fwhm_mean_ms:.2f} ms): {best.Rs_pred - o.Rs_pred:+.3f} in Rs versus the recommended setting.")
    L.append(f"\nConfirmation: run {a.confirm_n} back-to-back pairs at {o.freq_kHz:{fa}} kHz / {o.amp_V:{fa}} V.")
    L.append(f"  The model is confirmed if the MEAN Rs of those {a.confirm_n} pairs falls inside "
             f"{o[f'PI95_mean_of_{a.confirm_n}_low']:.2f}-{o[f'PI95_mean_of_{a.confirm_n}_high']:.2f} "
             f"(95% prediction interval: model uncertainty + run-to-run noise + selection bias).")
    L.append(f"  (95% CI of the model mean itself: {o.Rs_low95:.2f}-{o.Rs_high95:.2f}; it does not include the scatter of new runs.)")
    L.append(f"\nOutputs in {a.outdir}/: ccd_analysis.xlsx, ccd_response_surfaces.png, ccd_diagnostics.png, ccd_report.txt")
    txt = "\n".join(L)
    open(os.path.join(a.outdir, "ccd_report.txt"), "w").write(txt)
    print(txt)


# ============================================================================ simulate
def cmd_simulate(a):
    """Fake but realistic SLIM data (power-law drift times, amplitude curvature in widths). Testing only."""
    meta = read_meta(a.sheet)
    c1, c2 = meta["compounds"]
    df = pd.read_excel(a.sheet, sheet_name="run_sheet")
    info = pd.read_excel(a.sheet, sheet_name="design_info")
    rng = np.random.default_rng(a.seed)
    f, A = df.freq_kHz.to_numpy(float), df.amp_V.to_numpy(float)
    fm, Am = meta["freq"][1], meta["amp"][1]
    t1 = a.t_ref * (f / fm) ** 1.5 * (Am / A) ** 2.2
    t2 = t1 * a.ratio
    lnA = np.log(A / Am)
    w1 = t1 / 58 * (1 + 2.5 * lnA ** 2)
    w2 = t2 / 42 * (1 + 1.2 * lnA ** 2) * (1 + 8 * np.clip(A / f - 0.36, 0, None))
    nz = lambda s: 1 + s * rng.standard_normal(len(df))
    df[f"t_{c1}_ms"], df[f"t_{c2}_ms"] = (t1 * nz(0.004)).round(2), (t2 * nz(0.004)).round(2)
    df[f"fwhm_{c1}_ms"], df[f"fwhm_{c2}_ms"] = (w1 * nz(0.04)).round(3), (w2 * nz(0.04)).round(3)
    df[f"area_{c1}"], df[f"area_{c2}"] = (8e6 * nz(0.12)).round(0), (5.8e7 * nz(0.12)).round(0)
    df["notes"] = "SIMULATED - not real data"
    entry = resp_cols(c1, c2) + ["data_file", "notes"]
    write_sheet(df, info, a.out, entry)
    print(f"Wrote {a.out} (SIMULATED data, for testing only)")


# ============================================================================ CLI
def build_parser():
    """The command-line parser (also used by slim_ccd_gui.py, so both always share the same options)."""
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sp = p.add_subparsers(dest="cmd", required=True)

    d = sp.add_parser("design", help="make the randomized run sheet", formatter_class=argparse.ArgumentDefaultsHelpFormatter)
    d.add_argument("--compounds", nargs=2, required=True, metavar=("FIRST", "SECOND"),
                   help="the two compounds to separate (names must appear in the acquisition names)")
    d.add_argument("--freq", nargs=3, type=float, required=True, metavar=("LOW", "MID", "HIGH"), help="TW frequency levels, kHz")
    d.add_argument("--amp", nargs=3, type=float, required=True, metavar=("LOW", "MID", "HIGH"), help="TW amplitude levels, V")
    d.add_argument("--scale", choices=["log", "linear"], default="log", help="factor coding")
    d.add_argument("--centers", type=int, default=5, help="center replicates (5 gives 4 df of pure error)")
    d.add_argument("--extra", nargs=2, type=float, action="append", default=[], metavar=("FREQ", "AMP"),
                   help="validation run outside/inside the design, not used in the fit (repeatable)")
    d.add_argument("--frame-ms", type=float, required=True, help="IMS frame, same for every run")
    d.add_argument("--release-ms", type=float, default=5, help="release time added to the frame for the cycle time")
    d.add_argument("--freq-max", type=float, default=40, help="SLIM maximum TW frequency, kHz")
    d.add_argument("--amp-min", type=float, default=1, help="SLIM minimum TW amplitude, V")
    d.add_argument("--amp-max", type=float, default=100, help="SLIM maximum TW amplitude, V")
    d.add_argument("--max-a-over-f", type=float, default=0.43,
                   help="surfing limit A/f (V/kHz): the highest ratio that still separated in screening")
    d.add_argument("--ref-t-ms", type=float, help="measured drift time of the main peak at --ref-freq/--ref-amp "
                                                  "(turns on the frame check)")
    d.add_argument("--ref-freq", type=float, default=35); d.add_argument("--ref-amp", type=float, default=10)
    d.add_argument("--exp-freq", type=float, default=1.5, help="drift time ~ f^exp_freq (1.5 measured on this SLIM)")
    d.add_argument("--exp-amp", type=float, default=2.2, help="drift time ~ A^-exp_amp (2.2 measured on this SLIM)")
    d.add_argument("--last-peak-ratio", type=float, default=1.5, help="latest peak you need / main peak drift time")
    d.add_argument("--frame-margin", type=float, default=1.1, help="frame must exceed margin x predicted last peak")
    d.add_argument("--fixed", nargs="*", default=[], metavar="KEY=VALUE",
                   help='fixed conditions to record, e.g. "RF=220 V" "gas=He" "pressure=3.0 Torr"')
    d.add_argument("--seed", type=int, default=1, help="random seed for the run order")
    d.add_argument("--out", default="ccd_run_sheet.xlsx")
    d.set_defaults(func=cmd_design)

    e = sp.add_parser("extract", help="pick peaks from exported drift spectra and fill the sheet",
                      formatter_class=argparse.ArgumentDefaultsHelpFormatter)
    e.add_argument("--sheet", required=True); e.add_argument("--data", nargs="+", required=True,
                                                              help="folder(s) or CSV files of exported drift spectra")
    e.add_argument("--out", required=True, help="filled run sheet to write (the input sheet is not changed)")
    e.add_argument("--peak", nargs="*", default=[], metavar="COMPOUND=RULE",
                   help="which peak to take: tallest (default), first or last (among peaks >= --min-height)")
    e.add_argument("--window", nargs="*", default=[], metavar="COMPOUND=LO:HI",
                   help="only look for that compound's peak between LO and HI ms")
    e.add_argument("--min-height", type=float, default=0.2, help="for first/last: minimum height relative to the tallest")
    e.add_argument("--run-regex", default=r"_(\d+)(?:\.\d+)?$",
                   help="regex that captures the run number from the acquisition name")
    e.add_argument("--plots", default="peak_picks", help="folder for the peak-pick plot and table")
    e.add_argument("--smooth", choices=["sg", "boxcar3", "none"], default="sg",
                   help="trace smoothing used to find peaks and half-height points: Savitzky-Golay, 3-point moving average, or none")
    e.add_argument("--sg-window", type=int, default=5,
                   help="Savitzky-Golay window (odd, points). Keep it no wider than the narrowest FWHM in points")
    e.add_argument("--sg-order", type=int, default=2, help="Savitzky-Golay polynomial order")
    e.set_defaults(func=cmd_extract)

    z = sp.add_parser("analyze", help="fit the models and find the optimum", formatter_class=argparse.ArgumentDefaultsHelpFormatter)
    z.add_argument("--sheet", required=True); z.add_argument("--outdir", default="ccd_results")
    z.add_argument("--rs-min", type=float, default=1.5, help="Rs below this has zero desirability")
    z.add_argument("--rs-target", type=float, default=None,
                   help="Rs at or above this has full desirability (default: the maximum predicted Rs)")
    z.add_argument("--weights", nargs="+", type=float, default=[2, 1, 0, 0], metavar="W",
                   help="desirability weights RS NARROW SPEED SIGNAL (narrow = small mean FWHM). The desirability "
                        "optimum is the RECOMMENDED setting. Three values are read as the old RS SPEED SIGNAL")
    z.add_argument("--settable-decimals", type=int, default=1,
                   help="round the reported optimum (amplitude and frequency) to this many decimals and evaluate it there")
    z.add_argument("--near", type=float, default=0.03, help="report settings predicted within this of the max Rs")
    z.add_argument("--max-a-over-f", type=float, help="override the surfing limit stored in the sheet")
    z.add_argument("--grid", type=int, default=81); z.add_argument("--boot", type=int, default=4000)
    z.add_argument("--predict", nargs=2, type=float, action="append", default=[], metavar=("FREQ", "AMP"),
                   help="also report predicted Rs, CI and confirmation interval at this setting (repeatable)")
    z.add_argument("--width-model", choices=["log", "auto", "linear"], default="log",
                   help="model FWHM as ln(FWHM) (default; validated by the Nov 9, 2026 confirmation runs) or FWHM; "
                        "auto keeps the one with the higher Q2")
    z.add_argument("--confirm-n", type=int, default=3, help="number of confirmation pairs for the prediction interval")
    z.add_argument("--opt-boot", type=int, default=300, help="bootstrap re-fits for selection bias and optimum location")
    z.set_defaults(func=cmd_analyze)

    s = sp.add_parser("simulate", help="fill a sheet with fake data (testing only)")
    s.add_argument("--sheet", required=True); s.add_argument("--out", default="ccd_SIMULATED.xlsx")
    s.add_argument("--t-ref", type=float, default=270, help="first compound drift time at the center, ms")
    s.add_argument("--ratio", type=float, default=1.068, help="drift-time ratio second/first compound")
    s.add_argument("--seed", type=int, default=1)
    s.set_defaults(func=cmd_simulate)
    return p


def run(argv):
    """Run one command given as a list of strings, e.g. ['analyze', '--sheet', 'x.xlsx']."""
    a = build_parser().parse_args(argv)
    a.func(a)


def main():
    p = build_parser()
    argv = sys.argv[1:]
    if not argv:
        if RUN_ARGS:
            print("No command-line arguments; using RUN_ARGS from the top of the script:\n  " + " ".join(RUN_ARGS) + "\n")
            argv = list(RUN_ARGS)
        else:
            p.print_help()
            print("\nNothing to run: give a command (design, extract, analyze or simulate) on the command line,\n"
                  "in PyCharm under Run > Edit Configurations > Parameters, or fill in RUN_ARGS at the top of this file.\n"
                  "For a point-and-click window, run slim_ccd_gui.py instead.")
            return
    a = p.parse_args(argv)
    a.func(a)


if __name__ == "__main__":
    main()
