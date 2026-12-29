#!/usr/bin/env python3
"""
slim_ccd_gui.py - point-and-click window for slim_ccd.py (face-centered CCD for SLIM TW separations).

Put this file in the same folder as slim_ccd.py and press Run (or: python slim_ccd_gui.py).
Everything is done by slim_ccd.py; this window only collects the settings, checks them as you type,
runs the commands, and shows the results. Uses tkinter, which comes with Python.

Tabs
  Start     run the built-in fructose/allose example (real Oct 29, 2026 data)
  Design    compounds, SLIM limits, surfing limit, levels, IMS frame -> randomized run sheet (live checks)
  Extract   exported drift-spectrum CSVs -> peaks picked -> filled run sheet (+ plot of every pick)
  Analyze   filled run sheet -> models, optimum with 95% CI, contour maps, report
  Results   view the report and figures
"""
import contextlib
import glob
import importlib.util
import json
import math
import os
import queue
import shlex
import subprocess
import sys
import threading
import traceback
import warnings
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

os.environ.setdefault("MPLBACKEND", "Agg")          # figures are written to files, never shown by matplotlib
HERE = os.path.dirname(os.path.abspath(__file__))
SETTINGS_FILE = os.path.join(HERE, "slim_ccd_gui_settings.json")
GUI_VERSION = "1.6"
# optimization settings whose meaning or default changed in 1.6; not restored from settings saved by older versions
OPT_KEYS_16 = ("rs_min", "rs_target", "w_rs", "w_narrow", "w_speed", "w_sig")

# ---------------------------------------------------------------------------------------------------
# WHERE TO FIND slim_ccd.py  (edit this line if you keep the scripts somewhere else)
# A folder (searched for slim_ccd.py or a renamed copy) or the full path of the script itself.
# Searched first; then the folder last chosen in the window; then the folder this file is in.
# ---------------------------------------------------------------------------------------------------
ENGINE_PATH = "/Users/esabella/PyCharmMiscProject/SLIM optimization/2-Factor"

# Fructose/allose setup used on Oct 29, 2026 (the defaults, and the built-in example)
DEFAULTS = {
    "workdir": HERE,   # replaced at start-up by the folder slim_ccd.py was found in
    "c1": "allose", "c2": "fructose",
    "freq_max": "40", "amp_min": "1", "amp_max": "100", "max_af": "0.43",
    "f_lo": "30", "f_mid": "35", "f_hi": "40", "a_lo": "8", "a_mid": "10", "a_hi": "12.5",
    "scale": "log", "centers": "5", "seed": "1",
    "ref_t": "290", "ref_f": "35", "ref_a": "10", "ratio": "1.45", "exp_f": "1.5", "exp_a": "2.2",
    "margin": "1.1", "frame": "1000", "release": "5",
    "extra": "35/15, 40/15",
    "fixed": "RF amplitude=220 V (top and bottom)\nRF frequency=1.2 MHz (low mass)\ngas=helium\npressure=3.0 Torr\n"
             "concentration=25 uM\ninfusion=15 uL/min direct\npolarity=negative\nion=m/z 179 [M-H]-\n"
             "EyeOn m/z setting=1700\nacquisition=1 min, spectra summed\nfill time=fixed",
    "design_out": "ccd_run_sheet.xlsx",
    "x_sheet": "ccd_run_sheet.xlsx", "x_data": "exports", "x_out": "ccd_filled.xlsx", "x_plots": "peak_picks",
    "rule1": "tallest", "rule2": "tallest", "win1": "", "win2": "", "min_height": "0.2",
    "smooth": "sg", "sg_window": "5", "sg_order": "2",
    "a_sheet": "ccd_filled.xlsx", "a_outdir": "ccd_results", "rs_min": "1.5", "rs_target": "",
    "w_rs": "2", "w_narrow": "1", "w_speed": "0", "w_sig": "0", "near": "0.03",
    "width_model": "log", "confirm_n": "3", "predict": "",
}

# Measured Oct 29, 2026 (1000 ms frame, RF 220 V, He 3.0 Torr). Fructose = main peak F3.
# Peak metrics from slim_ccd.py v1.4 extract (Savitzky-Golay 5-point/order 2; FWHM corrected by calibration).
# run, freq kHz, amp V, type, t_allose, fwhm_allose, area_allose, t_fructose, fwhm_fructose, area_fructose
OCT29 = [
    (1, 35, 10, "center", 271.388, 6.476, 58189645, 289.736, 5.173, 7977721),
    (2, 40, 10, "face", 329.749, 7.130, 56159264, 350.853, 5.676, 8231703),
    (3, 30, 10, "face", 215.883, 4.412, 59406530, 231.155, 3.693, 7781113),
    (4, 35, 10, "center", 272.562, 6.446, 51220842, 290.726, 4.349, 7355314),
    (5, 40, 8, "corner", 531.522, 13.173, 54158238, 567.015, 10.777, 8037820),
    (6, 30, 12.5, "corner", 128.937, 3.235, 57990747, 138.730, 2.738, 8667420),
    (7, 35, 10, "center", 274.412, 6.332, 53720120, 293.335, 4.133, 7104020),
    (8, 35, 12.5, "face", 167.863, 3.543, 47313846, 180.394, 3.038, 7596375),
    (9, 30, 8, "corner", 358.276, 8.340, 53821130, 382.609, 7.596, 6547887),
    (10, 35, 10, "center", 273.106, 6.513, 60846626, 291.918, 4.709, 7088466),
    (11, 40, 12.5, "corner", 204.496, 4.550, 68667449, 218.608, 3.542, 9101873),
    (12, 35, 8, "face", 437.799, 10.514, 59561222, 466.098, 8.859, 8763689),
    (13, 35, 10, "center", 270.431, 6.257, 65107123, 288.809, 4.872, 9751266),
    (14, 35, 15, "validation (not fitted)", 106.538, 2.682, 71842912, 114.087, 2.175, 10563776),
    (15, 40, 15, "validation (not fitted)", 134.079, 3.115, 72777116, 143.822, 2.636, 11463508),
]

HINTS = {
    "c1": "names must appear in the acquisition names, e.g. DOE_allose_7.d",
    "max_af": "A/f of the last screening setting that still separated (README 3.2)",
    "ref_t": "main peak of the slower compound",
    "ratio": "latest peak / main peak (fructose F4: 1.40)",
    "exp": "t ~ f^a / A^b (theory 1 / 2)",
    "extra": "freq/amp pairs, comma separated, e.g. 35/15, 40/15 (optional)",
}


# =============================================================================== engine
def _saved_engine_path():
    try:
        return json.load(open(SETTINGS_FILE)).get("engine_path", "")
    except Exception:
        return ""


def find_engine():
    """Load slim_ccd.py (or a renamed copy, version 1.6+) from ENGINE_PATH, the last chosen path, or this folder."""
    cands = []
    for loc in (ENGINE_PATH, _saved_engine_path(), HERE):
        if not loc:
            continue
        loc = os.path.expanduser(loc)
        if os.path.isfile(loc):
            cands.append(loc)
        elif os.path.isdir(loc):
            cands += [os.path.join(loc, "slim_ccd.py")] + sorted(glob.glob(os.path.join(loc, "*.py")))
    for path in cands:
        if not os.path.exists(path) or os.path.abspath(path) == os.path.abspath(__file__):
            continue
        try:
            txt = open(path, encoding="utf-8").read()
        except Exception:
            continue
        if "def cmd_design" in txt and "def build_parser" in txt:
            return load_engine(path)
    return None


def load_engine(path):
    spec = importlib.util.spec_from_file_location("slim_ccd_engine", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    mod.__path_loaded__ = path
    return mod


REQUIRED = ["numpy", "pandas", "scipy", "statsmodels", "patsy", "matplotlib", "openpyxl"]


def missing_packages():
    out = []
    for m in REQUIRED:
        if importlib.util.find_spec(m) is None:
            out.append(m)
    return out


class QueueWriter:
    def __init__(self, q):
        self.q = q

    def write(self, s):
        if s:
            self.q.put(("log", s))

    def flush(self):
        pass


# =============================================================================== GUI
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("SLIM CCD: TW frequency x amplitude optimization")
        self.geometry("1280x900")
        self.minsize(1000, 700)
        self.q = queue.Queue()
        self.busy = False
        self.v = {k: tk.StringVar(value=val) for k, val in DEFAULTS.items() if k != "fixed"}
        self.engine = find_engine()
        self._build()
        saved_engine = _saved_engine_path()
        self._load_settings(SETTINGS_FILE, quiet=True)
        if self.engine is not None and saved_engine != self.engine.__path_loaded__:
            # first start with this script: work in the script's folder
            self.v["workdir"].set(os.path.dirname(self.engine.__path_loaded__))
        if self.engine is None:
            self.after(200, self._ask_engine)
        else:
            self.log(f"Using {self.engine.__path_loaded__} (version {getattr(self.engine, 'VERSION', '?')})\n")
        for k in self.v:
            self.v[k].trace_add("write", lambda *_: self._check_design())
        self._check_design()
        self.after(100, self._poll)
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(300, self._check_packages)

    def _check_packages(self):
        miss = missing_packages()
        if not miss:
            return
        cmd = f'"{sys.executable}" -m pip install ' + " ".join(miss)
        self.log("\nMISSING PACKAGES: " + ", ".join(miss) + "\nInstall them by pasting this into PyCharm's Terminal "
                 "tab (or a Mac Terminal), then restart this window:\n  " + cmd + "\n")
        try:
            self.clipboard_clear(); self.clipboard_append(cmd)
            copied = "\n\nThe command has been copied to the clipboard."
        except Exception:
            copied = ""
        messagebox.showwarning("Missing Python packages",
                               "This Python is missing: " + ", ".join(miss) + "\n\nPaste this into PyCharm's Terminal tab "
                               "(bottom of the window), press Enter, then restart this window:\n\n" + cmd + copied)

    # ------------------------------------------------------------------ layout helpers
    def _entry(self, parent, key, label, row, col=0, width=10, hint=None):
        ttk.Label(parent, text=label).grid(row=row, column=col, sticky="w", padx=4, pady=2)
        e = ttk.Entry(parent, textvariable=self.v[key], width=width)
        e.grid(row=row, column=col + 1, sticky="w", padx=4, pady=2)
        if hint:
            ttk.Label(parent, text=hint, foreground="#666", font=("TkDefaultFont", 9)).grid(
                row=row, column=col + 2, columnspan=4, sticky="w", padx=4)
        return e

    def _path(self, parent, key, label, row, kind="open", types=(("Excel", "*.xlsx"),), width=58):
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", padx=4, pady=3)
        ttk.Entry(parent, textvariable=self.v[key], width=width).grid(row=row, column=1, sticky="we", padx=4, pady=3)

        def browse():
            init = self.resolve(self.v[key].get())
            d = os.path.dirname(init) if not os.path.isdir(init) else init
            if kind == "dir":
                p = filedialog.askdirectory(initialdir=d or self.v["workdir"].get())
            elif kind == "save":
                p = filedialog.asksaveasfilename(initialdir=d, initialfile=os.path.basename(init),
                                                 defaultextension=".xlsx", filetypes=types)
            else:
                p = filedialog.askopenfilename(initialdir=d, filetypes=types + (("All files", "*"),))
            if p:
                self.v[key].set(self.relative(p))
        ttk.Button(parent, text="Browse…", command=browse).grid(row=row, column=2, padx=4)

    def resolve(self, p):
        p = os.path.expanduser(p.strip().strip('"').strip("'"))
        return p if os.path.isabs(p) else os.path.join(self.v["workdir"].get(), p)

    def relative(self, p):
        try:
            r = os.path.relpath(p, self.v["workdir"].get())
            return p if r.startswith("..") else r
        except ValueError:
            return p

    def _build(self):
        top = ttk.Frame(self, padding=(8, 6))
        top.pack(fill="x")
        ttk.Label(top, text="Working folder:").pack(side="left")
        ttk.Entry(top, textvariable=self.v["workdir"], width=80).pack(side="left", padx=4, fill="x", expand=True)
        ttk.Button(top, text="Browse…", command=lambda: self._pick_workdir()).pack(side="left")
        ttk.Label(top, text="  (file names below are relative to this folder)", foreground="#666").pack(side="left")

        pw = ttk.PanedWindow(self, orient="vertical")
        pw.pack(fill="both", expand=True, padx=6, pady=4)
        self.nb = ttk.Notebook(pw)
        pw.add(self.nb, weight=4)
        logf = ttk.LabelFrame(pw, text="Log")
        pw.add(logf, weight=1)
        self.logtxt = tk.Text(logf, height=9, wrap="none", font=("Menlo" if sys.platform == "darwin" else "Courier", 10))
        sb = ttk.Scrollbar(logf, command=self.logtxt.yview)
        self.logtxt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.logtxt.pack(fill="both", expand=True)

        self._tab_start()
        self._tab_design()
        self._tab_extract()
        self._tab_analyze()
        self._tab_results()
        self.status = ttk.Label(self, text="Ready", anchor="w", padding=(8, 2))
        self.status.pack(fill="x")

    def _pick_workdir(self):
        d = filedialog.askdirectory(initialdir=self.v["workdir"].get())
        if d:
            self.v["workdir"].set(d)

    # ------------------------------------------------------------------ Start tab
    def _tab_start(self):
        f = ttk.Frame(self.nb, padding=16)
        self.nb.add(f, text="Start")
        ttk.Label(f, text="Face-centered CCD for SLIM traveling-wave separations",
                  font=("TkDefaultFont", 15, "bold")).pack(anchor="w")
        ttk.Label(f, justify="left", wraplength=1100, text=(
            "Optimizes TW frequency and TW amplitude for separating two compounds. Responses: drift-time "
            "difference, peak width (FWHM) of each compound, and resolution Rs = 1.18·Δt/(FWHM1+FWHM2).\n\n"
            "New here? Run the example first. It fills the folder 'example_fructose_allose' in the working folder "
            "and opens the results.")).pack(anchor="w", pady=(6, 12))

        ex = ttk.LabelFrame(f, text="1.  Try the example (fructose / allose)", padding=10)
        ex.pack(fill="x", pady=4)
        ttk.Button(ex, text="Run example with the REAL Oct 29, 2026 fructose/allose data",
                   command=self.run_example_real).pack(anchor="w", pady=3)
        ttk.Label(ex, foreground="#666", text="13 CCD runs + 2 validation runs at 15 V (v1.6: Savitzky-Golay, log widths). Expected: a flat ridge "
                                              "(A/f ≈ 0.28–0.41); RECOMMENDED 30 kHz / 11.8 V (Rs 2.08, mean FWHM 3.2 ms); max Rs 2.09 at the 40/12.5 corner.").pack(anchor="w")

        nw = ttk.LabelFrame(f, text="2.  Your own compounds", padding=10)
        nw.pack(fill="x", pady=12)
        ttk.Label(nw, justify="left", wraplength=1100, text=(
            "Before designing, run screening samples (README section 3): sweep TW amplitude at 2–3 frequencies "
            "with a long frame to find (a) the surfing limit A/f, (b) the low-amplitude edge, and (c) the latest "
            "peak you need, which sets the IMS frame. Then:\n"
            "   Design  →  run the SLIM in run order  →  Extract  →  Analyze  →  confirm at the optimum.")).pack(anchor="w")
        b = ttk.Frame(nw)
        b.pack(anchor="w", pady=6)
        ttk.Button(b, text="Start a new design  →", command=lambda: self.nb.select(1)).pack(side="left")
        ttk.Button(b, text="Reset all fields to the fructose/allose defaults", command=self._reset).pack(side="left", padx=8)
        ttk.Button(b, text="Load settings…", command=self._load_settings).pack(side="left")
        ttk.Button(b, text="Save settings…", command=self._save_settings_as).pack(side="left", padx=8)

    # ------------------------------------------------------------------ Design tab
    def _tab_design(self):
        outer = ttk.Frame(self.nb, padding=8)
        self.nb.add(outer, text="1 · Design")
        left, right = ttk.Frame(outer), ttk.Frame(outer)
        left.grid(row=0, column=0, sticky="nw", padx=(0, 10))
        right.grid(row=0, column=1, sticky="nw")

        g = ttk.LabelFrame(left, text="Compounds", padding=6); g.pack(fill="x", pady=3)
        self._entry(g, "c1", "First compound", 0, width=14)
        self._entry(g, "c2", "Second compound", 1, width=14, hint=HINTS["c1"])

        g = ttk.LabelFrame(left, text="SLIM limits (hardware)", padding=6); g.pack(fill="x", pady=3)
        self._entry(g, "freq_max", "Max TW frequency (kHz)", 0)
        self._entry(g, "amp_min", "Min TW amplitude (V)", 1)
        self._entry(g, "amp_max", "Max TW amplitude (V)", 2)

        g = ttk.LabelFrame(left, text="From screening: surfing limit", padding=6); g.pack(fill="x", pady=3)
        self._entry(g, "max_af", "Max A/f (V/kHz)", 0, hint=HINTS["max_af"])

        g = ttk.LabelFrame(left, text="Factor levels", padding=6); g.pack(fill="x", pady=3)
        for j, t in enumerate(("low", "middle", "high")):
            ttk.Label(g, text=t).grid(row=0, column=1 + j)
        ttk.Label(g, text="TW frequency (kHz)").grid(row=1, column=0, sticky="w", padx=4)
        ttk.Label(g, text="TW amplitude (V)").grid(row=2, column=0, sticky="w", padx=4)
        for j, k in enumerate(("f_lo", "f_mid", "f_hi")):
            ttk.Entry(g, textvariable=self.v[k], width=8).grid(row=1, column=1 + j, padx=3, pady=2)
        for j, k in enumerate(("a_lo", "a_mid", "a_hi")):
            ttk.Entry(g, textvariable=self.v[k], width=8).grid(row=2, column=1 + j, padx=3, pady=2)
        ttk.Label(g, text="Coding").grid(row=3, column=0, sticky="w", padx=4, pady=(6, 2))
        ttk.Combobox(g, textvariable=self.v["scale"], values=["log", "linear"], width=7, state="readonly").grid(
            row=3, column=1, pady=(6, 2))
        ttk.Label(g, text="Center replicates").grid(row=4, column=0, sticky="w", padx=4)
        ttk.Spinbox(g, from_=2, to=10, textvariable=self.v["centers"], width=6).grid(row=4, column=1)
        ttk.Label(g, text="Random seed").grid(row=5, column=0, sticky="w", padx=4)
        ttk.Entry(g, textvariable=self.v["seed"], width=8).grid(row=5, column=1, pady=2)

        g = ttk.LabelFrame(left, text="Validation runs (measured, not fitted)", padding=6); g.pack(fill="x", pady=3)
        ttk.Entry(g, textvariable=self.v["extra"], width=30).grid(row=0, column=0, sticky="w", padx=4)
        ttk.Label(g, text=HINTS["extra"], foreground="#666", font=("TkDefaultFont", 9)).grid(row=1, column=0, sticky="w", padx=4)

        g = ttk.LabelFrame(right, text="IMS frame", padding=6); g.pack(fill="x", pady=3)
        self._entry(g, "ref_t", "Reference drift time (ms)", 0, hint=HINTS["ref_t"])
        ttk.Label(g, text="  measured at  f (kHz) / A (V)").grid(row=1, column=0, sticky="w", padx=4)
        fr = ttk.Frame(g); fr.grid(row=1, column=1, columnspan=3, sticky="w")
        ttk.Entry(fr, textvariable=self.v["ref_f"], width=6).pack(side="left", padx=4)
        ttk.Label(fr, text="/").pack(side="left")
        ttk.Entry(fr, textvariable=self.v["ref_a"], width=6).pack(side="left", padx=4)
        self._entry(g, "ratio", "Latest-peak ratio", 2, hint=HINTS["ratio"])
        ttk.Label(g, text="Exponents a / b").grid(row=3, column=0, sticky="w", padx=4)
        fr = ttk.Frame(g); fr.grid(row=3, column=1, columnspan=4, sticky="w")
        ttk.Entry(fr, textvariable=self.v["exp_f"], width=6).pack(side="left", padx=4)
        ttk.Label(fr, text="/").pack(side="left")
        ttk.Entry(fr, textvariable=self.v["exp_a"], width=6).pack(side="left", padx=4)
        ttk.Label(fr, text=HINTS["exp"], foreground="#666", font=("TkDefaultFont", 9)).pack(side="left", padx=4)
        self._entry(g, "margin", "Safety margin (x)", 4)
        self._entry(g, "frame", "IMS frame (ms)", 5)
        ttk.Button(g, text="Use suggested frame", command=self._use_suggested).grid(row=5, column=2, sticky="w", padx=4)
        self._entry(g, "release", "Release (ms)", 6, hint="cycle = frame + release")

        g = ttk.LabelFrame(right, text="Fixed conditions (one per line, name=value; saved in the sheet)", padding=6)
        g.pack(fill="x", pady=3)
        self.fixed = tk.Text(g, height=7, width=52, font=("TkDefaultFont", 10))
        self.fixed.insert("1.0", DEFAULTS["fixed"])
        self.fixed.pack(fill="x")

        g = ttk.LabelFrame(right, text="Output", padding=6); g.pack(fill="x", pady=3)
        self._path(g, "design_out", "Run sheet", 0, kind="save", width=34)

        g = ttk.LabelFrame(right, text="Checks (update as you type)", padding=6); g.pack(fill="x", pady=3)
        self.checks = tk.Text(g, height=10, width=64, wrap="word", font=("TkDefaultFont", 10), relief="flat",
                              background=self.cget("background"))
        self.checks.tag_configure("ok", foreground="#1a7f37")
        self.checks.tag_configure("bad", foreground="#c62828", font=("TkDefaultFont", 10, "bold"))
        self.checks.tag_configure("info", foreground="#333")
        self.checks.pack(fill="x")

        b = ttk.Frame(right); b.pack(fill="x", pady=8)
        self.btn_design = ttk.Button(b, text="Create run sheet", command=self.run_design)
        self.btn_design.pack(side="left")
        ttk.Button(b, text="Save settings…", command=self._save_settings_as).pack(side="left", padx=8)
        ttk.Button(b, text="Load settings…", command=self._load_settings).pack(side="left")

    def _num(self, k):
        return float(self.v[k].get().strip())

    def _extras(self):
        out = []
        txt = self.v["extra"].get().strip()
        if not txt:
            return out
        for part in txt.replace(";", ",").split(","):
            part = part.strip()
            if not part:
                continue
            f, a = part.replace(" ", "").split("/")
            out.append((float(f), float(a)))
        return out

    def _design_numbers(self):
        n = {k: self._num(k) for k in ("freq_max", "amp_min", "amp_max", "max_af", "f_lo", "f_mid", "f_hi",
                                       "a_lo", "a_mid", "a_hi", "margin", "frame", "release")}
        n["centers"] = int(float(self.v["centers"].get()))
        n["extras"] = self._extras()
        ref = self.v["ref_t"].get().strip()
        n["ref"] = None if not ref else {k: self._num(k) for k in ("ref_t", "ref_f", "ref_a", "ratio", "exp_f", "exp_a")}
        return n

    def _suggest_frame(self, n):
        if not n["ref"]:
            return None, None
        r = n["ref"]
        pts = [(n["f_hi"], n["a_lo"])] + n["extras"]
        t = max(r["ref_t"] * (f / r["ref_f"]) ** r["exp_f"] * (r["ref_a"] / a) ** r["exp_a"] * r["ratio"] for f, a in pts)
        return t, int(math.ceil(n["margin"] * t / 50.0) * 50)

    def _use_suggested(self):
        try:
            _, s = self._suggest_frame(self._design_numbers())
            if s:
                self.v["frame"].set(str(s))
            else:
                messagebox.showinfo("Frame", "Enter a reference drift time first.")
        except Exception as e:
            messagebox.showerror("Frame", f"Check the numbers: {e}")

    def _check_design(self):
        if not hasattr(self, "checks"):
            return
        T = self.checks
        T.configure(state="normal")
        T.delete("1.0", "end")
        bad = 0

        def line(txt, tag):
            T.insert("end", ("✔ " if tag == "ok" else "✖ " if tag == "bad" else "• ") + txt + "\n", tag)

        try:
            n = self._design_numbers()
        except Exception:
            line("Some numbers are missing or not valid (validation runs as 35/15, 40/15).", "bad")
            T.configure(state="disabled")
            return
        if not self.v["c1"].get().strip() or not self.v["c2"].get().strip() or \
                self.v["c1"].get().strip().lower() == self.v["c2"].get().strip().lower():
            line("Enter two different compound names.", "bad"); bad += 1
        for nm, lv in (("Frequency", (n["f_lo"], n["f_mid"], n["f_hi"])), ("Amplitude", (n["a_lo"], n["a_mid"], n["a_hi"]))):
            if not lv[0] < lv[1] < lv[2]:
                line(f"{nm} levels must increase: low < middle < high.", "bad"); bad += 1
        if n["f_hi"] > n["freq_max"]:
            line(f"High frequency {n['f_hi']:g} kHz is above the SLIM limit {n['freq_max']:g} kHz.", "bad"); bad += 1
        if n["a_lo"] < n["amp_min"] or n["a_hi"] > n["amp_max"]:
            line(f"Amplitudes must stay within {n['amp_min']:g}–{n['amp_max']:g} V.", "bad"); bad += 1
        corner = n["a_hi"] / n["f_lo"]
        tag = "ok" if corner <= n["max_af"] else "bad"
        bad += tag == "bad"
        line(f"Surfing corner {n['f_lo']:g} kHz / {n['a_hi']:g} V: A/f = {corner:.3f} "
             f"{'≤' if tag == 'ok' else '>'} limit {n['max_af']:g}", tag)
        for f, a in n["extras"]:
            if f > n["freq_max"] or not n["amp_min"] <= a <= n["amp_max"]:
                line(f"Validation run {f:g}/{a:g} is outside the SLIM limits.", "bad"); bad += 1
            elif a / f > n["max_af"]:
                line(f"Validation run {f:g}/{a:g}: A/f {a / f:.3f} is past the surfing limit.", "bad"); bad += 1
        t, s = self._suggest_frame(n)
        if t is None:
            line("Frame check off: enter a reference drift time to predict the latest peak.", "info")
        else:
            tag = "ok" if n["margin"] * t <= n["frame"] else "bad"
            bad += tag == "bad"
            line(f"Slowest setting: latest peak predicted at {t:.0f} ms; frame {n['frame']:g} ms "
                 f"{'fits' if tag == 'ok' else 'is TOO SHORT'} (suggested ≥ {s} ms).", tag)
            if tag == "ok" and n["frame"] > 1.6 * s:
                line(f"Frame is much longer than needed ({s} ms would do): fewer frames/min means less signal.", "info")
        pf = 100 * (n["f_hi"] / n["f_mid"] - 1), 100 * (1 - n["f_lo"] / n["f_mid"])
        pa = 100 * (n["a_hi"] / n["a_mid"] - 1), 100 * (1 - n["a_lo"] / n["a_mid"])
        line(f"Spacing: frequency −{pf[1]:.0f}% / +{pf[0]:.0f}%, amplitude −{pa[1]:.0f}% / +{pa[0]:.0f}% around the middle.", "info")
        runs = 8 + n["centers"] + len(n["extras"])
        line(f"{runs} runs ({8} grid + {n['centers']} centers + {len(n['extras'])} validation) = {2 * runs} acquisitions; "
             f"cycle time {n['frame'] + n['release']:g} ms.", "info")
        if bad == 0:
            line("Ready to create the run sheet.", "ok")
        T.configure(state="disabled")
        if hasattr(self, "btn_design"):
            self.btn_design.state(["!disabled"] if bad == 0 else ["disabled"])

    def design_argv(self, out, values=None):
        g = (lambda k: values[k]) if values else (lambda k: self.v[k].get().strip())
        argv = ["design", "--compounds", g("c1"), g("c2"),
                "--freq", g("f_lo"), g("f_mid"), g("f_hi"), "--amp", g("a_lo"), g("a_mid"), g("a_hi"),
                "--scale", g("scale"), "--centers", str(int(float(g("centers")))), "--seed", g("seed"),
                "--frame-ms", g("frame"), "--release-ms", g("release"),
                "--freq-max", g("freq_max"), "--amp-min", g("amp_min"), "--amp-max", g("amp_max"),
                "--max-a-over-f", g("max_af")]
        if g("ref_t"):
            argv += ["--ref-t-ms", g("ref_t"), "--ref-freq", g("ref_f"), "--ref-amp", g("ref_a"),
                     "--last-peak-ratio", g("ratio"), "--exp-freq", g("exp_f"), "--exp-amp", g("exp_a"),
                     "--frame-margin", g("margin")]
        extras_txt = g("extra")
        for part in extras_txt.replace(";", ",").split(","):
            if part.strip():
                f, a = part.replace(" ", "").split("/")
                argv += ["--extra", f, a]
        fixed = values["fixed"] if values else self.fixed.get("1.0", "end")
        lines = [ln.strip() for ln in fixed.splitlines() if ln.strip()]
        lines = [ln if "=" in ln else f"note={ln}" for ln in lines]
        argv += ["--out", out]
        if lines:
            argv += ["--fixed"] + lines
        return argv

    def run_design(self):
        out = self.resolve(self.v["design_out"].get())
        if os.path.exists(out) and not messagebox.askyesno("Overwrite?", f"{out} exists. Overwrite it?"):
            return
        os.makedirs(os.path.dirname(out), exist_ok=True)

        def done(ok):
            if ok:
                self.v["x_sheet"].set(self.relative(out))
                self.status.configure(text=f"Run sheet written: {out}")
                if messagebox.askyesno("Run sheet ready", f"Wrote {out}\n\nOpen it now?"):
                    self.open_file(out)
        self.start([self.design_argv(out)], done)

    # ------------------------------------------------------------------ Extract tab
    def _tab_extract(self):
        f = ttk.Frame(self.nb, padding=10)
        self.nb.add(f, text="2 · Extract")
        ttk.Label(f, wraplength=1150, justify="left", text=(
            "After running the SLIM: export the extracted drift spectrum of every acquisition as CSV into one folder. "
            "Each acquisition name must contain the compound name and end in _<run number>, e.g. DOE_allose_7.d. "
            "Peaks are picked, written into a copy of the run sheet, and every pick is plotted so you can check it. "
            "You can also type values into the sheet by hand and skip this step.")).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 8))
        self._path(f, "x_sheet", "Run sheet (from Design)", 1)
        self._path(f, "x_data", "Folder of exported CSVs", 2, kind="dir")
        self._path(f, "x_out", "Filled sheet to write", 3, kind="save")
        self._path(f, "x_plots", "Folder for peak-pick plots", 4, kind="dir")
        self.v["x_sheet"].trace_add("write", lambda *_: self._refresh_compounds())

        g = ttk.LabelFrame(f, text="Which peak to take (for compounds with several peaks, e.g. conformers)", padding=8)
        g.grid(row=5, column=0, columnspan=4, sticky="we", pady=8)
        ttk.Label(g, text="compound").grid(row=0, column=0, sticky="w")
        ttk.Label(g, text="rule").grid(row=0, column=1, sticky="w")
        ttk.Label(g, text="search window (ms, optional)  lo:hi").grid(row=0, column=2, sticky="w", padx=8)
        self.comp_lbl = []
        for i, (rk, wk) in enumerate((("rule1", "win1"), ("rule2", "win2"))):
            lb = ttk.Label(g, text="?", width=14); lb.grid(row=1 + i, column=0, sticky="w")
            self.comp_lbl.append(lb)
            ttk.Combobox(g, textvariable=self.v[rk], values=["tallest", "first", "last"], width=9,
                         state="readonly").grid(row=1 + i, column=1, sticky="w", pady=2)
            ttk.Entry(g, textvariable=self.v[wk], width=14).grid(row=1 + i, column=2, sticky="w", padx=8)
        ttk.Label(g, text="Min height for first/last (fraction of tallest)").grid(row=3, column=0, columnspan=2, sticky="w", pady=(6, 0))
        ttk.Entry(g, textvariable=self.v["min_height"], width=6).grid(row=3, column=2, sticky="w", padx=8, pady=(6, 0))
        ttk.Label(g, foreground="#666", text="tallest = highest peak (default; fructose main peak F3).  first / last = earliest / latest "
                                             "peak above the min height.").grid(row=4, column=0, columnspan=4, sticky="w", pady=(4, 0))
        sm = ttk.LabelFrame(f, text="Smoothing (used to find peaks and half-height points; widths are corrected for it)", padding=8)
        sm.grid(row=6, column=0, columnspan=4, sticky="we", pady=4)
        ttk.Label(sm, text="Method").grid(row=0, column=0, sticky="w")
        ttk.Combobox(sm, textvariable=self.v["smooth"], values=["sg", "boxcar3", "none"], width=9, state="readonly").grid(
            row=0, column=1, sticky="w", padx=6)
        ttk.Label(sm, text="SG window (odd, points)").grid(row=0, column=2, sticky="w", padx=(16, 0))
        ttk.Entry(sm, textvariable=self.v["sg_window"], width=5).grid(row=0, column=3, sticky="w", padx=6)
        ttk.Label(sm, text="SG order").grid(row=0, column=4, sticky="w", padx=(16, 0))
        ttk.Entry(sm, textvariable=self.v["sg_order"], width=5).grid(row=0, column=5, sticky="w", padx=6)
        ttk.Label(sm, foreground="#666", text="sg = Savitzky-Golay (default 5 points, order 2; keep the window no wider than the "
                                              "narrowest FWHM in points). boxcar3 = 3-point moving average.").grid(
            row=1, column=0, columnspan=6, sticky="w", pady=(4, 0))
        self.btn_extract = ttk.Button(f, text="Extract peaks and fill the sheet", command=self.run_extract)
        self.btn_extract.grid(row=7, column=0, sticky="w", pady=6)
        f.columnconfigure(1, weight=1)
        self._refresh_compounds()

    def _sheet_compounds(self, path):
        try:
            return self.engine.read_meta(path)["compounds"]
        except BaseException:
            return None

    def _refresh_compounds(self):
        if not hasattr(self, "comp_lbl") or self.engine is None:
            return
        comps = self._sheet_compounds(self.resolve(self.v["x_sheet"].get()))
        for lb, c in zip(self.comp_lbl, comps or ["(choose a run sheet)", ""]):
            lb.configure(text=c)

    def run_extract(self):
        sheet, data = self.resolve(self.v["x_sheet"].get()), self.resolve(self.v["x_data"].get())
        out, plots = self.resolve(self.v["x_out"].get()), self.resolve(self.v["x_plots"].get())
        comps = self._sheet_compounds(sheet)
        if not comps:
            return messagebox.showerror("Extract", f"Cannot read a run sheet made by Design:\n{sheet}")
        if not os.path.exists(data):
            return messagebox.showerror("Extract", f"Folder not found:\n{data}")
        argv = ["extract", "--sheet", sheet, "--data", data, "--out", out, "--plots", plots,
                "--min-height", self.v["min_height"].get().strip(),
                "--smooth", self.v["smooth"].get() or "sg", "--sg-window", self.v["sg_window"].get().strip() or "5",
                "--sg-order", self.v["sg_order"].get().strip() or "2"]
        rules = [f"{c}={self.v[k].get()}" for c, k in zip(comps, ("rule1", "rule2"))]
        argv += ["--peak"] + rules
        wins = [f"{c}={self.v[k].get().strip()}" for c, k in zip(comps, ("win1", "win2")) if self.v[k].get().strip()]
        if wins:
            argv += ["--window"] + wins

        def done(ok):
            if ok:
                self.v["a_sheet"].set(self.relative(out))
                self.show_results(plots, prefer="peak_picks.png")
        self.start([argv], done)

    # ------------------------------------------------------------------ Analyze tab
    def _tab_analyze(self):
        f = ttk.Frame(self.nb, padding=10)
        self.nb.add(f, text="3 · Analyze")
        ttk.Label(f, wraplength=1150, justify="left", text=(
            "Fits a full quadratic model to Δt, both FWHMs and drift time (log-coded factors), computes Rs from them "
            "with a 95% bootstrap CI, checks lack of fit with the center replicates, finds the optimum inside the "
            "surfing and frequency limits, and tests the validation runs.")).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 8))
        self._path(f, "a_sheet", "Filled run sheet", 1)
        self._path(f, "a_outdir", "Results folder", 2, kind="dir")
        g = ttk.LabelFrame(f, text="Optimization", padding=8)
        g.grid(row=3, column=0, columnspan=4, sticky="we", pady=8)
        self._entry(g, "rs_min", "Rs minimum (zero desirability below)", 0, width=6)
        self._entry(g, "rs_target", "Rs target (full desirability at/above)", 1, width=6,
                    hint="blank = the maximum predicted Rs (default)")
        ttk.Label(g, text="Weights  Rs / narrow peaks / speed / signal").grid(row=2, column=0, sticky="w", padx=4)
        fr = ttk.Frame(g); fr.grid(row=2, column=1, columnspan=4, sticky="w")
        for k in ("w_rs", "w_narrow", "w_speed", "w_sig"):
            ttk.Entry(fr, textvariable=self.v[k], width=5).pack(side="left", padx=3)
        ttk.Label(fr, foreground="#666", text="default 2/1/0/0: resolution first, then narrow sharp peaks. The desirability optimum is the RECOMMENDED setting").pack(side="left", padx=6)
        self._entry(g, "near", "Near-optimal band (Rs within)", 3, width=6)
        ttk.Label(g, text="Width model").grid(row=4, column=0, sticky="w", padx=4)
        ttk.Combobox(g, textvariable=self.v["width_model"], values=["log", "auto", "linear"], width=7,
                     state="readonly").grid(row=4, column=1, sticky="w", padx=4)
        ttk.Label(g, foreground="#666", text="log = ln(FWHM) (default, confirmed Nov 9). auto = whichever of ln(FWHM) / FWHM predicts left-out runs better (Q2)").grid(
            row=4, column=2, columnspan=4, sticky="w")
        self._entry(g, "confirm_n", "Confirmation pairs planned", 5, width=6,
                    hint="sets the prediction interval for their mean Rs")
        self._entry(g, "predict", "Also predict at (freq/amp)", 6, width=16,
                    hint="optional, e.g. 38/11: Rs and confirmation interval at a setting you chose (not the optimum)")
        b = ttk.Frame(f); b.grid(row=4, column=0, columnspan=4, sticky="w", pady=6)
        self.btn_analyze = ttk.Button(b, text="Analyze", command=self.run_analyze)
        self.btn_analyze.pack(side="left")
        f.columnconfigure(1, weight=1)

    def analyze_argv(self, sheet, outdir, defaults=False):
        g = (lambda k: str(DEFAULTS.get(k, self.v[k].get())).strip()) if defaults else (lambda k: self.v[k].get().strip())
        argv = ["analyze", "--sheet", sheet, "--outdir", outdir, "--rs-min", g("rs_min")]
        if g("rs_target"):
            argv += ["--rs-target", g("rs_target")]
        argv += ["--weights", g("w_rs") or "2", g("w_narrow") or "0", g("w_speed") or "0", g("w_sig") or "0", "--near", g("near"),
                "--width-model", g("width_model") or "log", "--confirm-n", g("confirm_n") or "3"]
        for part in g("predict").replace(";", ",").split(","):
            if part.strip() and "/" in part:
                f, a = part.replace(" ", "").split("/")
                argv += ["--predict", f, a]
        return argv

    def show_optimum(self, outdir):
        """Popup with the optimum, read from the report (so it always matches the engine's output)."""
        p = os.path.join(outdir, "ccd_report.txt")
        if not os.path.exists(p):
            return
        lines = open(p, encoding="utf-8").read().splitlines()
        keep = [ln.strip() for ln in lines if ln.strip().startswith(("Criterion:", "Maximum predicted Rs",
                                                                     "Confirmation:", "The model is confirmed",
                                                                     "Note: the recommended", "selection bias"))]
        rec = next((ln.strip() for ln in lines if ln.strip().startswith("RECOMMENDED setting")), "")
        msg = rec + "\n\n" + "\n".join(keep) + (
            "\n\nThe recommended setting is the face-centered model's multi-response optimum (resolution + narrow "
            "peaks, weights on the Analyze tab). Confirm it with the pairs above, then use it for the final runs.")
        self.log("\n" + "=" * 70 + "\n" + msg + "\n" + "=" * 70 + "\n")
        messagebox.showinfo("CCD optimum", msg)

    def run_analyze(self):
        sheet, outdir = self.resolve(self.v["a_sheet"].get()), self.resolve(self.v["a_outdir"].get())
        if not os.path.exists(sheet):
            return messagebox.showerror("Analyze", f"File not found:\n{sheet}")
        self.start([self.analyze_argv(sheet, outdir)], lambda ok: ok and (self.show_results(outdir), self.show_optimum(outdir)))

    # ------------------------------------------------------------------ examples
    def run_example_real(self):
        ex = os.path.join(self.v["workdir"].get(), "example_fructose_allose")
        os.makedirs(ex, exist_ok=True)
        design = os.path.join(ex, "oct29_run_sheet.xlsx")
        filled = os.path.join(ex, "oct29_filled.xlsx")
        res = os.path.join(ex, "results_oct29_real")
        vals = dict(DEFAULTS)
        jobs = [self.design_argv(design, vals), ("fill_oct29", design, filled), self.analyze_argv(filled, res, defaults=True)]
        self.start(jobs, lambda ok: ok and (self.show_results(res), self.show_optimum(res)))

    @staticmethod
    def fill_oct29(design, filled):
        """Write the measured Oct 29 values into a design sheet (keeps its design_info / _meta)."""
        from openpyxl import load_workbook
        wb = load_workbook(design)
        ws = wb["run_sheet"]
        h = {c.value: c.column for c in ws[1]}
        if ws.max_row - 1 != len(OCT29):
            raise RuntimeError("example design has the wrong number of runs")
        for i, (run, f, a, pt, ta, wa, aa, tf, wf, af) in enumerate(OCT29, start=2):
            vals = {"run_order": run, "freq_kHz": f, "amp_V": a, "point_type": pt, "A_over_f": round(a / f, 3),
                    "t_allose_ms": ta, "fwhm_allose_ms": wa, "area_allose": aa,
                    "t_fructose_ms": tf, "fwhm_fructose_ms": wf, "area_fructose": af,
                    "notes": "measured 2026-10-29 (fructose = main peak F3)"}
            for k, v in vals.items():
                if k in h:
                    ws.cell(i, h[k]).value = v
        wb.save(filled)
        print(f"Filled {filled} with the measured Oct 29, 2026 fructose/allose values (15 runs).")

    # ------------------------------------------------------------------ Results tab
    def _tab_results(self):
        f = ttk.Frame(self.nb, padding=6)
        self.nb.add(f, text="Results")
        left = ttk.Frame(f); left.pack(side="left", fill="y")
        self.res_dir = tk.StringVar(value="")
        ttk.Label(left, textvariable=self.res_dir, wraplength=260, foreground="#666").pack(anchor="w")
        self.fit_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(left, text="Fit image to window", variable=self.fit_var, command=self._show_selected).pack(anchor="w", pady=4)
        self.res_list = tk.Listbox(left, width=34, height=30, exportselection=False)
        self.res_list.pack(fill="y", expand=True, pady=4)
        self.res_list.bind("<<ListboxSelect>>", lambda e: self._show_selected())
        b = ttk.Frame(left); b.pack(fill="x")
        ttk.Button(b, text="Open file", command=lambda: self._open_selected()).pack(side="left")
        ttk.Button(b, text="Open folder", command=lambda: self.open_file(self.res_dir.get())).pack(side="left", padx=4)
        ttk.Button(b, text="Choose folder…", command=self._choose_results).pack(side="left")

        right = ttk.Frame(f); right.pack(side="left", fill="both", expand=True, padx=(8, 0))
        self.canvas = tk.Canvas(right, background="white", highlightthickness=0)
        xs = ttk.Scrollbar(right, orient="horizontal", command=self.canvas.xview)
        ys = ttk.Scrollbar(right, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(xscrollcommand=xs.set, yscrollcommand=ys.set)
        ys.pack(side="right", fill="y"); xs.pack(side="bottom", fill="x")
        self.canvas.pack(fill="both", expand=True)
        self.textview = tk.Text(right, wrap="none", font=("Menlo" if sys.platform == "darwin" else "Courier", 10))
        self.canvas.bind("<MouseWheel>", lambda e: self.canvas.yview_scroll(int(-e.delta / (1 if sys.platform == "darwin" else 120)), "units"))
        self._img = None

    def _choose_results(self):
        d = filedialog.askdirectory(initialdir=self.res_dir.get() or self.v["workdir"].get())
        if d:
            self.show_results(d)

    def show_results(self, folder, prefer=None):
        files = sorted(glob.glob(os.path.join(folder, "*.txt"))) + sorted(glob.glob(os.path.join(folder, "*.png"))) + \
            sorted(glob.glob(os.path.join(folder, "*.xlsx"))) + sorted(glob.glob(os.path.join(folder, "*.csv")))
        self.res_dir.set(folder)
        self.res_files = files
        self.res_list.delete(0, "end")
        for p in files:
            self.res_list.insert("end", os.path.basename(p))
        self.nb.select(4)
        pick = 0
        for i, p in enumerate(files):
            if os.path.basename(p) == (prefer or "ccd_report.txt"):
                pick = i
        if files:
            self.res_list.selection_clear(0, "end")
            self.res_list.selection_set(pick)
            self.after(50, self._show_selected)

    def _selected(self):
        s = self.res_list.curselection()
        return self.res_files[s[0]] if s else None

    def _open_selected(self):
        p = self._selected()
        if p:
            self.open_file(p)

    def _show_selected(self):
        p = self._selected()
        if not p:
            return
        if p.endswith(".png"):
            self.textview.pack_forget()
            self.canvas.pack(fill="both", expand=True)
            img = tk.PhotoImage(file=p)
            if self.fit_var.get():
                w = max(self.canvas.winfo_width(), 400)
                k = max(1, math.ceil(img.width() / w))
                img = img.subsample(k, k)
            self._img = img
            self.canvas.delete("all")
            self.canvas.create_image(0, 0, image=img, anchor="nw")
            self.canvas.configure(scrollregion=(0, 0, img.width(), img.height()))
        elif p.endswith((".txt", ".csv")):
            self.canvas.pack_forget()
            self.textview.pack(fill="both", expand=True)
            self.textview.configure(state="normal")
            self.textview.delete("1.0", "end")
            self.textview.insert("1.0", open(p, encoding="utf-8", errors="replace").read())
            self.textview.configure(state="disabled")
        else:
            self.open_file(p)

    @staticmethod
    def open_file(p):
        try:
            if sys.platform == "darwin":
                subprocess.Popen(["open", p])
            elif os.name == "nt":
                os.startfile(p)  # noqa
            else:
                subprocess.Popen(["xdg-open", p])
        except Exception as e:
            messagebox.showerror("Open", str(e))

    # ------------------------------------------------------------------ running jobs
    def log(self, s):
        self.logtxt.insert("end", s)
        self.logtxt.see("end")

    def start(self, jobs, done=None):
        if self.engine is None:
            return messagebox.showerror("slim_ccd.py not found", "Put slim_ccd.py in the same folder as this window's script.")
        if self.busy:
            return messagebox.showinfo("Busy", "Wait for the current step to finish.")
        self.busy = True
        self.status.configure(text="Working…")
        self.config(cursor="watch")
        for j in jobs:
            if isinstance(j, list):
                self.log("\n$ python slim_ccd.py " + shlex.join(j) + "\n")

        def work():
            ok = True
            w = QueueWriter(self.q)
            try:
                with contextlib.redirect_stdout(w), contextlib.redirect_stderr(w), warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    for j in jobs:
                        if isinstance(j, tuple) and j[0] == "fill_oct29":
                            self.fill_oct29(j[1], j[2])
                        else:
                            self.engine.run(j)
            except SystemExit as e:
                ok = e.code in (0, None)
                if not ok:
                    self.q.put(("log", f"\nSTOPPED: {e.code}\n" if isinstance(e.code, str) else "\nSTOPPED (see message above)\n"))
            except Exception:
                ok = False
                self.q.put(("log", "\nERROR:\n" + traceback.format_exc()))
            self.q.put(("done", ok, done))
        threading.Thread(target=work, daemon=True).start()

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "log":
                    self.log(m[1])
                elif m[0] == "done":
                    self.busy = False
                    self.config(cursor="")
                    self.status.configure(text="Done" if m[1] else "Stopped: see the log")
                    if not m[1]:
                        messagebox.showerror("Stopped", "The step did not finish. The log at the bottom says why.")
                    if m[2]:
                        m[2](m[1])
        except queue.Empty:
            pass
        self.after(100, self._poll)

    # ------------------------------------------------------------------ settings
    def _ask_engine(self):
        messagebox.showwarning(
            "slim_ccd.py (version 1.6 or newer) not found",
            f"No copy of slim_ccd.py version 1.6 or newer was found in:\n{ENGINE_PATH}\n{HERE}\n\n"
            "Fix: put the NEW slim_ccd.py in that folder (or paste its contents into your renamed copy, "
            "e.g. 'SLIM 2 factor DOE.py'), then restart this window.\n\n"
            "Or click OK and pick the new script now.")
        start = ENGINE_PATH if os.path.isdir(ENGINE_PATH) else HERE
        p = filedialog.askopenfilename(initialdir=start, filetypes=(("Python", "*.py"),))
        if not p:
            self.status.configure(text="slim_ccd.py not loaded: buttons will not work until it is")
            return
        txt = open(p, encoding="utf-8", errors="replace").read()
        if "def build_parser" not in txt or 'VERSION = "1.' in txt and float(txt.split('VERSION = "')[1].split('"')[0]) < 1.6:
            messagebox.showerror("Old version", f"{os.path.basename(p)} is an older version of slim_ccd.py "
                                 "(before 1.6, which this GUI needs). Replace its contents with the new slim_ccd.py and try again.")
            return
        try:
            self.engine = load_engine(p)
            self.log(f"Using {p} (version {getattr(self.engine, 'VERSION', '?')}); remembered for next time\n")
            self._refresh_compounds()
            json.dump(self._collect(), open(SETTINGS_FILE, "w"), indent=1)
        except Exception as e:
            messagebox.showerror("Could not load", str(e))

    def _collect(self):
        d = {k: v.get() for k, v in self.v.items()}
        if self.engine is not None:
            d["engine_path"] = self.engine.__path_loaded__
        d["fixed"] = self.fixed.get("1.0", "end").rstrip("\n")
        d["gui_version"] = GUI_VERSION
        return d

    def _apply(self, d):
        for k, val in d.items():
            if k in self.v:
                self.v[k].set(val)
        if "fixed" in d:
            self.fixed.delete("1.0", "end")
            self.fixed.insert("1.0", d["fixed"])

    def _reset(self):
        if messagebox.askyesno("Reset", "Reset every field to the fructose/allose defaults?"):
            wd = self.v["workdir"].get()
            self._apply(DEFAULTS)
            self.v["workdir"].set(wd)

    def _save_settings_as(self):
        p = filedialog.asksaveasfilename(initialdir=self.v["workdir"].get(), defaultextension=".json",
                                         initialfile=f"ccd_settings_{self.v['c1'].get()}_{self.v['c2'].get()}.json",
                                         filetypes=(("Settings", "*.json"),))
        if p:
            json.dump(self._collect(), open(p, "w"), indent=1)
            self.status.configure(text=f"Settings saved: {p}")

    def _load_settings(self, path=None, quiet=False):
        p = path or filedialog.askopenfilename(initialdir=self.v["workdir"].get(), filetypes=(("Settings", "*.json"),))
        if not p or not os.path.exists(p):
            return
        try:
            d = json.load(open(p))
            try:
                old = float(d.get("gui_version", "0")) < 1.6
            except ValueError:
                old = True
            if old:
                d = {k: v for k, v in d.items() if k not in OPT_KEYS_16}
                self.log("Settings saved by an older GUI: the optimization weights and Rs ramp were reset to the "
                         "v1.6 defaults (Rs 2 / narrow 1 / speed 0 / signal 0; Rs target = max predicted).\n")
            self._apply(d)
            if not os.path.isdir(self.v["workdir"].get()):
                self.v["workdir"].set(HERE)
            if not quiet:
                self.status.configure(text=f"Settings loaded: {p}")
        except Exception as e:
            if not quiet:
                messagebox.showerror("Load settings", str(e))

    def _on_close(self):
        try:
            json.dump(self._collect(), open(SETTINGS_FILE, "w"), indent=1)
        except Exception:
            pass
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
