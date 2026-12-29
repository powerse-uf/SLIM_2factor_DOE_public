# SLIM_2factor_DOE_public
Face-centered CCD optimization of SLIM TW frequency and amplitude: run design, peak extraction, response-surface models and recommended settings. Public version 1.0. 
Face-centered CCD optimization of SLIM TW frequency and amplitude: run-sheet design, peak extraction, response-surface models and recommended settings.

slim_ccd.py: face-centered CCD for SLIM traveling-wave separations

One Python script that designs, extracts and analyzes a two-factor face-centered central composite design (CCD), TW frequency × TW amplitude, for separating any two compounds on a SLIM. It reports the three responses that matter for a separation: drift-time difference (Δt), peak width (FWHM) of each compound, and resolution (Rs). It then recommends the frequency/amplitude that gives the best resolution with narrow, sharp peaks inside the SLIM's hardware and surfing limits, with a 95% confidence interval and the range a confirmation run should fall in.

Version 1.6 (Nov 10, 2026: Savitzky–Golay smoothing; log-width models; recommended setting = resolution + narrow peaks. GUI updated Nov 16). The math is validated against a textbook CCD, independent re-derivation, known-truth simulations and Monte Carlo coverage tests; see section 10 and validate/. Applied to the Oct 29, 2026 fructose/allose data: a flat ridge of near-equivalent settings at A/f ≈ 0.28–0.41 V/kHz (Rs ≈ 2.0–2.2), confirmed on Nov 9 at 30 kHz / 11 V (Rs 1.92 ± 0.12). Recommended setting (v1.6): 30 kHz / 11.8 V (Rs 2.08, mean FWHM 3.2 ms).

Files

File	What it is
slim_ccd.py	the engine: design, extract, analyze (and simulate, used by the validation tests)
slim_ccd_gui.py	point-and-click window for the same steps (section 1b)
validate/	validation scripts and their results (section 10)
1. Install (once)

Python 3.9 or newer, then:

pip install numpy pandas scipy statsmodels patsy matplotlib openpyxl
Put slim_ccd.py in a working folder. Every command has built-in help:

python slim_ccd.py -h
python slim_ccd.py design -h
Running from PyCharm (or another IDE's Run button). The Run button starts the script with no arguments. There are two ways to give it a command:

Fill in RUN_ARGS near the top of the script: uncomment one line, edit the file names, and press Run.
Or open Run → Edit Configurations…, type the command in Script parameters (e.g. analyze --sheet ccd_filled.xlsx --outdir ccd_results), and set Working directory to your data folder.
From a terminal, quote file names that contain spaces: python "SLIM 2 factor DOE.py" analyze --sheet ccd_filled.xlsx.

1b. Point-and-click window (recommended for new users)

slim_ccd_gui.py is a window for the same tool. Put it in the same folder as slim_ccd.py (a renamed copy such as SLIM 2 factor DOE.py also works) and press Run in PyCharm, or run python slim_ccd_gui.py. It uses tkinter, which comes with Python.

Tab	What it does
Start	Runs the built-in example with the real Oct 29, 2026 fructose/allose data (reproduces the recommended 30 kHz / 11.8 V, Rs 2.08). Results go to example_fructose_allose/ in the working folder.
1 · Design	Compounds, SLIM limits, surfing limit, levels, IMS frame, validation runs, fixed conditions. Checks update as you type: the surfing corner, the predicted latest peak vs. the frame (with a suggested frame), level spacing and run count. Problems turn red, and the Create button stays off until they are fixed.
2 · Extract	Choose the run sheet and the folder of exported CSVs, set which peak to take for each compound, and fill the sheet. The peak-pick plot opens automatically.
3 · Analyze	Fits the models and opens the report and figures. A popup shows the RECOMMENDED setting and its confirmation interval. The weights row (Rs / narrow peaks / speed / signal, default 2 / 1 / 0 / 0) sets what "best" means; leave the Rs target blank to use the maximum predicted Rs.
Results	Shows the report, contour maps and diagnostics, with buttons to open files and folders.
All fields start at the fructose/allose values.
Settings are saved when you close the window and reloaded next time. Settings saved by a GUI older than v1.6 keep everything except the optimization weights and Rs ramp, which are reset to the v1.6 defaults (the log says so). The example button always uses the defaults. Save settings… / Load settings… keep one file per compound pair; Reset returns to the fructose/allose defaults.
File names are relative to the working folder at the top of the window. Browse… avoids typing paths with spaces.
The Log at the bottom shows each step as the equivalent command line, so you can repeat any step without the window.
2. The workflow at a glance

Step	Where	Command	Output
1. Make the run sheet	computer	design	Excel run sheet, randomized
2. Acquire	SLIM	—	one drift-spectrum export per acquisition
3. Pick peaks, fill sheet	computer	extract (or type values by hand)	filled run sheet + plot of every pick
4. Fit and optimize	computer	analyze	models, contour maps, optimum, report
3. Before you design: screening runs (surfing limit, edges, IMS frame)

A CCD only finds the best setting inside the box you give it, and it only works if every run in that box separates and fits in the frame. So before the CCD, run a short screening series for the compound pair. It sets three things:

The surfing limit, which becomes --max-a-over-f.
The edges of the useful window, which give the --freq and --amp levels.
The IMS frame, which becomes --frame-ms, plus the values for the frame check (--ref-t-ms, --last-peak-ratio).
The fructose/allose screening used 29 runs (5–30 V at 5–40 kHz). About 15–30 runs is typical.

3.1 Set up the screening runs

Use the same fixed conditions you will use in the CCD: gas, pressure, RF frequency and amplitude, concentration, flow, m/z window, polarity, acquisition time, fill time. Screening edges measured under different conditions do not transfer.
Use a long frame while screening (e.g. 2000 ms, or longer at low amplitude) so nothing is cut off. You are looking for the latest peak, and you cannot see it if it falls past the end of the frame.
Acquire both compounds back to back at each setting, and run a short stabilization first: alternate the compounds at one setting until drift times change by less than 0.5%.
Also run any compound that should fall between the pair, if the pair brackets a larger set (fructose and allose bracket the other monosaccharides). The frame then covers the whole set.
For each acquisition, record frequency, amplitude, A/f, the apex drift time and FWHM of each compound, Δt, Rs, the latest peak's drift time, signal, and whether the pair separated (Y/N). extract can fill most of this if you name files as in section 5.
3.2 Amplitude sweeps: find the low edge and the surfing edge

At 2–3 frequencies spanning the range you might use (e.g. low, middle and maximum frequency), step the TW amplitude from low to high in ~20–25% steps (e.g. 5, 6, 8, 10, 12.5, 15, 20 V).

Low-amplitude edge (too slow). As amplitude drops, drift times grow roughly as 1/A² and peaks broaden.

The edge is where peaks become too broad, signal per minute drops, or the latest peak needs an impractically long frame.
For fructose/allose, 5 V needed 1–2 s frames, so the CCD started at 8 V; even 8 V gave lower Rs than 10 V because the peaks broadened.
Surfing edge (too fast). As amplitude rises at a fixed frequency, the ions eventually ride the wave ("surf") instead of slipping through it. The signs are:

drift times stop following f/A² and drop sharply toward the transit time;
both compounds arrive at the same time (Δt → 0) as one sharp, narrow peak;
Rs collapses.
Record the last setting that still separated. Its A/f (V/kHz) is the surfing limit, --max-a-over-f. For fructose/allose it was 0.43 (15 V at 35 kHz); above that they co-eluted. Because surfing is controlled mainly by A/f, one limit covers all frequencies. Check it at at least two frequencies.

Do not collect or model data past the surfing onset. The quadratic models cannot describe the jump, and the script restricts the optimum to A/f ≤ the limit.
Resolution usually starts falling before full surfing. For fructose/allose, Rs dropped from ~1.9 to 1.5–1.7 between A/f 0.36 and 0.43. Put the CCD's high-amplitude corner a little inside the limit rather than right on it.
Frequency edges.

High: the SLIM maximum (40 kHz on our system), set with --freq-max.
Low: at a given amplitude, lower frequency means higher A/f, so it surfs sooner. The low frequency level is usually set by keeping the (low frequency, high amplitude) corner under the surfing limit.
3.3 Choose the CCD levels from the screening data

Plot Rs against A/f for all screening runs. The best separation is usually a band of A/f values, not one point; for fructose/allose it was ~0.25–0.35.
Put the middle levels (center point) where Rs was best and signal was good.
Put the low/high levels about ±15% in frequency and ±20–25% in amplitude around the middle. Fructose/allose used 30/35/40 kHz × 8/10/12.5 V.
Check the two critical corners:
Surfing corner (low frequency, high amplitude): A_high / f_low must be ≤ the surfing limit. Fructose/allose: 12.5/30 = 0.42 ≤ 0.43.
Slowest corner (high frequency, low amplitude): the latest peak must fit in the frame (section 3.4).
Optional: add 1–2 validation runs (--extra) just outside the box in the direction you are unsure about, e.g. one step higher in amplitude. They test whether the model's prediction holds there. Fructose/allose used 35/15 and 40/15.
3.4 Determine the IMS frame

The frame is the recording window. With a fixed fill time it does not change the ion packet size, but it must contain every peak you need at every setting in the design.

Find the latest peak you need in the screening traces, for each compound. Include minor conformers or late features you want to keep, not just the main peak.

Fructose has a late peak F4 at ~1.40 × its main peak (F3).
Allose has a small late peak at ~2.1 × its main peak.
Measure its ratio to the main peak. That is --last-peak-ratio, e.g. 1.45 to cover fructose F4.

Predict the slowest corner (highest frequency, lowest amplitude) from a measured reference run:

t_last ≈ t_ref × (f / f_ref)^a × (A_ref / A)^b × last-peak-ratio

Low-field theory gives a = 1, b = 2.
Measured on our SLIM in He at 3.0 Torr: a ≈ 1.5, b ≈ 2.2 (--exp-freq, --exp-amp).
Estimate a and b for your own compounds from the screening runs:
import numpy as np, pandas as pd, statsmodels.formula.api as smf
s = pd.read_csv("screening.csv")          # columns: freq_kHz, amp_V, t_ms (main peak), separated (Y/N)
s = s[s.separated == "Y"]                 # surfing runs do not follow the power law
m = smf.ols("np.log(t_ms) ~ np.log(freq_kHz) + np.log(amp_V)", data=s).fit()
print(m.params)                           # slope on ln f = a ; slope on ln A = -b
Set the frame to at least 1.1 × t_last and round up (e.g. to 50 or 100 ms). Fructose/allose: the latest peak at 40 kHz / 8 V was F4 at 809 ms, so the frame was 1000 ms (cycle 1005 ms with the 5 ms release).

Use the same frame for every run in the CCD. Then signal (area) compares directly between runs. EyeOn sums frames, so area scales with frames per minute; mixing frame lengths mixes that effect with the factors.

Do not make the frame much longer than needed. A longer frame means fewer frames per minute and less summed signal. Once the optimum is known, a shorter frame fitted to that one setting can roughly double the counts for routine use.

Let the script check it. Give the reference values to design:

--frame-ms 1000 --ref-t-ms 290 --ref-freq 35 --ref-amp 10 --last-peak-ratio 1.45
Every run gets a pred_last_peak_ms and a frame_check; runs that may not fit are flagged red. After acquisition, extract notes any peak "cut by the end of the frame". If you see that, lengthen the frame and repeat those runs.

3.5 Dry-run the design

Run design with the candidate levels and look at surf_check and frame_check before going to the instrument. If anything is flagged, adjust the levels or the frame and run design again. This costs nothing.

3.6 Keep everything else fixed

Everything you are not optimizing stays fixed for the whole CCD: RF amplitude, gas, pressure, concentration, flow rate, m/z window, polarity, acquisition time, fill time, frame. Record these with --fixed so they travel with the sheet.

If your SLIM method has other TW sections (e.g. TT), set them the same way you did during screening for every run, and note it with --fixed.
4. Step 1: design

python slim_ccd.py design \
    --compounds fructose allose \
    --freq 30 35 40 --amp 8 10 12.5 \
    --frame-ms 1000 --release-ms 5 \
    --freq-max 40 --amp-min 1 --amp-max 100 --max-a-over-f 0.43 \
    --ref-t-ms 290 --ref-freq 35 --ref-amp 10 --last-peak-ratio 1.45 \
    --extra 35 15 --extra 40 15 \
    --fixed "RF=220 V" "gas=He" "pressure=3.0 Torr" "conc=25 uM" "flow=15 uL/min" "mode=neg, m/z 179" \
    --out ccd_run_sheet.xlsx
What you get (ccd_run_sheet.xlsx):

13 design runs: 8 grid points plus 5 center replicates. Centers are spread through the run order (first, last and in between) so drift shows up in them instead of in the factor effects.
Optional validation runs (--extra FREQ AMP). These are acquired the same way but not used to fit; the analysis tests its predictions against them.
acquire_first / acquire_second: both compounds are acquired back to back at each setting, and the order is randomized. This matters: on Oct 28 the two sugars were run in separate blocks, and instrument drift between the blocks made Δt unusable.
Checks per run: surf_check (A/f vs the surfing limit) and frame_check (predicted latest peak vs the frame). Anything flagged is red.
design_info sheet: all settings and fixed conditions, plus a _meta row the analysis reads (do not edit it).
Change --seed for a different random order.

Compound names must be unique words that appear in your acquisition names, e.g. glucose and galactose, not glc in one place and glucose in another.

5. Step 2: acquire on the SLIM

Run a stabilization check first: alternate the two compounds at the center setting until each one's drift time changes by less than 0.5% between consecutive injections.
Go through the sheet in run_order. At each run, set the TW frequency and amplitude, then acquire acquire_first followed by acquire_second.
Flush the line between compounds. On Oct 29 a small amount of allose carried over into the fructose acquisitions.
Name each acquisition PREFIX_compound_run.d, e.g. DOE_fructose_7.d, DOE_allose_7.d. The extract step reads the compound name and the run number (the last _number) from the name.
Export the extracted drift spectrum for your ion (e.g. m/z 179 [M−H]⁻) of each acquisition as CSV. One file per run with both traces works, and so does one file per acquisition.
6. Step 3: extract peaks

python slim_ccd.py extract --sheet ccd_run_sheet.xlsx --data exports/ --out ccd_filled.xlsx
Reads every CSV in exports/ (UTF-16 or UTF-8; the "#Drift Spectrum: …" header format), matches each trace to its run and compound, and fills apex drift time, FWHM and area.
Smoothing (v1.4): Savitzky–Golay, 5 points, 2nd order (--smooth sg --sg-window 5 --sg-order 2, the default). It is used only to locate peaks and their half-height points. --smooth boxcar3 (the 3-point moving average of v1.2–v1.3) and --smooth none are also available.
Keep the Savitzky–Golay window no wider than the narrowest FWHM in points. At 0.70 ms bins the 15 V peaks are only ~3–4 points wide; 7–11-point windows widen them by 25–80% before correction.
Peak metrics:
Apex: parabola through the top three smoothed points (bias < 0.03 ms).
FWHM: half-height crossings of a cubic spline through the smoothed trace, stopped at the valley if a neighboring peak overlaps. It is then corrected for the chosen filter with a calibration computed for that filter at the actual bin width: noise-free Gaussians are smoothed and measured the same way, and the relation is inverted. The reported FWHM is that of the unsmoothed peak.
Validated on Gaussian peaks at 0.70 ms bins with counting noise: FWHM bias within ±0.2% from 2.5 to 13 ms, scatter ~1.1–1.5% at typical signal. On tailing peaks (exponentially modified Gaussians, tail up to 1.2 σ) it stays within 0.9%, the least distortion of the filters tested; this is why Savitzky–Golay 5/2 is the default.
Area: raw counts between the 5%-height points (bias about −1 to −1.5%).
History: v1.2 used no width correction (+5% at 4.5 ms, +18% at 2.5 ms); v1.3 used an analytic correction for the 3-point average (+2.5% at 2.5 ms). Re-extract older data with v1.4 so all widths are measured the same way.
The smoothing used is written into the filled sheet (design_info → "peak extraction") and into peak_picks.csv.
Always open peak_picks/peak_picks.png. A triangle marks the picked peak of each compound in every run.
Compounds with more than one peak (conformers, anomers, adducts) need a rule for which peak is "the" peak:

--peak fructose=tallest            # default: the tallest peak
--peak fructose=last               # latest peak at least --min-height (0.2) of the tallest
--peak glucose=first               # earliest such peak
--window fructose=250:330          # only search 250-330 ms (use for one setting at a time)
For fructose the main peak (F3) is the tallest in every run, so the default works.

You can also skip extract and type the values by hand into the yellow columns (t_<compound>_ms, fwhm_<compound>_ms, area_<compound>).

7. Step 4: analyze

python slim_ccd.py analyze --sheet ccd_filled.xlsx --outdir ccd_results
Options:

Option	Default	What it does
--rs-min, --rs-target	1.5, max predicted Rs	desirability ramp for Rs (0 at rs-min, 1 at rs-target)
--weights RS NARROW SPEED SIGNAL	2 1 0 0	desirability weights. NARROW favors a small mean FWHM of the two peaks. The desirability optimum is the recommended setting. Signal is 0 because, with a constant frame, it did not depend on the settings. Three values are read as the old RS SPEED SIGNAL (no narrowness).
--width-model log|auto|linear	log	model FWHM as ln(FWHM) (default since v1.5) or FWHM. auto keeps whichever has the higher Q² (leave-one-out prediction). Log was made the default because confirmation runs at 30 kHz / 11 V matched it (Rs 1.92 vs predicted 2.08), while the untransformed model, chosen by Q², predicted peaks ~9% too narrow at that edge setting (Rs 2.22).
--predict FREQ AMP	—	also report Rs, its CI and the confirmation interval at your own setting (repeatable), e.g. --predict 38 11
--confirm-n	3	number of confirmation pairs you plan; sets the prediction interval for their mean
--opt-boot	300	bootstrap re-fits used for the selection-bias correction, the optimum's location uncertainty and the robustness checks
--near	0.03	report the band of settings predicted within this of the maximum Rs
--max-a-over-f	from the sheet	override the surfing limit stored by design
--grid, --boot	81, 4000	grid points per factor for the search; bootstrap draws for the Rs CI
Outputs in ccd_results/:

File	What it shows
ccd_report.txt	the summary: center-point stability, model fits, recommended and maximum-Rs settings with CIs, observed vs predicted, robustness, confirmation interval
ccd_response_surfaces.png	contour maps of Δt, FWHM of each compound, Rs, drift time, signal (hatched = past the surfing limit)
ccd_diagnostics.png	predicted vs observed for Δt and widths, and Rs at every tested setting with its 95% CI
ccd_analysis.xlsx	model fit, coefficients, ANOVA, optimum, observed vs predicted, near-optimal region, physics check, data
How the models work

Frequency and amplitude are coded on a log scale, because TW drift time scales as a power law (t ∝ f^a/A^b).
Each of ln Δt, FWHM₁, FWHM₂ (log or untransformed, see --width-model) and ln drift time gets a full quadratic: x_f, x_A, x_f·x_A, x_f², x_A².
Rs is calculated from the modeled Δt and widths: Rs = 1.18·Δt/(FWHM₁+FWHM₂). These three are measured precisely, so this is much more precise than fitting Rs directly, which is reported only as a cross-check.
The 95% CI on Rs comes from a parametric bootstrap of the three models. The draws are multivariate-t with the residual degrees of freedom (7 for a 13-run CCD). In Monte Carlo tests this gave 96–99% coverage; plain normal draws gave only 91–95%.
Selection bias ("winner's curse"). The optimum picked from a fitted surface is systematically optimistic: about +0.09 in Rs for the Oct 29 data (v1.6, recommended and maximum-Rs settings alike). The report estimates this by bootstrap (refit, re-optimize, compare) and gives a selection-adjusted Rs. In Monte Carlo tests the remaining bias was +0.007.
Confirmation interval. A 95% prediction interval for the mean of n new pairs. It combines model uncertainty, the run-to-run scatter of the new runs, and the selection bias. In Monte Carlo tests the mean of 3 simulated confirmation pairs fell inside it 98% of the time.
Lack of fit uses the pure error from the center replicates. Q² is the leave-one-out predicted R².
How to read it

Center replicates. The drift-time CV should be below ~1%. Above that, the report warns that drift may bias the models.
Model fit. For Δt and widths you want R² > 0.95, Q² > 0.8, and lack of fit p > 0.05.
Optimum. Two rows:
recommended: the desirability optimum, a weighted geometric mean of Rs (ramped from --rs-min to the maximum predicted Rs) and peak narrowness (mean FWHM, scaled from the widest to the narrowest over the allowed region), plus speed and signal if you weight them. This is the setting to confirm and use for final runs. The selection-bias correction, the location uncertainty, the robustness checks and the confirmation interval are all computed for this row, re-optimizing the same criterion in every bootstrap refit.
maximum Rs: the highest predicted Rs. On a flat ridge this is often a corner and only marginally higher in Rs (Oct 29: +0.014 at 40/12.5 V, with 27% wider peaks).
Why narrowness is a separate goal: Rs is a ratio, so broad peaks that are far apart score the same as narrow peaks that are close together. Narrow peaks give better precision of the drift time, better separation from minor peaks (fructose F2), and shorter frames.
If the recommended setting sits on the edge of the tested range, the report says so. It is still interpolated, not extrapolated. If Rs is still clearly rising toward that edge, shift the levels and run another CCD in that direction. If the surface is flat there (as on Oct 29, where 30 kHz is the low-frequency edge and lower frequency would push A/f into surfing), the edge setting is fine.
Near-optimal region. The settings predicted within 0.03 of the maximum Rs, all statistically equivalent in Rs. The recommended setting is the one in or near this band with the narrowest peaks (or whatever the weights favor).
Validation runs. If the observed Rs falls inside the prediction CI, the model holds there.
Uncertainty of the optimum. The 5–95% range of where the optimum lands across bootstrap re-fits. A wide frequency range with a narrow amplitude range means a ridge: amplitude matters, frequency barely does.
Robustness. Two checks on the recommended setting:
its Rs under the other width transform;
its Rs when each design run is left out in turn. If both stay close to the prediction, the recommendation is safe even when the exact location of the maximum is not.
Confirmation. The report ends with the setting to confirm and the interval the mean Rs of your n confirmation pairs should fall in. Use that interval, not the CI of the model mean, which leaves out the scatter of new runs. For a setting you chose yourself, use --predict instead.
8. Worked example (Oct 29, 2026, fructose/allose)

Levels	30/35/40 kHz × 8/10/12.5 V; frame 1000 ms; RF 220 V; He 3.0 Torr
Peak metrics	v1.4 extract (Savitzky–Golay 5/2, calibrated FWHM)
Center replicates	Rs 1.98 ± 0.10; drift-time CV 0.6%
Model fit	Δt R² 0.996 (Q² 0.97); ln FWHM R² 0.987/0.981 (Q² 0.90/0.95); untransformed FWHM Q² 0.95/0.98
Physics	Δt ∝ f^1.24 A^-1.98
Recommended (v1.6)	30 kHz / 11.76 V (set 11.8 V; A/f 0.39): Rs 2.08 (95% CI 1.88–2.29; selection-adjusted 1.99), FWHM allose 3.44 / fructose 2.88 ms, latest peak 160 ms. Mean of 3 confirmation pairs should fall in 1.75–2.26. Weight sensitivity: frequency stays at 30 kHz and amplitude in 11.6–12.1 V for Rs:narrow weights 1:1 to 3:1 (--rs-min 1.5) or 1:1 to 2:1 (--rs-min 1.8). Weighting narrowness above Rs pushes it to 12.5 V; letting Rs dominate jumps to the 40/12.5 corner. The recommended interval (1.75–2.26) is lower than --predict 30 11.8 (1.83–2.34) because it includes the selection-bias correction.
Optimum (Rs only)	A flat ridge at A/f ≈ 0.28–0.41 (30–40 kHz, 10.3–12.5 V). Log-width model: maximum at the 40/12.5 corner (Rs 2.09), with 30/11 at 2.08 and 38/11 at 2.05. Untransformed-width model: maximum at 30/11.0 (Rs 2.22). The exact maximum is not identifiable; the whole band is equivalent within noise.
Confirmation (Nov 9)	30/11: Rs 1.92 ± 0.12 (log-model interval 1.85–2.33, pass; untransformed-model interval 1.92–2.62, just below). 38/11: 1.92 ± 0.16 (1.87–2.26, pass). 30/11 chosen for narrower peaks (4.1/3.3 vs 5.7/4.8 ms) and better F2/allose separation (0.65 vs 0.49).
Validation	Both 15 V runs inside their intervals; Rs falls above 12.5 V
Next	Confirm the recommended 30 kHz / 11.8 V with 3 back-to-back pairs (pass if the mean Rs is in 1.75–2.26), with a ~400–450 ms frame for the allose late peak
9. Try it on the fructose/allose example

In the window, press Run example with the REAL Oct 29, 2026 fructose/allose data on the Start tab. It writes the Oct 29 run sheet, fills it with the measured values, and analyzes it with the default settings. The popup should show RECOMMENDED setting: 30.0 kHz / 11.76 V. Results go to example_fructose_allose/results_oct29_real/.

10. How the math was validated

validate/validate_ccd.py and validate/mc_coverage.py check slim_ccd.py against independent references. Rerun them after any change to the code.

Test	Reference	Result
A. Textbook benchmark	Montgomery, Design and Analysis of Experiments, chemical-process CCD	coefficients within 0.0015 of published; stationary point (0.389, 0.306) = 86.9 min / 176.5 °F, as published
B. Re-derivation	plain numpy: OLS, standard errors, Type II ANOVA, lack of fit, leave-one-out Q² by actual refitting	all match the script to ≤ 5×10⁻⁶
C. Coding invariance	refit with raw ln units or a geometric-mean center	identical predictions (≤ 10⁻¹³) and optimum
D. Rs formula	base-width definition 2Δt/(w_b1+w_b2) for Gaussians	identical (1.18 = 2√(2 ln 2)/2)
E. Optimizer	continuous constrained optimizer (SLSQP)	same optimum; Rs within 0.0001
F. Known truth	noise-free simulated CCD	exact coefficients and optimum recovered
G. Peak metrics	synthetic Gaussian peaks, 0.70 ms bins, Poisson noise	v1.4 (Savitzky–Golay 5/2, calibrated): apex bias ≤ 0.1 ms; FWHM within ±0.2% from 2.5 to 13 ms; tailing peaks within 0.9%
H. Diagnostics (Oct 29 data)	Shapiro–Wilk, run-order trend, Cook's D, Box–Cox	normal residuals, no drift trend; corners 40/8 and 30/12.5 are influential (high leverage)
I. Robustness (Oct 29 data)	other width transform; leave-one-run-out	Rs stays ≥ 1.94 at the optimum in every variant. v1.6 report at the recommended 30/11.8: 2.16 with untransformed widths, 1.96–2.53 leaving out each run
Monte Carlo (300 simulated CCDs)	known truth with the Oct 29 noise levels	CI coverage 96–99%; confirmation interval 98%; selection bias corrected to +0.007 (run on the maximum-Rs optimum)
11. Troubleshooting

Message	Fix
skipped trace '…' (no compound name or run number)	The acquisition name must contain the compound name and end in _<run>; or set --run-regex
Runs still missing values	A file is missing or misnamed; fill by hand or re-export
peak cut by the end of the frame (notes)	Frame too short for that setting; rerun with a longer frame
FWHM limited by an overlapping peak (notes)	A neighboring peak overlaps; check the plot and consider --peak/--window
Highest frequency … above the SLIM limit	Lower --freq or set --freq-max for your instrument
center drift times vary by more than 1%	Instrument drift; run a stabilization check and repeat
GUI recommends a different setting than expected	Read the report's Criterion: line. If the weights or Rs ramp are not what you meant (e.g. speed weight 1 from old saved settings), fix them on the Analyze tab or press Reset
Rs model "not significant" but Δt/FWHM models are excellent	Normal when Rs is flat across the design (a ridge); use the Rs computed from the Δt/FWHM models
