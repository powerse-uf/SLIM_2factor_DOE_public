# SLIM-CCD: Face-centered CCD for SLIM traveling-wave separations

`slim_ccd.py` designs, extracts and analyzes a two-factor face-centered central composite design (CCD) of traveling-wave (TW) frequency × TW amplitude, for separating two compounds by SLIM ion mobility–mass spectrometry. It models the drift-time difference (Δdt) and the peak width (FWHM) of each compound, calculates resolution (Rs), and recommends the frequency and amplitude that give high resolution with narrow peaks, within the instrument's frequency limit and the surfing limit.

`slim_ccd_gui.py` is a point-and-click window for the same steps.

This repository accompanies [paper citation and DOI, to be added]. It contains the D-fructose/D-allose data used in that work.

## Files

| File | Contents |
|---|---|
| `slim_ccd.py` | The program (version 1.7): `design`, `extract`, `analyze` and `simulate` (simulate is for testing only). |
| `slim_ccd_gui.py` | The graphical interface. Keep it in the same folder as `slim_ccd.py`. |
| `data/oct29_doe/oct29_run_sheet.xlsx` | The run sheet of the Oct 29, 2026 design, in the order the runs were acquired. |
| `data/oct29_doe/DOE_1.csv` … `DOE_15.csv` | Exported arrival-time distributions (m/z 179, [M − H]⁻) of D-allose and D-fructose for runs 1–15. Runs 1–13 are the design; runs 14 and 15 are the validation runs at 15 V. |
| `LICENSE` | License terms. |

## Install

Python 3.9 or newer, then:

```bash
pip install numpy pandas scipy statsmodels patsy matplotlib openpyxl
```

The GUI uses tkinter, which is included with most Python installations.

## Reproduce the fructose/allose result

From the repository folder:

```bash
python slim_ccd.py extract --sheet data/oct29_doe/oct29_run_sheet.xlsx --data data/oct29_doe --out oct29_filled.xlsx
python slim_ccd.py analyze --sheet oct29_filled.xlsx --outdir oct29_results
```

`oct29_results/ccd_report.txt` should end with:

```
RECOMMENDED setting (use for confirmation and final runs): 30.0 kHz / 11.8 V (A/f 0.393); predicted Rs 2.08 ...
```

In the GUI, the **Start** tab has a button that runs the same example from values stored in the program.

## Use it for your own compound pair

1. **Screen first.** Sweep TW amplitude at two or three frequencies with a long acquisition frame. From these runs, find:
   - the surfing limit: the highest A/f (V/kHz) at which the pair still separates;
   - the low-amplitude edge, where peaks become too broad;
   - the latest peak you need, which sets the frame.
2. **Design.**

   ```bash
   python slim_ccd.py design --compounds first second --freq LOW MID HIGH --amp LOW MID HIGH \
       --frame-ms 1000 --max-a-over-f 0.43 --out ccd_run_sheet.xlsx
   ```

   This writes a randomized run sheet: 8 grid points and 5 center replicates, plus optional validation runs (`--extra FREQ AMP`). It flags any run past the surfing limit or likely to fall outside the frame.
3. **Acquire.** Follow the sheet in run order, acquiring both compounds back to back at each setting. Each acquisition name must contain the compound name and end in `_<run number>`, for example `DOE_allose_7.d`. Export each arrival-time distribution as CSV.
4. **Extract.**

   ```bash
   python slim_ccd.py extract --sheet ccd_run_sheet.xlsx --data exports/ --out ccd_filled.xlsx
   ```

   This picks each peak and fills the sheet. Open `peak_picks/peak_picks.png` to check every pick.
5. **Analyze.**

   ```bash
   python slim_ccd.py analyze --sheet ccd_filled.xlsx --outdir ccd_results
   ```

   The output is a report, contour maps, diagnostics and an Excel workbook. Confirm the recommended setting with the number of pairs given in the report.

Every command lists its options with `-h`, for example `python slim_ccd.py analyze -h`.

## Method summary

- **Design and coding.** Face-centered CCD (α = 1), with both factors coded on a log scale.
- **Peak extraction.**
  - Peaks are located on a 5-point, second-order Savitzky–Golay smoothed trace.
  - The apex comes from a parabola through the top three points.
  - The FWHM comes from a cubic spline and is corrected for the smoothing by a Gaussian calibration at the data's bin width.
- **Models.** ln Δdt and ln FWHM of each compound are each fitted by ordinary least squares with a full second-order model. Rs = 1.18 Δdt/(FWHM₁ + FWHM₂) is calculated from the modeled responses.
- **Model checks.** R², leave-one-out Q², ANOVA, lack of fit against the center replicates, and 95% intervals by parametric bootstrap.
- **Optimum.** Found with a Derringer desirability function: Rs weight 2, narrow-peak weight 1. It is restricted to f ≤ 40 kHz and A/f ≤ the surfing limit, and rounded to 0.1 kHz and 0.1 V. Its predicted Rs is corrected for selection bias.

## Citation

If you use this code or data, please cite: [paper citation and DOI, to be added].

## AI assistance

The code was written with the assistance of a generative AI tool (Claude Opus 5.5, Anthropic). The authors reviewed the code and validated it on simulated designs with known responses before applying it to the experimental data.

## License

See `LICENSE`.
