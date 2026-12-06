# Potentiostat EIS Software Analysis Tool (PC test)

This is a small PC testing GUI for Electrochemical Impedance Spectroscopy (EIS).
It is intended to exercise the UI and plotting workflows on a desktop before
moving the code to a Raspberry Pi and a real potentiostat.

This application is built with tkinter, ttk, matplotlib, and numpy.

![Bode plot of a coated steel sample, with the coating-health bands and the diagnosis](images/bode.png)

## Try it on Windows (no install)

1. Download `EIS-Analysis-Tool-windows.zip` from the [latest release](https://github.com/sourishv/eis-analysis-tool/releases/latest) and unzip it.
2. Run `EIS Analysis Tool.exe`. Windows SmartScreen warns about apps that aren't code-signed: click **More info → Run anyway**.
3. Set **Device** to **Simulated (sample data)**, click **Connect**, then **Run Test**. The app streams a real
   measurement of a coated steel sample and shows the Bode plot, diagnosis and run history.

The Windows build doesn't include the PalmSens SDK. To measure with a real instrument, run from source
(below) with `pypalmsens` installed.

## The app

Pick a device (a PalmSens instrument, or **Simulated (sample data)**), connect, and run a test.
The tabs are `Measurement Setup`, `Bode Plot`, `Run History` and `Output Log`.

| Measurement setup | Output log |
|---|---|
| ![Measurement setup: frequency range, amplitude and saved test profiles](images/main_screen.png) | ![Output log of a simulated test run](images/output_log.png) |

## Key features

- Streams each measurement into a Bode (magnitude) plot: |Z| vs frequency, log-log.
- Saved test profiles for measurement parameters. The default `Recommended` profile sweeps 100 kHz to
  0.1 Hz at 50 mV amplitude, 5 points per decade.
- Run history tab with low-frequency impedance trend chart and recent-run table.
- Permanent color bar beside the Bode magnitude axis indicating coating health
  bands (red / yellow / green).
- Simple automated diagnosis based on the low-frequency |Z| value.
- Save the Bode data as CSV (to a flash drive when one is plugged in).
- Export a multi-page PDF report with summary, plots, and run trend history.

## Measurement CSV format

The simulated device replays `11_12_25_test5.csv`, a real measurement in the format the
potentiostat exports. Its columns (exact header names):

- `Frequency (Hz)`
- `Z' (Ω)`   (real part)
- `-Z'' (Ω)` (negative imaginary part as in many instrument exports)
- `Z (Ω)`    (magnitude)
- `-Phase (°)`
- `Time (s)`

The code computes Z_imag = -(`-Z'' (Ω)`) so the Nyquist plot uses `Z' (Ω)` vs
`-Z'' (Ω)` (flipped sign internally). If columns are missing the app will log
an error in the Output Log.

## Diagnosis thresholds

The built-in diagnosis (displayed in the Output Log) uses the low-frequency
magnitude value and the following thresholds:

- |Z| >= 1e7  → "Healthy Coating (Pass)"
- |Z| >= 1e5  → "Coating needs monitoring (Caution)"
- otherwise   → "Defective Coating, needs maintenance (Fail)"

These values are simple heuristics for the PC test app and can be adjusted in
`app.py::diagnose_coating()`.

## Setup and installation

1. Clone the repository:

```powershell
git clone https://github.com/sourishv/eis-analysis-tool.git
cd eis-analysis-tool
```

2. Create and activate a virtual environment (PowerShell):

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

3. Install dependencies:

```powershell
pip install -r requirements.txt
```

## Run the application

With the venv active:

```powershell
python app.py
```

1. Connect the potentiostat over USB (or pair it over Bluetooth) and power it on. To try the app without one,
   pick **Simulated (sample data)** as the device.
2. Launch the app and click **"Connect"**.
3. The app scans PalmSens devices over USB first, then Bluetooth.
4. If connected, click **"Run Test"** to stream and plot EIS data in real time.
5. Read the result on the **Bode Plot** tab and compare runs on **Run History**.

Notes:

- If `target_mac` is set in `app.py`, Bluetooth devices prefer that MAC.
- If the configured MAC is not found and a USB device is present, the app falls back to USB automatically.

## Troubleshooting

- Missing columns: the Output Log will show which required columns are not
  present. Make sure the CSV headers match exactly.
- No plots / blank: verify the CSV contains numeric data and that the venv is
  active so required packages (pandas, numpy, matplotlib) are available.
- No device found after USB connect: unplug/replug the potentiostat, then click
  **"Connect"** again and check the Output Log for discovered devices/interfaces.
- Activation errors on Windows: when creating/activating `.venv` in PowerShell
  you may need to run:

```powershell
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope Process
```

## Exporting plots

- Use the export buttons on each plot tab:
  - `Save to Device` saves CSV data.
  - `Save Report (PDF)` exports a PDF report.
- Bode CSV includes `Frequency (Hz)` and `|Z| (Ohm)`.

## Future work / Raspberry Pi goals

- Run on a Raspberry Pi with a touchscreen beside the potentiostat, for field inspections.
- Add a reproducible dependency lock (e.g., `requirements.lock` or `pip-tools`).
- Improve diagnosis algorithms and add unit tests for data parsing & plotting.
