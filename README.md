# DNDC Calibration Studio

A Windows tool that calibrates the DNDC model (DNDCv.CAN) against observed data.
It runs `DNDC95.exe` repeatedly and uses Bayesian optimization (scikit-optimize)
to tune the `.dnd` parameters you choose. It can fit several outputs at once,
with a weight for each, and can tie one parameter value to every year a crop is grown.

## Publication and video

- [Published paper](https://www.sciencedirect.com/science/article/pii/S1364815226004032)
- [Launch video](https://www.youtube.com/watch?v=Sd6Bv-MKS78)

## Requirements

- Windows, with Python 3.10 or newer (the python.org installer includes tkinter)
- A working DNDC installation in `C:\DNDC`. DNDC is **not** included here.

### The `C:\DNDC` folder

The tool expects DNDC in `C:\DNDC`:

| Path | Purpose |
|---|---|
| `C:\DNDC\DNDC95.exe` | The model, with its DLLs and `Library` folder beside it |
| `C:\DNDC\output_files\` | Where DNDC writes output during calibration |
| `C:\DNDC\calibration_results\<site>\` | Where this tool writes results |

`C:\DNDC` is the default **Root Folder**. You can change it in the window, or with
`root_folder` in a config file, but your DNDC installation, batch file and `.dnd`
file must then work from that location too. This repository can be in any folder.

## Install

Open PowerShell in this folder:

```powershell
python -m venv venv
venv\Scripts\python -m pip install -r requirements.txt
venv\Scripts\python dcal.py --selftest
```

The self-test uses a synthetic model, so it does not need DNDC.

## Run

Always start the tool from this folder, because it looks for its `.yaml` files in
the current directory.

**Window:**

```powershell
venv\Scripts\python dcal.py
```

**Without a window, from a config file:**

```powershell
venv\Scripts\python dcal.py --config example_configs\single_target_nee.json
```

The example configs contain `PLACEHOLDER` paths. Replace them with your own files
first; see `example_configs\README.txt`.

## What you need to provide

1. A **batch file** and a **`.dnd` file** that already run in DNDC. Keep your own
   copy of the `.dnd`: the tool edits it during a run, and restores it at the end
   from `<file>.dnd.backup`.
2. An **observed data CSV** for each target: two header lines, then `Year,Day,Value`
   rows (daily outputs) or `Year,Value` rows (annual outputs).
3. The **parameters to calibrate**, as either or both of:
   - a parameter CSV with the columns `parameter_name,min,max,line_number`, where
     `line_number` is the line in the `.dnd` file, counting from 1
   - crop parameters picked in the window, or listed under `crop_parameters` in a config

The window has buttons that save templates for both CSV files.

## Results

Each run writes to `C:\DNDC\calibration_results\<site>\`: an Excel workbook, the run
settings (`run_config.json`), a summary (`run_summary.json`), a log and optimizer
diagnostics. To compare several runs in one table:

```powershell
venv\Scripts\python build_matrix.py <results_folder_1> <results_folder_2> --metric RMSE
```

## Files

| File | Purpose |
|---|---|
| `dcal.py` | The application |
| `build_matrix.py` | Compares several runs |
| `dndc_outputs.yaml` | Maps DNDC output files and columns |
| `dndc_crop_parameters.yaml` | Crop fields that can be calibrated, and their default ranges |
| `dndc_crop_ids.yaml` | Crop ID to crop name |
| `example_configs\` | Example run configurations |
