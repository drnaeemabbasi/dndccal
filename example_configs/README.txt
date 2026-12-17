Example run configurations
==========================

These are ready-to-edit run configs for DNDC Calibration Studio. Every path
here is a PLACEHOLDER — replace the C:\DNDC\PLACEHOLDER_*.* paths with your own
batch file, .dnd file, parameter CSV, and observed-data CSVs before running.

Run headless (queued / reproducible):

    python dcal.py --config example_configs\single_target_nee.json

Or load one in the GUI via the "Load Config" button, edit paths, and Start.

Files
-----
  single_target_nee.json               NEE (kgC/ha/d) from Day_SoilC, RMSE.
  single_target_soil_temperature.json  Soil temperature at 10 cm, RMSE.
  three_target_equal.json              NEE + SoilTemp@10cm + Grain C (Crop 1),
                                       equal weights (each normalises to 33.3%).
  crop_tied_phu.json                   v4: ties one Accumulative_temperature
                                       (PHU) value per crop across a
                                       Mustard/Soybean/Spring_wheat rotation
                                       instead of one free value per year —
                                       see crop_parameters below. param_csv is
                                       empty: no CSV needed when every
                                       parameter comes from crop_parameters.

Notes
-----
* weight 0 makes a target "diagnostic": it is scored and recorded every
  iteration but does not influence the optimiser. A single-target run is just a
  three-target run with weights [1, 0, 0].
* objective_metric is one of RMSE, nRMSE, MAE, NSE, KGE. RMSE/MAE are
  σ-normalised internally so mixed-unit targets are comparable; do not pick KGE
  for a target whose observed mean is ~0 (e.g. daily NEE) — the run will refuse
  it with an explanation.
* n_initial_points null = the built-in auto heuristic.
* Observed CSV format: two header lines, then
    daily:  Year,Day,Value
    annual: Year,Value
* crop_parameters (v4): each entry ties one value per (crop_id, field) across
  every occurrence of that crop in the .dnd, instead of one free parameter per
  year, which avoids overfitting. crop_id is the numeric Crop_ID from the
  .dnd (see dndc_crop_ids.yaml); field is the calibratable field name from
  dndc_crop_parameters.yaml, generated for your .dnd via
  `python dcal.py --gen-crop-yaml <site.dnd>`. min/max: null lets the tool
  derive bounds from that YAML's ±frac window around the field's median
  current value across the crop's occurrences; set them explicitly to
  override. Can be combined with param_csv, or used alone (param_csv "").
