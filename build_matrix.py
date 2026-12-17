#!/usr/bin/env python3
"""
build_matrix.py — assemble the paper's cross-evaluation table
=============================================================
Reads the ``run_summary.json`` files written by one or more DNDC Calibration
Studio runs and emits a single tidy CSV plus a formatted markdown table:

    rows    = runs (labelled by what they were calibrated on)
    columns = targets
    cells   = the chosen metric at each run's best θ

The baseline (each run's un-calibrated starting point) is emitted as the first
row for reference, and the best value in each column is marked. This produces
the table directly from run artefacts, with no manual transcription.

Paper: https://www.sciencedirect.com/science/article/pii/S1364815226004032

Usage
-----
    python build_matrix.py RESULTS_DIR [RESULTS_DIR ...] \
        [--metric RMSE] [--out matrix] [--baseline-from RESULTS_DIR]

Each RESULTS_DIR is a ``calibration_results/<site>`` folder (or any folder
containing a run_summary.json). Writes ``<out>.csv`` and ``<out>.md``.
"""
import os
import sys
import json
import argparse

METRICS = ["R2", "RMSE", "nRMSE", "MAE", "MBE", "NSE", "KGE"]
# Metrics where a larger value is better (so "best in column" picks the max).
HIGHER_IS_BETTER = {"R2", "NSE", "KGE"}


def _load_summary(path):
    """Return the run_summary.json dict for a results dir or file path."""
    if os.path.isdir(path):
        path = os.path.join(path, "run_summary.json")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def _run_label(summary, fallback):
    """Label a run by the weight>0 targets it was calibrated on."""
    active = [tid for tid, t in summary.get("targets", {}).items()
              if (t.get("weight") or 0) > 0]
    site = summary.get("site") or fallback
    return f"{site} [{'+'.join(active) or '?'}]"


def build_matrix(results_dirs, metric="RMSE", baseline_from=None):
    """Build the cross-evaluation matrix. Returns (header, rows, best_flags).

    *rows* is a list of ``(label, {target_id: value})``. The first row is the
    baseline (taken from *baseline_from* if given, else the first run).
    *best_flags* maps (row_index, target_id) → True for the best cell per column.
    """
    summaries = []
    for d in results_dirs:
        try:
            summaries.append((d, _load_summary(d)))
        except Exception as e:
            print(f"⚠ Skipping {d}: {e}", file=sys.stderr)

    if not summaries:
        raise SystemExit("No readable run_summary.json files found.")

    # Column order: union of all target ids, preserving first-seen order.
    target_ids = []
    for _, s in summaries:
        for tid in s.get("targets", {}):
            if tid not in target_ids:
                target_ids.append(tid)

    def _row_from(block, label):
        return (label, {tid: (block.get(tid, {}) or {}).get(metric) for tid in target_ids})

    rows = []
    # Baseline row first.
    base_summary = None
    if baseline_from:
        base_summary = _load_summary(baseline_from)
    else:
        base_summary = summaries[0][1]
    rows.append(_row_from(base_summary.get("baseline", {}), "baseline"))

    # One row per run (best θ).
    for d, s in summaries:
        rows.append(_row_from(s.get("targets", {}), _run_label(s, os.path.basename(d.rstrip("/\\")))))

    # Best cell per column (skip the baseline row when choosing best).
    best_flags = {}
    for tid in target_ids:
        best_i, best_v = None, None
        for i, (_, vals) in enumerate(rows):
            if i == 0:
                continue
            v = vals.get(tid)
            if v is None:
                continue
            if best_v is None or (v > best_v if metric in HIGHER_IS_BETTER else v < best_v):
                best_v, best_i = v, i
        if best_i is not None:
            best_flags[(best_i, tid)] = True

    return target_ids, rows, best_flags


def _fmt(v):
    if v is None:
        return ""
    try:
        return f"{float(v):.4g}"
    except Exception:
        return str(v)


def write_csv(path, target_ids, rows):
    import csv
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["run"] + target_ids)
        for label, vals in rows:
            w.writerow([label] + [_fmt(vals.get(tid)) for tid in target_ids])


def write_md(path, target_ids, rows, best_flags, metric):
    lines = [f"# Cross-evaluation matrix — {metric}", "",
             "| run | " + " | ".join(target_ids) + " |",
             "|" + "---|" * (len(target_ids) + 1)]
    for i, (label, vals) in enumerate(rows):
        cells = []
        for tid in target_ids:
            txt = _fmt(vals.get(tid))
            if best_flags.get((i, tid)):
                txt = f"**{txt}**"
            cells.append(txt)
        lines.append(f"| {label} | " + " | ".join(cells) + " |")
    lines.append("")
    lines.append(f"_Best value per column in **bold**. "
                 f"Baseline is the first row. Metric: {metric}._")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    # Tolerate a legacy console code page (Windows cp1252) for the ✓ in output.
    for _stream in (sys.stdout, sys.stderr):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("results_dirs", nargs="+",
                    help="calibration_results/<site> dirs (or run_summary.json paths)")
    ap.add_argument("--metric", default="RMSE", choices=METRICS,
                    help="metric to tabulate (default RMSE)")
    ap.add_argument("--out", default="cross_matrix",
                    help="output basename (writes <out>.csv and <out>.md)")
    ap.add_argument("--baseline-from",
                    help="results dir whose baseline row to use (default: first run)")
    args = ap.parse_args()

    target_ids, rows, best_flags = build_matrix(
        args.results_dirs, args.metric, args.baseline_from)
    write_csv(args.out + ".csv", target_ids, rows)
    write_md(args.out + ".md", target_ids, rows, best_flags, args.metric)
    print(f"✓ Wrote {args.out}.csv and {args.out}.md "
          f"({len(rows)} rows × {len(target_ids)} targets, metric={args.metric})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
