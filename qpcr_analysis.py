#!/opt/anaconda3/bin/python3
"""
qPCR analysis pipeline for QuantStudio .xls output files.

Usage:
    python qpcr_analysis.py --input FILE.xls [--housekeeping Eef2] \
        [--controls 1,2,3] [--output results.xlsx] [--config config.yaml]
"""

import argparse
import re
import sys
import math

import xlrd
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter


# ---------------------------------------------------------------------------
# CLI / Config
# ---------------------------------------------------------------------------

def parse_args():
    p = argparse.ArgumentParser(description="qPCR analysis pipeline")
    p.add_argument("--input",        help="Input .xls file from QuantStudio")
    p.add_argument("--housekeeping", default="Eef2", help="Housekeeping gene name (default: Eef2)")
    p.add_argument("--controls",     default="",    help="Control sample names, comma-separated (e.g. 1,2,3)")
    p.add_argument("--output",       default="qpcr_results.xlsx", help="Output Excel filename")
    p.add_argument("--config",       default=None,  help="YAML config file")
    return p.parse_args()


def load_config(path):
    import yaml
    with open(path) as f:
        return yaml.safe_load(f) or {}


# ---------------------------------------------------------------------------
# Parsing
# ---------------------------------------------------------------------------

def load_xls(path):
    """Read QuantStudio .xls Results sheet into a DataFrame."""
    wb = xlrd.open_workbook(path)
    try:
        ws = wb.sheet_by_name("Results")
    except xlrd.biffh.XLRDError:
        raise ValueError(f"Sheet 'Results' not found in {path}. Available sheets: {wb.sheet_names()}")

    # Find header row dynamically (first row where col 0 == 'Well')
    header_row_idx = None
    for i in range(ws.nrows):
        if str(ws.cell(i, 0).value).strip() == "Well":
            header_row_idx = i
            break
    if header_row_idx is None:
        raise ValueError("Could not find 'Well' header row in Results sheet.")

    COL_WELL    = 0
    COL_WELLPOS = 1
    COL_OMIT    = 2
    COL_SAMPLE  = 3
    COL_TARGET  = 4
    COL_CT      = 14

    records = []
    for i in range(header_row_idx + 1, ws.nrows):
        row = ws.row(i)
        # Footer rows have a non-numeric Well cell
        if row[COL_WELL].ctype != 2:
            break
        ct_cell = row[COL_CT]
        ct_val = float(ct_cell.value) if ct_cell.ctype == 2 else float("nan")

        # Omit column: stored as number (0/1) or bool
        omit_raw = row[COL_OMIT].value
        try:
            omit = bool(int(omit_raw))
        except (ValueError, TypeError):
            omit = False

        records.append({
            "Well":       int(row[COL_WELL].value),
            "WellPos":    str(row[COL_WELLPOS].value).strip(),
            "Omit":       omit,
            "SampleName": str(row[COL_SAMPLE].value).strip(),
            "TargetName": str(row[COL_TARGET].value).strip(),
            "CT":         ct_val,
        })

    return pd.DataFrame(records)


# ---------------------------------------------------------------------------
# Filtering
# ---------------------------------------------------------------------------

def apply_initial_filters(df):
    """Drop machine-excluded (Omit=True) and non-numeric CT wells."""
    df = df[~df["Omit"]].copy()
    df = df[df["CT"].notna()].copy()
    return df


# ---------------------------------------------------------------------------
# Interactive exclusion
# ---------------------------------------------------------------------------

def well_sort_key(wp):
    m = re.match(r"([A-Za-z]+)(\d+)", str(wp))
    return (m.group(1).upper(), int(m.group(2))) if m else (str(wp), 0)


def sample_sort_key(s):
    try:
        return (0, int(s))
    except (ValueError, TypeError):
        return (1, str(s))


def guess_condition(sample_name: str) -> str:
    """Infer a condition name from a sample name by stripping trailing replicate identifiers.

    Examples:
      "Control_1" -> "Control"
      "Treatment_A" -> "Treatment"
      "KO-2"       -> "KO"
      "1"          -> "1"   (no suffix to strip, returned as-is)
    """
    s = str(sample_name).strip()
    # Strip trailing separator + number, e.g. "_1", "-2", " 3"
    stripped = re.sub(r'[\s_\-]+\d+$', '', s).strip()
    if stripped and stripped != s:
        return stripped
    # Strip trailing separator + single letter, e.g. "_A", "-B"
    stripped = re.sub(r'[\s_\-]+[A-Za-z]$', '', s).strip()
    if stripped and stripped != s:
        return stripped
    return s  # No recognizable suffix → use the sample name itself


# ANSI colour helpers (gracefully disabled if terminal doesn't support them)
_USE_COLOR = sys.stdout.isatty()

def _red(s):    return f"\033[31m{s}\033[0m" if _USE_COLOR else s
def _bold(s):   return f"\033[1m{s}\033[0m"  if _USE_COLOR else s
def _cyan(s):   return f"\033[36m{s}\033[0m" if _USE_COLOR else s


def print_pivot(df, excluded_wells):
    """
    Print a compact pivot grouped by target.

    Layout (15 rows x N samples):
        === Lgr5 ===
                |   1            2       ...
          rep1  | A1:24.10   A3:24.22   ...
          rep2  | B1:24.05   B3:24.15   ...
    """
    samples = sorted(df["SampleName"].unique(), key=sample_sort_key)
    targets = sorted(df["TargetName"].unique())

    cell_w = 11  # characters per sample cell

    # Column header
    sample_header = "".join(f"{s:>{cell_w}}" for s in samples)
    col_header    = f"{'':>8} | {sample_header}"

    for target in targets:
        print()
        print(_bold(_cyan(f"=== {target} ===")))
        print(f"{'':>8} | {sample_header}")
        print("-" * len(col_header))

        df_t = df[df["TargetName"] == target]

        # Build {sample: [(wellpos, ct), ...]} sorted by well position
        sample_reps = {}
        for sample in samples:
            rows = df_t[df_t["SampleName"] == sample].sort_values(
                "WellPos", key=lambda x: x.map(well_sort_key)
            )
            sample_reps[sample] = list(zip(rows["WellPos"], rows["CT"]))

        max_reps = max((len(v) for v in sample_reps.values()), default=0)

        for rep_idx in range(max_reps):
            row_str = f"  rep{rep_idx+1:<3} | "
            for sample in samples:
                reps = sample_reps.get(sample, [])
                if rep_idx < len(reps):
                    wp, ct = reps[rep_idx]
                    ct_str = f"{ct:.2f}" if not math.isnan(ct) else "N/A"
                    cell = f"{wp}:{ct_str}"
                    if wp in excluded_wells:
                        cell = _red(f"[X]{wp}:{ct_str}")
                        # pad accounting for invisible ANSI chars
                        visible_len = len(f"[X]{wp}:{ct_str}")
                        pad = max(0, cell_w - visible_len)
                        row_str += cell + " " * pad + " "
                    else:
                        row_str += f"{cell:>{cell_w}} "
                else:
                    row_str += " " * (cell_w + 1)
            print(row_str)

    print()


def interactive_exclusion(df_filtered):
    """Show pivot, prompt user to mark wells, loop until done."""
    excluded = set()
    print_pivot(df_filtered, excluded)

    while True:
        raw = input("Wells to exclude (comma-separated Well Positions), or press Enter to continue: ").strip()
        if not raw:
            break
        new_excl = {w.strip().upper() for w in raw.split(",") if w.strip()}
        unknown  = new_excl - set(df_filtered["WellPos"])
        if unknown:
            print(f"  Warning: unrecognised well positions (will be ignored): {sorted(unknown)}")
        excluded |= (new_excl - unknown)
        print_pivot(df_filtered, excluded)

    df_final = df_filtered[~df_filtered["WellPos"].isin(excluded)].copy()
    return df_final, excluded


def tkinter_exclusion(df_filtered):
    """
    Open a tkinter window showing a grid of CT values (targets × samples,
    one clickable label per replicate well).  Click a cell to toggle exclusion.
    A live status bar shows all currently excluded wells.
    Returns (df_final, excluded_wells) like interactive_exclusion().

    Note: uses tk.Label + click binding instead of tk.Button so that
    background colours render correctly on macOS.
    """
    import tkinter as tk
    from tkinter import ttk

    samples = sorted(df_filtered["SampleName"].unique(), key=sample_sort_key)
    targets = sorted(df_filtered["TargetName"].unique())

    excluded = set()

    root = tk.Tk()
    root.title("qPCR Well Exclusion — click wells to exclude")

    # ---- CT gradient colour helper ----------------------------------------
    valid_cts = df_filtered["CT"].dropna().values
    ct_min = float(valid_cts.min()) if len(valid_cts) else 0.0
    ct_max = float(valid_cts.max()) if len(valid_cts) else 1.0
    if ct_min == ct_max:
        ct_max = ct_min + 1.0

    def ct_to_colors(ct):
        """
        Red (low CT) → white (mid) → blue (high CT), vivid range.
        Returns (bg_hex, fg_hex) — fg is white on dark ends, black in the middle.
        """
        if math.isnan(ct):
            return "#DDDDDD", "black"
        t = max(0.0, min(1.0, (ct - ct_min) / (ct_max - ct_min)))
        if t <= 0.5:
            s = t * 2                            # 0→1: dark-red → white
            r = int(200 + 55 * s)                # 200 → 255
            g = int(20 + 235 * s)                # 20  → 255
            b = int(20 + 235 * s)                # 20  → 255
        else:
            s = (t - 0.5) * 2                    # 0→1: white → dark-blue
            r = int(255 - 235 * s)               # 255 → 20
            g = int(255 - 235 * s)               # 255 → 20
            b = int(255 - 55 * s)                # 255 → 200
        bg = f"#{r:02X}{g:02X}{b:02X}"
        lum = 0.299 * r + 0.587 * g + 0.114 * b
        fg = "white" if lum < 150 else "black"
        return bg, fg

    # ---- live status bar --------------------------------------------------
    status_var = tk.StringVar(value="Excluded wells: none")

    def refresh_status():
        if excluded:
            wells_str = ", ".join(sorted(excluded, key=well_sort_key))
            status_var.set(f"Excluded wells ({len(excluded)}): {wells_str}")
        else:
            status_var.set("Excluded wells: none")

    # ---- scrollable canvas ------------------------------------------------
    outer = tk.Frame(root)
    outer.pack(fill="both", expand=True)

    canvas = tk.Canvas(outer, bg="#F0F0F0")
    v_scroll = ttk.Scrollbar(outer, orient="vertical",   command=canvas.yview)
    h_scroll = ttk.Scrollbar(outer, orient="horizontal", command=canvas.xview)
    canvas.configure(yscrollcommand=v_scroll.set, xscrollcommand=h_scroll.set)

    v_scroll.pack(side="right",  fill="y")
    h_scroll.pack(side="bottom", fill="x")
    canvas.pack(side="left", fill="both", expand=True)

    frame = tk.Frame(canvas, bg="#F0F0F0")
    canvas.create_window((0, 0), window=frame, anchor="nw")
    frame.bind("<Configure>", lambda _e: canvas.configure(
        scrollregion=canvas.bbox("all")
    ))

    # ---- header row (sample names) ----------------------------------------
    tk.Label(frame, text="Target", width=12, relief="solid", bd=1,
             font=("Helvetica", 10, "bold"), bg="#CFE2F3",
             anchor="center").grid(row=0, column=0, sticky="nsew", padx=1, pady=1)
    for ci, sample in enumerate(samples, start=1):
        tk.Label(frame, text=str(sample), width=12, relief="solid", bd=1,
                 font=("Helvetica", 10, "bold"), bg="#CFE2F3",
                 anchor="center").grid(row=0, column=ci, sticky="nsew", padx=1, pady=1)

    # ---- data rows --------------------------------------------------------
    cell_widgets  = {}   # key -> label widget
    cell_orig_bg  = {}   # key -> gradient colour
    cell_orig_txt = {}   # key -> original text

    grid_row = 1
    for t_idx, target in enumerate(targets):
        df_t   = df_filtered[df_filtered["TargetName"] == target]
        lbl_bg = ["#FFFFFF", "#EAF4FB"][t_idx % 2]

        sample_reps = {}
        for sample in samples:
            rows = df_t[df_t["SampleName"] == sample].sort_values(
                "WellPos", key=lambda x: x.map(well_sort_key)
            )
            sample_reps[sample] = list(zip(rows["WellPos"], rows["CT"]))

        max_reps = max((len(v) for v in sample_reps.values()), default=1)

        for rep_idx in range(max_reps):
            lbl_text = target if rep_idx == 0 else ""
            tk.Label(frame, text=lbl_text, width=12, relief="solid", bd=1,
                     font=("Helvetica", 10, "bold"), bg=lbl_bg,
                     anchor="center").grid(
                row=grid_row, column=0, sticky="nsew", padx=1, pady=1)

            for ci, sample in enumerate(samples, start=1):
                reps = sample_reps.get(sample, [])
                if rep_idx < len(reps):
                    wp, ct       = reps[rep_idx]
                    ct_str       = f"{ct:.3f}" if not math.isnan(ct) else "N/A"
                    txt          = f"{wp}\n{ct_str}"
                    grad_bg, grad_fg = ct_to_colors(ct)
                    key          = (target, rep_idx, sample)

                    lbl = tk.Label(frame, text=txt, width=12,
                                   relief="solid", bd=1,
                                   font=("Courier", 9),
                                   bg=grad_bg, fg=grad_fg,
                                   cursor="hand2", anchor="center")
                    lbl.grid(row=grid_row, column=ci,
                             sticky="nsew", padx=1, pady=1)

                    cell_widgets[key]  = lbl
                    cell_orig_bg[key]  = grad_bg
                    cell_orig_txt[key] = txt

                    def make_toggle(well_pos, k, orig_bg, orig_fg, orig_txt):
                        def toggle(_event=None):
                            w = cell_widgets[k]
                            if well_pos in excluded:
                                excluded.discard(well_pos)
                                w.config(bg=orig_bg,
                                         fg=orig_fg,
                                         font=("Courier", 9),
                                         text=orig_txt,
                                         relief="solid")
                            else:
                                excluded.add(well_pos)
                                w.config(bg="#CC3333",
                                         fg="white",
                                         font=("Courier", 9, "bold"),
                                         text=f"[X] {orig_txt}",
                                         relief="sunken")
                            refresh_status()
                        return toggle

                    lbl.bind("<Button-1>", make_toggle(wp, key, grad_bg, grad_fg, txt))
                else:
                    tk.Label(frame, text="", width=12, relief="solid", bd=1,
                             bg=lbl_bg).grid(
                        row=grid_row, column=ci, sticky="nsew", padx=1, pady=1)

            grid_row += 1

    # ---- status bar + confirm button --------------------------------------
    bottom = tk.Frame(root, bg="#EEEEEE", bd=1, relief="sunken")
    bottom.pack(fill="x", side="bottom")

    tk.Label(bottom, textvariable=status_var,
             font=("Helvetica", 10), bg="#EEEEEE",
             anchor="w", padx=8).pack(side="left", fill="x", expand=True)

    def confirm():
        root.destroy()

    tk.Button(bottom, text="Confirm Exclusions", command=confirm,
              font=("Helvetica", 10, "bold"), bg="#D9EAD3",
              padx=10, pady=4).pack(side="right", padx=8, pady=4)

    # ---- colour legend ----------------------------------------------------
    legend = tk.Frame(root, bg="#EEEEEE")
    legend.pack(fill="x")
    tk.Label(legend, text=f"  CT range: {ct_min:.1f} (red) → {ct_max:.1f} (blue)   "
             "  Click a well to exclude it; click again to restore.",
             font=("Helvetica", 9), bg="#EEEEEE", fg="#555555",
             anchor="w").pack(side="left", padx=4, pady=2)

    # Size window to fit content (cap at 90 % of screen)
    root.update_idletasks()
    w = min(root.winfo_reqwidth()  + 30, int(root.winfo_screenwidth()  * 0.9))
    h = min(root.winfo_reqheight() + 80, int(root.winfo_screenheight() * 0.9))
    root.geometry(f"{w}x{h}")

    root.mainloop()

    df_final = df_filtered[~df_filtered["WellPos"].isin(excluded)].copy()
    return df_final, excluded


# ---------------------------------------------------------------------------
# Calculations
# ---------------------------------------------------------------------------

def compute_2neg_ct(df):
    df = df.copy()
    df["neg2CT"] = 2.0 ** (-df["CT"])
    return df


def average_replicates(df):
    agg = (
        df.groupby(["SampleName", "TargetName"], sort=False)
        .agg(
            CT_mean    =("CT",     "mean"),
            neg2CT_mean=("neg2CT", "mean"),
            n_reps     =("CT",     "count"),
        )
        .reset_index()
    )
    return agg


def normalize_to_hk(df_avg, hk_gene):
    hk_rows = df_avg[df_avg["TargetName"] == hk_gene]
    if hk_rows.empty:
        available = sorted(df_avg["TargetName"].unique())
        raise ValueError(
            f"Housekeeping gene '{hk_gene}' not found after filtering. "
            f"Available targets: {available}"
        )
    hk_vals = hk_rows.set_index("SampleName")["neg2CT_mean"]
    df_avg = df_avg.copy()
    df_avg["norm_HK"] = df_avg.apply(
        lambda r: r["neg2CT_mean"] / hk_vals.get(r["SampleName"], float("nan")),
        axis=1,
    )
    return df_avg


def compute_fold_change(df_avg, control_samples):
    df_avg = df_avg.copy()
    if not control_samples:
        df_avg["fold_change"] = df_avg["norm_HK"]
        return df_avg

    ctrl_mask  = df_avg["SampleName"].isin(control_samples)
    ctrl_means = (
        df_avg[ctrl_mask]
        .groupby("TargetName")["norm_HK"]
        .mean()
    )
    df_avg["fold_change"] = df_avg.apply(
        lambda r: r["norm_HK"] / ctrl_means.get(r["TargetName"], float("nan")),
        axis=1,
    )
    return df_avg


# ---------------------------------------------------------------------------
# Excel output helpers
# ---------------------------------------------------------------------------

_RED_FILL    = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
_GREY_FILL   = PatternFill(start_color="DDDDDD", end_color="DDDDDD", fill_type="solid")
_GREEN_FILL  = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
_HEADER_FILL = PatternFill(start_color="CFE2F3", end_color="CFE2F3", fill_type="solid")
_BOLD        = Font(bold=True)
_CENTER      = Alignment(horizontal="center", vertical="center")
_THIN_BORDER = Border(
    bottom=Side(style="thin"),
    top=Side(style="thin"),
    left=Side(style="thin"),
    right=Side(style="thin"),
)


def _hdr(ws, row, col, value, fill=None):
    c = ws.cell(row, col, value)
    c.font = _BOLD
    c.alignment = _CENTER
    if fill:
        c.fill = fill
    return c


def write_ct_sheet(wb_out, df_raw, excluded_wells):
    """
    Sheet 'CT Values': rows grouped by Target (one sub-row per replicate),
    columns = sorted sample names.  Each cell shows 'WellPos:CT'.
    Excluded / Omitted / Undetermined cells are colour-flagged.
    """
    ws = wb_out.create_sheet("CT Values")

    samples = sorted(df_raw["SampleName"].unique(), key=sample_sort_key)
    targets = sorted(df_raw["TargetName"].unique())

    # Alternating target-group background fills
    _ALT_FILLS = [
        PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid"),
        PatternFill(start_color="EAF4FB", end_color="EAF4FB", fill_type="solid"),
    ]

    # Header row: col A = "Target", then one column per sample
    _hdr(ws, 1, 1, "Target", fill=_HEADER_FILL)
    for ci, sample in enumerate(samples, start=2):
        _hdr(ws, 1, ci, sample, fill=_HEADER_FILL)

    current_row = 2
    for t_idx, target in enumerate(targets):
        df_t = df_raw[df_raw["TargetName"] == target]
        row_fill = _ALT_FILLS[t_idx % 2]

        # Gather per-sample replicate lists, sorted by well position
        sample_reps = {}
        for sample in samples:
            rows = df_t[df_t["SampleName"] == sample].sort_values(
                "WellPos", key=lambda x: x.map(well_sort_key)
            )
            sample_reps[sample] = list(zip(rows["WellPos"], rows["CT"], rows["Omit"]))

        max_reps = max((len(v) for v in sample_reps.values()), default=1)

        start_row = current_row
        for rep_idx in range(max_reps):
            # Column A: target name only on first sub-row; others blank
            c = ws.cell(current_row, 1)
            if rep_idx == 0:
                c.value = target
                c.font  = _BOLD
            c.fill      = row_fill
            c.alignment = _CENTER

            for ci, sample in enumerate(samples, start=2):
                reps = sample_reps.get(sample, [])
                cell = ws.cell(current_row, ci)
                cell.fill      = row_fill
                cell.alignment = _CENTER

                if rep_idx < len(reps):
                    wp, ct, omit = reps[rep_idx]
                    if wp in excluded_wells:
                        ct_str = f"{ct:.3f}" if not math.isnan(ct) else "N/A"
                        cell.value = f"EXCL:{wp}:{ct_str}"
                        cell.fill  = _RED_FILL
                    elif omit:
                        cell.value = f"OMIT:{wp}"
                        cell.fill  = _GREY_FILL
                    elif math.isnan(ct):
                        cell.value = f"Undetermined"
                        cell.fill  = _GREY_FILL
                    else:
                        cell.value = f"{wp}:{ct:.3f}"

            current_row += 1

        # Merge the target-name cells in col A if multiple reps
        if max_reps > 1:
            ws.merge_cells(
                start_row=start_row, start_column=1,
                end_row=current_row - 1, end_column=1
            )
            ws.cell(start_row, 1).alignment = Alignment(
                horizontal="center", vertical="center", wrap_text=False
            )

    # Column widths
    ws.column_dimensions["A"].width = 12
    for ci in range(2, len(samples) + 2):
        ws.column_dimensions[get_column_letter(ci)].width = 13

    ws.freeze_panes = "B2"


def write_metric_sheet(wb_out, df_avg, hk_gene, sheet_name, value_col,
                       number_format=None, exclude_hk=False):
    """
    One results sheet: rows = targets, columns = samples, values = value_col.
    The housekeeping-gene row is highlighted green (unless exclude_hk=True,
    in which case it is omitted entirely).
    number_format: optional openpyxl number format string (e.g. '0.00E+00').
    """
    ws = wb_out.create_sheet(sheet_name)

    all_targets = sorted(df_avg["TargetName"].unique())
    targets = [t for t in all_targets if not (exclude_hk and t == hk_gene)]
    samples = sorted(df_avg["SampleName"].unique(), key=sample_sort_key)

    def _val(v):
        """Return float or '' for NaN/None."""
        try:
            f = float(v)
            return "" if math.isnan(f) else f
        except (TypeError, ValueError):
            return ""

    # Header row
    _hdr(ws, 1, 1, "Target", fill=_HEADER_FILL)
    for ci, sample in enumerate(samples, start=2):
        _hdr(ws, 1, ci, sample, fill=_HEADER_FILL)

    # Data rows
    indexed = df_avg.set_index(["TargetName", "SampleName"])
    for ri, target in enumerate(targets, start=2):
        fill = _GREEN_FILL if target == hk_gene else None
        c = ws.cell(ri, 1, target)
        c.font = _BOLD
        if fill:
            c.fill = fill
        for ci, sample in enumerate(samples, start=2):
            key = (target, sample)
            cell = ws.cell(ri, ci)
            cell.alignment = _CENTER
            if fill:
                cell.fill = fill
            if key in indexed.index:
                val = _val(indexed.loc[key, value_col])
                cell.value = val
                if number_format and val != "":
                    cell.number_format = number_format
            else:
                cell.value = "N/A"

    # Column widths
    ws.column_dimensions["A"].width = 14
    for ci in range(2, len(samples) + 2):
        ws.column_dimensions[get_column_letter(ci)].width = 14

    ws.freeze_panes = "B2"


# ---------------------------------------------------------------------------
# Setup / config UI
# ---------------------------------------------------------------------------

def tkinter_config_ui(samples, targets, default_output="qpcr_results.xlsx",
                      input_path=""):
    """
    GUI to assign conditions to samples, pick HK gene, control condition,
    experiment name, and output path.
    Returns (hk_gene, experiment_name, condition_map, control_condition, output_path)
    or raises SystemExit if the window is closed without confirming.
    """
    import tkinter as tk
    from tkinter import ttk, messagebox, filedialog

    result = {}

    root = tk.Tk()
    root.title("qPCR Analysis — Setup")
    root.resizable(True, True)

    # ---- left panel: sample → condition -----------------------------------
    left = tk.LabelFrame(root, text="Sample Conditions", padx=8, pady=8)
    left.pack(side="left", fill="both", expand=True, padx=10, pady=10)

    tk.Label(left, text="Sample", width=10, font=("Helvetica", 10, "bold"),
             anchor="center").grid(row=0, column=0, padx=4, pady=(0, 4))
    tk.Label(left, text="Condition name", width=22, font=("Helvetica", 10, "bold"),
             anchor="w").grid(row=0, column=1, padx=4, pady=(0, 4))

    # Scrollable inner frame for samples
    scroll_outer = tk.Frame(left)
    scroll_outer.grid(row=1, column=0, columnspan=2, sticky="nsew")
    left.rowconfigure(1, weight=1)

    s_canvas  = tk.Canvas(scroll_outer, height=min(400, len(samples) * 28 + 10))
    s_scroll  = ttk.Scrollbar(scroll_outer, orient="vertical", command=s_canvas.yview)
    s_inner   = tk.Frame(s_canvas)
    s_canvas.create_window((0, 0), window=s_inner, anchor="nw")
    s_canvas.configure(yscrollcommand=s_scroll.set)
    s_inner.bind("<Configure>", lambda _e: s_canvas.configure(
        scrollregion=s_canvas.bbox("all")))
    s_scroll.pack(side="right", fill="y")
    s_canvas.pack(side="left", fill="both", expand=True)

    condition_vars   = {}
    condition_combos = {}

    def get_unique_conditions():
        return sorted({v.get().strip() for v in condition_vars.values()
                       if v.get().strip()})

    excl_listbox_ref  = [None]   # forward reference; filled after widget is created
    order_listbox_ref = [None]   # forward reference for plot-order listbox

    def refresh_combos(_event=None):
        opts = get_unique_conditions()
        for cb in condition_combos.values():
            cb["values"] = opts
        control_combo["values"] = opts
        # Refresh exclude listbox, preserving current selections
        lb = excl_listbox_ref[0]
        if lb is not None:
            prev = {lb.get(i) for i in lb.curselection()}
            lb.delete(0, tk.END)
            for opt in opts:
                lb.insert(tk.END, opt)
            for i, opt in enumerate(opts):
                if opt in prev:
                    lb.selection_set(i)
        # Refresh plot-order listbox: add new conditions, remove gone ones,
        # keep existing order for conditions that are still present
        olb = order_listbox_ref[0]
        if olb is not None:
            current = list(olb.get(0, tk.END))
            new_set = set(opts)
            # Keep existing order, drop removed conditions
            kept = [c for c in current if c in new_set]
            # Append any brand-new conditions at the end
            kept_set = set(kept)
            kept += [c for c in opts if c not in kept_set]
            olb.delete(0, tk.END)
            for c in kept:
                olb.insert(tk.END, c)

    for ri, sample in enumerate(samples):
        tk.Label(s_inner, text=str(sample), width=10, anchor="center",
                 relief="groove").grid(row=ri, column=0, padx=2, pady=1, sticky="ew")
        var = tk.StringVar(value=guess_condition(sample))
        condition_vars[sample] = var
        cb = ttk.Combobox(s_inner, textvariable=var, width=22)
        cb.grid(row=ri, column=1, padx=2, pady=1, sticky="ew")
        condition_combos[sample] = cb
        cb.bind("<KeyRelease>", refresh_combos)
        cb.bind("<<ComboboxSelected>>", refresh_combos)

    # ---- plot order sub-panel (bottom of left panel) ----------------------
    tk.Frame(left, height=1, bg="gray70").grid(
        row=2, column=0, columnspan=2, sticky="ew", pady=(8, 4))
    tk.Label(left, text="Plot order  (select + ↑/↓ to reorder):",
             anchor="w", font=("Helvetica", 9)).grid(
        row=3, column=0, columnspan=2, sticky="w")

    order_frame = tk.Frame(left)
    order_frame.grid(row=4, column=0, columnspan=2, sticky="ew", pady=(2, 4))

    order_listbox = tk.Listbox(order_frame, selectmode=tk.SINGLE,
                               height=4, width=24, exportselection=False)
    order_listbox.pack(side="left", fill="both", expand=True)
    order_listbox_ref[0] = order_listbox

    btn_col = tk.Frame(order_frame)
    btn_col.pack(side="left", padx=(4, 0))

    def move_up():
        sel = order_listbox.curselection()
        if not sel or sel[0] == 0:
            return
        i = sel[0]
        val = order_listbox.get(i)
        order_listbox.delete(i)
        order_listbox.insert(i - 1, val)
        order_listbox.selection_set(i - 1)

    def move_down():
        sel = order_listbox.curselection()
        if not sel or sel[0] == order_listbox.size() - 1:
            return
        i = sel[0]
        val = order_listbox.get(i)
        order_listbox.delete(i)
        order_listbox.insert(i + 1, val)
        order_listbox.selection_set(i + 1)

    tk.Button(btn_col, text="↑", command=move_up,  width=3).pack(pady=(0, 2))
    tk.Button(btn_col, text="↓", command=move_down, width=3).pack()

    # ---- right panel: settings --------------------------------------------
    right = tk.LabelFrame(root, text="Analysis Settings", padx=10, pady=10)
    right.pack(side="right", fill="y", padx=10, pady=10)

    rr = 0

    tk.Label(right, text="Housekeeping gene:", anchor="w").grid(
        row=rr, column=0, sticky="w"); rr += 1
    hk_var = tk.StringVar()
    hk_combo = ttk.Combobox(right, textvariable=hk_var,
                             values=sorted(targets), width=20, state="readonly")
    hk_combo.grid(row=rr, column=0, sticky="ew", pady=(0, 12)); rr += 1
    # Default: last alphabetically (Eef2 sorts after most gene names)
    if targets:
        hk_combo.set(sorted(targets)[-1])

    tk.Label(right, text="Control condition:", anchor="w").grid(
        row=rr, column=0, sticky="w"); rr += 1
    control_var   = tk.StringVar()
    control_combo = ttk.Combobox(right, textvariable=control_var, values=[], width=20)
    control_combo.grid(row=rr, column=0, sticky="ew", pady=(0, 12)); rr += 1

    tk.Label(right, text="Experiment name:", anchor="w").grid(
        row=rr, column=0, sticky="w"); rr += 1
    exp_default = (
        __import__("os").path.splitext(__import__("os").path.basename(input_path))[0]
        if input_path else "qPCR Experiment"
    )
    exp_var = tk.StringVar(value=exp_default)
    tk.Entry(right, textvariable=exp_var, width=22).grid(
        row=rr, column=0, sticky="ew", pady=(0, 12)); rr += 1

    tk.Label(right, text="Output Excel file:", anchor="w").grid(
        row=rr, column=0, sticky="w"); rr += 1
    out_var = tk.StringVar(value=default_output)
    out_row = tk.Frame(right)
    out_row.grid(row=rr, column=0, sticky="ew", pady=(0, 12)); rr += 1
    tk.Entry(out_row, textvariable=out_var, width=18).pack(side="left")

    def browse_out():
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile=out_var.get(),
        )
        if path:
            out_var.set(path)

    tk.Button(out_row, text="…", command=browse_out, width=3).pack(side="left", padx=2)

    tk.Label(right, text="Exclude from plots\n(Ctrl-click to multi-select):",
             anchor="w", justify="left").grid(row=rr, column=0, sticky="w"); rr += 1
    excl_frame = tk.Frame(right)
    excl_frame.grid(row=rr, column=0, sticky="ew", pady=(0, 12)); rr += 1
    excl_listbox = tk.Listbox(excl_frame, selectmode=tk.EXTENDED,
                              height=4, width=22, exportselection=False)
    excl_scroll = ttk.Scrollbar(excl_frame, orient="vertical",
                                command=excl_listbox.yview)
    excl_listbox.configure(yscrollcommand=excl_scroll.set)
    excl_scroll.pack(side="right", fill="y")
    excl_listbox.pack(side="left", fill="both", expand=True)
    excl_listbox_ref[0] = excl_listbox   # satisfy forward reference
    refresh_combos()  # populate control_combo and exclude listbox with inferred defaults

    # ---- Run button -------------------------------------------------------
    def run():
        cond_map = {s: v.get().strip() for s, v in condition_vars.items()}
        missing  = [s for s, c in cond_map.items() if not c]
        if missing:
            messagebox.showwarning(
                "Missing conditions",
                f"Assign a condition to every sample.\nMissing: {', '.join(str(m) for m in missing)}"
            )
            return
        hk = hk_var.get().strip()
        if not hk:
            messagebox.showwarning("No housekeeping gene",
                                   "Please select a housekeeping gene.")
            return
        ctrl = control_var.get().strip()
        if not ctrl:
            messagebox.showwarning("No control condition",
                                   "Please enter the control condition name.")
            return
        if ctrl not in set(cond_map.values()):
            messagebox.showwarning(
                "Unknown control",
                f"'{ctrl}' doesn't match any assigned condition.\n"
                f"Assigned: {sorted(set(cond_map.values()))}"
            )
            return
        exclude_conds = [excl_listbox.get(i) for i in excl_listbox.curselection()]
        condition_order = list(order_listbox.get(0, tk.END))
        result.update({
            "hk_gene":             hk,
            "experiment_name":     exp_var.get().strip() or "qPCR Experiment",
            "condition_map":       cond_map,
            "control_condition":   ctrl,
            "output_path":         out_var.get().strip() or default_output,
            "exclude_conditions":  exclude_conds,
            "condition_order":     condition_order,
        })
        root.destroy()

    tk.Button(right, text="Run Analysis →", command=run,
              font=("Helvetica", 11, "bold"), bg="#CFE2F3",
              padx=10, pady=6).grid(row=rr, column=0, sticky="ew", pady=(20, 4))

    root.update_idletasks()
    root.minsize(520, 350)
    root.mainloop()

    if not result:
        sys.exit("Analysis cancelled.")

    return (result["hk_gene"], result["experiment_name"],
            result["condition_map"], result["control_condition"],
            result["output_path"], result["exclude_conditions"],
            result["condition_order"])


# ---------------------------------------------------------------------------
# Condition helpers
# ---------------------------------------------------------------------------

def add_conditions(df_avg, condition_map):
    """Add a 'Condition' column to df_avg based on condition_map."""
    df_avg = df_avg.copy()
    df_avg["Condition"] = df_avg["SampleName"].map(condition_map).fillna("Unknown")
    return df_avg


# ---------------------------------------------------------------------------
# Plotting
# ---------------------------------------------------------------------------

def _draw_bars(ax, targets, conditions, colors, bar_w, df_c_map, value_col,
               ylabel, show_legend=True, show_xlabel=True):
    """
    Draw a grouped bar chart on ax.
    df_c_map: dict condition -> filtered DataFrame for that condition.
    Returns the legend handles/labels for reuse.
    """
    import numpy as np
    import matplotlib.ticker as mticker

    x   = numpy_arange(len(targets))
    n_c = len(conditions)

    handles, labels = [], []
    for c_idx, condition in enumerate(conditions):
        df_c   = df_c_map[condition]
        offset = (c_idx - (n_c - 1) / 2.0) * bar_w

        means, sds, dot_vals = [], [], []
        for target in targets:
            vals = df_c[df_c["TargetName"] == target][value_col].dropna().values
            means.append(float(vals.mean()) if len(vals) else 0.0)
            sds.append(float(vals.std(ddof=1)) if len(vals) > 1 else 0.0)
            dot_vals.append(vals)

        bar_cont = ax.bar(x + offset, means, width=bar_w * 0.88,
                          color=colors[c_idx], label=condition,
                          alpha=0.72, edgecolor="none")
        handles.append(bar_cont)
        labels.append(condition)

        ax.errorbar(x + offset, means, yerr=sds,
                    fmt="none", color="black",
                    capsize=3, linewidth=1, capthick=1, zorder=4)

        for t_idx, vals in enumerate(dot_vals):
            if len(vals) == 0:
                continue
            import numpy as _np
            rng    = _np.random.default_rng(seed=c_idx * 100 + t_idx)
            jitter = rng.uniform(-bar_w * 0.2, bar_w * 0.2, size=len(vals))
            ax.scatter(x[t_idx] + offset + jitter, vals,
                       s=18, color=colors[c_idx], zorder=5,
                       alpha=0.85, edgecolors="black", linewidths=0.4)

    if show_xlabel:
        ax.set_xticks(x)
        ax.set_xticklabels(targets, fontsize=10)
    else:
        ax.set_xticks(x)
        ax.set_xticklabels([""] * len(targets))

    ax.set_ylabel(ylabel, fontsize=10)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.set_xlim(-0.5, len(targets) - 0.5)
    ymax = max(ax.get_ylim()[1], 1e-9)
    ax.set_ylim(0, ymax * 1.15)
    ax.yaxis.set_major_locator(mticker.MaxNLocator(nbins=5, min_n_ticks=2))

    if show_legend:
        ax.legend(bbox_to_anchor=(1.02, 1), loc="upper left",
                  fontsize=8, framealpha=0.9, edgecolor="#CCCCCC")
    return handles, labels


def numpy_arange(n):
    import numpy as np
    return np.arange(n)


def create_plots(df_avg, hk_gene, experiment_name, output_prefix,
                 exclude_conditions=None, condition_order=None):
    """
    Save two figures (Norm to HK and Fold Change), each as PDF + PNG.
    Each figure contains:
      - Top row: overview grouped bar chart (all targets, all conditions)
      - Bottom row: one subplot per target with its own y-axis scale
    Conditions listed in exclude_conditions are omitted from all plots.
    """
    import matplotlib.pyplot as plt
    import matplotlib.gridspec as gridspec
    import numpy as np

    exclude_conditions = set(exclude_conditions or [])

    df_plot = df_avg[
        (df_avg["TargetName"] != hk_gene) &
        (~df_avg["Condition"].isin(exclude_conditions))
    ].copy()
    targets = sorted(df_plot["TargetName"].unique())

    # Use user-specified order when available; fall back to first-appearance order
    if condition_order:
        present = set(df_plot["Condition"].unique())
        conditions = [c for c in condition_order
                      if c in present and c not in exclude_conditions]
    else:
        seen = {}
        for c in df_avg["Condition"]:
            if c not in exclude_conditions:
                seen[c] = None
        conditions = list(seen.keys())

    n_t = len(targets)
    n_c = len(conditions)
    if n_t == 0 or n_c == 0:
        print("  No data to plot after filtering.")
        return

    cmap   = plt.cm.get_cmap("tab10", max(n_c, 1))
    colors = [cmap(i) for i in range(n_c)]
    bar_w  = min(0.8 / n_c, 0.25)

    # Per-condition DataFrames (reused for both overview and subplots)
    df_c_map = {c: df_plot[df_plot["Condition"] == c] for c in conditions}

    metrics = [
        ("norm_HK",     f"Normalized to {hk_gene}", "norm_hk"),
        ("fold_change", "Fold Change",               "fold_change"),
    ]

    for value_col, ylabel, suffix in metrics:
        # ---- figure layout: 2 rows via GridSpec ---------------------------
        # Row 0: overview spanning all columns
        # Row 1: n_t individual subplots
        overview_w  = max(6, n_t * (n_c * 0.55 + 0.7) + 2.5)
        subplot_col_w = max(1.8, n_c * 0.9 + 0.6)
        fig_w = max(overview_w, n_t * subplot_col_w + 1.5)
        fig_h = 11.0

        fig = plt.figure(figsize=(fig_w, fig_h))
        gs  = gridspec.GridSpec(
            2, n_t,
            height_ratios=[1.6, 1.2],
            hspace=0.75, wspace=0.45,
            left=0.07, right=0.88, top=0.92, bottom=0.12,
        )

        # ---- overview (spans all columns) ---------------------------------
        ax_main = fig.add_subplot(gs[0, :])
        _, leg_labels = _draw_bars(
            ax_main, targets, conditions, colors, bar_w,
            df_c_map, value_col, ylabel,
            show_legend=True, show_xlabel=True,
        )
        ax_main.set_title(f"{experiment_name}  —  {ylabel}",
                          fontsize=13, pad=8)

        # ---- individual subplots ------------------------------------------
        for t_idx, target in enumerate(targets):
            ax_sub = fig.add_subplot(gs[1, t_idx])

            # Build single-target df_c_map
            sub_df_c_map = {
                c: df_c_map[c][df_c_map[c]["TargetName"] == target]
                for c in conditions
            }
            bar_w_sub = min(bar_w, 0.35)
            _draw_bars(
                ax_sub, [target], conditions, colors, bar_w_sub,
                sub_df_c_map, value_col,
                ylabel=(ylabel if t_idx == 0 else ""),
                show_legend=False, show_xlabel=False,
            )
            ax_sub.set_title(target, fontsize=13, fontweight="bold", pad=6)
            # Label each bar with its condition name (rotated 90°)
            tick_pos = [(c_idx - (n_c - 1) / 2.0) * bar_w_sub
                        for c_idx in range(n_c)]
            ax_sub.set_xticks(tick_pos)
            ax_sub.set_xticklabels(conditions, rotation=90, ha="center", fontsize=8)
            ax_sub.tick_params(axis="x", length=0)
            ax_sub.set_xlim(-0.5 - bar_w_sub * 0.5, 0.5 + bar_w_sub * 0.5)

        # save PDF + PNG
        for ext in ("pdf", "png"):
            path = f"{output_prefix}_{suffix}.{ext}"
            fig.savefig(path, bbox_inches="tight", dpi=150)
            print(f"  Plot saved: {path}")
        plt.close(fig)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    import os
    args = parse_args()
    cfg  = {}
    if args.config:
        cfg = load_config(args.config)

    input_path  = cfg.get("input",  args.input)
    output_path = cfg.get("output", args.output)

    # ---- If no input file given, open a file dialog -----------------------
    if not input_path:
        try:
            import tkinter as tk
            from tkinter import filedialog
            _r = tk.Tk(); _r.withdraw()
            input_path = filedialog.askopenfilename(
                title="Select QuantStudio .xls file",
                filetypes=[("Excel / XLS files", "*.xls *.xlsx"), ("All files", "*.*")],
            )
            _r.destroy()
        except Exception:
            pass
    if not input_path:
        sys.exit("Error: no input file selected.")

    # ---- 1. Load & initial filter -----------------------------------------
    print(f"Loading {input_path} ...")
    df_raw = load_xls(input_path)
    print(f"  Loaded {len(df_raw)} wells.")

    df_filtered = apply_initial_filters(df_raw)
    n_dropped   = len(df_raw) - len(df_filtered)
    if n_dropped:
        print(f"  Dropped {n_dropped} wells (Omit=True or Undetermined/blank CT).")

    samples = sorted(df_filtered["SampleName"].unique(), key=sample_sort_key)
    targets = sorted(df_filtered["TargetName"].unique())

    # ---- 2. Config UI (conditions, HK gene, control, experiment name) -----
    default_out = output_path or os.path.join(
        os.path.dirname(input_path),
        os.path.splitext(os.path.basename(input_path))[0] + "_results.xlsx",
    )
    try:
        import tkinter as tk
        tk.Tk().destroy()
        hk_gene, experiment_name, condition_map, control_condition, \
            output_path, exclude_conditions, condition_order = \
            tkinter_config_ui(samples, targets,
                              default_output=default_out,
                              input_path=input_path)
    except SystemExit:
        raise
    except Exception:
        # Headless fallback — use CLI args
        hk_gene         = cfg.get("housekeeping", args.housekeeping)
        experiment_name = "qPCR Experiment"
        controls_raw    = cfg.get("controls", args.controls)
        control_samples = [s.strip() for s in str(controls_raw).split(",") if s.strip()] \
                          if controls_raw else []
        condition_map   = {s: ("Control" if s in control_samples else "Treatment")
                           for s in samples}
        control_condition  = "Control"
        output_path        = default_out
        exclude_conditions = []
        condition_order    = []

    control_samples = [s for s, c in condition_map.items()
                       if c == control_condition]

    print(f"\nExperiment : {experiment_name}")
    print(f"HK gene    : {hk_gene}")
    print(f"Control    : {control_condition}  ({len(control_samples)} samples)")
    print(f"Conditions : {sorted(set(condition_map.values()))}")

    # ---- 3. Interactive well exclusion ------------------------------------
    try:
        import tkinter as tk
        tk.Tk().destroy()
        df_clean, excluded_wells = tkinter_exclusion(df_filtered)
    except Exception:
        df_clean, excluded_wells = interactive_exclusion(df_filtered)
    if excluded_wells:
        print(f"  Excluded {len(excluded_wells)} wells: "
              f"{sorted(excluded_wells, key=well_sort_key)}")

    # ---- 4. Calculations --------------------------------------------------
    df_clean = compute_2neg_ct(df_clean)
    df_avg   = average_replicates(df_clean)
    df_avg   = normalize_to_hk(df_avg, hk_gene)
    df_avg   = compute_fold_change(df_avg, control_samples)
    df_avg   = add_conditions(df_avg, condition_map)

    # ---- 5. Write Excel output --------------------------------------------
    wb_out = openpyxl.Workbook()
    wb_out.remove(wb_out.active)

    write_ct_sheet(wb_out, df_raw, excluded_wells)
    write_metric_sheet(wb_out, df_avg, hk_gene, "CT avg",      "CT_mean")
    write_metric_sheet(wb_out, df_avg, hk_gene, "2^(-CT) avg", "neg2CT_mean",
                       number_format="0.00E+00")
    write_metric_sheet(wb_out, df_avg, hk_gene, "Norm to HK",  "norm_HK",
                       exclude_hk=True)
    write_metric_sheet(wb_out, df_avg, hk_gene, "Fold Change", "fold_change",
                       exclude_hk=True)

    wb_out.save(output_path)
    print(f"\nExcel saved: {output_path}")

    # ---- 6. Plots ---------------------------------------------------------
    plot_prefix = os.path.splitext(output_path)[0]
    try:
        create_plots(df_avg, hk_gene, experiment_name, plot_prefix,
                     exclude_conditions=exclude_conditions,
                     condition_order=condition_order)
    except ImportError:
        print("  (matplotlib not installed — skipping plots)")


if __name__ == "__main__":
    main()
