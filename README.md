# Claude Tools

A collection of tools built with Claude Code.

---

## qpcr_analysis.py — qPCR Analysis Pipeline

End-to-end analysis of QuantStudio `.xls` output files: well exclusion, CT averaging, housekeeping-gene normalisation, fold-change calculation, Excel output, and publication-ready bar charts.

### Requirements

All dependencies are available in the bundled Anaconda environment (`/opt/anaconda3`). Install manually if needed:

```bash
pip install -r requirements.txt
```

Dependencies: `xlrd`, `pandas`, `openpyxl`, `matplotlib`, `numpy` (tkinter ships with Python).

### How to run

```bash
/opt/anaconda3/bin/python3 qpcr_analysis.py --input YOUR_FILE.xls
```

If `--input` is omitted a file-picker dialog opens automatically.

Optional flags (all settings can also be configured through the GUI):

| Flag | Default | Description |
|------|---------|-------------|
| `--input` | _(file dialog)_ | QuantStudio `.xls` results file |
| `--output` | `<input>_results.xlsx` | Output Excel filename |
| `--config` | — | YAML config file (overrides flags) |

### Workflow

The script opens three sequential GUI windows:

1. **File picker** – shown only when `--input` is not supplied.

2. **Setup UI** – configure the experiment before analysis:
   - Assign a **condition name** to each sample (autocomplete reuses names you've already typed).
   - Select the **housekeeping gene** from a dropdown populated from your targets.
   - Choose the **control condition** (used as the denominator for fold-change).
   - Enter an **experiment name** (pre-filled from the filename) used as the plot title.
   - Set the **output Excel path** with a browse button.
   - Select any **conditions to exclude from plots** (e.g. No-RT controls) via a multi-select list — these samples are still included in the Excel output.

3. **Well exclusion UI** – a scrollable grid of all wells coloured by CT value (dark red = low CT / highly expressed → white → dark blue = high CT / lowly expressed). Click any well to exclude it (turns red with `[X]`); click again to restore. A live status bar tracks all excluded wells. Press **Confirm Exclusions** when done.

### Output files

All outputs are saved next to the Excel file.

#### Excel workbook (`*_results.xlsx`)

| Sheet | Contents |
|-------|----------|
| `CT Values` | Raw CT values per well — targets as rows, samples as columns, one sub-row per replicate. Excluded wells in red, omitted/undetermined in grey. |
| `CT avg` | Per-sample average CT across surviving replicates. |
| `2^(-CT) avg` | Per-sample average 2^(−CT), in scientific notation. |
| `Norm to HK` | 2^(−CT) normalised to the housekeeping gene (HK gene row excluded). |
| `Fold Change` | Norm-to-HK values divided by the mean of the control condition (HK gene row excluded). |

#### Plots (`*_norm_hk.pdf/png` and `*_fold_change.pdf/png`)

Each figure contains two sections:

- **Overview** (top): all targets on a single grouped bar chart. Bars show condition means ± SD; individual biological-replicate values are overlaid as dots.
- **Individual subplots** (bottom row): one panel per target, each with its own y-axis scale, so differences in low-expression genes are clearly visible.

Conditions selected in the "Exclude from plots" list are omitted from both sections.
