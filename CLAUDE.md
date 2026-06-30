# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project overview

A single-file Tkinter/ttkbootstrap desktop GUI app ("Antecedent Rainfall Calculator", currently v2.7) — everything lives in [rainbefore.py](rainbefore.py). There is no package structure, test suite, or build tooling beyond PyInstaller specs in `exe_output/`. This is not a git repository.

The app computes antecedent (preceding) rainfall totals (3/5/7-day rolling sums) for crop-planting dates and joins them into a user-supplied "Template" spreadsheet, producing a `Master_Antecedent_Rainfall_*.xlsx` file with identical row count to the input Template. The UI and all in-app help text/comments are in Thai.

## Running the app

```bash
python rainbefore.py
```

Requires: `numpy`, `pandas`, `openpyxl` (for `.xlsx` I/O), `tkinter`, `ttkbootstrap`. No requirements.txt exists — the known-good environment is the conda env captured in `exe_output/clean_venv` (Python 3.11.15).

There are no automated tests and no lint config in this repo.

## Building the .exe

PyInstaller spec files live in `exe_output/`. The current one is `exe_output/rainbefore.spec` (paths inside it are hardcoded to a local conda env `dist_env` and `D:/Cropwat/rainbefore/rainbefore.py` — adjust paths if rebuilding on a different machine):

```bash
pyinstaller exe_output/rainbefore.spec
```

Output goes to `exe_output/dist/`. Older versioned spec files (`v2.4`, `v2.5`, `v2.5.1`, `v2.5.2`) are kept for reference/rollback, not actively maintained.

## Architecture

Everything is in one file, organized top to bottom as: module-level helpers → `AntecedentRainApp` class (all UI + processing logic) → entry point.

### Core data flow ("Template-Join Mode")

The defining design decision (see module docstring) is that **output row count always equals Template row count exactly** — rainfall data is joined onto the template, never the other way around:

1. **Template** (`_load_template`) — any crop's planting-date spreadsheet, loaded whole, rows without `Planting_date` dropped. Must have a `Planting_date` column; `Rain_station` (falls back to first column) and `Year` are used if present but optional.
2. **Input `_fill` files** (`read_fill_file`) — one raw rainfall file per station, filename must start with the station ID (e.g. `450006_fill.xlsx`). `build_station_file_map` maps station ID → filepath via filename prefix regex, and warns on collisions.
3. Template is grouped by station (`_st_key`, normalized via `norm_station_id`). For each station group, the matching `_fill` file is parsed into a flat daily rainfall series (`read_fill_file` → `compute_antecedent`), then `Rain_3d_before/5d_before/7d_before` are mapped back onto template rows by `Planting_date` lookup (`_process_core`).
4. Stations present in the Template but missing a `_fill` file still appear in the output with `NaN` rain columns (never dropped).
5. All station results are concatenated and exported to `.xlsx` (two sheets: `All_Stations`, `Summary_Stats`), optionally also `.csv`.

### Rainfall computation details (`compute_antecedent`)

- Rolling windows are defined by `WINDOWS = (3, 5, 7)` days, **excluding** the current day (`.shift(1)` before `.rolling()`).
- Normal mode: reindexes to a continuous `date_range` so missing days don't silently shrink the window; `min_periods` = window size, so leading rows without enough history become `NaN`.
- `strict_window` option: if any day inside a window is missing, the whole window result becomes `NaN` (instead of treating missing as 0).
- `skip_feb29` option ("Skip Leap Day"): Feb 29 is excluded entirely from parsing in `read_fill_file`, and `compute_antecedent` is told `has_gaps=True` so it does *not* reindex to a continuous range — this keeps Julian dates aligned to a 365-day calendar across leap years. Template rows with `Planting_date` = Feb 29 still appear but get `NaN` rain.
- `_valid_{n}` / `Rain_{n}d_validdays` columns track how many real (non-missing) days contributed to each window, surfaced in the Data Quality tab when `include_quality_cols` is enabled.

### `_fill` file format

Raw rainfall files are a fixed-layout grid, not a simple table: each column is one year (year detected via regex on row index 1), and within a column, rows are addressed by `2 + cumulative_days_per_month + day - 1` (`read_fill_file`). `parse_rain_value` interprets cell values: numeric, `T`/`TRACE`/`TR` → `TRACE_VALUE` (0.0), blank/`NA`/etc → missing, negative → clamped to 0 with a "negative" flag. CSV/Excel reads try multiple encodings via `CSV_ENCODINGS` (`read_csv_robust`) since source files are often Thai Excel exports (`cp874`/`tis-620`).

### Template Year Expander (separate tab/feature)

A second, independent feature (`_build_yearexpand_tab` and friends, `run_year_expand`) takes a *single-year* (or multi-year) sample Template and replicates its row pattern across an arbitrary year range (e.g. `1981-2020`), recalculating `Planting_Julian_date` per actual calendar (leap-year aware) while leaving `Rain_*d_before` columns blank — the output is meant to be fed back in as the Template for the main flow. Grouping for replication is by all non-excluded "meta" columns (`_get_meta_cols`); date patterns that wrap across year boundaries (e.g. Nov→Jan planting windows) are handled by `_expand_group_dates`'s year-offset logic.

### Crop name field

`crop_name_var` is shared/synced between the Main tab and the Year Expander tab and is auto-guessed from the Template filename (`guess_crop_name`) but freely editable. It gets sanitized (`sanitize_filename_part`) and prefixed/suffixed into output filenames so multiple crops' outputs don't collide.

### Threading / UI-safety convention

Long-running work (`_process_core`, triggered by `start_thread`) runs in a background `Thread`; all UI mutations from that thread go through `self.root.after(0, ...)` wrappers (`_ui_info`, `_ui_warn`, `_ui_error`, `_ui_toast`, `log`, `set_status`, `update_progress`). Cancellation is cooperative via a `threading.Event` (`_cancel_event`) checked between station iterations.

### Config persistence

User options (output dir, checkboxes, crop name, year spec) persist across runs via JSON at `~/.antecedent_rain_config.json` (`CONFIG_FILE`, `load_config`/`save_config`).
