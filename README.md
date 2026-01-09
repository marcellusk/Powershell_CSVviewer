# CSV Viewer (WinForms)

A PowerShell 5.1 WinForms utility for viewing and filtering CSV files, with
sortable columns, column visibility controls, find/replace, and export to JSON/CSV.

## Requirements

- Windows PowerShell 5.1
- .NET Framework (WinForms)

## Run

- Double-click `run_csvviewer.cmd`.
- Or run the script directly:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\csvtojson.ps1
```

## Default CSV on startup

At the top of `csvtojson.ps1`, set:

```powershell
$script:DefaultCsvFileName = "sample.csv"
```

If the file exists in the same folder, it auto-loads at launch.

## Delimiter selection

The delimiter radio group controls how the CSV is parsed. Changing it reloads
the current file:

- Auto: detect from the header line.
- Comma / Semicolon / Pipe / Tab: force that delimiter.
- Custom: enter a single character in the textbox.

## Features

- Load CSV: `Load CSV...`
- Column headers: toggle with `Show column headers`.
- Sorting: click any column header.
- Column visibility: right-hand checklist, plus `Show All` / `Hide All`.
- Search: filter across all columns or a selected column.
- Find/Replace: optional scope (all columns or one), and visible-only option.
- Copy:
  - Ctrl+C: copy the current cell value.
  - `Copy Selected Rows`: copy selected rows using the chosen delimiter,
    with proper CSV quoting.
- Export:
  - `Save View as JSON...` (visible columns only)
  - `Save View as CSV...` (visible columns only)

## Notes

- Sorting uses typed columns for better numeric/date ordering.
- CSV parsing uses the selected delimiter; if data looks wrong, change the
  delimiter and the grid will refresh.
