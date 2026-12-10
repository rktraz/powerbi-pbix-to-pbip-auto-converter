# Power BI PBIX → PBIP Auto Converter

Windows UI automation that opens `.pbix` files in **Power BI Desktop** and saves them as **Power BI Project (`.pbip`)** folders so coding agents can read and reason about reports.

## Why

A `.pbix` is a zip with a readable report layout, but the semantic model lives in a compressed VertiPaq blob. Agents cannot usefully inspect measures, relationships, M queries, or visual field bindings from the binary file alone.

A `.pbip` project is plain text:

| Path | Contents |
|------|----------|
| `<name>.Report/` | PBIR JSON — pages, visuals, field bindings, filters, formatting |
| `<name>.SemanticModel/` | TMDL — tables, columns, relationships, DAX measures, Power Query M |
| `<name>.pbip` | Small project pointer file |

**End goal:** batch-convert dashboards to `.pbip`, then use tools like Claude Code or Codex on those folders to analyze formulas, data sources, and visual design. There is no good direct API for “read this local Desktop report” otherwise; Desktop’s Save as `.pbip` is Windows-only and has no official CLI.

## How it works

`pbix_to_pbip.py` drives Power BI Desktop with **pywinauto** (UIA):

1. Launch Desktop with each `.pbix` (non-elevated).
2. Wait until the report window is ready.
3. **File → Save as → Browse this device**.
4. Set type to **Power BI project files (`*.pbip`)**, set the output path, Save.
5. Dismiss follow-up prompts; wait for `.pbip` + `.Report` / `.SemanticModel`.
6. Close Desktop and continue the batch. Results go to a CSV log.

Controls are activated with UIA **Invoke/Select** (not mouse `SendInput`) so the run is more reliable when focus is awkward. Do **not** run Power BI Desktop as Administrator — elevated windows cannot be automated from a normal Python process.

## Requirements

- Windows with **Power BI Desktop** installed
- Python 3.10+
- Once in Desktop: **File → Options and settings → Options → Preview features** → enable **Power BI Project (`.pbip`) save option** (and PBIR if listed), then restart Desktop

## Setup

```powershell
python -m venv .venv
.\.venv\Scripts\pip install -r requirements.txt
```

## Usage

```powershell
# Convert every .pbix in a folder
.\.venv\Scripts\python.exe pbix_to_pbip.py path\to\pbix_folder --out path\to\output_folder

# Recursive, longer load timeout
.\.venv\Scripts\python.exe pbix_to_pbip.py path\to\pbix_folder --out path\to\output_folder --recursive --timeout 300

# Dump UI control tree for the first file (debugging selectors)
.\.venv\Scripts\python.exe pbix_to_pbip.py path\to\pbix_folder --inspect
```

Output layout:

```text
<out>/
  ReportName.pbip
  ReportName.Report/
  ReportName.SemanticModel/
  conversion_log.csv
```

Do not use the mouse/keyboard while a batch is running. Prefer copies of reports; files that need credentials or a refresh on open may fail (see the CSV log).

## After conversion (agent workflow)

1. Open `<name>.Report/definition/` for pages and per-visual JSON.
2. Open `<name>.SemanticModel/definition/` for TMDL (measures, relationships, M).
3. Keep git history or backups before editing PBIR/TMDL — bad edits can break Desktop open.

**Not in plain text:** imported row data (often `.pbi/cache.abf`) and computed visual values. For actual values, use something like PBIXRay on the original `.pbix`, DAX against the model, or the underlying source via M from TMDL.

## Limits

- Windows + Desktop only (no macOS Desktop, no official convert CLI)
- Preview feature must be enabled
- Elevated Desktop instances will block automation
- UI labels can change across Desktop versions (`--inspect` helps)
