# Automation Portfolio

This repository collects reusable desktop, API, and Excel VBA automation projects sanitized for public sharing.

The original workbooks, documents, executable files, packaged archives, and real business data are not included. The repository contains source code, generic sample data, and local configuration examples only.

## Desktop Applications

| Folder | Application |
| --- | --- |
| `apps/shift-scheduler` | Windows shift scheduling desktop application with an optional FastAPI and SQL Server backend. |
| `apps/work-instruction-translator` | Desktop batch translator for DOCX, PPTX, XLSX, and PDF work instructions. |

## Excel VBA Projects

| Folder | Automation |
| --- | --- |
| `src/monthly-report-generator` | Generates monthly workbook copies from a selected template and replaces month labels across worksheets. |
| `src/debit-report-dashboard` | Imports rows from a selected source workbook into a debit log, then builds summary tables, pivots, charts, and a report sheet. |
| `src/downtime-updater` | Updates a downtime target workbook from date-based source folders. Target/source paths are selected at runtime or supplied through environment variables. |
| `src/lpa-scheduler` | Builds month-by-month LPA schedule workbooks from a template while preserving calendar layout and task rotation rules. |
| `src/rework-reporting` | Cleans rework source data, builds pivot tables, creates charts, and refreshes monthly summary dashboards. |
| `src/scrap-importer` | Imports selected scrap files into a copied master template and writes results into the next available output columns. |

## Security Notes

- Real `.env` files are ignored by Git.
- Office source workbooks and generated data files are ignored by Git.
- Python caches, virtual environments, frontend builds, and packaged application artifacts are ignored by Git.
- No API keys, passwords, or tokens are stored in the committed source.
- Hardcoded personal paths and user-specific messages were removed or generalized before publishing.

## Using the Modules

1. Open the target workbook in Excel.
2. Press `Alt+F11` to open the VBA editor.
3. Import the relevant `.bas` file from `src/...`.
4. Review the constants at the top of the module and adjust workbook sheet names or layout assumptions for your template.
5. Run the public entry-point macro for that module.

Some modules depend on Excel desktop features such as `FileDialog`, PivotTables, charts, and `Scripting.Dictionary`.

## Local Environment

Copy `.env.example` to `.env` for local notes or launch scripts. Excel VBA does not automatically load `.env`; modules that use `Environ$` read Windows process environment variables.

For `DowntimeUpdater.bas`, these optional variables are supported:

- `DOWNTIME_TARGET_PATH`
- `DOWNTIME_SOURCE_ROOT`
