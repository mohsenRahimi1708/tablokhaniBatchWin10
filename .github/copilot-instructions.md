# Tablokhani Batch Export

## Project shape

- This is a Windows-oriented Python automation/console application that signs into `tablokhani.com`, selects the "نمای کلی" stock-notification view, toggles sidebar filters, and exports each result table as an `.xlsx` file.
- `tablokhani_batch_export.py` is the application entry point and contains the Selenium login/session flow, filter discovery and reset logic, table extraction, CLI, Excel export, and run logging.
- `tablokhani_dates.py` is a dependency-free Jalali/Solar Hijri date implementation and filename sanitizer. Keep calendar and filename behavior isolated from Selenium code here.
- `Tablokhani.spec` is the PyInstaller specification for the distributable `Tablokhani` executable. Generated `build/` and `dist/` trees are output, not source.
- Dependencies and Python support are declared in `pyproject.toml`; `uv.lock` is the locked environment. The project requires Python 3.9+ and uses Selenium, pandas, openpyxl, lxml, and PyInstaller.

## Setup and running

Use the repository-local virtual environment and `uv`:

```powershell
uv sync
uv run python tablokhani_batch_export.py
```

Useful CLI forms from the application itself:

```powershell
uv run python tablokhani_batch_export.py --filters "1,3-5"
uv run python tablokhani_batch_export.py --filters "کد به کد طلایی"
uv run python tablokhani_batch_export.py --headless --export-dir D:\exports
```

No automated test or lint suite is configured. Run the dependency-free Jalali date checks directly:

```powershell
uv run python tablokhani_dates.py
```

Build the Windows executable with the existing spec:

```powershell
uv run pyinstaller Tablokhani.spec
```

Do not assume the browser automation can be verified without network access and a valid Tablokhani account/session.

## Authentication and runtime state

- Credentials are read from `TABLOKHANI_EMAIL` and `TABLOKHANI_PASSWORD`; otherwise the CLI prompts for them.
- `.tablokhani_session.pkl` caches cookies and localStorage data to reuse login state. It is gitignored and contains sensitive session data; never commit or log its contents.
- `clear_session_file()` deletes an invalid cached session before interactive login.
- The default export root is `C:\Tablokhani_Exports` on Windows, or `Tablokhani_Exports` elsewhere. It can be overridden with `TABLOKHANI_EXPORT_DIR` or `--export-dir`.
- Each run creates a Jalali-timestamped folder and an equivalent `<stamp>__batch.log`. File timestamps are generated when a filter finishes loading.

## Execution flow and architecture

Understand the main batch loop in this order:

1. `build_driver()` creates Chrome with Persian UI settings.
2. `restore_session()` attempts cookies/localStorage restoration; otherwise `perform_login()` signs in through the email/password tab.
3. `open_stock_page()` explicitly navigates to `/stock-notification`, then `select_overview()` force-clicks the "نمای کلی" tab.
4. `discover_toggles()` maps sidebar filter labels to Selenium switch elements.
5. `reset_toggles()` turns all sidebar filters off and verifies remaining ON states.
6. `select_filters()` resolves `--filters` by all, 1-based indices/ranges, Persian names, or interactive selection.
7. The batch loop enables one filter, waits for a stable grid, calls `scrape_table()`, exports an Excel file, and disables the filter in `finally`.
8. `log()` mirrors console lines into the run log until the browser is closed.

## Table extraction conventions

- `EXTRACT_TABLE_JS` first tries ARIA roles, then native tables, then class-based div grids.
- `scrape_table()` waits for the grid row/cell count to stabilize before extraction and has a pandas/lxml fallback via `_fallback_html_frame()`.
- `_build_frame()` normalizes variable-width rows and de-duplicates repeated headers with suffixes such as `_2`.
- `export_frame()` uses `safe_filename()` for both the output filename and Excel sheet name. Filenames include a Jalali timestamp and normalized filter label.
- Duplicate export and log paths are made unique by `_2`, `_3`, and similar suffixes.

## Selenium-specific conventions

- The live application DOM is unreliable, so text matching is intentionally normalized: ZWNJ is converted to a regular space and repeated whitespace is collapsed.
- XPath text matching is used for Persian labels. Use `_xpath_literal()` instead of interpolating values directly into XPath.
- Dynamic elements are re-discovered before toggle operations; `_switch_is_on()` supports ARIA state, checkbox state, CSS classes/data state, and CSS background-color fallback.
- `_clickable_ancestor()` and `click_js()` deliberately force clicks through overlays or non-standard ARIA controls.
- Per-filter failures are caught and recorded so the batch continues. Fatal setup/login failures return an error status and do not proceed.

## Editing guidance

- Keep `tablokhani_dates.py` free of third-party imports because it is a standalone arithmetic utility.
- Preserve the Jalali `{Y}{m}{d}_{H}{M}{S}` stamp format and the Windows-invalid-character handling in `safe_filename()`.
- When changing the stock page UI selectors, update the focused constants or helpers in `tablokhani_batch_export.py` rather than embedding one-off XPath/CSS strings in the batch loop.
- Keep reset behavior and filter toggling separate: overview selection must remain the first stock-page operation, and reset must only affect the discovered right-hand sidebar switches.
- A change to exported XLSX structure should keep `index=False`, a normalized/deduplicated header set, and collision-safe paths.
