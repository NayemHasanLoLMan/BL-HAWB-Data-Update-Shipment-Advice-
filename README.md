# BL-HAWB Shipment Advice Extraction & EpicOMS Section II RPA

**Project ID:** `EPIC-RPA-BL-HAWB-001`  
Production pipeline that extracts Invoice numbers, PO numbers, LOT groups, and all 7 Section II shipment fields from ocean/air shipping documents (`.xlsx`, `.xlsm`, `.xls`, `.csv`, `.tsv`, `.txt`, `.docx`, `.eml`, `.pdf` text + scan fallback, and images) using Azure OpenAI (`gpt-6.3-astra`), resolves PO-only LOTs to Export Invoice Numbers in **EPICOMS OCSF** (`WebFrmExportRelatedInformationSearch`), and saves **Section II** (`WebFrmExportInvoiceregister`) with save-evidence screenshots and automated SharePoint file routing.

## Project Structure

| Path | Purpose |
|---|---|
| `Config/config.json` | Non-secret config: paths, Azure settings, SharePoint folder layout, watcher options, EpicOMS pages & selectors. Never store credentials here. |
| `backend/readers.py` | Pluggable multi-format document readers (`READERS` registry for Excel, CSV/TSV, TXT, DOCX, EML, PDF text + embedded image fallback, and PNG/JPG/WEBP). |
| `backend/extractor.py` | Parallel Azure OpenAI extraction (text + vision, auto-chunking, retry backoff), date/LOT normalization & validation, SHA-256 duplicate skip, and invoice-keyed JSON builder. |
| `backend/erp_rpa.py` | Headless Chrome Playwright session (`ERPPortalSession`) for OCSF login, session expiry recovery, cookieless `(S(...))` URL handling, single-PO-per-LOT lookup with fallback, format-insensitive Section II diff/save (`--blank-only` supported), save-error verification, and evidence screenshot capture. |
| `backend/sharepoint.py` | Stdlib Microsoft Graph API client for SharePoint document libraries (token refresh, retry including HTTP 423 locks, folder creation, upload/download/move). |
| `backend/emailer.py` | Stdlib SMTP completion alert email (`epic.bot@epichk.com`) grouped by updated vs not-found POs. |
| `backend/watcher.py` | Production SharePoint watcher: polls `Input/`, archives to `Project Configuration/Archive/`, runs extract → PO lookup → live Section II save with transient retry, uploads reports & screenshots under `Project Configuration/`, sends completion email alert, and routes files to `Success/` or `Fail/`. |
| `scripts/` | Windows production background scripts (`start_background.ps1`, `stop_background.ps1`, `status_background.ps1`, `install_startup.ps1`). |
| `pipeline.py` | Unified CLI for `sp-check`, `watch`, `extract`, `resolve-po`, `fill`, `login`, or `all`. |
| `INPUT/` | Local input folder for manual CLI runs (flat or organized in subfolders). |
| `Output/` | Local JSON output folder for manual CLI runs. |
| `Logs/` | Local rotating watcher log (`watcher.log`), `watcher_status.json`, PID file, and local screenshots. |
| `Documentation/` | `Process_Flow.md` and `Data_and_Field_Mapping.md`. |

## SharePoint Folder Structure

Under `https://epicdesignersltd.sharepoint.com/sites/CLAutomations` → `Shared Documents / CnL Automations / BL & HAWB Data Update (Shipment Advice)`:

```text
BL & HAWB Data Update (Shipment Advice)/
├── Input/                      # Drop incoming shipment advice files here
├── Success/                    # Completed files moved here automatically
├── Fail/                       # Failed / not-found files moved here
└── Project Configuration/
    ├── Archive/                # Untouched backup copy of every processed file
    ├── Logs/
    │   └── rpa_screenshots/    # Save-evidence Section II screenshots
    ├── Output/                 # Per-file JSON outputs + pipeline_report.csv
    └── MonthlyReport/          # monthly_summary.csv
```

## Deployment Setup

```powershell
python -m venv .venv
.\.venv\Scripts\pip.exe install -r requirements.txt
Copy-Item .env.example .env
# Populate AZURE_OPENAI_*, ERP_*, and SHAREPOINT_* values in .env
```

*(Uses system-installed Chrome via Playwright `channel="chrome"` — no separate browser binary download needed.)*

## Production Operations

```powershell
# 1. Verify SharePoint access and ensure the SharePoint folder structure exists
.\.venv\Scripts\python.exe pipeline.py sp-check
.\.venv\Scripts\python.exe pipeline.py test-email --to hasan.mahmood@epicbd.com

# 2. Start / inspect / stop the live background SharePoint watcher
.\scripts\start_background.ps1                 # Starts live headless watcher (add -BlankOnly to only fill empty ERP fields)
.\scripts\status_background.ps1                # Shows PID and watcher_status.json
.\scripts\stop_background.ps1                  # Graceful stop (finishes current file and closes Chrome)

# 3. Auto-start at Windows login (Task Scheduler, with Startup folder fallback)
.\scripts\install_startup.ps1                  # Add -Uninstall to remove

# Manual CLI runs (live save by default; pass --headed to watch Chrome)
.\.venv\Scripts\python.exe pipeline.py watch --once
.\.venv\Scripts\python.exe pipeline.py extract --workers 4
.\.venv\Scripts\python.exe pipeline.py resolve-po
.\.venv\Scripts\python.exe pipeline.py fill --invoice E10255US26-4176
.\.venv\Scripts\python.exe pipeline.py all --blank-only
```
