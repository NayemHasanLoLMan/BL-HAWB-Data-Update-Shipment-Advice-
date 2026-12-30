# Data & Field Mapping — BL-HAWB to EpicOMS Section II

## 1. Supported Document Formats (`backend/readers.py`)

Files in `INPUT/` are discovered recursively (subfolders like `INPUT/MAERSK/` or `INPUT/HAWB/` are supported; hidden and `~$` lock files are skipped; byte-identical copies are deduplicated via SHA-256).

| Extension(s) | Reader | Notes |
|---|---|---|
| `.xlsx`, `.xlsm` | `read_xlsx` | Uses `openpyxl` with `ws.reset_dimensions()` to recover truncated ERP exports |
| `.xls` | `read_xls` | Uses `xlrd` with Excel serial date conversion |
| `.csv`, `.tsv` | `read_csv` | Auto-sniffs delimiter (`,`, `\t`, `;`, `|`) |
| `.txt` | `read_text` | Plain text / EDI shipping notices |
| `.docx` | `read_docx` | Stdlib XML reader preserving paragraphs and tables in order |
| `.eml` | `read_eml` | Parses subject, plain/HTML body, and inline image attachments |
| `.pdf` | `read_pdf` | Extracts text via `pypdf`; falls back to embedded page images (GPT Vision) on scanned PDFs |
| `.png`, `.jpg`, `.jpeg`, `.webp` | `read_image` | Base64 data URL sent directly to Azure GPT Vision |

**Adding a new format:** Add one `(path: Path) -> DocumentContent` function in `backend/readers.py` and register its extension in `READERS`.

**Adding buyer-specific extraction rules:** Append plain-English rules to `azure.extra_prompt_rules` in `Config/config.json` (no Python edits needed).

## 2. Grouping & Invoice Resolution Rules

| Source Layout | Grouping Key | Invoice Resolution |
|---|---|---|
| Multiple invoices, no `LOT` (or comma/semicolon-joined cell) | `invoice_number` | Direct from file (`invoice_source: "file"`) |
| Invoice + POs + `LOT` / `DOCS QNT'Y` | `invoice_number` | Direct from file (`invoice_source: "file"`) |
| Multiple POs, no invoice, has `LOT` | `lot` (merges split-container rows & seals across sheets/chunks) | Single-PO lookup on `WebFrmExportRelatedInformationSearch` (`ExportPO`), falling back to next PO in LOT on miss (`invoice_source: "erp"`) |
| Single PO, no invoice, no `LOT` | Ungrouped PO | ERP `ExportPO` lookup (`invoice_source: "erp"`) |

## 3. EpicOMS Section II Field Mapping (`WebFrmExportInvoiceregister`)

| JSON Key (`section_ii.*`) | ERP Section II Label | Selector (`Config/config.json`) | Ocean B/L & Air HAWB Source Labels |
|---|---|---|---|
| `etd` | `ETD (OBL Date)` | `#MainContent_tbEtdCgpDate` | `ETD CGP`, `First ETD`, `ETD ORIGIN`, `ETD1`, `ETS`, `Flight Date`; normalized to `dd-MMM-yyyy` |
| `feeder_vsl_voyage` | `Feeder VSL & Voyage` | `#MainContent_tbFeeder` | Origin feeder vessel + voyage, or first flight number for air freight (`<VESSEL> <VOYAGE>`) |
| `mother_vsl_voyage` | `Mother Vessel & Voyage` | `#MainContent_tbMotherVsl` | Mother/ocean vessel + voyage, or connecting flight (`null` for direct sailings/flights) |
| `seal_number` | `Seal Number` | `#MainContent_tbSeal` | Carrier `Seal` / `SEAL NO` (excludes `Cable Seal` / `Buyer Seal`; comma-joined across split containers; `null` for air freight if absent) |
| `obl_number` | `OB/L Number` | `#MainContent_tbOblNo` | `OBL`, `OBL No`, `MBL`, `MB/L #`, `CARRIER BL No.`, `BL`, `MAWB`, `Master AWB` |
| `hbl_fcr_number` | `HB/L/FCR Number` | `#MainContent_tbHblFcr` | `HBL`, `HB/L #`, `FCR`, `FCR NO`, `HAWB`, `House AWB` |
| `eta` | `ETA` | `#MainContent_tbEtaDate` | Final destination port/airport arrival (`ETA FINAL DEST`, `ETA2`, `Third ETA`, `Second ETA`); normalized to `dd-MMM-yyyy` |

## 4. `Output/output.json` Schema

- **`summary`**: `total_files`, `duplicate_files_skipped`, `total_invoices`, `ready_to_submit`, `incomplete`, `unresolved_no_invoice`, `duplicate_invoices_skipped`.
- **`invoices`**: Dictionary keyed & sorted by `invoice_number`. Each entry contains `ready_to_submit`, `missing_fields`, `rpa_status`, `invoice_source`, `source_file`, `lot`, `po_numbers`, `section_ii`, optional `warnings` (only present if date/scan issues occurred), plus live audit fields (`erp_before`, `rpa_updates`, `screenshot`) once Section II save runs.
- **`unresolved`**: LOTs/entries without a resolved ERP invoice (e.g., external non-Epic vendors or unreadable scans).
