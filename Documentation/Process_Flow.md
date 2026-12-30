# Process Flow — BL-HAWB Extraction & EpicOMS Section II RPA

**Project ID:** `EPIC-RPA-BL-HAWB-001`

## Production End-to-End Flow

```mermaid
flowchart TD
    A["1. SharePoint Watcher polls Input/<br/>Stability check + supports 13 file formats"] --> B["2. Archive & Read (backend/readers.py)<br/>Copy raw file to Project Configuration/Archive/<br/>Extract text or embedded/scan images"]
    B --> C["3. Azure OpenAI Extraction (backend/extractor.py)<br/>Auto-chunk large files + retry 429/5xx + Config extra_prompt_rules"]
    C --> D["4. Normalize, Validate & Merge<br/>dd-MMM-yyyy dates, eta>=etd check, comma-invoice split, LOT/seal merge"]
    D --> E{"Invoice number<br/>in source file?"}
    E -- "Yes" --> G["Ready Invoice Queue"]
    E -- "No (PO only)" --> F["5. ERP PO Lookup (WebFrmExportRelatedInformationSearch)<br/>1 PO per LOT with fallback + auto re-login on session expiry"]
    F -- "1 unique invoice" --> G
    F -- "Not found / Ambiguous" --> U["Record in unresolved[]"]
    G --> H["6. WebFrmExportInvoiceregister -> Edit<br/>Exact ExportInvoiceNo match -> Section II tab"]
    H --> I["Batched DOM read + format-insensitive compare<br/>Supports --blank-only or full update"]
    I --> J{"Fields need update?"}
    J -- "No" --> K["Click Cancel -> status=already_matches"]
    J -- "Yes" --> L["Fill fields + dismiss calendar popup<br/>Capture evidence screenshot -> Click Save -> Verify no ERP errors"]
    K --> M["7. Upload JSON, CSV, MonthlyReport & screenshots<br/>under Project Configuration/"]
    L --> M
    M --> N{"All invoices ok<br/>and total > 0?"}
    N -- "Yes" --> O["Move source file to Success/"]
    N -- "No" --> P["Move source file to Fail/"]
```
