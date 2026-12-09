# AI Invoice & Receipt Extractor

An automated Python + Gemini pipeline that extracts structured accounting fields and line items from mixed PDF invoices, scanned receipts, and images into a multi-sheet Excel workbook (`Invoices_Summary` and `Line_Items`) with automated anomaly checks and an audit trail.

## Key Features
- **Batch Multi-Format Processing:** Reads `.pdf`, `.png`, `.jpg`, `.jpeg`, and `.webp` files from `input_docs/` in one run.
- **Structured Schema Extraction:** Uses Pydantic models with structured JSON responses to keep columns consistent across vendors and currencies (e.g., `INR`, `USD`).
- **Automated Anomaly Detection:** Flags potential accounting discrepancies in `needs_review` and `anomaly_flags`, including:
  - `TOTAL_MISMATCH` when `subtotal + tax_amount` does not match `total_amount`
  - `LINE_ITEMS_DIFF` when line-item totals diverge from the reference subtotal/total
  - `MISSING_INVOICE_NO` when an invoice or receipt number is absent
  - `NON_POSITIVE_TOTAL` when total amounts are zero or negative
- **Excel + JSON Audit Output:** Exports `output/invoices_extracted.xlsx` (`Invoices_Summary`, `Line_Items`, and `Errors` if any) alongside `output/extraction_audit.json`.
- **Lightweight Excel Export:** Uses `openpyxl` directly so it runs cleanly without heavy data-science C-extension dependencies.

## Project Structure

```text
ai-invoice-extractor/
├── extractor.py
├── requirements.txt
├── .gitignore
├── README.md
├── assets/          # Optional: screenshots for portfolio & docs
├── input_docs/      # Place sample PDFs and receipt images here
└── output/          # Generated invoices_extracted.xlsx & extraction_audit.json
```

## Setup & Usage

1. **Clone the repository and enter the folder:**
   ```bash
   git clone [https://github.com/sanikaMohite7/ai-invoice-extractor.git](https://github.com/sanikaMohite7/ai-invoice-extractor.git)
   cd ai-invoice-extractor
   ```

2. **Create and activate a virtual environment:**
   ```bash
   python -m venv venv
   # Windows (PowerShell):
   venv\Scripts\activate
   # macOS/Linux:
   source venv/bin/activate
   ```

3. **Install dependencies:**
   ```bash
   python -m pip install -r requirements.txt
   ```

4. **Set your Gemini API key and run the extractor:**
   ```bash
   # Windows (PowerShell):
   $env:GEMINI_API_KEY="your_api_key_here"
   # Windows (CMD):
   set GEMINI_API_KEY=your_api_key_here
   # macOS/Linux:
   export GEMINI_API_KEY="your_api_key_here"

   python extractor.py
   ```

## Sample Run & Demo
- **Loom Walkthrough:** `[Paste your Loom link here]`
- **Screenshots:** Add images under `assets/` and link them below once captured:
  - `![Terminal Run](assets/terminal_run.png)`
  - `![Excel Summary](assets/excel_summary.png)`
