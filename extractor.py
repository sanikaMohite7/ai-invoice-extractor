import json
import mimetypes
import os
from pathlib import Path
from typing import List, Optional

from google import genai
from google.genai import types
from openpyxl import Workbook
from pydantic import BaseModel, Field

# --- Configuration ---
INPUT_DIR = Path("input_docs")
OUTPUT_DIR = Path("output")
MODEL_NAME = os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite")
SUPPORTED_EXTENSIONS = {".pdf", ".png", ".jpg", ".jpeg", ".webp"}


# --- 1. Structured Output Schema ---
class LineItem(BaseModel):
    description: str = Field(description="Item or service description")
    quantity: Optional[float] = Field(default=None, description="Quantity purchased")
    unit_price: Optional[float] = Field(default=None, description="Unit price before tax")
    line_total: Optional[float] = Field(default=None, description="Line item total amount")


class InvoiceRecord(BaseModel):
    document_type: str = Field(description="Invoice, Receipt, or Credit Note")
    vendor_name: str = Field(description="Seller, merchant, or service provider name")
    vendor_tax_id: Optional[str] = Field(
        default=None, description="GSTIN, VAT, EIN, or tax registration ID if present"
    )
    invoice_number: Optional[str] = Field(default=None, description="Invoice or receipt number")
    issue_date: Optional[str] = Field(default=None, description="Date in YYYY-MM-DD format if possible")
    currency: str = Field(default="INR", description="Currency code or symbol, e.g. INR, USD, EUR")
    subtotal: Optional[float] = Field(default=None, description="Amount before tax")
    tax_amount: Optional[float] = Field(default=None, description="Total tax / GST / VAT amount")
    total_amount: float = Field(description="Final total amount on the document")
    payment_status: Optional[str] = Field(
        default=None, description="Paid, Unpaid, Partial, or Unknown"
    )
    line_items: List[LineItem] = Field(default_factory=list, description="Line items on the document")


# --- 2. Anomaly & Sanity Checks ---
def check_anomalies(record: InvoiceRecord) -> List[str]:
    flags = []

    if record.total_amount <= 0:
        flags.append("NON_POSITIVE_TOTAL")

    if record.subtotal is not None and record.tax_amount is not None:
        expected_total = round(record.subtotal + record.tax_amount, 2)
        if abs(expected_total - round(record.total_amount, 2)) > 1.0:
            flags.append(
                f"TOTAL_MISMATCH(calc={expected_total}, doc={round(record.total_amount, 2)})"
            )

    if record.line_items:
        item_sum = sum(
            item.line_total for item in record.line_items if item.line_total is not None
        )
        reference_amount = (
            record.subtotal if record.subtotal is not None else record.total_amount
        )
        if item_sum > 0 and reference_amount > 0:
            diff = abs(item_sum - reference_amount)
            tolerance = max(2.0, 0.05 * reference_amount)
            if diff > tolerance:
                flags.append(
                    f"LINE_ITEMS_DIFF(items={round(item_sum, 2)}, ref={round(reference_amount, 2)})"
                )

    if not record.invoice_number or not record.invoice_number.strip():
        flags.append("MISSING_INVOICE_NO")

    return flags


# --- 3. Single File Extraction ---
def detect_mime_type(file_path: Path) -> str:
    ext = file_path.suffix.lower()
    if ext == ".pdf":
        return "application/pdf"
    if ext in {".jpg", ".jpeg"}:
        return "image/jpeg"
    if ext == ".png":
        return "image/png"
    if ext == ".webp":
        return "image/webp"
    guessed, _ = mimetypes.guess_type(str(file_path))
    return guessed or "application/octet-stream"


def extract_document(client: genai.Client, file_path: Path) -> dict:
    mime_type = detect_mime_type(file_path)
    file_bytes = file_path.read_bytes()

    prompt = (
        "Extract structured accounting fields and line items from this invoice or receipt. "
        "Do not invent missing numbers; return null if a value is absent or unreadable. "
        "Keep numeric amounts as numbers without currency symbols."
    )

    response = client.models.generate_content(
        model=MODEL_NAME,
        contents=[
            types.Part.from_bytes(data=file_bytes, mime_type=mime_type),
            prompt,
        ],
        config=types.GenerateContentConfig(
            system_instruction=(
                "You are a precise financial document extraction engine. "
                "Return accurate structured output matching the schema."
            ),
            response_mime_type="application/json",
            response_schema=InvoiceRecord,
        ),
    )

    record = InvoiceRecord.model_validate_json(response.text)
    flags = check_anomalies(record)

    summary_row = {
        "source_file": file_path.name,
        "doc_type": record.document_type,
        "vendor_name": record.vendor_name,
        "vendor_tax_id": record.vendor_tax_id,
        "invoice_number": record.invoice_number,
        "issue_date": record.issue_date,
        "currency": record.currency,
        "subtotal": record.subtotal,
        "tax_amount": record.tax_amount,
        "total_amount": record.total_amount,
        "payment_status": record.payment_status,
        "needs_review": "YES" if flags else "NO",
        "anomaly_flags": ", ".join(flags) if flags else "None",
    }

    line_item_rows = [
        {
            "source_file": file_path.name,
            "invoice_number": record.invoice_number,
            "vendor_name": record.vendor_name,
            "description": item.description,
            "quantity": item.quantity,
            "unit_price": item.unit_price,
            "line_total": item.line_total,
        }
        for item in record.line_items
    ]

    return {
        "summary": summary_row,
        "items": line_item_rows,
        "raw_extracted": record.model_dump(),
    }


# --- 4. Excel Helper ---
def write_rows_to_sheet(ws, headers: List[str], rows: List[dict]) -> None:
    ws.append(headers)
    for row in rows:
        ws.append([row.get(col) for col in headers])


# --- 5. Batch Processing & Excel Export ---
def run_batch_extraction() -> None:
    api_key = os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
    if not api_key:
        raise EnvironmentError(
            "Missing API key. Set GEMINI_API_KEY (or GOOGLE_API_KEY) in your environment."
        )

    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    files = sorted(
        p
        for p in INPUT_DIR.iterdir()
        if p.is_file() and p.suffix.lower() in SUPPORTED_EXTENSIONS
    )

    if not files:
        print(
            f"No supported files found in '{INPUT_DIR}/'. Add PDF, PNG, JPG, or WEBP files and run again."
        )
        return

    client = genai.Client(api_key=api_key)

    summaries = []
    all_line_items = []
    audit_log = []
    errors = []

    print(f"Found {len(files)} file(s) in '{INPUT_DIR}/'. Starting extraction...\n")

    for file_path in files:
        try:
            result = extract_document(client, file_path)
            summaries.append(result["summary"])
            all_line_items.extend(result["items"])
            audit_log.append(
                {
                    "file": file_path.name,
                    "status": "ok",
                    "anomaly_flags": result["summary"]["anomaly_flags"].split(", ")
                    if result["summary"]["needs_review"] == "YES"
                    else [],
                    "data": result["raw_extracted"],
                }
            )

            line = (
                f"[OK] {file_path.name} -> {result['summary']['vendor_name']} | "
                f"Total: {result['summary']['currency']} {result['summary']['total_amount']} | "
                f"Review: {result['summary']['needs_review']}"
            )
            if result["summary"]["needs_review"] == "YES":
                line += f" ({result['summary']['anomaly_flags']})"
            print(line)

        except Exception as exc:
            err_text = str(exc)
            errors.append({"source_file": file_path.name, "error": err_text})
            audit_log.append(
                {
                    "file": file_path.name,
                    "status": "error",
                    "error": err_text,
                }
            )
            print(f"[ERR] {file_path.name} -> {err_text}")

    excel_path = OUTPUT_DIR / "invoices_extracted.xlsx"
    wb = Workbook()

    ws_summary = wb.active
    ws_summary.title = "Invoices_Summary"
    summary_headers = [
        "source_file",
        "doc_type",
        "vendor_name",
        "vendor_tax_id",
        "invoice_number",
        "issue_date",
        "currency",
        "subtotal",
        "tax_amount",
        "total_amount",
        "payment_status",
        "needs_review",
        "anomaly_flags",
    ]
    write_rows_to_sheet(ws_summary, summary_headers, summaries)

    ws_items = wb.create_sheet(title="Line_Items")
    item_headers = [
        "source_file",
        "invoice_number",
        "vendor_name",
        "description",
        "quantity",
        "unit_price",
        "line_total",
    ]
    write_rows_to_sheet(ws_items, item_headers, all_line_items)

    if errors:
        ws_errors = wb.create_sheet(title="Errors")
        write_rows_to_sheet(ws_errors, ["source_file", "error"], errors)

    wb.save(excel_path)

    json_path = OUTPUT_DIR / "extraction_audit.json"
    json_path.write_text(json.dumps(audit_log, indent=2), encoding="utf-8")

    print("\n--- Run Complete ---")
    print(f"Excel report : {excel_path.resolve()}")
    print(f"Audit log    : {json_path.resolve()}")


if __name__ == "__main__":
    run_batch_extraction()