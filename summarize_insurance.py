"""
Insurance PDF Summarizer & Excel Comparator
-------------------------------------------
Reads house insurance proposal PDFs, extracts key details using Claude AI,
and exports a comparison table to Excel.

Usage:
    python summarize_insurance.py                  # reads all PDFs in ./pdfs/
    python summarize_insurance.py a.pdf b.pdf      # specific files
    python summarize_insurance.py --folder ./docs  # custom folder
"""

import os
import sys
import json
import argparse
from pathlib import Path
from typing import Optional

import pdfplumber
import anthropic
from pydantic import BaseModel, Field
from dotenv import load_dotenv
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side
)
from openpyxl.utils import get_column_letter

load_dotenv()


# ---------------------------------------------------------------------------
# Data model – what we extract from each PDF
# ---------------------------------------------------------------------------

class InsuranceProposal(BaseModel):
    company_name: str = Field(description="Insurance company name")
    policy_type: str = Field(description="Type of policy (e.g. Home & Contents, Building Only)")
    annual_premium: Optional[str] = Field(None, description="Annual premium amount (e.g. $1,200/year)")
    monthly_premium: Optional[str] = Field(None, description="Monthly premium amount if stated")
    sum_insured_building: Optional[str] = Field(None, description="Building / structure coverage amount")
    sum_insured_contents: Optional[str] = Field(None, description="Contents coverage amount")
    liability_coverage: Optional[str] = Field(None, description="Public / personal liability coverage amount")
    deductible_excess: Optional[str] = Field(None, description="Excess / deductible amount")
    fire_coverage: str = Field(description="Fire coverage: Yes / No / Partial")
    flood_coverage: str = Field(description="Flood coverage: Yes / No / Partial")
    storm_coverage: str = Field(description="Storm/wind/hail coverage: Yes / No / Partial")
    theft_coverage: str = Field(description="Theft/burglary coverage: Yes / No / Partial")
    earthquake_coverage: str = Field(description="Earthquake coverage: Yes / No / Partial")
    accidental_damage: str = Field(description="Accidental damage coverage: Yes / No / Partial")
    temporary_accommodation: Optional[str] = Field(None, description="Temporary accommodation benefit if stated")
    policy_term: Optional[str] = Field(None, description="Policy period / term (e.g. 12 months)")
    payment_options: Optional[str] = Field(None, description="Payment frequency options available")
    key_exclusions: Optional[str] = Field(None, description="Main exclusions, comma-separated, max 5")
    notable_benefits: Optional[str] = Field(None, description="Standout features or benefits, comma-separated, max 5")
    overall_summary: str = Field(description="2-3 sentence plain-language summary of this proposal")


# ---------------------------------------------------------------------------
# PDF text extraction
# ---------------------------------------------------------------------------

def extract_text_from_pdf(pdf_path: Path) -> str:
    """Extract all text from a PDF file using pdfplumber."""
    text_parts = []
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text_parts.append(page_text)
    return "\n\n".join(text_parts)


# ---------------------------------------------------------------------------
# Claude AI extraction
# ---------------------------------------------------------------------------

def make_strict_schema(schema: dict) -> dict:
    """Recursively add additionalProperties:false to every object in the schema."""
    schema = dict(schema)
    if schema.get("type") == "object":
        schema["additionalProperties"] = False
        if "properties" in schema:
            schema["properties"] = {
                k: make_strict_schema(v) for k, v in schema["properties"].items()
            }
    if "$defs" in schema:
        schema["$defs"] = {k: make_strict_schema(v) for k, v in schema["$defs"].items()}
    if "items" in schema:
        schema["items"] = make_strict_schema(schema["items"])
    if "anyOf" in schema:
        schema["anyOf"] = [make_strict_schema(s) for s in schema["anyOf"]]
    return schema


def extract_insurance_data(
    client: anthropic.Anthropic,
    pdf_text: str,
    filename: str,
) -> InsuranceProposal:
    """Use Claude to extract structured insurance data from PDF text."""

    system_prompt = """You are an expert insurance analyst.
Extract key information from the house insurance proposal text provided.
Be precise and factual — only use information present in the document.
For coverage fields, answer Yes, No, or Partial (if conditionally covered).
If a field is not mentioned in the document, use null."""

    user_prompt = f"""Here is the text from an insurance proposal PDF called "{filename}":

---
{pdf_text[:80000]}
---

Extract the insurance details as structured data."""

    print(f"  Analysing with Claude AI...")

    response = client.messages.create(
        model="claude-opus-4-6",
        max_tokens=4096,
        system=system_prompt,
        messages=[{"role": "user", "content": user_prompt}],
        output_config={
            "format": {
                "type": "json_schema",
                "schema": make_strict_schema(InsuranceProposal.model_json_schema()),
            }
        },
    )

    raw_json = response.content[0].text
    data = json.loads(raw_json)
    return InsuranceProposal(**data)


# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------

HEADER_FILL   = PatternFill("solid", fgColor="1F4E79")   # dark blue
ALT_ROW_FILL  = PatternFill("solid", fgColor="D6E4F0")   # light blue
WHITE_FILL    = PatternFill("solid", fgColor="FFFFFF")
BEST_FILL     = PatternFill("solid", fgColor="E2EFDA")   # light green highlight
HEADER_FONT   = Font(bold=True, color="FFFFFF", size=11)
LABEL_FONT    = Font(bold=True, size=10)
NORMAL_FONT   = Font(size=10)
CENTER        = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT          = Alignment(horizontal="left",   vertical="center", wrap_text=True)

THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)

# Row labels and the matching field on InsuranceProposal
ROWS = [
    ("Company",               "company_name"),
    ("Policy Type",           "policy_type"),
    ("Annual Premium",        "annual_premium"),
    ("Monthly Premium",       "monthly_premium"),
    ("Building Sum Insured",  "sum_insured_building"),
    ("Contents Sum Insured",  "sum_insured_contents"),
    ("Liability Coverage",    "liability_coverage"),
    ("Excess / Deductible",   "deductible_excess"),
    ("Fire",                  "fire_coverage"),
    ("Flood",                 "flood_coverage"),
    ("Storm / Hail",          "storm_coverage"),
    ("Theft / Burglary",      "theft_coverage"),
    ("Earthquake",            "earthquake_coverage"),
    ("Accidental Damage",     "accidental_damage"),
    ("Temp. Accommodation",   "temporary_accommodation"),
    ("Policy Term",           "policy_term"),
    ("Payment Options",       "payment_options"),
    ("Key Exclusions",        "key_exclusions"),
    ("Notable Benefits",      "notable_benefits"),
    ("Summary",               "overall_summary"),
]


def _apply_cell(ws, row, col, value, font=None, fill=None, alignment=None, border=None):
    cell = ws.cell(row=row, column=col, value=value or "—")
    if font:      cell.font      = font
    if fill:      cell.fill      = fill
    if alignment: cell.alignment = alignment
    if border:    cell.border    = border
    return cell


def export_to_excel(proposals: list[InsuranceProposal], filenames: list[str], output_path: Path):
    """Write a nicely formatted Excel comparison table."""

    # Build a flat DataFrame for the raw data sheet
    records = []
    for p, fn in zip(proposals, filenames):
        rec = p.model_dump()
        rec["source_file"] = fn
        records.append(rec)
    df = pd.DataFrame(records)

    # --- Write with pandas first (raw sheet), then style the comparison sheet ---
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Raw Data", index=False)

    wb = load_workbook(output_path)

    # ---- Comparison sheet ----
    ws = wb.create_sheet("Comparison", 0)   # insert as first sheet
    wb.active = ws

    n_companies = len(proposals)

    # Title row
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_companies + 1)
    title_cell = ws.cell(row=1, column=1, value="🏠  House Insurance Proposal Comparison")
    title_cell.font = Font(bold=True, size=14, color="1F4E79")
    title_cell.alignment = CENTER

    # Header row (row 2): blank label col + one col per company
    ws.cell(row=2, column=1, value="Feature").font      = HEADER_FONT
    ws.cell(row=2, column=1).fill                       = HEADER_FILL
    ws.cell(row=2, column=1).alignment                  = CENTER
    ws.cell(row=2, column=1).border                     = THIN_BORDER

    for col_idx, (proposal, fname) in enumerate(zip(proposals, filenames), start=2):
        label = proposal.company_name or Path(fname).stem
        cell = ws.cell(row=2, column=col_idx, value=label)
        cell.font      = HEADER_FONT
        cell.fill      = HEADER_FILL
        cell.alignment = CENTER
        cell.border    = THIN_BORDER

    # Data rows
    for row_offset, (label, field) in enumerate(ROWS):
        excel_row = row_offset + 3          # rows 3 onward
        fill = ALT_ROW_FILL if row_offset % 2 == 0 else WHITE_FILL

        # Label column
        _apply_cell(ws, excel_row, 1, label,
                    font=LABEL_FONT, fill=fill,
                    alignment=LEFT, border=THIN_BORDER)

        # Data columns
        for col_idx, proposal in enumerate(proposals, start=2):
            value = getattr(proposal, field, None)
            cell_fill = fill
            # Highlight green for cheaper premium or positive coverage
            if field in ("fire_coverage","flood_coverage","storm_coverage",
                         "theft_coverage","earthquake_coverage","accidental_damage"):
                if str(value).lower() == "yes":
                    cell_fill = BEST_FILL

            _apply_cell(ws, excel_row, col_idx, value,
                        font=NORMAL_FONT, fill=cell_fill,
                        alignment=LEFT, border=THIN_BORDER)

    # Column widths
    ws.column_dimensions["A"].width = 24
    for col_idx in range(2, n_companies + 2):
        ws.column_dimensions[get_column_letter(col_idx)].width = 32

    # Row heights
    ws.row_dimensions[1].height = 30
    ws.row_dimensions[2].height = 22
    for r in range(3, len(ROWS) + 3):
        ws.row_dimensions[r].height = 48   # tall rows for wrapped text

    # Freeze header rows
    ws.freeze_panes = "B3"

    # Style the Raw Data sheet headers
    ws_raw = wb["Raw Data"]
    for cell in ws_raw[1]:
        cell.font      = Font(bold=True, color="FFFFFF")
        cell.fill      = HEADER_FILL
        cell.alignment = CENTER
    for col in ws_raw.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        ws_raw.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 50)

    wb.save(output_path)
    print(f"\n✅  Excel file saved: {output_path}")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def collect_pdfs(args) -> list[Path]:
    """Gather the list of PDF paths from CLI arguments."""
    if args.files:
        paths = [Path(f) for f in args.files]
    else:
        folder = Path(args.folder)
        paths  = sorted(folder.glob("*.pdf"))

    if not paths:
        print(f"No PDF files found. Put your PDFs in '{args.folder}' or pass them as arguments.")
        sys.exit(1)
    return paths


def main():
    parser = argparse.ArgumentParser(description="Summarise insurance PDFs into an Excel comparison table.")
    parser.add_argument("files", nargs="*", help="PDF file paths (optional)")
    parser.add_argument("--folder", default="pdfs", help="Folder to scan for PDFs (default: ./pdfs)")
    parser.add_argument("--output", default="insurance_comparison.xlsx", help="Output Excel filename")
    args = parser.parse_args()

    api_key = os.getenv("ANTHROPIC_API_KEY")
    if not api_key:
        print("Error: ANTHROPIC_API_KEY not set. Create a .env file or set the environment variable.")
        sys.exit(1)

    client = anthropic.Anthropic(api_key=api_key)
    pdf_paths = collect_pdfs(args)

    print(f"\nFound {len(pdf_paths)} PDF(s) to process:\n")

    proposals: list[InsuranceProposal] = []
    filenames: list[str] = []

    for pdf_path in pdf_paths:
        print(f"📄 {pdf_path.name}")
        try:
            text = extract_text_from_pdf(pdf_path)
            if not text.strip():
                print(f"  ⚠️  Could not extract text (scanned/image PDF?). Skipping.")
                continue
            proposal = extract_insurance_data(client, text, pdf_path.name)
            proposals.append(proposal)
            filenames.append(pdf_path.name)
            print(f"  ✔  Extracted: {proposal.company_name}")
        except Exception as e:
            print(f"  ❌ Error processing {pdf_path.name}: {e}")

    if not proposals:
        print("\nNo proposals were successfully extracted.")
        sys.exit(1)

    output_path = Path(args.output)
    print(f"\nGenerating Excel comparison table...")
    export_to_excel(proposals, filenames, output_path)

    print("\n--- Summary ---")
    for p in proposals:
        print(f"  {p.company_name}: {p.annual_premium or p.monthly_premium or 'Premium not found'}")


if __name__ == "__main__":
    main()
