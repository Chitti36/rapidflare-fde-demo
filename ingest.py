import argparse
import os
import re
from pathlib import Path
import pdfplumber
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def clean_text(text: str) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", " ", str(text)).strip()


def extract_header_info(page_text: str, filename: str) -> tuple[str, str]:
    """Extracts product name (line 1) and summary text before 'Specifications'."""
    lines = [line.strip() for line in page_text.splitlines() if line.strip()]
    product_name = lines[0] if lines else Path(filename).stem

    summary_lines = []
    for line in lines[1:]:
        if line.lower().startswith("specifications"):
            break
        summary_lines.append(line)

    summary = " ".join(summary_lines).strip()
    return product_name, summary


def parse_pdf(pdf_path: Path) -> tuple[dict, list[dict]]:
    """
    Deterministically extracts specs and page-level lineage from a datasheet PDF.
    No LLM calls used.
    """
    filename = pdf_path.name
    product_row = {"Source_PDF": filename}
    audit_rows = []

    with pdfplumber.open(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf.pages, start=1):
            raw_text = page.extract_text() or ""

            if page_idx == 1:
                product_name, summary = extract_header_info(raw_text, filename)
                product_row["Product_Name"] = product_name
                product_row["Summary"] = summary
                audit_rows.append({
                    "Product_Name": product_name,
                    "Spec_Type": "Overview",
                    "Attribute": "Summary",
                    "Value": summary,
                    "Source_PDF": filename,
                    "Page_Number": 1,
                })

            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    if not row or len(row) < 3:
                        continue

                    spec_type = clean_text(row[0])
                    attribute = clean_text(row[1])
                    value = clean_text(row[2])

                    # Skip repeated table headers on page 1 / page 2
                    if spec_type.lower() == "spec type" or attribute.lower() == "attribute":
                        continue
                    if not attribute or not value:
                        continue

                    # Normalize occasional OCR/PDF artifacts like "1/0" or "/O" -> "I/O"
                    if spec_type in {"1/0", "/O", "l/O"}:
                        spec_type = "I/O"

                    # Record in master row (keep first occurrence if duplicated)
                    if attribute not in product_row:
                        product_row[attribute] = value

                    # Record exact source lineage
                    audit_rows.append({
                        "Product_Name": product_row.get("Product_Name", filename),
                        "Spec_Type": spec_type,
                        "Attribute": attribute,
                        "Value": value,
                        "Source_PDF": filename,
                        "Page_Number": page_idx,
                    })

    return product_row, audit_rows


def style_worksheet(ws, freeze_cell="B2"):
    ws.freeze_panes = freeze_cell
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    for col in ws.columns:
        max_len = max((len(str(c.value or "")) for c in col), default=10)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = min(max(max_len + 3, 14), 45)


def build_catalog(input_dir: Path, output_path: Path):
    pdf_files = sorted(input_dir.glob("*.pdf"))
    if not pdf_files:
        raise FileNotFoundError(f"No PDF files found in {input_dir}")

    master_records = []
    all_audit_records = []

    for pdf_file in pdf_files:
        print(f"Processing: {pdf_file.name}")
        prod_row, audit_rows = parse_pdf(pdf_file)
        master_records.append(prod_row)
        all_audit_records.extend(audit_rows)

    df_master = pd.DataFrame(master_records)
    df_audit = pd.DataFrame(all_audit_records)

    # Order columns: core identity first, then alphabetical attributes
    priority_cols = [
        "Product_Name", "Manufacturer", "Device Type", "Product Line",
        "Lifecycle Status", "Compute Platforms", "Compute Module Families",
        "Compute Modules", "Max AI Performance (TOPS)", "Max FP4 AI Performance (TFLOPS)",
        "Memory", "Memory Type", "Power Envelope", "Power Input",
        "Cooling", "Min Operating Temp (device)", "Max Operating Temp (device)",
        "Summary", "Source_PDF"
    ]
    existing_priority = [c for c in priority_cols if c in df_master.columns]
    remaining_cols = sorted([c for c in df_master.columns if c not in existing_priority])
    df_master = df_master[existing_priority + remaining_cols].fillna("N/A")

    # Build Attribute Coverage summary sheet (great for QA & README self-review)
    coverage_rows = []
    total_products = len(df_master)
    for col in df_master.columns:
        if col in {"Product_Name", "Summary", "Source_PDF"}:
            continue
        non_na = (df_master[col] != "N/A").sum()
        coverage_rows.append({
            "Attribute": col,
            "Products_With_Value": int(non_na),
            "Coverage_Pct": round((non_na / total_products) * 100, 1),
        })
    df_coverage = pd.DataFrame(coverage_rows).sort_values(
        by="Products_With_Value", ascending=False
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df_master.to_excel(writer, sheet_name="Catalog_Master", index=False)
        df_audit.to_excel(writer, sheet_name="Sources_Audit", index=False)
        df_coverage.to_excel(writer, sheet_name="Attribute_Coverage", index=False)

        for sheet_name in writer.sheets:
            style_worksheet(writer.sheets[sheet_name])

    print(f"\nDone! Extracted {len(df_master)} products and {len(df_audit)} sourced values.")
    print(f"Saved Excel catalog to: {output_path}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Rapidflare FDE PDF-to-Excel Catalog Pipeline")
    parser.add_argument("--input", type=Path, default=Path("./datasheets"), help="Folder containing PDFs")
    parser.add_argument("--output", type=Path, default=Path("./output/nvidia_marketplace_catalog.xlsx"), help="Output Excel path")
    args = parser.parse_args()
    build_catalog(args.input, args.output)