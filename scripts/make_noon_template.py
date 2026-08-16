# -*- coding: utf-8 -*-
"""Generate a sanitized noon product preparation workbook."""

import argparse
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


ROOT = Path(__file__).resolve().parents[1]
DEFAULT_OUT = ROOT / "data" / "output" / "noon_product_upload_template.xlsx"

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
ALT_FILL = PatternFill("solid", fgColor="F2F6FB")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="B0B0B0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


COLUMNS = [
    ("#", "Internal", False, "Row number", "1"),
    ("English Title", "Product Identity", True, "Concise English title", "White Ceramic Coffee Mug 350ml"),
    ("Arabic Title", "Product Identity", False, "Arabic title for review", ""),
    ("Partner SKU", "Product Identity", True, "Unique seller SKU", "SAMPLE-MUG-350-WHITE"),
    ("Brand", "Product Identity", True, "Authorized brand or Generic", "Generic"),
    ("Category", "Product Identity", True, "Final category selected in Seller Lab", "Kitchen & Dining > Coffee & Tea > Cup & Saucer"),
    ("Main Image", "Product Identity", True, "Primary product image path", "assets/images/sample/main_1.jpg"),
    ("Additional Images", "Product Identity", False, "Comma-separated image paths", ""),
    ("Feature Bullet 1", "Product Content", False, "Short product benefit", "Premium ceramic material"),
    ("Feature Bullet 2", "Product Content", False, "Short product benefit", "Microwave and dishwasher safe"),
    ("Feature Bullet 3", "Product Content", False, "Short product benefit", "Simple design for home or office"),
    ("Long Description", "Product Content", False, "Plain product description", "A simple ceramic mug for everyday coffee and tea."),
    ("Number of Pieces", "Product Content", False, "Quantity in package", "1"),
    ("Capacity", "Product Content", False, "Numeric capacity", "350"),
    ("Capacity Unit", "Product Content", False, "Capacity unit", "ml"),
    ("Color", "Product Content", False, "Main product color", "White"),
    ("Country of Origin", "Product Content", False, "Real country of origin", "China"),
    ("Material", "Product Content", False, "Real material", "Ceramic"),
    ("Model Name", "Product Content", False, "Model name if available", "Mug 350"),
    ("Model Number", "Product Content", False, "Model number if available", ""),
    ("HS Code", "Product Content", False, "Customs code if known", ""),
    ("Item Condition", "Product Content", False, "Condition", "New"),
    ("Pack Quantity", "Product Content", False, "Pack quantity", "1"),
    ("MSRP", "Product Content", False, "Suggested retail price", ""),
    ("Size", "Product Content", False, "Product size", "9.5 x 9.5 x 11"),
    ("Size Unit", "Product Content", False, "Size unit", "cm"),
    ("Height", "Product Content", False, "Product height", "11"),
    ("Length", "Product Content", False, "Product length", "9.5"),
    ("Width", "Product Content", False, "Product width", "9.5"),
    ("Weight", "Product Content", False, "Product weight", "0.35"),
    ("Weight Unit", "Product Content", False, "Weight unit", "kg"),
    ("What's In The Box", "Product Content", False, "Package contents", "1 x Ceramic Mug"),
    ("Price", "Offer Details", True, "Final reviewed price", "29"),
    ("Sale Price", "Offer Details", False, "Optional promotion price", ""),
    ("Barcode", "Offer Details", False, "Real verified barcode only", ""),
    ("Stock", "Offer Details", False, "Inventory if applicable", ""),
    ("Warehouse", "Offer Details", False, "Local warehouse identifier; do not commit real IDs", ""),
    ("Fulfillment", "Offer Details", True, "FBN, FBP, or manual-review", "manual-review"),
    ("Offer Note", "Offer Details", False, "Buyer-safe note", ""),
    ("Source URL", "Internal", False, "Local tracking only; do not commit real supplier URLs", "https://example.com/product/placeholder"),
    ("Cost", "Internal", False, "Internal cost estimate", ""),
    ("Compliance Status", "Internal", True, "pending/pass/escalate/reject", "pending"),
]


CHECKS = [
    ("Title", "English title is readable and within marketplace limits."),
    ("Images", "1-9 compliant product images are available."),
    ("Image compliance", "No watermarks, QR codes, contact information, or misleading text."),
    ("Brand", "Brand is authorized or correctly marked generic/unbranded."),
    ("Barcode", "Barcode is verified or left blank where allowed."),
    ("Category", "Category matches the actual product."),
    ("Restricted goods", "Product is not restricted, or documents are ready."),
    ("Price", "Price covers cost, fees, tax impact, freight, and margin."),
    ("Dimensions", "Weight and dimensions are realistic."),
    ("Arabic copy", "Arabic copy has been reviewed where needed."),
    ("Final action", "Submit or publish has explicit human approval."),
]


def style_header(cell):
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = HEADER_FILL
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = BORDER


def write_product_sheet(workbook):
    ws = workbook.active
    ws.title = "Product Data"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(COLUMNS))
    title = ws.cell(1, 1, "Noon Product Upload Preparation Template")
    title.font = Font(size=14, bold=True, color="FFFFFF")
    title.fill = HEADER_FILL
    title.alignment = Alignment(horizontal="center", vertical="center")

    for col_idx, (name, section, required, description, example) in enumerate(COLUMNS, 1):
        cell = ws.cell(2, col_idx, ("* " if required else "") + name)
        style_header(cell)
        ws.cell(3, col_idx, example)
        ws.cell(3, col_idx).font = Font(color="7F7F7F", italic=True)
        ws.cell(3, col_idx).alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(3, col_idx).border = BORDER
        ws.cell(4, col_idx, f"{section}: {description}")
        ws.cell(4, col_idx).alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(4, col_idx).border = BORDER
        ws.cell(4, col_idx).fill = ALT_FILL

    for row in range(5, 25):
        for col in range(1, len(COLUMNS) + 1):
            ws.cell(row, col).border = BORDER
            ws.cell(row, col).alignment = Alignment(vertical="top", wrap_text=True)

    widths = [5, 28, 22, 24, 16, 34, 24, 28, 24, 24, 24, 36, 14, 12, 14, 12, 18, 16, 18, 18, 12, 16, 14, 12, 18, 12, 10, 10, 10, 10, 12, 24, 12, 12, 16, 10, 18, 16, 24, 34, 12, 18]
    for col_idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.freeze_panes = "C5"


def write_checklist_sheet(workbook):
    ws = workbook.create_sheet("Checklist")
    ws.append(["#", "Check", "Pass Criteria", "Result"])
    for cell in ws[1]:
        style_header(cell)

    for row_idx, (name, criteria) in enumerate(CHECKS, 2):
        values = [row_idx - 1, name, criteria, "pending"]
        for col_idx, value in enumerate(values, 1):
            cell = ws.cell(row_idx, col_idx, value)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        ws.cell(row_idx, 4).fill = WARN_FILL

    for col_idx, width in enumerate([6, 22, 70, 14], 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.freeze_panes = "A2"


def write_field_notes_sheet(workbook):
    ws = workbook.create_sheet("Field Notes")
    ws.append(["Section", "Field", "Required", "Note"])
    for cell in ws[1]:
        style_header(cell)

    for row_idx, (name, section, required, description, _example) in enumerate(COLUMNS, 2):
        values = [section, name, "yes" if required else "no", description]
        for col_idx, value in enumerate(values, 1):
            cell = ws.cell(row_idx, col_idx, value)
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        if row_idx % 2 == 0:
            for col_idx in range(1, 5):
                ws.cell(row_idx, col_idx).fill = ALT_FILL

    for col_idx, width in enumerate([22, 28, 10, 64], 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.freeze_panes = "A2"


def parse_args():
    parser = argparse.ArgumentParser(
        description="Generate a sanitized noon product preparation workbook."
    )
    parser.add_argument(
        "--output",
        default=str(DEFAULT_OUT),
        help="Output .xlsx path. Defaults to data/output/noon_product_upload_template.xlsx.",
    )
    return parser.parse_args()


def main():
    args = parse_args()
    out = Path(args.output).expanduser()
    if out.suffix.lower() != ".xlsx":
        print("error: --output must point to an .xlsx file", file=sys.stderr)
        return 2

    out.parent.mkdir(parents=True, exist_ok=True)
    workbook = openpyxl.Workbook()
    write_product_sheet(workbook)
    write_checklist_sheet(workbook)
    write_field_notes_sheet(workbook)
    try:
        workbook.save(out)
    except OSError as exc:
        print(f"error: could not save workbook to {out}: {exc}", file=sys.stderr)
        return 1

    print(f"saved: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
