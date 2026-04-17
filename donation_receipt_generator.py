#!/usr/bin/env python3
"""
Donation Receipt Generator
Reads Excel file and generates individual Word documents from a template.
"""

import openpyxl
from docx import Document
from pathlib import Path
import sys
import shutil
import subprocess
from num2words import num2words
from datetime import datetime


def is_row_empty(row_data):
    """Check if all cells in a row are empty"""
    return all(cell is None or str(cell).strip() == '' for cell in row_data)


def generate_receipts(excel_file, template_file, output_dir='receipts'):
    """
    Generate individual receipt documents from template.

    Args:
        excel_file: Path to Excel file with donation data
        template_file: Path to Word template file
        output_dir: Directory to save generated receipts
    """

    # Create output directory
    Path(output_dir).mkdir(exist_ok=True)

    # Load Excel file
    print(f"Loading Excel file: {excel_file}")
    wb = openpyxl.load_workbook(excel_file)
    ws = wb.active

    # Load template
    print(f"Loading template: {template_file}")
    template_doc = Document(template_file)

    # Define placeholder mapping
    placeholders = {
        'D_NO': 'Donor Name:',      # Column A
        'AMT': 'Amount:',            # Column B
        'PAY_M': 'Payment Mode:',    # Column C
        'D_D': 'Donation Date:',     # Column D
        'P_NO': 'Pan No:',           # Column E
        'PH_NO': 'Mobile'           # Column F
    }

    # Get header row (assuming row 1 is headers)
    headers = [cell.value for cell in ws[1]]
    print(f"Headers found: {headers}")

    # Find column indices
    col_indices = {}
    for placeholder, header_name in placeholders.items():
        try:
            col_indices[placeholder] = headers.index(header_name)
        except ValueError:
            print(f"Warning: Column '{header_name}' not found in Excel")
            col_indices[placeholder] = None

    # Track row number for output (skips empty rows)
    receipt_number = 741
    last_donation_date = None
    last_payment_mode = None

    # Process each row (skip header)
    for row_idx in range(2, ws.max_row + 1):
        row_data = [ws.cell(row_idx, col).value for col in range(1, len(headers) + 1)]

        # Skip fully empty rows
        if is_row_empty(row_data):
            print(f"Row {row_idx}: Empty, skipping...")
            continue

        receipt_number += 1
        print(f"Processing row {row_idx} -> Receipt #{receipt_number}")

        # Extract data from row
        replacements = {'R_NO': str(receipt_number)}

        for placeholder, col_idx in col_indices.items():
            if col_idx is None:
                replacements[placeholder] = ''
                continue

            value = row_data[col_idx]

            # Handle Donation Date specially
            if placeholder == 'D_D':
                if value is None or str(value).strip() == '':
                    # Use previous donation date
                    replacements[placeholder] = last_donation_date if last_donation_date else ''
                else:
                    # Format date if it's a datetime object
                    if isinstance(value, datetime):
                        formatted_date = value.strftime('%d/%m/%Y')
                    else:
                        formatted_date = str(value).strip()
                    # Update last_donation_date
                    last_donation_date = formatted_date
                    replacements[placeholder] = formatted_date
            else:
                if placeholder == 'AMT':
                    if value:
                        try:
                            num = float(value)
                            words = num2words(num, lang='en').title()
                            replacements[placeholder] = f"{words} Rupees only"
                        except (ValueError, TypeError):
                            text = str(value).strip()
                            replacements[placeholder] = f"{text} Rupees only" if text else ''
                    else:
                        replacements[placeholder] = ''
                else:
                    if placeholder == 'PAY_M':
                        if value is None or str(value).strip() == '':
                            replacements[placeholder] = last_payment_mode if last_payment_mode else ''
                        else:
                            last_payment_mode = str(value).strip()
                            replacements[placeholder] = last_payment_mode
                    elif placeholder == 'PH_NO':
                        if value is None or str(value).strip() == '':
                            replacements[placeholder] = ''
                        elif isinstance(value, float) and value.is_integer():
                            replacements[placeholder] = str(int(value))
                        else:
                            replacements[placeholder] = str(value).strip()
                    else:
                        replacements[placeholder] = str(value).strip() if value else ''

        # Create a new document from template
        doc = Document(template_file)

        # Replace placeholders in paragraphs
        for paragraph in doc.paragraphs:
            for run in paragraph.runs:
                for placeholder, value in replacements.items():
                    placeholder_str = f"{{{{{placeholder}}}}}"
                    if placeholder_str in run.text:
                        run.text = run.text.replace(placeholder_str, value)

        # Replace placeholders in tables
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            for placeholder, value in replacements.items():
                                placeholder_str = f"{{{{{placeholder}}}}}"
                                if placeholder_str in run.text:
                                    run.text = run.text.replace(placeholder_str, value)

        # Save document
        output_file = Path(output_dir) / f"{receipt_number}.docx"
        doc.save(output_file)
        print(f"  Saved: {output_file}")

    print(f"\nGeneration complete! {receipt_number} receipts created in '{output_dir}/'")


def convert_docs_to_pdf(output_dir):
    """Convert all .docx files in `output_dir` to PDF using LibreOffice (`soffice`).

    This preserves layout, styling, and images much more faithfully than a
    text-based conversion. Requires LibreOffice installed and `soffice` on PATH.
    """
    out_path = Path(output_dir)
    docx_files = list(out_path.glob('*.docx'))
    if not docx_files:
        print('No .docx files found to convert.')
        return

    soffice = shutil.which('soffice') or shutil.which('libreoffice')
    if not soffice:
        print('LibreOffice `soffice` not found on PATH. Install LibreOffice to enable high-fidelity conversion.')
        return

    any_failed = False
    for f in docx_files:
        try:
            res = subprocess.run([soffice, '--headless', '--convert-to', 'pdf', '--outdir', str(out_path), str(f)], capture_output=True)
            if res.returncode != 0:
                stderr = res.stderr.decode().strip()
                print(f'LibreOffice failed for {f}: {stderr}')
                any_failed = True
            else:
                out_pdf = out_path / f.with_suffix('.pdf').name
                if out_pdf.exists():
                    print(f'Created: {out_pdf}')
                else:
                    print(f'LibreOffice reported success but {out_pdf} not found')
                    any_failed = True
        except Exception as e:
            print(f'LibreOffice conversion failed for {f}: {e}')
            any_failed = True

    if any_failed:
        print('Some files failed to convert.')
    else:
        print('Converted .docx to PDF using LibreOffice.')


if __name__ == "__main__":
    # Configuration
    EXCEL_FILE = "donations.xlsx"  # Change this to your Excel file name
    TEMPLATE_FILE = "template.docx"  # Change this to your template file name
    OUTPUT_DIR = "receipts"  # Output directory

    # Check if files exist
    if not Path(EXCEL_FILE).exists():
        print(f"Error: Excel file '{EXCEL_FILE}' not found")
        sys.exit(1)

    if not Path(TEMPLATE_FILE).exists():
        print(f"Error: Template file '{TEMPLATE_FILE}' not found")
        sys.exit(1)

    # Generate receipts
    generate_receipts(EXCEL_FILE, TEMPLATE_FILE, OUTPUT_DIR)

    # Ask whether to convert generated .docx files to PDF
    while True:
        resp = input('Convert all outputted .docx to PDF? (y/n): ').strip().lower()
        if resp in ('y', 'n'):
            break
        print("Please enter 'y' or 'n'.")

    if resp == 'y':
        convert_docs_to_pdf(OUTPUT_DIR)
    else:
        print('Skipping PDF conversion.')

    # Ask whether to delete the generated .docx files
    while True:
        resp_del = input('Delete all generated .docx files in "' + OUTPUT_DIR + '"? (y/n): ').strip().lower()
        if resp_del in ('y', 'n'):
            break
        print("Please enter 'y' or 'n'.")

    if resp_del == 'y':
        deleted_any = False
        for docx_file in Path(OUTPUT_DIR).glob('*.docx'):
            try:
                docx_file.unlink()
                print(f'Deleted: {docx_file}')
                deleted_any = True
            except Exception as e:
                print(f'Failed to delete {docx_file}: {e}')
        if not deleted_any:
            print('No .docx files found to delete.')
    else:
        print('Keeping .docx files.')
