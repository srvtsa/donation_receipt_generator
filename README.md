# Donation Receipt Generator

This Python script reads donation data from an Excel file and generates individual Word document receipts using a template.

## Prerequisites

- Python 3.6 or higher
- Required files:
  - `donations.xlsx`: Excel file with donation data (columns: Donor Name, Amount, Payment Mode, Donation Date, Pan No, Mobile)
  - `template.docx`: Word template file with placeholders like {{D_NO}}, {{AMT}}, etc.

## Setup

1. **Create a virtual environment** (recommended):
   ```bash
   python3 -m venv venv
   ```

2. **Activate the virtual environment**:
   - On macOS/Linux:
     ```bash
     source venv/bin/activate
     ```
   - On Windows:
     ```bash
     venv\Scripts\activate
     ```

3. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

1. Place your `donations.xlsx` and `template.docx` files in the same directory as the script.

2. Run the script:
   ```bash
   python donation_receipt_generator.py
   ```

3. Generated receipts will be saved in the `receipts/` directory.

## Configuration

You can modify the file paths in the script's main section:
- `EXCEL_FILE`: Path to your Excel file
- `TEMPLATE_FILE`: Path to your Word template
- `OUTPUT_DIR`: Directory for output receipts

## Template Placeholders

The template should include these placeholders:
- {{R_NO}}: Receipt number
- {{D_NO}}: Donor Name
- {{AMT}}: Amount
- {{PAY_M}}: Payment Mode
- {{D_D}}: Donation Date
- {{P_NO}}: Pan No
- {{PH_NO}}: Mobile