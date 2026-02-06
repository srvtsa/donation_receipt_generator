# Donation Receipt Generator

This Python script reads donation data from an Excel file and generates individual Word document receipts using a template.

## Prerequisites

- Python 3.6 or higher
- Required files:
  - `donations.xlsx`: Excel file with donation data (columns: Donor Name, Amount, Payment Mode, Donation Date, Pan No, Mobile)
  - `template.docx`: Word template file with placeholders like {{D_NO}}, {{AMT}}, etc.

## Quick Start (Recommended)

On macOS, use the automated setup script:

```bash
chmod +x setup_and_run.sh
./setup_and_run.sh
```

This script will automatically:
1. Check and install Python 3 (if needed)
2. Create a virtual environment and install dependencies
3. Check and install LibreOffice (if needed for PDF conversion)
4. Configure `soffice` to be available on PATH
5. Run the donation receipt generator

The script will guide you through each step and handle all dependencies.

## Manual Setup (Alternative)

If you prefer to set up manually or are not on macOS:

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

4. **PDF Conversion (Optional)** - For high-fidelity PDF conversion:
   - Install LibreOffice: https://www.libreoffice.org/download/
   - On macOS, make `soffice` available on PATH:
     ```bash
     echo 'export PATH="/Applications/LibreOffice.app/Contents/MacOS:$PATH"' >> ~/.zshrc
     source ~/.zshrc
     ```

## Usage

1. Place your `donations.xlsx` and `template.docx` files in the same directory as the script.

2. **Activate the virtual environment** (if using manual setup):
   ```bash
   source venv/bin/activate
   ```

3. Run the script:
   ```bash
   python donation_receipt_generator.py
   ```

4. Follow the prompts:
   - Enter 'y' or 'n' to convert generated .docx files to PDF
   - Enter 'y' or 'n' to delete the generated .docx files after conversion

5. Generated receipts will be saved in the `receipts/` directory (as .docx and optionally as .pdf).

## Configuration

You can modify the file paths in the script's main section:
- `EXCEL_FILE`: Path to your Excel file
- `TEMPLATE_FILE`: Path to your Word template
- `OUTPUT_DIR`: Directory for output receipts

## Template Placeholders

The template should include these placeholders:
- {{R_NO}}: Receipt number
- {{D_NO}}: Donor Name
- {{AMT}}: Amount (converted to words + "Rupees only")
- {{PAY_M}}: Payment Mode
- {{D_D}}: Donation Date
- {{P_NO}}: Pan No
- {{PH_NO}}: Mobile