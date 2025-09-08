# PDF Table Extractor

This project extracts tables from PDF files and saves them as individual CSV files and a combined Excel workbook with separate sheets for each table.

## Setup

### 1. Virtual Environment (Already Created)
A virtual environment has been created and configured with Python 3.13.5.

### 2. Required Dependencies
The following packages are required and have been installed:
- pandas
- camelot-py[base]
- pdfplumber
- openpyxl
- tabula-py
- ghostscript
- opencv-python

## Usage

### Command Line Interface

#### Basic Usage
```bash
python extract_tables_from_pdf.py "your_pdf_file.pdf"
```

#### Advanced Options
```bash
python extract_tables_from_pdf.py "your_pdf_file.pdf" --outdir "output_folder" --pages "1-5" --flavour "stream"
```

#### Parameters:
- `pdf`: Path to the PDF file (required)
- `--outdir` or `-o`: Output directory (default: "output")
- `--pages` or `-p`: Pages to process (default: "all")
  - Examples: "all", "1", "1-3", "1,3,5"
- `--flavour` or `-f`: Camelot extraction method (default: "lattice")
  - "lattice": For tables with clear lines/borders
  - "stream": For tables aligned by whitespace
- `--csv-only`: Only create CSV files, skip Excel workbook

### Programmatic Usage

```python
from extract_tables_from_pdf import extract_tables_from_pdf

# Extract all tables from a PDF
csv_paths, xlsx_path = extract_tables_from_pdf(
    pdf_path="your_file.pdf",
    output_dir="output",
    pages="all",
    flavour="lattice",
    csv_only=False
)

print(f"Extracted {len(csv_paths)} tables")
print(f"Excel file created: {xlsx_path}")
```

## Output

The script creates:
1. **Individual CSV files**: One file per table (`filename_table_1.csv`, `filename_table_2.csv`, etc.)
2. **Combined Excel workbook**: One file with multiple sheets (`filename_tables.xlsx`)
   - Each table is in a separate sheet named "Table_1", "Table_2", etc.

## Example Results

For the file `A_AS_MODGRD.pdf`, the script now correctly identifies this as one continuous table and extracts:
- `A_AS_MODGRD_table_1.csv` - Single CSV file with all student records
- `A_AS_MODGRD_tables.xlsx` - Excel file with one sheet containing all data

The script automatically combines tables that span multiple pages, preventing unnecessary splitting.

## Troubleshooting

### No Tables Found
1. Try changing the flavour from "lattice" to "stream":
   ```bash
   python extract_tables_from_pdf.py "file.pdf" --flavour "stream"
   ```

2. Specify specific pages instead of "all":
   ```bash
   python extract_tables_from_pdf.py "file.pdf" --pages "1-3"
   ```

3. Check if the PDF contains actual table data (not just images of tables)

### Package Installation Issues
If you encounter import errors, reinstall the packages:
```bash
pip install -r requirements.txt
```

### Python Environment Issues
Make sure you're using the correct Python executable. The configured environment uses:
```
"C:/Users/peter_kenny/AppData/Local/Programs/Python/Python313/python.exe"
```

## Features

- **Multiple extraction methods**: Uses Camelot (primary) and pdfplumber (fallback)
- **Flexible page selection**: Extract from all pages or specify ranges
- **Clean output**: Removes empty rows and columns automatically
- **Excel integration**: Creates properly formatted Excel workbooks
- **Error handling**: Robust error handling with helpful messages
- **Programmatic API**: Can be used as a module in other Python scripts

## File Structure

```
ExtractTableFromPDF/
├── A_AS_MODGRD.pdf              # Sample PDF file
├── extract_tables_from_pdf.py   # Main extraction script
├── example_usage.py             # Example usage script
├── requirements.txt             # Python dependencies
├── README.md                    # This file
├── venv/                        # Virtual environment
└── output/                      # Output directory (created after running)
    ├── A_AS_MODGRD_tables.xlsx  # Combined Excel file
    └── A_AS_MODGRD_table_1.csv  # Single CSV file with all data
```
