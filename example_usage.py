#!/usr/bin/env python3
"""
Example usage of the PDF table extraction script.
This demonstrates how to use the extract_tables_from_pdf function programmatically.
"""

from extract_tables_from_pdf import extract_tables_from_pdf
import os

def main():
    # Example usage - modify the pdf_path to point to your PDF file
    pdf_path = "A_AS_MODGRD.pdf"  # Replace with your PDF file path
    
    if not os.path.exists(pdf_path):
        print(f"PDF file not found: {pdf_path}")
        print("Please update the pdf_path variable to point to your PDF file.")
        return
    
    try:
        print(f"Extracting tables from: {pdf_path}")
        
        # Extract all tables from all pages
        csv_paths, xlsx_path = extract_tables_from_pdf(
            pdf_path=pdf_path,
            output_dir="output",
            pages="all",  # Extract from all pages
            flavour="lattice",  # Try 'stream' if 'lattice' doesn't work well
            csv_only=False  # Create both CSV and Excel files
        )
        
        print(f"\nSuccess! Extracted {len(csv_paths)} tables:")
        for i, csv_path in enumerate(csv_paths, 1):
            print(f"  Table {i}: {csv_path}")
        
        if xlsx_path:
            print(f"\nAll tables combined in Excel file: {xlsx_path}")
            print("Each table is in a separate sheet named 'Table_1', 'Table_2', etc.")
        
    except Exception as e:
        print(f"Error: {e}")
        print("\nTroubleshooting tips:")
        print("1. Try changing flavour from 'lattice' to 'stream'")
        print("2. Specify specific pages instead of 'all' (e.g., pages='1-3')")
        print("3. Check if the PDF contains actual tables (not just images)")

if __name__ == "__main__":
    main()
