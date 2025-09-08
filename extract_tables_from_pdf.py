import argparse
import os
import sys
from pathlib import Path

import pandas as pd

def extract_tables_from_pdf(pdf_path, output_dir="output", pages="all", flavour="lattice", csv_only=False):
    """
    Extract tables from a PDF file and save them to Excel sheets and/or CSV files.
    
    Args:
        pdf_path (str): Path to the PDF file
        output_dir (str): Directory to save the extracted tables
        pages (str): Pages to extract from ('all', '1', '1-3', '1,3,5')
        flavour (str): Camelot extraction flavour ('lattice' or 'stream')
        csv_only (bool): If True, only save CSV files (skip Excel)
    
    Returns:
        tuple: (csv_paths, xlsx_path) - paths to created files
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"PDF file not found: {pdf_path}")
    
    base_name = Path(pdf_path).stem
    
    # Try different extraction methods
    dfs = try_camelot(pdf_path, pages, flavour)
    if not dfs:
        dfs = try_camelot(pdf_path, pages, "stream")
    if not dfs:
        dfs = try_pdfplumber(pdf_path, pages)
    
    if not dfs:
        raise ValueError("No tables found in the PDF. Try a different page range or check the PDF quality.")
    
    print(f"[info] Initial tables found: {len(dfs)}")
    
    # Combine tables with similar headers (e.g., multi-page tables)
    dfs = combine_similar_tables(dfs)
    
    print(f"[info] Final tables after combining: {len(dfs)}")
    
    csv_paths, xlsx_path = save_outputs(dfs, output_dir, base_name, csv_only)
    
    return csv_paths, xlsx_path

def try_camelot(pdf_path, pages, flavour):
    try:
        import camelot
        print(f"[info] Camelot detected. Trying flavour='{flavour}' on pages '{pages}'...")
        tables = camelot.read_pdf(
            pdf_path,
            pages=pages,
            flavor=flavour,  # 'lattice' uses lines, 'stream' uses spacing
            strip_text="\n",
        )
        dfs = [t.df for t in tables]
        print(f"[info] Camelot found {len(dfs)} tables.")
        return dfs
    except Exception as e:
        print(f"[warn] Camelot attempt failed: {e}")
        return []

def try_pdfplumber(pdf_path, pages):
    """Extract tables using pdfplumber as a fallback method."""
    try:
        import pdfplumber
    except ImportError:
        print("[warn] pdfplumber not available. Install with: pip install pdfplumber")
        return []
    
    dfs = []
    print(f"[info] Trying pdfplumber on pages '{pages}'...")
    
    try:
        with pdfplumber.open(pdf_path) as pdf:
            page_indices = []
            if pages.strip().lower() == "all":
                page_indices = range(len(pdf.pages))
            else:
                # Parse simple ranges like "1", "1-3", "1,3,5"
                parts = [p.strip() for p in pages.split(",")]
                for part in parts:
                    if "-" in part:
                        a, b = part.split("-")
                        page_indices.extend(range(int(a)-1, int(b)))
                    else:
                        page_indices.append(int(part)-1)

            for i in page_indices:
                if i >= len(pdf.pages):
                    continue
                    
                page = pdf.pages[i]
                print(f"[info] Processing page {i+1}...")
                
                # Try multiple extraction strategies
                tables_found_on_page = []
                
                # Strategy 1: Using different table settings
                for method in ("lines", "edges"):
                    try:
                        table = page.extract_table(
                            {"vertical_strategy": method, "horizontal_strategy": method}
                        )
                        if table and len(table) > 1:  # Need at least header + 1 row
                            tables_found_on_page.append(table)
                    except Exception as e:
                        print(f"[debug] Method {method} failed: {e}")
                        continue

                # Strategy 2: Generic extractor
                try:
                    tables = page.extract_tables()
                    if tables:
                        for t in tables:
                            if t and len(t) > 1:  # Need at least header + 1 row
                                tables_found_on_page.append(t)
                except Exception as e:
                    print(f"[debug] Generic extraction failed: {e}")

                # Convert to DataFrames
                for table in tables_found_on_page:
                    try:
                        # Treat first row as header
                        header = table[0]
                        body = table[1:] if len(table) > 1 else []
                        
                        # Clean header - remove None values and convert to string
                        header = [str(h) if h is not None else f"Column_{j}" for j, h in enumerate(header)]
                        
                        # Create DataFrame
                        if body:
                            df = pd.DataFrame(body, columns=header)
                            # Remove completely empty rows and columns
                            df = df.dropna(how='all').dropna(axis=1, how='all')
                            if not df.empty and len(df.columns) > 0:
                                dfs.append(df)
                                print(f"[info] Found table with {len(df)} rows and {len(df.columns)} columns on page {i+1}")
                    except Exception as e:
                        print(f"[debug] Failed to create DataFrame: {e}")
                        continue

    except Exception as e:
        print(f"[warn] pdfplumber processing failed: {e}")
        return []

    print(f"[info] pdfplumber found {len(dfs)} tables.")
    return dfs

def combine_similar_tables(dfs):
    """
    Combine tables that have the same or similar headers into a single table.
    This handles cases where a single table spans multiple pages in a PDF.
    Removes duplicate headers and cleans up the data.
    """
    if not dfs or len(dfs) <= 1:
        return dfs
    
    combined_tables = []
    current_group = [dfs[0]]
    
    for i in range(1, len(dfs)):
        current_df = dfs[i]
        reference_df = current_group[0]
        
        # Check if tables have similar headers (accounting for variations)
        if are_headers_similar(reference_df.columns, current_df.columns):
            # Standardize column names to match the first table
            current_df.columns = reference_df.columns
            current_group.append(current_df)
        else:
            # Different table structure, combine current group and start new one
            if len(current_group) > 1:
                combined_df = combine_and_clean_tables(current_group)
                combined_tables.append(combined_df)
                print(f"[info] Combined {len(current_group)} similar tables into one table with {len(combined_df)} rows")
            else:
                combined_tables.append(current_group[0])
            current_group = [current_df]
    
    # Handle the last group
    if len(current_group) > 1:
        combined_df = combine_and_clean_tables(current_group)
        combined_tables.append(combined_df)
        print(f"[info] Combined {len(current_group)} similar tables into one table with {len(combined_df)} rows")
    else:
        combined_tables.append(current_group[0])
    
    return combined_tables

def combine_and_clean_tables(table_group):
    """
    Combine multiple tables and remove duplicate headers and junk rows.
    """
    if not table_group:
        return pd.DataFrame()
    
    reference_df = table_group[0]
    all_data = []
    
    # Add data from the first table
    all_data.append(reference_df)
    
    # Process remaining tables
    for df in table_group[1:]:
        # Remove rows that look like headers (contain column names)
        cleaned_df = remove_header_rows(df, reference_df.columns)
        if not cleaned_df.empty:
            all_data.append(cleaned_df)
    
    # Combine all cleaned data
    combined_df = pd.concat(all_data, ignore_index=True)
    
    # Final cleanup: remove any remaining duplicate headers or junk rows
    combined_df = final_cleanup(combined_df, reference_df.columns)
    
    return combined_df

def remove_header_rows(df, reference_columns):
    """
    Remove rows that contain header information or are duplicates of column names.
    """
    if df.empty:
        return df
    
    # Convert reference columns to strings for comparison
    ref_cols_str = [str(col).strip().lower() for col in reference_columns]
    
    # Create a mask to identify rows to keep
    rows_to_keep = []
    
    for idx, row in df.iterrows():
        # Convert row values to strings for comparison
        row_values = [str(val).strip().lower() if pd.notna(val) else '' for val in row]
        
        # Check if this row contains header-like content
        is_header_row = False
        
        # If many values in the row match column names, it's likely a header row
        matches = sum(1 for rv, rc in zip(row_values, ref_cols_str) if rv and rv == rc)
        if matches >= len(ref_cols_str) * 0.5:  # If 50% or more columns match
            is_header_row = True
        
        # Check for common header patterns
        if any(val in ['school/centre', 'programme', 'student id', 'student name', 'module code'] for val in row_values):
            is_header_row = True
        
        # Check for completely empty or mostly empty rows
        non_empty_values = [val for val in row_values if val and val.strip()]
        if len(non_empty_values) <= 1:  # Row with 1 or fewer meaningful values
            is_header_row = True
        
        rows_to_keep.append(not is_header_row)
    
    # Filter the dataframe
    cleaned_df = df[rows_to_keep].copy()
    
    return cleaned_df

def final_cleanup(df, reference_columns):
    """
    Final cleanup of the combined dataframe.
    """
    if df.empty:
        return df
    
    # Remove completely empty rows
    df = df.dropna(how='all')
    
    # Remove rows where key identifier columns are empty
    # Assuming columns 2 and 3 are Student ID and Student Name based on the CSV structure
    if len(df.columns) >= 4:
        # Remove rows where both Student ID and Student Name are empty/invalid
        mask = (
            (df.iloc[:, 2].notna()) & 
            (df.iloc[:, 2].astype(str).str.strip() != '') &
            (df.iloc[:, 3].notna()) & 
            (df.iloc[:, 3].astype(str).str.strip() != '') &
            (df.iloc[:, 3].astype(str).str.strip() != 'nan')
        )
        df = df[mask]
    
    # Reset index
    df = df.reset_index(drop=True)
    
    # Fix the first column to be sequential numbering (1, 2, 3, ...)
    # Skip the header row (first row after reset_index should remain empty or as-is)
    if len(df) > 1:  # If we have data rows beyond the header
        # The first row should be the header row, keep it as is
        # Start numbering from 1 for actual data rows
        for i in range(1, len(df)):
            df.iloc[i, 0] = i
    
    return df

def are_headers_similar(headers1, headers2, similarity_threshold=0.7):
    """
    Check if two sets of headers are similar enough to be considered the same table.
    """
    if len(headers1) != len(headers2):
        return False
    
    # Convert to strings and normalize
    h1 = [str(h).strip().lower() for h in headers1]
    h2 = [str(h).strip().lower() for h in headers2]
    
    # Check for exact matches or numeric column names (common in extracted tables)
    exact_matches = sum(1 for a, b in zip(h1, h2) if a == b)
    
    # If most columns match or if they're all numeric (indicating similar structure)
    if exact_matches / len(h1) >= similarity_threshold:
        return True
    
    # Check if both have similar patterns (e.g., all numeric column names)
    h1_numeric = all(h.isdigit() for h in h1)
    h2_numeric = all(h.isdigit() for h in h2)
    
    return h1_numeric and h2_numeric

def save_outputs(dfs, out_dir, base_name, csv_only=False):
    """Save extracted tables to CSV files and Excel workbook (unless csv_only is True)."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    # Clean up dataframes and remove empty ones
    cleaned_dfs = []
    for df in dfs:
        if df is not None and not df.empty:
            # Remove columns that are completely empty or contain only whitespace
            df_cleaned = df.loc[:, ~df.columns.astype(str).str.fullmatch(r"\s*")]
            # Remove rows that are completely empty
            df_cleaned = df_cleaned.dropna(how='all')
            if not df_cleaned.empty:
                cleaned_dfs.append(df_cleaned)
    
    if not cleaned_dfs:
        print("[warn] No valid tables found after cleaning.")
        return [], None

    csv_paths = []
    # Save individual CSV files
    for i, df in enumerate(cleaned_dfs, start=1):
        csv_path = out_dir / f"{base_name}_table_{i}.csv"
        df.to_csv(csv_path, index=False)
        csv_paths.append(csv_path)

    xlsx_path = None
    # Always create Excel file unless explicitly disabled
    if not csv_only and len(cleaned_dfs) > 0:
        xlsx_path = out_dir / f"{base_name}_tables.xlsx"
        try:
            with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
                for i, df in enumerate(cleaned_dfs, start=1):
                    # Excel sheet names have a 31 character limit
                    sheet_name = f"Table_{i}"
                    if len(sheet_name) > 31:
                        sheet_name = f"Table_{i}"[:31]
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
            print(f"[info] Created Excel file with {len(cleaned_dfs)} sheets.")
        except Exception as e:
            print(f"[warn] Failed to create Excel file: {e}")
            xlsx_path = None

    return csv_paths, xlsx_path

def main():
    parser = argparse.ArgumentParser(description="Extract tables from a PDF into Excel sheets (one sheet per table).")
    parser.add_argument("pdf", help="Path to the PDF file")
    parser.add_argument("-p", "--pages", default="all", help="Pages to extract, e.g. 'all', '1', '1-3', '1,3,5'")
    parser.add_argument("-f", "--flavour", default="lattice", choices=["lattice", "stream"],
                        help="Camelot flavour. 'lattice' for ruled tables, 'stream' for whitespace-aligned tables.")
    parser.add_argument("-o", "--outdir", default="output", help="Output directory")
    parser.add_argument("--csv-only", action="store_true", help="Only export to CSV files (skip Excel)")
    args = parser.parse_args()

    pdf_path = args.pdf
    if not os.path.isfile(pdf_path):
        print(f"[error] File not found: {pdf_path}")
        sys.exit(1)

    base_name = Path(pdf_path).stem
    print(f"[info] Processing PDF: {pdf_path}")
    print(f"[info] Output directory: {args.outdir}")
    print(f"[info] Pages to process: {args.pages}")
    
    try:
        csv_paths, xlsx_path = extract_tables_from_pdf(
            pdf_path, 
            args.outdir, 
            args.pages, 
            args.flavour, 
            args.csv_only
        )
        
        print("\n[ok] Exported:")
        for i, p in enumerate(csv_paths, 1):
            print(f"  - Table {i}: {p}")
        if xlsx_path:
            print(f"  - Combined Excel: {xlsx_path} (with {len(csv_paths)} sheets)")
        
        print(f"\n[summary] Successfully extracted {len(csv_paths)} tables from '{pdf_path}'")
        if xlsx_path:
            print(f"All tables saved in Excel workbook: {xlsx_path}")
        else:
            print("Tables saved as individual CSV files only.")
            
    except Exception as e:
        print(f"[error] {e}")
        sys.exit(1)

if __name__ == "__main__":
    main()
