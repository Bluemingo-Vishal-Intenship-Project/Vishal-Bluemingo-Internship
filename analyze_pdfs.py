"""Script to analyze PDF files and understand Point 10. Price structure."""

import pdfplumber
import pandas as pd
import re
import os

pdf_files = [
    "Monthly Economic report January 2025_0.pdf",
    "Monthly Economic report-February 2025_0.pdf",
    "Monthly economic report March 25.pdf",
    "Monthly Economic Report April, 2025.pdf",
    "Monthly Economic Report May 2025.pdf",
    "Monthly Economic Report-June 2025.pdf",
    "Monthly Economic Report-July 2025.pdf",
    "Updated Monthly Economic Report-August 25.pdf",
    "Monthly Economic Report-September 2025.pdf",
]

base_dir = r"E:\email system"

print("=" * 80)
print("ANALYZING PDF FILES - Point 10. Price Section")
print("=" * 80)

for pdf_file in pdf_files:
    pdf_path = os.path.join(base_dir, pdf_file)
    if not os.path.exists(pdf_path):
        print(f"\nWARNING: File not found: {pdf_file}")
        continue
    
    print(f"\n{'='*80}")
    print(f"FILE: {pdf_file}")
    print(f"{'='*80}")
    
    try:
        with pdfplumber.open(pdf_path) as pdf:
            full_text = ""
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    full_text += text + "\n"
            
            # Find Point 10. Price section
            sec10_match = re.search(
                r"10[\.\)]?\s*Price(.*?)(?=(?:\n|\r)\s*\d+[\.\)]|$)", 
                full_text, 
                re.DOTALL | re.IGNORECASE
            )
            
            if sec10_match:
                section = sec10_match.group(1)
                print("\nPoint 10. Price Section Found:")
                print("-" * 80)
                
                # Extract subsections
                subsections = {
                    "i": re.search(r"(?i)(?:\(\s*i\s*\)|\bi[\.\)])(.*?)(?=(?:\(ii\)|\(iii\)|$))", section, re.DOTALL),
                    "ii": re.search(r"(?i)(?:\(\s*ii\s*\)|\bii[\.\)])(.*?)(?=(?:\(iii\)|$))", section, re.DOTALL),
                    "iii": re.search(r"(?i)(?:\(\s*iii\s*\)|\biii[\.\)])(.*)", section, re.DOTALL),
                }
                
                for key, match in subsections.items():
                    if match:
                        text = match.group(1).strip()
                        print(f"\nSubsection ({key}):")
                        print(text[:500] + "..." if len(text) > 500 else text)
                        print("-" * 80)
            else:
                print("Point 10. Price section NOT FOUND")
                
    except Exception as e:
        print(f"ERROR reading {pdf_file}: {e}")

print("\n" + "=" * 80)
print("ANALYZING EXCEL FILE")
print("=" * 80)

excel_path = os.path.join(base_dir, "Combined_Data.xlsx")
if os.path.exists(excel_path):
    try:
        df = pd.read_excel(excel_path)
        print(f"\nExcel File Structure:")
        print(f"Total Rows: {len(df)}")
        print(f"Columns: {list(df.columns)}")
        
        print("\nSample Data (first 5 rows):")
        print(df.head().to_string())
        
        print("\nChecking for Empty Cells:")
        for col in df.columns:
            empty_count = df[col].isna().sum() + (df[col] == "").sum()
            if empty_count > 0:
                print(f"  {col}: {empty_count} empty cells")
        
        print("\nRows with Missing TMT/HRC Prices:")
        missing_price_rows = df[
            (df["TMT Price (Rs/tonne)"].isna() | (df["TMT Price (Rs/tonne)"] == "")) |
            (df["HRC Price (Rs/tonne)"].isna() | (df["HRC Price (Rs/tonne)"] == ""))
        ]
        if len(missing_price_rows) > 0:
            print(missing_price_rows[["Month", "TMT Price (Rs/tonne)", "HRC Price (Rs/tonne)", "CRC Price (Rs/tonne)"]].to_string())
        else:
            print("  No rows with missing TMT/HRC prices found")
            
    except Exception as e:
        print(f"ERROR reading Excel: {e}")
else:
    print(f"ERROR: Excel file not found: {excel_path}")

