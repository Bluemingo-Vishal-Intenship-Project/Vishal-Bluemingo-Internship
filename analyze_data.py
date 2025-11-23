"""Temporary script to analyze PDF files and Excel structure."""

import pdfplumber
import pandas as pd
import os

# Read Excel file
excel_path = r"E:\email system\Combined_Data.xlsx"
if os.path.exists(excel_path):
    df = pd.read_excel(excel_path)
    print("=" * 80)
    print("CURRENT EXCEL DATA:")
    print("=" * 80)
    print(df.to_string())
    print("\n")
    print("Columns with empty values:")
    for col in df.columns:
        empty_count = df[col].isna().sum() + (df[col] == "").sum()
        if empty_count > 0:
            print(f"  {col}: {empty_count} empty values")
    print("\n")

# Analyze PDF files
pdf_files = [
    "Monthly Economic report January 2025_0.pdf",
    "Monthly Economic Report-June 2025.pdf",
    "Monthly economic report March 25.pdf",
    "Monthly Economic Report April, 2025.pdf",
]

base_path = r"E:\email system"

for pdf_file in pdf_files:
    pdf_path = os.path.join(base_path, pdf_file)
    if not os.path.exists(pdf_path):
        continue
    
    print("=" * 80)
    print(f"ANALYZING: {pdf_file}")
    print("=" * 80)
    
    try:
        with pdfplumber.open(pdf_path) as pdf:
            full_text = ""
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    full_text += text + "\n"
            
            # Find Point 10
            text_lower = full_text.lower()
            idx = text_lower.find("10")
            if idx >= 0:
                # Extract a large chunk around Point 10
                start = max(0, idx - 500)
                end = min(len(full_text), idx + 8000)
                section = full_text[start:end]
                
                # Find where Point 10 ends (next numbered point or end)
                next_point = section.find("\n11", idx - start)
                if next_point > 0:
                    section = section[:next_point]
                
                try:
                    print(section.encode('utf-8', errors='replace').decode('utf-8'))
                except:
                    print(section)
                print("\n")
            else:
                print("Point 10 not found in this PDF")
                print("\n")
    except Exception as e:
        print(f"Error reading {pdf_file}: {e}")
        print("\n")

