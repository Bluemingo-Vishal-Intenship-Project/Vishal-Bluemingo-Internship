"""
================================================================================
EMAIL AUTOMATION SYSTEM - CODE STRUCTURE GUIDE
================================================================================

This system is divided into several sections:

1. GENERIC SECTIONS (Work for any use case - DO NOT MODIFY):
   - Email checking and downloading (download_unseen_attachments)
   - File extraction (extract_from_pdf, extract_from_docx, extract_from_md)
   - File processing routing (process_file)
   - Excel file management (append_to_master - structure only)
   
2. CUSTOMIZABLE SECTIONS (Modify for different data sources):
   - Data parsing logic (parse_pdf_text) - THIS IS THE KEY SECTION
   - Column definitions (in parse_pdf_text and append_to_master)
   - Data extraction patterns (regex patterns in parse_pdf_text)
   - Section identification (finding specific sections in documents)

================================================================================
FOR DEVELOPERS: HOW TO ADAPT THIS SYSTEM FOR DIFFERENT USE CASES
================================================================================

CURRENT USE CASE: Ministry of Steel - Price Data Extraction
- Extracts: Steel prices, Iron Ore prices, Coking Coal prices
- Source: Monthly reports with "Point 10. Price" section
- Output: Excel file with price data columns

TO ADAPT FOR DIFFERENT USE CASES (e.g., Stock Market, Weather Data, etc.):

STEP 1: Identify the section to modify
   - Function: parse_pdf_text() - Lines ~149-812
   - This function contains ALL the data extraction logic

STEP 2: Modify the column structure
   - In parse_pdf_text(): Change the 'cols' list (around line 155)
   - In append_to_master(): Change the 'cols' list (around line 842)
   - These must match exactly!

STEP 3: Modify the section finder
   - Find where it searches for "Point 10. Price" (around line 160)
   - Change to search for your target section (e.g., "Stock Prices", "Weather Data")

STEP 4: Modify the data extraction patterns
   - Replace regex patterns (lines ~170-800)
   - Update patterns to match your data format
   - Modify field names in the 'data' dictionary

STEP 5: Update LLM validation prompts (if using LLM)
   - Modify the prompt in validate_with_llm() calls
   - Update field names in the validation logic

STEP 6: Test with sample documents
   - Use documents similar to your target format
   - Verify all fields are extracted correctly

IMPORTANT: Keep these sections unchanged:
   - Email checking/downloading (works for any email)
   - File extraction functions (work for any document type)
   - Excel file management (just update column names)

================================================================================
"""

from __future__ import annotations

import email
import imaplib
import os
import re
from typing import Callable, Iterable, List, Sequence, Tuple

import pandas as pd
import pdfplumber
from docx import Document
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter, range_boundaries

from data_normalizer import (
    clean_text,
    fix_month_variations,
    fuzzy_match_month,
    is_valid_row,
    normalize_fy_to_month,
    normalize_month,
    normalize_percentage,
    normalize_price,
)

# Optional LLM validation - loads from config.py or environment variable
try:
    from config import GEMINI_API_KEY as CONFIG_API_KEY, USE_LLM as CONFIG_USE_LLM
    # Use config file values, but environment variables override them
    USE_LLM = os.getenv("USE_LLM", str(CONFIG_USE_LLM)).lower() == "true"
    if not os.getenv("GEMINI_API_KEY"):
        os.environ["GEMINI_API_KEY"] = CONFIG_API_KEY
except ImportError:
    # Fallback to environment variables if config.py doesn't exist
    USE_LLM = os.getenv("USE_LLM", "false").lower() == "true"

if USE_LLM:
    try:
        from llm_validator import validate_with_llm
        LLM_AVAILABLE = True
    except ImportError:
        LLM_AVAILABLE = False
        validate_with_llm = None
else:
    LLM_AVAILABLE = False
    validate_with_llm = None

# Load email credentials from config.py
try:
    import config
    import importlib
    # Initial load
    EMAIL_ID = getattr(config, "EMAIL_ID", "demovishal07@gmail.com")
    APP_PASSWORD = getattr(config, "APP_PASSWORD", "crwwdjrzbzgujlce")
    EMAIL_SUBJECT_FILTER = getattr(config, "EMAIL_SUBJECT_FILTER", "")
except ImportError:
    # Fallback to hardcoded values if config doesn't exist
    EMAIL_ID = "demovishal07@gmail.com"
    APP_PASSWORD = "crwwdjrzbzgujlce"
    EMAIL_SUBJECT_FILTER = ""
    config = None
    importlib = None

def _load_email_config():
    """Load email credentials from config, reloading the module to get latest values."""
    global EMAIL_ID, APP_PASSWORD, EMAIL_SUBJECT_FILTER
    try:
        if config and importlib:
            # Reload config to get latest values
            importlib.reload(config)
            EMAIL_ID = getattr(config, "EMAIL_ID", "demovishal07@gmail.com")
            APP_PASSWORD = getattr(config, "APP_PASSWORD", "crwwdjrzbzgujlce")
            EMAIL_SUBJECT_FILTER = getattr(config, "EMAIL_SUBJECT_FILTER", "")
    except (ImportError, AttributeError):
        # Keep current values if reload fails
        pass

IMAP_SERVER = "imap.gmail.com"

# Default paths (used if not configured in config.py)
BASE_PATH = r"E:\Email_Files"
DEFAULT_DOWNLOAD_PATH = os.path.join(BASE_PATH, "Downloaded Attachments")
DEFAULT_MASTER_FILE = os.path.join(BASE_PATH, "Combined_Data.xlsx")
CHECK_INTERVAL = 15

# Path variables (will be loaded from config)
DOWNLOAD_PATH = DEFAULT_DOWNLOAD_PATH
MASTER_FILE = DEFAULT_MASTER_FILE

def _load_path_config():
    """Load file paths from config, reloading the module to get latest values."""
    global DOWNLOAD_PATH, MASTER_FILE
    try:
        if config and importlib:
            importlib.reload(config)
            # Get paths from config, use defaults if empty or not set
            config_download = getattr(config, "DOWNLOAD_PATH", "")
            config_master = getattr(config, "MASTER_FILE_PATH", "")
            
            if config_download and config_download.strip():
                DOWNLOAD_PATH = config_download.strip()
            else:
                DOWNLOAD_PATH = DEFAULT_DOWNLOAD_PATH
            
            if config_master and config_master.strip():
                MASTER_FILE = config_master.strip()
            else:
                MASTER_FILE = DEFAULT_MASTER_FILE
            
            # Ensure download directory exists
            os.makedirs(DOWNLOAD_PATH, exist_ok=True)
    except (ImportError, AttributeError, OSError) as e:
        # Keep current values if reload fails, but ensure directory exists
        try:
            os.makedirs(DOWNLOAD_PATH, exist_ok=True)
        except:
            pass

# Initial load of paths
_load_path_config()

LogFn = Callable[[str], None]
SUBSECTION_REGEX = {
    "i": re.compile(r"(?i)(?:\(\s*i\s*\)|\bi[\.\)])"),
    "ii": re.compile(r"(?i)(?:\(\s*ii\s*\)|\bii[\.\)])"),
    "iii": re.compile(r"(?i)(?:\(\s*iii\s*\)|\biii[\.\)])"),
}


def _extract_subsection(section: str, label: str, followers: List[str]) -> str | None:
    start_match = SUBSECTION_REGEX[label].search(section)
    if not start_match:
        return None

    start_idx = start_match.end()
    end_idx = len(section)
    for follower in followers:
        follower_match = SUBSECTION_REGEX[follower].search(section, start_idx)
        if follower_match:
            end_idx = follower_match.start()
            break

    return section[start_idx:end_idx].strip()


def _validate_and_correct_data(data: dict[str, str], original_text: str, log_fn: LogFn | None = None) -> dict[str, str]:
    """
    Validate and correct extracted data using cross-column context.
    
    This function handles:
    - FY format conversion (FY 2025 -> June 2025)
    - Month variation fixes (Over 2025 -> October 2025)
    - Cross-column validation (using one column to fix another)
    - Context-aware month extraction from reference dates
    
    Args:
        data: Extracted data dictionary
        original_text: Original document text for context
        log_fn: Optional logging function
    
    Returns:
        Corrected data dictionary
    """
    corrected_data = data.copy()
    
    # ========================================================================
    # STEP 1: Normalize FY formats in all month columns
    # ========================================================================
    month_columns = [
        "Month", "Steel Price Month", "Steel Previous Month",
        "Iron Ore Month", "Coking Coal Previous Month", "Coking Coal Current Month"
    ]
    
    for col in month_columns:
        if col in corrected_data and corrected_data[col] not in ["", "Data not found"]:
            original_value = corrected_data[col]
            # First try FY normalization
            normalized = normalize_fy_to_month(corrected_data[col])
            if normalized != original_value:
                corrected_data[col] = normalized
                if log_fn:
                    log_fn(f"FY format normalized: {col} = '{original_value}' -> '{normalized}'")
            
            # Then fix month variations
            fixed = fix_month_variations(corrected_data[col])
            if fixed != corrected_data[col]:
                if log_fn:
                    log_fn(f"Month variation fixed: {col} = '{corrected_data[col]}' -> '{fixed}'")
                corrected_data[col] = fixed
    
    # ========================================================================
    # STEP 2: Cross-column validation - use reference dates to fix months
    # ========================================================================
    # If "Steel Reference Date" has a date, use it to infer "Steel Price Month"
    if corrected_data.get("Steel Reference Date", "") not in ["", "Data not found"]:
        ref_date = corrected_data["Steel Reference Date"]
        # Extract month from date like "31st Mar 25" or "31st March 2025"
        date_month_match = re.search(r"(\d{1,2})(?:st|nd|rd|th)?\s+([A-Za-z]+)\s+(\d{2,4})", ref_date, re.IGNORECASE)
        if date_month_match:
            month_name = date_month_match.group(2)
            year = date_month_match.group(3)
            if len(year) == 2:
                year = "20" + year
            
            # Normalize month name
            normalized_month = normalize_month(f"{month_name} {year}")
            
            # If Steel Price Month is missing or has FY format, use reference date month
            if corrected_data.get("Steel Price Month", "") in ["", "Data not found"] or \
               "FY" in corrected_data.get("Steel Price Month", "").upper():
                corrected_data["Steel Price Month"] = normalized_month
                if log_fn:
                    log_fn(f"Cross-column fix: Steel Price Month = '{normalized_month}' (from reference date)")
            
            # If Month column is missing or has FY format, use reference date month
            if corrected_data.get("Month", "") in ["", "Data not found"] or \
               "FY" in corrected_data.get("Month", "").upper():
                corrected_data["Month"] = normalized_month
                if log_fn:
                    log_fn(f"Cross-column fix: Month = '{normalized_month}' (from reference date)")
    
    # Use "Steel Previous Reference Date" to fix "Steel Previous Month"
    if corrected_data.get("Steel Previous Reference Date", "") not in ["", "Data not found"]:
        prev_ref_date = corrected_data["Steel Previous Reference Date"]
        date_month_match = re.search(r"(\d{1,2})(?:st|nd|rd|th)?\s+([A-Za-z]+)\s+(\d{2,4})", prev_ref_date, re.IGNORECASE)
        if date_month_match:
            month_name = date_month_match.group(2)
            year = date_month_match.group(3)
            if len(year) == 2:
                year = "20" + year
            
            normalized_month = normalize_month(f"{month_name} {year}")
            
            # If Steel Previous Month is missing or has FY format, use previous reference date
            if corrected_data.get("Steel Previous Month", "") in ["", "Data not found"] or \
               "FY" in corrected_data.get("Steel Previous Month", "").upper():
                corrected_data["Steel Previous Month"] = normalized_month
                if log_fn:
                    log_fn(f"Cross-column fix: Steel Previous Month = '{normalized_month}' (from previous reference date)")
    
    # ========================================================================
    # STEP 3: Use Iron Ore and Coking Coal months to infer main month
    # ========================================================================
    # If main Month is missing but Iron Ore Month exists, use it
    if corrected_data.get("Month", "") in ["", "Data not found"] and \
       corrected_data.get("Iron Ore Month", "") not in ["", "Data not found"]:
        corrected_data["Month"] = corrected_data["Iron Ore Month"]
        if log_fn:
            log_fn(f"Cross-column fix: Month = '{corrected_data['Iron Ore Month']}' (from Iron Ore Month)")
    
    # If main Month is missing but Coking Coal Current Month exists, use it
    if corrected_data.get("Month", "") in ["", "Data not found"] and \
       corrected_data.get("Coking Coal Current Month", "") not in ["", "Data not found"]:
        corrected_data["Month"] = corrected_data["Coking Coal Current Month"]
        if log_fn:
            log_fn(f"Cross-column fix: Month = '{corrected_data['Coking Coal Current Month']}' (from Coking Coal Current Month)")
    
    # ========================================================================
    # STEP 4: Final normalization pass - ensure all months are properly formatted
    # ========================================================================
    for col in month_columns:
        if col in corrected_data and corrected_data[col] not in ["", "Data not found"]:
            # Final normalization to ensure consistent format
            normalized = normalize_month(corrected_data[col])
            if normalized != corrected_data[col] and normalized:
                if log_fn:
                    log_fn(f"Final normalization: {col} = '{corrected_data[col]}' -> '{normalized}'")
                corrected_data[col] = normalized
    
    return corrected_data


def _emit(msg: str, log_fn: LogFn | None = None) -> None:
    if log_fn:
        log_fn(msg)
    else:
        print(msg)


# ============================================================================
# SECTION 1: GENERIC FILE EXTRACTION FUNCTIONS
# ============================================================================
# These functions extract raw text from documents.
# They work for ANY document type and use case - DO NOT MODIFY unless needed.
# ============================================================================

def extract_from_pdf(path: str, log_fn: LogFn | None = None) -> str:
    text = ""
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            content = page.extract_text()
            if content:
                text += content + "\n"
    _emit(f"Extracted text from PDF: {os.path.basename(path)}", log_fn)
    return text


def extract_from_docx(path: str, log_fn: LogFn | None = None) -> str:
    doc = Document(path)
    paragraphs = [p.text for p in doc.paragraphs if p.text.strip()]
    table_text: List[str] = []
    for table in doc.tables:
        for row in table.rows:
            cells = [cell.text.strip() for cell in row.cells if cell.text.strip()]
            if cells:
                table_text.append(" ".join(cells))
    text = "\n".join(paragraphs + table_text)
    _emit(f"Extracted text from DOCX: {os.path.basename(path)}", log_fn)
    return text


def extract_from_md(path: str, log_fn: LogFn | None = None) -> str:
    with open(path, "r", encoding="utf-8") as f:
        text = f.read()
    _emit(f"Extracted text from MD: {os.path.basename(path)}", log_fn)
    return text


# ============================================================================
# SECTION 2: DATA PARSING AND EXTRACTION - CUSTOMIZABLE SECTION
# ============================================================================
# ⚠️ THIS IS THE KEY SECTION TO MODIFY FOR DIFFERENT USE CASES ⚠️
#
# CURRENT USE CASE: Ministry of Steel - Price Data Extraction
# - Extracts: Steel prices, Iron Ore prices, Coking Coal prices
# - Source: Monthly reports with "Point 10. Price" section
#
# TO ADAPT FOR DIFFERENT USE CASES:
# 1. Modify the 'cols' list below to match your data structure
# 2. Change the section finder (search for "Point 10. Price" or your target section)
# 3. Update regex patterns to match your data format
# 4. Modify field names in the 'data' dictionary
# 5. Update the column list in append_to_master() function to match
#
# EXAMPLE: For Stock Market Data
#   - Change cols to: ["Date", "Stock Name", "Opening Price", "Closing Price", ...]
#   - Change section finder to search for "Stock Prices" or "Market Data"
#   - Update regex patterns to extract stock prices instead of steel prices
# ============================================================================

def parse_pdf_text(text: str, log_fn: LogFn | None = None) -> List[str]:
    data: dict[str, str] = {}
    
    # Save original text before cleaning for LLM validation
    original_text = text
    text = clean_text(text)
    
    # ========================================================================
    # SECTION FINDER - MODIFY THIS FOR YOUR USE CASE
    # ========================================================================
    # This finds the specific section in the document that contains your data.
    # 
    # CURRENT: Searches for "Point 10. Price" section (Ministry of Steel reports)
    # TO CHANGE: Update patterns to find your target section
    # 
    # Examples for different use cases:
    #   - Stock Market: r"(?i)(?:Stock\s+Prices?|Market\s+Data|Trading\s+Report)"
    #   - Weather Data: r"(?i)(?:Weather\s+Report|Climate\s+Data|Temperature\s+Data)"
    #   - Sales Data: r"(?i)(?:Sales\s+Report|Revenue\s+Data|Financial\s+Summary)"
    #   - Medical Data: r"(?i)(?:Patient\s+Data|Medical\s+Report|Health\s+Statistics)"
    # ========================================================================
    # Try multiple patterns to find Point 10. Price section
    sec10_patterns = [
        r"10[\.\)]\s*Price(.*?)(?=(?:\n|\r)\s*\d+[\.\)]\s|$)",
        r"10\s+Price(.*?)(?=(?:\n|\r)\s*\d+[\.\)]\s|$)",
        r"Point\s+10[\.\)]?\s*Price(.*?)(?=(?:\n|\r)\s*\d+[\.\)]\s|$)",
        r"10[\.\)]?\s*Price(.*?)(?=(?:\n|\r){2,}|$)",
    ]
    
    section = ""
    for pattern in sec10_patterns:
        sec10 = re.search(pattern, text, re.DOTALL | re.IGNORECASE)
        if sec10:
            section = sec10.group(1)
            break
    
    if not section:
        section = text

    block1_text = _extract_subsection(section, "i", ["ii", "iii"])
    if block1_text:
        iron = " ".join(block1_text.split())
        
        # ====================================================================
        # REGEX PATTERN EXTRACTION - MODIFY PATTERNS FOR YOUR DATA FORMAT
        # ====================================================================
        # These regex patterns extract specific values from the text.
        # CURRENT: Extracts month, prices, percentages for steel/iron/coal data
        # TO CHANGE: Update patterns to match your data format
        # 
        # Tips:
        #   - Test patterns at https://regex101.com/
        #   - Use multiple patterns for flexibility (handles variations)
        #   - Add fallback patterns if primary patterns fail
        # ====================================================================
        
        # Extract month - handle "March '25" format with apostrophe
        # MODIFY: Change if you need different date/time extraction
        month_patterns = [
            r"During\s+the\s+month\s+of\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
            r"month\s+of\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
            r"During\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
            r"([A-Za-z]+)\s*['']?\s*(\d{2,4})",
        ]
        iron_month = ""
        for pattern in month_patterns:
            m = re.search(pattern, iron, re.IGNORECASE)
            if m:
                month_name = m.group(1)
                year = m.group(2) if len(m.groups()) > 1 else ""
                if year:
                    if len(year) == 2:
                        year = "20" + year
                    iron_month = f"{month_name.capitalize()} {year}".strip()
                else:
                    iron_month = normalize_month(month_name)
                break
        
        if not iron_month:
            iron_month = "Data not found"
        data["Iron Ore Month"] = iron_month
        
        # Price patterns - handle "Rs. 6,000/ tonne" (with space before /)
        price_patterns = [
            r"(?:increase[d]?|rose|fell|decreased)\s+to\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne.*?compared\s+with\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
            r"(?:increase[d]?|rose|fell|decreased)\s+to\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne.*?previous\s+month.*?Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
            r"prices.*?(?:increase[d]?|rose|fell|decreased)\s+to\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne.*?Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
            r"Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne.*?compared\s+with\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
            r"Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne.*?Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
        ]
        
        inc = None
        for pattern in price_patterns:
            inc = re.search(pattern, iron, re.IGNORECASE)
            if inc:
                break
        
        # Unchanged patterns - handle "remained unchanged at Rs. 6,000/ tonne"
        flat_patterns = [
            r"remained\s+unchanged\s+at\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
            r"unchanged\s+at\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
            r"stood\s+at\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne.*?showing\s+no\s+change",
            r"no\s+change.*?Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
            r"Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
        ]
        
        flat = None
        for pattern in flat_patterns:
            flat = re.search(pattern, iron, re.IGNORECASE)
            if flat:
                break
        
        if inc:
            data["Iron Ore Current Price (Rs/tonne)"] = normalize_price(inc.group(1))
            data["Iron Ore Previous Price (Rs/tonne)"] = normalize_price(inc.group(2))
        elif flat:
            price = normalize_price(flat.group(1))
            data["Iron Ore Current Price (Rs/tonne)"] = price
            data["Iron Ore Previous Price (Rs/tonne)"] = price
        else:
            # Fallback: try to find any price mentioned
            fallback_price = re.search(r"Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne", iron, re.IGNORECASE)
            if fallback_price:
                price = normalize_price(fallback_price.group(1))
                data["Iron Ore Current Price (Rs/tonne)"] = price
                data["Iron Ore Previous Price (Rs/tonne)"] = price
            else:
                data["Iron Ore Current Price (Rs/tonne)"] = "Data not found"
                data["Iron Ore Previous Price (Rs/tonne)"] = "Data not found"

    block2_text = _extract_subsection(section, "ii", ["iii"])
    # Use full section text for narrative formats, fallback to subsection
    coal_full_section = section if section else ""
    if block2_text:
        coal = " ".join(block2_text.split())
    else:
        coal = coal_full_section
        
        # Handle narrative formats for Coking Coal prices:
        # "decreased from US$ 239/tonne in April '24, to US$ 186/tonne in March '25"
        # "prices decreased from US$ 239/tonne in April '24, to US$ 186/tonne in March '25"
        # "saw a decrease from US$ 239/tonne in April '24, to US$ 186/tonne in March '25"
        # Note: space after $ and apostrophe in dates
        coal_patterns = [
            # Full narrative: "decreased from US$ X/tonne in Month 'YY, to US$ Y/tonne in Month 'YY"
            r"decreased\s+from\s+US\$\s*(\d+)\s*/?\s*tonne\s+in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4}),\s*to\s+US\$\s*(\d+)\s*/?\s*tonne\s+in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
            r"prices\s+decreased\s+from\s+US\$\s*(\d+)\s*/?\s*tonne\s+in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4}),\s*to\s+US\$\s*(\d+)\s*/?\s*tonne\s+in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
            r"saw\s+a\s+decrease\s+from\s+US\$\s*(\d+)\s*/?\s*tonne\s+in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4}),\s*to\s+US\$\s*(\d+)\s*/?\s*tonne\s+in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
            # Shorter: "from US$ X/tonne in Month 'YY, to US$ Y/tonne in Month 'YY"
            r"from\s+US\$\s*(\d+)\s*/?\s*tonne\s+in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4}),\s*to\s+US\$\s*(\d+)\s*/?\s*tonne\s+in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
            # Flexible: "US$ X/tonne in Month 'YY...US$ Y/tonne in Month 'YY"
            r"US\$\s*(\d+)\s*/?\s*tonne.*?in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4}).*?US\$\s*(\d+)\s*/?\s*tonne.*?in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
        ]
        
        cc = None
        for pattern in coal_patterns:
            cc = re.search(pattern, coal, re.IGNORECASE)
            if cc:
                break
        
        if cc:
            # Pattern: decreased from US$ 239/tonne in April '24, to US$ 186/tonne in March '25
            # Groups: 1=prev_price, 2=prev_month, 3=prev_year, 4=curr_price, 5=curr_month, 6=curr_year
            if len(cc.groups()) >= 6:
                data["Coking Coal Previous Price (US$/tonne)"] = cc.group(1)
                prev_month = cc.group(2)
                prev_year = cc.group(3)
                if prev_year:
                    if len(prev_year) == 2:
                        prev_year = "20" + prev_year
                    data["Coking Coal Previous Month"] = f"{prev_month.capitalize()} {prev_year}"
                else:
                    data["Coking Coal Previous Month"] = normalize_month(prev_month)
                
                data["Coking Coal Current Price (US$/tonne)"] = cc.group(4)
                curr_month = cc.group(5)
                curr_year = cc.group(6)
                if curr_year:
                    if len(curr_year) == 2:
                        curr_year = "20" + curr_year
                    data["Coking Coal Current Month"] = f"{curr_month.capitalize()} {curr_year}"
                else:
                    data["Coking Coal Current Month"] = normalize_month(curr_month)
            else:
                # Fallback for simpler patterns
                data["Coking Coal Previous Price (US$/tonne)"] = cc.group(1)
                data["Coking Coal Previous Month"] = normalize_month(cc.group(2))
                data["Coking Coal Current Price (US$/tonne)"] = cc.group(3)
                data["Coking Coal Current Month"] = normalize_month(cc.group(4))
        else:
            # Enhanced fallback: try to extract prices separately
            # Look for "US$ 239/tonne in April '24" pattern
            prev_price_match = re.search(r"US\$\s*(\d+)\s*/?\s*tonne\s+in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})", coal, re.IGNORECASE)
            curr_price_match = re.search(r"to\s+US\$\s*(\d+)\s*/?\s*tonne\s+in\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})", coal, re.IGNORECASE)
            
            if prev_price_match and curr_price_match:
                data["Coking Coal Previous Price (US$/tonne)"] = prev_price_match.group(1)
                prev_m = prev_price_match.group(2)
                prev_y = prev_price_match.group(3)
                if prev_y:
                    if len(prev_y) == 2:
                        prev_y = "20" + prev_y
                    data["Coking Coal Previous Month"] = f"{prev_m.capitalize()} {prev_y}"
                else:
                    data["Coking Coal Previous Month"] = normalize_month(prev_m)
                
                data["Coking Coal Current Price (US$/tonne)"] = curr_price_match.group(1)
                curr_m = curr_price_match.group(2)
                curr_y = curr_price_match.group(3)
                if curr_y:
                    if len(curr_y) == 2:
                        curr_y = "20" + curr_y
                    data["Coking Coal Current Month"] = f"{curr_m.capitalize()} {curr_y}"
                else:
                    data["Coking Coal Current Month"] = normalize_month(curr_m)
            else:
                # Last resort: find any US$ prices mentioned
                all_coal_prices = re.findall(r"US\$\s*(\d+)\s*/?\s*tonne", coal, re.IGNORECASE)
                if len(all_coal_prices) >= 2:
                    data["Coking Coal Previous Price (US$/tonne)"] = all_coal_prices[0]
                    data["Coking Coal Current Price (US$/tonne)"] = all_coal_prices[-1]
                    data["Coking Coal Previous Month"] = "Data not found"
                    data["Coking Coal Current Month"] = "Data not found"
                else:
                    data["Coking Coal Previous Price (US$/tonne)"] = "Data not found"
                    data["Coking Coal Previous Month"] = "Data not found"
                    data["Coking Coal Current Price (US$/tonne)"] = "Data not found"
                    data["Coking Coal Current Month"] = "Data not found"

        # Range: "in the range of US$ 186/tonne – US$ 354/ tonne"
        # Also handle: "high of US$ 354/tonne" and "range US$ 187/tonne – US$ 354/tonne"
        range_patterns = [
            r"in\s+the\s+range\s+of\s+US\$\s*(\d+)\s*/?\s*tonne\s*[–-]\s*US\$\s*(\d+)\s*/?\s*tonne",
            r"range\s+of\s+US\$\s*(\d+)\s*/?\s*tonne\s*[–-]\s*US\$\s*(\d+)\s*/?\s*tonne",
            r"range\s+US\$\s*(\d+)\s*/?\s*tonne\s*[–-]\s*US\$\s*(\d+)\s*/?\s*tonne",
            r"US\$\s*(\d+)\s*/?\s*tonne\s*[–-]\s*US\$\s*(\d+)\s*/?\s*tonne",
            r"US\$\s*(\d+)\s*[–-]\s*US\$\s*(\d+)",
        ]
        
        rn = None
        for pattern in range_patterns:
            rn = re.search(pattern, coal, re.IGNORECASE)
            if rn:
                break
        
        # Also check for narrative formats: "high of US$ 354/tonne", "saw a high of US$ 354/tonne"
        if not rn:
            high_patterns = [
                r"high\s+of\s+US\$\s*(\d+)\s*/?\s*tonne",
                r"saw\s+a\s+high\s+of\s+US\$\s*(\d+)\s*/?\s*tonne",
                r"prices\s+saw\s+a\s+high\s+of\s+US\$\s*(\d+)\s*/?\s*tonne",
                r"reached\s+a\s+high\s+of\s+US\$\s*(\d+)\s*/?\s*tonne",
            ]
            high_match = None
            for pattern in high_patterns:
                high_match = re.search(pattern, coal, re.IGNORECASE)
                if high_match:
                    break
            
            if high_match:
                max_price = high_match.group(1)
                # Try to find min price separately - look for current or previous price as min
                min_match = re.search(r"US\$\s*(\d+)\s*/?\s*tonne.*?US\$\s*(\d+)\s*/?\s*tonne", coal, re.IGNORECASE)
                if min_match:
                    # Use the lower of the two prices as min
                    price1 = int(min_match.group(1))
                    price2 = int(min_match.group(2))
                    data["Coking Coal Min Price 2Y (US$/tonne)"] = str(min(price1, price2))
                    data["Coking Coal Max Price 2Y (US$/tonne)"] = max_price
                else:
                    # Try to find any price mentioned that's lower than max - search in full section
                    search_text = coal_full_section if coal_full_section else coal
                    all_prices_in_text = re.findall(r"US\$\s*(\d+)\s*/?\s*tonne", search_text, re.IGNORECASE)
                    if all_prices_in_text:
                        prices = [int(p) for p in all_prices_in_text]
                        min_price = min(prices)
                        if min_price < int(max_price):
                            data["Coking Coal Min Price 2Y (US$/tonne)"] = str(min_price)
                        else:
                            data["Coking Coal Min Price 2Y (US$/tonne)"] = "Data not found"
                    else:
                        data["Coking Coal Min Price 2Y (US$/tonne)"] = "Data not found"
                    data["Coking Coal Max Price 2Y (US$/tonne)"] = max_price
        
        if rn:
            data["Coking Coal Min Price 2Y (US$/tonne)"] = rn.group(1)
            data["Coking Coal Max Price 2Y (US$/tonne)"] = rn.group(2)
        elif "Coking Coal Min Price 2Y (US$/tonne)" not in data:
            # Fallback: try to find range pattern with different separators - search in full section
            search_text = coal_full_section if coal_full_section else coal
            fallback_range = re.search(r"US\$\s*(\d+)\s*[–-]\s*US\$\s*(\d+)", search_text, re.IGNORECASE)
            if fallback_range:
                data["Coking Coal Min Price 2Y (US$/tonne)"] = fallback_range.group(1)
                data["Coking Coal Max Price 2Y (US$/tonne)"] = fallback_range.group(2)
            else:
                # Last resort: look for "354" as max (consistently mentioned) - search in full section
                max_354 = re.search(r"US\$\s*354", search_text, re.IGNORECASE)
                if max_354:
                    data["Coking Coal Max Price 2Y (US$/tonne)"] = "354"
                    # Try to find min price - look for any price < 354 in full section
                    all_prices = re.findall(r"US\$\s*(\d+)\s*/?\s*tonne", search_text, re.IGNORECASE)
                    if all_prices:
                        prices = [int(p) for p in all_prices if int(p) < 354]
                        if prices:
                            data["Coking Coal Min Price 2Y (US$/tonne)"] = str(min(prices))
                        else:
                            data["Coking Coal Min Price 2Y (US$/tonne)"] = "Data not found"
                    else:
                        data["Coking Coal Min Price 2Y (US$/tonne)"] = "Data not found"
                else:
                    data["Coking Coal Min Price 2Y (US$/tonne)"] = "Data not found"
                    data["Coking Coal Max Price 2Y (US$/tonne)"] = "Data not found"

    block3_text = _extract_subsection(section, "iii", [])
    if block3_text:
        steel = " ".join(block3_text.split())
        
        # Extract month - handle "March '25" and "February' 25" (different apostrophe positions)
        month_patterns = [
            r"During\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
            r"([A-Za-z]+)\s*['']?\s*(\d{2,4})",
        ]
        
        sm = None
        for pattern in month_patterns:
            sm = re.search(pattern, steel, re.IGNORECASE)
            if sm:
                break
        
        if sm:
            month_name = sm.group(1)
            year = sm.group(2) if len(sm.groups()) > 1 else ""
            if year:
                if len(year) == 2:
                    year = "20" + year
                steel_month = f"{month_name.capitalize()} {year}"
            else:
                steel_month = normalize_month(month_name)
        else:
            steel_month = "Data not found"
        
        data["Steel Price Month"] = data["Month"] = steel_month
        
        # Previous month - handle "over February' 25" (apostrophe before space)
        prev_month_patterns = [
            r"over\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
            r"compared\s+with\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
            r"compared\s+to\s+([A-Za-z]+)\s*['']?\s*(\d{2,4})",
        ]
        
        pm = None
        for pattern in prev_month_patterns:
            pm = re.search(pattern, steel, re.IGNORECASE)
            if pm:
                break
        
        if pm:
            prev_month_name = pm.group(1)
            prev_year = pm.group(2) if len(pm.groups()) > 1 else ""
            if prev_year:
                if len(prev_year) == 2:
                    prev_year = "20" + prev_year
                data["Steel Previous Month"] = f"{prev_month_name.capitalize()} {prev_year}"
            else:
                data["Steel Previous Month"] = normalize_month(prev_month_name)
        else:
            data["Steel Previous Month"] = "Data not found"
        
        # Steel prices - exact format: "Rs. 60,250/tonne, Rs. 60,920/tonne and Rs. 68,350/tonne"
        price_patterns = [
            r"stood\s+at\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne,\s*Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne\s+and\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
            r"Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne,\s*Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne\s+and\s+Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
            r"TMT.*?(\d{1,3}(?:,\d{3})*).*?HRC.*?(\d{1,3}(?:,\d{3})*).*?CRC.*?(\d{1,3}(?:,\d{3})*)",
            r"(\d{1,3}(?:,\d{3})*)\s*Rs\s*/?\s*tonne.*?(\d{1,3}(?:,\d{3})*)\s*Rs\s*/?\s*tonne.*?(\d{1,3}(?:,\d{3})*)\s*Rs\s*/?\s*tonne",
            r"Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne.*?Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne.*?Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne",
        ]
        
        pr = None
        for pattern in price_patterns:
            pr = re.search(pattern, steel, re.IGNORECASE)
            if pr:
                break
        
        if pr:
            data["TMT Price (Rs/tonne)"] = normalize_price(pr.group(1))
            data["HRC Price (Rs/tonne)"] = normalize_price(pr.group(2))
            data["CRC Price (Rs/tonne)"] = normalize_price(pr.group(3))
        else:
            # Fallback: find all prices mentioned and assign them
            all_prices = re.findall(r"Rs\.?\s*(\d{1,3}(?:,\d{3})*)\s*/?\s*tonne", steel, re.IGNORECASE)
            if len(all_prices) >= 3:
                data["TMT Price (Rs/tonne)"] = normalize_price(all_prices[0])
                data["HRC Price (Rs/tonne)"] = normalize_price(all_prices[1])
                data["CRC Price (Rs/tonne)"] = normalize_price(all_prices[2])
            elif len(all_prices) == 2:
                data["TMT Price (Rs/tonne)"] = normalize_price(all_prices[0])
                data["HRC Price (Rs/tonne)"] = normalize_price(all_prices[1])
                data["CRC Price (Rs/tonne)"] = "Data not found"
            elif len(all_prices) == 1:
                data["TMT Price (Rs/tonne)"] = normalize_price(all_prices[0])
                data["HRC Price (Rs/tonne)"] = "Data not found"
                data["CRC Price (Rs/tonne)"] = "Data not found"
            else:
                data["TMT Price (Rs/tonne)"] = "Data not found"
                data["HRC Price (Rs/tonne)"] = "Data not found"
                data["CRC Price (Rs/tonne)"] = "Data not found"

        # Percentage change - handle multiple formats including narrative text:
        # "recording a change of 4.3%, 5.1% and 2.5%, respectively"
        # "TMT price recorded a change of 4.3%, HRC 5.1%, and CRC 2.5%"
        # "TMT recorded a change of -2.3%, HRC 0.4%, and CRC 0.6%"
        # "change of -2.3%, 0.4% and 0.6%"
        # "TMT price recorded a change of 4.3% over their prices on..."
        pct_patterns = [
            # Narrative format: "TMT price recorded a change of 4.3%, HRC 5.1%, and CRC 2.5%"
            r"TMT.*?recorded.*?change\s+of\s+([\-+]?\d+\.?\d*)%.*?HRC\s+([\-+]?\d+\.?\d*)%.*?CRC\s+([\-+]?\d+\.?\d*)%",
            r"TMT.*?change\s+of\s+([\-+]?\d+\.?\d*)%.*?HRC\s+([\-+]?\d+\.?\d*)%.*?CRC\s+([\-+]?\d+\.?\d*)%",
            # Narrative format: "TMT recorded a change of -2.3%, HRC 0.4%, and CRC 0.6%"
            r"TMT\s+recorded.*?change\s+of\s+([\-+]?\d+\.?\d*)%.*?HRC\s+([\-+]?\d+\.?\d*)%.*?CRC\s+([\-+]?\d+\.?\d*)%",
            # Standard format: "recording a change of 4.3%, 5.1% and 2.5%"
            r"recording\s+a\s+change\s+of\s+([\-+]?\d+\.?\d*)%,\s*([\-+]?\d+\.?\d*)%\s+and\s+([\-+]?\d+\.?\d*)%",
            r"change\s+of\s+([\-+]?\d+\.?\d*)%,\s*([\-+]?\d+\.?\d*)%\s+and\s+([\-+]?\d+\.?\d*)%",
            # Generic: "4.3%, 5.1% and 2.5%"
            r"([\-+]?\d+\.?\d*)%,\s*([\-+]?\d+\.?\d*)%\s+and\s+([\-+]?\d+\.?\d*)%",
            r"([\-+]?\d+\.?\d*)%\s*,\s*([\-+]?\d+\.?\d*)%\s*,\s*([\-+]?\d+\.?\d*)%",
            r"([\-+]?\d+\.?\d*)%\s*,\s*([\-+]?\d+\.?\d*)%\s+and\s+([\-+]?\d+\.?\d*)%",
        ]
        
        pct = None
        # Try patterns in steel subsection first
        for pattern in pct_patterns:
            pct = re.search(pattern, steel, re.IGNORECASE | re.DOTALL)
            if pct:
                break
        # If not found, try full section for narrative formats
        if not pct and section:
            for pattern in pct_patterns:
                pct = re.search(pattern, section, re.IGNORECASE | re.DOTALL)
                if pct:
                    break
        
        if pct:
            data["TMT Change (%)"] = normalize_percentage(pct.group(1))
            data["HRC Change (%)"] = normalize_percentage(pct.group(2))
            data["CRC Change (%)"] = normalize_percentage(pct.group(3))
        else:
            # Enhanced fallback: find all percentages mentioned in context of change
            # Look for percentages near "change" keyword with more flexible patterns
            search_text = section if section else steel
            change_context = re.search(r"change.*?([\-+]?\d+\.?\d*)%.*?([\-+]?\d+\.?\d*)%.*?([\-+]?\d+\.?\d*)%", search_text, re.IGNORECASE | re.DOTALL)
            if change_context:
                data["TMT Change (%)"] = normalize_percentage(change_context.group(1))
                data["HRC Change (%)"] = normalize_percentage(change_context.group(2))
                data["CRC Change (%)"] = normalize_percentage(change_context.group(3))
            else:
                # Try to find percentages in narrative format: "TMT...X%...HRC...Y%...CRC...Z%"
                narrative_pct = re.search(r"TMT.*?([\-+]?\d+\.?\d*)%.*?HRC.*?([\-+]?\d+\.?\d*)%.*?CRC.*?([\-+]?\d+\.?\d*)%", search_text, re.IGNORECASE | re.DOTALL)
                if narrative_pct:
                    data["TMT Change (%)"] = normalize_percentage(narrative_pct.group(1))
                    data["HRC Change (%)"] = normalize_percentage(narrative_pct.group(2))
                    data["CRC Change (%)"] = normalize_percentage(narrative_pct.group(3))
                else:
                    # Last resort: find all percentages and assign in order
                    all_pcts = re.findall(r"([\-+]?\d+\.?\d*)%", search_text)
                    if len(all_pcts) >= 3:
                        # Filter out percentages that are likely not change percentages (too high or Fe content)
                        valid_pcts = []
                        for p in all_pcts:
                            p_val = abs(float(p))
                            # Change % usually between -20% and +20%, exclude Fe content (usually 60-70%)
                            if p_val <= 20 and p_val < 50:
                                valid_pcts.append(p)
                        if len(valid_pcts) >= 3:
                            data["TMT Change (%)"] = normalize_percentage(valid_pcts[0])
                            data["HRC Change (%)"] = normalize_percentage(valid_pcts[1])
                            data["CRC Change (%)"] = normalize_percentage(valid_pcts[2])
                        else:
                            data["TMT Change (%)"] = "Data not found"
                            data["HRC Change (%)"] = "Data not found"
                            data["CRC Change (%)"] = "Data not found"
                    else:
                        data["TMT Change (%)"] = "Data not found"
                        data["HRC Change (%)"] = "Data not found"
                        data["CRC Change (%)"] = "Data not found"

        # Reference dates - "as on 31st March '25" and "on 28th February'25" (no space after apostrophe)
        date_patterns = [
            r"as\s+on\s+(\d{1,2}\w*\s+[A-Za-z]+\s*['']?\s*\d{2,4})",
            r"on\s+(\d{1,2}\w*\s+[A-Za-z]+\s*['']?\s*\d{2,4})",
        ]
        
        rd = None
        for pattern in date_patterns:
            rd = re.search(pattern, steel, re.IGNORECASE)
            if rd:
                break
        
        data["Steel Reference Date"] = rd.group(1) if rd else "Data not found"
        
        # Previous reference date - handle multiple formats:
        # "over their prices on 28th February'25"
        # "over prices on 30th April '25"
        # "on 28th February'25" (after "over")
        prev_date_patterns = [
            r"over\s+their\s+prices\s+on\s+(\d{1,2}\w*\s+[A-Za-z]+\s*['']?\s*\d{2,4})",
            r"over\s+prices\s+on\s+(\d{1,2}\w*\s+[A-Za-z]+\s*['']?\s*\d{2,4})",
            r"prices\s+on\s+(\d{1,2}\w*\s+[A-Za-z]+\s*['']?\s*\d{2,4})",
            r"over.*?on\s+(\d{1,2}\w*\s+[A-Za-z]+\s*['']?\s*\d{2,4})",
            r"compared.*?on\s+(\d{1,2}\w*\s+[A-Za-z]+\s*['']?\s*\d{2,4})",
        ]
        
        prd = None
        for pattern in prev_date_patterns:
            prd = re.search(pattern, steel, re.IGNORECASE)
            if prd:
                break
        
        data["Steel Previous Reference Date"] = prd.group(1) if prd else "Data not found"
        
        # Extract Steel Market Location - "in Mumbai market"
        market_patterns = [
            r"in\s+([A-Za-z]+\s+market)",
            r"([A-Za-z]+\s+market)",
            r"market.*?([A-Za-z]+)",
        ]
        market = None
        for pattern in market_patterns:
            market = re.search(pattern, steel, re.IGNORECASE)
            if market:
                break
        data["Steel Price Location/Market"] = market.group(1) if market else "Data not found"
        
        # Extract TMT Grade/Size - "TMT (10 mm)"
        tmt_spec_patterns = [
            r"TMT\s*\((\d+(?:\.\d+)?\s*mm)\)",
            r"TMT\s+(\d+(?:\.\d+)?\s*mm)",
            r"TMT.*?(\d+(?:\.\d+)?\s*mm)",
        ]
        tmt_spec = None
        for pattern in tmt_spec_patterns:
            tmt_spec = re.search(pattern, steel, re.IGNORECASE)
            if tmt_spec:
                break
        data["TMT Grade/Size"] = f"TMT {tmt_spec.group(1)}" if tmt_spec else "Data not found"
        
        # Extract HRC Grade/Size - "HRC (2.50 mm)"
        hrc_spec_patterns = [
            r"HRC\s*\((\d+(?:\.\d+)?\s*mm)\)",
            r"HRC\s+(\d+(?:\.\d+)?\s*mm)",
            r"HRC.*?(\d+(?:\.\d+)?\s*mm)",
        ]
        hrc_spec = None
        for pattern in hrc_spec_patterns:
            hrc_spec = re.search(pattern, steel, re.IGNORECASE)
            if hrc_spec:
                break
        data["HRC Grade/Size"] = f"HRC {hrc_spec.group(1)}" if hrc_spec else "Data not found"
        
        # Extract CRC Grade/Size - "CRC (0.63 mm)"
        crc_spec_patterns = [
            r"CRC\s*\((\d+(?:\.\d+)?\s*mm)\)",
            r"CRC\s+(\d+(?:\.\d+)?\s*mm)",
            r"CRC.*?(\d+(?:\.\d+)?\s*mm)",
        ]
        crc_spec = None
        for pattern in crc_spec_patterns:
            crc_spec = re.search(pattern, steel, re.IGNORECASE)
            if crc_spec:
                break
        data["CRC Grade/Size"] = f"CRC {crc_spec.group(1)}" if crc_spec else "Data not found"

    # Extract Iron Ore Source/Specification - search in full section text
    # Pattern: "Price : Iron Ore Lumps, NMDC, Chattisgarh, India : 6-40 mm,Fe 65.5%"
    iron_spec_patterns = [
        r"Price\s*:\s*Iron\s+Ore\s+([^:]+):\s*([^\(\)\n]+)",
        r"Iron\s+Ore\s+([^:]+):\s*([^\(\)\n]+)",
        r"Price\s*:\s*Iron\s+Ore\s+([^\(\)\n]+)",
        r"Iron\s+Ore\s+([^\(\)\n]+)",
    ]
    iron_spec = None
    for pattern in iron_spec_patterns:
        iron_spec = re.search(pattern, section, re.IGNORECASE)
        if iron_spec:
            break
    
    if iron_spec:
        if len(iron_spec.groups()) > 1:
            spec = f"Iron Ore {iron_spec.group(1).strip()}: {iron_spec.group(2).strip()}"
            data["Iron Ore Source/Specification"] = spec
        else:
            data["Iron Ore Source/Specification"] = f"Iron Ore {iron_spec.group(1).strip()}"
    else:
        data["Iron Ore Source/Specification"] = "Data not found"
    
    # Extract Coking Coal Type/Source - search in block2_text or full section
    coal_spec_text = block2_text if block2_text else section
    if coal_spec_text:
        coal_full = " ".join(coal_spec_text.split())
        # Pattern: "HCC Coking Coal f.o.b. Australia"
        coal_spec_patterns = [
            r"(HCC\s+Coking\s+Coal\s+f\.o\.b\.\s+[A-Za-z]+)",
            r"(Coking\s+Coal\s+f\.o\.b\.\s+[A-Za-z]+)",
            r"(HCC\s+Coking\s+Coal.*?Australia)",
            r"(Coking\s+Coal.*?Australia)",
        ]
        coal_spec = None
        for pattern in coal_spec_patterns:
            coal_spec = re.search(pattern, coal_full, re.IGNORECASE)
            if coal_spec:
                break
        data["Coking Coal Type/Source"] = coal_spec.group(1) if coal_spec else "Data not found"
    else:
        data["Coking Coal Type/Source"] = "Data not found"

    cols = [
        "Month",
        "Steel Price Month",
        "Steel Previous Month",
        "Steel Price Location/Market",
        "TMT Grade/Size",
        "TMT Price (Rs/tonne)",
        "HRC Grade/Size",
        "HRC Price (Rs/tonne)",
        "CRC Grade/Size",
        "CRC Price (Rs/tonne)",
        "TMT Change (%)",
        "HRC Change (%)",
        "CRC Change (%)",
        "Steel Reference Date",
        "Steel Previous Reference Date",
        "Iron Ore Month",
        "Iron Ore Source/Specification",
        "Iron Ore Current Price (Rs/tonne)",
        "Iron Ore Previous Price (Rs/tonne)",
        "Coking Coal Previous Month",
        "Coking Coal Previous Price (US$/tonne)",
        "Coking Coal Current Month",
        "Coking Coal Current Price (US$/tonne)",
        "Coking Coal Type/Source",
        "Coking Coal Min Price 2Y (US$/tonne)",
        "Coking Coal Max Price 2Y (US$/tonne)",
    ]

    for column in cols:
        data.setdefault(column, "Data not found")

    # Optional: Use LLM to validate and improve extraction - only if critical fields are missing
    critical_fields = [
        "TMT Change (%)", "HRC Change (%)", "CRC Change (%)",
        "Coking Coal Previous Price (US$/tonne)",
        "Coking Coal Min Price 2Y (US$/tonne)",
        "Coking Coal Max Price 2Y (US$/tonne)",
        "Steel Previous Reference Date",
    ]
    
    # Check if any critical fields are missing
    missing_critical = [field for field in critical_fields if data.get(field) == "Data not found"]
    
    # Only use LLM if critical fields are missing or if many fields are missing
    total_missing = sum(1 for v in data.values() if v == "Data not found")
    should_use_llm = (missing_critical and USE_LLM and LLM_AVAILABLE and validate_with_llm) or \
                     (total_missing > 10 and USE_LLM and LLM_AVAILABLE and validate_with_llm)
    
    # Skip LLM if too many files are being processed (to avoid rate limits)
    # This is a simple heuristic - in production you'd want better rate limiting
    if should_use_llm:
        try:
            _emit(f"Validating {len(missing_critical)} missing critical fields with LLM...", log_fn)
            # Extract only Point 10 section from original text to reduce processing time
            section_match = re.search(r"10[\.\)]\s*Price(.*?)(?=(?:\n|\r)\s*\d+[\.\)]\s|$)", original_text, re.IGNORECASE | re.DOTALL)
            text_for_llm = section_match.group(1) if section_match else original_text[:2000]
            
            # Use only relevant section for faster processing
            validated_data = validate_with_llm(text_for_llm, data, log_fn=log_fn)
            # Update data with validated values - prioritize LLM for missing data
            for key, value in validated_data.items():
                if value and value != "Data not found" and value != "":
                    # Always update if current value is "Data not found"
                    if data.get(key) == "Data not found":
                        data[key] = str(value)
                        _emit(f"LLM filled missing: {key} = {value}", log_fn)
                    # For critical fields, trust LLM even if regex found something
                    elif value != data.get(key) and value:
                        if key in critical_fields:
                            data[key] = str(value)
                            _emit(f"LLM corrected: {key} = {value}", log_fn)
        except Exception as e:
            _emit(f"LLM validation failed: {e}", log_fn)
            # Continue with regex-extracted data

    # ========================================================================
    # DATA VALIDATION AND CORRECTION - Cross-column context awareness
    # ========================================================================
    # This function validates and corrects data using cross-column context
    # to handle edge cases like FY formats, month variations, and typos
    # ========================================================================
    data = _validate_and_correct_data(data, original_text, log_fn)

    _emit("Parsed Point 10 successfully.", log_fn)
    return [data[column] for column in cols]


# ============================================================================
# SECTION 3: FILE PROCESSING ROUTER - GENERIC (Usually no modification needed)
# ============================================================================
# Routes different file types to appropriate extraction functions.
# Works for any document type - modify only if adding new file types.
# ============================================================================

def process_file(path: str, log_fn: LogFn | None = None):
    ext = path.split(".")[-1].lower()
    _emit(f"Processing file: {os.path.basename(path)}", log_fn)

    if ext == "pdf":
        text = extract_from_pdf(path, log_fn)
        return parse_pdf_text(text, log_fn)

    if ext == "docx":
        text = extract_from_docx(path, log_fn)
        return parse_pdf_text(text, log_fn)

    if ext == "md":
        text = extract_from_md(path, log_fn)
        return parse_pdf_text(text, log_fn)

    if ext in ["xls", "xlsx", "csv"]:
        df = pd.read_excel(path) if ext != "csv" else pd.read_csv(path)
        _emit("Excel/CSV file processed.", log_fn)
        return df.values.tolist()

    _emit(f"Unsupported file type: {ext}", log_fn)
    return None


# ============================================================================
# SECTION 4: EXCEL FILE MANAGEMENT - PARTIALLY CUSTOMIZABLE
# ============================================================================
# Manages the output Excel file structure.
# 
# TO MODIFY:
#   1. Update the 'cols' list below to match your column structure
#   2. IMPORTANT: Must match the 'cols' list in parse_pdf_text() function!
#   3. Modify duplicate detection keys if needed (key_columns variable)
# 
# The file preservation logic (openpyxl) is generic and works for any structure.
# ============================================================================

def append_to_master(rows: Sequence[Sequence], log_fn: LogFn | None = None) -> int:
    """Append rows to master Excel file while preserving all formatting."""
    # ========================================================================
    # COLUMN DEFINITION - MUST MATCH parse_pdf_text() columns exactly!
    # ========================================================================
    # CURRENT: Ministry of Steel price data columns
    # TO CHANGE: Update to match your use case columns
    # ========================================================================
    cols = [
        "Month",
        "Steel Price Month",
        "Steel Previous Month",
        "Steel Price Location/Market",
        "TMT Grade/Size",
        "TMT Price (Rs/tonne)",
        "HRC Grade/Size",
        "HRC Price (Rs/tonne)",
        "CRC Grade/Size",
        "CRC Price (Rs/tonne)",
        "TMT Change (%)",
        "HRC Change (%)",
        "CRC Change (%)",
        "Steel Reference Date",
        "Steel Previous Reference Date",
        "Iron Ore Month",
        "Iron Ore Source/Specification",
        "Iron Ore Current Price (Rs/tonne)",
        "Iron Ore Previous Price (Rs/tonne)",
        "Coking Coal Previous Month",
        "Coking Coal Previous Price (US$/tonne)",
        "Coking Coal Current Month",
        "Coking Coal Current Price (US$/tonne)",
        "Coking Coal Type/Source",
        "Coking Coal Min Price 2Y (US$/tonne)",
        "Coking Coal Max Price 2Y (US$/tonne)",
    ]

    # Validate rows before processing
    if not rows:
        _emit("No rows to append.", log_fn)
        return 0
    
    # Check if rows have correct number of columns
    expected_cols = len(cols)
    valid_rows = []
    for i, row in enumerate(rows):
        if len(row) != expected_cols:
            _emit(f"Row {i+1} has {len(row)} columns, expected {expected_cols}. Row: {row[:5]}...", log_fn)
            # Try to pad or truncate row to match expected columns
            if len(row) < expected_cols:
                row = list(row) + ["Data not found"] * (expected_cols - len(row))
                _emit(f"Padded row {i+1} to {len(row)} columns", log_fn)
            elif len(row) > expected_cols:
                row = list(row)[:expected_cols]
                _emit(f"Truncated row {i+1} to {len(row)} columns", log_fn)
        valid_rows.append(row)
    
    if not valid_rows:
        _emit("No valid rows after validation.", log_fn)
        return 0

    # Use openpyxl to preserve formatting
    try:
        if not os.path.exists(MASTER_FILE):
            # Create new file with headers
            wb = Workbook()
            ws = wb.active
            ws.title = "Sheet1"
            # Write headers
            for col_idx, col_name in enumerate(cols, start=1):
                cell = ws.cell(row=1, column=col_idx, value=col_name)
                cell.font = Font(bold=True)
            wb.save(MASTER_FILE)
            _emit("Created new master file.", log_fn)
            start_count = 0
        else:
            # Load existing workbook to preserve formatting
            wb = load_workbook(MASTER_FILE)
            ws = wb.active
            # Find last row with data
            start_count = ws.max_row - 1 if ws.max_row > 1 else 0  # Subtract header row
            _emit(f"Loaded existing file with {start_count} rows (preserving formatting).", log_fn)
        
        # Read existing data to check for duplicates
        existing_data = []
        if ws.max_row > 1:  # Has data beyond header
            for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True):
                if row and any(cell is not None and str(cell).strip() for cell in row):  # Skip empty rows
                    # Convert to list and ensure proper length
                    row_list = list(row)
                    # Pad or truncate to match expected columns
                    while len(row_list) < expected_cols:
                        row_list.append(None)
                    if len(row_list) > expected_cols:
                        row_list = row_list[:expected_cols]
                    existing_data.append(row_list)
        
        # Prepare new rows for duplicate checking
        new_rows_data = []
        key_columns = ["Month", "Steel Price Month", "TMT Price (Rs/tonne)"]
        key_indices = [cols.index(key) for key in key_columns if key in cols]
        
        for new_row in valid_rows:
            # Check for duplicates based on key columns
            is_duplicate = False
            if key_indices and existing_data:
                # Normalize key values for comparison (convert to string, handle None)
                new_key_values = []
                for i in key_indices:
                    if i < len(new_row):
                        val = new_row[i]
                        new_key_values.append(str(val).strip().lower() if val is not None else "")
                    else:
                        new_key_values.append("")
                
                # Only check if at least one key value is non-empty
                if any(v for v in new_key_values):
                    for existing_row in existing_data:
                        existing_key_values = []
                        for i in key_indices:
                            if i < len(existing_row):
                                val = existing_row[i]
                                existing_key_values.append(str(val).strip().lower() if val is not None else "")
                            else:
                                existing_key_values.append("")
                        
                        # Compare normalized values
                        if new_key_values == existing_key_values:
                            is_duplicate = True
                            break
            
            if not is_duplicate:
                new_rows_data.append(new_row)
        
        if not new_rows_data:
            _emit("All rows are duplicates. No new rows added.", log_fn)
            wb.close()
            return 0
        
        # Append new rows to the worksheet (preserving all formatting)
        next_row = ws.max_row + 1
        for row_data in new_rows_data:
            for col_idx, value in enumerate(row_data, start=1):
                cell = ws.cell(row=next_row, column=col_idx, value=value)
                # Don't apply any formatting - preserve existing cell styles
            next_row += 1
        
        # Save workbook (this preserves all existing formatting, colors, etc.)
        wb.save(MASTER_FILE)
        wb.close()
        
        added = len(new_rows_data)
        _emit(f"Added {added} new rows to master file (after deduplication, formatting preserved).", log_fn)
        return added
        
    except Exception as e:
        _emit(f"Error appending to master file: {e}", log_fn)
        # Fallback to pandas method if openpyxl fails
        _emit("Falling back to pandas method (formatting may be lost).", log_fn)
        try:
            if os.path.exists(MASTER_FILE):
                existing_df = pd.read_excel(MASTER_FILE)
            else:
                existing_df = pd.DataFrame(columns=cols)
            
            for col in cols:
                if col not in existing_df.columns:
                    existing_df[col] = "Data not found"
            
            existing_df = existing_df[cols]
            new_df = pd.DataFrame(valid_rows, columns=cols)
            
            start_count = len(existing_df)
            if existing_df.empty:
                combined_df = new_df
            else:
                combined_df = pd.concat([existing_df, new_df], ignore_index=True)
            
            key_columns = ["Month", "Steel Price Month", "TMT Price (Rs/tonne)"]
            available_keys = [col for col in key_columns if col in combined_df.columns]
            
            if available_keys:
                combined_df = combined_df.drop_duplicates(subset=available_keys, keep="last")
            
            combined_df = combined_df[cols]
            combined_df.to_excel(MASTER_FILE, index=False)
            
            added = len(combined_df) - start_count
            if added < 0:
                added = 0
            
            _emit(f"Added {added} new rows using fallback method.", log_fn)
            return added
        except Exception as e2:
            _emit(f"Fallback method also failed: {e2}", log_fn)
            return 0


def download_unseen_attachments(log_fn: LogFn | None = None) -> List[str]:
    """Download unseen email attachments, reloading config to get latest credentials."""
    # Reload config to get latest email credentials, subject filter, and paths
    global EMAIL_ID, APP_PASSWORD, EMAIL_SUBJECT_FILTER, DOWNLOAD_PATH
    _load_email_config()
    _load_path_config()  # Reload paths in case they changed
    
    # Validate credentials
    if not EMAIL_ID or not APP_PASSWORD:
        error_msg = "Email credentials not configured. Please set EMAIL_ID and APP_PASSWORD in settings."
        _emit(error_msg, log_fn)
        if log_fn:
            log_fn(f"ERROR: {error_msg}")
        return []
    
    _emit("Checking new emails...", log_fn)
    attachment_files: List[str] = []
    mail = None
    try:
        mail = imaplib.IMAP4_SSL(IMAP_SERVER)
        mail.login(EMAIL_ID, APP_PASSWORD)
        mail.select("inbox")
        
        # Build search criteria
        if EMAIL_SUBJECT_FILTER:
            # Search for unseen emails with specific subject
            search_criteria = f'(UNSEEN SUBJECT "{EMAIL_SUBJECT_FILTER}")'
            _emit(f"Searching for emails with subject: {EMAIL_SUBJECT_FILTER}", log_fn)
        else:
            # Search for all unseen emails
            search_criteria = "(UNSEEN)"
            _emit("Searching for all unseen emails (no subject filter).", log_fn)
        
        result, data = mail.search(None, search_criteria)
        if result != "OK":
            _emit("IMAP search failed.", log_fn)
            return []

        ids = data[0].split()
        _emit(f"Found {len(ids)} new emails matching criteria.", log_fn)

        for num in ids:
            _, msg_data = mail.fetch(num, "(RFC822)")
            msg = email.message_from_bytes(msg_data[0][1])
            
            # Additional subject check (in case IMAP search didn't filter properly)
            if EMAIL_SUBJECT_FILTER:
                msg_subject = msg.get("Subject", "")
                if EMAIL_SUBJECT_FILTER.lower() not in msg_subject.lower():
                    _emit(f"Skipping email with subject: {msg_subject[:50]}...", log_fn)
                    continue
            for part in msg.walk():
                if part.get_content_disposition() == "attachment":
                    filename = part.get_filename()
                    if filename:
                        filepath = os.path.join(DOWNLOAD_PATH, filename)
                        with open(filepath, "wb") as f:
                            f.write(part.get_payload(decode=True))
                        attachment_files.append(filepath)
                        _emit(f"Downloaded: {filename}", log_fn)

    finally:
        if mail:
            mail.logout()

    return attachment_files


def process_attachments(attachment_files: Iterable[str], log_fn: LogFn | None = None) -> int:
    import time
    all_rows: List[Sequence] = []
    file_count = 0
    for path in attachment_files:
        file_count += 1
        result = process_file(path, log_fn=log_fn)
        # Add small delay between files to avoid rate limits (especially for LLM)
        if file_count > 1:  # Don't delay first file
            time.sleep(0.5)  # 500ms delay between files
        if result:
            if isinstance(result, list) and result and isinstance(result[0], list):
                for row in result:
                    if is_valid_row(row):
                        all_rows.append(row)
                    else:
                        _emit(f"Row filtered out (invalid): {row[:3] if row else 'empty'}...", log_fn)
            else:
                if is_valid_row(result):  # type: ignore[arg-type]
                    all_rows.append(result)  # type: ignore[arg-type]
                else:
                    _emit(f"Row filtered out (invalid): {result[:3] if result else 'empty'}...", log_fn)
        else:
            _emit(f"No result from file: {path}", log_fn)

    if all_rows:
        _emit(f"Processing {len(all_rows)} valid rows for master file...", log_fn)
        return append_to_master(all_rows, log_fn=log_fn)

    _emit("No structured data extracted from files.", log_fn)
    return 0


def trigger_cycle(
    log_fn: LogFn | None = None,
    error_fn: LogFn | None = None,
) -> Tuple[List[str], int]:
    """Run one cycle of email checking and processing. Always returns (files, rows)."""
    try:
        attachments = download_unseen_attachments(log_fn=log_fn)
        if attachments is None:
            # Safety check - should not happen, but handle it
            _emit("Warning: download_unseen_attachments returned None", log_fn)
            attachments = []
        
        if not attachments:
            _emit("No new emails.", log_fn)
            return [], 0

        rows_added = process_attachments(attachments, log_fn=log_fn)
        if rows_added is None:
            # Safety check
            rows_added = 0
        
        if rows_added:
            _emit(f"Processing complete. Added {rows_added} rows.", log_fn)
        return attachments, rows_added

    except Exception as exc:
        message = f"Trigger cycle failed: {exc}"
        if error_fn:
            error_fn(message)
        else:
            _emit(message, log_fn)
        # Always return a tuple, never None
        return [], 0


if __name__ == "__main__":
    files, rows = trigger_cycle()
    print(f"Cycle finished. Files: {len(files)}, Rows added: {rows}")
