"""Data normalization utilities for handling variations in extracted text."""

from __future__ import annotations

import re
from datetime import datetime
from typing import Dict, List, Optional

try:
    from rapidfuzz import fuzz, process
except ImportError:
    fuzz = None
    process = None


MONTH_VARIANTS: Dict[str, List[str]] = {
    "January": ["january", "jan", "jan'25", "jan 25", "january 25", "january'25"],
    "February": ["february", "feb", "feb'25", "feb 25", "february 25", "february'25"],
    "March": ["march", "mar", "mar'25", "mar 25", "march 25", "march'25"],
    "April": ["april", "apr", "apr'25", "apr 25", "april 25", "april'25"],
    "May": ["may", "may'25", "may 25", "may 25"],
    "June": ["june", "jun", "jun'25", "jun 25", "june 25", "june'25"],
    "July": ["july", "jul", "jul'25", "jul 25", "july 25", "july'25"],
    "August": ["august", "aug", "aug'25", "aug 25", "august 25", "august'25"],
    "September": ["september", "sep", "sept", "sep'25", "sep 25", "september 25", "september'25"],
    "October": ["october", "oct", "oct'25", "oct 25", "october 25", "october'25"],
    "November": ["november", "nov", "nov'25", "nov 25", "november 25", "november'25"],
    "December": ["december", "dec", "dec'25", "dec 25", "december 25", "december'25"],
}

FY_MONTH_MAPPING: Dict[str, str] = {
    "FY 2024": "June 2024",
    "FY2024": "June 2024",
    "FY 24": "June 2024",
    "FY24": "June 2024",
    "FY 2025": "June 2025",
    "FY2025": "June 2025",
    "FY 25": "June 2025",
    "FY25": "June 2025",
    "FY 2026": "June 2026",
    "FY2026": "June 2026",
    "FY 26": "June 2026",
    "FY26": "June 2026",
    "FY 2023": "June 2023",
    "FY2023": "June 2023",
    "FY 23": "June 2023",
    "FY23": "June 2023",
}


def normalize_month(text: str) -> str:
    """Normalize month text with fuzzy matching and FY handling."""
    if not text or not text.strip():
        return ""
    
    text = text.strip()
    
    # Handle FY formats first
    for fy_pattern, normalized in FY_MONTH_MAPPING.items():
        if fy_pattern.lower() in text.lower():
            return normalized
    
    # Try exact match first (case-insensitive)
    text_lower = text.lower()
    for month, variants in MONTH_VARIANTS.items():
        if text_lower in [v.lower() for v in variants]:
            # Extract year if present
            year_match = re.search(r"['\s]?(\d{2,4})", text)
            if year_match:
                year = year_match.group(1)
                if len(year) == 2:
                    year = "20" + year
                return f"{month} {year}"
            return month
    
    # Use fuzzy matching if rapidfuzz is available
    if fuzz and process:
        choices = []
        for month, variants in MONTH_VARIANTS.items():
            choices.extend([f"{month} 2024", f"{month} 2025", f"{month} 2026"])
            choices.extend(variants)
        
        result = process.extractOne(text, choices, scorer=fuzz.WRatio, score_cutoff=75)
        if result:
            matched = result[0]
            # Extract the month name
            for month in MONTH_VARIANTS.keys():
                if month.lower() in matched.lower():
                    year_match = re.search(r"(\d{4})", matched)
                    if year_match:
                        return f"{month} {year_match.group(1)}"
                    return month
    
    # Fallback: try to extract month and year from text
    month_match = re.search(r"([A-Za-z]+)\s?['\s]?(\d{2,4})", text)
    if month_match:
        month_name = month_match.group(1).capitalize()
        year = month_match.group(2)
        if len(year) == 2:
            year = "20" + year
        
        # Validate month name
        for month in MONTH_VARIANTS.keys():
            if month.lower().startswith(month_name.lower()):
                return f"{month} {year}"
    
    return text


def fuzzy_match_month(text: str, threshold: int = 80) -> Optional[str]:
    """Fuzzy match month text against known variants."""
    if not text or not fuzz:
        return None
    
    text_lower = text.lower().strip()
    
    # Build choices list
    choices = []
    for month, variants in MONTH_VARIANTS.items():
        choices.append(month.lower())
        choices.extend([v.lower() for v in variants])
    
    result = process.extractOne(text_lower, choices, scorer=fuzz.WRatio, score_cutoff=threshold)
    if result:
        matched = result[0]
        # Find the canonical month name
        for month in MONTH_VARIANTS.keys():
            if month.lower() in matched or matched in [v.lower() for v in MONTH_VARIANTS[month]]:
                return month
    
    return None


def normalize_price(price_text: str) -> str:
    """Normalize price text, handling variations."""
    if not price_text:
        return "Data not found"
    
    # Remove common currency symbols and whitespace
    price_text = str(price_text).strip()
    
    # Handle cases like "61.530" - if it's 5+ digits, treat period as thousands separator
    # If it's 4 digits or less with period, it might be a decimal (unlikely for prices)
    if "." in price_text and len(price_text.replace(".", "").replace(",", "")) > 4:
        # Likely thousands separator (e.g., 61.530 = 61530)
        price_text = price_text.replace(".", "").replace(",", "")
    else:
        # Remove commas and periods, keep only digits
        price_text = re.sub(r"[^\d]", "", price_text)
    
    # Extract numbers
    if price_text and price_text.isdigit():
        return price_text
    
    return "Data not found"


def normalize_percentage(percent_text: str) -> str:
    """Normalize percentage text."""
    if not percent_text:
        return "Data not found"
    
    # Extract number with optional sign
    match = re.search(r"([\-+]?\d+\.?\d*)", str(percent_text))
    if match:
        return match.group(1)
    
    return "Data not found"


def is_valid_row(row: List[str]) -> bool:
    """Check if a row has meaningful data (not all empty)."""
    if not row:
        return False
    
    # Check if at least 3 non-empty fields exist
    non_empty = sum(1 for cell in row if cell and str(cell).strip())
    return non_empty >= 3


def clean_text(text: str) -> str:
    """Clean and normalize text for better matching."""
    if not text:
        return ""
    
    # Remove extra whitespace
    text = " ".join(text.split())
    
    # Normalize quotes
    text = text.replace("'", "'").replace(""", "'").replace(""", "'")
    
    # Remove special characters but keep alphanumeric, spaces, and common punctuation
    text = re.sub(r"[^\w\s\.\,\-\(\)\/]", "", text)
    
    return text.strip()


def normalize_fy_to_month(text: str) -> str:
    """Convert FY format to proper month format."""
    if not text or not text.strip():
        return text
    
    text = text.strip()
    
    # Check for FY patterns
    for fy_pattern, normalized in FY_MONTH_MAPPING.items():
        if fy_pattern.lower() in text.lower():
            return normalized
    
    return text


def fix_month_variations(text: str) -> str:
    """Fix common month variations and typos."""
    if not text or not text.strip():
        return text
    
    text = text.strip()
    text_lower = text.lower()
    
    # Handle common typos and variations
    month_fixes = {
        "over": "October",  # "Over 2025" -> "October 2025"
        "ober": "October",
        "october": "October",
        "oct": "October",
        "jan": "January",
        "feb": "February",
        "mar": "March",
        "apr": "April",
        "may": "May",
        "jun": "June",
        "jul": "July",
        "aug": "August",
        "sep": "September",
        "sept": "September",
        "nov": "November",
        "dec": "December",
    }
    
    # Check if text starts with a month variation
    for variation, month in month_fixes.items():
        if text_lower.startswith(variation):
            # Extract year if present
            year_match = re.search(r"(\d{2,4})", text)
            if year_match:
                year = year_match.group(1)
                if len(year) == 2:
                    year = "20" + year
                return f"{month} {year}"
            return month
    
    return text

