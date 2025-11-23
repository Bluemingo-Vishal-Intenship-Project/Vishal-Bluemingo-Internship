"""LLM-based data validator for improving extraction accuracy."""

from __future__ import annotations

import json
import os
import time
from typing import Callable, Dict, List, Optional

try:
    import google.generativeai as genai
    GEMINI_AVAILABLE = True
except ImportError:
    GEMINI_AVAILABLE = False

# Rate limiting state
_last_llm_call_time = 0
_llm_min_delay = 2.0  # Minimum 2 seconds between LLM calls
_quota_exceeded = False
_quota_retry_after = 0

LogFn = Callable[[str], None]

# Get API key from environment, config file, or empty string
try:
    import config
    import importlib
    # Initial load
    GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", getattr(config, "GEMINI_API_KEY", ""))
except ImportError:
    GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "")
    config = None
    importlib = None

def _load_api_key():
    """Load API key from config, reloading the module to get latest values."""
    global GEMINI_API_KEY
    try:
        if config and importlib:
            # Reload config to get latest values
            importlib.reload(config)
            GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", getattr(config, "GEMINI_API_KEY", ""))
    except (ImportError, AttributeError):
        # Keep current value if reload fails
        pass
    return GEMINI_API_KEY


def setup_gemini(api_key: str | None = None) -> bool:
    """Setup Gemini API. Returns True if successful."""
    global GEMINI_API_KEY
    if not GEMINI_AVAILABLE:
        return False
    
    # Reload API key from config if not provided
    if api_key is None:
        GEMINI_API_KEY = _load_api_key()
        key = GEMINI_API_KEY
    else:
        key = api_key
    
    if not key:
        return False
    
    try:
        genai.configure(api_key=key)
        return True
    except Exception:
        return False


def validate_with_llm(
    raw_text: str,
    extracted_data: Dict[str, str],
    log_fn: LogFn | None = None,
) -> Dict[str, str]:
    """
    Use LLM to validate and improve extracted data.
    
    Args:
        raw_text: Original text from PDF/DOCX
        extracted_data: Currently extracted data dictionary
        log_fn: Optional logging function
    
    Returns:
        Improved data dictionary with validated/corrected values
    """
    global _last_llm_call_time, _quota_exceeded, _quota_retry_after
    
    if not GEMINI_AVAILABLE or not setup_gemini():
        if log_fn:
            log_fn("LLM validation skipped: Gemini API not available")
        return extracted_data
    
    # Check if quota was exceeded and wait if needed
    current_time = time.time()
    if _quota_exceeded and current_time < _quota_retry_after:
        wait_time = _quota_retry_after - current_time
        if log_fn:
            log_fn(f"LLM validation skipped: Quota exceeded, retry after {wait_time:.1f}s")
        return extracted_data
    
    # Rate limiting: ensure minimum delay between calls
    time_since_last_call = current_time - _last_llm_call_time
    if time_since_last_call < _llm_min_delay:
        wait_time = _llm_min_delay - time_since_last_call
        time.sleep(wait_time)
    
    _last_llm_call_time = time.time()
    _quota_exceeded = False
    
    try:
        # Try different model names - prioritize stable flash models (skip experimental to avoid quota issues)
        model_names = [
            "models/gemini-2.0-flash",  # Stable and fast
            "models/gemini-flash-latest",
            "models/gemini-2.5-flash",
            "models/gemini-2.5-pro",
            "models/gemini-pro-latest",
        ]
        model = None
        for model_name in model_names:
            try:
                model = genai.GenerativeModel(model_name)
                break
            except:
                continue
        
        if not model:
            raise Exception("No available Gemini model found")
        
        # Limit text to 2000 chars for faster processing
        text_snippet = raw_text[:2000] if len(raw_text) > 2000 else raw_text
        
        prompt = f"""You are a data extraction expert. Analyze the following text from a monthly economic report and extract accurate data for Point 10. Price section.

RAW TEXT:
{text_snippet}

CURRENTLY EXTRACTED DATA:
{json.dumps(extracted_data, indent=2)}

Please validate and correct the extracted data. For each field:
1. If the data is correct, keep it
2. If the data is missing or shows "Data not found", extract it from the raw text - the data IS present in the text
3. Pay special attention to:
   - Percentage changes (TMT/HRC/CRC Change %) - these are ALWAYS present in the text
   - Coking Coal Previous Price and Range - explicitly stated in reports
   - Steel Previous Reference Date - mentioned after "over their prices on"
4. Only return "Data not found" if the data truly doesn't exist in the text
5. Extract ALL numerical values accurately - prices, percentages, dates

Return ONLY a valid JSON object with these exact keys:
{{
    "Month": "string",
    "Steel Price Month": "string",
    "Steel Previous Month": "string",
    "Steel Price Location/Market": "string (e.g., Mumbai market)",
    "TMT Grade/Size": "string (e.g., TMT 10 mm)",
    "TMT Price (Rs/tonne)": "string (number only, no commas)",
    "HRC Grade/Size": "string (e.g., HRC 2.50 mm)",
    "HRC Price (Rs/tonne)": "string (number only, no commas)",
    "CRC Grade/Size": "string (e.g., CRC 0.63 mm)",
    "CRC Price (Rs/tonne)": "string (number only, no commas)",
    "TMT Change (%)": "string (number with optional - sign)",
    "HRC Change (%)": "string (number with optional - sign)",
    "CRC Change (%)": "string (number with optional - sign)",
    "Steel Reference Date": "string",
    "Steel Previous Reference Date": "string",
    "Iron Ore Month": "string",
    "Iron Ore Source/Specification": "string (e.g., Iron Ore Lumps, NMDC, Chattisgarh, India: 6-40 mm, Fe 65.5%)",
    "Iron Ore Current Price (Rs/tonne)": "string (number only)",
    "Iron Ore Previous Price (Rs/tonne)": "string (number only)",
    "Coking Coal Previous Month": "string",
    "Coking Coal Previous Price (US$/tonne)": "string (number only)",
    "Coking Coal Current Month": "string",
    "Coking Coal Current Price (US$/tonne)": "string (number only)",
    "Coking Coal Type/Source": "string (e.g., HCC Coking Coal f.o.b. Australia)",
    "Coking Coal Min Price 2Y (US$/tonne)": "string (number only)",
    "Coking Coal Max Price 2Y (US$/tonne)": "string (number only)"
}}

Return ONLY the JSON object, no other text."""

        # Use faster generation config for speed
        generation_config = {
            "temperature": 0.1,  # Lower temperature for more consistent results
            "max_output_tokens": 2000,  # Limit response size for faster processing
        }
        response = model.generate_content(prompt, generation_config=generation_config)
        response_text = response.text.strip()
        
        # Clean response (remove markdown code blocks if present)
        if response_text.startswith("```"):
            response_text = response_text.split("```")[1]
            if response_text.startswith("json"):
                response_text = response_text[4:]
        response_text = response_text.strip()
        
        validated_data = json.loads(response_text)
        
        # Merge with original data, keeping validated values
        improved_data = extracted_data.copy()
        for key, value in validated_data.items():
            if value and value != "Data not found" and value != "":
                improved_data[key] = str(value)
            elif key in improved_data and improved_data[key] == "Data not found":
                # Keep "Data not found" if LLM also couldn't find it
                pass
        
        if log_fn:
            log_fn("LLM validation completed successfully")
        
        return improved_data
        
    except json.JSONDecodeError as e:
        if log_fn:
            log_fn(f"LLM validation error: Invalid JSON response - {e}")
        return extracted_data
    except Exception as e:
        error_str = str(e)
        
        # Check for quota exceeded errors (429)
        if "429" in error_str or "quota" in error_str.lower() or "rate limit" in error_str.lower():
            _quota_exceeded = True
            # Try to extract retry delay from error message
            if "retry in" in error_str.lower():
                try:
                    # Extract retry delay (e.g., "retry in 13.3s")
                    import re
                    retry_match = re.search(r"retry in ([\d.]+)s", error_str.lower())
                    if retry_match:
                        retry_seconds = float(retry_match.group(1))
                        _quota_retry_after = time.time() + retry_seconds + 5  # Add 5s buffer
                except:
                    _quota_retry_after = time.time() + 60  # Default 60s wait
            
            if log_fn:
                log_fn(f"LLM validation skipped: API quota exceeded. Will retry later.")
            return extracted_data
        
        if log_fn:
            log_fn(f"LLM validation error: {e}")
        return extracted_data


def extract_with_llm_only(
    raw_text: str,
    log_fn: LogFn | None = None,
) -> Dict[str, str]:
    global _quota_exceeded, _quota_retry_after
    """
    Use LLM to extract data directly from raw text (alternative approach).
    This can be used instead of regex-based extraction.
    """
    if not GEMINI_AVAILABLE or not setup_gemini():
        if log_fn:
            log_fn("LLM extraction skipped: Gemini API not available")
        return {}
    
    try:
        # Try different model names - prioritize stable flash models (skip experimental to avoid quota issues)
        model_names = [
            "models/gemini-2.0-flash",  # Stable and fast
            "models/gemini-flash-latest",
            "models/gemini-2.5-flash",
            "models/gemini-2.5-pro",
            "models/gemini-pro-latest",
        ]
        model = None
        for model_name in model_names:
            try:
                model = genai.GenerativeModel(model_name)
                break
            except:
                continue
        
        if not model:
            raise Exception("No available Gemini model found")
        
        # Limit text to 2000 chars for faster processing
        text_snippet = raw_text[:2000] if len(raw_text) > 2000 else raw_text
        
        prompt = f"""Extract data from Point 10. Price section of a monthly economic report.

TEXT:
{text_snippet}

Extract the following information:
1. Iron Ore: month, current price, previous price
2. Coking Coal: previous month, previous price, current month, current price, min/max range
3. Steel: month, previous month, TMT/HRC/CRC prices, percentage changes, reference dates

Return ONLY a valid JSON object with these exact keys:
{{
    "Month": "string",
    "Steel Price Month": "string",
    "Steel Previous Month": "string",
    "Steel Price Location/Market": "string (e.g., Mumbai market)",
    "TMT Grade/Size": "string (e.g., TMT 10 mm)",
    "TMT Price (Rs/tonne)": "string",
    "HRC Grade/Size": "string (e.g., HRC 2.50 mm)",
    "HRC Price (Rs/tonne)": "string",
    "CRC Grade/Size": "string (e.g., CRC 0.63 mm)",
    "CRC Price (Rs/tonne)": "string",
    "TMT Change (%)": "string",
    "HRC Change (%)": "string",
    "CRC Change (%)": "string",
    "Steel Reference Date": "string",
    "Steel Previous Reference Date": "string",
    "Iron Ore Month": "string",
    "Iron Ore Source/Specification": "string (e.g., Iron Ore Lumps, NMDC, Chattisgarh, India: 6-40 mm, Fe 65.5%)",
    "Iron Ore Current Price (Rs/tonne)": "string",
    "Iron Ore Previous Price (Rs/tonne)": "string",
    "Coking Coal Previous Month": "string",
    "Coking Coal Previous Price (US$/tonne)": "string",
    "Coking Coal Current Month": "string",
    "Coking Coal Current Price (US$/tonne)": "string",
    "Coking Coal Type/Source": "string (e.g., HCC Coking Coal f.o.b. Australia)",
    "Coking Coal Min Price 2Y (US$/tonne)": "string",
    "Coking Coal Max Price 2Y (US$/tonne)": "string"
}}

Return ONLY the JSON object, no other text."""

        # Use faster generation config for speed
        generation_config = {
            "temperature": 0.1,  # Lower temperature for more consistent results
            "max_output_tokens": 2000,  # Limit response size for faster processing
        }
        response = model.generate_content(prompt, generation_config=generation_config)
        response_text = response.text.strip()
        
        # Clean response
        if response_text.startswith("```"):
            response_text = response_text.split("```")[1]
            if response_text.startswith("json"):
                response_text = response_text[4:]
        response_text = response_text.strip()
        
        extracted_data = json.loads(response_text)
        
        if log_fn:
            log_fn("LLM extraction completed successfully")
        
        return extracted_data
        
    except Exception as e:
        error_str = str(e)
        
        # Check for quota exceeded errors (429)
        if "429" in error_str or "quota" in error_str.lower() or "rate limit" in error_str.lower():
            _quota_exceeded = True
            # Try to extract retry delay from error message
            if "retry in" in error_str.lower():
                try:
                    # Extract retry delay (e.g., "retry in 13.3s")
                    import re
                    retry_match = re.search(r"retry in ([\d.]+)s", error_str.lower())
                    if retry_match:
                        retry_seconds = float(retry_match.group(1))
                        _quota_retry_after = time.time() + retry_seconds + 5  # Add 5s buffer
                except:
                    _quota_retry_after = time.time() + 60  # Default 60s wait
            
            if log_fn:
                log_fn(f"LLM extraction skipped: API quota exceeded. Will retry later.")
            return {}
        
        if log_fn:
            log_fn(f"LLM extraction error: {e}")
        return {}

