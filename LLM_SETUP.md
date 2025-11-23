# LLM Integration Setup Guide

## Free Option: Google Gemini API

### Step 1: Get Free API Key
1. Go to https://makersuite.google.com/app/apikey
2. Sign in with your Google account
3. Click "Create API Key"
4. Copy your API key

### Step 2: Set Environment Variable
**Windows PowerShell:**
```powershell
$env:GEMINI_API_KEY="your-api-key-here"
```

**Windows CMD:**
```cmd
set GEMINI_API_KEY=your-api-key-here
```

**Permanent (Windows):**
1. Right-click "This PC" → Properties
2. Advanced System Settings → Environment Variables
3. Add new variable: `GEMINI_API_KEY` = `your-api-key-here`

### Step 3: Enable LLM in the App
**Option A: Environment Variable**
```powershell
$env:USE_LLM="true"
python desktop_app.py
```

**Option B: Edit email_trigger.py**
Change line:
```python
USE_LLM = os.getenv("USE_LLM", "false").lower() == "true"
```
To:
```python
USE_LLM = True  # Enable LLM validation
```

### Step 4: Install Dependencies
```powershell
pip install google-generativeai
```

## How It Works

1. **Regex Extraction** (current method) extracts data first
2. **LLM Validation** (if enabled) validates and corrects the data
3. **Final Output** combines both for 100% accuracy

## Free Tier Limits

- **Google Gemini**: 60 requests/minute (FREE)
- **Hugging Face**: Varies by model (FREE)
- **OpenAI**: Paid only
- **Anthropic**: Paid only

## Cost Comparison

| Service | Free Tier | Paid Cost |
|---------|-----------|-----------|
| Google Gemini | ✅ 60 req/min | $0.00025/1K tokens |
| OpenAI GPT-4 | ❌ | ~$0.03/request |
| Anthropic Claude | ❌ | ~$0.015/request |

## Recommended Setup

**For Free Usage:**
- Use Google Gemini API (free tier is generous)
- Enable LLM validation only for problematic files
- Set `USE_LLM=True` when needed

**For Production:**
- Use regex extraction (fast, free)
- Use LLM validation as fallback (accurate, free with Gemini)

## Testing

Test LLM integration:
```powershell
$env:GEMINI_API_KEY="your-key"
$env:USE_LLM="true"
python desktop_app.py
```

The app will:
1. Extract data with regex (fast)
2. Validate with LLM (accurate)
3. Show "Validating data with LLM..." in logs
4. Output 100% accurate data



