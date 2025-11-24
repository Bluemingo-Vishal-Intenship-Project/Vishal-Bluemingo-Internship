# Email Automation System

An automated email processing system that extracts data from email attachments (PDF, DOCX) and consolidates it into a master Excel file.

## Features

- 📧 **Automatic Email Monitoring**: Checks for new emails with attachments
- 📄 **Multi-Format Support**: Processes PDF, DOCX, and Excel files
- 🤖 **LLM Validation**: Optional Google Gemini integration for data validation
- 📊 **Excel Consolidation**: Automatically appends extracted data to master file
- 🖥️ **Desktop GUI**: User-friendly interface for monitoring and control
- ⚙️ **Configurable Settings**: Easy configuration through settings window

## Installation

### Prerequisites

- Windows 10/11 (64-bit)
- OR Python 3.11+ (if running from source)

### Option 1: Run Executable (Easiest - No Python Required!)

1. **Download the repository**
   - Clone or download ZIP from GitHub
   - Extract the files

2. **Run the executable**
   - Navigate to `dist` folder
   - Double-click `desktop_app.exe`
   - **That's it!** No Python installation needed!

3. **Configure (first time)**
   - Click "⚙ Settings" in the app
   - Add your email credentials
   - Add API key (optional)
   - Configure file paths (optional)

### Option 2: Run from Source (For Developers)

1. **Clone the repository**
   ```bash
   git clone https://github.com/Bluemingo-Vishal-Intenship-Project/Vishal-Bluemingo-Internship.git
   cd Vishal-Bluemingo-Internship
   ```

2. **Install dependencies**
   ```bash
   pip install -r requirements.txt
   ```

3. **Configure the application**
   - Copy `config.example.py` to `config.py`
   - Edit `config.py` with your credentials:
     - Gmail email and app password
     - Google Gemini API key (optional, for LLM validation)
     - File paths (optional, uses defaults if empty)

4. **Run the application**
   ```bash
   python desktop_app.py
   ```

## Configuration

### Email Setup

1. Enable 2-Step Verification on your Google Account
2. Generate an App Password:
   - Go to Google Account → Security → App passwords
   - Select "Mail" and "Other"
   - Copy the 16-character password
3. Enter your email and app password in `config.py` or through Settings UI

### LLM Setup (Optional)

1. Get a free Google Gemini API key from [Google's API Studio](https://makersuite.google.com/app/apikey)
2. Add the API key in `config.py` or through Settings UI
3. Set `USE_LLM = True` to enable LLM validation

See [LLM_SETUP.md](LLM_SETUP.md) for detailed instructions.

## Usage

1. **Start the application**: Run `desktop_app.py` or double-click `desktop_app.exe`
2. **Configure settings**: Click "⚙ Settings" to configure email, API keys, and paths
3. **Start monitoring**: Click "Start Trigger" to begin checking emails
4. **Monitor progress**: Watch the live log for processing updates
5. **View results**: Check the master Excel file for extracted data

## Building Executable

To create a standalone executable:

```bash
pyinstaller desktop_app.spec --clean --noconfirm
```

The executable will be in the `dist` folder.

## Project Structure

```
email automation system/
├── desktop_app.py          # Main GUI application
├── email_trigger.py         # Core email processing logic
├── data_normalizer.py       # Data normalization utilities
├── llm_validator.py         # LLM validation functions
├── trigger_controller.py    # Background thread controller
├── settings_window.py       # Settings UI
├── config.py                # Configuration (not in repo, use config.example.py)
├── config.example.py        # Configuration template
├── requirements.txt         # Python dependencies
└── README.md                # This file
```

## Features in Detail

### Email Processing
- Monitors Gmail inbox for new emails
- Filters by subject (optional)
- Downloads attachments automatically
- Processes PDF, DOCX, Excel files

### Data Extraction
- Extracts structured data from documents
- Handles multiple document formats
- Normalizes dates, prices, percentages
- Cross-column validation

### LLM Integration
- Optional Google Gemini API integration
- Validates extracted data
- Fills missing fields
- Improves accuracy

### Excel Management
- Preserves formatting
- Prevents duplicates
- Appends new data
- Maintains data integrity

## Requirements

See `requirements.txt` for full list. Main dependencies:
- pandas
- openpyxl
- pdfplumber
- python-docx
- google-generativeai (optional)
- rapidfuzz

## Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Submit a pull request

## License

This project is part of the Bluemingo-Vishal Internship Project.

## Support

For issues or questions, please open an issue on GitHub.

## Acknowledgments

- Built for Ministry of Steel price data extraction
- Uses Google Gemini API for data validation
- Built with Python and Tkinter


