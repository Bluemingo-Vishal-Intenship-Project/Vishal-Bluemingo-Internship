"""Configuration file for Email Automation System.

Copy this file to config.py and fill in your credentials.
"""

# Gemini API Configuration
# Get your free API key from: https://makersuite.google.com/app/apikey
GEMINI_API_KEY = ""

# Enable LLM validation (True/False)
# Set to True to use LLM for data validation and accuracy improvement
USE_LLM = True

# Email Configuration
# These can be changed through the Settings UI in the desktop app
EMAIL_ID = ""
APP_PASSWORD = ""

# Email Subject Filter
# Only emails with this subject will be processed
# Leave empty ("") to process all emails
# This can be changed through the Settings UI in the desktop app
EMAIL_SUBJECT_FILTER = ""

# File Paths Configuration
# These can be changed through the Settings UI in the desktop app
# DOWNLOAD_PATH: Folder where email attachments will be downloaded
# MASTER_FILE_PATH: Full path to the master Excel file (Combined_Data.xlsx)
# Leave empty ("") to use default paths
DOWNLOAD_PATH = ""
MASTER_FILE_PATH = ""


