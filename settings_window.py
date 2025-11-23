"""Settings window for Email Automation System."""

from __future__ import annotations

import os
import re
import tkinter as tk
from tkinter import messagebox, ttk, filedialog

try:
    import config
except ImportError:
    config = None


class SettingsWindow(tk.Toplevel):
    """Settings window for managing email credentials and subject filter."""

    def __init__(self, parent: tk.Tk) -> None:
        super().__init__(parent)
        self.title("Settings - Email Automation System")
        self.geometry("750x700")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        # Load current settings
        self._load_settings()
        
        # Build UI
        self._build_ui()

    def _load_settings(self) -> None:
        """Load current settings from config."""
        if config:
            self.current_email = getattr(config, "EMAIL_ID", "")
            self.current_password = getattr(config, "APP_PASSWORD", "")
            self.current_subject = getattr(config, "EMAIL_SUBJECT_FILTER", "")
            self.current_api_key = getattr(config, "GEMINI_API_KEY", "")
            self.current_download_path = getattr(config, "DOWNLOAD_PATH", "")
            self.current_master_file_path = getattr(config, "MASTER_FILE_PATH", "")
        else:
            self.current_email = ""
            self.current_password = ""
            self.current_subject = ""
            self.current_api_key = ""
            self.current_download_path = ""
            self.current_master_file_path = ""

    def _build_ui(self) -> None:
        """Build the settings UI."""
        # Notebook for tabs
        notebook = ttk.Notebook(self)
        notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        # Email Settings Tab
        email_frame = ttk.Frame(notebook, padding=20)
        notebook.add(email_frame, text="Email Settings")

        # Email section
        email_section = ttk.LabelFrame(email_frame, text="Email Credentials", padding=15)
        email_section.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        # Current email display
        ttk.Label(email_section, text="Current Email:", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 5))
        self.current_email_label = ttk.Label(
            email_section, text=self.current_email if self.current_email else "No email configured", 
            foreground="gray" if not self.current_email else "black"
        )
        self.current_email_label.pack(anchor=tk.W, pady=(0, 15))

        # Change email button
        change_email_btn = ttk.Button(
            email_section, text="Change Email", command=self._change_email
        )
        change_email_btn.pack(pady=10)

        # Guide section
        guide_section = ttk.LabelFrame(email_frame, text="Setup Guide", padding=15)
        guide_section.pack(fill=tk.BOTH, expand=True)

        guide_text = """How to Set Up Gmail App Password:

1. Go to your Google Account settings
   (https://myaccount.google.com/)

2. Click on "Security" in the left menu

3. Under "Signing in to Google", find "2-Step Verification"
   - If not enabled, enable it first

4. After enabling 2-Step Verification, go back to Security

5. Under "Signing in to Google", click "App passwords"

6. Select "Mail" as the app and "Other" as the device

7. Enter a name like "Email Automation" and click "Generate"

8. Copy the 16-character password (no spaces)

9. Use this password in the app (NOT your regular Gmail password)

Note: Your regular Gmail password will NOT work.
You MUST use an App Password."""

        guide_text_widget = tk.Text(
            guide_section, height=15, wrap=tk.WORD, font=("Segoe UI", 9),
            state=tk.DISABLED, bg="#f5f5f5", relief=tk.FLAT
        )
        guide_text_widget.pack(fill=tk.BOTH, expand=True)
        guide_text_widget.configure(state=tk.NORMAL)
        guide_text_widget.insert("1.0", guide_text)
        guide_text_widget.configure(state=tk.DISABLED)

        # API Key Tab
        api_frame = ttk.Frame(notebook, padding=20)
        notebook.add(api_frame, text="API Key Settings")

        # API Key section
        api_section = ttk.LabelFrame(api_frame, text="Google Gemini API Key", padding=15)
        api_section.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        ttk.Label(
            api_section, 
            text="This app uses Google Gemini for data validation and accuracy improvement.",
            font=("Segoe UI", 9)
        ).pack(anchor=tk.W, pady=(0, 10))

        # Current API key display (masked)
        ttk.Label(api_section, text="Current API Key:", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 5))
        if self.current_api_key:
            masked_key = self.current_api_key[:8] + "..." + self.current_api_key[-4:] if len(self.current_api_key) > 12 else "***"
            self.current_api_key_label = ttk.Label(
                api_section, 
                text=f"{masked_key} (configured)",
                foreground="green"
            )
        else:
            self.current_api_key_label = ttk.Label(
                api_section, 
                text="No API key configured",
                foreground="red"
            )
        self.current_api_key_label.pack(anchor=tk.W, pady=(0, 15))

        # Change API key button
        change_api_btn = ttk.Button(
            api_section, text="Change API Key", command=self._change_api_key
        )
        change_api_btn.pack(pady=10)

        # Guide section
        api_guide_section = ttk.LabelFrame(api_frame, text="Setup Guide", padding=15)
        api_guide_section.pack(fill=tk.BOTH, expand=True)

        api_guide_text = """How to Get a Free Google Gemini API Key:

1. Go to Google's API Studio:
   https://makersuite.google.com/app/apikey

2. Sign in with your Google account

3. Click "Create API Key" or "Get API Key"

4. Select "Create API key in new project" or choose existing project

5. Copy the generated API key (starts with "AIza...")

6. Paste it in the app settings

IMPORTANT NOTES:

• This app ONLY works with Google Gemini API keys
• It does NOT work with OpenAI, Anthropic, or other LLM APIs
• The free tier is generous (60 requests/minute)
• Your API key is stored locally in config.py
• Never share your API key publicly

COMPATIBILITY:

✅ Works with: Google Gemini API (all models)
   - gemini-2.0-flash
   - gemini-2.5-flash
   - gemini-pro
   - gemini-flash-latest
   - gemini-pro-latest

❌ Does NOT work with:
   - OpenAI API (ChatGPT)
   - Anthropic API (Claude)
   - Other LLM providers

The app automatically tries different Gemini models
to find the best available one for your API key."""

        api_guide_text_widget = tk.Text(
            api_guide_section, height=20, wrap=tk.WORD, font=("Segoe UI", 9),
            state=tk.DISABLED, bg="#f5f5f5", relief=tk.FLAT
        )
        api_guide_text_widget.pack(fill=tk.BOTH, expand=True)
        api_guide_text_widget.configure(state=tk.NORMAL)
        api_guide_text_widget.insert("1.0", api_guide_text)
        api_guide_text_widget.configure(state=tk.DISABLED)

        # Path Settings Tab
        path_frame = ttk.Frame(notebook, padding=20)
        notebook.add(path_frame, text="Path Settings")
        
        # Download Path section
        download_section = ttk.LabelFrame(path_frame, text="Download Folder", padding=15)
        download_section.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        ttk.Label(
            download_section, 
            text="Folder where email attachments will be downloaded:",
            font=("Segoe UI", 9)
        ).pack(anchor=tk.W, pady=(0, 10))
        
        # Current download path display
        ttk.Label(download_section, text="Current Download Path:", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 5))
        self.current_download_path_label = ttk.Label(
            download_section, 
            text=self.current_download_path if self.current_download_path else "Using default path",
            foreground="gray" if not self.current_download_path else "black",
            wraplength=600
        )
        self.current_download_path_label.pack(anchor=tk.W, pady=(0, 15))
        
        # Change download path button
        change_download_btn = ttk.Button(
            download_section, text="Change Download Path", command=self._change_download_path
        )
        change_download_btn.pack(pady=10)
        
        # Master File Path section
        master_section = ttk.LabelFrame(path_frame, text="Master Excel File", padding=15)
        master_section.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        ttk.Label(
            master_section, 
            text="Full path to the master Excel file (Combined_Data.xlsx):",
            font=("Segoe UI", 9)
        ).pack(anchor=tk.W, pady=(0, 10))
        
        # Current master file path display
        ttk.Label(master_section, text="Current Master File Path:", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 5))
        self.current_master_file_path_label = ttk.Label(
            master_section, 
            text=self.current_master_file_path if self.current_master_file_path else "Using default path",
            foreground="gray" if not self.current_master_file_path else "black",
            wraplength=600
        )
        self.current_master_file_path_label.pack(anchor=tk.W, pady=(0, 15))
        
        # Change master file path button
        change_master_btn = ttk.Button(
            master_section, text="Change Master File Path", command=self._change_master_file_path
        )
        change_master_btn.pack(pady=10)
        
        # Info section
        path_info_text = """Path Settings Information:

• Download Path: Folder where email attachments are saved
  - Must be a valid folder path
  - Folder will be created automatically if it doesn't exist
  - Example: E:\\Email_Files\\Downloaded Attachments

• Master File Path: Full path to the Excel file where data is combined
  - Must include the filename (e.g., Combined_Data.xlsx)
  - File will be created automatically if it doesn't exist
  - Example: E:\\Email_Files\\Combined_Data.xlsx

• Leave paths empty to use default locations
• Changes take effect immediately (no restart needed)
• Make sure you have write permissions to the selected paths"""

        path_info_widget = tk.Text(
            path_frame, height=12, wrap=tk.WORD, font=("Segoe UI", 9),
            state=tk.DISABLED, bg="#f5f5f5", relief=tk.FLAT
        )
        path_info_widget.pack(fill=tk.BOTH, expand=True, pady=(10, 0))
        path_info_widget.configure(state=tk.NORMAL)
        path_info_widget.insert("1.0", path_info_text)
        path_info_widget.configure(state=tk.DISABLED)

        # Subject Filter Tab
        subject_frame = ttk.Frame(notebook, padding=20)
        notebook.add(subject_frame, text="Subject Filter")

        # Subject section
        subject_section = ttk.LabelFrame(subject_frame, text="Email Subject Filter", padding=15)
        subject_section.pack(fill=tk.BOTH, expand=True, pady=(0, 10))

        ttk.Label(
            subject_section, 
            text="The system will only process emails that match this subject.",
            font=("Segoe UI", 9)
        ).pack(anchor=tk.W, pady=(0, 10))

        # Current subject display
        ttk.Label(subject_section, text="Current Subject Filter:", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 5))
        self.current_subject_label = ttk.Label(
            subject_section, 
            text=f'"{self.current_subject}"' if self.current_subject else "No subject filter (all emails will be processed)",
            foreground="gray" if not self.current_subject else "black"
        )
        self.current_subject_label.pack(anchor=tk.W, pady=(0, 15))

        # Change subject button
        change_subject_btn = ttk.Button(
            subject_section, text="Change Subject Filter", command=self._change_subject
        )
        change_subject_btn.pack(pady=10)

        # Info section
        info_text = """Subject Filter Information:

• Leave empty to process ALL emails
• Enter a subject to process only emails matching that subject
• The filter is case-insensitive
• Partial matches are allowed (e.g., "Report" matches "Monthly Report")

Example: "Monthly Price Report" will only process emails with that exact subject."""

        info_text_widget = tk.Text(
            subject_section, height=8, wrap=tk.WORD, font=("Segoe UI", 9),
            state=tk.DISABLED, bg="#f5f5f5", relief=tk.FLAT
        )
        info_text_widget.pack(fill=tk.BOTH, expand=True, pady=(10, 0))
        info_text_widget.configure(state=tk.NORMAL)
        info_text_widget.insert("1.0", info_text)
        info_text_widget.configure(state=tk.DISABLED)

        # Close button
        close_btn = ttk.Button(self, text="Close", command=self.destroy)
        close_btn.pack(pady=10)

    def _change_email(self) -> None:
        """Open dialog to change email credentials."""
        if self.current_email:
            # Confirm deletion
            result = messagebox.askyesno(
                "Delete Current Email?",
                f"Are you sure you want to delete the current email configuration?\n\nCurrent Email: {self.current_email}\n\nThis action cannot be undone.",
                icon="warning"
            )
            if not result:
                return
            
            # Second confirmation
            result2 = messagebox.askyesno(
                "Confirm Deletion",
                "Are you absolutely sure? You will need to enter new credentials.",
                icon="warning"
            )
            if not result2:
                return

        # Open email input dialog
        dialog = EmailInputDialog(self, self.current_email, self.current_password)
        self.wait_window(dialog)

        if dialog.result:
            new_email, new_password = dialog.result
            if self._save_email_credentials(new_email, new_password):
                self.current_email = new_email
                self.current_password = new_password
                self.current_email_label.configure(
                    text=new_email, foreground="black"
                )
                messagebox.showinfo("Success", "Email credentials saved successfully!")

    def _change_api_key(self) -> None:
        """Open dialog to change API key."""
        if self.current_api_key:
            # Confirm deletion
            result = messagebox.askyesno(
                "Delete Current API Key?",
                "Are you sure you want to delete the current API key?\n\nThis will disable LLM validation until a new key is added.",
                icon="warning"
            )
            if not result:
                return
            
            # Second confirmation
            result2 = messagebox.askyesno(
                "Confirm Deletion",
                "Are you absolutely sure? LLM features will be disabled.",
                icon="warning"
            )
            if not result2:
                return

        # Open API key input dialog
        dialog = APIKeyInputDialog(self, self.current_api_key)
        self.wait_window(dialog)

        if dialog.result is not None:
            new_api_key = dialog.result
            if self._save_api_key(new_api_key):
                self.current_api_key = new_api_key
                if new_api_key:
                    masked_key = new_api_key[:8] + "..." + new_api_key[-4:] if len(new_api_key) > 12 else "***"
                    self.current_api_key_label.configure(
                        text=f"{masked_key} (configured)", foreground="green"
                    )
                else:
                    self.current_api_key_label.configure(
                        text="No API key configured", foreground="red"
                    )
                messagebox.showinfo("Success", "API key saved successfully!")

    def _change_download_path(self) -> None:
        """Open dialog to change download path."""
        # Open folder selection dialog
        initial_dir = self.current_download_path if self.current_download_path and os.path.isdir(self.current_download_path) else os.path.expanduser("~")
        folder_path = filedialog.askdirectory(
            title="Select Download Folder",
            initialdir=initial_dir
        )
        
        if folder_path:
            if self._save_download_path(folder_path):
                self.current_download_path = folder_path
                self.current_download_path_label.configure(
                    text=folder_path, foreground="black"
                )
                messagebox.showinfo("Success", f"Download path saved successfully!\n\n{folder_path}")
        elif self.current_download_path:
            # User cancelled, but ask if they want to reset to default
            result = messagebox.askyesno(
                "Reset to Default?",
                "Do you want to reset the download path to default?\n\nThis will clear the custom path.",
                icon="question"
            )
            if result:
                if self._save_download_path(""):
                    self.current_download_path = ""
                    self.current_download_path_label.configure(
                        text="Using default path", foreground="gray"
                    )
                    messagebox.showinfo("Success", "Download path reset to default!")

    def _change_master_file_path(self) -> None:
        """Open dialog to change master file path."""
        # Open file save dialog
        initial_dir = os.path.dirname(self.current_master_file_path) if self.current_master_file_path and os.path.isfile(self.current_master_file_path) else os.path.expanduser("~")
        initial_file = os.path.basename(self.current_master_file_path) if self.current_master_file_path else "Combined_Data.xlsx"
        
        file_path = filedialog.asksaveasfilename(
            title="Select Master Excel File Location",
            initialdir=initial_dir,
            initialfile=initial_file,
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        
        if file_path:
            if self._save_master_file_path(file_path):
                self.current_master_file_path = file_path
                self.current_master_file_path_label.configure(
                    text=file_path, foreground="black"
                )
                messagebox.showinfo("Success", f"Master file path saved successfully!\n\n{file_path}")
        elif self.current_master_file_path:
            # User cancelled, but ask if they want to reset to default
            result = messagebox.askyesno(
                "Reset to Default?",
                "Do you want to reset the master file path to default?\n\nThis will clear the custom path.",
                icon="question"
            )
            if result:
                if self._save_master_file_path(""):
                    self.current_master_file_path = ""
                    self.current_master_file_path_label.configure(
                        text="Using default path", foreground="gray"
                    )
                    messagebox.showinfo("Success", "Master file path reset to default!")

    def _change_subject(self) -> None:
        """Open dialog to change subject filter."""
        if self.current_subject:
            # Confirm deletion
            result = messagebox.askyesno(
                "Delete Current Subject Filter?",
                f"Are you sure you want to delete the current subject filter?\n\nCurrent Subject: \"{self.current_subject}\"",
                icon="warning"
            )
            if not result:
                return

        # Open subject input dialog
        dialog = SubjectInputDialog(self, self.current_subject)
        self.wait_window(dialog)

        if dialog.result is not None:
            new_subject = dialog.result
            if self._save_subject_filter(new_subject):
                self.current_subject = new_subject
                display_text = f'"{new_subject}"' if new_subject else "No subject filter (all emails will be processed)"
                self.current_subject_label.configure(
                    text=display_text, 
                    foreground="black" if new_subject else "gray"
                )
                messagebox.showinfo("Success", "Subject filter saved successfully!")

    def _save_email_credentials(self, email: str, password: str) -> bool:
        """Save email credentials to config.py."""
        if not email or not password:
            messagebox.showerror("Error", "Email and password cannot be empty.")
            return False

        # Validate email format
        email_pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
        if not re.match(email_pattern, email):
            messagebox.showerror("Error", "Invalid email format. Please enter a valid email address.")
            return False

        # Validate password (app passwords are usually 16 characters, but allow any non-empty)
        if len(password) < 8:
            result = messagebox.askyesno(
                "Warning",
                "Password seems too short. Gmail App Passwords are usually 16 characters.\n\nDo you want to continue anyway?",
                icon="warning"
            )
            if not result:
                return False

        try:
            # Read config file
            config_path = "config.py"
            with open(config_path, "r", encoding="utf-8") as f:
                content = f.read()

            # Update EMAIL_ID
            email_pattern = r'EMAIL_ID\s*=\s*["\']([^"\']*)["\']'
            content = re.sub(email_pattern, f'EMAIL_ID = "{email}"', content)

            # Update APP_PASSWORD
            password_pattern = r'APP_PASSWORD\s*=\s*["\']([^"\']*)["\']'
            content = re.sub(password_pattern, f'APP_PASSWORD = "{password}"', content)

            # Write back to file
            with open(config_path, "w", encoding="utf-8") as f:
                f.write(content)

            # Reload config module
            if config:
                import importlib
                importlib.reload(config)

            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save credentials: {str(e)}")
            return False

    def _save_api_key(self, api_key: str) -> bool:
        """Save API key to config.py."""
        # Validate API key format (Gemini keys usually start with "AIza" and are 39 characters)
        if api_key:
            api_key = api_key.strip()
            if not api_key.startswith("AIza"):
                result = messagebox.askyesno(
                    "Warning",
                    "This doesn't look like a valid Google Gemini API key.\n\nGemini API keys usually start with 'AIza'.\n\nDo you want to continue anyway?",
                    icon="warning"
                )
                if not result:
                    return False
            
            if len(api_key) < 30:
                result = messagebox.askyesno(
                    "Warning",
                    "API key seems too short. Gemini API keys are usually 39 characters.\n\nDo you want to continue anyway?",
                    icon="warning"
                )
                if not result:
                    return False

        try:
            # Read config file
            config_path = "config.py"
            with open(config_path, "r", encoding="utf-8") as f:
                content = f.read()

            # Update GEMINI_API_KEY
            api_key_pattern = r'GEMINI_API_KEY\s*=\s*["\']([^"\']*)["\']'
            if api_key:
                content = re.sub(api_key_pattern, f'GEMINI_API_KEY = "{api_key}"', content)
            else:
                # If empty, set to empty string
                content = re.sub(api_key_pattern, 'GEMINI_API_KEY = ""', content)

            # Write back to file
            with open(config_path, "w", encoding="utf-8") as f:
                f.write(content)

            # Reload config module
            if config:
                import importlib
                importlib.reload(config)

            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save API key: {str(e)}")
            return False

    def _save_download_path(self, path: str) -> bool:
        """Save download path to config.py."""
        try:
            # Read config file
            config_path = "config.py"
            with open(config_path, "r", encoding="utf-8") as f:
                content = f.read()

            # Update DOWNLOAD_PATH (handle both raw strings r"..." and regular strings "...")
            download_pattern = r'DOWNLOAD_PATH\s*=\s*(?:r)?["\']([^"\']*)["\']'
            if path:
                # Use raw string format for Windows paths
                escaped_path = path.replace("\\", "\\\\")
                content = re.sub(download_pattern, f'DOWNLOAD_PATH = r"{escaped_path}"', content)
            else:
                # Reset to default (empty string)
                content = re.sub(download_pattern, 'DOWNLOAD_PATH = ""', content)

            # Write back to file
            with open(config_path, "w", encoding="utf-8") as f:
                f.write(content)

            # Reload config module
            if config:
                import importlib
                importlib.reload(config)

            # Create directory if it doesn't exist
            if path:
                try:
                    os.makedirs(path, exist_ok=True)
                except Exception as e:
                    messagebox.showerror("Error", f"Failed to create download folder: {str(e)}")
                    return False

            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save download path: {str(e)}")
            return False

    def _save_master_file_path(self, path: str) -> bool:
        """Save master file path to config.py."""
        try:
            # Read config file
            config_path = "config.py"
            with open(config_path, "r", encoding="utf-8") as f:
                content = f.read()

            # Update MASTER_FILE_PATH (handle both raw strings r"..." and regular strings "...")
            master_pattern = r'MASTER_FILE_PATH\s*=\s*(?:r)?["\']([^"\']*)["\']'
            if path:
                # Use raw string format for Windows paths
                escaped_path = path.replace("\\", "\\\\")
                content = re.sub(master_pattern, f'MASTER_FILE_PATH = r"{escaped_path}"', content)
            else:
                # Reset to default (empty string)
                content = re.sub(master_pattern, 'MASTER_FILE_PATH = ""', content)

            # Write back to file
            with open(config_path, "w", encoding="utf-8") as f:
                f.write(content)

            # Reload config module
            if config:
                import importlib
                importlib.reload(config)

            # Create directory if it doesn't exist
            if path:
                try:
                    os.makedirs(os.path.dirname(path), exist_ok=True)
                except Exception as e:
                    messagebox.showerror("Error", f"Failed to create master file directory: {str(e)}")
                    return False

            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save master file path: {str(e)}")
            return False

    def _save_subject_filter(self, subject: str) -> bool:
        """Save subject filter to config.py."""
        try:
            # Read config file
            config_path = "config.py"
            with open(config_path, "r", encoding="utf-8") as f:
                content = f.read()

            # Update EMAIL_SUBJECT_FILTER
            subject_pattern = r'EMAIL_SUBJECT_FILTER\s*=\s*["\']([^"\']*)["\']'
            content = re.sub(subject_pattern, f'EMAIL_SUBJECT_FILTER = "{subject}"', content)

            # Write back to file
            with open(config_path, "w", encoding="utf-8") as f:
                f.write(content)

            # Reload config module
            if config:
                import importlib
                importlib.reload(config)

            return True
        except Exception as e:
            messagebox.showerror("Error", f"Failed to save subject filter: {str(e)}")
            return False


class EmailInputDialog(tk.Toplevel):
    """Dialog for entering email credentials."""

    def __init__(self, parent: tk.Toplevel, current_email: str, current_password: str) -> None:
        super().__init__(parent)
        self.title("Enter Email Credentials")
        self.geometry("500x300")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.result = None

        # Frame
        frame = ttk.Frame(self, padding=20)
        frame.pack(fill=tk.BOTH, expand=True)

        # Email field
        ttk.Label(frame, text="Email Address:", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 5))
        self.email_entry = ttk.Entry(frame, width=50, font=("Segoe UI", 10))
        self.email_entry.pack(fill=tk.X, pady=(0, 15))
        if current_email:
            self.email_entry.insert(0, current_email)

        # Password field
        ttk.Label(frame, text="App Password (16 characters):", font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, pady=(0, 5))
        self.password_entry = ttk.Entry(frame, width=50, font=("Segoe UI", 10), show="*")
        self.password_entry.pack(fill=tk.X, pady=(0, 15))

        # Buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X)

        ttk.Button(btn_frame, text="Cancel", command=self._cancel).pack(side=tk.RIGHT, padx=(5, 0))
        ttk.Button(btn_frame, text="Save", command=self._save).pack(side=tk.RIGHT)

        # Focus on email entry
        self.email_entry.focus()

        # Bind Enter key
        self.bind("<Return>", lambda e: self._save())

    def _save(self) -> None:
        """Save and close dialog."""
        email = self.email_entry.get().strip()
        password = self.password_entry.get().strip()

        if not email:
            messagebox.showerror("Error", "Email address cannot be empty.")
            return

        if not password:
            messagebox.showerror("Error", "App password cannot be empty.")
            return

        self.result = (email, password)
        self.destroy()

    def _cancel(self) -> None:
        """Cancel and close dialog."""
        self.destroy()


class APIKeyInputDialog(tk.Toplevel):
    """Dialog for entering API key."""

    def __init__(self, parent: tk.Toplevel, current_api_key: str) -> None:
        super().__init__(parent)
        self.title("Enter Google Gemini API Key")
        self.geometry("600x250")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.result = None

        # Frame
        frame = ttk.Frame(self, padding=20)
        frame.pack(fill=tk.BOTH, expand=True)

        # Info label
        ttk.Label(
            frame, 
            text="Enter your Google Gemini API key (leave empty to disable LLM features):",
            font=("Segoe UI", 10, "bold")
        ).pack(anchor=tk.W, pady=(0, 5))

        ttk.Label(
            frame, 
            text="Get your free API key from: https://makersuite.google.com/app/apikey",
            font=("Segoe UI", 8),
            foreground="blue"
        ).pack(anchor=tk.W, pady=(0, 10))
        
        # API key field
        self.api_key_entry = ttk.Entry(frame, width=60, font=("Segoe UI", 10))
        self.api_key_entry.pack(fill=tk.X, pady=(0, 15))
        if current_api_key:
            # Show masked version
            masked = current_api_key[:8] + "..." + current_api_key[-4:] if len(current_api_key) > 12 else "***"
            self.api_key_entry.insert(0, masked)
            # Store original for comparison
            self.original_key = current_api_key
        else:
            self.original_key = ""

        # Buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X)

        ttk.Button(btn_frame, text="Cancel", command=self._cancel).pack(side=tk.RIGHT, padx=(5, 0))
        ttk.Button(btn_frame, text="Save", command=self._save).pack(side=tk.RIGHT)

        # Focus on API key entry
        self.api_key_entry.focus()
        # Select all text if it's masked
        if current_api_key:
            self.api_key_entry.select_range(0, tk.END)

        # Bind Enter key
        self.bind("<Return>", lambda e: self._save())

    def _save(self) -> None:
        """Save and close dialog."""
        api_key = self.api_key_entry.get().strip()
        
        # If user entered the masked version, keep original
        if api_key and "..." in api_key and self.original_key:
            # User didn't change it, keep original
            api_key = self.original_key
        
        self.result = api_key
        self.destroy()

    def _cancel(self) -> None:
        """Cancel and close dialog."""
        self.destroy()


class SubjectInputDialog(tk.Toplevel):
    """Dialog for entering subject filter."""

    def __init__(self, parent: tk.Toplevel, current_subject: str) -> None:
        super().__init__(parent)
        self.title("Enter Subject Filter")
        self.geometry("500x200")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        self.result = None

        # Frame
        frame = ttk.Frame(self, padding=20)
        frame.pack(fill=tk.BOTH, expand=True)

        # Subject field
        ttk.Label(
            frame, 
            text="Email Subject Filter (leave empty to process all emails):",
            font=("Segoe UI", 10, "bold")
        ).pack(anchor=tk.W, pady=(0, 5))
        
        self.subject_entry = ttk.Entry(frame, width=50, font=("Segoe UI", 10))
        self.subject_entry.pack(fill=tk.X, pady=(0, 15))
        if current_subject:
            self.subject_entry.insert(0, current_subject)

        # Buttons
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X)

        ttk.Button(btn_frame, text="Cancel", command=self._cancel).pack(side=tk.RIGHT, padx=(5, 0))
        ttk.Button(btn_frame, text="Save", command=self._save).pack(side=tk.RIGHT)

        # Focus on subject entry
        self.subject_entry.focus()

        # Bind Enter key
        self.bind("<Return>", lambda e: self._save())

    def _save(self) -> None:
        """Save and close dialog."""
        subject = self.subject_entry.get().strip()
        self.result = subject
        self.destroy()

    def _cancel(self) -> None:
        """Cancel and close dialog."""
        self.destroy()

