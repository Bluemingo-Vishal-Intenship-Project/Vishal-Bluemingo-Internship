"""Desktop UI for controlling the email trigger system."""

from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk

from trigger_controller import TriggerController, get_controller
from settings_window import SettingsWindow


class TriggerApp(tk.Tk):
    def __init__(self, controller: TriggerController | None = None) -> None:
        super().__init__()
        self.title("Email Trigger Controller")
        self.geometry("900x600")
        self.resizable(True, True)

        self.controller = controller or get_controller()
        self._build_ui()
        self._schedule_updates()
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ------------------------------------------------------------------ #
    # UI construction
    # ------------------------------------------------------------------ #
    def _build_ui(self) -> None:
        # controls
        controls_frame = ttk.Frame(self, padding=10)
        controls_frame.pack(fill=tk.X)

        self.start_button = ttk.Button(
            controls_frame, text="Start Trigger", command=self._start_trigger
        )
        self.start_button.pack(side=tk.LEFT, padx=5)

        self.stop_button = ttk.Button(
            controls_frame, text="Stop Trigger", command=self._stop_trigger, state=tk.DISABLED
        )
        self.stop_button.pack(side=tk.LEFT, padx=5)

        status_frame = ttk.Frame(controls_frame)
        status_frame.pack(side=tk.LEFT, padx=15)

        ttk.Label(status_frame, text="Status:").pack(side=tk.LEFT)
        self.status_indicator = tk.Canvas(status_frame, width=20, height=20, highlightthickness=0)
        self.status_indicator.pack(side=tk.LEFT, padx=5)
        self.status_text = ttk.Label(status_frame, text="Stopped")
        self.status_text.pack(side=tk.LEFT)
        self.countdown_var = tk.StringVar(value="")
        ttk.Label(status_frame, textvariable=self.countdown_var).pack(side=tk.LEFT, padx=10)
        
        # Settings button (only enabled when trigger is off)
        self.settings_button = ttk.Button(
            controls_frame, text="⚙ Settings", command=self._open_settings, state=tk.NORMAL
        )
        self.settings_button.pack(side=tk.RIGHT, padx=5)

        # log + errors
        panes = ttk.PanedWindow(self, orient=tk.VERTICAL)
        panes.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)

        top_pane = ttk.Frame(panes)
        panes.add(top_pane, weight=3)

        log_frame = ttk.LabelFrame(top_pane, text="Live Log", padding=5)
        log_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        self.log_text = tk.Text(log_frame, height=15, state=tk.DISABLED, wrap=tk.WORD)
        self.log_text.pack(fill=tk.BOTH, expand=True)

        error_frame = ttk.LabelFrame(top_pane, text="Errors", padding=5)
        error_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.error_text = tk.Text(error_frame, height=15, state=tk.DISABLED, wrap=tk.WORD, fg="red")
        self.error_text.pack(fill=tk.BOTH, expand=True)

        bottom_pane = ttk.Frame(panes)
        panes.add(bottom_pane, weight=2)

        files_frame = ttk.LabelFrame(bottom_pane, text="Downloaded Files", padding=5)
        files_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 5))
        self.files_list = tk.Listbox(files_frame)
        self.files_list.pack(fill=tk.BOTH, expand=True)

        stats_frame = ttk.LabelFrame(bottom_pane, text="Session Stats", padding=10)
        stats_frame.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.rows_var = tk.StringVar(value="Rows Added: 0")
        ttk.Label(stats_frame, textvariable=self.rows_var, font=("Segoe UI", 12, "bold")).pack(
            anchor=tk.W
        )

    # ------------------------------------------------------------------ #
    # actions
    # ------------------------------------------------------------------ #
    def _start_trigger(self) -> None:
        if self.controller.start_trigger():
            self.start_button.configure(state=tk.DISABLED)
            self.stop_button.configure(state=tk.NORMAL)

    def _stop_trigger(self) -> None:
        if self.controller.stop_trigger():
            self.start_button.configure(state=tk.NORMAL)
            self.stop_button.configure(state=tk.DISABLED)

    # ------------------------------------------------------------------ #
    # periodic updates
    # ------------------------------------------------------------------ #
    def _schedule_updates(self) -> None:
        self._update_logs()
        self._update_errors()
        self._update_files()
        self._update_status()
        self.after(500, self._schedule_updates)

    def _update_logs(self) -> None:
        logs = self.controller.get_new_logs()
        if not logs:
            return
        self.log_text.configure(state=tk.NORMAL)
        for entry in logs:
            self.log_text.insert(tk.END, entry + "\n")
            self.log_text.see(tk.END)
        self.log_text.configure(state=tk.DISABLED)

    def _update_errors(self) -> None:
        errors = self.controller.get_new_errors()
        if not errors:
            return
        self.error_text.configure(state=tk.NORMAL)
        for entry in errors:
            self.error_text.insert(tk.END, entry + "\n")
            self.error_text.see(tk.END)
        self.error_text.configure(state=tk.DISABLED)

    def _update_files(self) -> None:
        files = self.controller.get_downloaded_files()
        self.files_list.delete(0, tk.END)
        for file_path in files:
            self.files_list.insert(tk.END, file_path)
        rows = self.controller.get_rows_added()
        self.rows_var.set(f"Rows Added: {rows}")

    def _update_status(self) -> None:
        running = self.controller.is_running
        color = "#2ecc71" if running else "#e74c3c"
        text = "Running" if running else "Stopped"
        self.status_indicator.delete("all")
        self.status_indicator.create_oval(2, 2, 18, 18, fill=color, outline=color)
        self.status_text.configure(text=text)
        countdown = self.controller.get_countdown()
        if running and countdown > 0:
            self.countdown_var.set(f"Next check: {countdown:02d}s")
        else:
            self.countdown_var.set("")
        
        # Enable/disable settings button based on trigger status
        if running:
            self.settings_button.configure(state=tk.DISABLED)
        else:
            self.settings_button.configure(state=tk.NORMAL)

    # ------------------------------------------------------------------ #
    # shutdown
    # ------------------------------------------------------------------ #
    def _open_settings(self) -> None:
        """Open the settings window."""
        if self.controller.is_running:
            messagebox.showwarning("Settings Unavailable", "Please stop the trigger before opening settings.")
            return
        SettingsWindow(self)
    
    def _on_close(self) -> None:
        if self.controller.is_running:
            self.controller.stop_trigger()
        self.destroy()


if __name__ == "__main__":
    app = TriggerApp()
    app.mainloop()

