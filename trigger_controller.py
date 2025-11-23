"""Controller for running the email trigger loop in a background thread."""

from __future__ import annotations

import threading
from collections import deque
from datetime import datetime
from queue import Empty, Queue
from typing import List, Sequence

from email_trigger import CHECK_INTERVAL, trigger_cycle


class TriggerController:
    """Manage the email trigger loop inside a background thread."""

    def __init__(self, interval: int | None = None, max_items: int = 200) -> None:
        self.interval = interval or CHECK_INTERVAL
        self._stop_event = threading.Event()
        self._thread: threading.Thread | None = None
        self._log_queue: Queue[str] = Queue()
        self._error_queue: Queue[str] = Queue()
        self._downloads = deque(maxlen=max_items)
        self._rows_added = 0
        self._countdown = 0
        self._lock = threading.Lock()

    # --------------------------------------------------------------------- #
    # public api
    # --------------------------------------------------------------------- #
    def start_trigger(self) -> bool:
        if self.is_running:
            return False

        self._stop_event.clear()
        with self._lock:
            self._countdown = 0
        self._thread = threading.Thread(target=self._run_loop, daemon=True)
        self._thread.start()
        self._emit_log("Trigger started.")
        return True

    def stop_trigger(self) -> bool:
        if not self.is_running:
            return False

        self._stop_event.set()
        if self._thread:
            self._thread.join(timeout=self.interval + 5)
        with self._lock:
            self._countdown = 0
        self._emit_log("Trigger stopped.")
        return True

    @property
    def is_running(self) -> bool:
        return self._thread is not None and self._thread.is_alive()

    def get_new_logs(self) -> List[str]:
        return self._drain_queue(self._log_queue)

    def get_new_errors(self) -> List[str]:
        return self._drain_queue(self._error_queue)

    def get_downloaded_files(self) -> List[str]:
        with self._lock:
            return list(self._downloads)

    def get_rows_added(self) -> int:
        with self._lock:
            return self._rows_added

    def get_countdown(self) -> int:
        with self._lock:
            return self._countdown

    # --------------------------------------------------------------------- #
    # internal helpers
    # --------------------------------------------------------------------- #
    def _run_loop(self) -> None:
        while not self._stop_event.is_set():
            files: Sequence[str] = []
            rows = 0
            try:
                files, rows = trigger_cycle(
                    log_fn=self._emit_log,
                    error_fn=self._emit_error,
                )
            except Exception as exc:  # pragma: no cover - defensive
                self._emit_error(f"Unhandled trigger error: {exc}")

            if files:
                with self._lock:
                    self._downloads.extend(files)
            if rows:
                with self._lock:
                    self._rows_added += rows

            self._countdown_until_next_cycle()

    def _countdown_until_next_cycle(self) -> None:
        if self.interval <= 0:
            return

        for remaining in range(self.interval, 0, -1):
            if self._stop_event.is_set():
                break
            with self._lock:
                self._countdown = remaining
            if self._stop_event.wait(1):
                break
        with self._lock:
            self._countdown = 0

    def _emit_log(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self._log_queue.put(f"[{timestamp}] {message}")

    def _emit_error(self, message: str) -> None:
        timestamp = datetime.now().strftime("%H:%M:%S")
        self._error_queue.put(f"[{timestamp}] {message}")

    @staticmethod
    def _drain_queue(queue: Queue[str]) -> List[str]:
        items: List[str] = []
        while True:
            try:
                items.append(queue.get_nowait())
            except Empty:
                break
        return items


def get_controller() -> TriggerController:
    """Convenience factory."""
    return TriggerController()

