"""Shared local paths and cooperative cancellation for parser workers."""
import threading
from pathlib import Path

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
cancel_event = threading.Event()


class Cancelled(Exception):
    pass


def check_cancelled():
    if cancel_event.is_set():
        raise Cancelled("Остановлено пользователем")


def pause(seconds):
    if cancel_event.wait(seconds):
        check_cancelled()
