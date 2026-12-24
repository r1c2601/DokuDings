from __future__ import annotations

import datetime
import os
import sys
import tempfile
from pathlib import Path


def _boot_log_path() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA")
    base = Path(local_app_data) / "DokuDings" if local_app_data else Path(tempfile.gettempdir())
    return base / "boot_trace.log"


def _write_trace(msg: str) -> None:
    path = _boot_log_path()
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with path.open("a", encoding="utf-8") as fh:
            fh.write(f"[{ts}] {msg}\n")
    except OSError:
        pass


_write_trace(
    f"BOOT_HOOK frozen={getattr(sys, 'frozen', False)} "
    f"exe={sys.executable} meipass={getattr(sys, '_MEIPASS', '')}"
)
