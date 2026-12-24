from __future__ import annotations

import tempfile
from pathlib import Path

from db_core import detect_repair_reasons, ensure_runtime_dirs, load_bootstrap, needs_first_run


def write_boot_log(message: str) -> None:
    try:
        target = Path(tempfile.gettempdir()) / "dokudings_boot.log"
        with target.open("a", encoding="utf-8") as f:
            f.write(message + "\n")
    except OSError:
        pass


def should_run_setup_wizard() -> tuple[bool, list[str]]:
    ensure_runtime_dirs()
    if needs_first_run():
        return True, ["Erststart: noch keine bootstrap.json vorhanden."]
    cfg = load_bootstrap()
    reasons = detect_repair_reasons(cfg)
    return (len(reasons) > 0), reasons
