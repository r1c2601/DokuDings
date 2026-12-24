from __future__ import annotations

import datetime
import getpass
import json
import os
import socket
import sqlite3
import sys
import tempfile
import uuid
from pathlib import Path
from typing import Any

APP_NAME = "DokuDings"
APP_VERSION = "v2.1"
DEFAULT_DB_NAME = "me.db"
DEFAULT_DATA_DB_NAME = "data.db"
PORTABLE_MARKER = "portable.txt"
DEFAULT_BACKUP_KEEP = 15

KUNDEN_EXTRA_COLUMNS: dict[str, str] = {
    "extern_key": "TEXT UNIQUE",
    "firma": "TEXT DEFAULT ''",
    "person": "TEXT DEFAULT ''",
    "abteilung": "TEXT DEFAULT ''",
    "strasse": "TEXT DEFAULT ''",
    "plz": "TEXT DEFAULT ''",
    "ort": "TEXT DEFAULT ''",
    "region": "TEXT DEFAULT ''",
    "telefon": "TEXT DEFAULT ''",
    "mail": "TEXT DEFAULT ''",
    "klasse_code": "INTEGER DEFAULT 1",
    "kategorie": "TEXT DEFAULT ''",
    "sendung_aktiv": "INTEGER DEFAULT 1",
    "alter_preis": "REAL DEFAULT 0",
    "kostensteigerung_pct": "REAL DEFAULT 0",
    "steigerung_prozent": "REAL DEFAULT 0",
    "neuer_preis": "REAL DEFAULT 0",
    "differenz": "REAL DEFAULT 0",
    "hinweis": "TEXT DEFAULT ''",
}


def get_app_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def is_dir_writable(path: Path) -> bool:
    try:
        path.mkdir(parents=True, exist_ok=True)
        probe = path / ".dokudings_write_test"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink(missing_ok=True)
        return True
    except OSError:
        return False


def is_portable_mode() -> bool:
    return (get_app_root() / PORTABLE_MARKER).exists()


def enable_portable_mode(target_dir: Path | None = None) -> Path:
    root = target_dir or get_app_root()
    marker = root / PORTABLE_MARKER
    marker.write_text(
        "DokuDings Portable-Modus aktiv.\n",
        encoding="utf-8",
    )
    return marker


def get_local_state_dir() -> Path:
    if is_portable_mode():
        root = get_app_root()
        if is_dir_writable(root):
            return root
    local_app_data = os.environ.get("LOCALAPPDATA")
    base = Path(local_app_data) if local_app_data else Path.home()
    cfg_dir = base / APP_NAME
    cfg_dir.mkdir(parents=True, exist_ok=True)
    return cfg_dir


def get_bootstrap_path() -> Path:
    return get_local_state_dir() / "bootstrap.json"


def get_log_path() -> Path:
    return get_local_state_dir() / "pc.log"


def needs_first_run() -> bool:
    return not get_bootstrap_path().exists()


def load_bootstrap() -> dict[str, Any]:
    path = get_bootstrap_path()
    if path.exists():
        try:
            return json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


def save_bootstrap(data: dict[str, Any]) -> None:
    path = get_bootstrap_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


def resolve_default_dirs() -> tuple[Path, Path]:
    cfg = load_bootstrap()
    mode = cfg.get("mode", "portable" if is_portable_mode() else "standard")
    base = get_app_root() if mode == "portable" else get_local_state_dir()
    data_dir = base / "data"
    images_dir = base / "images"
    if is_dir_writable(base):
        try:
            data_dir.mkdir(parents=True, exist_ok=True)
            images_dir.mkdir(parents=True, exist_ok=True)
        except OSError:
            pass
    return data_dir, images_dir


def resolve_company_images_dir(data_db_path: Path | None) -> Path:
    if data_db_path:
        return data_db_path.parent / "company_images"
    data_dir, _ = resolve_default_dirs()
    return data_dir / "company_images"


def resolve_me_db_path() -> Path:
    cfg = load_bootstrap()
    saved = cfg.get("me_db_path")
    if saved:
        candidate = Path(saved)
        if candidate.exists() or is_dir_writable(candidate.parent):
            return candidate
    data_dir, _ = resolve_default_dirs()
    return data_dir / DEFAULT_DB_NAME


def ensure_runtime_dirs(data_db_path: Path | None = None) -> dict[str, Path]:
    state_dir = get_local_state_dir()
    data_dir, images_dir = resolve_default_dirs()
    tmp_base = Path(tempfile.gettempdir())
    preview_dir = tmp_base / "DokuDings_Preview"
    precalc_backup_dir = tmp_base / "DokuDings" / "precalc_backup"
    company_images_dir = resolve_company_images_dir(data_db_path)

    for p in (state_dir, data_dir, images_dir, preview_dir, precalc_backup_dir):
        try:
            p.mkdir(parents=True, exist_ok=True)
        except OSError:
            pass
    if is_dir_writable(company_images_dir):
        try:
            company_images_dir.mkdir(parents=True, exist_ok=True)
        except OSError:
            pass
    return {
        "state_dir": state_dir,
        "data_dir": data_dir,
        "images_dir": images_dir,
        "company_images_dir": company_images_dir,
        "preview_dir": preview_dir,
        "precalc_backup_dir": precalc_backup_dir,
    }


def detect_repair_reasons(cfg: dict[str, Any] | None = None) -> list[str]:
    data = cfg if cfg is not None else load_bootstrap()
    reasons: list[str] = []
    data_db = str(data.get("data_db_path") or "").strip()
    if data_db and not Path(data_db).exists():
        reasons.append(f"Gespeicherte data.db nicht gefunden: {data_db}")
    me_db = str(data.get("me_db_path") or "").strip()
    if me_db and not Path(me_db).exists():
        reasons.append(f"Gespeicherte me.db nicht gefunden: {me_db}")
    tpl = str(data.get("vorlage_path") or "").strip()
    if tpl and not Path(tpl).exists():
        reasons.append(f"Gespeicherte Word-Vorlage nicht gefunden: {tpl}")
    return reasons


def connect_sqlite(db_path: str | Path, read_only: bool = False) -> sqlite3.Connection:
    path = Path(db_path)
    if not read_only:
        path.parent.mkdir(parents=True, exist_ok=True)
    if read_only and path.exists():
        uri = f"file:{path.as_posix()}?mode=ro"
        conn = sqlite3.connect(uri, uri=True, timeout=15.0)
    else:
        conn = sqlite3.connect(str(path), timeout=15.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA busy_timeout = 5000;")
    return conn


def init_me_db(db_path: str | Path) -> None:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            conn.execute("CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT)")
            conn.execute("INSERT OR REPLACE INTO meta (key, value) VALUES (?, ?)", ("app_version", APP_VERSION))
            conn.execute("CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT)")
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS absender (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT DEFAULT '',
                    rolle TEXT DEFAULT '',
                    telefon TEXT DEFAULT '',
                    email TEXT DEFAULT '',
                    unterschrift_relpath TEXT DEFAULT '',
                    aktualisiert_am TEXT DEFAULT (datetime('now', 'localtime'))
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS textbausteine (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT UNIQUE NOT NULL,
                    inhalt TEXT NOT NULL DEFAULT '',
                    aktualisiert_am TEXT DEFAULT (datetime('now', 'localtime'))
                )
                """
            )
    finally:
        conn.close()


def init_data_db(db_path: str | Path) -> None:
    conn = connect_sqlite(db_path, read_only=False)
    try:
        with conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS kunden (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    extern_key TEXT UNIQUE,
                    firma TEXT DEFAULT '',
                    person TEXT DEFAULT '',
                    abteilung TEXT DEFAULT '',
                    strasse TEXT DEFAULT '',
                    plz TEXT DEFAULT '',
                    ort TEXT DEFAULT '',
                    region TEXT DEFAULT '',
                    telefon TEXT DEFAULT '',
                    mail TEXT DEFAULT '',
                    klasse_code INTEGER DEFAULT 1,
                    kategorie TEXT DEFAULT '',
                    sendung_aktiv INTEGER DEFAULT 1,
                    alter_preis REAL DEFAULT 0,
                    kostensteigerung_pct REAL DEFAULT 0,
                    steigerung_prozent REAL DEFAULT 0,
                    neuer_preis REAL DEFAULT 0,
                    differenz REAL DEFAULT 0,
                    hinweis TEXT DEFAULT '',
                    aktualisiert_am TEXT DEFAULT (datetime('now', 'localtime'))
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS groups (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT UNIQUE NOT NULL,
                    beschreibung TEXT DEFAULT ''
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS contact_groups (
                    group_id INTEGER NOT NULL,
                    contact_id INTEGER NOT NULL,
                    PRIMARY KEY (group_id, contact_id)
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS preis_historie (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    kunde_id INTEGER NOT NULL,
                    jahr INTEGER NOT NULL,
                    klasse_code INTEGER,
                    basis_preis REAL,
                    neuer_preis REAL,
                    prozent_angewendet REAL,
                    quelle TEXT DEFAULT '',
                    erstellt_am TEXT DEFAULT (datetime('now', 'localtime'))
                )
                """
            )
    finally:
        conn.close()
