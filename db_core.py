from __future__ import annotations

import json
import os
import sqlite3
import sys
from pathlib import Path
from typing import Any

APP_VERSION = "v1.2"
DEFAULT_DB_NAME = "me.db"
DEFAULT_DATA_DB_NAME = "data.db"


def get_app_root() -> Path:
    """Liefert den Programmordner (funktioniert als .py und als PyInstaller --onefile .exe)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def get_bootstrap_path() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA")
    base = Path(local_app_data) if local_app_data else get_app_root()
    cfg_dir = base / "DokuDings"
    cfg_dir.mkdir(parents=True, exist_ok=True)
    return cfg_dir / "bootstrap.json"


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
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


def resolve_default_dirs() -> tuple[Path, Path]:
    """Liefert (data_dir, images_dir) eine Ebene unter dem Programmordner."""
    root = get_app_root()
    data_dir = root / "data"
    images_dir = root / "images"
    data_dir.mkdir(parents=True, exist_ok=True)
    images_dir.mkdir(parents=True, exist_ok=True)
    return data_dir, images_dir


def resolve_me_db_path() -> Path:
    """1:1-Pfadlogik mit Fallback auf <app_root>/data/me.db."""
    data_dir, _ = resolve_default_dirs()
    cfg = load_bootstrap()
    saved = cfg.get("me_db_path")
    if saved:
        candidate = Path(saved)
        if candidate.exists():
            return candidate
    return data_dir / DEFAULT_DB_NAME


def is_in_app_tree(db_path: str | Path) -> bool:
    """Prüft, ob die DB im selben Verzeichnis (oder Unterordner) der EXE liegt."""
    try:
        root = get_app_root().resolve()
        target = Path(db_path).resolve()
        return root in target.parents or target.parent == root
    except Exception:
        return False


def connect_sqlite(db_path: str | Path) -> sqlite3.Connection:
    """Erstellt eine eigene SQLite-Verbindung (immer pro Thread nutzen!)."""
    path = Path(db_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(path), timeout=15.0)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def init_me_db(db_path: str | Path) -> None:
    conn = connect_sqlite(db_path)
    try:
        with conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS meta (
                    key TEXT PRIMARY KEY,
                    value TEXT
                )
                """
            )
            conn.execute(
                "INSERT OR REPLACE INTO meta (key, value) VALUES (?, ?)",
                ("app_version", APP_VERSION),
            )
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
    finally:
        conn.close()


def init_data_db(db_path: str | Path) -> None:
    conn = connect_sqlite(db_path)
    try:
        with conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS kunden (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    extern_key TEXT UNIQUE,
                    firma TEXT DEFAULT '',
                    person TEXT DEFAULT '',
                    zusatz TEXT DEFAULT '',
                    strasse TEXT DEFAULT '',
                    plz TEXT DEFAULT '',
                    ort TEXT DEFAULT '',
                    email TEXT DEFAULT '',
                    region TEXT DEFAULT '',
                    kategorie TEXT DEFAULT '',
                    prioritaet TEXT DEFAULT '',
                    sendung_aktiv INTEGER DEFAULT 1,
                    alter_preis REAL,
                    steigerung_prozent REAL,
                    neuer_preis REAL,
                    differenz REAL,
                    hinweis TEXT DEFAULT '',
                    aktualisiert_am TEXT DEFAULT (datetime('now', 'localtime'))
                )
                """
            )
    finally:
        conn.close()