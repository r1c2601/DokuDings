from __future__ import annotations

import datetime
import json
import os
import sqlite3
import sys
from pathlib import Path
from typing import Any

APP_NAME = "DokuDings"
APP_VERSION = "v2.0"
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
    """Liefert den Programmordner (funktioniert als .py und als PyInstaller --onedir/--onefile)."""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def is_dir_writable(path: Path) -> bool:
    """Prüft sicher, ob in einen Ordner geschrieben werden darf (z. B. C:\\Programme vs. USB-Stick)."""
    try:
        path.mkdir(parents=True, exist_ok=True)
        probe = path / ".dokudings_write_test"
        probe.write_text("ok", encoding="utf-8")
        probe.unlink(missing_ok=True)
        return True
    except OSError:
        return False


def is_portable_mode() -> bool:
    """Prüft, ob der portable Modus über portable.txt im Programmordner aktiviert ist."""
    return (get_app_root() / PORTABLE_MARKER).exists()


def enable_portable_mode(target_dir: Path | None = None) -> Path:
    """Erstellt den portable.txt-Marker im Ziel- bzw. Programmordner."""
    root = target_dir or get_app_root()
    marker = root / PORTABLE_MARKER
    marker.write_text(
        "DokuDings Portable-Modus aktiv.\n"
        "Einstellungen (bootstrap.json), Log (pc.log) und Standard-me.db liegen in diesem Ordner.\n",
        encoding="utf-8",
    )
    return marker


def get_local_state_dir() -> Path:
    """
    Liefert den Ordner für bootstrap.json & pc.log:
    - Portable-Modus: direkt im Programmordner
    - Standard-/Team-Modus: %LOCALAPPDATA%\\DokuDings
    """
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
    """True, wenn noch keine bootstrap.json existiert."""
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
    """
    Liefert (data_dir, images_dir).
    Wichtig: Legt Ordner nicht blind in schreibgeschützte Programmordner an.
    """
    cfg = load_bootstrap()
    mode = cfg.get("mode", "portable" if is_portable_mode() else "standard")
    if mode == "portable":
        base = get_app_root()
    else:
        base = get_local_state_dir()

    data_dir = base / "data"
    images_dir = base / "images"
    if is_dir_writable(base):
        data_dir.mkdir(parents=True, exist_ok=True)
        images_dir.mkdir(parents=True, exist_ok=True)
    return data_dir, images_dir


def resolve_company_images_dir(data_db_path: Path | None) -> Path:
    """Zentraler Ordner für Firmenlogos (company_images/ neben data.db oder im data_dir)."""
    if data_db_path:
        return data_db_path.parent / "company_images"
    data_dir, _ = resolve_default_dirs()
    return data_dir / "company_images"


def resolve_me_db_path() -> Path:
    """Liefert den Pfad zur persönlichen me.db (respektiert bootstrap.json)."""
    cfg = load_bootstrap()
    saved = cfg.get("me_db_path")
    if saved:
        candidate = Path(saved)
        if candidate.exists() or is_dir_writable(candidate.parent):
            return candidate
    data_dir, _ = resolve_default_dirs()
    return data_dir / DEFAULT_DB_NAME


def is_in_app_tree(db_path: str | Path) -> bool:
    """Prüft, ob die DB im selben Verzeichnis (oder Unterordner) der EXE liegt."""
    try:
        root = get_app_root().resolve()
        target = Path(db_path).resolve()
        return root in target.parents or target.parent == root
    except Exception:
        return False


def is_network_path(path: str | Path) -> bool:
    """Einfache Heuristik für SMB-/UNC-Pfade (für sicheren Journal-Modus)."""
    s = str(path)
    return s.startswith("\\\\") or s.startswith("//")


def connect_sqlite(db_path: str | Path, read_only: bool = False) -> sqlite3.Connection:
    """Erstellt eine thread-eigene SQLite-Verbindung mit abgestimmten Performance-PRAGMAs."""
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
    conn.execute("PRAGMA temp_store = MEMORY;")
    conn.execute("PRAGMA cache_size = -8000;")

    if read_only:
        try:
            conn.execute("PRAGMA query_only = ON;")
        except Exception:
            pass
    else:
        # WAL nur lokal; auf SMB-Shares lieber DELETE (verhindert Lock-/Corrupt-Probleme)
        journal = "DELETE" if is_network_path(path) else "WAL"
        try:
            conn.execute(f"PRAGMA journal_mode = {journal};")
        except Exception:
            pass
    return conn


def backup_sqlite_db(
    source_db: Path,
    backup_dir: Path | None = None,
    keep_last: int = DEFAULT_BACKUP_KEEP,
) -> Path:
    """Erstellt ein konsistentes SQLite-Backup via conn.backup() inkl. Rotation."""
    if not source_db.exists():
        raise FileNotFoundError(f"Datenbank nicht gefunden: {source_db}")
    target_dir = backup_dir or (source_db.parent / "backups")
    target_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.datetime.now().strftime("%Y-%m-%d_%H%M%S")
    dest_path = target_dir / f"{source_db.stem}_backup_{ts}.db"

    src_conn = connect_sqlite(source_db, read_only=True)
    dst_conn = sqlite3.connect(str(dest_path))
    try:
        src_conn.backup(dst_conn)
    finally:
        dst_conn.close()
        src_conn.close()

    # Rotation: nur die letzten keep_last Backups dieser DB behalten
    backups = sorted(
        target_dir.glob(f"{source_db.stem}_backup_*.db"),
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    for old in backups[keep_last:]:
        try:
            old.unlink()
        except OSError:
            pass

    return dest_path


def init_me_db(db_path: str | Path) -> None:
    conn = connect_sqlite(db_path, read_only=False)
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
                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT
                )
                """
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
                    zusatz TEXT DEFAULT '',
                    strasse TEXT DEFAULT '',
                    plz TEXT DEFAULT '',
                    ort TEXT DEFAULT '',
                    region TEXT DEFAULT '',
                    telefon TEXT DEFAULT '',
                    mail TEXT DEFAULT '',
                    email TEXT DEFAULT '',
                    klasse_code INTEGER DEFAULT 1,
                    kategorie TEXT DEFAULT '',
                    prioritaet TEXT DEFAULT '',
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
            # Fehlende Spalten bei älteren DBs sicher nachziehen
            existing = {str(r["name"]) for r in conn.execute("PRAGMA table_info(kunden)").fetchall()}
            for col, col_def in KUNDEN_EXTRA_COLUMNS.items():
                if col not in existing:
                    base_def = col_def.replace(" UNIQUE", "")
                    conn.execute(f"ALTER TABLE kunden ADD COLUMN {col} {base_def}")

            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS preis_klassen (
                    code INTEGER PRIMARY KEY,
                    bezeichnung TEXT DEFAULT '',
                    weitergabe_quote REAL DEFAULT 1.0,
                    max_steigerung_pct REAL,
                    beschreibung TEXT DEFAULT ''
                )
                """
            )
            for code in range(1, 6):
                conn.execute(
                    "INSERT OR IGNORE INTO preis_klassen (code, bezeichnung, weitergabe_quote) VALUES (?, ?, ?)",
                    (code, f"Klasse {code}", 1.0),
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
                    erstellt_am TEXT DEFAULT (datetime('now', 'localtime')),
                    FOREIGN KEY(kunde_id) REFERENCES kunden(id) ON DELETE CASCADE
                )
                """
            )

            # Dynamische Empfänger-Gruppen (n:m mit CASCADE)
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
                    PRIMARY KEY (group_id, contact_id),
                    FOREIGN KEY(group_id) REFERENCES groups(id) ON DELETE CASCADE,
                    FOREIGN KEY(contact_id) REFERENCES kunden(id) ON DELETE CASCADE
                )
                """
            )

            # Absender- / Fußzeilen-Profile (Punkt 13)
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS absender_profile (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    profilname TEXT UNIQUE NOT NULL,
                    absenderzeile TEXT DEFAULT '',
                    fuss_links TEXT DEFAULT '',
                    fuss_mitte TEXT DEFAULT '',
                    fuss_rechts TEXT DEFAULT '',
                    logo_dateiname TEXT DEFAULT '',
                    aktualisiert_am TEXT DEFAULT (datetime('now', 'localtime'))
                )
                """
            )

            # Team-Textbausteine (Punkt 11)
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

            # Dynamische Platzhalter (Punkt 1)
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS placeholders (
                    code TEXT PRIMARY KEY,
                    label TEXT DEFAULT '',
                    sort_order INTEGER DEFAULT 100
                )
                """
            )

            # Indizes für schnelle Filter/Suche (Punkt 12)
            conn.execute("CREATE INDEX IF NOT EXISTS idx_kunden_firma ON kunden(firma)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_kunden_mail ON kunden(mail)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_contact_groups_contact ON contact_groups(contact_id)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_groups_name ON groups(name)")
    finally:
        conn.close()
