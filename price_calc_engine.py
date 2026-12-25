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

DEFAULT_LOCK_TTL_SECONDS = 90
DEFAULT_LOCK_HEARTBEAT_SECONDS = 25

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


class DatabaseLockConflictError(RuntimeError):
    """Wird geworfen, wenn data.db bereits durch eine andere Sitzung gesperrt ist."""

    def __init__(self, message: str, holder: dict[str, Any] | None = None) -> None:
        super().__init__(message)
        self.holder = holder or {}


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
        "DokuDings Portable-Modus aktiv.\n"
        "Einstellungen (bootstrap.json), Log (pc.log) und Standard-me.db liegen in diesem Ordner.\n",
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


def is_in_app_tree(db_path: str | Path) -> bool:
    try:
        root = get_app_root().resolve()
        target = Path(db_path).resolve()
        return root in target.parents or target.parent == root
    except Exception:
        return False


def is_network_path(path: str | Path) -> bool:
    s = str(path)
    return s.startswith("\\\\") or s.startswith("//")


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
    conn.execute("PRAGMA temp_store = MEMORY;")
    conn.execute("PRAGMA cache_size = -8000;")

    if read_only:
        try:
            conn.execute("PRAGMA query_only = ON;")
        except Exception:
            pass
    else:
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


def init_data_db_locks(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS write_lock (
            lock_name TEXT PRIMARY KEY,
            holder_token TEXT NOT NULL,
            holder_user TEXT NOT NULL,
            holder_host TEXT NOT NULL,
            holder_pid INTEGER NOT NULL,
            acquired_at TEXT NOT NULL,
            heartbeat_at TEXT NOT NULL,
            expires_at REAL NOT NULL,
            reason TEXT DEFAULT ''
        )
        """
    )
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS write_lock_audit (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            event_type TEXT NOT NULL,
            holder_user TEXT NOT NULL,
            holder_host TEXT NOT NULL,
            holder_pid INTEGER NOT NULL,
            reason TEXT DEFAULT '',
            created_at TEXT DEFAULT (datetime('now', 'localtime'))
        )
        """
    )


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
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS placeholders (
                    code TEXT PRIMARY KEY,
                    label TEXT DEFAULT '',
                    sort_order INTEGER DEFAULT 100
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS rabatt_gruppen (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT UNIQUE NOT NULL,
                    typ TEXT NOT NULL DEFAULT 'RABATT' CHECK(typ IN ('RABATT', 'SKONTO')),
                    prozent REAL NOT NULL DEFAULT 0.0,
                    reihenfolge INTEGER NOT NULL DEFAULT 100,
                    aktiv INTEGER NOT NULL DEFAULT 1,
                    beschreibung TEXT DEFAULT '',
                    aktualisiert_am TEXT DEFAULT (datetime('now', 'localtime'))
                )
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS kunde_rabatt_gruppen (
                    kunde_id INTEGER NOT NULL,
                    rabatt_gruppe_id INTEGER NOT NULL,
                    PRIMARY KEY (kunde_id, rabatt_gruppe_id),
                    FOREIGN KEY(kunde_id) REFERENCES kunden(id) ON DELETE CASCADE,
                    FOREIGN KEY(rabatt_gruppe_id) REFERENCES rabatt_gruppen(id) ON DELETE CASCADE
                )
                """
            )
            init_data_db_locks(conn)
            conn.execute("CREATE INDEX IF NOT EXISTS idx_kunden_firma ON kunden(firma)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_kunden_mail ON kunden(mail)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_contact_groups_contact ON contact_groups(contact_id)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_groups_name ON groups(name)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_rabatt_gruppen_sort ON rabatt_gruppen(typ, reihenfolge, name)")
            conn.execute("CREATE INDEX IF NOT EXISTS idx_kunde_rabatt_kunde ON kunde_rabatt_gruppen(kunde_id)")
    finally:
        conn.close()


def get_lock_identity() -> tuple[str, str, int]:
    user = (os.environ.get("USERNAME") or os.environ.get("USER") or getpass.getuser() or "unknown").strip()
    host = (socket.gethostname() or "unknown").strip()
    pid = os.getpid()
    return user, host, pid


def get_write_lock_status(db_path: str | Path, lock_name: str = "data_db_write") -> dict[str, Any] | None:
    path = Path(db_path)
    if not path.exists():
        return None
    conn = connect_sqlite(path, read_only=True)
    try:
        tables = {str(r["name"]) for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        if "write_lock" not in tables:
            return None
        row = conn.execute("SELECT * FROM write_lock WHERE lock_name = ?", (lock_name,)).fetchone()
        if not row:
            return None
        info = dict(row)
        info["expired"] = float(info.get("expires_at") or 0.0) <= datetime.datetime.now().timestamp()
        return info
    except Exception:
        return None
    finally:
        conn.close()


def acquire_write_lock(
    db_path: str | Path,
    ttl_seconds: int = DEFAULT_LOCK_TTL_SECONDS,
    reason: str = "write_session",
    lock_name: str = "data_db_write",
    force_override: bool = False,
) -> tuple[str, dict[str, Any]]:
    path = Path(db_path)
    conn = connect_sqlite(path, read_only=False)
    user, host, pid = get_lock_identity()
    now = datetime.datetime.now()
    now_iso = now.strftime("%Y-%m-%d %H:%M:%S")
    expires_ts = now.timestamp() + max(15, int(ttl_seconds))
    token = uuid.uuid4().hex
    try:
        conn.isolation_level = "EXCLUSIVE"
        conn.execute("BEGIN EXCLUSIVE")
        init_data_db_locks(conn)
        cur = conn.execute("SELECT * FROM write_lock WHERE lock_name = ?", (lock_name,)).fetchone()
        if cur is not None:
            existing = dict(cur)
            is_expired = float(existing.get("expires_at") or 0.0) <= now.timestamp()
            same_owner = (
                existing.get("holder_user") == user
                and existing.get("holder_host") == host
                and int(existing.get("holder_pid") or -1) == pid
            )
            if not is_expired and not same_owner and not force_override:
                conn.rollback()
                holder_msg = (
                    f"{existing.get('holder_user')} auf {existing.get('holder_host')} "
                    f"(seit {existing.get('acquired_at')})"
                )
                raise DatabaseLockConflictError(
                    f"data.db ist bereits für Schreibzugriff gesperrt durch: {holder_msg}",
                    holder=existing,
                )
            if force_override and not is_expired and not same_owner:
                conn.execute(
                    """
                    INSERT INTO write_lock_audit(event_type, holder_user, holder_host, holder_pid, reason)
                    VALUES('OVERRIDE', ?, ?, ?, ?)
                    """,
                    (
                        existing.get("holder_user", ""),
                        existing.get("holder_host", ""),
                        int(existing.get("holder_pid") or 0),
                        f"Override durch {user}@{host} ({reason})",
                    ),
                )
        conn.execute(
            """
            INSERT INTO write_lock(
                lock_name, holder_token, holder_user, holder_host, holder_pid,
                acquired_at, heartbeat_at, expires_at, reason
            ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(lock_name) DO UPDATE SET
                holder_token=excluded.holder_token,
                holder_user=excluded.holder_user,
                holder_host=excluded.holder_host,
                holder_pid=excluded.holder_pid,
                acquired_at=excluded.acquired_at,
                heartbeat_at=excluded.heartbeat_at,
                expires_at=excluded.expires_at,
                reason=excluded.reason
            """,
            (lock_name, token, user, host, pid, now_iso, now_iso, expires_ts, reason),
        )
        conn.execute(
            "INSERT INTO write_lock_audit(event_type, holder_user, holder_host, holder_pid, reason) VALUES('ACQUIRE', ?, ?, ?, ?)",
            (user, host, pid, reason),
        )
        conn.commit()
        return token, {
            "holder_user": user,
            "holder_host": host,
            "holder_pid": pid,
            "acquired_at": now_iso,
            "heartbeat_at": now_iso,
            "expires_at": expires_ts,
        }
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise
    finally:
        conn.close()


def renew_write_lock(
    db_path: str | Path,
    token: str,
    ttl_seconds: int = DEFAULT_LOCK_TTL_SECONDS,
    lock_name: str = "data_db_write",
) -> bool:
    path = Path(db_path)
    if not path.exists() or not token:
        return False
    conn = connect_sqlite(path, read_only=False)
    now = datetime.datetime.now()
    now_iso = now.strftime("%Y-%m-%d %H:%M:%S")
    expires_ts = now.timestamp() + max(15, int(ttl_seconds))
    try:
        with conn:
            cur = conn.execute(
                "UPDATE write_lock SET heartbeat_at = ?, expires_at = ? WHERE lock_name = ? AND holder_token = ?",
                (now_iso, expires_ts, lock_name, token),
            )
            return cur.rowcount > 0
    except Exception:
        return False
    finally:
        conn.close()


def release_write_lock(
    db_path: str | Path,
    token: str | None,
    lock_name: str = "data_db_write",
) -> None:
    path = Path(db_path)
    if not path.exists() or not token:
        return
    user, host, pid = get_lock_identity()
    conn = connect_sqlite(path, read_only=False)
    try:
        with conn:
            cur = conn.execute("DELETE FROM write_lock WHERE lock_name = ? AND holder_token = ?", (lock_name, token))
            if cur.rowcount > 0:
                conn.execute(
                    "INSERT INTO write_lock_audit(event_type, holder_user, holder_host, holder_pid, reason) VALUES('RELEASE', ?, ?, ?, 'clean_release')",
                    (user, host, pid),
                )
    except Exception:
        pass
    finally:
        conn.close()


def read_write_lock_audit(db_path: str | Path, limit: int = 25) -> list[dict[str, Any]]:
    path = Path(db_path)
    if not path.exists():
        return []
    conn = connect_sqlite(path, read_only=True)
    try:
        tables = {str(r["name"]) for r in conn.execute("SELECT name FROM sqlite_master WHERE type='table'").fetchall()}
        if "write_lock_audit" not in tables:
            return []
        rows = conn.execute("SELECT * FROM write_lock_audit ORDER BY id DESC LIMIT ?", (int(limit),)).fetchall()
        return [dict(r) for r in rows]
    except Exception:
        return []
    finally:
        conn.close()
