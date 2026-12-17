import csv
import datetime
import json
import os
import re
import sqlite3
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

try:
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False


APP_NAME = "BriefAssistent"
BOOTSTRAP_PATH = Path(os.environ.get("LOCALAPPDATA", Path.home())) / APP_NAME / "bootstrap.json"
DEFAULT_LOG_PATH = Path(os.environ.get("LOCALAPPDATA", Path.home())) / APP_NAME / "pc.log"


# ---------------------------------------------------------------------------
# Logging (immer lokal auf dem ausführenden PC -> pc.log)
# ---------------------------------------------------------------------------
def write_log(level: str, message: str, log_path: Path = DEFAULT_LOG_PATH) -> None:
    try:
        log_path.parent.mkdir(parents=True, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with log_path.open("a", encoding="utf-8") as f:
            f.write(f"[{ts}] [{level}] {message}\n")
    except OSError:
        # Lokales Logging darf die App niemals abstürzen lassen
        pass


# ---------------------------------------------------------------------------
# Bootstrap (merkt sich lokal den Pfad zu me.db und vorlage.docm)
# ---------------------------------------------------------------------------
def load_bootstrap() -> dict:
    if BOOTSTRAP_PATH.exists():
        try:
            return json.loads(BOOTSTRAP_PATH.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            pass
    return {}


def save_bootstrap(data: dict) -> None:
    BOOTSTRAP_PATH.parent.mkdir(parents=True, exist_ok=True)
    BOOTSTRAP_PATH.write_text(json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")


# ---------------------------------------------------------------------------
# SQLite Datenbank (me.db auf dem privaten Nutzer-Netzlaufwerk)
# ---------------------------------------------------------------------------
class MeDatabase:
    def __init__(self, db_path: Path):
        self.db_path = db_path

    def init_schema(self) -> None:
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        with sqlite3.connect(self.db_path, timeout=10) as con:
            con.execute(
                """
                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT
                )
                """
            )
            con.commit()

    def get_all(self) -> dict:
        if not self.db_path.exists():
            return {}
        with sqlite3.connect(self.db_path, timeout=10) as con:
            rows = con.execute("SELECT key, value FROM settings").fetchall()
        return {k: v for k, v in rows}

    def set_many(self, values: dict) -> None:
        self.init_schema()
        with sqlite3.connect(self.db_path, timeout=10) as con:
            con.executemany(
                "INSERT INTO settings(key, value) VALUES(?, ?) "
                "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                [(k, "" if v is None else str(v)) for k, v in values.items()],
            )
            con.commit()


# ---------------------------------------------------------------------------
# Hilfsfunktionen für CSV/Excel, Dateinamen & Word-Automation
# ---------------------------------------------------------------------------
def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/*?:"<>|]+', "_", name.strip())
    cleaned = re.sub(r"\s+", "_", cleaned)
    return cleaned[:120] or "Brief"


def read_records(file_path: Path) -> list[dict]:
    ext = file_path.suffix.lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                with file_path.open("r", encoding=enc, newline="") as f:
                    sample = f.read(2048)
                    f.seek(0)
                    delim = ";" if sample.count(";") >= sample.count(",") else ","
                    reader = csv.DictReader(f, delimiter=delim)
                    return [
                        {k.strip(): (v or "").strip() for k, v in row.items() if k}
                        for row in reader
                        if any((v or "").strip() for v in row.values())
                    ]
            except UnicodeDecodeError:
                continue
        raise ValueError("CSV-Kodierung konnte nicht erkannt werden.")
    elif ext in (".xlsx", ".xlsm"):
        try:
            import openpyxl
        except ImportError as exc:
            raise RuntimeError(
                "Für Excel-Dateien (.xlsx/.xlsm) wird 'openpyxl' benötigt: pip install openpyxl"
            ) from exc
        wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
        ws = wb.active
        rows = list(ws.iter_rows(values_only=True))
        wb.close()
        if not rows:
            return []
        headers = [str(h).strip() if h is not None else "" for h in rows[0]]
        records = []
        for r in rows[1:]:
            if not any(cell is not None and str(cell).strip() for cell in r):
                continue
            rec = {}
            for idx, h in enumerate(headers):
                if not h:
                    continue
                val = r[idx] if idx < len(r) else ""
                rec[h] = "" if val is None else str(val).strip()
            records.append(rec)
        return records
    else:
        raise ValueError(f"Nicht unterstütztes Dateiformat: {ext}")


def pick_value(rec: dict, *candidates: str) -> str:
    lower_map = {k.lower(): v for k, v in rec.items()}
    for c in candidates:
        if c.lower() in lower_map and lower_map[c.lower()]:
            return lower_map[c.lower()]
    return ""


def build_address_block(rec: dict) -> str:
    firma = pick_value(rec, "Firma", "Unternehmen", "Institution")
    person = pick_value(rec, "Person", "Ansprechpartner", "Name")
    abteilung = pick_value(rec, "Abteilung", "Position", "Zusatz")
    strasse = pick_value(rec, "Straße", "Strasse", "Anschrift")
    plz = pick_value(rec, "PLZ", "Postleitzahl")
    ort = pick_value(rec, "Ort", "Stadt")

    lines = []
    if firma:
        lines.append(firma)
    # Vermeidet doppelte Zeile, wenn bei Privatpersonen Firma == Person ist
    if person and person.lower() != firma.lower():
        lines.append(person)
    if abteilung and abteilung.lower() not in (firma.lower(), person.lower()):
        lines.append(abteilung)
    if strasse:
        lines.append(strasse)
    city_line = f"{plz} {ort}".strip()
    if city_line:
        lines.append(city_line)
    return "\r".join(lines)


def build_salutation(rec: dict) -> str:
    anrede = pick_value(rec, "Anrede", "Briefanrede")
    if anrede:
        return anrede.replace(",,", ",").strip()
    person = pick_value(rec, "Person", "Ansprechpartner", "Name")
    if person.lower().startswith("herr "):
        return f"Sehr geehrter {person},"
    if person.lower().startswith("frau "):
        return f"Sehr geehrte {person},"
    return "Sehr geehrte Damen und Herren,"


class WordEngine:
    """Steuert Microsoft Word über COM. Die vorlage.docm bleibt unverändert (read-only)."""

    def __init__(self, template_path: Path):
        self.template_path = template_path
        self.word = None

    def __enter__(self):
        if not HAS_WIN32:
            raise RuntimeError(
                "pywin32 ist nicht installiert. Bitte unter Windows ausführen: pip install pywin32"
            )
        self.word = win32com.client.DispatchEx("Word.Application")
        self.word.Visible = False
        self.word.DisplayAlerts = 0  # wdAlertsNone
        return self

    def __exit__(self, exc_type, exc, tb):
        if self.word is not None:
            try:
                self.word.Quit(False)
            except Exception:
                pass
            self.word = None

    def _set_placeholder(self, doc, bm_name: str, text_value: str) -> None:
        clean_txt = text_value.replace("\r\n", "\r").replace("\n", "\r")
        if bm_name == "bm_Anrede":
            clean_txt = clean_txt.replace(",,", ",")

        replaced = False
        # 1. Text-Story ([bm_Name])
        rng = doc.StoryRanges(1)  # wdMainTextStory
        while rng is not None:
            while True:
                r_find = rng.Duplicate
                f = r_find.Find
                f.ClearFormatting()
                f.Text
