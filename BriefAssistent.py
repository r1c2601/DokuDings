import csv
import datetime
import html
import json
import os
import re
import sqlite3
import sys
import traceback
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, scrolledtext, ttk

try:
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False


APP_NAME = "DokuDings"
BOOTSTRAP_PATH = Path(os.environ.get("LOCALAPPDATA", Path.home())) / APP_NAME / "bootstrap.json"
DEFAULT_LOG_PATH = Path(os.environ.get("LOCALAPPDATA", Path.home())) / APP_NAME / "pc.log"
ICO_ICON_FILENAME = "piepmatz_button.ico"
MAIL_TEMPLATE_FILENAME = "mailvorlage.oft"


def resource_path(relative_name: str) -> Path:
    base_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base_dir / relative_name


def write_log(level: str, message: str, log_path: Path = DEFAULT_LOG_PATH) -> None:
    try:
        log_path.parent.mkdir(parents=True, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with log_path.open("a", encoding="utf-8") as f:
            f.write(f"[{ts}] [{level}] {message}\n")
    except OSError:
        pass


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


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/*?:"<>|]+', "_", name.strip())
    cleaned = re.sub(r"\s+", "_", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip("_")
    return cleaned[:120] or "Brief"


def _detect_header_index(rows: list[list[str]]) -> int:
    known_headers = {
        "firma", "person", "name", "vorname", "nachname",
        "strasse", "straße", "anschrift", "plzort", "plz", "ort", "mail", "email", "e-mail",
    }
    for idx, r in enumerate(rows[:15]):
        cleaned_cells = {c.strip().lower() for c in r if c and c.strip()}
        if len(cleaned_cells & known_headers) >= 2:
            return idx
    return 0


def _rows_to_records(raw_rows: list[list[str]]) -> list[dict]:
    if not raw_rows:
        return []
    header_idx = _detect_header_index(raw_rows)
    headers = [h.strip() for h in raw_rows[header_idx]]
    records = []
    for r in raw_rows[header_idx + 1:]:
        vals = [c.strip() for c in r]
        if not any(vals):
            continue
        first_cell = vals[0].lower() if vals else ""
        if first_cell.startswith("gesamt") or first_cell.startswith("summe") or first_cell.startswith("hinweis"):
            continue
        rec = {}
        for idx, h in enumerate(headers):
            if not h:
                continue
            rec[h] = vals[idx] if idx < len(vals) else ""
        if any(rec.values()):
            records.append(rec)
    return records


def read_records(file_path: Path) -> list[dict]:
    ext = file_path.suffix.lower()
    if ext == ".csv":
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                with file_path.open("r", encoding=enc, newline="") as f:
                    sample = f.read(2048)
                    f.seek(0)
                    delim = ";" if sample.count(";") >= sample.count(",") else ","
                    reader = csv.reader(f, delimiter=delim)
                    raw_rows = [[(c or "").strip() for c in row] for row in reader]
                    return _rows_to_records(raw_rows)
            except UnicodeDecodeError:
                continue
        raise ValueError("CSV-Kodierung konnte nicht erkannt werden.")
    elif ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
        ws = wb.active
        raw_rows = [
            ["" if cell is None else str(cell).strip() for cell in r]
            for r in ws.iter_rows(values_only=True)
        ]
        wb.close()
        return _rows_to_records(raw_rows)
    else:
        raise ValueError(f"Nicht unterstütztes Dateiformat: {ext}")


def pick_value(rec: dict, *candidates: str) -> str:
    lower_map = {k.lower(): v for k, v in rec.items()}
    for c in candidates:
        if c.lower() in lower_map and lower_map[c.lower()]:
            return lower_map[c.lower()]
    return ""


def build_address_block(rec: dict) -> str:
    firma = pick_value(rec, "Firma", "Unternehmen", "Institution", "Betrieb", "Organisation")
    person = pick_value(rec, "Person", "Ansprechpartner", "Name", "Vollname", "Kontakt")
    if not person:
        vorname = pick_value(rec, "Vorname", "FirstName")
        nachname = pick_value(rec, "Nachname", "Familienname", "LastName")
        person = f"{vorname} {nachname}".strip()

    zusatz = pick_value(rec, "Zusatz", "Abteilung", "Position", "Funktion", "Adresszusatz")
    strasse = pick_value(rec, "Strasse", "Straße", "Anschrift", "Street")
    hausnr = pick_value(rec, "Hausnummer", "Hausnr", "Nr", "HouseNumber")
    if hausnr and hausnr.lower() not in strasse.lower():
        strasse = f"{strasse} {hausnr}".strip()

    plz_ort = pick_value(rec, "PLZOrt", "PLZ_Ort", "PLZ / Ort")
    if not plz_ort:
        plz = pick_value(rec, "PLZ", "Postleitzahl", "Zip")
        ort = pick_value(rec, "Ort", "Stadt", "Wohnort", "City")
        plz_ort = f"{plz} {ort}".strip()

    lines = []
    if firma:
        lines.append(firma)
    if person and person.lower() != firma.lower():
        lines.append(person)
    if zusatz and zusatz.lower() not in (firma.lower(), person.lower()):
        lines.append(zusatz)
    if strasse:
        lines.append(strasse)
    if plz_ort:
        lines.append(plz_ort)

    return "\r".join(lines)


def build_salutation(rec: dict) -> str:
    anrede = pick_value(rec, "Anrede", "Briefanrede")
    if anrede:
        return anrede.replace(",,", ",").strip()
    person = pick_value(rec, "Person", "Ansprechpartner", "Name")
    if not person:
        vorname = pick_value(rec, "Vorname")
        nachname = pick_value(rec, "Nachname", "Familienname")
        person = f"{vorname} {nachname}".strip()
    if person.lower().startswith("herr "):
        return f"Sehr geehrter {person},"
    if person.lower().startswith("frau "):
        return f"Sehr geehrte {person},"
    return "Sehr geehrte Damen und Herren,"


def send_outlook_template_mail(
    template_oft: Path,
    mail_to: str,
    subject: str,
    placeholders: dict[str, str],
    attachments: list[Path],
) -> None:
    if not HAS_WIN32:
        raise RuntimeError("pywin32 ist nicht installiert.")
    if not template_oft.exists():
        raise FileNotFoundError(
            f"Outlook-Vorlage nicht gefunden: {template_oft}\n"
            f"Bitte '{MAIL_TEMPLATE_FILENAME}' im Ordner von me.db ablegen."
        )
    if not mail_to or not mail_to.strip():
        raise ValueError("Keine Empfänger-E-Mail-Adresse angegeben.")

    base_placeholders = {
        "bm_Anrede": "",
        "bm_Text": "",
        "bm_Anlage": "",
        "bm_Anlagen": "",
        "bm_GrussName": "",
        "bm_Bearbeiter": "",
        "bm_Betreff": subject or "",
        "bm_Datum": "",
        "bm_Mail": mail_to.strip(),
    }
    for k, v in (placeholders or {}).items():
        base_placeholders[k] = "" if v is None else str(v)

    if not base_placeholders.get("bm_Anlagen") and base_placeholders.get("bm_Anlage"):
        base_placeholders["bm_Anlagen"] = base_placeholders["bm_Anlage"]
    if not base_placeholders.get("bm_GrussName") and base_placeholders.get("bm_Bearbeiter"):
        base_placeholders["bm_GrussName"] = base_placeholders["bm_Bearbeiter"]
    if not base_placeholders.get("bm_Betreff") and subject:
        base_placeholders["bm_Betreff"] = subject

    def _replace_html_marker(html_str: str, marker: str, replacement_html: str) -> tuple[str, bool]:
        if marker in html_str:
            return html_str.replace(marker, replacement_html), True
        tag_gap = r"(?:<[^>]+>)*"
        pattern = re.compile(tag_gap.join(re.escape(ch) for ch in marker), flags=re.DOTALL)
        new_str, count = pattern.subn(lambda _m: replacement_html, html_str)
        return new_str, count > 0

    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = None
    try:
        mail = outlook.CreateItemFromTemplate(str(template_oft))
        mail.To = mail_to.strip()

        cur_subj = mail.Subject or ""
        if "[bm_Betreff]" in cur_subj:
            mail.Subject = cur_subj.replace("[bm_Betreff]", base_placeholders["bm_Betreff"]).strip()
        elif subject:
            mail.Subject = subject

        html_body = mail.HTMLBody or ""
        text_body = mail.Body or ""

        replaced_text_in_html = False
        for key, val in base_placeholders.items():
            needle = f"[{key}]"
            norm_txt = val.replace("\r\n", "\n").replace("\r", "\n")
            html_val = "<br>".join(html.escape(line) for line in norm_txt.split("\n")) if norm_txt else ""

            if html_body:
                html_body, did_rep = _replace_html_marker(html_body, needle, html_val)
                if did_rep and key == "bm_Text":
                    replaced_text_in_html = True

            if needle in text_body:
                text_body = text_body.replace(needle, norm_txt)

        if html_body:
            if not replaced_text_in_html and base_placeholders.get("bm_Text").strip():
                norm_txt = base_placeholders["bm_Text"].replace("\r\n", "\n").replace("\r", "\n")
                intro_html = "<p>" + "<br>".join(html.escape(line) for line in norm_txt.split("\n")) + "</p>"
                lower_html = html_body.lower()
                body_pos = lower_html.find("<body")
                if body_pos != -1:
                    gt_pos = html_body.find(">", body_pos)
                    if gt_pos != -1:
                        html_body = html_body[: gt_pos + 1] + intro_html + html_body[gt_pos + 1 :]
                    else:
                        html_body = intro_html + html_body
                else:
                    html_body = intro_html + html_body
            mail.HTMLBody = html_body
        else:
            norm_txt = base_placeholders.get("bm_Text", "").replace("\r\n", "\n").replace("\r", "\n")
            if norm_txt and "[bm_Text]" not in (mail.Body or ""):
                mail.Body = f"{norm_txt}\n\n{text_body}".strip()
            else:
                mail.Body = text_body

        for att in attachments:
            if att and att.exists():
                mail.Attachments.Add(str(att))

        mail.Send()
    finally:
        mail = None
        outlook = None


class WordEngine:
    def __init__(self, template_path: Path):
        self.template_path = template_path
        self.word = None

    def __enter__(self):
        if not HAS_WIN32:
            raise RuntimeError("pywin32 ist nicht installiert.")
        self.word = win32com.client.DispatchEx("Word.Application")
        self.word.Visible = False
        self.word.DisplayAlerts = 0
        return self

    def __exit__(self, exc_type, exc, tb):
        if self.word is not None:
            try:
                self.word.Quit(False)
            except Exception:
                pass
            self.word = None

    def _replace_in_range(self, target_range, needle: str, replacement: str) -> bool:
        replaced = False
        search_start = target_range.Start
        search_end = target_range.End
        while search_start < search_end:
            r_find = target_range.Duplicate
            r_find.SetRange(search_start, search_end)
            f = r_find.Find
            f.ClearFormatting()
            f.Text = needle
            f.Forward = True
            f.Wrap = 0
            f.MatchCase = False
            f.MatchWildcards = False
            if f.Execute():
                r_find.Text = replacement
                replaced = True
                search_start = r_find.End
                search_end = target_range.End
            else:
                break
        return replaced

    def _set_placeholder(self, doc, bm_name: str, text_value: str) -> None:
        clean_txt = text_value.replace("\r\n", "\r").replace("\n", "\r")
        if bm_name == "bm_Anrede":
            clean_txt = clean_txt.replace(",,", ",")

        needle = f"[{bm_name}]"
        replaced = False

        rng = doc.StoryRanges(1)
        visited = set()
        while rng is not None:
            story_type = rng.StoryType
            if story_type not in visited:
                visited.add(story_type)
                if self._replace_in_range(rng, needle, clean_txt):
                    replaced = True
            rng = rng.NextStoryRange

        for sec_idx in range(1, doc.Sections.Count + 1):
            sec = doc.Sections(sec_idx)
            for hf_idx in (1, 2, 3):
                try:
                    hdr = sec.Headers(hf_idx)
                    if self._replace_in_range(hdr.Range, needle, clean_txt):
                        replaced = True
                except Exception:
                    pass
                try:
                    ftr = sec.Footers(hf_idx)
                    if self._replace_in_range(ftr.Range, needle, clean_txt):
                        replaced = True
                except Exception:
                    pass

        try:
            for shp in doc.Shapes:
                if shp.TextFrame.HasText != 0:
                    if self._replace_in_range(shp.TextFrame.TextRange, needle, clean_txt):
                        replaced = True
        except Exception:
            pass

        if replaced:
            return
