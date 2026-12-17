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
import xml.etree.ElementTree as ET
import zipfile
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


def read_text_from_file(file_path: Path) -> str:
    ext = file_path.suffix.lower()
    if ext == ".txt":
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                return file_path.read_text(encoding=enc)
            except UnicodeDecodeError:
                continue
        raise ValueError("TXT-Kodierung konnte nicht erkannt werden.")
    elif ext == ".docx":
        with zipfile.ZipFile(file_path, "r") as zf:
            xml_bytes = zf.read("word/document.xml")
        root = ET.fromstring(xml_bytes)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paragraphs = []
        for p in root.findall(".//w:body/w:p", ns):
            texts = [t.text for t in p.findall(".//w:t", ns) if t.text]
            paragraphs.append("".join(texts))
        return "\n".join(paragraphs).strip()
    else:
        raise ValueError(f"Nicht unterstütztes Textformat: {ext} (erlaubt: .docx, .txt)")


def format_eur(value: str) -> str:
    if value is None:
        return ""
    s = str(value).strip()
    if not s:
        return ""
    if "€" in s:
        return s
    cleaned = s.replace(" ", "").replace("\u00a0", "")
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    elif "," in cleaned:
        cleaned = cleaned.replace(",", ".")
    try:
        num = float(cleaned)
        formatted = f"{num:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return f"{formatted} €"
    except ValueError:
        return s


def format_percent(value: str) -> str:
    if value is None:
        return ""
    s = str(value).strip()
    if not s:
        return ""
    if "%" in s:
        return s
    cleaned = s.replace(",", ".")
    try:
        num = float(cleaned)
        if 0 < abs(num) < 1:
            num *= 100.0
        return f"{num:.1f} %".replace(".", ",")
    except ValueError:
        return s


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
        "bm_neuerPreis": "",
        "bm_AlterPreis": "",
        "bm_Steigerung_Prozent": "",
    }
    for k, v in (placeholders or {}).items():
        base_placeholders[k] = "" if v is None else str(v)

    if not base_placeholders.get("bm_Anlagen") and base_placeholders.get("bm_Anlage"):
        base_placeholders["bm_Anlagen"] = base_placeholders["bm_Anlage"]
    if not base_placeholders.get("bm_GrussName") and base_placeholders.get("bm_Bearbeiter"):
        base_placeholders["bm_GrussName"] = base_placeholders["bm_Bearbeiter"]
    if not base_placeholders.get("bm_Betreff") and subject:
        base_placeholders["bm_Betreff"] = subject

    tag_gap = "(?:<[^>]+>)*"

    def _replace_html_marker(html_str: str, marker: str, replacement_html: str) -> tuple[str, bool]:
        if marker in html_str:
            return html_str.replace(marker, replacement_html), True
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

        ordered_keys = ["bm_Text"] + [k for k in base_placeholders if k != "bm_Text"]

        replaced_text_in_html = False
        for key in ordered_keys:
            val = base_placeholders.get(key, "")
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

        if doc.Bookmarks.Exists(bm_name):
            r_bm = doc.Bookmarks(bm_name).Range
            r_bm.Text = clean_txt
            doc.Bookmarks.Add(Name=bm_name, Range=r_bm)

    def _compact_attachment_section(self, sec, center_vertical: bool = False) -> None:
        try:
            ps = sec.PageSetup
            ps.TopMargin = 28.35
            ps.BottomMargin = 28.35
            ps.LeftMargin = 28.35
            ps.RightMargin = 28.35
            ps.HeaderDistance = 14.2
            ps.FooterDistance = 14.2
            ps.VerticalAlignment = 1 if center_vertical else 0
        except Exception:
            pass

        try:
            pfmt = sec.Range.ParagraphFormat
            pfmt.SpaceBefore = 0
            pfmt.SpaceAfter = 0
            pfmt.LineSpacingRule = 0
        except Exception:
            pass

    def _attach_files(self, doc, attachments: list[Path], number_attachments: bool, center_vertical: bool = False) -> None:
        brief_sections = doc.Sections.Count

        for att in attachments:
            if not att.exists():
                continue
            ext = att.suffix.lower().lstrip(".")
            if ext not in ("pdf", "docx", "doc", "jpg", "jpeg", "png", "bmp"):
                continue

            rng = doc.Content
            rng.Collapse(0)
            rng.InsertBreak(2)

            att_sec = doc.Sections(doc.Sections.Count)
            self._compact_attachment_section(att_sec, center_vertical=center_vertical)

            max_w = att_sec.PageSetup.PageWidth - att_sec.PageSetup.LeftMargin - att_sec.PageSetup.RightMargin
            max_h = att_sec.PageSetup.PageHeight - att_sec.PageSetup.TopMargin - att_sec.PageSetup.BottomMargin - 12

            rng = att_sec.Range
            rng.Collapse(0)
            if ext in ("jpg", "jpeg", "png", "bmp"):
                if center_vertical:
                    rng.ParagraphFormat.Alignment = 1
                shp = att_sec.Range.InlineShapes.AddPicture(
                    FileName=str(att),
                    LinkToFile=False,
                    SaveWithDocument=True,
                    Range=rng,
                )
                shp.LockAspectRatio = -1
                if shp.Width > max_w:
                    shp.Width = max_w
                if shp.Height > max_h:
                    shp.Height = max_h
            else:
                try:
                    rng.InsertFile(
                        FileName=str(att),
                        ConfirmConversions=False,
                        Link=False,
                        Attachment=False,
                    )
                except Exception as exc:
                    write_log("WARN", f"Anlage konnte nicht in Word eingefügt werden ({att.name}): {exc}")

        if doc.Sections.Count > brief_sections:
            for s_idx in range(brief_sections + 1, doc.Sections.Count + 1):
                sec = doc.Sections(s_idx)
                self._compact_attachment_section(sec, center_vertical=center_vertical)

                if not number_attachments:
                    sec.PageSetup.DifferentFirstPageHeaderFooter = False

                    hdr = sec.Headers(1)
                    hdr.LinkToPrevious = False
                    for t_idx in range(hdr.Range.Tables.Count, 0, -1):
                        hdr.Range.Tables(t_idx).Delete()
                    hdr.Range.Text = ""

                    for f_idx in (1, 2, 3):
                        try:
                            ftr = sec.Footers(f_idx)
                            ftr.LinkToPrevious = False
                            for t_idx in range(ftr.Range.Tables.Count, 0, -1):
                                ftr.Range.Tables(t_idx).Delete()
                            ftr.Range.Text = ""
                        except Exception:
                            pass

    def generate_letter(
        self,
        data: dict,
        attachments: list[Path],
        number_attachments: bool,
        center_attachments: bool = False,
        pdf_output: Path | None = None,
        print_job: bool = False,
    ) -> None:
        doc = self.word.Documents.Add(Template=str(self.template_path))
        try:
            ordered_keys = ["bm_Text"] + [k for k in data if k != "bm_Text"]
            for key in ordered_keys:
                self._set_placeholder(doc, key, data[key])

            if attachments:
                self._attach_files(
                    doc,
                    attachments,
                    number_attachments,
                    center_vertical=center_attachments,
                )

            if pdf_output is not None:
                pdf_output.parent.mkdir(parents=True, exist_ok=True)
                doc.ExportAsFixedFormat(
                    OutputFileName=str(pdf_output),
                    ExportFormat=17,
                    OpenAfterExport=False,
                    OptimizeFor=0,
                )

            if print_job:
                doc.PrintOut(Background=False)
        finally:
            doc.Close(SaveChanges=0)


class SetupDialog(tk.Toplevel):
    def __init__(self, parent, title: str, reason: str, current_db: str, current_tpl: str, ico_path: Path | None = None):
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.result = None

        if ico_path and ico_path.exists():
            try:
                self.iconbitmap(default=str(ico_path))
            except Exception:
                pass

        frm = ttk.Frame(self, padding=14)
        frm.pack(fill="both", expand=True)

        ttk.Label(frm, text=reason, wraplength=480, foreground="#b45309").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 12)
        )

        ttk.Label(frm, text="Pfad zu me.db (privates Netzlaufwerk):").grid(row=1, column=0, sticky="w")
        self.var_db = tk.StringVar(value=current_db)
        ttk.Entry(frm, textvariable=self.var_db, width=52).grid(row=2, column=0, columnspan=2, sticky="ew", pady=(2, 4))
        ttk.Button(frm, text="Vorhandene wählen...", command=self._browse_db_open).grid(row=2, column=2, padx=(6, 0))
        ttk.Button(frm, text="Neue me.db hier anlegen...", command=self._browse_db_new).grid(
            row=3, column=2, padx=(6, 0), pady=(0, 10)
        )

        ttk.Label(frm, text="Pfad zu vorlage.docm (gemeinsames Netzlaufwerk):").grid(row=4, column=0, sticky="w")
        self.var_tpl = tk.StringVar(value=current_tpl)
        ttk.Entry(frm, textvariable=self.var_tpl, width=52).grid(row=5, column=0, columnspan=2, sticky="ew", pady=(2, 12))
        ttk.Button(frm, text="Wählen...", command=self._browse_tpl).grid(row=5, column=2, padx=(6, 0), pady=(2, 12))

        btns = ttk.Frame(frm)
        btns.grid(row=6, column=0, columnspan=3, sticky="e")
        ttk.Button(btns, text="Abbrechen", command=self._cancel).pack(side="right", padx=(6, 0))
        ttk.Button(btns, text="Übernehmen & starten", command=self._confirm).pack(side="right")

        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.lift()
        self.focus_force()

    def _browse_db_open(self):
        p = filedialog.askopenfilename(
            parent=self,
            title="Bestehende me.db auswählen",
            filetypes=[("SQLite-Datenbank", "*.db"), ("Alle Dateien", "*.*")],
        )
        if p:
            self.var_db.set(p)

    def _browse_db_new(self):
        p = filedialog.asksaveasfilename(
            parent=self,
            title="Neue me.db anlegen",
            defaultextension=".db",
            initialfile="me.db",
            filetypes=[("SQLite-Datenbank", "*.db")],
        )
        if p:
            self.var_db.set(p)

    def _browse_tpl(self):
        p = filedialog.askopenfilename(
            parent=self,
            title="vorlage.docm auswählen",
            filetypes=[("Word-Vorlage mit Makros", "*.docm"), ("Word-Dokument", "*.docx")],
        )
        if p:
            self.var_tpl.set(p)

    def _confirm(self):
        db_str = self.var_db.get().strip()
        tpl_str = self.var_tpl.get().strip()
        if not db_str:
            messagebox.showwarning("Fehlender Pfad", "Bitte einen Pfad für me.db angeben.", parent=self)
            return
        if not tpl_str or not Path(tpl_str).exists():
            messagebox.showwarning(
                "Vorlage nicht gefunden",
                "Bitte einen gültigen, erreichbaren Pfad zur vorlage.docm angeben.",
                parent=self,
            )
            return
        self.result = (Path(db_str), Path(tpl_str))
        self.destroy()

    def _cancel(self):
        self.result = None
        self.destroy()


class DokuDingsApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DokuDings (Mail Merge Assistant) v1.1")
        self.geometry("980x740")
        self.minsize(860, 660)

        self.ico_file = resource_path(ICO_ICON_FILENAME)
        if self.ico_file.exists():
            try:
                self.iconbitmap(default=str(self.ico_file))
            except Exception as exc:
                write_log("WARN", f"ICO-Icon konnte nicht geladen werden ({self.ico_file}): {exc}")

        self.db_path: Path | None = None
        self.tpl_path: Path | None = None
        self.db: MeDatabase | None = None
        self.records: list[dict] = []
        self.visible_indices: list[int] = []
        self.selected_indices: set[int] = set()
        self.attachments: list[Path] = []
        self._is_running = False
        self._stop_requested = False

        if not self._ensure_configuration():
            self.destroy()
            return

        self._build_ui()
        self._load_settings_into_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        write_log("INFO", f"App gestartet | DB={self.db_path} | Vorlage={self.tpl_path}")

    def _ensure_configuration(self, force_dialog: bool = False, reason: str = "") -> bool:
        boot = load_bootstrap()
        db_str = boot.get("me_db_path", "")
        tpl_str = boot.get("vorlage_path", "")

        db_ok = bool(db_str) and Path(db_str).exists()
        tpl_ok = bool(tpl_str) and Path(tpl_str).exists()

        if not force_dialog and db_ok and tpl_ok:
            self.db_path = Path(db_str)
            self.tpl_path = Path(tpl_str)
            self.db = MeDatabase(self.db_path)
            return True

        if not reason:
            missing = []
            if not db_ok:
                missing.append("me.db")
            if not tpl_ok:
                missing.append("vorlage.docm")
            if not boot:
                reason = (
                    "Erstkonfiguration: Bitte wähle den Pfad zu deiner persönlichen me.db "
                    "(bestehende öffnen oder neue anlegen) sowie zur zentralen vorlage.docm."
                )
            else:
                reason = (
                    f"Folgende Datei(en) wurden nicht gefunden: {', '.join(missing)}. "
                    "Bitte korrigiere den Pfad (bei Verschiebung) oder lege eine neue me.db an."
                )

        self.withdraw()
        dlg = SetupDialog(self, "Erst- / Nachkonfiguration", reason, db_str, tpl_str, ico_path=self.ico_file)
        self.wait_window(dlg)
        if dlg.result is None:
            return False

        self.db_path, self.tpl_path = dlg.result
        self.db = MeDatabase(self.db_path)
        self.db.init_schema()
        save_bootstrap({"me_db_path": str(self.db_path), "vorlage_path": str(self.tpl_path)})
        write_log("INFO", f"Konfiguration aktualisiert | DB={self.db_path} | Vorlage={self.tpl_path}")
        self.deiconify()
        return True

    def _build_ui(self) -> None:
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=10, pady=(10, 4))

        self.tab_einzel = ttk.Frame(nb, padding=10)
        self.tab_serie = ttk.Frame(nb, padding=10)
        self.tab_anhang = ttk.Frame(nb, padding=10)
        self.tab_cfg = ttk.Frame(nb, padding=10)

        nb.add(self.tab_einzel, text="Einzelbrief")
        nb.add(self.tab_serie, text="Serienbrief (CSV/Excel)")
        nb.add(self.tab_anhang, text="Anlagen & Ausgabe")
        nb.add(self.tab_cfg, text="Profil & Pfade")

        self._build_tab_einzel()
        self._build_tab_serie()
        self._build_tab_anhang()
        self._build_tab_cfg()

        footer = ttk.Frame(self, padding=(10, 4, 10, 10))
        footer.pack(fill="x")

        status_box = ttk.Frame(footer)
        status_box.pack(side="left", fill="x", expand=True, padx=(0, 12))

        self.var_status = tk.StringVar(value="Bereit.")
        ttk.Label(status_box, textvariable=self.var_status).pack(anchor="w")

        self.progress = ttk.Progressbar(status_box, mode="determinate", length=280)
        self.progress.pack(anchor="w", pady=(3, 0))

        self.btn_stop = ttk.Button(footer, text="Stopp", command=self._request_stop, state="disabled")
        self.btn_stop.pack(side="right", padx=(6, 0))

        self.btn_save = ttk.Button(footer, text="Einstellungen speichern", command=self._save_settings_from_ui)
        self.btn_save.pack(side="right", padx=(6, 0))

        self.btn_run = ttk.Button(footer, text="PDF / Druck / Mail starten", command=self._run_generation)
        self.btn_run.pack(side="right")

    def _build_tab_einzel(self) -> None:
        f = self.tab_einzel
        f.columnconfigure(1, weight=1)

        self.v_firma = tk.StringVar()
        self.v_person = tk.StringVar()
        self.v_abteilung_e = tk.StringVar()
        self.v_strasse = tk.StringVar()
        self.v_plz_ort = tk.StringVar()
        self.v_anrede = tk.StringVar(value="Sehr geehrte Damen und Herren,")
        self.v_datum = tk.StringVar(value=datetime.date.today().strftime("%d. %B %Y"))
        self.v_betreff = tk.StringVar()
        self.v_mail_to = tk.StringVar()

        fields = [
            ("Firma / Institution:", self.v_firma),
            ("Person / Name:", self.v_person),
            ("Position / Zusatz:", self.v_abteilung_e),
            ("Straße / Hausnr.:", self.v_strasse),
            ("PLZ Ort:", self.v_plz_ort),
            ("Anrede:", self.v_anrede),
            ("Datum:", self.v_datum),
            ("Betreff:", self.v_betreff),
            ("E-Mail (optional):", self.v_mail_to),
        ]
        for row_idx, (label, var) in enumerate(fields):
            ttk.Label(f, text=label).grid(row=row_idx, column=0, sticky="w", pady=3, padx=(0, 8))
            ttk.Entry(f, textvariable=var).grid(row=row_idx, column=1, sticky="ew", pady=3)

        body_hdr = ttk.Frame(f)
        body_hdr.grid(row=len(fields), column=0, columnspan=2, sticky="ew", pady=(6, 2))
        ttk.Label(body_hdr, text="Brieftext / Mailtext (Platzhalter wie [bm_neuerPreis] nutzbar):").pack(side="left")
        ttk.Button(body_hdr, text="Text aus .docx / .txt laden...", command=self._import_body_text).pack(side="right")

        self.txt_body = scrolledtext.ScrolledText(f, height=11, wrap="word")
        self.txt_body.grid(row=len(fields) + 1, column=0, columnspan=2, sticky="nsew", pady=(2, 3))
        f.rowconfigure(len(fields) + 1, weight=1)

    def _import_body_text(self) -> None:
        init_dir = self.v_dir_import.get() or str(Path.home())
        p = filedialog.askopenfilename(
            initialdir=init_dir,
            title="Textvorlage (.docx / .txt) laden",
            filetypes=[("Word / Text", "*.docx *.txt"), ("Alle Dateien", "*.*")],
        )
        if not p:
            return
        try:
            content = read_text_from_file(Path(p))
            self.txt_body.delete("1.0", "end")
            self.txt_body.insert("1.0", content)
            self.var_status.set(f"Text geladen aus: {Path(p).name}")
            write_log("INFO", f"Brieftext importiert aus {p}")
        except Exception as exc:
            messagebox.showerror("Import-Fehler", str(exc))
            write_log("ERROR", f"Textimport fehlgeschlagen ({p}): {exc}")

    def _build_tab_serie(self) -> None:
        f = self.tab_serie
        f.columnconfigure(1, weight=1)
        f.rowconfigure(4, weight=1)

        self.v_use_serie = tk.BooleanVar(value=False)
        self.v_import_file = tk.StringVar()
        self.v_filter_col = tk.StringVar(value="Alle Spalten")
        self.v_filter_text = tk.StringVar()

        ttk.Checkbutton(
            f, text="Serienbrief-Modus aktiv (nutzt CSV/Excel statt Einzelbrief-Empfänger)", variable=self.v_use_serie
        ).grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 6))

        ttk.Label(f, text="CSV/Excel-Datei:").grid(row=1, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(f, textvariable=self.v_import_file).grid(row=1, column=1, sticky="ew")
        ttk.Button(f, text="Importieren...", command=self._browse_import_file).grid(row=1, column=2, padx=(6, 0))

        flt_bar = ttk.Frame(f)
        flt_bar.grid(row=2, column=0, columnspan=3, sticky="ew", pady=(8, 2))
        ttk.Label(flt_bar, text="Filter:").pack(side="left", padx=(0, 6))
        self.cmb_filter_col = ttk.Combobox(
            flt_bar, textvariable=self.v_filter_col, state="readonly", width=18, values=["Alle Spalten"]
        )
        self.cmb_filter_col.pack(side="left", padx=(0, 6))
        self.cmb_filter_col.bind("<<ComboboxSelected>>", lambda _e: self._apply_filter())

        ent_flt = ttk.Entry(flt_bar, textvariable=self.v_filter_text, width=28)
        ent_flt.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ent_flt.bind("<KeyRelease>", lambda _e: self._apply_filter())
        ttk.Button(flt_bar, text="Filter löschen", command=self._clear_filter).pack(side="left")

        sel_bar = ttk.Frame(f)
        sel_bar.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(4, 4))
        ttk.Button(sel_bar, text="Alle an", command=self._select_all_records).pack(side="left", padx=(0, 4))
        ttk.Button(sel_bar, text="Alle aus", command=self._deselect_all_records).pack(side="left", padx=(0, 10))
        ttk.Button(sel_bar, text="Gefilterte an", command=self._select_visible_records).pack(side="left", padx=(0, 4))
        ttk.Button(sel_bar, text="Gefilterte aus", command=self._deselect_visible_records).pack(side="left", padx=(0, 10))
        ttk.Label(sel_bar, text="Klick auf Zeile schaltet ☑ / ☐ um.").pack(side="left")

        tree_wrap = ttk.Frame(f)
        tree_wrap.grid(row=4, column=0, columnspan=3, sticky="nsew")
        tree_wrap.columnconfigure(0, weight=1)
        tree_wrap.rowconfigure(0, weight=1)

        self.tree = ttk.Treeview(tree_wrap, show="tree headings", height=12)
        self.tree.heading("#0", text="Aktiv")
        self.tree.column("#0", width=56, minwidth=56, stretch=False, anchor="center")
        self.tree.grid(row=0, column=0, sticky="nsew")

        ysb = ttk.Scrollbar(tree_wrap, orient="vertical", command=self.tree.yview)
        xsb = ttk.Scrollbar(tree_wrap, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")

        self.tree.bind("<ButtonRelease-1>", self._on_tree_click)

        self.var_rec_count = tk.StringVar(value="Keine Datensätze geladen.")
        ttk.Label(f, textvariable=self.var_rec_count).grid(row=5, column=0, columnspan=3, sticky="w", pady=(4, 0))

    def _update_rec_count_label(self) -> None:
        if not self.records:
            self.var_rec_count.set("Keine Datensätze geladen.")
            return
        self.var_rec_count.set(
            f"{len(self.selected_indices)} von {len(self.records)} ausgewählt | "
            f"Angezeigt (Filter): {len(self.visible_indices)}"
        )

    def _clear_filter(self) -> None:
        self.v_filter_col.set("Alle Spalten")
        self.v_filter_text.set("")
        self._apply_filter()

    def _apply_filter(self) -> None:
        if not self.records:
            self.visible_indices = []
            self._populate_tree()
            self._update_rec_count_label()
            return
        col = self.v_filter_col.get()
        needle = self.v_filter_text.get().strip().lower()
        if not needle:
            self.visible_indices = list(range(len(self.records)))
        else:
            vis = []
            for idx, rec in enumerate(self.records):
                if col == "Alle Spalten":
                    if any(needle in str(v).lower() for v in rec.values()):
                        vis.append(idx)
                else:
                    if needle in str(rec.get(col, "")).lower():
                        vis.append(idx)
            self.visible_indices = vis
        self._populate_tree()
        self._update_rec_count_label()

    def _on_tree_click(self, event) -> None:
        row_id = self.tree.identify_row(event.y)
        if not row_id:
            return
        try:
            idx = int(row_id)
        except ValueError:
            return
        if idx in self.selected_indices:
            self.selected_indices.remove(idx)
            self.tree.item(row_id, text="☐")
        else:
            self.selected_indices.add(idx)
            self.tree.item(row_id, text="☑")
        self._update_rec_count_label()

    def _select_all_records(self) -> None:
        if not self.records:
            return
        self.selected_indices = set(range(len(self.records)))
        for idx in self.visible_indices:
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☑")
        self._update_rec_count_label()

    def _deselect_all_records(self) -> None:
        if not self.records:
            return
        self.selected_indices.clear()
        for idx in self.visible_indices:
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☐")
        self._update_rec_count_label()

    def _select_visible_records(self) -> None:
        for idx in self.visible_indices:
            self.selected_indices.add(idx)
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☑")
        self._update_rec_count_label()

    def _deselect_visible_records(self) -> None:
        for idx in self.visible_indices:
            self.selected_indices.discard(idx)
            if self.tree.exists(str(idx)):
                self.tree.item(str(idx), text="☐")
        self._update_rec_count_label()

    def _build_tab_anhang(self) -> None:
        f = self.tab_anhang
        f.columnconfigure(1, weight=1)
        f.rowconfigure(1, weight=1)

        ttk.Label(f, text="Anlagen (werden ohne Kopf-/Fußzeile & Seitenzahl angehängt):").grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 6)
        )
        self.lst_anhang = tk.Listbox(f, height=8)
        self.lst_anhang.grid(row=1, column=0, columnspan=2, sticky="nsew")
        ab = ttk.Frame(f)
        ab.grid(row=1, column=2, sticky="n", padx=(8, 0))
        ttk.Button(ab, text="Hinzufügen...", command=self._add_attachment).pack(fill="x", pady=(0, 4))
        ttk.Button(ab, text="Entfernen", command=self._remove_attachment).pack(fill="x")

        self.v_num_anhang = tk.BooleanVar(value=False)
        ttk.Checkbutton(f, text="Anlagen mitnummerieren (Kopf-/Fußzeile behalten)", variable=self.v_num_anhang).grid(
            row=2, column=0, columnspan=3, sticky="w", pady=(6, 2)
        )

        self.v_center_anhang = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            f,
            text="Anlagen vertikal mittig ausrichten (PageSetup.VerticalAlignment)",
            variable=self.v_center_anhang,
        ).grid(row=3, column=0, columnspan=3, sticky="w", pady=(0, 12))

        self.v_out_pdf = tk.BooleanVar(value=True)
        self.v_out_print = tk.BooleanVar(value=False)
        self.v_out_mail = tk.BooleanVar(value=False)
        self.v_pdf_dir = tk.StringVar()

        ttk.Label(f, text="PDF-Exportordner:").grid(row=4, column=0, sticky="w", padx=(0, 8))
        ttk.Entry(f, textvariable=self.v_pdf_dir).grid(row=4, column=1, sticky="ew")
        ttk.Button(f, text="Wählen...", command=self._browse_pdf_dir).grid(row=4, column=2, padx=(6, 0))

        opts = ttk.Frame(f)
        opts.grid(row=5, column=0, columnspan=3, sticky="w", pady=(10, 0))
        ttk.Checkbutton(opts, text="Als PDF speichern", variable=self.v_out_pdf).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(opts, text="Direkt drucken", variable=self.v_out_print).pack(side="left", padx=(0, 16))
        ttk.Checkbutton(
            opts, text="Direkt per Outlook senden (aus mailvorlage.oft)", variable=self.v_out_mail
        ).pack(side="left")

        mail_tpl_path = (self.db_path.parent / MAIL_TEMPLATE_FILENAME) if self.db_path else Path(MAIL_TEMPLATE_FILENAME)
        ttk.Label(
            f,
            text=f"Mailvorlage erwartet unter: {mail_tpl_path}",
            foreground="#555555",
        ).grid(row=6, column=0, columnspan=3, sticky="w", pady=(8, 0))

    def _build_tab_cfg(self) -> None:
        f = self.tab_cfg
        f.columnconfigure(1, weight=1)

        self.v_me_name = tk.StringVar()
        self.v_me_pos = tk.StringVar()
        self.v_me_abt = tk.StringVar()
        self.v_me_tel = tk.StringVar()
        self.v_me_fax = tk.StringVar()
        self.v_me_mail = tk.StringVar()
        self.v_dir_import = tk.StringVar()
        self.v_dir_anhang = tk.StringVar()

        ttk.Label(f, text="Persönlicher Briefkopf-Block (gespeichert in me.db)", font=("Segoe UI", 9, "bold")).grid(
            row=0, column=0, columnspan=3, sticky="w", pady=(0, 6)
        )
        rows = [
            ("Name (Ansprechpartner):", self.v_me_name),
            ("Position / Funktion:", self.v_me_pos),
            ("Abteilung:", self.v_me_abt),
            ("Telefonnummer:", self.v_me_tel),
            ("Faxnummer:", self.v_me_fax),
            ("E-Mail-Adresse:", self.v_me_mail),
            ("Standardordner CSV/Excel:", self.v_dir_import),
            ("Standardordner Anlagen:", self.v_dir_anhang),
        ]
        for idx, (label, var) in enumerate(rows, start=1):
            ttk.Label(f, text=label).grid(row=idx, column=0, sticky="w", pady=3, padx=(0, 8))
            ttk.Entry(f, textvariable=var).grid(row=idx, column=1, sticky="ew", pady=3)
            if "Standardordner" in label:
                ttk.Button(
                    f, text="...", width=4, command=lambda v=var: self._browse_dir_into(v)
                ).grid(row=idx, column=2, padx=(6, 0))

        ttk.Separator(f, orient="horizontal").grid(row=10, column=0, columnspan=3, sticky="ew", pady=12)
        ttk.Label(f, text=f"Aktive me.db: {self.db_path}").grid(row=11, column=0, columnspan=3, sticky="w")
        ttk.Label(f, text=f"Aktive vorlage.docm: {self.tpl_path}").grid(row=12, column=0, columnspan=3, sticky="w")
        ttk.Label(f, text=f"Lokales Log (PC): {DEFAULT_LOG_PATH}").grid(row=13, column=0, columnspan=3, sticky="w")
        ttk.Button(
            f,
            text="Pfade zu me.db / vorlage.docm ändern...",
            command=lambda: self._ensure_configuration(
                force_dialog=True, reason="Pfade zu me.db und vorlage.docm anpassen:"
            ),
        ).grid(row=14, column=0, columnspan=3, sticky="w", pady=(10, 0))

    def _browse_dir_into(self, var: tk.StringVar) -> None:
        d = filedialog.askdirectory(initialdir=var.get() or str(Path.home()))
        if d:
            var.set(d)

    def _browse_pdf_dir(self) -> None:
        self._browse_dir_into(self.v_pdf_dir)

    def _load_records_from_path(self, file_path: Path, activate_serie: bool = True) -> None:
        self.records = read_records(file_path)
        self.selected_indices = set(range(len(self.records)))
        self.visible_indices = list(range(len(self.records)))
        cols = list(self.records[0].keys()) if self.records else []
        self.cmb_filter_col["values"] = ["Alle Spalten"] + cols
        self.v_filter_col.set("Alle Spalten")
        self.v_filter_text.set("")
        self._populate_tree()
        if activate_serie:
            self.v_use_serie.set(True)
        self._update_rec_count_label()
        write_log("INFO", f"{len(self.records)} Datensätze importiert aus {file_path}")

    def _browse_import_file(self) -> None:
        init_dir = self.v_dir_import.get() or str(Path.home())
        p = filedialog.askopenfilename(
            initialdir=init_dir,
            filetypes=[("Tabellen (CSV/Excel)", "*.csv *.xlsx *.xlsm"), ("Alle Dateien", "*.*")],
        )
        if not p:
            return
        self.v_import_file.set(p)
        try:
            self._load_records_from_path(Path(p), activate_serie=True)
        except Exception as exc:
            messagebox.showerror("Import-Fehler", str(exc))
            write_log("ERROR", f"Import-Fehler bei {p}: {exc}")

    def _populate_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        if not self.records:
            self.tree["columns"] = []
            return
        cols = list(self.records[0].keys())
        self.tree["columns"] = cols
        self.tree.heading("#0", text="Aktiv")
        self.tree.column("#0", width=56, minwidth=56, stretch=False, anchor="center")
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=125, anchor="w")
        for idx in self.visible_indices:
            rec = self.records[idx]
            mark = "☑" if idx in self.selected_indices else "☐"
            self.tree.insert("", "end", iid=str(idx), text=mark, values=[rec.get(c, "") for c in cols])

    def _add_attachment(self) -> None:
        init_dir = self.v_dir_anhang.get() or str(Path.home())
        paths = filedialog.askopenfilenames(
            initialdir=init_dir,
            filetypes=[("Anlagen", "*.pdf *.docx *.doc *.jpg *.jpeg *.png *.bmp"), ("Alle Dateien", "*.*")],
        )
        for p in paths:
            path_obj = Path(p)
            self.attachments.append(path_obj)
            self.lst_anhang.insert("end", path_obj.name)

    def _remove_attachment(self) -> None:
        sel = self.lst_anhang.curselection()
        if not sel:
            return
        idx = sel[0]
        self.lst_anhang.delete(idx)
        del self.attachments[idx]

    def _load_settings_into_ui(self) -> None:
        cfg = self.db.get_all() if self.db else {}
        self.v_me_name.set(cfg.get("me_name", ""))
        self.v_me_pos.set(cfg.get("me_pos", ""))
        self.v_me_abt.set(cfg.get("me_abt", ""))
        self.v_me_tel.set(cfg.get("me_tel", ""))
        self.v_me_fax.set(cfg.get("me_fax", "--"))
        self.v_me_mail.set(cfg.get("me_mail", ""))
        self.v_dir_import.set(cfg.get("dir_import", ""))
        self.v_dir_anhang.set(cfg.get("dir_anhang", ""))
        self.v_pdf_dir.set(cfg.get("dir_pdf", ""))
        self.v_num_anhang.set(cfg.get("num_anhang", "0") == "1")
        self.v_center_anhang.set(cfg.get("center_anhang", "0") == "1")
        last_imp = cfg.get("last_import_file", "")
        if last_imp:
            self.v_import_file.set(last_imp)
            imp_path = Path(last_imp)
            if imp_path.exists():
                try:
                    self._load_records_from_path(imp_path, activate_serie=False)
                except Exception as exc:
                    write_log("WARN", f"Letzte Tabelle konnte nicht automatisch geladen werden ({imp_path}): {exc}")

    def _save_settings_from_ui(self) -> None:
        if not self.db_path or not self.db_path.parent.exists():
            if not self._ensure_configuration(
                force_dialog=True, reason="me.db ist nicht erreichbar. Bitte Pfad aktualisieren:"
            ):
                return
        self.db.set_many(
            {
                "me_name": self.v_me_name.get(),
                "me_pos": self.v_me_pos.get(),
                "me_abt": self.v_me_abt.get(),
                "me_tel": self.v_me_tel.get(),
                "me_fax": self.v_me_fax.get(),
                "me_mail": self.v_me_mail.get(),
                "dir_import": self.v_dir_import.get(),
                "dir_anhang": self.v_dir_anhang.get(),
                "dir_pdf": self.v_pdf_dir.get(),
                "num_anhang": "1" if self.v_num_anhang.get() else "0",
                "center_anhang": "1" if self.v_center_anhang.get() else "0",
                "last_import_file": self.v_import_file.get(),
            }
        )
        self.var_status.set("Einstellungen in me.db gespeichert.")
        write_log("INFO", "Persönliche Einstellungen in me.db gespeichert.")

    def _request_stop(self) -> None:
        if self._is_running:
            self._stop_requested = True
            self.btn_stop.configure(state="disabled")
            self.var_status.set("Stopp angefordert – breche nach aktuellem Durchlauf ab...")
            write_log("INFO", "Abbruch durch Benutzer angefordert.")

    def _run_generation(self) -> None:
        if self._is_running:
            return

        need_word = self.v_out_pdf.get() or self.v_out_print.get()
        need_mail = self.v_out_mail.get()

        if not need_word and not need_mail:
            messagebox.showwarning("Keine Ausgabe", "Bitte PDF, Druck oder Outlook-Versand auswählen.")
            return

        if need_word and (not self.tpl_path or not self.tpl_path.exists()):
            if not self._ensure_configuration(
                force_dialog=True, reason="vorlage.docm ist nicht erreichbar. Bitte Pfad aktualisieren:"
            ):
                return

        pdf_dir = Path(self.v_pdf_dir.get().strip()) if self.v_pdf_dir.get().strip() else None
        if self.v_out_pdf.get() and pdf_dir is None:
            messagebox.showwarning("Kein Zielordner", "Bitte einen PDF-Exportordner auswählen.")
            return

        mail_tpl_path = (self.db_path.parent / MAIL_TEMPLATE_FILENAME) if self.db_path else None
        if need_mail and (not mail_tpl_path or not mail_tpl_path.exists()):
            messagebox.showwarning(
                "Mailvorlage fehlt",
                f"Die Datei '{MAIL_TEMPLATE_FILENAME}' wurde im Ordner von me.db nicht gefunden:\n{mail_tpl_path}",
            )
            return

        self._save_settings_from_ui()
        body_text = self.txt_body.get("1.0", "end-1c").strip()
        betreff = self.v_betreff.get().strip()
        datum = self.v_datum.get().strip()
        anlage_names = ", ".join(p.stem for p in self.attachments)

        base_data = {
            "bm_Bearbeiter": self.v_me_name.get().strip(),
            "bm_GrussName": self.v_me_name.get().strip(),
            "bm_Position": self.v_me_pos.get().strip(),
            "bm_Abteilung": self.v_me_abt.get().strip(),
            "bm_Telefon": self.v_me_tel.get().strip(),
            "bm_Fax": self.v_me_fax.get().strip() or "--",
            "bm_EMail": self.v_me_mail.get().strip(),
            "bm_Datum": datum,
            "bm_Betreff": betreff,
            "bm_Text": body_text,
            "bm_Anlage": f"Anlage: {anlage_names}" if anlage_names else "",
            "bm_Anlagen": f"Anlage: {anlage_names}" if anlage_names else "",
            "bm_neuerPreis": "",
            "bm_AlterPreis": "",
            "bm_Steigerung_Prozent": "",
        }

        jobs = []
        if self.v_use_serie.get():
            if not self.records:
                messagebox.showwarning("Keine Daten", "Im Serienbrief-Modus bitte zuerst eine CSV/Excel-Datei laden.")
                return
            chosen = [rec for i, rec in enumerate(self.records) if i in self.selected_indices]
            if not chosen:
                messagebox.showwarning("Keine Auswahl", "Bitte mindestens einen Datensatz ankreuzen (☑).")
                return
            for rec in chosen:
                d = dict(base_data)
                d["bm_Anschrift"] = build_address_block(rec)
                d["bm_Anrede"] = build_salutation(rec)
                d["bm_neuerPreis"] = format_eur(pick_value(rec, "NeuerPreis", "Neuer Preis", "bm_neuerPreis"))
                d["bm_AlterPreis"] = format_eur(pick_value(rec, "AlterPreis", "Alter Preis", "bm_AlterPreis"))
                d["bm_Steigerung_Prozent"] = format_percent(
                    pick_value(rec, "Steigerung_Prozent", "Steigerung", "Erhoehung", "bm_Steigerung_Prozent")
                )
                label = pick_value(rec, "Firma", "Person", "Name", "Nachname", "Vorname") or "Empfaenger"
                mail_to = pick_value(rec, "Mail", "EMail", "E-Mail")
                d["bm_Mail"] = mail_to
                jobs.append((label, d, mail_to))
        else:
            d = dict(base_data)
            lines = [
                self.v_firma.get().strip(),
                self.v_person.get().strip(),
                self.v_abteilung_e.get().strip(),
                self.v_strasse.get().strip(),
                self.v_plz_ort.get().strip(),
            ]
            d["bm_Anschrift"] = "\r".join([ln for ln in lines if ln])
            d["bm_Anrede"] = self.v_anrede.get().strip()
            mail_to = self.v_mail_to.get().strip()
            d["bm_Mail"] = mail_to
            label = self.v_firma.get().strip() or self.v_person.get().strip() or "Einzelbrief"
            jobs.append((label, d, mail_to))

        self._is_running = True
        self._stop_requested = False
        self.progress.configure(maximum=len(jobs), value=0)
        self.btn_run.configure(state="disabled")
        self.btn_save.configure(state="disabled")
        self.btn_stop.configure(state="normal")

        done_count = 0
        cancelled = False

        try:
            word_ctx = WordEngine(self.tpl_path) if need_word else None
            if word_ctx is not None:
                word_ctx.__enter__()
            try:
                for idx, (label, d, mail_to) in enumerate(jobs, start=1):
                    if self._stop_requested:
                        cancelled = True
                        break
                    prefix = f"{idx:03d}_" if self.v_use_serie.get() else ""
                    fname = sanitize_filename(f"{prefix}{betreff}_{label}_{datum}") + ".pdf"
                    pdf_path = (pdf_dir / fname) if (pdf_dir and self.v_out_pdf.get()) else None
                    self.var_status.set(f"Verarbeite {idx}/{len(jobs)}: {label} ...")
                    self.update_idletasks()

                    if word_ctx is not None:
                        word_ctx.generate_letter(
                            data=d,
                            attachments=self.attachments,
                            number_attachments=self.v_num_anhang.get(),
                            center_attachments=self.v_center_anhang.get(),
                            pdf_output=pdf_path,
                            print_job=self.v_out_print.get(),
                        )

                    if need_mail:
                        mail_atts = list(self.attachments)
                        send_outlook_template_mail(
                            template_oft=mail_tpl_path,
                            mail_to=mail_to,
                            subject=betreff,
                            placeholders=d,
                            attachments=mail_atts,
                        )

                    done_count += 1
                    self.progress.configure(value=done_count)
                    self.update_idletasks()
                    write_log("INFO", f"Verarbeitet ({idx}/{len(jobs)}): {pdf_path or label} | Mail={need_mail}")
            finally:
                if word_ctx is not None:
                    word_ctx.__exit__(None, None, None)

            if cancelled:
                self.var_status.set(f"Gestoppt: {done_count} von {len(jobs)} Durchlauf/Durchläufen erledigt.")
                messagebox.showinfo("Gestoppt", f"Vorgang gestoppt ({done_count} von {len(jobs)} erledigt).")
            else:
                self.var_status.set(f"Fertig: {done_count} Eintrag/Einträge verarbeitet.")
                messagebox.showinfo("Fertig", f"{done_count} Eintrag/Einträge erfolgreich verarbeitet.")
        except Exception as exc:
            write_log("ERROR", f"Ausführung fehlgeschlagen: {exc}")
            self.var_status.set("Fehler aufgetreten (Details in pc.log).")
            messagebox.showerror("Fehler", str(exc))
        finally:
            self._is_running = False
            self._stop_requested = False
            self.btn_stop.configure(state="disabled")
            self.btn_run.configure(state="normal")
            self.btn_save.configure(state="normal")

    def _on_close(self) -> None:
        if self._is_running:
            self._stop_requested = True
        try:
            self._save_settings_from_ui()
        except Exception:
            pass
        self.destroy()


if __name__ == "__main__":
    try:
        app = DokuDingsApp()
        app.mainloop()
    except Exception as exc:
        tb = traceback.format_exc()
        write_log("FATAL", f"{exc}\n{tb}")
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Startfehler", f"{exc}\n\nDetails in:\n{DEFAULT_LOG_PATH}")
            root.destroy()
        except Exception:
            pass
