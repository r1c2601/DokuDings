from __future__ import annotations

import base64
import csv
import datetime
import gc
import html
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import uuid
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from db_core import get_log_path, resolve_company_images_dir

try:
    import pythoncom
    import win32com.client
    HAS_WIN32 = True
except ImportError:
    pythoncom = None
    win32com = None
    HAS_WIN32 = False

try:
    import win32api  # type: ignore
    HAS_WIN32API = True
except ImportError:
    win32api = None
    HAS_WIN32API = False

APP_NAME = "DokuDings"
DEFAULT_LOG_PATH = get_log_path()
ICO_ICON_FILENAME = "piepmatz_button.ico"
MAIL_TEMPLATE_FILENAME = "mailvorlage.oft"
SIGNATURE_MARKER = "[bm_Unterschrift]"
SIGNATURE_BOOKMARK = "bm_Unterschrift"
LOGO_MARKER = "[bm_Logo]"
LOGO_BOOKMARK = "bm_Logo"

DEFAULT_LOGO_HEIGHT_PT = 46.0
DEFAULT_LOGO_MAX_WIDTH_PT = 260.0
DEFAULT_SIGNATURE_HEIGHT_PT = 38.0
DEFAULT_SIGNATURE_MAX_WIDTH_PT = 160.0

HEADER_FOOTER_BLOCK_KEYS = (
    "bm_Absenderzeile",
    "bm_Fuss_Links",
    "bm_Fuss_Mitte",
    "bm_Fuss_Rechts",
)

VIRTUAL_PRINTER_KEYWORDS = (
    "onenote",
    "microsoft print to pdf",
    "adobe pdf",
    "foxit",
    "cutepdf",
    "bullzip",
    "do-pdf",
    "dopdf",
    "snagit",
    "fax",
    "xps",
    "send to",
)

COM_CALL_REJECTED_CODES = {-2147418111, 0x80010001}

# Einfacher RAM-Cache für Logos/Signaturen (Schlüssel: (resolved_path, mtime_ns))
_IMAGE_BYTES_CACHE: dict[tuple[str, int], bytes] = {}


def clear_image_cache() -> None:
    _IMAGE_BYTES_CACHE.clear()


def _read_image_cached(path: Path) -> bytes:
    resolved = path.resolve()
    stat = resolved.stat()
    key = (str(resolved), stat.st_mtime_ns)
    cached = _IMAGE_BYTES_CACHE.get(key)
    if cached is not None:
        return cached
    data = resolved.read_bytes()
    _IMAGE_BYTES_CACHE[key] = data
    return data


def _extract_com_hresult(exc: BaseException) -> int | None:
    args = getattr(exc, "args", None)
    if isinstance(args, (list, tuple)) and args:
        first = args[0]
        if isinstance(first, int):
            return first
    hresult = getattr(exc, "hresult", None)
    if isinstance(hresult, int):
        return hresult
    return None


def _com_retry(func, *args, retries: int = 5, base_delay: float = 0.25, **kwargs):
    last_exc: BaseException | None = None
    for attempt in range(retries):
        try:
            return func(*args, **kwargs)
        except Exception as exc:
            last_exc = exc
            hr = _extract_com_hresult(exc)
            if hr not in COM_CALL_REJECTED_CODES or attempt >= retries - 1:
                raise
            delay = base_delay * (attempt + 1)
            write_log(
                "WARN",
                f"Word-COM busy (RPC_E_CALL_REJECTED), Retry {attempt + 1}/{retries - 1} in {delay:.2f}s",
            )
            time.sleep(delay)
    if last_exc is not None:
        raise last_exc
    return None


def _create_temp_pdf_path(target_pdf: Path) -> Path:
    fd, tmp_name = tempfile.mkstemp(prefix=".dokudings_merge_", suffix=".pdf", dir=str(target_pdf.parent))
    os.close(fd)
    return Path(tmp_name)


def _merge_pdf_attachments(main_pdf: Path, pdf_attachments: list[Path]) -> None:
    """Hängt PDF-Anlagen verlustfrei und atomar an main_pdf an (pypdf/PyPDF2 oder fitz)."""
    valid_pdfs = [p for p in pdf_attachments if p and p.exists() and p.suffix.lower() == ".pdf"]
    if not valid_pdfs:
        return

    # 1. Versuch: pypdf / PyPDF2
    writer = None
    reader_cls = None
    try:
        from pypdf import PdfReader, PdfWriter  # type: ignore

        writer = PdfWriter()
        reader_cls = PdfReader
    except ImportError:
        try:
            from PyPDF2 import PdfReader, PdfWriter  # type: ignore

            writer = PdfWriter()
            reader_cls = PdfReader
        except ImportError:
            writer = None
            reader_cls = None

    if writer is not None and reader_cls is not None:
        tmp_out = _create_temp_pdf_path(main_pdf)
        try:
            main_reader = reader_cls(str(main_pdf))
            for page in main_reader.pages:
                writer.add_page(page)
            for att_pdf in valid_pdfs:
                try:
                    att_reader = reader_cls(str(att_pdf))
                    for page in att_reader.pages:
                        writer.add_page(page)
                except Exception as exc:
                    write_log("WARN", f"PDF-Anhang konnte nicht gemerged werden ({att_pdf.name}): {exc}")
            with tmp_out.open("wb") as f:
                writer.write(f)
            os.replace(str(tmp_out), str(main_pdf))
            return
        except Exception as exc:
            write_log("WARN", f"pypdf/PyPDF2 PDF-Merge fehlgeschlagen, versuche PyMuPDF: {exc}")
            tmp_out.unlink(missing_ok=True)

    # 2. Versuch: PyMuPDF (fitz)
    tmp_out = _create_temp_pdf_path(main_pdf)
    try:
        import fitz  # type: ignore

        doc = fitz.open(str(main_pdf))
        try:
            for att_pdf in valid_pdfs:
                try:
                    src = fitz.open(str(att_pdf))
                    try:
                        doc.insert_pdf(src)
                    finally:
                        src.close()
                except Exception as exc:
                    write_log("WARN", f"PDF-Anhang konnte nicht gemerged werden ({att_pdf.name}): {exc}")
            doc.save(str(tmp_out))
        finally:
            doc.close()
        os.replace(str(tmp_out), str(main_pdf))
        return
    except ImportError:
        tmp_out.unlink(missing_ok=True)
        write_log(
            "WARN",
            "Kein PDF-Merge-Paket (pypdf/PyPDF2/fitz) installiert – PDF-Anhänge wurden nicht an das PDF angehängt.",
        )
    except Exception as exc:
        tmp_out.unlink(missing_ok=True)
        write_log("WARN", f"PyMuPDF PDF-Merge fehlgeschlagen: {exc}")


def list_physical_printers() -> list[str]:
    """
    Ermittelt installierte Drucker unter Windows primär über win32print
    (inkl. Offline-/Netzwerkdrucker, ohne PowerShell-Hänger) und fällt bei Bedarf
    auf Get-Printer zurück.
    """
    if sys.platform != "win32":
        return []

    names: list[str] = []
    try:
        import win32print  # type: ignore

        flags = win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS
        for info in win32print.EnumPrinters(flags, None, 2):
            name = str(info.get("pPrinterName") or "").strip()
            driver = str(info.get("pDriverName") or "").lower()
            port = str(info.get("pPortName") or "").lower()
            if not name:
                continue
            if port.startswith(("portprompt", "nul:", "shrfax", "xpsport")):
                continue
            combined = f"{name.lower()} {driver} {port}"
            if any(kw in combined for kw in VIRTUAL_PRINTER_KEYWORDS):
                continue
            if name not in names:
                names.append(name)
        if names:
            return sorted(names, key=str.lower)
    except Exception as exc:
        write_log("WARN", f"win32print EnumPrinters fehlgeschlagen, nutze PowerShell-Fallback: {exc}")

    cmd = [
        "powershell",
        "-NoProfile",
        "-NonInteractive",
        "-Command",
        (
            "$ErrorActionPreference='SilentlyContinue'; "
            "Get-Printer | Select-Object Name,DriverName,PortName,Attributes | ConvertTo-Json -Compress"
        ),
    ]
    try:
        proc = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            timeout=12,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        raw = (proc.stdout or "").strip()
        if not raw:
            write_log("WARN", f"Get-Printer leer. stderr={proc.stderr!r}")
            return []
        parsed = json.loads(raw)
        entries = parsed if isinstance(parsed, list) else [parsed]
        for e in entries:
            if not isinstance(e, dict):
                continue
            name = str(e.get("Name") or "").strip()
            driver = str(e.get("DriverName") or "").lower()
            port = str(e.get("PortName") or "").lower()
            attrs = int(e.get("Attributes") or 0)
            if not name:
                continue
            if port.startswith(("portprompt", "nul:", "shrfax", "xpsport")):
                continue
            combined = f"{name.lower()} {driver} {port}"
            if any(kw in combined for kw in VIRTUAL_PRINTER_KEYWORDS):
                continue
            _ = attrs
            if name not in names:
                names.append(name)
        return sorted(names, key=str.lower)
    except Exception as exc:
        write_log("WARN", f"Physische Drucker konnten nicht abgefragt werden: {exc}")
        return []


def resolve_logo_path(
    logo_filename: str | None,
    data_db_path: Path | None = None,
    me_db_path: Path | None = None,
) -> Path | None:
    if not logo_filename or not str(logo_filename).strip():
        return None
    raw = Path(str(logo_filename).strip())
    if raw.is_absolute() and raw.exists():
        return raw

    candidates: list[Path] = [
        resolve_company_images_dir(data_db_path) / raw.name,
    ]
    if data_db_path:
        candidates.append(data_db_path.parent / "company_images" / raw.name)
    if me_db_path:
        candidates.append(me_db_path.parent / "company_images" / raw.name)
        candidates.append(me_db_path.parent / "images" / raw.name)
    candidates.append(resource_path(raw.name))

    for c in candidates:
        if c.exists() and c.is_file():
            return c
    return None


def resource_path(relative_name: str) -> Path:
    base_dir = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base_dir / relative_name


def write_log(level: str, message: str, log_path: Path | None = None) -> None:
    target = log_path or get_log_path()
    try:
        target.parent.mkdir(parents=True, exist_ok=True)
        ts = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with target.open("a", encoding="utf-8") as f:
            f.write(f"[{ts}] [{level}] {message}\n")
    except OSError:
        pass


def read_text_from_file(file_path: Path) -> str:
    ext = file_path.suffix.lower()
    if ext == ".txt":
        for enc in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                return file_path.read_text(encoding=enc)
            except UnicodeDecodeError:
                continue
        raise ValueError("TXT-Kodierung konnte nicht erkannt werden.")
    if ext == ".docx":
        with zipfile.ZipFile(file_path, "r") as zf:
            xml_bytes = zf.read("word/document.xml")
        root = ET.fromstring(xml_bytes)
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paragraphs = []
        for p in root.findall(".//w:body/w:p", ns):
            texts = [t.text for t in p.findall(".//w:t", ns) if t.text]
            paragraphs.append("".join(texts))
        return "\n".join(paragraphs).strip()
    raise ValueError(f"Nicht unterstütztes Textformat: {ext} (erlaubt: .docx, .txt)")


def format_eur(value: str) -> str:
    if value is None:
        return ""
    s = str(value).strip()
    if not s or "€" in s:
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
    if not s or "%" in s:
        return s
    cleaned = s.replace(",", ".")
    try:
        num = float(cleaned)
        if 0 < abs(num) < 1:
            num *= 100.0
        return f"{num:.1f} %".replace(".", ",")
    except ValueError:
        return s


def sanitize_filename(name: str) -> str:
    cleaned = re.sub(r'[\\/*?:"<>|]+', "_", name.strip())
    cleaned = re.sub(r"\s+", "_", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip("_")
    return cleaned[:120] or "Brief"


def resolve_subject_fallback(placeholders: dict[str, str], subject: str | None) -> str:
    for candidate in (
        subject,
        placeholders.get("bm_Betreff"),
        placeholders.get("Betreff"),
        placeholders.get("subject"),
    ):
        if candidate and str(candidate).strip():
            return str(candidate).strip()

    firma = (placeholders.get("bm_Anschrift") or "").splitlines()[0].strip() if placeholders.get("bm_Anschrift") else ""
    datum = (placeholders.get("bm_Datum") or "").strip()
    parts = [p for p in (firma, datum) if p]
    fallback = f"Mitteilung – {' – '.join(parts)}" if parts else "Mitteilung"
    write_log("WARN", f"Leerer Betreff abgefangen; Fallback verwendet: '{fallback}'")
    return fallback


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
    for r in raw_rows[header_idx + 1 :]:
        vals = [c.strip() for c in r]
        if not any(vals):
            continue
        first_cell = vals[0].lower() if vals else ""
        if first_cell.startswith(("gesamt", "summe", "hinweis")):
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
    if ext in (".xlsx", ".xlsm"):
        import openpyxl

        wb = openpyxl.load_workbook(file_path, data_only=True, read_only=True)
        ws = wb.active
        raw_rows = [
            ["" if cell is None else str(cell).strip() for cell in r]
            for r in ws.iter_rows(values_only=True)
        ]
        wb.close()
        return _rows_to_records(raw_rows)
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
    if hausnr and hausnr.lower() not in str(strasse).lower():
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
    signature_path: Path | None = None,
    logo_path: Path | None = None,
    logo_height_pt: float = DEFAULT_LOGO_HEIGHT_PT,
) -> None:
    if not HAS_WIN32 or win32com is None:
        raise RuntimeError("pywin32 ist nicht installiert.")
    if not template_oft.exists():
        raise FileNotFoundError(
            f"Outlook-Vorlage nicht gefunden: {template_oft}\n"
            f"Bitte '{MAIL_TEMPLATE_FILENAME}' zentral oder im Ordner von me.db ablegen."
        )
    if not mail_to or not mail_to.strip():
        raise ValueError("Keine Empfänger-E-Mail-Adresse angegeben.")

    resolved_subject = resolve_subject_fallback(placeholders, subject)
    logo_h_px = max(16, min(160, int(round(float(logo_height_pt)))))

    base_placeholders = {
        "bm_Anrede": "",
        "bm_Text": "",
        "bm_Anlage": "",
        "bm_Anlagen": "",
        "bm_GrussName": "",
        "bm_Bearbeiter": "",
        "bm_Betreff": resolved_subject,
        "bm_Datum": "",
        "bm_Mail": mail_to.strip(),
        "bm_neuerPreis": "",
        "bm_AlterPreis": "",
        "bm_Steigerung_Prozent": "",
        "bm_Absenderzeile": "",
        "bm_Fuss_Links": "",
        "bm_Fuss_Mitte": "",
        "bm_Fuss_Rechts": "",
    }
    for k, v in (placeholders or {}).items():
        base_placeholders[k] = "" if v is None else str(v)

    if not base_placeholders.get("bm_Anlagen") and base_placeholders.get("bm_Anlage"):
        base_placeholders["bm_Anlagen"] = base_placeholders["bm_Anlage"]
    if not base_placeholders.get("bm_GrussName") and base_placeholders.get("bm_Bearbeiter"):
        base_placeholders["bm_GrussName"] = base_placeholders["bm_Bearbeiter"]
    if not base_placeholders.get("bm_Betreff"):
        base_placeholders["bm_Betreff"] = resolved_subject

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
            final_subject = cur_subj.replace("[bm_Betreff]", base_placeholders["bm_Betreff"]).strip() or resolved_subject
        else:
            final_subject = resolved_subject

        html_body = mail.HTMLBody or ""
        text_body = mail.Body or ""

        ordered_keys = ["bm_Text"] + [k for k in base_placeholders if k != "bm_Text"]

        replaced_text_in_html = False
        for key in ordered_keys:
            val = (
                (base_placeholders.get(key) or "").strip()
                if key in HEADER_FOOTER_BLOCK_KEYS
                else base_placeholders.get(key, "")
            )
            needle = f"[{key}]"
            norm_txt = val.replace("\r\n", "\n").replace("\r", "\n")
            html_val = "<br>".join(html.escape(line) for line in norm_txt.split("\n")) if norm_txt else ""

            if html_body:
                html_body, did_rep = _replace_html_marker(html_body, needle, html_val)
                if did_rep and key == "bm_Text":
                    replaced_text_in_html = True

            if needle in text_body:
                text_body = text_body.replace(needle, norm_txt)

        # Logo: strikt inline per cid (niemals als normale Anlage mit Büroklammer!)
        cid_logo = "dokudings_logo_inline"
        if logo_path and logo_path.exists():
            try:
                logo_bytes = _read_image_cached(logo_path)
                logo_b64 = base64.b64encode(logo_bytes).decode("ascii")
                ext = logo_path.suffix.lower().lstrip(".") or "png"
                mime = "jpeg" if ext in ("jpg", "jpeg") else ext
                logo_html = (
                    f'<img src="cid:{cid_logo}" alt="Logo" '
                    f'style="max-height:{logo_h_px}px;max-width:260px;width:auto;height:auto;">'
                )
                att_logo = mail.Attachments.Add(str(logo_path))
                try:
                    att_logo.PropertyAccessor.SetProperty(
                        "http://schemas.microsoft.com/mapi/proptag/0x3712001F", cid_logo
                    )
                except Exception:
                    logo_html = (
                        f'<img src="data:image/{mime};base64,{logo_b64}" alt="Logo" '
                        f'style="max-height:{logo_h_px}px;max-width:260px;width:auto;height:auto;">'
                    )
            except Exception as exc:
                write_log("WARN", f"Inline-Logo konnte nicht eingebettet werden ({logo_path.name}): {exc}")
                logo_html = ""
        else:
            logo_html = ""

        if html_body:
            html_body, _ = _replace_html_marker(html_body, LOGO_MARKER, logo_html)

        # Unterschrift
        if signature_path and signature_path.exists():
            sig_bytes = _read_image_cached(signature_path)
            ext = signature_path.suffix.lower().lstrip(".") or "png"
            mime = "jpeg" if ext in ("jpg", "jpeg") else ext
            b64 = base64.b64encode(sig_bytes).decode("ascii")
            sig_html = (
                f'<img src="data:image/{mime};base64,{b64}" alt="Unterschrift" '
                f'style="max-height:42px;max-width:220px;width:auto;height:auto;">'
            )
        else:
            sig_html = ""

        if html_body:
            html_body, _ = _replace_html_marker(html_body, SIGNATURE_MARKER, sig_html)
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
            text_body = text_body.replace(SIGNATURE_MARKER, "").replace(LOGO_MARKER, "")
            if norm_txt and "[bm_Text]" not in (mail.Body or ""):
                mail.Body = f"{norm_txt}\n\n{text_body}".strip()
            else:
                mail.Body = text_body

        for att in attachments:
            if att and att.exists():
                mail.Attachments.Add(str(att))

        mail.Subject = final_subject
        write_log("INFO", f"Outlook-Mail wird gesendet an {mail.To} | Betreff='{mail.Subject}'")
        mail.Send()
    finally:
        mail = None
        outlook = None
        gc.collect()


class WordEngine:
    def __init__(self, template_path: Path):
        self.template_path = Path(template_path)
        self.word = None
        self._com_initialized = False
        self._temp_dir: Path | None = None
        self._working_template: Path | None = None

    def __enter__(self):
        if not HAS_WIN32 or win32com is None or pythoncom is None:
            raise RuntimeError("pywin32 ist nicht installiert.")
        if not self.template_path.exists():
            raise FileNotFoundError(f"Word-Vorlage nicht gefunden: {self.template_path}")

        pythoncom.CoInitialize()
        self._com_initialized = True

        self._temp_dir = Path(tempfile.mkdtemp(prefix="dokudings_word_"))
        self._working_template = self._temp_dir / f"{uuid.uuid4().hex}_{self.template_path.name}"
        shutil.copy2(self.template_path, self._working_template)

        try:
            self.word = _com_retry(win32com.client.DispatchEx, "Word.Application")
            self.word.Visible = False
            self.word.ScreenUpdating = False
            self.word.DisplayAlerts = 0
            return self
        except Exception:
            self.__exit__(None, None, None)
            raise

    def __exit__(self, exc_type, exc, tb):
        word = self.word
        self.word = None
        if word is not None:
            try:
                word.ScreenUpdating = True
            except Exception:
                pass
            try:
                for i in range(word.Documents.Count, 0, -1):
                    try:
                        word.Documents(i).Close(SaveChanges=0)
                    except Exception:
                        pass
            except Exception:
                pass
            try:
                word.Quit(SaveChanges=0)
            except Exception:
                pass
            del word

        gc.collect()

        if self._com_initialized and pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self._com_initialized = False

        if self._temp_dir is not None:
            shutil.rmtree(self._temp_dir, ignore_errors=True)
            self._temp_dir = None
            self._working_template = None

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
            if _com_retry(f.Execute):
                r_find.Text = replacement
                replaced = True
                search_start = r_find.End
                search_end = target_range.End
            else:
                break
        return replaced

    def _insert_picture_at_range(
        self,
        target_range,
        picture_path: Path,
        max_height_pt: float = 54.0,
        max_width_pt: float = 220.0,
        fit_to_height: bool = False,
    ) -> None:
        _read_image_cached(picture_path)
        target_range.Text = ""
        shp = _com_retry(
            target_range.InlineShapes.AddPicture,
            FileName=str(picture_path),
            LinkToFile=False,
            SaveWithDocument=True,
            Range=target_range,
        )
        try:
            shp.LockAspectRatio = -1
            if fit_to_height:
                shp.Height = max_height_pt
                if shp.Width > max_width_pt:
                    shp.Width = max_width_pt
            else:
                if shp.Height > max_height_pt:
                    shp.Height = max_height_pt
                if shp.Width > max_width_pt:
                    shp.Width = max_width_pt
        except Exception:
            pass

    def _replace_image_marker(
        self,
        doc,
        marker: str,
        bookmark_name: str,
        picture_path: Path | None,
        max_height_pt: float,
        max_width_pt: float = 220.0,
        fit_to_height: bool = False,
    ) -> None:
        has_img = bool(picture_path and picture_path.exists())
        inserted = False

        rng = doc.StoryRanges(1)
        visited = set()
        while rng is not None:
            story_type = rng.StoryType
            if story_type not in visited:
                visited.add(story_type)
                search_start = rng.Start
                search_end = rng.End
                while search_start < search_end:
                    r_find = rng.Duplicate
                    r_find.SetRange(search_start, search_end)
                    f = r_find.Find
                    f.ClearFormatting()
                    f.Text = marker
                    f.Forward = True
                    f.Wrap = 0
                    f.MatchCase = False
                    f.MatchWildcards = False
                    if _com_retry(f.Execute):
                        if has_img and picture_path is not None:
                            self._insert_picture_at_range(
                                r_find,
                                picture_path,
                                max_height_pt=max_height_pt,
                                max_width_pt=max_width_pt,
                                fit_to_height=fit_to_height,
                            )
                            inserted = True
                        else:
                            r_find.Text = ""
                        search_start = r_find.End
                        search_end = rng.End
                    else:
                        break
            rng = rng.NextStoryRange

        for sec_idx in range(1, doc.Sections.Count + 1):
            sec = doc.Sections(sec_idx)
            for hf_idx in (1, 2, 3):
                for container in (sec.Headers(hf_idx), sec.Footers(hf_idx)):
                    try:
                        r_hf = container.Range
                        f = r_hf.Find
                        f.ClearFormatting()
                        f.Text = marker
                        f.Forward = True
                        f.Wrap = 0
                        f.MatchCase = False
                        f.MatchWildcards = False
                        while _com_retry(f.Execute):
                            if has_img and picture_path is not None:
                                self._insert_picture_at_range(
                                    r_hf,
                                    picture_path,
                                    max_height_pt=max_height_pt,
                                    max_width_pt=max_width_pt,
                                    fit_to_height=fit_to_height,
                                )
                                inserted = True
                            else:
                                r_hf.Text = ""
                            r_hf.Collapse(0)
                    except Exception:
                        pass

        if not inserted and doc.Bookmarks.Exists(bookmark_name):
            r_bm = doc.Bookmarks(bookmark_name).Range
            if has_img and picture_path is not None:
                self._insert_picture_at_range(
                    r_bm,
                    picture_path,
                    max_height_pt=max_height_pt,
                    max_width_pt=max_width_pt,
                    fit_to_height=fit_to_height,
                )
                doc.Bookmarks.Add(Name=bookmark_name, Range=r_bm)
            else:
                r_bm.Text = ""

    def _set_placeholder(self, doc, bm_name: str, text_value: str) -> None:
        raw_val = "" if text_value is None else str(text_value)
        if bm_name in HEADER_FOOTER_BLOCK_KEYS:
            raw_val = raw_val.strip()
        clean_txt = raw_val.replace("\r\n", "\r").replace("\n", "\r")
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

    def _clear_section_headers_footers(self, sec) -> None:
        try:
            sec.PageSetup.DifferentFirstPageHeaderFooter = False
        except Exception:
            pass
        for hf_idx in (1, 2, 3):
            try:
                hdr = sec.Headers(hf_idx)
                hdr.LinkToPrevious = False
                for t_idx in range(hdr.Range.Tables.Count, 0, -1):
                    hdr.Range.Tables(t_idx).Delete()
                hdr.Range.Text = ""
            except Exception:
                pass
            try:
                ftr = sec.Footers(hf_idx)
                ftr.LinkToPrevious = False
                for t_idx in range(ftr.Range.Tables.Count, 0, -1):
                    ftr.Range.Tables(t_idx).Delete()
                ftr.Range.Text = ""
            except Exception:
                pass

    def _attach_files(
        self, doc, attachments: list[Path], number_attachments: bool, center_vertical: bool = False
    ) -> list[Path]:
        """Fügt Bild- und Word-Anhänge in Word ein und gibt ungemergte PDF-Anhänge zurück."""
        brief_sections = doc.Sections.Count
        deferred_pdfs: list[Path] = []

        for att in attachments:
            if not att or not att.exists():
                continue
            ext = att.suffix.lower().lstrip(".")
            if ext not in ("pdf", "docx", "doc", "jpg", "jpeg", "png", "bmp"):
                continue

            if ext == "pdf":
                deferred_pdfs.append(att)
                continue

            rng = doc.Content
            rng.Collapse(0)
            _com_retry(rng.InsertBreak, 2)  # wdSectionBreakNextPage

            att_sec = doc.Sections(doc.Sections.Count)
            if not number_attachments:
                self._clear_section_headers_footers(att_sec)

            if ext in ("jpg", "jpeg", "png", "bmp"):
                self._compact_attachment_section(att_sec, center_vertical=center_vertical)
                max_w = att_sec.PageSetup.PageWidth - att_sec.PageSetup.LeftMargin - att_sec.PageSetup.RightMargin
                max_h = (
                    att_sec.PageSetup.PageHeight
                    - att_sec.PageSetup.TopMargin
                    - att_sec.PageSetup.BottomMargin
                    - 12
                )
                r_img = att_sec.Range
                r_img.Collapse(0)
                if center_vertical:
                    r_img.ParagraphFormat.Alignment = 1
                shp = _com_retry(
                    r_img.InlineShapes.AddPicture,
                    FileName=str(att),
                    LinkToFile=False,
                    SaveWithDocument=True,
                    Range=r_img,
                )
                shp.LockAspectRatio = -1
                if shp.Width > max_w:
                    shp.Width = max_w
                if shp.Height > max_h:
                    shp.Height = max_h
            else:
                try:
                    r_doc = att_sec.Range
                    r_doc.Collapse(0)
                    _com_retry(
                        r_doc.InsertFile,
                        FileName=str(att),
                        ConfirmConversions=False,
                        Link=False,
                        Attachment=False,
                    )
                except Exception as exc:
                    write_log("WARN", f"Anlage konnte nicht in Word eingefügt werden ({att.name}): {exc}")

        if doc.Sections.Count > brief_sections and not number_attachments:
            for s_idx in range(brief_sections + 1, doc.Sections.Count + 1):
                self._clear_section_headers_footers(doc.Sections(s_idx))

        return deferred_pdfs

    def _print_with_fallback(self, doc, printer_name: str | None) -> None:
        prev_printer = None
        switched = False
        if printer_name:
            try:
                prev_printer = self.word.ActivePrinter
                if prev_printer != printer_name:
                    self.word.ActivePrinter = printer_name
                    switched = True
            except Exception as exc:
                write_log(
                    "WARN",
                    f"Drucker '{printer_name}' nicht verfügbar – Fallback auf Systemstandarddrucker: {exc}",
                )
                switched = False
        try:
            _com_retry(doc.PrintOut, Background=False)
        finally:
            if switched and prev_printer:
                try:
                    self.word.ActivePrinter = prev_printer
                except Exception:
                    pass

    @staticmethod
    def _find_sumatra_pdf() -> Path | None:
        candidates = [
            Path(os.environ.get("LOCALAPPDATA", "")) / "SumatraPDF" / "SumatraPDF.exe",
            Path(os.environ.get("ProgramFiles", "")) / "SumatraPDF" / "SumatraPDF.exe",
            Path(os.environ.get("ProgramFiles(x86)", "")) / "SumatraPDF" / "SumatraPDF.exe",
        ]
        for c in candidates:
            if c.exists():
                return c
        found = shutil.which("SumatraPDF.exe") or shutil.which("SumatraPDF")
        return Path(found) if found else None

    @staticmethod
    def _find_acrobat() -> Path | None:
        candidates = [
            Path(os.environ.get("ProgramFiles", "")) / "Adobe" / "Acrobat DC" / "Acrobat" / "Acrobat.exe",
            Path(os.environ.get("ProgramFiles(x86)", "")) / "Adobe" / "Acrobat Reader DC" / "Reader" / "AcroRd32.exe",
            Path(os.environ.get("ProgramFiles", "")) / "Adobe" / "Acrobat Reader DC" / "Reader" / "AcroRd32.exe",
        ]
        for c in candidates:
            if c.exists():
                return c
        return None

    def _print_pdf_attachments(self, pdf_files: list[Path], printer_name: str | None) -> None:
        valid_pdfs = [p for p in pdf_files if p and p.exists() and p.suffix.lower() == ".pdf"]
        if not valid_pdfs:
            return
        if sys.platform != "win32":
            write_log("WARN", "PDF-Anhang-Druck nur unter Windows unterstützt.")
            return

        sumatra = self._find_sumatra_pdf()
        acrobat = self._find_acrobat()

        for pdf_path in valid_pdfs:
            sent = False

            if HAS_WIN32API and win32api is not None:
                if printer_name:
                    try:
                        rc = win32api.ShellExecute(0, "printto", str(pdf_path), f'"{printer_name}"', ".", 0)
                        if rc > 32:
                            sent = True
                            write_log("INFO", f"PDF-Anhang gedruckt (printto): {pdf_path.name} -> {printer_name}")
                        else:
                            write_log("WARN", f"printto für {pdf_path.name} lieferte Code {rc}.")
                    except Exception as exc:
                        write_log("WARN", f"printto für {pdf_path.name} fehlgeschlagen: {exc}")

                if not sent:
                    try:
                        rc = win32api.ShellExecute(0, "print", str(pdf_path), None, ".", 0)
                        if rc > 32:
                            sent = True
                            write_log("INFO", f"PDF-Anhang gedruckt (ShellExecute print): {pdf_path.name}")
                        else:
                            write_log("WARN", f"ShellExecute print für {pdf_path.name} lieferte Code {rc}.")
                    except Exception as exc:
                        write_log("WARN", f"ShellExecute print für {pdf_path.name} fehlgeschlagen: {exc}")

            if not sent and sumatra is not None:
                try:
                    cmd = (
                        [str(sumatra), "-print-to", printer_name, "-silent", str(pdf_path)]
                        if printer_name
                        else [str(sumatra), "-print-to-default", "-silent", str(pdf_path)]
                    )
                    subprocess.run(cmd, timeout=30, check=False, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                    sent = True
                    write_log("INFO", f"PDF-Anhang gedruckt (SumatraPDF): {pdf_path.name}")
                except Exception as exc:
                    write_log("WARN", f"SumatraPDF-Druck fehlgeschlagen ({pdf_path.name}): {exc}")

            if not sent and acrobat is not None:
                try:
                    cmd = (
                        [str(acrobat), "/t", str(pdf_path), printer_name]
                        if printer_name
                        else [str(acrobat), "/p", str(pdf_path)]
                    )
                    subprocess.run(cmd, timeout=30, check=False, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                    sent = True
                    write_log("INFO", f"PDF-Anhang gedruckt (Acrobat): {pdf_path.name}")
                except Exception as exc:
                    write_log("WARN", f"Acrobat-Druck fehlgeschlagen ({pdf_path.name}): {exc}")

            if not sent:
                try:
                    ps_cmd = (
                        f"Start-Process -FilePath '{str(pdf_path).replace(chr(39), chr(39)*2)}' "
                        "-Verb Print -WindowStyle Hidden"
                    )
                    subprocess.run(
                        ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_cmd],
                        timeout=25,
                        check=False,
                        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                    )
                    sent = True
                    write_log("INFO", f"PDF-Anhang gedruckt (Start-Process): {pdf_path.name}")
                except Exception as exc:
                    write_log("WARN", f"PDF-Anhang-Druck fehlgeschlagen ({pdf_path.name}): {exc}")

            if sent:
                time.sleep(1.0)

    def generate_letter(
        self,
        data: dict,
        attachments: list[Path],
        number_attachments: bool,
        center_attachments: bool = False,
        pdf_output: Path | None = None,
        print_job: bool = False,
        print_attachments: bool = False,
        printer_name: str | None = None,
        signature_path: Path | None = None,
        logo_path: Path | None = None,
        logo_height_pt: float = DEFAULT_LOGO_HEIGHT_PT,
        logo_max_width_pt: float = DEFAULT_LOGO_MAX_WIDTH_PT,
    ) -> None:
        if self.word is None:
            raise RuntimeError("WordEngine ist nicht initialisiert.")

        source_tpl = (
            self._working_template
            if (self._working_template and self._working_template.exists())
            else self.template_path
        )
        doc = _com_retry(self.word.Documents.Add, Template=str(source_tpl))
        deferred_pdfs: list[Path] = []
        try:
            ordered_keys = ["bm_Text"] + [k for k in data if k != "bm_Text"]
            for key in ordered_keys:
                self._set_placeholder(doc, key, data[key])

            logo_h = max(12.0, min(160.0, float(logo_height_pt)))
            logo_w = max(40.0, min(480.0, float(logo_max_width_pt)))
            self._replace_image_marker(
                doc,
                LOGO_MARKER,
                LOGO_BOOKMARK,
                logo_path,
                max_height_pt=logo_h,
                max_width_pt=logo_w,
                fit_to_height=True,
            )
            self._replace_image_marker(
                doc,
                SIGNATURE_MARKER,
                SIGNATURE_BOOKMARK,
                signature_path,
                max_height_pt=DEFAULT_SIGNATURE_HEIGHT_PT,
                max_width_pt=DEFAULT_SIGNATURE_MAX_WIDTH_PT,
                fit_to_height=False,
            )

            if attachments:
                deferred_pdfs = self._attach_files(
                    doc,
                    attachments,
                    number_attachments,
                    center_vertical=center_attachments,
                )

            if pdf_output is not None:
                pdf_output.parent.mkdir(parents=True, exist_ok=True)
                _com_retry(
                    doc.ExportAsFixedFormat,
                    OutputFileName=str(pdf_output),
                    ExportFormat=17,
                    OpenAfterExport=False,
                    OptimizeFor=0,
                )
                if deferred_pdfs:
                    _merge_pdf_attachments(pdf_output, deferred_pdfs)
            elif deferred_pdfs and not (print_job and print_attachments):
                write_log(
                    "WARN",
                    f"{len(deferred_pdfs)} PDF-Anhang/Anhänge übersprungen, da kein pdf_output gesetzt wurde.",
                )

            if print_job:
                self._print_with_fallback(doc, printer_name)
                if print_attachments and deferred_pdfs:
                    self._print_pdf_attachments(deferred_pdfs, printer_name)
        finally:
            try:
                doc.Close(SaveChanges=0)
            except Exception:
                pass
            del doc
            gc.collect()
