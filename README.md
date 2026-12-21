# DokuDings

Desktop-Tool für Einzel- und Serienbriefe, PDF-Export, physischen Druck und Outlook-Versand auf Basis von Word-COM-Automatisierung (`.docm`) und getrennten SQLite-Datenbanken.

## Features

- **Einzel- & Serienbriefe**
  - Empfänger aus `data.db` (inkl. Gruppenfilter, Spaltenfiltern und Deduplizierung) oder aus CSV/Excel (`.csv`, `.xlsx`, `.xlsm`, `.xltx`)
  - Dynamische Platzhalter (`[bm_Anschrift]`, `[bm_Anrede]`, `[bm_Datum]`, `[bm_Betreff]`, `[bm_Text]`, `[bm_Logo]`, `[bm_Unterschrift]`, `[bm_Absenderzeile]`, `[bm_Fuss_Links/Mitte/Rechts]`, Preis-Platzhalter u. a.) inkl. Verwaltung in `data.db` / `placeholders.json`
  - Lokale und Team-Textbausteine sowie Import aus `.docx` / `.txt` mit Duplikat- und Vorschau-Dialog
  - Dry-Run / Vorschau vor dem Lauf sowie Stopp-Funktion und Hintergrund-Worker mit COM-Retry gegen vorübergehend blockiertes Word (`RPC_E_CALL_REJECTED`)
- **Getrennte Datenhaltung**
  - `me.db`: Persönliche Einstellungen, Standard-Drucker, eigene Absenderzeile (`[Privat]`), Standard-Profil und eigene Textbausteine
  - `data.db`: Gemeinsame Kunden, Preis-Klassen (1–5), Preishistorie, Gruppen (`groups` / `contact_groups`) und Team-Absenderprofile (mit Read-only-Schutz für Abteilungs-Shares)
  - Backup & Restore über SQLite-Backup-Rotation sowie Portable-Modus über `portable.txt`
- **Logos & Unterschriften**
  - Zentrale Logos aus `company_images/` mit konfigurierbarer Höhe (pt)
  - Automatische Freistellung von Unterschriften als transparentes PNG (Hintergrundnormalisierung, Kanten-Glättung, Zuschnitt)
- **Anlagen & Ausgabe**
  - PDF-Export über Word (`ExportAsFixedFormat`) mit verlustfreiem, atomarem Nachmergen von PDF-Anlagen via `pypdf` (Fallback `PyPDF2` / `PyMuPDF`)
  - Bild- und Word-Anlagen in eigenen Abschnitten (optional mit/ohne Kopf- und Fußzeile sowie vertikaler Zentrierung)
  - Physischer Druckerauswahl (über `win32print` mit Fallback auf Systemstandarddrucker)
  - Direktversand per Outlook aus zentraler `.oft`-Vorlage inkl. Inline-Logo (`cid`)

## Projektstruktur

- `main_dokudings.py` – Tkinter-GUI, Job-Queue, Einstellungen und Ablaufsteuerung
- `brief_engine.py` – Word-COM-Engine, Platzhalter-/Bildersetzung, PDF-Merge und Outlook-Versand
- `db_core.py` – Pfad-/Bootstrap-Logik, SQLite-Verbindungen, Schema-Initialisierung und Backups
- `stammdaten_view.py` – Kunden-, Preis-Klassen-, Jahreserhöhungs- und Gruppenverwaltung
- `image_utils.py` – Freistellung von Unterschriftenbildern
- `ui_dialogs.py` – Erststart-Assistent, Rückfragen und Fußzeile
- `migrate_excel_to_data_db.py` – CLI-Migration bestehender Tabellen in `data.db`

## Installation & Build

```bash
pip install -r requirements.txt