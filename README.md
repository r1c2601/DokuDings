# DokuDings

Desktop-Tool für Einzel- und Serienbriefe, PDF-Export, physischen Druck und Outlook-Versand auf Basis von Word-COM-Automatisierung (`.docm`), getrennten SQLite-Datenbanken und einem integrierten Preis-/Rabattgruppen-Workflow.

## Features

- **Einzel- & Serienbriefe**
  - Empfänger aus `data.db` (inkl. Gruppenfilter, Kopf-/Spaltenfiltern und Deduplizierung) oder aus CSV/Excel (`.csv`, `.xlsx`, `.xlsm`, `.xltx`)
  - Getrennter `VersandPuffer` für Standard-Serienbriefe (`standard`) und Preisänderungs-Versand (`price_change`, inkl. `[bm_Geaenderte_Positionen]`)
  - Dynamische Platzhalter (`[bm_Anschrift]`, `[bm_Anrede]`, `[bm_Datum]`, `[bm_Betreff]`, `[bm_Text]`, `[bm_Logo]`, `[bm_Unterschrift]`, `[bm_Absenderzeile]`, `[bm_Fuss_Links/Mitte/Rechts]`, Preis-Platzhalter u. a.) inkl. Verwaltung in `data.db` / `placeholders.json`
  - Lokale und Team-Textbausteine sowie Import aus `.docx` / `.txt` mit Duplikat- und Vorschau-Dialog
  - Dry-Run / Vorschau vor dem Lauf sowie Stopp-Funktion und Hintergrund-Worker mit COM-Retry gegen vorübergehend blockiertes Word (`RPC_E_CALL_REJECTED`)
- **Preise, Rabattgruppen & Skonto**
  - Zentrale Tabellen `rabatt_gruppen` (`RABATT` / `SKONTO`, Reihenfolge, Satz, Aktiv-Status) und `kunde_rabatt_gruppen`
  - Checkboxen und transparente Rabatt-Vorschautabelle im Kontakt-Editor (`StammdatenView`)
  - Rechenkern (`price_calc_engine.py`) mit 4 Nachkommastellen intern: Basispreis/Snapshot → Gruppen-/Override-% → Kunden-Delta-% → gestaffelte multiplikative Rabatte → getrennt ausgewiesenes Skonto (Zahlungsbedingung) → MwSt.
  - Dialog `PriceRecalcDialog` für Katalog-/Produkt-Basispreise, MwSt.-Sätze, Bestandspreise, Vorschau und 4-Phasen-Buchung (inkl. Tages-PIN & CSV-Backup)
- **Getrennte Datenhaltung & Sperren**
  - `me.db`: Persönliche Einstellungen, Standard-Drucker, eigene Absenderzeile (`[Privat]`), Standard-Profil und eigene Textbausteine
  - `data.db`: Gemeinsame Kunden, Katalog, Preisgruppen, Rabatt-/Skontogruppen, Preishistorie, Gruppen (`groups` / `contact_groups`) und Team-Absenderprofile
  - Read-only-Schutz für Abteilungs-Shares sowie Lease-Schreibsperre mit Heartbeat und Sperr-Log (`write_lock` / `write_lock_audit`)
  - Backup & Restore über SQLite-Backup-Rotation sowie Portable-Modus über `portable.txt`
- **Logos, Unterschriften & Ausgabe**
  - Zentrale Logos aus `company_images/` mit konfigurierbarer Höhe (pt)
  - Automatische Freistellung von Unterschriften als transparentes PNG (Hintergrundnormalisierung, Kanten-Glättung, Zuschnitt)
  - PDF-Export über Word (`ExportAsFixedFormat`) mit verlustfreiem, atomarem Nachmergen von PDF-Anlagen via `pypdf` (Fallback `PyPDF2` / `PyMuPDF`)
  - Bild- und Word-Anlagen in eigenen Abschnitten (optional mit/ohne Kopf- und Fußzeile sowie vertikaler Zentrierung)
  - Physische Druckerauswahl (über `win32print` mit Fallback auf Systemstandarddrucker)
  - Direktversand per Outlook aus zentraler `.oft`-Vorlage inkl. Inline-Logo (`cid`)

## Projektstruktur

- `main_dokudings.py` – Tkinter-GUI, Notebook-Tabs, Job-Queue, Lease-Lock-Steuerung und `VersandPuffer`-Auswertung
- `preise_anpassungen_tab.py` – Tab „Preise & Anpassungen“, `VersandPuffer` und Einstieg in Katalog/Rabattgruppen/Neuberechnung
- `price_recalc_dialog.py` – Dialog für Neuberechnung, Katalog, Rabatt-/Skontogruppen, MwSt., Bestandspreise und 4-Phasen-Buchung
- `price_calc_engine.py` – `Decimal`-Rechenkern, Schema-Migrationen und Loader für Rabatt-/Katalog-/MwSt.-Daten
- `stammdaten_view.py` – Kontaktverwaltung, Kopf-Filter, Kontakt-Editor mit Rabattgruppen-Tabelle und Detail-Panel
- `brief_engine.py` – Word-COM-Engine, Platzhalter-/Bildersetzung, PDF-Merge und Outlook-Versand
- `db_core.py` – Pfad-/Bootstrap-Logik, SQLite-Verbindungen, Schema-Initialisierung, Lease-Locks und Backups
- `image_utils.py` – Freistellung von Unterschriftenbildern
- `setup_wizard.py` – 3-Seiten-Assistent für Einrichtung, Pfad-Reparatur und CSV-Import
- `main_dokudings_bootstrap_hook.py` & `runtime_boot_hook.py` – Start-/Bootstrap- und PyInstaller-Runtime-Hooks
- `ui_dialogs.py` – Erststart-Assistent, Rückfragen und Fußzeile
- `migrate_excel_to_data_db.py` – CLI-Migration bestehender Tabellen in `data.db`

## Installation & Build

```bash
pip install -r requirements.txt
python main_dokudings.py
