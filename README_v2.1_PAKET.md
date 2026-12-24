# DokuDings v2.1 – Bereinigtes Modul-Paket

Enthalten sind:
- `.github/workflows/build-dokudings.yml` (korrigierte Einrückung + `console_mode`-Schalter + `setup_wizard` im Check)
- `db_core.py` (inkl. `ensure_runtime_dirs()` und `detect_repair_reasons()`)
- `setup_wizard.py` (3-Seiten-Assistent für Voll-Erststart & Pfad-Reparatur, CSV-Import, wiederverwendbare `ProfileFormFrame` ohne Druckleiste)
- `ui_dialogs.py`
- `price_calc_engine.py`
- `preise_anpassungen_tab.py`
- `main_dokudings_bootstrap_hook.py`
- `requirements.txt`

Hinweis: Der finale grüne Windows-Build (`DokuDings.exe` mit `pywin32` & Word/Outlook-COM) muss auf GitHub Actions (`windows-latest`) laufen; in dieser Sandbox wurden Syntax-/AST- und SQLite-/CSV-Logikprüfungen durchgeführt.
