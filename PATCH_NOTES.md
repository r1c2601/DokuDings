# DokuDings v2.2 Patch-Paket

Enthaltene Änderungen:
1. `ui_dialogs.py`: Gemeinsamer `ask_unlock_data_db_pin()`-Dialog (Tages-PIN `TTMMJJ`).
2. `main_dokudings_bootstrap_hook.py`: Einheitlicher Log-Pfad `get_log_path().parent / "boot_trace.log"` mit Temp-Fallback.
3. `build-dokudings.yml`: Automatischer Sync von `inputs.app_version` in `db_core.py` sowie Diagnose-Check für `brief_engine.write_log`.

Hinweis: Für die vollständige UI-Bereinigung in `main_dokudings.py` (Entsperr-Button statt Read-Only-Haken, doppelter „Neu laden“-Button weg) und `price_recalc_dialog.py` (PG/DG-Popup statt Inline-Zeile, Button-Beschriftungen, CSV/Excel-Massenimport für `katalog` und 4-Phasen-Buchung = Vorschau) sind die jeweiligen Abschnitte im Chat dokumentiert.
