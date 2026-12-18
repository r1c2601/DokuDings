from __future__ import annotations

import argparse
from pathlib import Path

from brief_engine import pick_value, read_records
from db_core import connect_sqlite
from stammdaten_view import _compute_prices, _parse_float, ensure_pricing_schema


def migrate_excel_files(excel_paths: list[Path], target_db: Path) -> int:
    ensure_pricing_schema(target_db)
    conn = connect_sqlite(target_db)
    count = 0
    try:
        with conn:
            for path in excel_paths:
                if not path.exists():
                    print(f"[SKIP] Datei nicht gefunden: {path}")
                    continue
                records = read_records(path)
                for rec in records:
                    firma = pick_value(rec, "Firma", "Unternehmen", "Institution")
                    ort = pick_value(rec, "Ort", "Stadt", "PLZOrt")
                    if not firma and not ort:
                        continue
                    ext_key = (
                        pick_value(rec, "extern_key", "KundenNr", "ID")
                        or f"{firma.lower()}|{ort.lower()}"
                    )
                    alt = _parse_float(pick_value(rec, "AlterPreis", "Alter Preis", "bm_AlterPreis"))
                    pct_in = _parse_float(
                        pick_value(
                            rec,
                            "Steigerung_Prozent",
                            "Steigerung",
                            "Erhoehung",
                            "bm_Steigerung_Prozent",
                        )
                    )
                    neu_in = _parse_float(
                        pick_value(rec, "NeuerPreis", "Neuer Preis", "bm_neuerPreis")
                    )
                    pct, neu, diff = _compute_prices(alt, pct_in, neu_in)
                    klasse = pick_value(rec, "Klasse", "klasse_code", "Kategorie") or "1"

                    conn.execute(
                        """
                        INSERT INTO kunden (
                            extern_key, firma, person, plz, ort, region, klasse_code,
                            kategorie, alter_preis, steigerung_prozent, neuer_preis,
                            differenz, hinweis
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT(extern_key) DO UPDATE SET
                            firma=excluded.firma,
                            person=COALESCE(NULLIF(excluded.person, ''), kunden.person),
                            plz=COALESCE(NULLIF(excluded.plz, ''), kunden.plz),
                            ort=COALESCE(NULLIF(excluded.ort, ''), kunden.ort),
                            region=COALESCE(NULLIF(excluded.region, ''), kunden.region),
                            klasse_code=COALESCE(NULLIF(excluded.klasse_code, ''), kunden.klasse_code),
                            kategorie=COALESCE(NULLIF(excluded.kategorie, ''), kunden.kategorie),
                            alter_preis=COALESCE(excluded.alter_preis, kunden.alter_preis),
                            steigerung_prozent=COALESCE(excluded.steigerung_prozent, kunden.steigerung_prozent),
                            neuer_preis=COALESCE(excluded.neuer_preis, kunden.neuer_preis),
                            differenz=COALESCE(excluded.differenz, kunden.differenz),
                            hinweis=COALESCE(NULLIF(excluded.hinweis, ''), kunden.hinweis),
                            aktualisiert_am=datetime('now', 'localtime')
                        """,
                        (
                            ext_key,
                            firma,
                            pick_value(rec, "Person", "Ansprechpartner", "Name"),
                            pick_value(rec, "PLZ", "Postleitzahl"),
                            ort,
                            pick_value(rec, "Region"),
                            klasse,
                            pick_value(rec, "Kategorie"),
                            alt,
                            pct,
                            neu,
                            diff,
                            pick_value(rec, "Hinweis", "Bemerkung"),
                        ),
                    )
                    count += 1
    finally:
        conn.close()
    print(f"[OK] {count} Zeilen in {target_db} zusammengeführt.")
    return count


def main() -> None:
    parser = argparse.ArgumentParser(description="Excel-Tabellen in data.db zusammenführen.")
    parser.add_argument("--out", default="data/data.db", help="Zielpfad der SQLite-Datenbank")
    parser.add_argument("files", nargs="+", help="Quell-Excel-Dateien (.xlsx/.xlsm/.csv)")
    args = parser.parse_args()

    migrate_excel_files(
        excel_paths=[Path(f) for f in args.files],
        target_db=Path(args.out),
    )


if __name__ == "__main__":
    main()
