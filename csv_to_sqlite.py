import csv
import sqlite3
from pathlib import Path

ROOT = Path(__file__).resolve().parent
CSV_PATH = ROOT / "nordbron_atkilar_bereler.csv"
DB_PATH = ROOT / "nordbron.db"

CREATE_TABLE = """
CREATE TABLE IF NOT EXISTS urunler (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    kategori     TEXT,
    sayfa        TEXT,
    urun_adi     TEXT,
    renk         TEXT,
    beden        TEXT,
    ozellikler   TEXT,
    urun_url     TEXT,
    gorsel_yolu  TEXT,
    gorsel_url   TEXT,
    urun_klasoru TEXT,
    liste_sayfasi TEXT
);
"""

INSERT_ROW = """
INSERT INTO urunler
    (kategori, sayfa, urun_adi, renk, beden, ozellikler,
     urun_url, gorsel_yolu, gorsel_url, urun_klasoru, liste_sayfasi)
VALUES
    (:kategori, :sayfa, :urun_adi, :renk, :beden, :ozellikler,
     :urun_url, :gorsel_yolu, :gorsel_url, :urun_klasoru, :liste_sayfasi);
"""


def main():
    con = sqlite3.connect(DB_PATH)
    cur = con.cursor()
    cur.executescript(CREATE_TABLE)

    with CSV_PATH.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))

    cur.executemany(INSERT_ROW, rows)
    con.commit()

    count = cur.execute("SELECT COUNT(*) FROM urunler").fetchone()[0]
    print(f"Eklenen satir: {count}")

    print("\n--- Kategoriye gore dagilim ---")
    for row in cur.execute(
        "SELECT kategori, COUNT(*) FROM urunler GROUP BY kategori ORDER BY kategori"
    ):
        print(f"  {row[0]:<15} {row[1]} urun")

    con.close()
    print(f"\nVeritabani: {DB_PATH}")


if __name__ == "__main__":
    main()
