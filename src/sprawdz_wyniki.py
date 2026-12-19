"""Sprawdza, czy zapisane wyniki notatników nie zawierają pojedynczych rekordów z danych klienta.

Repozytorium jest publiczne, a notatniki mają w nim zostać razem z wynikami (żeby było widać, że zostały uruchomione
od początku do końca). Dlatego notatniki wypisują podsumowania, a numery sztuk tylko przy przypadkach spornych,
bez klas i wymiarów. Ten skrypt pilnuje tej zasady: szuka w wynikach komórek linii, w których jednocześnie występuje numer sztuki z danych i klasa jakościowa
albo liczba z częścią dziesiętną (wymiar), czyli tego, jak wygląda wypisany rekord.

Uruchomienie z katalogu repozytorium, po zapisaniu notatników i przed commitem::

    python -m src.sprawdz_wyniki

Numery sztuk pochodzą z pliku ``dane/interim/analizy_wad_drewna_csv_60.csv`` (powstaje przy uruchomieniu notatnika).
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path

import pandas as pd

KATALOG_GLOWNY = Path(__file__).resolve().parent.parent
PLIK_CSV = KATALOG_GLOWNY / "dane" / "interim" / "analizy_wad_drewna_csv_60.csv"
NOTATNIKI = [
    KATALOG_GLOWNY / "ZALICZENIE_grupa_4_dluzyce.ipynb",
    KATALOG_GLOWNY / "analiza_na_poziomie_dluzyc.ipynb",
    KATALOG_GLOWNY / "archiwum" / "ZALICZENIE_grupa_4.ipynb",
]

# Cechy linii wyglądającej jak rekord: klasa jakościowa (WA0, WB1, WC0, WD, WCO) albo liczba dziesiętna (wymiar)
_CECHA_REKORDU = re.compile(r"\bW[ABCD][0O1]?\b|\b\d+\.\d+\b")
# numer sztuki jako osobna liczba; odwołanie w zdaniu („nr 9970” w pytaniu do klienta) nie jest rekordem i nie jest liczone
_LICZBA = re.compile(r"(?<!nr )\b\d{4,6}\b")


def tekst_wynikow(komorka: dict) -> str:
    """Zwraca tekst wszystkich wyników komórki (wydruki i tabele w wersji tekstowej)."""
    czesci = []
    for wynik in komorka.get("outputs", []):
        if "text" in wynik:
            czesci.append("".join(wynik["text"]))
        dane = wynik.get("data", {})
        if "text/plain" in dane:
            czesci.append("".join(dane["text/plain"]))
    return "\n".join(czesci)


def znajdz_rekordy(plik_notatnika: Path, numery_sztuk: set[str]) -> list[tuple[int, str]]:
    """Zwraca listę (numer komórki, linia) z liniami, które wyglądają na wypisany rekord klienta."""
    notatnik = json.loads(plik_notatnika.read_text(encoding="utf-8"))
    trafienia = []
    for numer, komorka in enumerate(notatnik["cells"]):
        if komorka.get("cell_type") != "code":
            continue
        for linia in tekst_wynikow(komorka).splitlines():
            if set(_LICZBA.findall(linia)) & numery_sztuk and _CECHA_REKORDU.search(linia):
                trafienia.append((numer, linia.strip()))
    return trafienia


def main() -> int:
    """Sprawdza wszystkie notatniki; kod wyjścia 1 oznacza znalezione rekordy."""
    if not PLIK_CSV.is_file():
        print(f"Brak {PLIK_CSV.relative_to(KATALOG_GLOWNY)}: uruchom najpierw notatnik do oceny (Sekcja 1 tworzy ten plik).")
        return 2
    numery = set(pd.read_csv(PLIK_CSV, usecols=["nr_sztuki"])["nr_sztuki"].dropna().astype(int).astype(str))
    znaleziono = False
    for plik in NOTATNIKI:
        if not plik.is_file():
            continue
        trafienia = znajdz_rekordy(plik, numery)
        nazwa = plik.relative_to(KATALOG_GLOWNY)
        if trafienia:
            znaleziono = True
            print(f"UWAGA: {nazwa}: {len(trafienia)} linii wygląda na rekordy klienta, np.:")
            for numer, linia in trafienia[:5]:
                print(f"  komórka {numer}: {linia[:120]}")
        else:
            print(f"OK: {nazwa}: wyniki nie zawierają pojedynczych rekordów.")
    return 1 if znaleziono else 0


if __name__ == "__main__":
    sys.exit(main())
