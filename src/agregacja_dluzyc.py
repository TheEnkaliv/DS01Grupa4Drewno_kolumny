"""Agregacja warstw wad do poziomu pojedynczej dłużycy (jeden wiersz = jedna dłużyca).

W arkuszach źródłowych jedna dłużyca zajmuje od 1 do 4 wierszy: kolejne wiersze to dalszy
ciąg opisu wad tej samej sztuki (zabrakło miejsca w komórce), a nie osobne pomiary.
Moduł:

1. rozkodowuje każdy kod wady (np. ``2sz3``) na liczbę, typ i rozmiar zgodnie z legendą
   z arkuszy ``Dąbrowa Tarnowska`` / ``Biała Podlaska``:
   ``<liczba><typ><rozmiar>``, np. ``2sz3`` = 2 sęki zepsute po 3 cm,
   ``3g1`` = 3 guzy powyżej 1 cm, ``k3`` = krzywizna stopnia 3, ``z`` = 1 zabitka;
2. sumuje wszystkie warstwy tej samej dłużycy;
3. zwraca tabelę szeroką: jeden wiersz na dłużycę, cechy w kolumnach
   (per odcinek 1,5 m oraz per strefa pnia).

Funkcje są deterministyczne i nie uczą się niczego z danych, więc można je stosować
przed podziałem na zbiór roboczy i odłożony (nie powodują wycieku informacji).

Użycie::

    from src.agregacja_dluzyc import agreguj_do_dluzyc
    surowy = pd.read_csv("dane/interim/analizy_wad_drewna_csv_60.csv")
    dluzyce, raport = agreguj_do_dluzyc(surowy)
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

import numpy as np
import pandas as pd

KOLUMNY_WAD: list[str] = [
    "wady_0_1_5",
    "wady_1_5_3_0",
    "wady_3_0_4_5",
    "wady_4_5_6_0",
    "wady_6_0_7_5",
    "wady_7_5_9_0",
    "wady_9_0_10_5",
    "wady_10_5_12_0",
    "wady_12_0_14_0",
]
# Początek każdego odcinka w metrach (do wyznaczania wysokości pierwszej wady)
POCZATEK_ODCINKA_M: list[float] = [0.0, 1.5, 3.0, 4.5, 6.0, 7.5, 9.0, 10.5, 12.0]

# Strefy pnia zgodne z plikiem tarcicy: odziomkowa / środkowa / wierzchołkowa
# (kłoda I ~ 0-4,5 m, kłody II-III ~ 4,5-10,5 m, kłoda IV ~ 10,5-14 m)
STREFY: dict[str, list[int]] = {
    "odziomek": [0, 1, 2],
    "srodek": [3, 4, 5, 6],
    "wierzcholek": [7, 8],
}

DOZWOLONE_KLASY = {"WA0", "WB0", "WC0", "WD"}
MAPA_KLAS = {"WCO": "WC0"}

# Ujednolicenie typów wad (literówki zauważone w danych -> typ z legendy)
MAPA_TYPOW: dict[str, str] = {
    "g": "g", "go": "g", "gz": "g",          # guz (g0 < 1 cm, g1 > 1 cm)
    "sz": "sz", "ssz": "sz", "asz": "sz",    # sęk zepsuty, rozmiar w cm
    "sd": "sd", "d": "sd",                   # sęk zdrowy, rozmiar w cm
    "z": "z",                                # zabitka
    "zz": "zz",                              # zgnilizna zewnętrzna
    "k": "k", "kw": "k",                     # krzywizna (stopień), wielostronna
    "w": "w",                                # skręt włókien
    "h": "h",                                # huba
    "owad": "owad",                          # uszkodzenie przez owady
}

_WZOR_KODU = re.compile(r"^(\d*)([a-ząćęłńóśźż]+)(\d*)$")


@dataclass
class RaportAgregacji:
    """Podsumowanie agregacji: liczby wierszy i dłużyc oraz kody, których nie rozpoznano."""

    wiersze_wejscie: int = 0
    dluzyce_wyjscie: int = 0
    nierozpoznane_kody: list[tuple[str, int, str]] = field(default_factory=list)
    numery_z_kilkoma_blokami: list[tuple[str, int]] = field(default_factory=list)

    def __str__(self) -> str:
        return (
            f"Wiersze (warstwy) na wejściu: {self.wiersze_wejscie}\n"
            f"Dłużyce na wyjściu:            {self.dluzyce_wyjscie}\n"
            f"Nierozpoznane kody wad:        {self.nierozpoznane_kody or '-'}\n"
            f"Numery sztuk w kilku blokach:  {self.numery_z_kilkoma_blokami or '-'}"
        )


def rozkoduj_wade(kod: str) -> tuple[int, str, int] | None:
    """Rozkodowuje pojedynczy kod wady na (liczba, typ, rozmiar).

    >>> rozkoduj_wade("2sz3")
    (2, 'sz', 3)
    >>> rozkoduj_wade("3g1")     # dla guza końcówka to podklasa (0: <1 cm, 1: >1 cm)
    (3, 'g', 1)
    >>> rozkoduj_wade("k3")      # dla krzywizny końcówka to stopień
    (1, 'k', 3)
    >>> rozkoduj_wade("z")
    (1, 'z', 0)

    Zwraca ``None``, gdy kodu nie da się odczytać (np. sama liczba ``"31"``).
    """
    dopasowanie = _WZOR_KODU.match(str(kod).strip().lower())
    if not dopasowanie:
        return None
    liczba, typ, rozmiar = dopasowanie.groups()
    typ = MAPA_TYPOW.get(typ)
    if typ is None:
        return None
    return int(liczba or 1), typ, int(rozmiar or 0)


def rozkoduj_komorke(wartosc) -> list[tuple[int, str, int]]:
    """Dzieli komórkę (np. ``"g1, sz1"``) na kody i rozkodowuje każdy z nich."""
    if pd.isna(wartosc):
        return []
    wynik = []
    for kod in re.split(r"[ ,;]+", str(wartosc).strip()):
        if kod:
            rozkodowany = rozkoduj_wade(kod)
            if rozkodowany is not None:
                wynik.append(rozkodowany)
    return wynik


def _cechy_odcinka(wady: list[tuple[int, str, int]]) -> dict[str, float]:
    """Liczy cechy jednego odcinka 1,5 m z listy rozkodowanych wad (ze wszystkich warstw)."""
    c = dict(guzy_g0=0, guzy_g1=0, seki_zepsute=0, sek_zepsuty_max_cm=0,
             seki_zdrowe=0, sek_zdrowy_max_cm=0, zabitki=0, krzywizna_max=0, inne_wady=0)
    for liczba, typ, rozmiar in wady:
        if typ == "g":
            c["guzy_g1" if rozmiar >= 1 else "guzy_g0"] += liczba
        elif typ == "sz":
            c["seki_zepsute"] += liczba
            c["sek_zepsuty_max_cm"] = max(c["sek_zepsuty_max_cm"], rozmiar)
        elif typ == "sd":
            c["seki_zdrowe"] += liczba
            c["sek_zdrowy_max_cm"] = max(c["sek_zdrowy_max_cm"], rozmiar)
        elif typ == "z":
            c["zabitki"] += liczba
        elif typ == "k":
            c["krzywizna_max"] = max(c["krzywizna_max"], rozmiar or 1)
        else:  # zz, w, h, owad
            c["inne_wady"] += liczba
    return c


def _identyfikator_bloku(ramka: pd.DataFrame) -> pd.Series:
    """Numeruje ciągłe bloki wierszy tej samej sztuki w arkuszu.

    Ten sam ``nr_sztuki`` w dwóch odległych miejscach arkusza (np. ``3031`` w Białej Podlaskiej)
    to dwie różne dłużyce, więc dostają osobne bloki.
    """
    ramka = ramka.sort_values(["source_sheet", "excel_row"])
    zmiana = (ramka["nr_sztuki"] != ramka["nr_sztuki"].shift()) | (
        ramka["source_sheet"] != ramka["source_sheet"].shift()
    )
    return zmiana.cumsum()


def agreguj_do_dluzyc(
    surowy: pd.DataFrame, per_odcinek: bool = True
) -> tuple[pd.DataFrame, RaportAgregacji]:
    """Zamienia tabelę warstw (CSV 60) na tabelę dłużyc: jeden wiersz = jedna dłużyca.

    Parametry
    ---------
    surowy : ramka w formacie ``analizy_wad_drewna_csv_60.csv`` (kolumny ``source_sheet``,
        ``excel_row``, ``nr_sztuki``, ``klasa_na_placu``, wymiary i ``wady_*``).
    per_odcinek : czy dodać cechy każdego z 9 odcinków (9 x 9 kolumn). Cechy stref pnia
        i całego pnia są dodawane zawsze.

    Zwraca ramkę dłużyc oraz raport z agregacji.
    """
    raport = RaportAgregacji(wiersze_wejscie=len(surowy))
    ramka = surowy.copy()
    ramka = ramka[pd.to_numeric(ramka["nr_sztuki"], errors="coerce").notna()].copy()
    ramka = ramka.sort_values(["source_sheet", "excel_row"])
    ramka["blok"] = _identyfikator_bloku(ramka)

    # numery sztuk występujące w więcej niż jednym bloku (do wyjaśnienia z klientem)
    bloki_na_numer = ramka.groupby(["source_sheet", "nr_sztuki"])["blok"].nunique()
    raport.numery_z_kilkoma_blokami = [
        (arkusz, int(nr)) for (arkusz, nr), n in bloki_na_numer.items() if n > 1
    ]

    rekordy = []
    for blok, grupa in ramka.groupby("blok", sort=True):
        arkusz = grupa["source_sheet"].iloc[0]
        nr = int(grupa["nr_sztuki"].iloc[0])
        rekord: dict[str, object] = {"source_sheet": arkusz, "nr_sztuki": nr, "blok": int(blok),
                                     "liczba_warstw": len(grupa)}

        # pierwsza niepusta wartość klasy i wymiarów w bloku
        for kol in ["klasa_na_placu", "klasa_na_kwicie", "dlugosc_m", "srednica_bk_cm", "miazszosc_m3"]:
            if kol in grupa:
                niepuste = grupa[kol].dropna()
                rekord[kol] = niepuste.iloc[0] if len(niepuste) else np.nan

        # rozkodowanie wad ze wszystkich warstw, osobno dla każdego odcinka
        odcinki = []
        for i, kol in enumerate(KOLUMNY_WAD):
            wady = []
            for wartosc in grupa[kol]:
                if pd.isna(wartosc):
                    continue
                for kod in re.split(r"[ ,;]+", str(wartosc).strip()):
                    if kod and rozkoduj_wade(kod) is None:
                        raport.nierozpoznane_kody.append((arkusz, nr, kod))
                wady.extend(rozkoduj_komorke(wartosc))
            odcinki.append(_cechy_odcinka(wady))

        if per_odcinek:
            for i, cechy in enumerate(odcinki):
                for nazwa, wartosc in cechy.items():
                    rekord[f"o{i + 1}_{nazwa}"] = wartosc

        for strefa, indeksy in list(STREFY.items()) + [("pien", list(range(9)))]:
            for nazwa in odcinki[0]:
                wartosci = [odcinki[i][nazwa] for i in indeksy]
                rekord[f"{strefa}_{nazwa}"] = (
                    max(wartosci) if nazwa.endswith(("_max_cm", "_max")) else sum(wartosci)
                )

        # wysokość pierwszego sęka zepsutego (14 m = brak sęków zepsutych)
        pierwszy = next((POCZATEK_ODCINKA_M[i] for i, c in enumerate(odcinki) if c["seki_zepsute"] > 0), 14.0)
        rekord["wys_pierwszego_seka_zepsutego_m"] = pierwszy
        rekordy.append(rekord)

    dluzyce = pd.DataFrame(rekordy)

    # ujednolicenie klasy i jednostek (jak w Sekcji 3 notatnika)
    klasa = dluzyce["klasa_na_placu"].astype("string").str.strip().str.upper().replace(MAPA_KLAS)
    dluzyce["klasa_na_placu"] = klasa.where(klasa.isin(DOZWOLONE_KLASY))
    dluzyce["klasa_binarna"] = dluzyce["klasa_na_placu"].map(
        {"WA0": "WA0/WB0", "WB0": "WA0/WB0", "WC0": "WC0/WD", "WD": "WC0/WD"}
    )
    metry = dluzyce["srednica_bk_cm"] < 10
    dluzyce.loc[metry, "srednica_bk_cm"] = dluzyce.loc[metry, "srednica_bk_cm"] * 100

    raport.dluzyce_wyjscie = len(dluzyce)
    return dluzyce, raport


if __name__ == "__main__":
    import doctest
    from pathlib import Path

    doctest.testmod(verbose=False)
    sciezka = Path(__file__).resolve().parent.parent / "dane" / "interim" / "analizy_wad_drewna_csv_60.csv"
    if sciezka.is_file():
        tabela, rap = agreguj_do_dluzyc(pd.read_csv(sciezka))
        print(rap)
        print(tabela.groupby("source_sheet")["klasa_binarna"].value_counts().unstack())
