"""Agregacja warstw wad do poziomu pojedynczej dłużycy (jeden wiersz = jedna dłużyca).

W arkuszach źródłowych jedna dłużyca zajmuje od 1 do 4 wierszy. Moduł:

1. nadaje każdemu wierszowi identyfikator dłużycy według jednej reguły (:func:`oznacz_dluzyce`),
2. rozkodowuje każdy kod wady (np. ``2sz3``) na liczbę, typ i końcówkę według legendy
   z arkuszy ``Dąbrowa Tarnowska`` i ``Biała Podlaska`` oraz jawnych założeń (:data:`MAPOWANIE_KODOW`),
3. łączy wszystkie wiersze tej samej dłużycy i zwraca tabelę szeroką: cechy wad w kolumnach
   dla każdego odcinka 1,5 m, każdej strefy pnia i całego pnia.

Wszystkie funkcje są deterministyczne i działają w obrębie jednej dłużycy (nie uczą się niczego
z całego zbioru), więc mogą być stosowane osobno do zbioru roboczego i odłożonego bez wycieku informacji.

Użycie::

    from src.agregacja_dluzyc import agreguj_do_dluzyc
    surowy = pd.read_csv("dane/interim/analizy_wad_drewna_csv_60.csv")
    dluzyce, raport = agreguj_do_dluzyc(surowy)
"""

from __future__ import annotations

import re
from collections import Counter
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
# Początek każdego odcinka w metrach (do wyznaczania wysokości pierwszego sęka zepsutego)
POCZATEK_ODCINKA_M: list[float] = [0.0, 1.5, 3.0, 4.5, 6.0, 7.5, 9.0, 10.5, 12.0]

# Strefy pnia jako grupy odcinków 1,5 m. To przybliżenie stref z pliku tarcicy, które wynikają z kłód
# (kłoda I odziomkowa, kłody II–III środkowe, kłoda IV wierzchołkowa): granice kłód nie pokrywają się
# z granicami odcinków 1,5 m.
STREFY: dict[str, list[int]] = {
    "odziomek": [0, 1, 2],        # 0–4,5 m
    "srodek": [3, 4, 5, 6],       # 4,5–10,5 m
    "wierzcholek": [7, 8],        # 10,5–14 m
}

# Średnica bez kory poniżej tej wartości oznacza zapis w metrach (dłużyca sosnowa nie ma średnicy < 10 cm).
# Jedna stała dla czyszczenia, reguły Hubera i agregacji.
PROG_SREDNICY_W_METRACH = 10

# Standardowa długość dłużycy, przyjmowana, gdy długość nie została podana (arkusz Biała Podlaska).
# Założenie jawne: większość dłużyc w danych ma 14,0 m, a imputacja medianą daje tę samą wartość.
DLUGOSC_STANDARDOWA_M = 14.0

DOZWOLONE_KLASY = {"WA0", "WB0", "WC0", "WD"}
MAPA_KLAS = {"WCO": "WC0"}  # litera O zamiast zera

# Jedno źródło mapowania kodów wad: kod z arkusza -> (typ wewnętrzny, znaczenie, podstawa).
# Podstawa "legenda" = kod opisany w legendzie arkuszy DT i BP; "założenie" = interpretacja do potwierdzenia z klientem.
MAPOWANIE_KODOW: dict[str, tuple[str, str, str]] = {
    "g": ("g", "guz; końcówka 0: poniżej 1 cm, 1: powyżej 1 cm", "legenda"),
    "sz": ("sz", "sęk zepsuty; końcówka = średnica w cm", "legenda"),
    "sd": ("sd", "sęk zdrowy; końcówka = średnica w cm", "legenda"),
    "z": ("z", "zabitka", "legenda"),
    "zz": ("zz", "zgnilizna zewnętrzna", "legenda"),
    "w": ("w", "skręt włókien", "legenda"),
    "k": ("k", "krzywizna; końcówka = stopień", "legenda"),
    "kw": ("k", "krzywizna wielostronna, liczona jak krzywizna", "legenda + założenie"),
    "h": ("h", "huba (legenda podaje 'Huba' bez skrótu)", "założenie"),
    "owad": ("owad", "uszkodzenie przez owady (brak w legendzie)", "założenie"),
    "go": ("g", "guz g0 (litera o zamiast zera)", "założenie"),
    "gz": ("g", "guz (brak w legendzie)", "założenie"),
    "asz": ("sz", "sęk zepsuty (literówka)", "założenie"),
    "ssz": ("sz", "sęk zepsuty (literówka)", "założenie"),
    "d": ("sd", "sęk zdrowy (literówka od 'sd')", "założenie"),
}
MAPA_TYPOW: dict[str, str] = {kod: typ for kod, (typ, _, _) in MAPOWANIE_KODOW.items()}

# Założenia rozkodowania niezwiązane z pojedynczym kodem (tabela w Sekcji 3 notatnika do oceny)
ZALOZENIA_OGOLNE: list[tuple[str, str]] = [
    ("Legenda z arkuszy Dąbrowa Tarnowska i Biała Podlaska obowiązuje we wszystkich 5 nadleśnictwach",
     "Czy wszystkie nadleśnictwa stosowały tę samą legendę? Różnica g0/g1 w Wymiarkach może wynikać z innej konwencji zapisu."),
    ("Kod ma postać <liczba><typ><końcówka>; brak liczby oznacza 1 sztukę", "Czy brak liczby zawsze oznacza 1 sztukę?"),
    ("Kod niepasujący do wzoru (np. '31') jest pomijany i trafia do raportu agregacji", "Co oznacza kod '31' (Olesno, nr 9970)? Czy to '3g1'?"),
    ("Klasa 'WCO' to 'WC0' (litera O zamiast zera)", "—"),
    ("Brak długości dłużycy (Biała Podlaska): przyjmowane 14,0 m przy liczeniu wad na metr", "Jaka jest faktyczna długość dłużyc z Białej Podlaskiej?"),
    ("Dłużyca: kolejny blok wierszy z tym samym numerem to nowa dłużyca tylko wtedy, gdy ma własną klasę na placu",
     "Czy nr 3031 (Biała Podlaska) to dwie różne dłużyce, a nr 2317 (Dąbrowa Tarnowska) jedna?"),
]

# Pytania rozszerzone (wykraczające poza mapowanie kodów), znalezione przy przeglądzie danych
PYTANIA_ROZSZERZONE: list[tuple[str, str]] = [
    ("Kod 'g05' (Olesno) czytany jako guz z końcówką 5, czyli guz powyżej 1 cm", "Czy chodzi o guz duży, czy o '5g0' (5 małych guzów)?"),
    ("Huba i krzywizna powtarzają się w kolejnych wierszach tej samej dłużycy na tym samym odcinku (np. nr 2353, 2366)",
     "Czy kolejne wiersze dłużycy to dalszy ciąg opisu, czy różne strony pnia? Dlatego huba, zgnilizna, skręt włókien "
     "i owady są liczone jako obecność na odcinku, a krzywizna jako maksimum, a nie jako suma."),
]

_WZOR_KODU = re.compile(r"^(\d*)([a-ząćęłńóśźż]+)(\d*)$")

# Wady liczone jako obecność na odcinku (0/1), a nie suma, bo powtarzają się w kolejnych wierszach dłużycy
_WADY_OBECNOSC = {"zz": "zgnilizna_huba", "h": "zgnilizna_huba", "w": "skret_wlokien", "owad": "owady"}


@dataclass
class RaportAgregacji:
    """Podsumowanie agregacji: liczby wierszy i dłużyc, nierozpoznane kody i przypadki numeracji."""

    wiersze_wejscie: int = 0
    dluzyce_wyjscie: int = 0
    nierozpoznane_kody: list[tuple[str, int, str]] = field(default_factory=list)
    numery_z_kilkoma_dluzycami: list[tuple[str, int]] = field(default_factory=list)
    bloki_dolaczone: list[tuple[str, int]] = field(default_factory=list)

    def __str__(self) -> str:
        return (
            f"Wiersze (warstwy) na wejściu:           {self.wiersze_wejscie}\n"
            f"Dłużyce na wyjściu:                     {self.dluzyce_wyjscie}\n"
            f"Nierozpoznane kody wad:                 {self.nierozpoznane_kody or '-'}\n"
            f"Numery z kilkoma dłużycami:             {self.numery_z_kilkoma_dluzycami or '-'}\n"
            f"Bloki dołączone do wcześniejszej dłużycy: {self.bloki_dolaczone or '-'}"
        )


def rozkoduj_wade(kod: str) -> tuple[int, str, int] | None:
    """Rozkodowuje pojedynczy kod wady na (liczba, typ, końcówka).

    >>> rozkoduj_wade("2sz3")
    (2, 'sz', 3)
    >>> rozkoduj_wade("3g1")     # dla guza końcówka to podklasa (0: <1 cm, 1: >1 cm)
    (3, 'g', 1)
    >>> rozkoduj_wade("k3")      # dla krzywizny końcówka to stopień
    (1, 'k', 3)
    >>> rozkoduj_wade("z")
    (1, 'z', 0)
    >>> rozkoduj_wade("go")      # założenie: litera o zamiast zera
    (1, 'g', 0)

    Zwraca ``None``, gdy kodu nie da się odczytać (np. sama liczba ``"31"``).
    """
    dopasowanie = _WZOR_KODU.match(str(kod).strip().lower())
    if not dopasowanie:
        return None
    liczba, typ, koncowka = dopasowanie.groups()
    typ = MAPA_TYPOW.get(typ)
    if typ is None:
        return None
    return int(liczba or 1), typ, int(koncowka or 0)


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


def policz_kody(surowy: pd.DataFrame) -> pd.DataFrame:
    """Liczy wystąpienia każdego kodu z :data:`MAPOWANIE_KODOW` i kodów nierozpoznanych w danych (wg nadleśnictw)."""
    licznik: Counter = Counter()
    for _, wiersz in surowy.iterrows():
        for kol in KOLUMNY_WAD:
            wartosc = wiersz[kol]
            if pd.isna(wartosc):
                continue
            for kod in re.split(r"[ ,;]+", str(wartosc).strip().lower()):
                if not kod:
                    continue
                dopasowanie = _WZOR_KODU.match(kod)
                klucz = dopasowanie.group(2) if dopasowanie and dopasowanie.group(2) in MAPA_TYPOW else f"(nierozpoznany) {kod}"
                licznik[(klucz, wiersz["source_sheet"])] += 1
    if not licznik:
        return pd.DataFrame()
    tabela = pd.Series(licznik).unstack(fill_value=0)
    tabela["razem"] = tabela.sum(axis=1)
    return tabela.sort_values("razem", ascending=False)


def tabela_zalozen(surowy: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Zwraca dwie tabele do potwierdzenia z klientem: założenia rozkodowania i pytania rozszerzone.

    Tabela założeń jest generowana z :data:`MAPOWANIE_KODOW` i :data:`ZALOZENIA_OGOLNE`, więc zawsze
    odpowiada temu, co faktycznie robi kod. Liczba wystąpień pochodzi z przekazanych danych.
    """
    wystapienia = policz_kody(surowy)
    wiersze = []
    for kod, (typ, znaczenie, podstawa) in MAPOWANIE_KODOW.items():
        liczba = int(wystapienia.loc[kod, "razem"]) if kod in wystapienia.index else 0
        pytanie = "—" if podstawa == "legenda" else f"Czy '{kod}' oznacza: {znaczenie}?"
        wiersze.append({"założenie": f"kod '{kod}' → {znaczenie}", "podstawa": podstawa,
                        "wystąpienia": liczba, "do potwierdzenia z klientem": pytanie})
    nierozpoznane = [k for k in wystapienia.index if str(k).startswith("(nierozpoznany)")]
    for zalozenie, pytanie in ZALOZENIA_OGOLNE:
        liczba = int(wystapienia.loc[nierozpoznane, "razem"].sum()) if "pomijany" in zalozenie else np.nan
        wiersze.append({"założenie": zalozenie, "podstawa": "założenie", "wystąpienia": liczba,
                        "do potwierdzenia z klientem": pytanie})
    rozszerzone = pd.DataFrame(
        [{"obserwacja": obs, "do potwierdzenia z klientem": pyt} for obs, pyt in PYTANIA_ROZSZERZONE]
    )
    return pd.DataFrame(wiersze), rozszerzone


def oznacz_dluzyce(ramka: pd.DataFrame) -> pd.Series:
    """Nadaje każdemu wierszowi identyfikator dłużycy według jednej reguły.

    Dłużycę wyznacza arkusz i numer sztuki. Wiersze tej samej sztuki leżą w arkuszu w ciągłych blokach.
    Jeśli ten sam numer pojawia się w kolejnym, osobnym bloku, to jest to **nowa dłużyca tylko wtedy,
    gdy ten blok ma własną klasę na placu**; w przeciwnym razie to dalszy ciąg opisu poprzedniej dłużycy
    o tym numerze.

    Funkcję trzeba wywołać na danych **przed** uzupełnieniem klasy w obrębie numeru sztuki,
    bo reguła korzysta z tego, czy blok ma własną klasę.

    >>> przyklad = pd.DataFrame({
    ...     "source_sheet": ["A"] * 6,
    ...     "excel_row": [3, 4, 5, 6, 7, 8],
    ...     "nr_sztuki": [10, 10, 11, 10, 12, 12],
    ...     "klasa_na_placu": ["WB0", None, "WC0", None, "WC0", None],
    ... })
    >>> oznacz_dluzyce(przyklad).tolist()  # drugi blok nr 10 bez klasy: ta sama dłużyca
    ['A|10|1', 'A|10|1', 'A|11|1', 'A|10|1', 'A|12|1', 'A|12|1']
    >>> przyklad.loc[3, "klasa_na_placu"] = "WC0"  # drugi blok nr 10 z własną klasą: nowa dłużyca
    >>> oznacz_dluzyce(przyklad).tolist()
    ['A|10|1', 'A|10|1', 'A|11|1', 'A|10|2', 'A|12|1', 'A|12|1']
    """
    numery = pd.to_numeric(ramka["nr_sztuki"], errors="coerce")
    posortowane = ramka.assign(_nr=numery).dropna(subset=["_nr"]).sort_values(["source_sheet", "excel_row"])
    nowy_blok = (posortowane["_nr"] != posortowane["_nr"].shift()) | (
        posortowane["source_sheet"] != posortowane["source_sheet"].shift()
    )
    posortowane["_blok"] = nowy_blok.cumsum()

    licznik: dict[tuple[str, int], int] = {}
    id_bloku: dict[int, str] = {}
    for blok, grupa in posortowane.groupby("_blok", sort=True):
        klucz = (str(grupa["source_sheet"].iloc[0]), int(grupa["_nr"].iloc[0]))
        ma_klase = grupa["klasa_na_placu"].notna().any()
        if klucz not in licznik:
            licznik[klucz] = 1
        elif ma_klase:
            licznik[klucz] += 1
        id_bloku[blok] = f"{klucz[0]}|{klucz[1]}|{licznik[klucz]}"

    identyfikatory = posortowane["_blok"].map(id_bloku)
    return identyfikatory.reindex(ramka.index)


def _cechy_odcinka(wady: list[tuple[int, str, int]]) -> dict[str, float]:
    """Liczy cechy jednego odcinka 1,5 m z listy rozkodowanych wad (ze wszystkich wierszy dłużycy).

    Guzy, sęki i zabitki są sumowane. Krzywizna to maksymalny stopień. Huba i zgnilizna zewnętrzna,
    skręt włókien oraz owady są zapisywane jako obecność (0/1), bo powtarzają się w kolejnych wierszach dłużycy.
    """
    c = dict(guzy_g0=0, guzy_g1=0, seki_zepsute=0, sek_zepsuty_max_cm=0, seki_zdrowe=0, sek_zdrowy_max_cm=0,
             zabitki=0, krzywizna_max=0, zgnilizna_huba=0, skret_wlokien=0, owady=0)
    for liczba, typ, koncowka in wady:
        if typ == "g":
            c["guzy_g1" if koncowka >= 1 else "guzy_g0"] += liczba
        elif typ == "sz":
            c["seki_zepsute"] += liczba
            c["sek_zepsuty_max_cm"] = max(c["sek_zepsuty_max_cm"], koncowka)
        elif typ == "sd":
            c["seki_zdrowe"] += liczba
            c["sek_zdrowy_max_cm"] = max(c["sek_zdrowy_max_cm"], koncowka)
        elif typ == "z":
            c["zabitki"] += liczba
        elif typ == "k":
            c["krzywizna_max"] = max(c["krzywizna_max"], koncowka or 1)
        elif typ in _WADY_OBECNOSC:
            c[_WADY_OBECNOSC[typ]] = 1
    return c


def agreguj_do_dluzyc(surowy: pd.DataFrame, per_odcinek: bool = True) -> tuple[pd.DataFrame, RaportAgregacji]:
    """Zamienia tabelę wierszy (CSV 60) na tabelę dłużyc: jeden wiersz = jedna dłużyca.

    Parametry
    ---------
    surowy : ramka w formacie ``analizy_wad_drewna_csv_60.csv`` (kolumny ``source_sheet``, ``excel_row``,
        ``nr_sztuki``, ``klasa_na_placu``, wymiary i ``wady_*``). Jeśli zawiera kolumnę ``id_dluzycy``
        (nadaną wcześniej przez :func:`oznacz_dluzyce`), jest ona używana; w przeciwnym razie reguła
        jest stosowana tutaj.
    per_odcinek : czy dodać cechy każdego z 9 odcinków (kolumny ``o1_`` … ``o9_``). Cechy stref pnia
        (``odziomek_``, ``srodek_``, ``wierzcholek_``) i całego pnia (``pien_``) są dodawane zawsze.

    Zwraca ramkę dłużyc oraz raport z agregacji.
    """
    raport = RaportAgregacji(wiersze_wejscie=len(surowy))
    ramka = surowy.copy()
    ramka = ramka[pd.to_numeric(ramka["nr_sztuki"], errors="coerce").notna()].copy()
    if "id_dluzycy" not in ramka.columns:
        ramka["id_dluzycy"] = oznacz_dluzyce(ramka)
    ramka = ramka.sort_values(["source_sheet", "excel_row"])

    # Przypadki numeracji do raportu: numery z kilkoma dłużycami i bloki dołączone do wcześniejszej dłużycy
    nowy_blok = (ramka["nr_sztuki"] != ramka["nr_sztuki"].shift()) | (ramka["source_sheet"] != ramka["source_sheet"].shift())
    bloki = ramka.assign(_blok=nowy_blok.cumsum()).groupby(["source_sheet", "nr_sztuki"])
    for (arkusz, nr), grupa in bloki:
        if grupa["id_dluzycy"].nunique() > 1:
            raport.numery_z_kilkoma_dluzycami.append((arkusz, int(nr)))
        if grupa["_blok"].nunique() > grupa["id_dluzycy"].nunique():
            raport.bloki_dolaczone.append((arkusz, int(nr)))

    rekordy = []
    for id_dluzycy, grupa in ramka.groupby("id_dluzycy", sort=False):
        arkusz = grupa["source_sheet"].iloc[0]
        nr = int(grupa["nr_sztuki"].iloc[0])
        rekord: dict[str, object] = {"source_sheet": arkusz, "nr_sztuki": nr, "id_dluzycy": id_dluzycy,
                                     "liczba_warstw": len(grupa)}

        # Pierwsza niepusta wartość klasy i wymiarów w obrębie dłużycy
        for kol in ["klasa_na_placu", "klasa_na_kwicie", "dlugosc_m", "srednica_bk_cm", "miazszosc_m3"]:
            if kol in grupa:
                niepuste = grupa[kol].dropna()
                rekord[kol] = niepuste.iloc[0] if len(niepuste) else np.nan

        # Rozkodowanie wad ze wszystkich wierszy dłużycy, osobno dla każdego odcinka
        odcinki = []
        for kol in KOLUMNY_WAD:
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

        # Strefy i cały pień: maksimum dla rozmiarów i krzywizny, suma dla liczb wad i odcinków z wadą
        for strefa, indeksy in list(STREFY.items()) + [("pien", list(range(9)))]:
            for nazwa in odcinki[0]:
                wartosci = [odcinki[i][nazwa] for i in indeksy]
                rekord[f"{strefa}_{nazwa}"] = max(wartosci) if nazwa.endswith(("_max_cm", "_max")) else sum(wartosci)

        rekord["wada_dyskwalifikujaca"] = int(rekord["pien_zgnilizna_huba"] > 0)

        # Wysokość pierwszego sęka zepsutego; brak sęka = długość dłużycy (albo 14 m, gdy długości nie podano)
        dlugosc = pd.to_numeric(pd.Series([rekord.get("dlugosc_m")]), errors="coerce").iloc[0]
        dlugosc = DLUGOSC_STANDARDOWA_M if pd.isna(dlugosc) else float(dlugosc)
        pierwszy = next((POCZATEK_ODCINKA_M[i] for i, c in enumerate(odcinki) if c["seki_zepsute"] > 0), None)
        rekord["ma_sek_zepsuty"] = int(pierwszy is not None)
        rekord["wys_pierwszego_seka_zepsutego_m"] = dlugosc if pierwszy is None else pierwszy
        rekordy.append(rekord)

    dluzyce = pd.DataFrame(rekordy)

    # Ujednolicenie klasy i jednostki średnicy (te same reguły co w czyszczeniu w notatniku)
    klasa = dluzyce["klasa_na_placu"].astype("string").str.strip().str.upper().replace(MAPA_KLAS)
    dluzyce["klasa_na_placu"] = klasa.where(klasa.isin(DOZWOLONE_KLASY))
    dluzyce["klasa_binarna"] = dluzyce["klasa_na_placu"].map(
        {"WA0": "WA0/WB0", "WB0": "WA0/WB0", "WC0": "WC0/WD", "WD": "WC0/WD"}
    )
    metry = dluzyce["srednica_bk_cm"] < PROG_SREDNICY_W_METRACH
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
