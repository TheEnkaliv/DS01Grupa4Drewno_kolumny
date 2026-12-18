"""Bezstratny eksport arkuszy z wadami drewna do CSV (60 kolumn źródłowych + 2 techniczne), legendy i raportu.

Czyta skoroszyt ``.xlsx`` z pomiarami dłużyc z katalogu ``dane/raw/`` bez zmiany wartości dziedzinowych
i zapisuje:

- ``dane/interim/analizy_wad_drewna_csv_60.csv`` (jeden wiersz Excela = jeden wiersz CSV, 62 kolumny),
- ``dane/interim/analizy_wad_drewna_legenda.csv`` (wiersze legendy kodów wad),
- ``dane/interim/analizy_wad_drewna_csv_60_raport.md`` (zagregowany raport z eksportu).

Logika ogólna (działa dla kolejnych partii danych w tym samym formacie):

- kolumny każdego arkusza są rozpoznawane **po nagłówkach** w wierszach 1–2, a nie po nazwie arkusza,
  więc arkusze mogą mieć dowolne nazwy, kolejność, liczbę wierszy oraz mogą nie mieć części kolumn
  (np. kolumny klasy z kwitu albo bloków kłód),
- arkusz o nierozpoznanym układzie kolumn powoduje czytelny błąd z listą nierozpoznanych nagłówków.

Kontrola konkretnego pliku (:func:`kontrola_pliku_referencyjnego`) jest oddzielona od logiki eksportu:
porównuje wynik z plikiem, na którym zbudowano projekt (skrót SHA-256, 5 arkuszy, 684 wiersze danych),
ale niezgodność jedynie opisuje w raporcie i nie zatrzymuje eksportu.
"""

from __future__ import annotations

import csv
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

try:  # import jako pakiet (notatniki: ``from src.export_csv_60 import ...``)
    from .konfiguracja import SHA256_PLIKU_REFERENCYJNEGO, ZMIENNA_PLIKU_WAD, oblicz_sha256, znajdz_plik_wad
except ImportError:  # uruchomienie bezpośrednie: ``python src/export_csv_60.py``
    from konfiguracja import SHA256_PLIKU_REFERENCYJNEGO, ZMIENNA_PLIKU_WAD, oblicz_sha256, znajdz_plik_wad

ROOT_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT_DIR / "dane" / "raw"
INTERIM_DIR = ROOT_DIR / "dane" / "interim"
OUT_DATA_CSV = INTERIM_DIR / "analizy_wad_drewna_csv_60.csv"
OUT_LEGEND_CSV = INTERIM_DIR / "analizy_wad_drewna_legenda.csv"
OUT_REPORT_MD = INTERIM_DIR / "analizy_wad_drewna_csv_60_raport.md"

PROVENANCE_COLUMNS: list[str] = ["source_sheet", "excel_row"]

WADY_COLUMNS: list[str] = [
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

# Etykiety odcinków z wiersza 2 nagłówka (po normalizacji) w tej samej kolejności co WADY_COLUMNS
ETYKIETY_ODCINKOW: list[str] = [
    "0-1,5", "1,5-3,0", "3,0-4,5", "4,5-6,0", "6,0-7,5", "7,5-9,0", "9,0-10,5", "10,5-12,0", "12,0-14,0",
]

KLODA_I_COLUMNS: list[str] = [
    "k1_dolna_wk",
    "k1_dolna_wk_merged2",
    "k1_dolna_bk",
    "k1_dolna_bk_merged2",
    "k1_dolna_kora",
    "k1_dolna_twardziel",
    "k1_dolna_twardziel_merged2",
    "k1_gorna_wk",
    "k1_gorna_wk_merged2",
    "k1_gorna_bk",
    "k1_gorna_bk_merged2",
    "k1_gorna_kora",
    "k1_gorna_twardziel",
    "k1_gorna_twardziel_merged2",
    "k1_klasa",
    "k1_miazszosc",
]


def _kolumny_gornej_klody(prefiks: str) -> list[str]:
    """Kolumny bloku kłody II–IV (mierzona jest tylko górna średnica kłody)."""
    return [
        f"{prefiks}_gorna_wk",
        f"{prefiks}_gorna_wk_merged2",
        f"{prefiks}_gorna_bk",
        f"{prefiks}_gorna_bk_merged2",
        f"{prefiks}_kora",
        f"{prefiks}_twardziel",
        f"{prefiks}_twardziel_merged2",
        f"{prefiks}_klasa",
        f"{prefiks}_miazszosc",
    ]


# Format pliku wyjściowego: pełna siatka 60 kolumn źródłowych. To stała formatu CSV, a nie cecha pliku wejściowego:
# arkusz bez części kolumn (np. bez bloków kłód) dostaje w nich puste wartości.
CANONICAL_60_COLUMNS: list[str] = (
    [
        "nadlesnictwo",
        "lp",
        "nr_sztuki",
        "klasa_na_kwicie",
        "klasa_na_placu",
        "dlugosc_m",
        "srednica_bk_cm",
        "miazszosc_m3",
    ]
    + WADY_COLUMNS
    + KLODA_I_COLUMNS
    + _kolumny_gornej_klody("k2")
    + _kolumny_gornej_klody("k3")
    + _kolumny_gornej_klody("k4")
)

MERGED2_COLUMNS: list[str] = [kol for kol in CANONICAL_60_COLUMNS if kol.endswith("_merged2")]

ALL_CSV_COLUMNS: list[str] = PROVENANCE_COLUMNS + CANONICAL_60_COLUMNS

# Nagłówki kolumn podstawowych (wiersz 1, po normalizacji) -> nazwa kolumny w CSV
NAGLOWKI_PODSTAWOWE: dict[str, str] = {
    "nadleśnictwo": "nadlesnictwo",
    "lp": "lp",
    "nr sztuki": "nr_sztuki",
    "klasa jakościowa na kwicie": "klasa_na_kwicie",
    "klasa jakościowa na placu": "klasa_na_placu",
    "długość": "dlugosc_m",
    "średnica bk": "srednica_bk_cm",
    "miąższość": "miazszosc_m3",
}

# Etykiety z wiersza 2 w blokach kłód (po normalizacji) -> (strona kłody albo None, przyrostek kolumny)
ETYKIETY_KLODY: dict[str, tuple[str | None, str]] = {
    "dolna wk": ("dolna", "wk"),
    "dolna bk": ("dolna", "bk"),
    "górna wk": ("gorna", "wk"),
    "górna bk": ("gorna", "bk"),
    "kora": (None, "kora"),
    "twardziel": (None, "twardziel"),
    "klasa jak": (None, "klasa"),
    "miąższość": (None, "miazszosc"),
}

NUMERY_KLOD: dict[str, str] = {"i": "k1", "ii": "k2", "iii": "k3", "iv": "k4"}

# Kolumny, bez których arkusz nie jest arkuszem z pomiarami dłużyc
KOLUMNY_WYMAGANE: list[str] = ["lp", "nr_sztuki", "klasa_na_placu"] + WADY_COLUMNS

# Skróty nazw arkuszy w raporcie (dla arkuszy spoza listy używana jest pełna nazwa)
SKROTY_ARKUSZY: dict[str, str] = {
    "Kalisz Pomorski": "KP",
    "Olesno": "O",
    "Wymiarki": "W",
    "Dąbrowa Tarnowska": "DT",
    "Biała Podlaska": "BP",
}

OPISY_KOLUMN_OGOLNE: dict[str, str] = {
    "source_sheet": "Kolumna techniczna: dokładna nazwa arkusza źródłowego.",
    "excel_row": "Kolumna techniczna: numer wiersza w arkuszu źródłowym (liczony od 1).",
}

# --- Plik referencyjny: oczekiwane wartości i uwagi dotyczące wyłącznie tego jednego pliku -----------------
REFERENCJA_WIERSZE_DANYCH: dict[str, int] = {
    "Kalisz Pomorski": 127,
    "Olesno": 87,
    "Wymiarki": 151,
    "Dąbrowa Tarnowska": 156,
    "Biała Podlaska": 163,
}
REFERENCJA_WIERSZE_LEGENDY = 22
REFERENCJA_WIERSZE_PODSUMOWAN = 1

UWAGI_PLIKU_REFERENCYJNEGO: dict[str, str] = {
    "nadlesnictwo": "Rozpakowanie scalenia pionowego w DT (A3:A166='Tarnów') i BP (A3:A271='Biała Podlaska'); brak kolumny w KP/O/W.",
    "klasa_na_kwicie": "Kolumna C w KP jest ukryta w Excelu; brak kolumny w O i W; w BP kolumna D jest pusta.",
    "srednica_bk_cm": "Niespójność jednostek w źródle: w KP i W to wynik formuły z miąższości i długości, w metrach (~0.25-0.35); w O, DT i BP wartości w centymetrach — nieprzeliczane w CSV.",
    "k4_miazszosc": "Nominalnie pusta kolumna kłody IV; zawiera 2 przesunięte wpisy 'WC0' w DT (zachowane bez korekty).",
}


@dataclass
class SheetAudit:
    """Zagregowane metryki audytu jednego arkusza Excela."""

    name: str
    max_row: int
    max_col: int
    rows_from_3: int
    data_rows: int
    empty_rows: int
    summary_rows: list[tuple[int, int, Any]]
    legend_rows: list[int]
    hidden_cols: list[str]
    vertical_merges_col1: list[str]
    col_map: dict[int, str] = field(default_factory=dict)


@dataclass
class WynikKontroli:
    """Wynik jednej kontroli pliku referencyjnego."""

    nazwa: str
    oczekiwane: str
    faktyczne: str
    zgodne: bool


@dataclass
class WynikEksportu:
    """Podsumowanie eksportu zwracane przez :func:`export_csv_60`."""

    plik_zrodlowy: Path
    sha256: str
    liczba_wierszy: int
    liczba_wierszy_legendy: int
    niepuste_merged2: dict[str, int]
    kontrola_referencyjna: list[WynikKontroli]

    @property
    def struktura_zgodna_z_referencyjna(self) -> bool:
        """Czy wszystkie kontrole poza skrótem SHA-256 są zgodne z plikiem referencyjnym."""
        return all(k.zgodne for k in self.kontrola_referencyjna if k.nazwa != "Skrót SHA-256")


compute_sha256 = oblicz_sha256  # nazwa zachowana dla zgodności z wcześniejszymi wywołaniami


def _normalizuj(tekst: Any) -> str:
    """Normalizuje tekst nagłówka: małe litery, bez jednostek w nawiasach [], ukośników i nadmiarowych spacji."""
    if tekst is None:
        return ""
    wynik = re.sub(r"\[.*?\]", "", str(tekst))
    wynik = wynik.replace("/", " ").replace("miązszość", "miąższość").replace("Miązszość", "Miąższość")
    return " ".join(wynik.split()).lower().strip(" .:")


def _normalizuj_odcinek(tekst: Any) -> str:
    """Normalizuje etykietę odcinka pnia, np. ``'0 - 1.5'`` -> ``'0-1,5'``."""
    return "".join(str(tekst).split()).replace(".", ",") if tekst is not None else ""


def resolve_source_xlsx(raw_dir: Path = RAW_DIR, source_xlsx: Path | None = None) -> Path:
    """Wyznacza plik źródłowy: jawnie wskazany, ze zmiennej środowiskowej albo rozpoznany po zawartości w ``raw_dir``."""
    if source_xlsx is not None:
        kandydat = Path(source_xlsx)
        if kandydat.is_file():
            return kandydat
        raise FileNotFoundError(f"Brak wskazanego pliku źródłowego .xlsx: {kandydat}")

    sciezka_env = os.environ.get(ZMIENNA_PLIKU_WAD)
    if sciezka_env:
        kandydat = Path(sciezka_env)
        if kandydat.is_file():
            return kandydat
        raise FileNotFoundError(f"Zmienna środowiskowa {ZMIENNA_PLIKU_WAD} wskazuje na nieistniejący plik: {kandydat}")

    kandydat = znajdz_plik_wad(raw_dir)
    if kandydat is not None:
        return kandydat
    raise FileNotFoundError(
        f"Nie znaleziono pliku .xlsx z pomiarami wad (arkusz z nagłówkiem 'Nr sztuki') w '{raw_dir}'. "
        f"Umieść plik w katalogu 'dane/raw/' lub ustaw zmienną środowiskową {ZMIENNA_PLIKU_WAD}."
    )


def format_csv_value(val: Any) -> Any:
    """Formatuje wartość komórki openpyxl do zapisu w surowym CSV (liczby całkowite bez części ułamkowej)."""
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return int(val)
    return val


def resolve_vertical_merge_value(ws: Any, row: int, col: int) -> Any:
    """Zwraca wartość komórki albo wartość lewego górnego rogu scalenia, które ją obejmuje."""
    bezposrednia = ws.cell(row, col).value
    if bezposrednia is not None:
        return bezposrednia
    for zakres in ws.merged_cells.ranges:
        if zakres.min_row <= row <= zakres.max_row and zakres.min_col <= col <= zakres.max_col:
            return ws.cell(zakres.min_row, zakres.min_col).value
    return None


def _zakres_scalenia(ws: Any, row: int, col: int) -> Any:
    """Zwraca zakres scalenia obejmujący komórkę albo ``None``."""
    for zakres in ws.merged_cells.ranges:
        if zakres.min_row <= row <= zakres.max_row and zakres.min_col <= col <= zakres.max_col:
            return zakres
    return None


def rozpoznaj_kolumny(ws: Any) -> dict[int, str]:
    """Rozpoznaje kolumny arkusza po nagłówkach z wierszy 1–2 i zwraca mapę: numer kolumny -> nazwa w CSV.

    Obsługiwane bloki nagłówka: kolumny podstawowe (``lp``, ``Nr sztuki``, klasy, wymiary),
    blok opisu wad z etykietami odcinków ``0-1,5`` … ``12,0-14,0`` oraz bloki ``Kłoda I`` … ``Kłoda IV``.
    Prawe połówki scalonych nagłówków w bloku kłód dostają przyrostek ``_merged2``.

    Zgłasza ``ValueError`` z listą nierozpoznanych nagłówków albo brakujących kolumn wymaganych.
    """
    mapa: dict[int, str] = {}
    nierozpoznane: list[str] = []
    strona_klody: dict[str, str] = {}

    for kol in range(1, ws.max_column + 1):
        naglowek_1 = _normalizuj(resolve_vertical_merge_value(ws, 1, kol))
        wartosc_2 = ws.cell(2, kol).value
        nazwa: str | None = None

        if naglowek_1 in NAGLOWKI_PODSTAWOWE:
            nazwa = NAGLOWKI_PODSTAWOWE[naglowek_1]
        elif naglowek_1.startswith("kłoda"):
            numer = naglowek_1.split()[1].strip("()") if len(naglowek_1.split()) > 1 else ""
            prefiks = NUMERY_KLOD.get(numer)
            zakres = _zakres_scalenia(ws, 2, kol)
            if prefiks is None:
                nazwa = None
            elif wartosc_2 is None and zakres is not None and zakres.min_col < kol and zakres.min_col in mapa:
                nazwa = f"{mapa[zakres.min_col]}_merged2"
            elif _normalizuj(wartosc_2) in ETYKIETY_KLODY:
                strona, przyrostek = ETYKIETY_KLODY[_normalizuj(wartosc_2)]
                if strona is not None:
                    strona_klody[prefiks] = strona
                    nazwa = f"{prefiks}_{strona}_{przyrostek}"
                else:
                    z_strona = f"{prefiks}_{strona_klody.get(prefiks, '')}_{przyrostek}"
                    nazwa = z_strona if z_strona in CANONICAL_60_COLUMNS else f"{prefiks}_{przyrostek}"
        elif _normalizuj_odcinek(wartosc_2) in ETYKIETY_ODCINKOW:
            kandydat = WADY_COLUMNS[ETYKIETY_ODCINKOW.index(_normalizuj_odcinek(wartosc_2))]
            if kandydat not in mapa.values():  # brany jest tylko pierwszy blok opisu wad
                nazwa = kandydat

        if nazwa is None or nazwa not in CANONICAL_60_COLUMNS or nazwa in mapa.values():
            opis = resolve_vertical_merge_value(ws, 1, kol)
            nierozpoznane.append(f"{get_column_letter(kol)}: '{opis}' / '{wartosc_2}'")
            continue
        mapa[kol] = nazwa

    brakujace = [k for k in KOLUMNY_WYMAGANE if k not in mapa.values()]
    if nierozpoznane or brakujace:
        raise ValueError(
            f"Arkusz '{ws.title}' ma nieznany układ kolumn. "
            f"Nierozpoznane nagłówki: {nierozpoznane or 'brak'}. Brakujące kolumny wymagane: {brakujace or 'brak'}."
        )
    return mapa


def is_summary_row(col_map: dict[int, str], non_empty_cells: list[tuple[int, Any]]) -> bool:
    """Rozpoznaje wiersz podsumowania (jedna wartość liczbowa w kolumnie miąższości)."""
    if len(non_empty_cells) != 1:
        return False
    numer_kolumny, wartosc = non_empty_cells[0]
    return col_map.get(numer_kolumny) == "miazszosc_m3" and isinstance(wartosc, (int, float))


def kontrola_pliku_referencyjnego(
    sha256: str, sheet_audits: list[SheetAudit], liczba_wierszy: int, niepuste_merged2: dict[str, int]
) -> list[WynikKontroli]:
    """Porównuje wynik eksportu z plikiem referencyjnym projektu. Wynik jest informacyjny: niczego nie zatrzymuje."""
    wiersze_arkuszy = {sa.name: sa.data_rows for sa in sheet_audits}
    legenda = sum(len(sa.legend_rows) for sa in sheet_audits)
    podsumowania = sum(len(sa.summary_rows) for sa in sheet_audits)
    kontrole = [
        WynikKontroli("Skrót SHA-256", SHA256_PLIKU_REFERENCYJNEGO[:12] + "…", sha256[:12] + "…", sha256 == SHA256_PLIKU_REFERENCYJNEGO),
        WynikKontroli(
            "Arkusze",
            ", ".join(REFERENCJA_WIERSZE_DANYCH),
            ", ".join(wiersze_arkuszy),
            set(wiersze_arkuszy) == set(REFERENCJA_WIERSZE_DANYCH),
        ),
        WynikKontroli("Wiersze danych (razem)", str(sum(REFERENCJA_WIERSZE_DANYCH.values())), str(liczba_wierszy),
                      liczba_wierszy == sum(REFERENCJA_WIERSZE_DANYCH.values())),
    ]
    for arkusz, oczekiwane in REFERENCJA_WIERSZE_DANYCH.items():
        faktyczne = wiersze_arkuszy.get(arkusz)
        kontrole.append(WynikKontroli(f"Wiersze danych: {arkusz}", str(oczekiwane), str(faktyczne), faktyczne == oczekiwane))
    kontrole += [
        WynikKontroli("Wiersze legendy", str(REFERENCJA_WIERSZE_LEGENDY), str(legenda), legenda == REFERENCJA_WIERSZE_LEGENDY),
        WynikKontroli("Wiersze podsumowań", str(REFERENCJA_WIERSZE_PODSUMOWAN), str(podsumowania), podsumowania == REFERENCJA_WIERSZE_PODSUMOWAN),
        WynikKontroli("Niepuste komórki w kolumnach *_merged2", "0", str(sum(niepuste_merged2.values())), sum(niepuste_merged2.values()) == 0),
    ]
    return kontrole


def export_csv_60(source_xlsx: Path | None = None, katalog_wyjsciowy: Path | None = None) -> WynikEksportu:
    """Czyta skoroszyt źródłowy i zapisuje CSV z danymi, CSV z legendą oraz raport z eksportu.

    ``katalog_wyjsciowy`` domyślnie to ``dane/interim`` obok katalogu ``src``; notatniki przekazują
    katalog wyznaczony przez :func:`konfiguracja.znajdz_projekt`.
    """
    assert len(CANONICAL_60_COLUMNS) == 60, len(CANONICAL_60_COLUMNS)
    assert len(MERGED2_COLUMNS) == 15, len(MERGED2_COLUMNS)
    assert len(ALL_CSV_COLUMNS) == 62, len(ALL_CSV_COLUMNS)

    src_path = resolve_source_xlsx(source_xlsx=source_xlsx)
    sha256 = oblicz_sha256(src_path)
    wb_val = openpyxl.load_workbook(src_path, data_only=True)
    wb_frm = openpyxl.load_workbook(src_path, data_only=False)

    data_records: list[dict[str, Any]] = []
    legend_records: list[dict[str, Any]] = []
    sheet_audits: list[SheetAudit] = []

    non_null_counts: dict[str, int] = {kol: 0 for kol in ALL_CSV_COLUMNS}
    formula_counts: dict[str, int] = {kol: 0 for kol in ALL_CSV_COLUMNS}
    header_samples: dict[str, tuple[str, str]] = {}

    # Arkusze bez kolumny 'Nr sztuki' (np. dodatkowe zestawienia) nie są arkuszami pomiarów i są pomijane
    arkusze_pomiarow = []
    for sheet_name in wb_val.sheetnames:
        ws = wb_val[sheet_name]
        naglowki_1 = {_normalizuj(resolve_vertical_merge_value(ws, 1, k)) for k in range(1, ws.max_column + 1)}
        if "nr sztuki" in naglowki_1:
            arkusze_pomiarow.append(sheet_name)
    if not arkusze_pomiarow:
        raise ValueError(f"Plik '{src_path.name}' nie zawiera arkusza z nagłówkiem 'Nr sztuki'.")

    for sheet_name in arkusze_pomiarow:
        ws = wb_val[sheet_name]
        ws_frm = wb_frm[sheet_name]
        col_map = rozpoznaj_kolumny(ws)
        lp_col = next(k for k, nazwa in col_map.items() if nazwa == "lp")

        hidden_cols = sorted(litera for litera, wymiar in ws.column_dimensions.items() if wymiar.hidden)
        vertical_merges_col1 = sorted(
            str(zakres)
            for zakres in ws.merged_cells.ranges
            if zakres.min_col == 1 and zakres.max_col == 1 and zakres.max_row >= 3
        )

        data_count = 0
        empty_count = 0
        summary_rows: list[tuple[int, int, Any]] = []
        legend_rows: list[int] = []

        for r in range(3, ws.max_row + 1):
            raw_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            non_empty = [(c_idx, v) for c_idx, v in enumerate(raw_vals, start=1) if v is not None]

            # 1. Pusty wiersz sprawdzamy PRZED rozpakowaniem scaleń pionowych w kolumnie A
            if not non_empty:
                empty_count += 1
                continue

            lp_val = ws.cell(r, lp_col).value

            # 2. Wiersz danych (liczbowa wartość lp)
            if isinstance(lp_val, (int, float)):
                row_dict: dict[str, Any] = {kol: None for kol in ALL_CSV_COLUMNS}
                row_dict["source_sheet"] = sheet_name
                row_dict["excel_row"] = r

                for c_idx, cname in col_map.items():
                    if cname == "nadlesnictwo":
                        val = resolve_vertical_merge_value(ws, r, c_idx)
                    else:
                        val = ws.cell(r, c_idx).value
                    row_dict[cname] = val

                    if val is not None:
                        non_null_counts[cname] += 1

                    frm_val = ws_frm.cell(r, c_idx).value
                    if isinstance(frm_val, str) and frm_val.startswith("="):
                        formula_counts[cname] += 1

                non_null_counts["source_sheet"] += 1
                non_null_counts["excel_row"] += 1
                data_records.append(row_dict)
                data_count += 1
                continue

            # 3. Wiersz podsumowania (np. suma miąższości pod tabelą)
            if is_summary_row(col_map, non_empty):
                col_idx, val = non_empty[0]
                summary_rows.append((r, col_idx, val))
                continue

            # 4. Wiersz legendy (tekst w kolumnie A)
            if len(non_empty) == 1 and non_empty[0][0] == 1 and isinstance(non_empty[0][1], str):
                legend_records.append({"source_sheet": sheet_name, "excel_row": r, "raw_text": non_empty[0][1].strip()})
                legend_rows.append(r)
                continue

            raise ValueError(f"Nieoczekiwany wiersz niebędący danymi w arkuszu {sheet_name!r}, wiersz {r}: {non_empty}")

        rows_from_3 = ws.max_row - 2
        assert data_count + empty_count + len(summary_rows) + len(legend_rows) == rows_from_3, (
            f"Niezgodny bilans wierszy w arkuszu {sheet_name}"
        )

        sheet_audits.append(
            SheetAudit(
                name=sheet_name,
                max_row=ws.max_row,
                max_col=ws.max_column,
                rows_from_3=rows_from_3,
                data_rows=data_count,
                empty_rows=empty_count,
                summary_rows=summary_rows,
                legend_rows=legend_rows,
                hidden_cols=hidden_cols,
                vertical_merges_col1=vertical_merges_col1,
                col_map=col_map,
            )
        )

    # Przykładowe nagłówki do katalogu kolumn: z arkusza o najpełniejszym układzie
    for sa in sorted(sheet_audits, key=lambda a: -len(a.col_map)):
        ws = wb_val[sa.name]
        for c_idx, cname in sa.col_map.items():
            if cname not in header_samples:
                r1 = resolve_vertical_merge_value(ws, 1, c_idx)
                r2 = resolve_vertical_merge_value(ws, 2, c_idx)
                header_samples[cname] = ("" if r1 is None else str(r1).strip(), "" if r2 is None else str(r2).strip())

    # Kolumny *_merged2 powinny być puste; jeśli nie są, dane i tak trafiają do CSV, a raport to opisuje
    niepuste_merged2 = {kol: non_null_counts[kol] for kol in MERGED2_COLUMNS if non_null_counts[kol] > 0}
    if niepuste_merged2:
        print(f"UWAGA: niepuste komórki w kolumnach *_merged2 (zachowane w CSV): {niepuste_merged2}")

    kontrola = kontrola_pliku_referencyjnego(sha256, sheet_audits, len(data_records), niepuste_merged2)

    katalog = Path(katalog_wyjsciowy) if katalog_wyjsciowy is not None else INTERIM_DIR
    plik_danych = katalog / OUT_DATA_CSV.name
    plik_legendy = katalog / OUT_LEGEND_CSV.name
    plik_raportu = katalog / OUT_REPORT_MD.name
    katalog.mkdir(parents=True, exist_ok=True)

    with plik_danych.open("w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=ALL_CSV_COLUMNS, delimiter=",", lineterminator="\n")
        writer.writeheader()
        for rec in data_records:
            writer.writerow({k: format_csv_value(v) for k, v in rec.items()})

    with plik_legendy.open("w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(fh, fieldnames=["source_sheet", "excel_row", "raw_text"], delimiter=",", lineterminator="\n")
        writer.writeheader()
        writer.writerows(legend_records)

    wynik = WynikEksportu(
        plik_zrodlowy=src_path,
        sha256=sha256,
        liczba_wierszy=len(data_records),
        liczba_wierszy_legendy=len(legend_records),
        niepuste_merged2=niepuste_merged2,
        kontrola_referencyjna=kontrola,
    )
    report_md = build_report(
        wynik=wynik,
        sheet_audits=sheet_audits,
        non_null_counts=non_null_counts,
        formula_counts=formula_counts,
        header_samples=header_samples,
    )
    plik_raportu.write_text(report_md, encoding="utf-8")
    return wynik


def _sheet_col_lookup(cname: str, sheet_audits: list[SheetAudit]) -> str:
    """Zwraca zwięzły opis, w której kolumnie Excela każdego arkusza znajduje się ``cname``."""
    czesci = []
    for sa in sheet_audits:
        skrot = SKROTY_ARKUSZY.get(sa.name, sa.name)
        odwrotna = {v: k for k, v in sa.col_map.items()}
        czesci.append(f"{skrot}:{get_column_letter(odwrotna[cname])}" if cname in odwrotna else f"{skrot}:—")
    return " / ".join(czesci)


def build_report(
    wynik: WynikEksportu,
    sheet_audits: list[SheetAudit],
    non_null_counts: dict[str, int],
    formula_counts: dict[str, int],
    header_samples: dict[str, tuple[str, str]],
) -> str:
    """Buduje zagregowany raport Markdown z eksportu i kontroli pliku referencyjnego."""
    total_rows = wynik.liczba_wierszy
    struktura_ref = wynik.struktura_zgodna_z_referencyjna
    puste_kolumny = [k for k in CANONICAL_60_COLUMNS if non_null_counts[k] == 0 and k not in MERGED2_COLUMNS]
    lines: list[str] = [
        "# Raport konwersji XLSX → CSV (60 kolumn źródłowych + 2 techniczne)",
        "",
        "## 1. Metadane wejścia i wyjścia",
        "",
        "- **Plik źródłowy:** lokalny skoroszyt `.xlsx` z katalogu `dane/raw/` (poza repozytorium Git)",
        f"- **SHA-256 pliku źródłowego:** `{wynik.sha256}`",
        f"- **Arkusze z pomiarami:** {len(sheet_audits)} ({', '.join(sa.name for sa in sheet_audits)})",
        f"- **Wyjściowy CSV (dane pośrednie):** `dane/interim/{OUT_DATA_CSV.name}` "
        f"({total_rows} wierszy × {len(ALL_CSV_COLUMNS)} kolumn, UTF-8, separator `,`)",
        f"- **Wyjściowy CSV (legenda kodów wad):** `dane/interim/{OUT_LEGEND_CSV.name}` ({wynik.liczba_wierszy_legendy} wierszy)",
        "- **Zakres poufności:** raport zawiera wyłącznie zagregowane statystyki schematu i bilansu wierszy "
        "(bez indywidualnych identyfikatorów `Nr sztuki` i bez surowych wierszy dłużyc).",
        "",
        "## 2. Bilans wierszy per arkusz",
        "",
        "| Arkusz | Wiersze (max_row) | Kolumny fizyczne | Rozpoznane kolumny | Wiersze od r. 3 | Dane (CSV) | Puste | Podsumowania | Legenda | Kontrola | Kolumny ukryte | Scalenia pionowe (kol. A) |",
        "| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | ---: | :---: | :--- | :--- |",
    ]

    tot_from_3 = tot_data = tot_empty = tot_sum = tot_leg = 0
    for sa in sheet_audits:
        tot_from_3 += sa.rows_from_3
        tot_data += sa.data_rows
        tot_empty += sa.empty_rows
        tot_sum += len(sa.summary_rows)
        tot_leg += len(sa.legend_rows)
        hidden_str = ", ".join(sa.hidden_cols) if sa.hidden_cols else "brak"
        vmerge_str = ", ".join(sa.vertical_merges_col1) if sa.vertical_merges_col1 else "brak"
        lines.append(
            f"| {sa.name} | {sa.max_row} | {sa.max_col} | {len(sa.col_map)} | {sa.rows_from_3} | "
            f"{sa.data_rows} | {sa.empty_rows} | {len(sa.summary_rows)} | "
            f"{len(sa.legend_rows)} | OK | {hidden_str} | {vmerge_str} |"
        )
    lines.append(
        f"| **RAZEM** | — | — | — | **{tot_from_3}** | **{tot_data}** | "
        f"**{tot_empty}** | **{tot_sum}** | **{tot_leg}** | **OK** | — | — |"
    )

    lines += ["", "### Odfiltrowane wiersze specjalne (niebędące obserwacjami)", ""]
    for sa in sheet_audits:
        for r, col_idx, val in sa.summary_rows:
            lines.append(
                f"- **{sa.name}**, wiersz `{r}`, kolumna `{get_column_letter(col_idx)}`: "
                f"wiersz sumy/podsumowania (wartość `{val:.4f}`), wyłączony z CSV danych."
            )
        if sa.legend_rows:
            lines.append(
                f"- **{sa.name}**, wiersze `{min(sa.legend_rows)}–{max(sa.legend_rows)}` "
                f"({len(sa.legend_rows)} wierszy): legenda kodów wad wyeksportowana do `{OUT_LEGEND_CSV.name}`."
            )

    ukryte = [f"`{sa.name}`: {', '.join(sa.hidden_cols)}" for sa in sheet_audits if sa.hidden_cols]
    scalenia = [f"`{sa.name}`: {', '.join(sa.vertical_merges_col1)}" for sa in sheet_audits if sa.vertical_merges_col1]
    merged2_opis = (
        f"wszystkie {len(MERGED2_COLUMNS)} kolumn `*_merged2` (prawe połówki scalonych nagłówków z wiersza 2) mają **0 niepustych wartości**"
        if not wynik.niepuste_merged2
        else f"**UWAGA:** niepuste wartości w kolumnach `*_merged2`: {wynik.niepuste_merged2} — zachowane w CSV bez zmian"
    )
    lines += [
        "",
        "## 3. Wykonane operacje techniczne (warstwa CSV 60)",
        "",
        "1. **Rozpoznanie kolumn po nagłówkach** (wiersze 1–2: kolumny podstawowe, odcinki `0-1,5` … `12,0-14,0`, bloki `Kłoda I–IV`), "
        "niezależnie od nazw i kolejności arkuszy, oraz wyrównanie do pełnej siatki 60 kolumn i dodanie 2 kolumn pochodzenia "
        f"(`source_sheet`, `excel_row`) — łącznie **{len(ALL_CSV_COLUMNS)} kolumny** (format pliku wyjściowego).",
        f"2. **Odczyt kolumn ukrytych w Excelu:** {'; '.join(ukryte) if ukryte else 'brak kolumn ukrytych'}.",
        "3. **Rozpakowanie scalenia pionowego w kolumnie `Nadleśnictwo`** wyłącznie na wierszach danych "
        f"({'; '.join(scalenia) if scalenia else 'brak scaleń'}). Pusty wiersz jest rozpoznawany **przed** rozpakowaniem scalenia.",
        "4. **Odczyt obliczonych wartości formuł (`data_only=True`)** bez przeliczania jednostek i bez modyfikacji wartości liczbowych.",
        "5. **Oddzielenie wierszy niebędących obserwacjami:** pominięcie pustych wierszy i wierszy podsumowań oraz przeniesienie legendy do osobnego pliku CSV.",
        f"6. **Kontrola kolumn `*_merged2`:** {merged2_opis}.",
        "",
        "## 4. Czego celowo NIE zmieniono (pozostawiono do audytu danych)",
        "",
        f"- **Puste kolumny `*_merged2` oraz {len(puste_kolumny)} całkowicie pustych kolumn domenowych:** zachowano w komplecie do jawnej dokumentacji w audycie kolumn.",
        "- **Wielowarstwowość dłużyc:** zachowano ziarnistość `1 wiersz Excela = 1 wiersz CSV` (agregację do poziomu dłużycy wykonuje `src/agregacja_dluzyc.py`).",
        "- **Niespójności jednostek, numeracji i zapisu wad:** pozostawiono dokładnie tak, jak w pliku źródłowym (szczegóły pliku referencyjnego w sekcji 5).",
        "",
        "## 5. Kontrola pliku referencyjnego (informacyjna)",
        "",
        "Porównanie z plikiem, na którym zbudowano projekt. Niezgodność nie zatrzymuje eksportu: oznacza tylko, że analizowany jest inny plik "
        "(np. kolejna partia danych) albo inna wersja zapisu tego samego pliku.",
        "",
        "| Kontrola | Plik referencyjny | Ten plik | Zgodne |",
        "| :--- | :--- | :--- | :---: |",
    ]
    for k in wynik.kontrola_referencyjna:
        lines.append(f"| {k.nazwa} | {k.oczekiwane} | {k.faktyczne} | {'TAK' if k.zgodne else 'NIE'} |")
    lines.append("")
    if struktura_ref:
        lines += [
            "**Struktura zgodna z plikiem referencyjnym**"
            + (" (inny skrót SHA-256 przy identycznej strukturze oznacza najpewniej inny zapis tego samego skoroszytu)." if wynik.sha256 != SHA256_PLIKU_REFERENCYJNEGO else "."),
            "Uwagi dotyczące pliku referencyjnego:",
            "",
        ]
        lines += [f"- `{kol}`: {opis}" for kol, opis in UWAGI_PLIKU_REFERENCYJNEGO.items()]
    else:
        lines.append("**Struktura inna niż w pliku referencyjnym** — uwagi dotyczące pliku referencyjnego pominięto.")

    lines += [
        "",
        f"## 6. Katalog wszystkich {len(ALL_CSV_COLUMNS)} kolumn",
        "",
        f"| # | Kolumna CSV | Nagłówek Excel (R1 / R2) | Mapowanie arkuszy | Niepuste (z {total_rows}) | Wypełnienie | Formuły | Uwagi |",
        "| ---: | :--- | :--- | :--- | ---: | ---: | ---: | :--- |",
    ]
    for idx, col in enumerate(ALL_CSV_COLUMNS, start=1):
        nn = non_null_counts[col]
        pct = 100.0 * nn / total_rows if total_rows else 0.0
        fcnt = formula_counts[col]
        if col in PROVENANCE_COLUMNS:
            hdr = "*(kolumna techniczna)*"
            src_map = "wszystkie arkusze"
        else:
            r1, r2 = header_samples.get(col, ("", ""))
            hdr = (r1 if r1 == r2 or not r2 else f"{r1} / {r2}") or "*(brak w arkuszach)*"
            src_map = _sheet_col_lookup(col, sheet_audits)

        if col in MERGED2_COLUMNS:
            note = "Prawa połówka scalonego nagłówka."
        elif col in OPISY_KOLUMN_OGOLNE:
            note = OPISY_KOLUMN_OGOLNE[col]
        elif struktura_ref and col in UWAGI_PLIKU_REFERENCYJNEGO:
            note = UWAGI_PLIKU_REFERENCYJNEGO[col]
        elif nn == 0:
            note = "Kolumna domenowa z 100% braków."
        else:
            note = "—"
        lines.append(f"| {idx} | `{col}` | {hdr} | `{src_map}` | {nn} | {pct:.1f}% | {fcnt} | {note} |")

    lines.append("")
    return "\n".join(lines)


if __name__ == "__main__":
    wynik_eksportu = export_csv_60()
    print(f"Zapisano: {OUT_DATA_CSV} ({wynik_eksportu.liczba_wierszy} wierszy)")
    print(f"Zapisano: {OUT_LEGEND_CSV}")
    print(f"Zapisano: {OUT_REPORT_MD}")
    zgodnosc = "zgodna" if wynik_eksportu.struktura_zgodna_z_referencyjna else "inna"
    print(f"Struktura względem pliku referencyjnego: {zgodnosc}")
