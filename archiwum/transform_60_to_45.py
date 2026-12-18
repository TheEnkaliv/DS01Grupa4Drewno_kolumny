"""ARCHIWUM (nieużywany w notatniku do oceny). Bezstratna redukcja strukturalna 60 -> 45 kolumn.

Skrypt z wcześniejszego etapu projektu. Czyta ``dane/interim/analizy_wad_drewna_csv_60.csv``
(684 wiersze x 62 kolumny) i usuwa wyłącznie 15 pustych kolumn ``*_merged2`` (prawe połówki
scalonych nagłówków z wiersza 2 arkuszy Excela), zapisując:

- ``dane/interim/analizy_wad_drewna_csv_45.csv`` (684 wiersze x 47 kolumn),
- ``dane/interim/analizy_wad_drewna_csv_45_raport.md`` (zagregowany raport).

Skrypt jest dopasowany do pliku referencyjnego (sprawdza dokładnie 684 wiersze i 15 pustych kolumn),
dlatego dla innych partii danych zgłosi błąd. Obecny potok (``src/export_csv_60.py`` i
``src/agregacja_dluzyc.py``) z niego nie korzysta. Uruchomienie z katalogu głównego repozytorium::

    python archiwum/transform_60_to_45.py
"""

from __future__ import annotations

import csv
import hashlib
from collections import Counter
from dataclasses import dataclass
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent
INTERIM_DIR = ROOT_DIR / "dane" / "interim"
IN_CSV = INTERIM_DIR / "analizy_wad_drewna_csv_60.csv"
OUT_CSV = INTERIM_DIR / "analizy_wad_drewna_csv_45.csv"
OUT_REPORT_MD = INTERIM_DIR / "analizy_wad_drewna_csv_45_raport.md"


@dataclass(frozen=True)
class Merged2Spec:
    """Opis usuwanej kolumny: prawej połówki scalonego nagłówka."""

    col_name: str
    section: str
    excel_col: str
    merged_range: str
    paired_kept_col: str


EXPECTED_DROPPED_COLUMNS: tuple[Merged2Spec, ...] = (
    Merged2Spec("k1_dolna_wk_merged2", "Kłoda I (odziomkowa)", "S", "R2:S2", "k1_dolna_wk"),
    Merged2Spec("k1_dolna_bk_merged2", "Kłoda I (odziomkowa)", "U", "T2:U2", "k1_dolna_bk"),
    Merged2Spec("k1_dolna_twardziel_merged2", "Kłoda I (odziomkowa)", "X", "W2:X2", "k1_dolna_twardziel"),
    Merged2Spec("k1_gorna_wk_merged2", "Kłoda I (odziomkowa)", "Z", "Y2:Z2", "k1_gorna_wk"),
    Merged2Spec("k1_gorna_bk_merged2", "Kłoda I (odziomkowa)", "AB", "AA2:AB2", "k1_gorna_bk"),
    Merged2Spec("k1_gorna_twardziel_merged2", "Kłoda I (odziomkowa)", "AE", "AD2:AE2", "k1_gorna_twardziel"),
    Merged2Spec("k2_gorna_wk_merged2", "Kłoda II", "AI", "AH2:AI2", "k2_gorna_wk"),
    Merged2Spec("k2_gorna_bk_merged2", "Kłoda II", "AK", "AJ2:AK2", "k2_gorna_bk"),
    Merged2Spec("k2_twardziel_merged2", "Kłoda II", "AN", "AM2:AN2", "k2_twardziel"),
    Merged2Spec("k3_gorna_wk_merged2", "Kłoda III", "AR", "AQ2:AR2", "k3_gorna_wk"),
    Merged2Spec("k3_gorna_bk_merged2", "Kłoda III", "AT", "AS2:AT2", "k3_gorna_bk"),
    Merged2Spec("k3_twardziel_merged2", "Kłoda III", "AW", "AV2:AW2", "k3_twardziel"),
    Merged2Spec("k4_gorna_wk_merged2", "Kłoda IV", "BA", "AZ2:BA2", "k4_gorna_wk"),
    Merged2Spec("k4_gorna_bk_merged2", "Kłoda IV", "BC", "BB2:BC2", "k4_gorna_bk"),
    Merged2Spec("k4_twardziel_merged2", "Kłoda IV", "BF", "BE2:BF2", "k4_twardziel"),
)

EMPTY_DOMAIN_COLUMNS_FOR_NEXT_STEP: set[str] = {
    "k1_dolna_kora",
    "k1_gorna_kora",
    "k1_miazszosc",
    "k2_kora",
    "k2_miazszosc",
    "k3_kora",
    "k3_miazszosc",
    "k4_kora",
}

COLUMN_AUDIT_NOTES: dict[str, str] = {
    "source_sheet": "Kolumna techniczna: nazwa arkusza źródłowego.",
    "excel_row": "Kolumna techniczna: numer wiersza w arkuszu źródłowym.",
    "nadlesnictwo": "Brak w części arkuszy (wypełnione w DT jako 'Tarnów' i w BP jako 'Biała Podlaska').",
    "klasa_na_kwicie": "Brak w części arkuszy (obecne w KP i DT; puste w BP; brak kolumny w O i W).",
    "dlugosc_m": "Brak w części arkuszy (puste w BP; w KP wypełnione w pierwszym wierszu dłużycy).",
    "srednica_bk_cm": "Brak w części arkuszy (puste w BP) + niespójność jednostek m vs cm.",
    "miazszosc_m3": "Brak w części arkuszy (puste w BP).",
    "k4_miazszosc": "Przesunięte 2 wpisy 'WC0' w DT (zachowane bez korekty do audytu).",
}


def compute_sha256(path: Path) -> str:
    """Zwraca szesnastkowy skrót SHA-256 pliku ``path``."""
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def transform_60_to_45() -> None:
    """Czyta CSV 60, sprawdza bezstratność usunięcia 15 kolumn i zapisuje CSV 45 oraz raport."""
    in_sha256 = compute_sha256(IN_CSV)

    with IN_CSV.open("r", encoding="utf-8", newline="") as fh:
        reader = csv.DictReader(fh)
        assert reader.fieldnames is not None, "Brak nagłówka CSV w pliku wejściowym."
        in_columns = list(reader.fieldnames)
        rows = list(reader)

    assert len(in_columns) == 62, f"Oczekiwano 62 kolumn, jest {len(in_columns)}"
    assert len(rows) == 684, f"Oczekiwano 684 wierszy (plik referencyjny), jest {len(rows)}"

    expected_drop_names = [spec.col_name for spec in EXPECTED_DROPPED_COLUMNS]
    detected_drop_names = [c for c in in_columns if c.endswith("_merged2")]
    assert detected_drop_names == expected_drop_names, (
        f"Niezgodne kolumny *_merged2: {detected_drop_names} zamiast {expected_drop_names}"
    )

    drop_set = set(expected_drop_names)
    out_columns = [c for c in in_columns if c not in drop_set]
    assert len(out_columns) == 47, f"Oczekiwano 47 kolumn wyjściowych, jest {len(out_columns)}"

    in_non_empty_per_col: Counter[str] = Counter()
    sheet_counts: Counter[str] = Counter()
    for row in rows:
        sheet_counts[row["source_sheet"]] += 1
        for col in in_columns:
            if row[col] != "":
                in_non_empty_per_col[col] += 1

    for col in expected_drop_names:
        assert in_non_empty_per_col[col] == 0, (
            f"Kolumna {col} nie jest pusta: {in_non_empty_per_col[col]} niepustych wartości"
        )

    non_empty_before = sum(in_non_empty_per_col.values())

    with OUT_CSV.open("w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(
            fh, fieldnames=out_columns, delimiter=",", lineterminator="\n"
        )
        writer.writeheader()
        for row in rows:
            writer.writerow({col: row[col] for col in out_columns})

    out_sha256 = compute_sha256(OUT_CSV)

    # Ponowny odczyt zapisanego CSV: sprawdzenie, że zachowano dokładnie wszystkie niepuste komórki
    out_non_empty_per_col: Counter[str] = Counter()
    with OUT_CSV.open("r", encoding="utf-8", newline="") as fh:
        out_reader = csv.DictReader(fh)
        out_rows = list(out_reader)
    assert len(out_rows) == len(rows)
    for row in out_rows:
        for col in out_columns:
            if row[col] != "":
                out_non_empty_per_col[col] += 1

    non_empty_after = sum(out_non_empty_per_col.values())
    assert non_empty_before == non_empty_after, (
        f"Niezgodna liczba niepustych komórek: przed={non_empty_before}, po={non_empty_after}"
    )

    report_md = build_report(
        in_sha256=in_sha256,
        out_sha256=out_sha256,
        total_rows=len(out_rows),
        in_cols=len(in_columns),
        out_cols=len(out_columns),
        non_empty_before=non_empty_before,
        non_empty_after=non_empty_after,
        sheet_counts=sheet_counts,
        out_columns=out_columns,
        out_non_empty_per_col=out_non_empty_per_col,
    )
    OUT_REPORT_MD.write_text(report_md, encoding="utf-8")


def _describe_next_step_note(col: str, non_empty_count: int) -> str:
    """Zwraca zagregowaną uwagę audytową dla kolumny ``col``."""
    if col in COLUMN_AUDIT_NOTES:
        return COLUMN_AUDIT_NOTES[col]
    if col in EMPTY_DOMAIN_COLUMNS_FOR_NEXT_STEP or non_empty_count == 0:
        return "100% braków — kandydat do redukcji 45→36/37."
    if col.startswith(("k1_", "k2_", "k3_", "k4_")):
        return "Brak w części arkuszy (obecne tylko w DT i BP)."
    return "—"


def build_report(
    in_sha256: str,
    out_sha256: str,
    total_rows: int,
    in_cols: int,
    out_cols: int,
    non_empty_before: int,
    non_empty_after: int,
    sheet_counts: Counter[str],
    out_columns: list[str],
    out_non_empty_per_col: Counter[str],
) -> str:
    """Buduje zagregowany raport Markdown dokumentujący bezstratny krok 60 -> 45."""
    lines: list[str] = [
        "# Raport redukcji strukturalnej CSV: 60 → 45 kolumn domenowych",
        "",
        "## 1. Metadane wejścia i wyjścia",
        "",
        f"- **Plik wejściowy:** `{IN_CSV.relative_to(ROOT_DIR)}` "
        f"({total_rows} wierszy × {in_cols} kolumn: 2 techniczne + 60 źródłowych)",
        f"- **SHA-256 wejścia:** `{in_sha256}`",
        f"- **Plik wyjściowy:** `{OUT_CSV.relative_to(ROOT_DIR)}` "
        f"({total_rows} wierszy × {out_cols} kolumn: 2 techniczne + 45 logicznych)",
        f"- **SHA-256 wyjścia:** `{out_sha256}`",
        "- **Zakres poufności (Załącznik A):** raport zawiera wyłącznie zagregowane statystyki schematu, liczebności i kontrole bezstratności (bez indywidualnych identyfikatorów `nr_sztuki` oraz bez surowych wierszy dłużyc).",
        "",
        "## 2. Dowód bezstratności operacji",
        "",
        f"- **Liczba wierszy przed / po:** `{total_rows}` / `{total_rows}` (bez zmian).",
        f"- **Liczba kolumn przed / po:** `{in_cols}` (`60` domenowych) → `{out_cols}` (`45` domenowych), usunięto dokładnie `{in_cols - out_cols}` kolumn `*_merged2`.",
        f"- **Łączna liczba niepustych komórek przed / po:** `{non_empty_before}` / `{non_empty_after}` (`różnica = {non_empty_before - non_empty_after}`).",
        "- **Rozkład wierszy per arkusz (niezmieniony):** "
        + ", ".join(f"`{name}`: {cnt}" for name, cnt in sheet_counts.items())
        + ".",
        "",
        "### Lista 15 usuniętych kolumn (`*_merged2` — prawe połówki scalonych nagłówków z wiersza 2)",
        "",
        "| # | Usunięta kolumna | Sekcja w Excelu | Kolumna Excel | Zakres scalenia | Zachowana kolumna główna | Niepuste |",
        "| ---: | :--- | :--- | :---: | :---: | :--- | ---: |",
    ]

    for idx, spec in enumerate(EXPECTED_DROPPED_COLUMNS, start=1):
        lines.append(
            f"| {idx} | `{spec.col_name}` | {spec.section} | `{spec.excel_col}` | "
            f"`{spec.merged_range}` | `{spec.paired_kept_col}` | 0 |"
        )

    lines.extend(
        [
            "",
            "## 3. Czego celowo NIE zmodyfikowano w tym kroku (pozostawiono do audytu)",
            "",
            "- **8 całkowicie pustych kolumn domenowych (`k1_dolna_kora`, `k1_gorna_kora`, `k1_miazszosc`, `k2_kora`, `k2_miazszosc`, `k3_kora`, `k3_miazszosc`, `k4_kora`):** pozostawione do jawnego udokumentowania w sekcji audytu braków oraz ewentualnej redukcji `45 → 36/37`.",
            "- **`k4_miazszosc`:** zachowana wraz z 2 przesuniętymi wpisami `'WC0'` w `Dąbrowa Tarnowska`.",
            "- **Niespójność jednostek `srednica_bk_cm`:** wartości w metrach (`Kalisz Pomorski`, `Wymiarki`) oraz centymetrach (`Olesno`, `Dąbrowa Tarnowska`) pozostawione bez przeliczania.",
            "- **Anomalie identyfikacji (`lp` vs `nr_sztuki` w `Dąbrowa Tarnowska`, duplikat `nr_sztuki` w `Biała Podlaska`):** pozostawione bez korekt.",
            "- **Ziarnistość wiersza (`1 wiersz Excela = 1 wiersz CSV`) i brakujące wymiary/klasy w kolejnych warstwach dłużyc:** zachowane bez agregacji i bez uzupełniania (`ffill`).",
            "",
            "## 4. Katalog 47 zachowanych kolumn (2 techniczne + 45 logicznych)",
            "",
            "| # | Kolumna CSV | Niepuste (z 684) | Wypełnienie | Uwaga do audytu |",
            "| ---: | :--- | ---: | ---: | :--- |",
        ]
    )

    for idx, col in enumerate(out_columns, start=1):
        nn = out_non_empty_per_col[col]
        pct = 100.0 * nn / total_rows if total_rows else 0.0
        note = _describe_next_step_note(col, nn)
        lines.append(f"| {idx} | `{col}` | {nn} | {pct:.1f}% | {note} |")

    lines.append("")
    return "\n".join(lines)


if __name__ == "__main__":
    transform_60_to_45()
    print(f"Zapisano: {OUT_CSV}")
    print(f"Zapisano: {OUT_REPORT_MD}")
