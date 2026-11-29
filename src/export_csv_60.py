"""Export the 60-column CSV dataset, legend table, and audit report from raw Excel.

Reads the primary wood-defects ``.xlsx`` workbook from ``dane/raw/`` without altering domain values
and writes:
- ``dane/interim/analizy_wad_drewna_csv_60.csv`` (684 rows x 62 columns)
- ``dane/interim/analizy_wad_drewna_legenda.csv`` (22 legend rows)
- ``dane/interim/analizy_wad_drewna_csv_60_raport.md`` (aggregated ETL report)
"""

from __future__ import annotations

import csv
import hashlib
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter

ROOT_DIR = Path(__file__).resolve().parent.parent
RAW_DIR = ROOT_DIR / "dane" / "raw"
INTERIM_DIR = ROOT_DIR / "dane" / "interim"
EXPECTED_SOURCE_SHA256 = "8536e13375b140617a3d337442afecff5f840533a60f76a482a15ef92bf1bd44"
ENV_SOURCE_XLSX = "DREWNO_XLSX_WADY"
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


def _kloda_upper_columns(prefix: str) -> list[str]:
    return [
        f"{prefix}_gorna_wk",
        f"{prefix}_gorna_wk_merged2",
        f"{prefix}_gorna_bk",
        f"{prefix}_gorna_bk_merged2",
        f"{prefix}_kora",
        f"{prefix}_twardziel",
        f"{prefix}_twardziel_merged2",
        f"{prefix}_klasa",
        f"{prefix}_miazszosc",
    ]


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
    + _kloda_upper_columns("k2")
    + _kloda_upper_columns("k3")
    + _kloda_upper_columns("k4")
)

MERGED2_COLUMNS: list[str] = [
    col for col in CANONICAL_60_COLUMNS if col.endswith("_merged2")
]

ALL_CSV_COLUMNS: list[str] = PROVENANCE_COLUMNS + CANONICAL_60_COLUMNS

# 1-based physical Excel column index -> canonical column name per sheet
SHEET_COLUMN_MAPS: dict[str, dict[int, str]] = {
    "Kalisz Pomorski": {
        1: "lp",
        2: "nr_sztuki",
        3: "klasa_na_kwicie",
        4: "klasa_na_placu",
        5: "dlugosc_m",
        6: "srednica_bk_cm",
        7: "miazszosc_m3",
        **{8 + i: col for i, col in enumerate(WADY_COLUMNS)},
    },
    "Olesno": {
        1: "lp",
        2: "nr_sztuki",
        3: "klasa_na_placu",
        4: "dlugosc_m",
        5: "srednica_bk_cm",
        6: "miazszosc_m3",
        **{7 + i: col for i, col in enumerate(WADY_COLUMNS)},
    },
    "Wymiarki": {
        1: "lp",
        2: "nr_sztuki",
        3: "klasa_na_placu",
        4: "dlugosc_m",
        5: "srednica_bk_cm",
        6: "miazszosc_m3",
        **{7 + i: col for i, col in enumerate(WADY_COLUMNS)},
    },
    "Dąbrowa Tarnowska": {
        1 + i: col for i, col in enumerate(CANONICAL_60_COLUMNS)
    },
    "Biała Podlaska": {
        1 + i: col for i, col in enumerate(CANONICAL_60_COLUMNS)
    },
}

SHEET_LP_COL: dict[str, int] = {
    "Kalisz Pomorski": 1,
    "Olesno": 1,
    "Wymiarki": 1,
    "Dąbrowa Tarnowska": 2,
    "Biała Podlaska": 2,
}

SHEET_ABBREV: dict[str, str] = {
    "Kalisz Pomorski": "KP",
    "Olesno": "O",
    "Wymiarki": "W",
    "Dąbrowa Tarnowska": "DT",
    "Biała Podlaska": "BP",
}

COLUMN_NOTES: dict[str, str] = {
    "source_sheet": "Kolumna techniczna: dokładna nazwa arkusza źródłowego.",
    "excel_row": "Kolumna techniczna: numer wiersza w arkuszu źródłowym (1-based).",
    "nadlesnictwo": "Rozpakowanie scalenia pionowego w DT (A3:A166='Tarnów') i BP (A3:A271='Biała Podlaska'); brak kolumny w KP/O/W.",
    "klasa_na_kwicie": "Kolumna C w KP jest ukryta w Excelu; brak kolumny w O i W; w BP kolumna D jest pusta.",
    "srednica_bk_cm": "Uwaga na niespójność jednostek w źródle: KP i W to wynik formuły w metrach (~0.25-0.35), O i DT w centymetrach (~30-35) — nieprzeliczane w CSV.",
    "k4_miazszosc": "Nominalnie pusta kolumna kłody IV; zawiera 2 przesunięte wpisy 'WC0' w DT (zachowane bez korekty).",
}


@dataclass
class SheetAudit:
    """Aggregated audit metrics for a single Excel worksheet."""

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


def compute_sha256(path: Path) -> str:
    """Return hex SHA-256 digest of ``path``."""
    digest = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def resolve_source_xlsx(
    raw_dir: Path = RAW_DIR, source_xlsx: Path | None = None
) -> Path:
    """Resolve the local source ``.xlsx`` workbook without hardcoding its filename."""
    if source_xlsx is not None:
        candidate = Path(source_xlsx)
        if candidate.is_file():
            return candidate
        raise FileNotFoundError(f"Brak wskazanego pliku źródłowego .xlsx: {candidate}")

    env_path = os.environ.get(ENV_SOURCE_XLSX)
    if env_path:
        candidate = Path(env_path)
        if candidate.is_file():
            return candidate
        raise FileNotFoundError(
            f"Zmienna środowiskowa {ENV_SOURCE_XLSX} wskazuje na nieistniejący plik: {candidate}"
        )

    candidates = sorted(
        p
        for p in raw_dir.glob("*.xlsx")
        if p.is_file() and not p.name.startswith("~$")
    )
    for candidate in candidates:
        if compute_sha256(candidate) == EXPECTED_SOURCE_SHA256:
            return candidate

    expected_sheets = set(SHEET_COLUMN_MAPS.keys())
    for candidate in candidates:
        wb = openpyxl.load_workbook(candidate, read_only=True, data_only=True)
        try:
            if expected_sheets.issubset(set(wb.sheetnames)):
                return candidate
        finally:
            wb.close()

    raise FileNotFoundError(
        f"Nie znaleziono źródłowego pliku .xlsx w '{raw_dir}'. "
        f"Umieść plik lokalnie w katalogu 'dane/raw/' lub ustaw zmienną środowiskową {ENV_SOURCE_XLSX}."
    )


def format_csv_value(val: Any) -> Any:
    """Format native openpyxl cell value cleanly for raw CSV output."""
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return int(val)
    return val


def resolve_vertical_merge_value(ws: Any, row: int, col: int) -> Any:
    """Return cell value or top-left value if covered by a merged range."""
    direct = ws.cell(row, col).value
    if direct is not None:
        return direct
    for rng in ws.merged_cells.ranges:
        if rng.min_row <= row <= rng.max_row and rng.min_col <= col <= rng.max_col:
            return ws.cell(rng.min_row, rng.min_col).value
    return None


def is_summary_row(
    sheet_name: str, non_empty_cells: list[tuple[int, Any]]
) -> bool:
    """Identify non-data summary row (single numeric value in miazszosc_m3)."""
    if len(non_empty_cells) != 1:
        return False
    col_idx, val = non_empty_cells[0]
    col_name = SHEET_COLUMN_MAPS[sheet_name][col_idx]
    return col_name == "miazszosc_m3" and isinstance(val, (int, float))


def export_csv_60(source_xlsx: Path | None = None) -> None:
    """Parse source Excel file and emit 60-col CSV, legend CSV, and report."""
    assert len(CANONICAL_60_COLUMNS) == 60, len(CANONICAL_60_COLUMNS)
    assert len(MERGED2_COLUMNS) == 15, len(MERGED2_COLUMNS)
    assert len(ALL_CSV_COLUMNS) == 62, len(ALL_CSV_COLUMNS)

    src_path = resolve_source_xlsx(source_xlsx=source_xlsx)
    sha256 = compute_sha256(src_path)
    wb_val = openpyxl.load_workbook(src_path, data_only=True)
    wb_frm = openpyxl.load_workbook(src_path, data_only=False)

    data_records: list[dict[str, Any]] = []
    legend_records: list[dict[str, Any]] = []
    sheet_audits: list[SheetAudit] = []

    non_null_counts: dict[str, int] = {col: 0 for col in ALL_CSV_COLUMNS}
    formula_counts: dict[str, int] = {col: 0 for col in ALL_CSV_COLUMNS}
    header_samples: dict[str, tuple[str, str]] = {}

    for sheet_name in wb_val.sheetnames:
        ws = wb_val[sheet_name]
        ws_frm = wb_frm[sheet_name]
        col_map = SHEET_COLUMN_MAPS[sheet_name]
        lp_col = SHEET_LP_COL[sheet_name]

        mapped_indices = set(col_map.keys())
        expected_indices = set(range(1, ws.max_column + 1))
        assert mapped_indices == expected_indices, (
            f"Unmapped columns in {sheet_name}: "
            f"{expected_indices ^ mapped_indices}"
        )

        # Capture header labels from rows 1-2 (using DT/BP for full 60-col labels)
        if sheet_name == "Dąbrowa Tarnowska":
            for c_idx, cname in col_map.items():
                r1 = resolve_vertical_merge_value(ws, 1, c_idx)
                r2 = resolve_vertical_merge_value(ws, 2, c_idx)
                header_samples[cname] = (
                    "" if r1 is None else str(r1).strip(),
                    "" if r2 is None else str(r2).strip(),
                )

        hidden_cols = sorted(
            col_let for col_let, dim in ws.column_dimensions.items() if dim.hidden
        )
        vertical_merges_col1 = sorted(
            str(rng)
            for rng in ws.merged_cells.ranges
            if rng.min_col == 1 and rng.max_col == 1 and rng.max_row >= 3
        )

        data_count = 0
        empty_count = 0
        summary_rows: list[tuple[int, int, Any]] = []
        legend_rows: list[int] = []

        for r in range(3, ws.max_row + 1):
            raw_vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
            non_empty = [
                (c_idx, v)
                for c_idx, v in enumerate(raw_vals, start=1)
                if v is not None
            ]

            # 1. Check emptiness BEFORE unpacking vertical merges in col A
            if not non_empty:
                empty_count += 1
                continue

            lp_val = ws.cell(r, lp_col).value

            # 2. Data row (lp is numeric)
            if isinstance(lp_val, (int, float)):
                row_dict: dict[str, Any] = {col: None for col in ALL_CSV_COLUMNS}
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

            # 3. Summary row (e.g. DT row 167 total volume)
            if is_summary_row(sheet_name, non_empty):
                col_idx, val = non_empty[0]
                summary_rows.append((r, col_idx, val))
                continue

            # 4. Legend row (text in col A)
            if len(non_empty) == 1 and non_empty[0][0] == 1 and isinstance(
                non_empty[0][1], str
            ):
                legend_records.append(
                    {
                        "source_sheet": sheet_name,
                        "excel_row": r,
                        "raw_text": non_empty[0][1].strip(),
                    }
                )
                legend_rows.append(r)
                continue

            raise ValueError(
                f"Unexpected non-data row in {sheet_name!r} row {r}: {non_empty}"
            )

        rows_from_3 = ws.max_row - 2
        assert (
            data_count + empty_count + len(summary_rows) + len(legend_rows)
            == rows_from_3
        ), f"Row balance mismatch in {sheet_name}"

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
            )
        )

    for col in MERGED2_COLUMNS:
        assert non_null_counts[col] == 0, (
            f"Expected 0 non-null values in {col}, found {non_null_counts[col]}"
        )

    INTERIM_DIR.mkdir(parents=True, exist_ok=True)

    with OUT_DATA_CSV.open("w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(
            fh, fieldnames=ALL_CSV_COLUMNS, delimiter=",", lineterminator="\n"
        )
        writer.writeheader()
        for rec in data_records:
            writer.writerow({k: format_csv_value(v) for k, v in rec.items()})

    with OUT_LEGEND_CSV.open("w", encoding="utf-8", newline="") as fh:
        writer = csv.DictWriter(
            fh,
            fieldnames=["source_sheet", "excel_row", "raw_text"],
            delimiter=",",
            lineterminator="\n",
        )
        writer.writeheader()
        writer.writerows(legend_records)

    report_md = build_report(
        sha256=sha256,
        total_rows=len(data_records),
        legend_count=len(legend_records),
        sheet_audits=sheet_audits,
        non_null_counts=non_null_counts,
        formula_counts=formula_counts,
        header_samples=header_samples,
    )
    OUT_REPORT_MD.write_text(report_md, encoding="utf-8")


def _sheet_col_lookup(cname: str) -> str:
    """Return compact per-sheet source Excel column letters for ``cname``."""
    parts = []
    for sname, abbrev in SHEET_ABBREV.items():
        inv = {v: k for k, v in SHEET_COLUMN_MAPS[sname].items()}
        if cname in inv:
            parts.append(f"{abbrev}:{get_column_letter(inv[cname])}")
        else:
            parts.append(f"{abbrev}:—")
    return " / ".join(parts)


def build_report(
    sha256: str,
    total_rows: int,
    legend_count: int,
    sheet_audits: list[SheetAudit],
    non_null_counts: dict[str, int],
    formula_counts: dict[str, int],
    header_samples: dict[str, tuple[str, str]],
) -> str:
    """Build aggregated Markdown ETL and audit-readiness report."""
    lines: list[str] = [
        "# Raport konwersji XLSX → CSV (60 kolumn źródłowych + 2 techniczne)",
        "",
        "## 1. Metadane wejścia i wyjścia",
        "",
        "- **Plik źródłowy:** lokalny arkusz `.xlsx` z katalogu `dane/raw/` (poza repozytorium Git)",
        f"- **SHA-256 pliku źródłowego:** `{sha256}`",
        f"- **Wyjściowy CSV (dane pośrednie):** `{OUT_DATA_CSV.relative_to(ROOT_DIR)}` "
        f"({total_rows} wierszy × {len(ALL_CSV_COLUMNS)} kolumn, UTF-8, separator `,`)",
        f"- **Wyjściowy CSV (legenda kodów wad):** `{OUT_LEGEND_CSV.relative_to(ROOT_DIR)}` "
        f"({legend_count} wierszy)",
        "- **Zakres poufności:** raport zawiera wyłącznie zagregowane statystyki schematu i bilansu wierszy (bez indywidualnych identyfikatorów `Nr sztuki` i bez surowych wierszy dłużyc).",
        "",
        "## 2. Bilans wierszy per arkusz",
        "",
        "| Arkusz | Wiersze (max_row) | Kolumny fizyczne | Wiersze od r. 3 | Dane (CSV) | Puste | Podsumowania | Legenda | Kontrola | Kolumny ukryte | Scalenia pionowe (kol. A) |",
        "| :--- | ---: | ---: | ---: | ---: | ---: | ---: | ---: | :---: | :--- | :--- |",
    ]

    tot_from_3 = tot_data = tot_empty = tot_sum = tot_leg = 0
    for sa in sheet_audits:
        tot_from_3 += sa.rows_from_3
        tot_data += sa.data_rows
        tot_empty += sa.empty_rows
        tot_sum += len(sa.summary_rows)
        tot_leg += len(sa.legend_rows)
        hidden_str = ", ".join(sa.hidden_cols) if sa.hidden_cols else "brak"
        vmerge_str = (
            ", ".join(sa.vertical_merges_col1) if sa.vertical_merges_col1 else "brak"
        )
        lines.append(
            f"| {sa.name} | {sa.max_row} | {sa.max_col} | {sa.rows_from_3} | "
            f"{sa.data_rows} | {sa.empty_rows} | {len(sa.summary_rows)} | "
            f"{len(sa.legend_rows)} | OK | {hidden_str} | {vmerge_str} |"
        )

    lines.append(
        f"| **RAZEM** | — | — | **{tot_from_3}** | **{tot_data}** | "
        f"**{tot_empty}** | **{tot_sum}** | **{tot_leg}** | **OK** | — | — |"
    )

    lines.extend(
        [
            "",
            "### Odfiltrowane wiersze specjalne (niebędące obserwacjami)",
            "",
        ]
    )
    for sa in sheet_audits:
        for r, col_idx, val in sa.summary_rows:
            lines.append(
                f"- **{sa.name}**, wiersz `{r}`, kolumna `{get_column_letter(col_idx)}`: "
                f"wiersz sumy/podsumowania (wartość `{val:.4f}`), wyłączony z CSV danych."
            )
        if sa.legend_rows:
            lines.append(
                f"- **{sa.name}**, wiersze `{min(sa.legend_rows)}–{max(sa.legend_rows)}` "
                f"({len(sa.legend_rows)} wierszy): legenda kodów wad wyeksportowana do "
                f"`{OUT_LEGEND_CSV.name}`."
            )

    lines.extend(
        [
            "",
            "## 3. Wykonane operacje techniczne (warstwa CSV 60)",
            "",
            "1. **Wyrównanie schematu do pełnej siatki 60 kolumn fizycznych** (`A..BH` z arkuszy `Dąbrowa Tarnowska` i `Biała Podlaska`) oraz dodanie 2 kolumn pochodzenia (`source_sheet`, `excel_row`) — łącznie **62 kolumny**.",
            "2. **Odczyt ukrytej kolumny `C` w arkuszu `Kalisz Pomorski`** (`klasa_na_kwicie`, 121 niepustych komórek).",
            "3. **Rozpakowanie scalenia pionowego w kolumnie `A` (`Nadleśnictwo`)** wyłącznie na wierszach danych (`A3:A166` = `'Tarnów'` w `Dąbrowa Tarnowska`, `A3:A271` = `'Biała Podlaska'` w `Biała Podlaska`). Sprawdzenie pustych wierszy odbywało się **przed** rozpakowaniem scalenia, aby nie zamienić pustych wierszy w niepuste.",
            "4. **Odczyt obliczonych wartości formuł (`data_only=True`)** bez przeliczania jednostek i bez modyfikacji wartości liczbowych.",
            "5. **Oddzielenie wierszy niebędących obserwacjami:** usunięcie pustych wierszy oraz wiersza podsumowania z głównej tabeli i przeniesienie bloków legendy do osobnego pliku CSV.",
            "6. **Asercja bezstratności 60 → 45:** potwierdzono, że wszystkie 15 kolumn `*_merged2` (prawe połówki scalonych nagłówków z wiersza 2) mają **0 niepustych wartości**.",
            "",
            "## 4. Czego celowo NIE zmieniono (pozostawiono do audytu danych)",
            "",
            "- **15 pustych kolumn `*_merged2` oraz 8 całkowicie pustych kolumn domenowych (`Kora`, `Miąższość` kłód I–III):** zachowano w komplecie do jawnej dokumentacji w audycie kolumn.",
            "- **Wielowarstwowość dłużyc:** zachowano oryginalną ziarnistość `1 wiersz Excela = 1 wiersz CSV` (bez agregacji do poziomu dłużycy).",
            "- **Niespójność jednostek `srednica_bk_cm`:** w `Kalisz Pomorski` i `Wymiarki` są to wartości z formuł w metrach, a w `Olesno` i `Dąbrowa Tarnowska` w centymetrach.",
            "- **Rozjazd `lp` vs `nr_sztuki` w `Dąbrowa Tarnowska` oraz duplikat `nr_sztuki` w `Biała Podlaska`:** pozostawiono dokładnie tak, jak w pliku źródłowym.",
            "- **Przesunięte wpisy `'WC0'` w `k4_miazszosc` (kolumna `BH` w `Dąbrowa Tarnowska`, 2 wystąpienia):** zachowano bez przesuwania.",
            "- **Braki wymiarów i klas na niższych warstwach tej samej kłody (`ffill`) oraz niejednorodne zapisy wad (np. `'g1, sz1'`):** pozostawiono w surowej postaci.",
            "",
            "## 5. Katalog wszystkich 62 kolumn",
            "",
            "| # | Kolumna CSV | Nagłówek Excel (R1 / R2) | Mapowanie arkuszy | Niepuste (z 684) | Wypełnienie | Formuły | Uwagi |",
            "| ---: | :--- | :--- | :--- | ---: | ---: | ---: | :--- |",
        ]
    )

    for idx, col in enumerate(ALL_CSV_COLUMNS, start=1):
        nn = non_null_counts[col]
        pct = 100.0 * nn / total_rows if total_rows else 0.0
        fcnt = formula_counts[col]
        if col in PROVENANCE_COLUMNS:
            hdr = "*(kolumna techniczna)*"
            src_map = "wszystkie arkusze"
        else:
            r1, r2 = header_samples[col]
            hdr = r1 if r1 == r2 or not r2 else f"{r1} / {r2}"
            src_map = _sheet_col_lookup(col)

        if col in MERGED2_COLUMNS:
            note = "Prawa połówka scalonego nagłówka (kandydat do usunięcia w 60→45)."
        elif col in COLUMN_NOTES:
            note = COLUMN_NOTES[col]
        elif nn == 0:
            note = "Kolumna domenowa z 100% braków."
        else:
            note = "—"

        lines.append(
            f"| {idx} | `{col}` | {hdr} | `{src_map}` | {nn} | {pct:.1f}% | {fcnt} | {note} |"
        )

    lines.append("")
    return "\n".join(lines)


if __name__ == "__main__":
    export_csv_60()
    print(f"Wrote {OUT_DATA_CSV}")
    print(f"Wrote {OUT_LEGEND_CSV}")
    print(f"Wrote {OUT_REPORT_MD}")
