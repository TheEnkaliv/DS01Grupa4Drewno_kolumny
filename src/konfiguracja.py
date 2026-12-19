"""Wspólna konfiguracja ścieżek i plików źródłowych projektu.

Jedno miejsce, w którym projekt:

- odnajduje katalog główny (lokalnie, w Google Colab, na Dysku Google),
- wyszukuje główny plik z wadami drewna i opcjonalny plik tarcicy,
- wyznacza katalogi ``dane/raw`` (tylko do odczytu), ``dane/interim`` i ``wyniki``,
- czyści artefakty z poprzedniego uruchomienia, nie dotykając ``dane/raw``.

Z modułu korzystają wszystkie notatniki i ``src/export_csv_60.py``. Funkcja :func:`przygotuj_srodowisko`
przygotowuje dane w Google Colab (kopiowanie plików ``.xlsx`` z sesji i z Dysku Google, wgrywanie), więc
w notatnikach zostaje tylko krótki rozruch, który odnajduje folder ``src/``.
Plik z wadami rozpoznawany jest po zawartości (nagłówek ``Nr sztuki`` w pierwszym wierszu arkusza),
a nie po nazwie ani skrócie SHA-256, dzięki czemu kolejne partie danych w tym samym formacie
są wykrywane bez zmian w kodzie. Skrót SHA-256 pliku referencyjnego służy wyłącznie do informacji.
"""

from __future__ import annotations

import hashlib
import os
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path

import openpyxl

NAZWA_PROJEKTU = "DS01Grupa4Drewno"
ZMIENNA_PLIKU_WAD = "DREWNO_XLSX_WADY"
ZMIENNA_PLIKU_TARCICY = "DREWNO_XLSX_TARCICA"

# Skrót SHA-256 pliku referencyjnego, na którym zespół zbudował projekt.
# Inny skrót nie blokuje pracy: kontrola ma charakter informacyjny (patrz export_csv_60.kontrola_pliku_referencyjnego).
SHA256_PLIKU_REFERENCYJNEGO = "8536e13375b140617a3d337442afecff5f840533a60f76a482a15ef92bf1bd44"

# Nagłówek, po którym rozpoznajemy arkusz z pomiarami dłużyc (pierwszy wiersz arkusza)
_NAGLOWEK_ARKUSZA_WAD = "nr sztuki"
_KATALOGI_CACHE = {"__pycache__", ".ipynb_checkpoints"}


@dataclass(frozen=True)
class SciezkiProjektu:
    """Ścieżki projektu wyznaczone przez :func:`znajdz_projekt`."""

    katalog_glowny: Path
    katalog_raw: Path
    katalog_interim: Path
    katalog_wyniki: Path
    plik_wad: Path
    plik_tarcicy: Path | None

    @property
    def plik_csv_60(self) -> Path:
        """Bezstratny eksport arkuszy wad do CSV (wynik ``src/export_csv_60.py``)."""
        return self.katalog_interim / "analizy_wad_drewna_csv_60.csv"

    @property
    def plik_legendy(self) -> Path:
        """Legenda kodów wad wyodrębniona z arkuszy źródłowych."""
        return self.katalog_interim / "analizy_wad_drewna_legenda.csv"

    @property
    def plik_raportu_csv_60(self) -> Path:
        """Raport z eksportu (bilans wierszy, katalog kolumn, kontrola pliku referencyjnego)."""
        return self.katalog_interim / "analizy_wad_drewna_csv_60_raport.md"

    @property
    def plik_wymagan(self) -> Path:
        """Notatka z wymaganiami klienta."""
        return self.katalog_raw / "wymagania klienta.md"


def oblicz_sha256(sciezka: Path) -> str:
    """Zwraca szesnastkowy skrót SHA-256 wskazanego pliku."""
    skrot = hashlib.sha256()
    with Path(sciezka).open("rb") as plik:
        for blok in iter(lambda: plik.read(65536), b""):
            skrot.update(blok)
    return skrot.hexdigest()


def czy_plik_wad(sciezka: Path) -> bool:
    """Sprawdza, czy skoroszyt zawiera co najmniej jeden arkusz z nagłówkiem ``Nr sztuki`` w wierszu 1."""
    try:
        skoroszyt = openpyxl.load_workbook(sciezka, read_only=True, data_only=True)
    except Exception:  # uszkodzony lub niebędący skoroszytem plik nie jest plikiem wad
        return False
    try:
        for arkusz in skoroszyt.worksheets:
            for wiersz in arkusz.iter_rows(min_row=1, max_row=1, values_only=True):
                naglowki = {" ".join(str(v).split()).lower() for v in wiersz if v is not None}
                if _NAGLOWEK_ARKUSZA_WAD in naglowki:
                    return True
        return False
    finally:
        skoroszyt.close()


def _pliki_xlsx(katalog: Path) -> list[Path]:
    """Lista plików .xlsx w katalogu, bez plików tymczasowych Excela (``~$``)."""
    if not katalog.is_dir():
        return []
    return sorted(p for p in katalog.glob("*.xlsx") if p.is_file() and not p.name.startswith("~$"))


def znajdz_plik_wad(katalog: Path) -> Path | None:
    """Zwraca plik z wadami w katalogu: wskazany zmienną środowiskową, a w przeciwnym razie rozpoznany po zawartości."""
    sciezka_env = os.environ.get(ZMIENNA_PLIKU_WAD)
    if sciezka_env and Path(sciezka_env).is_file() and Path(sciezka_env).parent.resolve() == Path(katalog).resolve():
        return Path(sciezka_env)
    kandydaci = [p for p in _pliki_xlsx(Path(katalog)) if czy_plik_wad(p)]
    if not kandydaci:
        return None
    # Przy kilku plikach wad pierwszeństwo ma plik referencyjny, potem pierwszy alfabetycznie
    for kandydat in kandydaci:
        if oblicz_sha256(kandydat) == SHA256_PLIKU_REFERENCYJNEGO:
            return kandydat
    return kandydaci[0]


def znajdz_plik_tarcicy(katalog: Path, plik_wad: Path) -> Path | None:
    """Zwraca opcjonalny plik tarcicy: wskazany zmienną środowiskową albo pierwszy inny .xlsx niż plik wad."""
    sciezka_env = os.environ.get(ZMIENNA_PLIKU_TARCICY)
    if sciezka_env and Path(sciezka_env).is_file():
        return Path(sciezka_env)
    inne = [p for p in _pliki_xlsx(Path(katalog)) if p.resolve() != Path(plik_wad).resolve() and not czy_plik_wad(p)]
    return inne[0] if inne else None


def _uklad_katalogu(baza: Path) -> tuple[Path, Path, Path] | None:
    """Dla katalogu bazowego zwraca (katalog_glowny, katalog_danych, plik_wad), preferując układ ``dane/raw``."""
    for katalog_danych, katalog_raw in ((baza / "dane", baza / "dane" / "raw"), (baza / "dane", baza / "dane"), (baza, baza)):
        plik = znajdz_plik_wad(katalog_raw)
        if plik is not None:
            return baza, katalog_danych, plik
    return None


def znajdz_projekt(katalogi_bazowe: list[Path]) -> SciezkiProjektu:
    """Wyznacza ścieżki projektu, przeszukując podane katalogi (w kolejności).

    Zmienna środowiskowa ``DREWNO_XLSX_WADY`` ma pierwszeństwo przed wyszukiwaniem.
    Tworzy katalogi ``dane/interim`` i ``wyniki``; ``dane/raw`` pozostaje nienaruszony.
    """
    wynik = None
    sciezka_env = os.environ.get(ZMIENNA_PLIKU_WAD)
    if sciezka_env and Path(sciezka_env).is_file():
        plik = Path(sciezka_env)
        katalog_raw = plik.parent
        if katalog_raw.name == "raw" and katalog_raw.parent.name == "dane":
            wynik = (katalog_raw.parent.parent, katalog_raw.parent, plik)
        elif katalog_raw.name == "dane":
            wynik = (katalog_raw.parent, katalog_raw, plik)
        else:
            wynik = (katalog_raw, katalog_raw, plik)
    else:
        for baza in katalogi_bazowe:
            if Path(baza).is_dir():
                wynik = _uklad_katalogu(Path(baza))
                if wynik is not None:
                    break

    if wynik is None:
        sprawdzone = ", ".join(str(p) for p in katalogi_bazowe)
        raise FileNotFoundError(
            "Nie znaleziono pliku .xlsx z pomiarami wad drewna (arkusz z nagłówkiem 'Nr sztuki') "
            f"w 'dane/raw/' ani 'dane/' (sprawdzone: {sprawdzone}). "
            f"Umieść plik w 'dane/raw/' albo wskaż go zmienną środowiskową {ZMIENNA_PLIKU_WAD}."
        )

    katalog_glowny, katalog_danych, plik_wad = wynik
    katalog_interim = katalog_danych / "interim"
    katalog_wyniki = katalog_glowny / "wyniki"
    katalog_interim.mkdir(parents=True, exist_ok=True)
    katalog_wyniki.mkdir(parents=True, exist_ok=True)
    return SciezkiProjektu(
        katalog_glowny=katalog_glowny,
        katalog_raw=plik_wad.parent,
        katalog_interim=katalog_interim,
        katalog_wyniki=katalog_wyniki,
        plik_wad=plik_wad,
        plik_tarcicy=znajdz_plik_tarcicy(plik_wad.parent, plik_wad),
    )


def wyczysc_artefakty(sciezki: SciezkiProjektu) -> int:
    """Usuwa artefakty poprzedniego uruchomienia (``dane/interim``, ``wyniki``, katalogi cache).

    Katalog z plikami źródłowymi (``dane/raw``) jest chroniony: funkcja przerywa pracę,
    jeśli w czyszczonym katalogu znajdzie plik ``.xlsx``.
    """
    katalog_glowny = sciezki.katalog_glowny.resolve()
    katalog_zrodla = sciezki.plik_wad.parent.resolve()
    usuniete_lacznie = 0

    for katalog in (sciezki.katalog_interim, sciezki.katalog_wyniki):
        katalog = katalog.resolve()
        if katalog.name not in {"interim", "wyniki"}:
            raise ValueError(f"Niedozwolony katalog do czyszczenia (dane/raw jest chronione): {katalog}")
        if not katalog.is_relative_to(katalog_glowny) or katalog == katalog_glowny:
            raise ValueError(f"Katalog musi znajdować się wewnątrz katalogu projektu: {katalog}")
        if katalog == katalog_zrodla:
            raise ValueError(f"Odmowa czyszczenia katalogu z plikiem źródłowym .xlsx: {katalog}")
        if not katalog.exists():
            print(f"- {katalog.name}/: brak katalogu (pominięto)")
            continue
        if any(p.is_file() and p.suffix.lower() == ".xlsx" for p in katalog.rglob("*")):
            raise RuntimeError(f"Ochrona plików źródłowych: wykryto plik .xlsx wewnątrz '{katalog}'.")

        usuniete = 0
        for element in sorted(katalog.iterdir()):
            if element.name == ".gitkeep":
                continue
            if element.is_dir():
                shutil.rmtree(element)
            else:
                element.unlink()
            usuniete += 1
        usuniete_lacznie += usuniete
        print(f"- {katalog.name}/: usunięto {usuniete} elem.")

    usuniete_cache = 0
    for obecny, podkatalogi, _ in os.walk(katalog_glowny):
        podkatalogi[:] = [d for d in podkatalogi if d not in {".git", ".venv"}]
        for nazwa in [d for d in podkatalogi if d in _KATALOGI_CACHE]:
            shutil.rmtree(Path(obecny) / nazwa)
            podkatalogi.remove(nazwa)
            usuniete_cache += 1
    usuniete_lacznie += usuniete_cache
    print(f"- katalogi cache (__pycache__, .ipynb_checkpoints): usunięto {usuniete_cache}")
    print("- dane/raw: nienaruszone")
    return usuniete_lacznie


def opis_srodowiska(sciezki: SciezkiProjektu) -> str:
    """Krótki opis wykrytych ścieżek i plików do wypisania w notatniku."""
    sha = oblicz_sha256(sciezki.plik_wad)
    status_sha = "plik referencyjny" if sha == SHA256_PLIKU_REFERENCYJNEGO else "inny niż referencyjny (informacyjnie)"
    tarcica = (
        f"{sciezki.plik_tarcicy.name} ({sciezki.plik_tarcicy.stat().st_size / 1024:.1f} KB)"
        if sciezki.plik_tarcicy is not None
        else "brak (opcjonalny)"
    )
    return "\n".join([
        f"Katalog projektu : {sciezki.katalog_glowny}",
        f"Plik wad         : {sciezki.plik_wad.name} ({sciezki.plik_wad.stat().st_size / 1024:.1f} KB)",
        f"SHA-256 pliku wad: {sha[:12]}... ({status_sha})",
        f"Plik tarcicy     : {tarcica}",
        f"dane/interim     : {sciezki.katalog_interim}",
        f"wyniki           : {sciezki.katalog_wyniki}",
    ])


def przygotuj_srodowisko(katalog_projektu: Path) -> Path:
    """Przygotowuje dane wejściowe po odnalezieniu projektu i zwraca jego katalog główny.

    W Google Colab, gdy w ``dane/raw/`` nie ma jeszcze pliku z wadami, kopiuje tam pliki ``.xlsx`` wgrane
    do sesji (``/content``), a w razie potrzeby z Dysku Google (``Mój dysk`` i ``Mój dysk/DS01Grupa4Drewno``).
    Jeśli pliku z wadami nadal brak, prosi o jego wgranie. Lokalnie niczego nie kopiuje: plik ma leżeć
    w ``dane/raw/`` albo być wskazany zmienną środowiskową ``DREWNO_XLSX_WADY``.
    """
    katalog_projektu = Path(katalog_projektu)
    w_colab = "google.colab" in sys.modules
    katalog_raw = katalog_projektu / "dane" / "raw"
    katalog_raw.mkdir(parents=True, exist_ok=True)

    def jest_plik_wad() -> bool:
        return any(czy_plik_wad(p) for p in _pliki_xlsx(katalog_raw))

    def skopiuj_z(katalog: Path) -> None:
        for plik in _pliki_xlsx(katalog):
            if not (katalog_raw / plik.name).exists():
                shutil.copy2(plik, katalog_raw / plik.name)
                print("Skopiowano do dane/raw/:", plik.name)

    if w_colab and not jest_plik_wad():
        skopiuj_z(Path("/content"))
        if not jest_plik_wad():
            try:
                from google.colab import drive  # dostępne tylko w Colab

                drive.mount("/content/drive")
                moj_dysk = Path("/content/drive/MyDrive")
                for katalog in (moj_dysk, moj_dysk / NAZWA_PROJEKTU):
                    skopiuj_z(katalog)
            except Exception as blad:  # brak zgody na Dysk albo inny problem: przechodzimy do wgrania pliku
                print("Dysk Google niedostępny:", blad)
        if not jest_plik_wad():
            from google.colab import files

            print("Wgraj plik .xlsx z wadami drewna (opcjonalnie także plik tarcicy):")
            for nazwa, tresc in files.upload().items():
                (katalog_raw / nazwa).write_bytes(tresc)
                print("Zapisano do dane/raw/:", nazwa)

    print("Środowisko    :", "Google Colab" if w_colab else "lokalne")
    print("Katalog projektu:", katalog_projektu)
    print("Plik z wadami w dane/raw/:", "jest" if jest_plik_wad() else "BRAK (zobacz README, sekcja Uruchomienie)")
    return katalog_projektu
