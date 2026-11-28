# DS01 — Grupa 4 („Drewno”)

Projekt zespołowy **Grupy 4 („Drewno”)** realizowany w ramach kursu *Przetwarzanie danych i Feature Engineering* na studiach podyplomowych **Data Science – Analiza danych od podstaw** (Politechnika Wrocławska).

Zadanie bazuje w uproszczonej formie na **Temacie 16** (*Ocena jakości kłód sosny zwyczajnej na podstawie rozkładu wad – klasyfikacja z wyjaśnialnością*) z dokumentu `doc/Praca_koncowa_wymagania_i_40_tematow.pdf` i jest prowadzone zgodnie z układem szablonu `ZALICZENIE_szablon.ipynb`, programem kursu `doc/PLAN_KURSU.pdf` oraz kryteriami oceny z `doc/ZADANIE_ZALICZENIOWE.pdf`.

---

## Opis zadania

### Wymagania klienta

Zgodnie z plikiem `dane/raw/wymagania klienta.md` projekt adresuje trzy punkty określone przez klienta:
1. Zaproponowanie możliwych analiz, cech i wniosków możliwych do uzyskania ze zbioru `dane/raw/ANALIZY wad drewna-calosc_2.xlsx`.
2. Zbadanie, czy i w jaki sposób można połączyć dane podstawowe z drugim przekazanym plikiem `dane/raw/Tarcica PN-EN.zm v.2.xlsx` (w notatce klienta wskazanym jako `Tarcica PN-EN v.2.xlsx`).
3. Przygotowanie fundamentu pod dalsze doprecyzowanie zakresu prac po wyborze docelowego kierunku przez klienta.

### Podejście iteracyjne

Prace realizowane są etapowo — od zadania najprostszego do bardziej zaawansowanych rozszerzeń:

- **Iteracja 1 (Temat 16 — zakres bazowy):**
  Przekształcenie wielowarstwowych arkuszy kłód sosny z 5 nadleśnictw do poziomu pojedynczej dłużycy, audyt jakości i czyszczenie danych, inżynieria cech opisujących rozkład wad w 9 segmentach długości pnia (`0–14 m`), a następnie budowa i porównanie modeli klasyfikacji jakości drewna okrągłego (`WA0`/`WB0`/`WC0`/`WD` — w wariancie uproszczonym klasyfikacja binarna wyższej vs niższej jakości) wraz z wyjaśnialnością dla brakarza. Całość przetwarzania realizowana jest wewnątrz `Pipeline` zgodnie ze strukturą `ZALICZENIE_szablon.ipynb` (sekcje `0–13`).
- **Kolejne iteracje (rozszerzenia biznesowe):**
  Analiza porównawcza jakości surowca okrągłego i tarcicy klasyfikowanej wg norm `PN-75/D-01001` oraz `PN-EN 1611-1` na wspólnym poziomie agregacji (`Nadleśnictwo × strefa pnia × typ wady` — bez łączenia `1:1` na poziomie pojedynczych sztuk i bez wprowadzania wycieku informacji z etapu po przetarciu do modelu oceny kłód) oraz realizacja zakresu wybranego przez klienta.

### Zbiory danych

*(Poniższe zestawienie zawiera wyłącznie zagregowane metadane — bez indywidualnych obserwacji ani identyfikatorów sztuk.)*

- **`dane/raw/ANALIZY wad drewna-calosc_2.xlsx`** — 5 arkuszy odpowiadających 5 nadleśnictwom (*Kalisz Pomorski*, *Olesno*, *Wymiarki*, *Dąbrowa Tarnowska*, *Biała Podlaska*), łącznie 274 kłody sosny zwyczajnej w układzie wielowarstwowym wad w 9 odcinkach długości (`0–1,5 m` do `12,0–14,0 m`), podstawowe wymiary oraz klasa jakościowa na placu.
- **`dane/raw/Tarcica PN-EN.zm v.2.xlsx`** — 12 arkuszy zagregowanych zestawień klasyfikacji tarcicy (3 982 deski) dla tych samych 5 nadleśnictw i 3 stref pnia (*odziomkowe*, *środkowe*, *wierzchołkowe*) wg norm `PN` i `EN` z podziałem na wady decydujące o klasie.

### Zasady metodyczne i poufność

- **Zapobieganie wyciekowi informacji (*data leakage*):** podział na zbiór treningowy i testowy wykonywany przed eksploracją cech, imputacją oraz selekcją zmiennych; wszystkie transformacje zamknięte w `Pipeline`.
- **Odtwarzalność:** utrzymanie stałego ziarna losowości (`random_state`) w podziałach danych, walidacji krzyżowej oraz estymatorach.
- **Poufność danych (Załącznik A do `doc/Praca_koncowa_wymagania_i_40_tematow.pdf`):** dane mają charakter badawczy; repozytorium powinno pozostać prywatne, a w dokumentacji i raportach prezentowane są wyłącznie wyniki zagregowane.

---

## Struktura katalogów

```text
DS01Grupa4Drewno/
├── dane/
│   ├── raw/
│   │   ├── ANALIZY wad drewna-calosc_2.xlsx      # Surowe dane źródłowe kłód od klienta (tylko do odczytu)
│   │   ├── Tarcica PN-EN.zm v.2.xlsx             # Surowe zestawienia tarcicy od klienta wg norm PN i EN
│   │   └── wymagania klienta.md                  # Wymagania i pytania badawcze od klienta
│   └── interim/                                  # Generowane pośrednie pliki CSV i raporty konwersji
├── doc/
│   ├── PLAN_KURSU.pdf                            # Program kursu „Przetwarzanie danych i Feature Engineering”
│   ├── Praca_koncowa_wymagania_i_40_tematow.pdf  # Opis tematów końcowych (w tym Temat 16) i Załącznik A
│   └── ZADANIE_ZALICZENIOWE.pdf                   # Kryteria oceny zadania zaliczeniowego (progi 3.0–5.0)
├── src/
│   ├── export_csv_60.py                          # Bezstratny eksport danych źródłowych XLSX -> CSV (62 kol.) + raport
│   └── transform_60_to_45.py                     # Bezstratna redukcja kolumn *_merged2 (60 -> 45) + raport
├── wyniki/                                       # Wyjściowe wykresy, tabele i artefakty analizy
├── .gitignore                                    # Wykluczenia Git (m.in. .venv/, cache Pythona i Jupyter)
├── .venv/                                        # Lokalne środowisko wirtualne Python (ignorowane przez Git)
├── README.md                                     # Opis projektu oraz struktura katalogów repozytorium
└── ZALICZENIE_grupa_4.ipynb                      # Notatnik zaliczeniowy Grupy 4 (sekcje -1..13)
```

- **`dane/raw/`** — oryginalne, niemodyfikowane zbiory źródłowe (`.xlsx`) oraz wymagania przekazane przez klienta.
- **`dane/interim/`** — generowane z poziomu notatnika lub `src/` pośrednie pliki CSV oraz raporty konwersji.
- **`doc/`** — materiały dydaktyczne i formalne: plan kursu, wymagania zadania zaliczeniowego oraz katalog tematów końcowych wraz z zasadami poufności.
- **`src/`** — skrypty pomocnicze ETL używane przez notatnik (`export_csv_60.py`, `transform_60_to_45.py`).
- **Katalog główny (`/`)** — dokumentacja repozytorium (`README.md`), notatnik zaliczeniowy (`ZALICZENIE_grupa_4.ipynb`) oraz pliki konfiguracji środowiska (`.gitignore`, `.venv/`).

---

## Uruchomienie środowiska

- **Lokalnie (VS Code / Jupyter):** korzystaj ze środowiska wirtualnego `.venv/` lub zarejestrowanego jądra Jupyter `Python (.venv DS01Grupa4Drewno)` wskazującego na `.venv/bin/python`.
- **Google Colab:** w przypadku uruchamiania notatnika w środowisku Colab pliki z katalogu `dane/` należy udostępnić bezpośrednio po stronie sesji Colab (np. w `/content` lub na Google Drive), ponieważ zdalne jądro Colab nie ma bezpośredniego dostępu do lokalnych ścieżek na maszynie SSH.
