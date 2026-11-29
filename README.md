# DS01 — Grupa 4 („Drewno”)

Projekt zespołowy **Grupy 4 („Drewno”)** realizowany w ramach kursu *Przetwarzanie danych i Feature Engineering* na studiach podyplomowych **Data Science – Analiza danych od podstaw** (Politechnika Wrocławska).

Zadanie bazuje w uproszczonej formie na **Temacie 16** (*Ocena jakości kłód sosny zwyczajnej na podstawie rozkładu wad – klasyfikacja z wyjaśnialnością*) z dokumentacji tematów końcowych i jest prowadzone zgodnie z programem kursu, kryteriami oceny zadania zaliczeniowego oraz układem notatnika `ZALICZENIE_grupa_4.ipynb`.

---

## Opis zadania

### Wymagania klienta

Zgodnie z plikiem `dane/raw/wymagania klienta.md` projekt adresuje trzy punkty określone przez klienta:
1. Zaproponowanie możliwych analiz, cech i wniosków możliwych do uzyskania z głównego zbioru źródłowego `.xlsx` (dane pomiarowe kłód i wad drewna).
2. Zbadanie, czy i w jaki sposób można połączyć dane podstawowe z drugim przekazanym plikiem `.xlsx` (zestawienia klasyfikacji tarcicy wg norm `PN` i `EN`).
3. Przygotowanie fundamentu pod dalsze doprecyzowanie zakresu prac po wyborze docelowego kierunku przez klienta.

### Podejście iteracyjne

Prace realizowane są etapowo — od zadania najprostszego do bardziej zaawansowanych rozszerzeń:

- **Iteracja 1 (Temat 16 — zakres bazowy):**
  Przekształcenie wielowarstwowych arkuszy kłód sosny z 5 nadleśnictw do poziomu pojedynczej dłużycy, audyt jakości i czyszczenie danych, inżynieria cech opisujących rozkład wad w 9 segmentach długości pnia (`0–14 m`), a następnie budowa i porównanie modeli klasyfikacji jakości drewna okrągłego (`WA0`/`WB0`/`WC0`/`WD` — w wariancie uproszczonym klasyfikacja binarna wyższej vs niższej jakości) wraz z wyjaśnialnością dla brakarza. Całość przetwarzania realizowana jest wewnątrz `Pipeline` zgodnie ze strukturą `ZALICZENIE_grupa_4.ipynb` (sekcje `0–13`).
- **Kolejne iteracje (rozszerzenia biznesowe):**
  Analiza porównawcza jakości surowca okrągłego i tarcicy klasyfikowanej wg norm `PN-75/D-01001` oraz `PN-EN 1611-1` na wspólnym poziomie agregacji (`Nadleśnictwo × strefa pnia × typ wady` — bez łączenia `1:1` na poziomie pojedynczych sztuk i bez wprowadzania wycieku informacji z etapu po przetarciu do modelu oceny kłód) oraz realizacja zakresu wybranego przez klienta.

### Zbiory danych

*(Poniższe zestawienie zawiera wyłącznie zagregowane metadane — surowe pliki `.xlsx` są wykluczone przez `.gitignore` i przechowywane wyłącznie lokalnie.)*

- **Główny zbiór źródłowy `.xlsx` (wady drewna, w `dane/raw/`, poza repozytorium Git)** — 5 arkuszy odpowiadających 5 nadleśnictwom (*Kalisz Pomorski*, *Olesno*, *Wymiarki*, *Dąbrowa Tarnowska*, *Biała Podlaska*), łącznie 274 kłody sosny zwyczajnej w układzie wielowarstwowym wad w 9 odcinkach długości (`0–1,5 m` do `12,0–14,0 m`), podstawowe wymiary oraz klasa jakościowa na placu.
- **Opcjonalny zbiór uzupełniający `.xlsx` (zestawienia tarcicy, w `dane/raw/`, poza repozytorium Git)** — 12 arkuszy zagregowanych zestawień klasyfikacji tarcicy (3 982 deski) dla tych samych 5 nadleśnictw i 3 stref pnia (*odziomkowe*, *środkowe*, *wierzchołkowe*) wg norm `PN` i `EN` z podziałem na wady decydujące o klasie.

### Zasady metodyczne i poufność

- **Zapobieganie wyciekowi informacji (*data leakage*):** podział na zbiór treningowy i testowy wykonywany przed eksploracją cech, imputacją oraz selekcją zmiennych; wszystkie transformacje zamknięte w `Pipeline`.
- **Odtwarzalność:** utrzymanie stałego ziarna losowości (`random_state`) w podziałach danych, walidacji krzyżowej oraz estymatorach.
- **Poufność danych:** surowe dane źródłowe (`*.xlsx`) oraz materiały dydaktyczne (`doc/*.pdf`) są wykluczone z repozytorium przez `.gitignore` i przechowywane wyłącznie lokalnie, dzięki czemu repozytorium może być publiczne; w dokumentacji i raportach prezentowane są wyłącznie metadane oraz wyniki zagregowane.

---

## Struktura katalogów

```text
DS01Grupa4Drewno/
├── dane/
│   ├── raw/
│   │   ├── *.xlsx                                # Lokalne surowe pliki źródłowe od klienta (ignorowane przez Git)
│   │   └── wymagania klienta.md                  # Wymagania i pytania badawcze od klienta
│   └── interim/                                  # Generowane pośrednie pliki CSV i raporty konwersji
├── doc/
│   └── *.pdf                                     # Lokalne materiały dydaktyczne i wymagania kursu (ignorowane przez Git)
├── src/
│   ├── export_csv_60.py                          # Bezstratny eksport danych źródłowych XLSX -> CSV (62 kol.) + raport
│   └── transform_60_to_45.py                     # Bezstratna redukcja kolumn *_merged2 (60 -> 45) + raport
├── wyniki/                                       # Wyjściowe wykresy, tabele i artefakty analizy
├── .gitignore                                    # Wykluczenia Git (*.xlsx, doc/*.pdf, .venv/, cache, wyniki/)
├── .venv/                                        # Lokalne środowisko wirtualne Python (ignorowane przez Git)
├── README.md                                     # Opis projektu oraz struktura katalogów repozytorium
└── ZALICZENIE_grupa_4.ipynb                      # Notatnik zaliczeniowy Grupy 4 (sekcje -1..13)
```

- **`dane/raw/`** — lokalne, niemodyfikowane zbiory źródłowe (`.xlsx`, poza Git) oraz wymagania przekazane przez klienta.
- **`dane/interim/`** — generowane z poziomu notatnika lub `src/` pośrednie pliki CSV oraz raporty konwersji.
- **`doc/`** — lokalne materiały dydaktyczne i formalne kursu (`*.pdf`, poza Git).
- **`src/`** — skrypty pomocnicze ETL używane przez notatnik (`export_csv_60.py`, `transform_60_to_45.py`).
- **Katalog główny (`/`)** — dokumentacja repozytorium (`README.md`), notatnik zaliczeniowy (`ZALICZENIE_grupa_4.ipynb`) oraz pliki konfiguracji środowiska (`.gitignore`, `.venv/`).

---

## Uruchomienie środowiska

- **Dane wejściowe:** przed uruchomieniem umieść lokalne pliki źródłowe `.xlsx` w katalogu `dane/raw/` (lub wskaż główny plik przez zmienną środowiskową `DREWNO_XLSX_WADY`) — notatnik oraz `src/export_csv_60.py` wykrywają plik automatycznie.
- **Lokalnie (VS Code / Jupyter):** korzystaj ze środowiska wirtualnego `.venv/` lub zarejestrowanego jądra Jupyter `Python (.venv DS01Grupa4Drewno)` wskazującego na `.venv/bin/python`.
- **Google Colab:** w przypadku uruchamiania notatnika w środowisku Colab pliki z katalogu `dane/` należy udostępnić bezpośrednio po stronie sesji Colab (np. w `/content` lub na Google Drive), ponieważ zdalne jądro Colab nie ma bezpośredniego dostępu do lokalnych ścieżek na maszynie SSH.
