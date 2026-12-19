# DS01 — Grupa 4 („Drewno”)

Projekt zespołowy **Grupy 4 („Drewno”)** realizowany w ramach kursu *Przetwarzanie danych i Feature Engineering* na studiach podyplomowych **Data Science – Analiza danych od podstaw** (Politechnika Wrocławska).

Zespół: Błażej Zięba, Wojciech Węgrzyn, Przemysław Załucki, Andrzej Patyk, Przemysław Waćkowski.

Zadanie bazuje w uproszczonej formie na **Temacie 16** (*Ocena jakości kłód sosny zwyczajnej na podstawie rozkładu wad – klasyfikacja z wyjaśnialnością*) z dokumentacji tematów końcowych i jest prowadzone zgodnie z programem kursu, kryteriami oceny zadania zaliczeniowego oraz układem szablonu notatnika zaliczeniowego.

---

## Praca do oceny

**Notatnik do oceny: [`ZALICZENIE_grupa_4_dluzyce.ipynb`](ZALICZENIE_grupa_4_dluzyce.ipynb)** (wariant D, klasyfikacja `klasa_na_placu` sprowadzonej do 2 klas: `WA0/WB0` vs `WC0/WD`, poziom 5,0).

Pozostałe pliki pełnią role pomocnicze albo archiwalne:

| Plik | Rola |
|---|---|
| `ZALICZENIE_grupa_4_dluzyce.ipynb` | **Notatnik do oceny.** Jedna dłużyca = jeden wiersz, sekcje -1…13 szablonu, zbiór odłożony otwierany dopiero w Sekcji 11. |
| `analiza_na_poziomie_dluzyc.ipynb` | Notatnik pomocniczy (eksploracyjny), w którym zaprojektowano agregację do dłużycy. Liczy na wszystkich dłużycach, łącznie z odłożonymi, więc **nie** jest oceną modelu. |
| `src/konfiguracja.py` | Wspólne wyszukiwanie projektu i plików (lokalnie, Colab, Dysk Google), katalogi `dane/interim` i `wyniki`, bezpieczne czyszczenie artefaktów. Używany przez notatniki i eksport. |
| `src/export_csv_60.py` | Bezstratny eksport arkuszy `.xlsx` do CSV (62 kolumny) z raportem. Kolumny rozpoznaje po nagłówkach, więc działa dla kolejnych partii w tym samym formacie; kontrola pliku referencyjnego jest oddzielona i tylko informacyjna. |
| `src/agregacja_dluzyc.py` | Reguła identyfikacji dłużycy, rozkodowanie kodów wad (jeden słownik `MAPOWANIE_KODOW`) i agregacja wierszy do jednej dłużycy. |
| `src/sprawdz_wyniki.py` | Kontrola przed commitem: przegląda wyniki zapisanych notatników i zgłasza wiersze z numerem sztuki obok klasy lub wartości (`python -m src.sprawdz_wyniki`). |
| `requirements.txt` | Wersje bibliotek, na których policzono liczby w opisach. |
| `archiwum/ZALICZENIE_grupa_4.ipynb` | Pierwsza wersja pracy (analiza na poziomie wierszy, 4 klasy). Zostawiona jako ślad; na początku notatnika wypisano jej znane błędy. |
| `archiwum/merger.ipynb` | Wczesny notatnik łączący arkusze. Nieużywany, zastąpiony przez `src/export_csv_60.py` i `src/agregacja_dluzyc.py`. |
| `archiwum/transform_60_to_45.py` | Wczesny skrypt usuwający 15 pustych kolumn `*_merged2` (60 → 45). Nieużywany; dopasowany wyłącznie do pliku referencyjnego. Uruchomienie: `python archiwum/transform_60_to_45.py`. |

---

## Opis zadania

### Wymagania klienta

Zgodnie z plikiem `dane/raw/wymagania klienta.md` projekt adresuje trzy punkty określone przez klienta:
1. Zaproponowanie możliwych analiz, cech i wniosków możliwych do uzyskania z głównego zbioru źródłowego `.xlsx` (dane pomiarowe kłód i wad drewna).
2. Zbadanie, czy i w jaki sposób można połączyć dane podstawowe z drugim przekazanym plikiem `.xlsx` (zestawienia klasyfikacji tarcicy wg norm `PN` i `EN`). Odpowiedź: **Sekcja 12.7** notatnika do oceny (połączenie możliwe tylko na poziomie nadleśnictwo × strefa pnia).
3. Przygotowanie fundamentu pod dalsze doprecyzowanie zakresu prac po wyborze docelowego kierunku przez klienta.

### Podejście

- **Notatnik do oceny:** przekształcenie wielowierszowych arkuszy dłużyc sosny z 5 nadleśnictw do poziomu pojedynczej dłużycy, audyt i czyszczenie danych, rozkodowanie kodów wad na liczby w 9 odcinkach i 3 strefach pnia, cechy pochodne, porównanie i strojenie modeli wewnątrz `Pipeline` (z powtarzaną i zagnieżdżoną walidacją krzyżową), interpretacja dla brakarza oraz ocena na zbiorze odłożonym.
- **Zbiór tarcicy:** porównanie jakości surowca okrągłego i tarcicy klasyfikowanej wg `PN-75/D-01001` na wspólnym poziomie agregacji (nadleśnictwo × strefa pnia), bez łączenia `1:1` na poziomie pojedynczych sztuk i bez przenoszenia informacji z etapu po przetarciu do modelu oceny dłużyc (Sekcja 12.7).

### Zbiory danych

*(Poniższe zestawienie zawiera wyłącznie zagregowane metadane — surowe pliki `.xlsx` są wykluczone przez `.gitignore` i przechowywane wyłącznie lokalnie.)*

- **Główny zbiór źródłowy `.xlsx` (wady drewna, w `dane/raw/`, poza repozytorium Git)** — 5 arkuszy odpowiadających 5 nadleśnictwom (*Kalisz Pomorski*, *Olesno*, *Wymiarki*, *Dąbrowa Tarnowska*, *Biała Podlaska*), 684 wiersze opisujące **274 dłużyce** sosny zwyczajnej (273 numery sztuk; nr 3031 w Białej Podlaskiej to dwie dłużyce), wady w 9 odcinkach długości (`0–1,5 m` do `12,0–14,0 m`), podstawowe wymiary oraz klasa jakościowa na placu.
- **Opcjonalny zbiór uzupełniający `.xlsx` (zestawienia tarcicy, w `dane/raw/`, poza repozytorium Git)** — 12 arkuszy zagregowanych zestawień klasyfikacji tarcicy (3 982 sztuki) dla tych samych 5 nadleśnictw i 3 stref pnia (*odziomkowe*, *środkowe*, *wierzchołkowe*) wg norm `PN` i `EN` z podziałem na wady decydujące o klasie. Wykorzystany w Sekcji 12.7; bez tego pliku notatnik pomija tę sekcję.

### Plik danych a plik referencyjny

Projekt zbudowano na pliku o skrócie SHA-256 `8536e133…` (145,2 KB). Poprawki po recenzji uruchamiano na pliku `5fbdf567…` (147,7 KB) o tej samej zawartości merytorycznej: identyczne arkusze i liczby wierszy (684, w tym 551 w zbiorze roboczym), te same 28 kolizji `lp` i te same odsetki braków (75,90% wszystkich komórek, 42,03% w cechach modelowych). Różnica skrótu wynika najpewniej z innego zapisu tego samego skoroszytu. Dlatego plik jest rozpoznawany **po zawartości**, a zgodność z plikiem referencyjnym sprawdza osobna, informacyjna kontrola w raporcie eksportu (`dane/interim/analizy_wad_drewna_csv_60_raport.md`, sekcja 5).

### Zależność wymiarów w pliku źródłowym

W arkuszach *Kalisz Pomorski* i *Wymiarki* średnica nie jest pomiarem, tylko formułą Excela liczoną z miąższości i długości. Miąższość nie jest nigdzie liczona z długości. Zależność cykliczna istnieje więc w tej postaci: reguła zgodności miąższości ze wzorem Hubera i korekta długości tym wzorem są niezależnym sprawdzeniem tylko w arkuszach, w których średnica jest pomiarem (*Olesno*, *Dąbrowa Tarnowska*; *Biała Podlaska* nie podaje wymiarów). Jedyna korekta długości (jedna dłużyca w Olesnie, błędne 40 m poprawione na 14 m) dotyczy właśnie takiego arkusza. Szczegóły: Sekcje 2.5 i 3 notatnika do oceny.

### Pytania do klienta

Pełna lista, generowana z kodu, jest w Sekcji 3 notatnika do oceny. Najważniejsze:

1. Czy wszystkie nadleśnictwa stosowały legendę kodów wad z arkuszy *Dąbrowa Tarnowska* i *Biała Podlaska*? (W *Wymiarkach* guzy są opisywane głównie jako małe `g0`, w pozostałych jako duże `g1`.)
2. Co oznaczają kody spoza legendy: `go`, `gz`, `asz`, `ssz`, `d`, `kw`, `h`, `owad`, `g05` i `31` (Olesno, nr 9970)?
3. Czy kolejne wiersze jednej dłużycy to dalszy ciąg opisu, czy różne strony pnia? (Huba i krzywizna powtarzają się w kolejnych wierszach tego samego odcinka.)
4. Czy nr 3031 (Biała Podlaska) to dwie różne dłużyce, a drugi blok nr 2317 (Dąbrowa Tarnowska) to dalszy ciąg tej samej dłużycy?
5. Jaka jest długość dłużyc z Białej Podlaskiej (przyjęto 14 m)?
6. Czy strefy pnia w pliku tarcicy odpowiadają kłodom I, II–III i IV, i co oznaczają numerowane wiersze nad wierszem „Suma” w górnej tabeli każdego arkusza tarcicy?

### Zasady metodyczne i poufność

- **Zapobieganie wyciekowi informacji (*data leakage*):** podział na zbiór roboczy i odłożony wykonywany przed eksploracją cech, imputacją oraz selekcją zmiennych; wszystkie transformacje uczące się z danych zamknięte w `Pipeline`.
- **Odtwarzalność:** stałe ziarno losowości (`RNG = 2026`) w podziałach danych, walidacji krzyżowej oraz estymatorach, wersje bibliotek w `requirements.txt` i komórka kontrolna na końcu notatnika, która porównuje liczby cytowane w opisach z bieżącym uruchomieniem.
- **Poufność danych:** surowe dane źródłowe (`*.xlsx`) oraz materiały dydaktyczne (`doc/*.pdf`) są wykluczone z repozytorium przez `.gitignore` i przechowywane wyłącznie lokalnie; w dokumentacji i raportach prezentowane są wyłącznie metadane oraz wyniki zagregowane.
- **Wyniki w notatnikach:** zapisane wyniki komórek trafiają do repozytorium, więc notatniki wypisują podsumowania (liczności, statystyki, wyniki modeli), a nigdy pełnych rekordów danych (numeru sztuki razem z klasą czy wymiarami). Numery sztuk pojawiają się tylko przy kilku przypadkach spornych w pytaniach do klienta, bez klas i wymiarów, a pojedyncze wartości odstające bez numerów sztuk. Przed każdym commitem notatników uruchom `python -m src.sprawdz_wyniki`: skrypt przegląda wyniki zapisane w notatnikach i zgłasza wiersze, w których numer sztuki występuje razem z klasą lub wartością liczbową (kod wyjścia 1).
- **Widoczność repozytorium:** wcześniejsze wersje notatników w historii Git zawierały wypisy pojedynczych rekordów. Po sprawdzeniu pracy repozytorium (razem z forkami) zostanie zmienione na prywatne.

---

## Struktura katalogów

```text
DS01Grupa4Drewno/
├── dane/
│   ├── raw/
│   │   ├── *.xlsx                                # Lokalne surowe pliki źródłowe od klienta (ignorowane przez Git)
│   │   └── wymagania klienta.md                  # Wymagania i pytania badawcze od klienta
│   └── interim/                                  # Generowane pośrednie pliki CSV i raporty (ignorowane przez Git)
├── doc/
│   └── *.pdf                                     # Lokalne materiały dydaktyczne i wymagania kursu (ignorowane przez Git)
├── src/
│   ├── konfiguracja.py                           # Wyszukiwanie projektu i plików, katalogi, czyszczenie artefaktów
│   ├── export_csv_60.py                          # Bezstratny eksport XLSX -> CSV (62 kol.) + raport
│   ├── agregacja_dluzyc.py                       # Identyfikacja dłużyc, rozkodowanie wad, agregacja do dłużycy
│   └── sprawdz_wyniki.py                         # Kontrola: czy wyniki w notatnikach nie zawierają pojedynczych rekordów
├── archiwum/
│   ├── ZALICZENIE_grupa_4.ipynb                  # Pierwsza wersja pracy (wiersze, 4 klasy), ze znanymi błędami
│   ├── merger.ipynb                              # Wczesne łączenie arkuszy (nieużywane)
│   └── transform_60_to_45.py                     # Wczesna redukcja kolumn 60 -> 45 (nieużywana)
├── wyniki/                                       # Wyjściowe artefakty analizy (ignorowane przez Git)
├── .gitignore                                    # Wykluczenia Git (*.xlsx, doc/*.pdf, .venv/, cache, dane/interim/, wyniki/)
├── README.md                                     # Opis projektu oraz struktura katalogów repozytorium
├── requirements.txt                              # Wersje bibliotek
├── ZALICZENIE_grupa_4_dluzyce.ipynb              # NOTATNIK DO OCENY (sekcje -1..13)
└── analiza_na_poziomie_dluzyc.ipynb              # Notatnik pomocniczy (eksploracja agregacji do dłużycy)
```

---

## Uruchomienie środowiska

- **Python i biblioteki:** Python 3.13 oraz `pip install -r requirements.txt`. Na innych wersjach notatnik działa, ale komórka kontrolna na końcu może zgłosić drobne różnice liczb.
- **Dane wejściowe:** przed uruchomieniem umieść lokalne pliki źródłowe `.xlsx` w katalogu `dane/raw/` (lub wskaż główny plik przez zmienną środowiskową `DREWNO_XLSX_WADY`). Plik z wadami jest rozpoznawany po zawartości (arkusz z nagłówkiem `Nr sztuki`), plik tarcicy jest opcjonalny.
- **Lokalnie (VS Code / Jupyter):** uruchom notatnik z katalogu repozytorium (*Restart Kernel and Run All Cells*). Pełne uruchomienie trwa kilkanaście minut, głównie przez zagnieżdżoną walidację krzyżową i walidację po nadleśnictwach (w każdej pętli porównywane są 4 rodzaje modeli).
- **Google Colab:** otwórz notatnik, wgraj do sesji (panel *Pliki*) archiwum projektu `DS01Grupa4Drewno.zip` oraz plik `.xlsx` z wadami i uruchom wszystkie komórki. Pierwsza komórka kodu jest krótka: odnajduje albo rozpakowuje projekt (bez archiwum klonuje repozytorium z GitHuba, co działa tylko, dopóki repozytorium jest publiczne) i wywołuje `przygotuj_srodowisko` z `src/konfiguracja.py`. Ta funkcja kopiuje plik `.xlsx` do `dane/raw/`, szukając go kolejno w sesji, na Dysku Google (katalog główny i `DS01Grupa4Drewno/`), a na końcu prosi o wgranie pliku. Logika jest w `src/`, a w notatnikach zostaje tylko krótki rozruch, bo zanim projekt zostanie odnaleziony, nie da się zaimportować niczego z `src/`.
