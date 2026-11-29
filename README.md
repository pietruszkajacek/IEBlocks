# IEBlocks

**Polski** | [English](README.en.md)

![VBA](https://img.shields.io/badge/VBA-Excel-217346) ![Windows](https://img.shields.io/badge/Platform-Windows-0078D4) ![XVBA](https://img.shields.io/badge/Tooling-XVBA-475569)

IEBlocks to gra logiczna napisana w VBA dla Microsoft Excel, w której gracz układa spadające tetromino. Projekt wykorzystuje komórki arkusza jako powierzchnię renderowania grafiki, model planszy przechowywany w pamięci oraz natywny timer systemu Windows.

Projekt powstał jako zaliczenie z VBA na kierunku informatyka ekonomiczna w semestrze zimowym 2023/2024.

Od czasu zaliczenia w 2024 roku projekt otrzymał nazwę IEBlocks i przeszedł kilka aktualizacji. Poprawiłem usuwanie pełnych wierszy i zamykanie gry, dodałem automatyczną pauzę przy przełączaniu skoroszytów oraz uzupełniłem dokumentację o ilustrowane studium techniczne.

![Zrzut ekranu gry IEBlocks](docs/diagrams/gameplay-screenshot.png)

## Funkcjonalności

- Plansza 10 × 20 renderowana przez zmianę kolorów tła komórek.
- Siedem rodzajów tetromino z predefiniowanymi orientacjami.
- Sterowanie klawiaturą, obracanie i szybkie opuszczanie klocków.
- Automatyczne opadanie, wykrywanie kolizji i usuwanie pełnych wierszy.
- Podgląd następnego klocka i pięć poziomów trudności zależnych od liczby klocków.
- Bieżące statystyki rozgrywki, w tym liczba klocków każdego rodzaju.
- Ranking graczy zapisywany w skoroszycie, sortowany według poziomu i liczby ukończonych wierszy.
- Interfejs oparty na formularzach VBA UserForm, ekran powitalny i formularz zapisu wyniku.

## Studium techniczne

Głównym wyzwaniem jest implementacja interaktywnej gry w środowisku arkusza kalkulacyjnego przy ograniczeniu kosztownych operacji na komórkach. Rozwiązanie łączy model w pamięci, obsługę zdarzeń i renderowanie przyrostowe. Poniższy opis dotyczy kodu źródłowego, a nie pomiarów działającej aplikacji.

| Plansza | Moduły standardowe | UserForms | Moduły obiektowe | Timer |
|---|---|---|---|---|
| 10 × 20 | 5 | 5 | 4 | 50 ms |

### Architektura aplikacji

Aplikacja wykorzystuje modularną architekturę proceduralną z własnymi typami danych i procedurami zdarzeń. `Workbook_Open` pokazuje ekran powitalny, a następnie główny formularz; rozpoczęcie gry inicjalizuje planszę, sterowanie i timer.

![Architektura](docs/diagrams/pl/architecture.svg)

| Moduł | Odpowiedzialność |
|---|---|
| `Init.bas` | Typy danych, plansza i macierze orientacji |
| `Main.bas` | Stan gry, kolizje, opadanie, usuwanie wierszy i renderowanie |
| `Keys.bas` | Przypisania klawiszy i ruch |
| `Timer.bas` | Cykl życia timera i callback |
| `Helpers.bas` | Funkcje obsługi okien systemowych |

### Model danych tetromino

Każdy klocek jest opisany binarną macierzą 4 × 4, wymiarami i kolorem RGB. Siedem typów klocków przechowywanych jest w tablicy, po cztery orientacje dla każdego typu.

![Tetrominoes](docs/diagrams/pl/tetrominoes.svg)

```vb
Type TetrominoT
    matrix(1 To 4, 1 To 4) As Byte
    width As Byte
    height As Byte
    color As Long
End Type

Type TetrominoRotationsT
    Rotations(1 To 4) As TetrominoT
End Type
```
Obrót wybiera kolejny predefiniowany stan (lookup table), zamiast obliczać transformację macierzy podczas gry. Klocek O wykorzystuje tę samą macierz we wszystkich czterech orientacjach.

![Obroty klocka T](docs/diagrams/pl/rotations.svg)


### Plansza w pamięci

```vb
Public Tetrion(1 To HEIGHT_TETRION, 1 To WIDTH_TETRION) As Long
```
Plansza zawiera kolory osadzonych klocków. Puste pola mają wartość `COLLISION_FREE_COLOR = 16777215` (biały). Aktywny klocek posiada osobne współrzędne, typ i orientację; sprawdzanie kolizji nie wymaga odczytu formatowania arkusza. Arkusz stanowi powierzchnię renderowania, a nie źródło stanu kolizji.

![Model i widok](docs/diagrams/pl/game-board.svg)


### Wykrywanie kolizji

`checkCollision()` mapuje każde zajęte pole macierzy na współrzędne planszy, sprawdza lewą, prawą i dolną granicę oraz dostępność pola docelowego. Ta sama funkcja obsługuje ruch poziomy, obrót i opadanie.

```vb
If tetromino.matrix(r, c) = 1 Then
    tetrionX = TetroX + c - 1
    tetrionY = TetroY + r - 1
```

![Przykład kolizji](docs/diagrams/pl/collision-detection.svg)

Na jeden ruch sprawdzanych jest maksymalnie 16 pozycji macierzy: O(1) dla klocków o stałym rozmiarze. Obrót jest sprawdzany w miejscu, bez mechanizmu wall kicks.

### Algorytm usuwania pełnych wierszy

`delCompleteLines()` wykorzystuje indeks wiersza źródłowego (`rs`) i docelowego (`rd`), inicjalizowane na dole planszy. Pełny wiersz zwiększa licznik ukończonych linii i jest pomijany; pozostałe są kopiowane w dół. Jest to kompaktowanie dwoma indeksami o złożoności czasowej O(W × H) i pamięci dodatkowej O(1).

![Kompaktowanie wierszy](docs/diagrams/pl/line-clearing.svg)

### Pętla gry i sterowanie

```vb
TimerID = SetTimer(0, 0, speed, AddressOf timerEvent)
```
Windows `SetTimer` i `KillTimer` zapewniają nominalny interwał callbacku 50 ms (20 Hz). Callback wywołuje `Main.mainLoop`, a `Application.OnKey` niezależnie obsługuje klawiaturę. Opadanie jest sterowane licznikiem wywołań, bez zmiany interwału timera. Timer nie gwarantuje czasu rzeczywistego.

![Diagram czasowy](docs/diagrams/pl/game-loop.svg)


### Dynamiczny poziom trudności

Poziom zależy od liczby wprowadzonych klocków (`tetroCounter`). `delayLevels` zawiera 10, 8, 6, 4 i 2 interwały timera. Nominalny interwał opadania zmniejsza się z 500 ms do 100 ms; pierwsza aktualizacja ma początkowe opóźnienie licznika.

![Poziomy trudności](docs/diagrams/pl/difficulty-levels.svg)


### Optymalizacja renderowania

Poprzedni stan aktywnego klocka zapisują `prevXTetro`, `prevYTetro`, `prevTetroRot` i `prevTetroNr`. Przy zwykłym ruchu widok jest aktualizowany tylko po zmianie jednej z wartości: cztery poprzednie komórki są czyszczone, a cztery nowe kolorowane. Pełne odrysowanie planszy następuje po osadzeniu klocka.

![Renderowanie przyrostowe](docs/diagrams/pl/rendering.svg)

Ogranicza to zwykłą aktualizację planszy do ośmiu przypisań koloru zamiast 200, nie licząc aktualizacji formularzy i innych operacji. Jest to liczba operacji, a nie zmierzony wzrost wydajności. Gra działa w bieżącym trybie przeliczania Excela. Przełączenie do innego skoroszytu w tej samej instancji Excela wstrzymuje grę i zwalnia klawisze. Po powrocie gra wznawia się automatycznie. Zakończenie gry lub zamknięcie skoroszytu zatrzymuje timer i zwalnia klawisze.

### Interfejs i integracja systemowa

| UserForm | Funkcja |
|---|---|
| `SplashUserForm` | Ekran startowy i komunikaty |
| `MainUserForm` | Niemodalne sterowanie i bieżące statystyki |
| `BestPlayersUserForm` | Pozycja i zapis wyniku |
| `InfoUserForm` | Informacje o projekcie |
| `SettingsForm` | Nieużywany szkielet ustawień |

`Helpers.bas` wykorzystuje `FindWindowA`, `GetWindowLong`, `SetWindowLong` i `DrawMenuBar` do modyfikacji stylu okien formularzy, w tym paska tytułu i menu systemowego.

### Ranking i trwałość danych

Arkusz `Najlepsi` przechowuje 11 pól: ID, pseudonim, poziom, ukończone wiersze i siedem liczników typów klocków. Formularz dodaje tymczasowy rekord, sortuje malejąco według poziomu i ukończonych wierszy, znajduje rekord po ID i pokazuje pozycję. Zatwierdzenie zapisuje pseudonim i skoroszyt; anulowanie usuwa tymczasowy wiersz.

![Przepływ zapisu rankingu](docs/diagrams/pl/leaderboard.svg)

Mechanizm przypomina commit/rollback na poziomie aplikacji, lecz nie jest atomową transakcją bazodanową.

## Struktura projektu

```text
IEBlocks/
├── index.xlsm                 # Skoroszyt zawierający grę
├── config.json                # Konfiguracja XVBA
├── package.json               # Zależności narzędziowe
├── vba-files/
│   ├── Class/                 # Moduły obiektowe skoroszytu i arkuszy
│   ├── Form/                  # Kod i zasoby formularzy UserForm
│   └── Module/
│       ├── Init.bas           # Model planszy i definicje klocków
│       ├── Main.bas           # Logika gry i renderowanie
│       ├── Keys.bas           # Obsługa klawiatury
│       ├── Timer.bas          # Integracja z timerem Windows
│       └── Helpers.bas        # Funkcje pomocnicze i Windows API
├── docs/                      # Diagramy techniczne
└── xvba_modules/              # Moduły wspierające środowisko deweloperskie
```

## Uruchomienie

1. Pobierz `index.xlsm` z repozytorium.
2. Otwórz plik w klasycznej aplikacji Microsoft Excel na Windows (prawdopodobnie 64-bitowy Office ze względu na użycie LongLong; zgodność nie została zweryfikowana).
3. Jeżeli ufasz źródłu pliku, zezwól na makra zgodnie z ustawieniami zabezpieczeń Excela.
4. Po ekranie powitalnym uruchom grę z głównego formularza.

| Klawisz | Funkcja |
| --- | --- |
| Lewo / Prawo | Przesunięcie klocka |
| Góra | Obrót klocka |
| Dół | Szybkie opuszczenie do najniższej dostępnej pozycji |
| Esc | Zatrzymanie gry |

Excel Online i macOS nie są obsługiwane przez obecną implementację wykorzystującą Windows API. Zgodność z poszczególnymi wersjami Office nie została zweryfikowana.

## Środowisko deweloperskie

Kod VBA został wyeksportowany za pomocą XVBA do katalogu `vba-files/`, co umożliwia wersjonowanie źródeł przy użyciu Git. Repozytorium zawiera skoroszyt, moduły, zasoby formularzy i konfigurację narzędziową XVBA. Narzędzia Node.js nie są wymagane do samej rozgrywki.

## Ograniczenia i możliwości rozwoju

- Obrót jest sprawdzany w bieżącej pozycji; nie zaimplementowano wall kicks ani losowania seven-bag.
- Deklaracje Windows API używane do obsługi okien wymagają przeglądu zgodności.
- Formularz ustawień jest szkieletem bez zaimplementowanej obsługi.
- Projekt nie zawiera automatycznych testów.

## Licencja

Autorski kod VBA projektu IEBlocks jest udostępniany na [licencji ISC](LICENSE).

## Autor

Jacek Pietruszka — 2023–2024.
