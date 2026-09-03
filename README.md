# Przelicznik magazynowy

Narzędzie w Excelu do śledzenia stanów magazynowych, zamówień i prognozowania zapotrzebowania —
zbudowane wokół formuł łączących sześć arkuszy (zamiast ręcznego przepisywania danych między nimi)
i trzech makr VBA dających jednoklikowe widoki "co zamówić" / "co jest w drodze" / "co przyjedzie
za późno".

> **Dane w tym repozytorium są w całości wygenerowane sztucznie** (nazwy dostawców, ilości, ceny,
> daty) — nie pochodzą z żadnej realnej firmy. Nazewnictwo materiałów jest celowo generyczne
> (branża opakowań: taśmy, folie, tacki, etykiety), żeby workbook był czytelny bez ujawniania
> jakiegokolwiek konkretnego kontekstu biznesowego.

## Problem, który to rozwiązuje

W typowym arkuszu magazynowym te same dane (nazwa materiału, jednostka miary, grupa) są wpisywane
ręcznie w kilku miejscach — w rejestrze zamówień, w stanie magazynowym, w dokumentach przyjęć/wydań.
Efekt: literówka w jednym miejscu i nic się już nie zgadza, a przeliczanie jednostek (np. sztuki na
kilogramy) robi się w pamięci albo na kartce.

## Jak to jest zbudowane

![Schemat przepływu danych](docs/schemat-przeplywu.svg)

- **`Stan_magazynowy`** — pełna, jednowierszowa lista wszystkich materiałów (nazwa, jednostka,
  grupa materiałowa/precyzyjna, ilość, cena, przelicznik na kg) — pełni rolę głównego źródła
  atrybutów materiału, z którego przez `XLOOKUP` korzysta arkusz `Przelicznik`.
- **`Dokumenty_Maj/Czerwiec/Lipiec_2026`** — ruchy magazynowe (RW/MM) per miesiąc; to na ich
  podstawie liczone jest zużycie w kolejnych miesiącach.
- **`Analiza_dokumentów`** — rejestr zamówień do dostawców, ze statusami, terminami i datami
  rejestracji, na podstawie których arkusz `Przelicznik` wylicza czas transportu.
- **`Przelicznik`** — tabela strukturalna (`Tabela2`) licząca dla każdej pary materiał–dostawca:
  średnie miesięczne zużycie, medianę, odchylenie standardowe, współczynnik zmienności (CV) i
  liczbę dni, na jakie starczy obecny zapas — plus datę, do której towar wystarczy, zestawioną z
  terminem dostawy kolejnego zamówienia.

## Decyzje projektowe warte uwagi

- **Przelicznik kg/jm trzymany w jednym miejscu**, nie przepisywany w każdym wierszu — typowy
  przykład normalizacji danych zamiast powielania stałej wartości.
- **`IFERROR` jako zabezpieczenie przed `#DIV/0!`** tam, gdzie materiał nie miał żadnego ruchu w
  danym miesiącu (normalna sytuacja w magazynie, nie wyjątek) — błąd nie rozlewa się dalej na
  kolumny zależne (data, do której starczy towar).
- **Świadoma duplikacja wierszy per dostawca** w `Przelicznik` — jeden materiał może mieć kilku
  możliwych dostawców, więc pojawia się w tabeli kilkukrotnie. Wskaźniki (dni zapasu, zużycie) są
  liczone raz na poziomie indeksu, bo to on jest jednostką analizy — wybór konkretnego dostawcy to
  decyzja osoby zamawiającej, nie coś, co ma rozstrzygać arkusz.
- **Definicje kolumn obliczeniowych w samej tabeli Excela zsynchronizowane z formułami w
  komórkach** — inaczej Excel przy odświeżeniu tabeli potrafi po cichu wrócić do starej wersji
  formuły.

## Automatyzacja: 3 widoki jednym kliknięciem

`System_prognozowania zapotrzebowania.xlsm` ma na arkuszu `Przelicznik` cztery gotowe przyciski (Form Control),
każdy już podpięty pod swoje makro — wystarczy przy pierwszym otwarciu włączyć makra (Excel zapyta
o to sam) i kliknąć:

| Przycisk / makro | Filtr | Do czego służy |
|---|---|---|
| `DoZamowienia` | `na ile dni` ≤ 20 | materiały, które trzeba zamówić w najbliższym czasie |
| `ZamowionePozycje` | `data złożenia zamówienia` niepusta | co jest już w drodze |
| `ZlaDataZamowienia` | `Zła data zamówienia` < 0 | zamówienia, które przyjadą za późno — towar skończy się wcześniej |
| `WyczyscDane` | — | czyści filtr, wraca do pełnego widoku |

`Module1.bas` w repo to ten sam kod w formie tekstowej — trzymany osobno, bo binarny
`vbaProject.bin` nie da się sensownie zdiffować w gicie, a plik tekstowy tak. To standardowa
praktyka przy wersjonowaniu VBA: kod źródłowy w tekście do przeglądu i historii zmian, working
binary do faktycznego użycia.

Alternatywa bez VBA: te same trzy widoki da się uzyskać przez wbudowane filtry nagłówków tabeli
(`na ile dni` → Filtry liczb → Mniejsze lub równe → 20, itd.) — zero konfiguracji, zero makr.

## Stack / czego to uczy

Formuły tablicowe i wyszukujące (`XLOOKUP`, `VLOOKUP`, `SUMIF`), tabele strukturalne Excela,
`NETWORKDAYS`/`WORKDAY` do liczenia dni roboczych, VBA (`ListObject`, `AutoFilter`), oraz — poza
samym Excelem — myślenie o normalizacji danych i projektowanie pod błędy brzegowe (brak danych w
danym okresie, nie tylko "szczęśliwa ścieżka").

## Licencja

MIT — patrz [LICENSE](LICENSE).
