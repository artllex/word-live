# Word Live QA

Ten katalog zawiera powtarzalny zestaw testów przed publikacją Word Live. Testy nie używają prywatnych dokumentów. Etap 0 tworzy dwa nowe pliki w `qa/artifacts`: właściwy dokument QA i dokument kontrolny z tekstem `WORD_LIVE_GUARD_DO_NOT_CHANGE`. Każde wywołanie wskazuje dokładną nazwę pliku, a dokument kontrolny jest sprawdzany po każdym etapie.

## Warstwy testów

1. `Run-StaticTests.ps1` — kompilacja, self-test C#, składnia JavaScript, kontrakt 68 narzędzi MCP, kompletność mapowania narzędzie–akcja, manifest i `git diff --check`.
2. `Run-LiveStage.ps1` — rzeczywiste testy integracyjne na otwartym Wordzie, podzielone na dziesięć etapów 0–9.
3. Etap 9 — eksport do PDF i obowiązkowa kontrola wzrokowa. Automatyczna zgodność modelu obiektowego nie zastępuje sprawdzenia składu strony.

Każdy etap zatrzymuje się na pierwszym błędzie. Raport JSON i migawki struktury trafiają do `qa/artifacts`. Katalog jest lokalnym wynikiem testów i nie powinien być publikowany.

## Testy statyczne

W PowerShell, z katalogu głównego repozytorium:

```powershell
.\qa\Run-StaticTests.ps1
```

Uruchamiaj skrypty bez `-ExecutionPolicy Bypass` i bez `-EncodedCommand`. Takie przełączniki są często używane również przez złośliwe skrypty i mogą wywoływać heurystyczne alarmy programu antywirusowego.

Jeżeli na koncie użytkownika obowiązuje `Restricted`, ustaw jednorazowo bezpieczniejszą politykę `RemoteSigned` dla bieżącego użytkownika, a następnie uruchamiaj skrypty bez zagnieżdżonego `powershell.exe`:

```powershell
Get-ExecutionPolicy -List
Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
.\qa\Run-LiveStage.ps1 -Stage 0
```

Jeżeli Windows oznaczył zaufany skrypt pobrany z GitHub jako pochodzący z Internetu, po sprawdzeniu źródła odblokuj wyłącznie ten konkretny plik, na przykład:

```powershell
Unblock-File -LiteralPath .\qa\Run-LiveStage.ps1
```

Nie dodawaj `powershell.exe` ani całego katalogu użytkownika do wyjątków programu antywirusowego.

Po wcześniejszej kompilacji można użyć:

```powershell
.\qa\Run-StaticTests.ps1 -SkipBuild
```

Oczekiwany wynik: wszystkie testy `PASS`, dokładnie 68 narzędzi MCP i zerowy kod wyjścia.

## Przygotowanie testów Worda

1. Zainstaluj bieżącą wersję wtyczki i mostu.
2. Uruchom klasyczny Microsoft Word bez okien modalnych.
3. Uruchom etap 0. Może wykorzystać już otwartą instancję Worda albo uruchomić nową.
4. Nie zmieniaj nazw dokumentów QA pomiędzy etapami.
5. Nie wykonuj ręcznego `Cofnij`/`Ponów`, chyba że wymaga tego dany etap.

```powershell
.\qa\Run-LiveStage.ps1 -Stage 0
```

Etapy uruchamiamy kolejno. Następny nie wystartuje, dopóki poprzedni nie ma zapisanego wyniku `PASS`:

```powershell
.\qa\Run-LiveStage.ps1 -Stage 1
.\qa\Run-LiveStage.ps1 -Stage 2
.\qa\Run-LiveStage.ps1 -Stage 3
.\qa\Run-LiveStage.ps1 -Stage 4
.\qa\Run-LiveStage.ps1 -Stage 5
.\qa\Run-LiveStage.ps1 -Stage 6
.\qa\Run-LiveStage.ps1 -Stage 7
.\qa\Run-LiveStage.ps1 -Stage 8
.\qa\Run-LiveStage.ps1 -Stage 9
```

## Etapy

| Etap | Zakres | Najważniejszy warunek zaliczenia |
|---:|---|---|
| 0 | środowisko, token, wybór pliku, izolacja | most odrzuca brak tokenu i nie zmienia dokumentu kontrolnego |
| 1 | tekst, zaznaczenie, wyszukiwanie, korekty, Python | nieaktualny zakres jest odrzucany bez zmiany tekstu |
| 2 | formatowanie i pełny cykl tabel | tabela zachowuje dane po zmianach struktury i błędnych żądaniach |
| 3 | strony, sekcje, kolumny, TOC, numeracja, przypis | ustawienia pozostają ograniczone do wskazanych sekcji |
| 4 | równania | formatowanie nie zmienia OMath, tabel 1×3, nawiasów ani `SEQ EQU` |
| 5 | obrazy, wykresy, podpisy, spisy i odsyłacze | formatowanie nie narusza obiektów ani automatycznej numeracji |
| 6 | komentarze i audyt językowy | usunięty czerwony kolor odrzuca zmianę; dwie poprawki są jednym `Cofnij` |
| 7 | typografia i rzeczywiste wiersze | audyt jest odczytowy, naprawa nie używa U+00A0 i nie narusza obiektów |
| 8 | regresje przekrojowe, rollback, zapis i ponowne otwarcie | odcisk strukturalny jest identyczny, liczba stron pozostaje rozsądna |
| 9 | PDF i kontrola wizualna | wszystkie punkty listy wzrokowej są ręcznie potwierdzone |

## Odcisk strukturalny

Przed i po operacjach wysokiego ryzyka runner porównuje:

- liczbę i wymiary tabel oraz podgląd ich danych;
- treść, typ kontenera, układ 1×3 i automatyczny numer każdego równania;
- liczbę obrazów i wykresów, ich wymiary, typ, tytuł i tekst alternatywny;
- etykiety, numery i treść podpisów;
- liczbę przypisów, spisów treści i spisów ilustracji.

Pozycje znakowe i numery stron celowo nie należą do odcisku — mogą legalnie zmienić się po repaginacji. Są kontrolowane osobno pod kątem rosnących zakresów, poprawnej liczby sekcji i braku „eksplozji” liczby stron.

## Artefakty i diagnoza

Najważniejsze pliki:

- `current-session.json` — ścieżki dwóch dokumentów QA i ukończone etapy;
- `stage-N-report.json` — wynik każdego przypadku;
- `stage-*-before-*.json` i `stage-*-after-*.json` — porównywane migawki;
- `WordLive-QA-*.docx` — końcowy dokument integracyjny;
- `WordLive-QA-*.pdf` — materiał do kontroli wizualnej.

Jeżeli etap zawiedzie, nie przechodź dalej. Zachowaj dokument, raport i dwie najbliższe migawki. Najpierw ustal, czy problem dotyczy danych, modelu Worda czy prezentacji strony; dopiero potem popraw kod i rozpocznij nową sesję od etapu 0.

## Warunek publikacji

Wersja może zostać kandydatem do publikacji dopiero wtedy, gdy:

- testy statyczne przechodzą na czystym klonie;
- etapy 0–9 przechodzą co najmniej dwa razy na dwóch dokumentach QA;
- drugi pełny przebieg odbywa się po zamknięciu i ponownym uruchomieniu Worda;
- kontrola wizualna DOCX i PDF nie wykazuje regresji;
- wszystkie znane ograniczenia są opisane, a błędy nie pozostają „tylko ostrzeżeniami”.

Pełne mapowanie funkcji i interakcji znajduje się w [TEST-MATRIX.md](TEST-MATRIX.md).
