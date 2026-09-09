# Lista kontrolna przed publicznym wydaniem Word Live

Sam komplet zielonych testów nie oznacza jeszcze gotowości do publicznej dystrybucji. Każdy kandydat do wydania powinien spełnić wszystkie poniższe warunki.

## Jakość

- [ ] `Run-StaticTests.ps1` przechodzi na czystym klonie.
- [ ] Etapy integracyjne 0–9 przechodzą dwa razy bez ponownego użycia artefaktów.
- [ ] Co najmniej jeden przebieg wykonano po restarcie Worda i mostu.
- [ ] Ręczna kontrola DOCX i PDF jest podpisana przez testera.
- [ ] Testy parametryczne z `TEST-MATRIX.md` mają zapisane środowisko i wynik.
- [ ] Każda naprawiona regresja otrzymała nowy przypadek testowy.
- [ ] Nie ma znanych defektów mogących zmienić niewłaściwy dokument lub zakres.

## Bezpieczeństwo i prywatność

- [ ] Most nadal nasłuchuje wyłącznie na `127.0.0.1`.
- [ ] Wszystkie polecenia modyfikujące wymagają losowego tokenu.
- [ ] Token nie znajduje się w repozytorium, logach ani raportach QA.
- [ ] Nazwa dokumentu albo pełna ścieżka jest wymagana w testach wielodokumentowych.
- [ ] Pobieranie obrazów blokuje adresy lokalne, prywatne, link-local i niebezpieczne przekierowania.
- [ ] Limit rozmiaru i typ MIME obrazu są sprawdzane przed osadzeniem.
- [ ] Wtyczka nie uruchamia makr, dowolnych poleceń systemowych ani arbitralnych wywołań COM przekazanych przez model.
- [ ] Błędy i logi nie zawierają treści dokumentu poza minimalnym kontekstem potrzebnym użytkownikowi.
- [ ] Instalator nie wymaga administratora i nie zapisuje poza opisanymi katalogami.
- [ ] Instalator i testy nie używają `-ExecutionPolicy Bypass`, `-EncodedCommand`, zaciemniania ani ukrytych poleceń PowerShell.
- [ ] Artefakty wydania sprawdzono w aktualnym Avast/Defender, a potwierdzone fałszywe alarmy zgłoszono producentowi ochrony.

## Integralność dokumentu

- [ ] Wszystkie operacje wieloetapowe korzystają z jednego rekordu Undo albo wykonują pełny rollback.
- [ ] Po nieudanej weryfikacji dokument nie jest zapisywany.
- [ ] Mutacje tekstowe używają świeżych pozycji i guardów liczby trafień.
- [ ] Mutacje obrazów, wykresów, równań i komentarzy używają świeżych indeksów oraz `expectedStart`.
- [ ] Formatowanie globalne chroni pola, TOC, podpisy, obiekty OMath, wykresy i kompletne bloki 1×3.
- [ ] Zapis i ponowne otwarcie nie zmieniają odcisku strukturalnego.
- [ ] Dokument kontrolny z innej karty pozostaje niezmieniony przez każdy etap.

## Dystrybucja

- [ ] Repozytorium ma licencję i informację o autorach zależności.
- [ ] README jasno podaje wspierane wersje Windows, Worda, .NET i Codex.
- [ ] Opisano ograniczenia Word COM, komentarzy, drukarek i paginacji.
- [ ] Pliki wykonywalne lub instalator są podpisane cyfrowo albo wyraźnie oznaczone jako niepodpisane.
- [ ] Docelowe wydanie publiczne ma podpis Authenticode z zaufanym znacznikiem czasu dla plików wykonywalnych i skryptów PowerShell.
- [ ] Opublikowano sumy SHA-256 artefaktów wydania.
- [ ] Instalacja, aktualizacja i odinstalowanie zostały sprawdzone na czystym koncie Windows.
- [ ] Aktualizacja zachowuje token, a pełne odinstalowanie potrafi go usunąć na żądanie.
- [ ] Numer wersji, tag Git i zawartość paczki wskazują ten sam commit.
- [ ] Artefakty `qa/artifacts`, tokeny, logi i dokumenty testowe nie znajdują się w paczce.

## Utrzymanie

- [ ] Jest szablon zgłoszenia błędu zawierający wersję Worda, Windows, wtyczki i etap QA.
- [ ] Jest procedura odpowiedzialnego zgłaszania podatności.
- [ ] Każda wersja ma changelog i listę znanych ograniczeń.
- [ ] Test kontraktu blokuje przypadkowe usunięcie lub niemapowanie narzędzia MCP.
- [ ] Testy statyczne są uruchamiane w CI, a testy Worda są wymaganym ręcznym gate'em wydania.

Publiczne wydanie jest dopuszczalne dopiero po zamknięciu wszystkich pól albo po jawnym udokumentowaniu wyjątku zaakceptowanego przez właściciela projektu.
