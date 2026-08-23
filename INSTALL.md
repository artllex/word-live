# Word Live — instalacja

Word Live pozwala Codex edytować i formatować **jeden lub wiele otwartych dokumentów Microsoft Word** bez zamykania i ponownego otwierania plików. Dokument można wskazać po nazwie, a zmiana tekstu, układu strony, tabeli lub wstawienie pokolorowanego kodu Pythona odbywa się bez serii kliknięć myszą.

## Instalacja

1. Kliknij dwukrotnie `Install Word Live.cmd`.
2. Poczekaj na komunikat `Word Live Bridge jest gotowy`.
3. Na otwartej stronie Word Live w Codex wybierz **Aktualizuj** lub **Zainstaluj ponownie**.
4. Uruchom w Codex **nowe zadanie** — wtyczki są wykrywane na początku zadania.

Word może pozostać otwarty podczas instalacji. Instalator nie potrzebuje praw administratora. Dodaje niewidoczny pomocnik do autostartu Windows oraz skrót **Word Live Bridge** w menu Start.

Instalator otwiera stronę wtyczki przez odnośnik aplikacji Codex. Nie uruchamia bezpośrednio chronionego pliku `codex.exe`, więc odmowa dostępu do pliku wykonywalnego aplikacji nie przerywa instalacji mostu.

Jeżeli Windows wyświetli ostrzeżenie dla lokalnego, niepodpisanego pakietu, sprawdź, czy uruchamiasz plik z tego folderu, a następnie wybierz uruchomienie mimo ostrzeżenia.

## Przykładowe polecenia

- „W otwartym Wordzie zamień wszystkie wystąpienia `stary` na `nowy`.”
- „W dokumencie `Flashcards` wpisz `test Flashcards`, a w dokumencie `test` wpisz `test pliku test`.”
- „W dokumencie `Flashcards` dodaj na końcu tabelę z kolumnami Pytanie i Odpowiedź, wypełnij ją trzema fiszkami i sformatuj pierwszy wiersz jako nagłówek.”
- „Wyczyść dokument i utwórz przykładowy pierwszy rozdział pracy magisterskiej. Zastosuj typowy polski układ pracy akademickiej.”
- „Ustaw akapity 3–6 czcionką Arial 11 pkt, wyjustuj je, zastosuj interlinię 1,5 i wcięcie pierwszego wiersza 1 cm.”
- „Ustaw stronę A4 poziomo z marginesami po 2 cm i zastosuj styl Nagłówek 1 do pierwszego akapitu.”
- „Pokaż, jaki tekst znajduje się na stronach 2–4 i podaj pozycje znakowe początku każdej strony.”
- „Po stronie tytułowej wstaw podział sekcji, dodaj automatyczny spis treści i rozpocznij numerowanie od 1 w drugiej sekcji.”
- „Dodaj automatycznie numerowany przypis po drugim wystąpieniu wskazanego zdania, a następnie zaktualizuj spis treści.”
- „Sprawdź rzeczywisty układ wierszy i pokaż jednoliterowe sierotki, ale niczego jeszcze nie zmieniaj.”
- „Napraw jednoliterowe sierotki w tekście głównym, nie zmieniaj przypisów i pozostaw wynik niezapisany do kontroli.”
- „Dopisz na końcu dwa akapity podsumowania i zapisz.”
- „W zaznaczonym miejscu wstaw ten kod Pythona z kolorowaniem składni: …”
- „Wyczyść cały aktywny dokument i wpisz: udało się.”

Przed pierwszą zmianą Codex sprawdza nazwę aktywnego dokumentu. Pełne zastąpienie dokumentu jest używane tylko na wyraźne polecenie.

## Jak to działa

- Most łączy się z klasyczną aplikacją Microsoft Word przez jej lokalny model dokumentu.
- Nasłuchuje wyłącznie na `127.0.0.1:8766` i wymaga losowego tokenu zapisanego w profilu użytkownika.
- Udostępnia ograniczone operacje tekstowe, formatowanie czcionek i akapitów, wbudowane style Worda, układ strony, profil akademicki, tabele oraz formatowanie Pythona. Nie wykonuje makr, dowolnych wywołań COM ani poleceń systemowych.
- Domyślnie zapisuje dokument po każdej zmianie.
- Obsługuje natywne tabele Worda: odczyt i zapis komórek, tworzenie, dodawanie lub usuwanie wierszy i kolumn, scalanie, dzielenie oraz podstawowe formatowanie.
- Przy pełnej podmianie dokumentu domyślnie usuwa stare bezpośrednie formatowanie, dzięki czemu np. Consolas i tło bloku kodu nie przechodzą na zwykły tekst.
- Profil akademicki ustawia A4, marginesy, czcionkę tekstu głównego, justowanie, interlinię, wcięcia oraz rozpoznaje nagłówki `Rozdział …`, `1. …`, `1.1. …`. Parametry można dostosować do wytycznych uczelni.
- Mapa stron wymusza ponowną paginację Worda i zwraca tekst, sekcję oraz pozycje znakowe każdej strony, dzięki czemu Codex może sprawdzić efekt składu po zmianach.
- Obsługuje natywne podziały stron i sekcji, automatyczne spisy treści oparte na stylach nagłówków, numery stron w nagłówkach lub stopkach oraz automatycznie numerowane przypisy dolne.
- Wykrywa jednoliterowe sierotki na podstawie faktycznych numerów stron i wierszy podawanych przez silnik układu Worda. Naprawia tylko `a`, `i`, `o`, `u`, `w`, `z`, które naprawdę kończą wiersz; przypisy, nagłówki i stopki są domyślnie wyłączone, a tytuły i odwołania typu `dr House` lub `s. 33-55` nie są częścią tej operacji. Widoczna spacja pozostaje zwykłą U+0020 uczestniczącą w justowaniu, a niewidoczny, zgodny z Wordem strażnik U+FEFF blokuje podział. Po każdej serii zmian Word ponownie przelicza układ i potwierdza, że sierotka zniknęła; w przeciwnym razie całość jest wycofywana. Korekta jest jednym wpisem w historii Cofnij i domyślnie pozostaje niezapisana do kontroli wizualnej.
- Udostępnia kontrolowane polecenie Cofnij. Należy zaczynać od jednego kroku i zapisywać dopiero po sprawdzeniu rezultatu.

## Ograniczenia i diagnostyka

- Działa z klasycznym Wordem na Windows, uruchomionym na tym samym koncie użytkownika.
- Word i Word Live Bridge powinny działać z tym samym poziomem uprawnień. Nie uruchamiaj Worda jako administrator.
- Otwarte okno modalne Worda (np. „Zapisz jako”) może chwilowo zablokować edycję; zamknij je i ponów polecenie.
- Nieregularne tabele z rozbudowanymi scaleniami mogą nie udostępniać prostokątnej siatki wierszy i kolumn; most zgłosi wtedy czytelny błąd zamiast ryzykować zmianę niewłaściwej komórki.
- Stan mostu można sprawdzić, klikając dwukrotnie jego ikonę w zasobniku systemowym albo uruchamiając `plugins\word-live\scripts\test-bridge.ps1`.

Odinstalowanie mostu: uruchom `plugins\word-live\scripts\uninstall-bridge.ps1`. Token zostaje zachowany; dodanie parametru `-PurgeToken` usuwa także token.
