# Word Live — instalacja

Word Live pozwala Codex edytować i formatować **jeden lub wiele otwartych dokumentów Microsoft Word** bez zamykania i ponownego otwierania plików. Dokument można wskazać po nazwie, a zmiana tekstu, układu strony, tabeli lub wstawienie pokolorowanego kodu Pythona odbywa się bez serii kliknięć myszą.

## Instalacja

Pełna instrukcja pobrania, sprawdzenia SHA-256, instalacji na drugim komputerze,
aktualizacji, odinstalowania i diagnostyki:
**[Instalacja z GitHuba](distribution/GITHUB-INSTALL.pl.md)**.

1. Przygotuj Windows x64, desktop Word, lokalny Codex, .NET 6 Desktop Runtime x64
   i Node.js dostępny dla dodatku. Pakiet nie instaluje tych zależności.
2. Pobierz Windows ZIP i `SHA256SUMS.txt` z tego samego wydania GitHub,
   sprawdź sumę i rozpakuj cały ZIP do stałego katalogu.
3. Uruchom `Install Word Live.cmd`.
4. Na otwartej stronie Word Live w Codex wybierz **Zainstaluj**, a przy
   aktualizacji **Aktualizuj/Zainstaluj ponownie**.
5. Uruchom **nowe lokalne zadanie**, wykonaj `word_manage_bridge` z
   `operation=diagnose` i test na osobnym dokumencie opisany w pełnej instrukcji.

Word może pozostać otwarty, ale zapisz dokumenty i zakończ bieżące operacje.
Instalator nie potrzebuje administratora. Dodaje skrót w menu Start;
**autostart Windows jest domyślnie wyłączony**. Zachowaj rozpakowany katalog
jako źródło lokalnego marketplace.

Instalator otwiera stronę pluginu przez odnośnik aplikacji Codex. Sam komunikat
„Word Live Bridge jest gotowy” nie potwierdza gotowości — sprawdź wynik
`Running`, zależności i rzeczywisty odczyt dokumentu. Przy `Running: False`
nie uznawaj instalacji za w pełni działającą.

Pakiet jest niepodpisanym pre-release. Przy blokadzie bezpieczeństwa zatrzymaj
instalację i wyjaśnij przyczynę; nie wyłączaj antywirusa ani nie zmieniaj
globalnych zasad skryptów. Alternatywna instalacja Bridge przez już dodany
plugin nie używa PowerShell — szczegóły w pełnej instrukcji.

Nie jest to instalacja dodatku w ChatGPT Web ani publikacja w katalogu OpenAI.

## Przykładowe polecenia

- „W otwartym Wordzie zamień wszystkie wystąpienia `stary` na `nowy`.”
- „Znajdź literówkę `realizowac`, pokaż jej kontekst, a następnie bezpiecznie popraw wskazane trafienie na `realizować`.”
- „W dokumencie `Flashcards` wpisz `test Flashcards`, a w dokumencie `test` wpisz `test pliku test`.”
- „W dokumencie `Flashcards` dodaj na końcu tabelę z kolumnami Pytanie i Odpowiedź, wypełnij ją trzema fiszkami i sformatuj pierwszy wiersz jako nagłówek.”
- „Wyczyść dokument i utwórz przykładowy pierwszy rozdział pracy magisterskiej. Zastosuj typowy polski układ pracy akademickiej.”
- „Sformatuj cały dokument jak pracę magisterską, zachowując bez zmian równania i kompletne tabele z ich numeracją; przypisy ustaw Times New Roman 10 pkt i interlinię pojedynczą.”
- „Ustaw akapity 3–6 czcionką Arial 11 pkt, wyjustuj je, zastosuj interlinię 1,5 i wcięcie pierwszego wiersza 1 cm.”
- „Ustaw stronę A4 poziomo z marginesami po 2 cm i zastosuj styl Nagłówek 1 do pierwszego akapitu.”
- „Pokaż układ wszystkich sekcji, a następnie w sekcji 2 ustaw dwie równe kolumny z odstępem 1 cm i linią pomiędzy.”
- „W sekcjach 2–3 ustaw A4 poziomo, marginesy po 2 cm i pozostaw pozostałe sekcje bez zmian.”
- „Wstaw ten obraz z adresu HTTPS, wyśrodkuj go, ustaw szerokość 14 cm i dodaj podpis «Rysunek 1. Schemat badania» wraz ze źródłem.”
- „Utwórz edytowalny wykres kolumnowy z tych kategorii i danych, podpisz go automatycznie jako Wykres i dodaj spis wykresów.”
- „Dodaj do drugiego zdania komentarz «Ten argument wymaga źródła», a następnie odpowiedz w tym wątku i oznacz go jako rozwiązany.”
- „Wejdź w tryb korekty językowej. Pokaż instrukcję, wykorzystaj korektor Worda i analizę modelu, oznacz propozycje na czerwono i dodaj komentarze. Niczego jeszcze nie poprawiaj.”
- „Pokaż, jaki tekst znajduje się na stronach 2–4 i podaj pozycje znakowe początku każdej strony.”
- „Po stronie tytułowej wstaw podział sekcji, dodaj automatyczny spis treści i rozpocznij numerowanie od 1 w drugiej sekcji.”
- „Dodaj automatycznie numerowany przypis po drugim wystąpieniu wskazanego zdania, a następnie zaktualizuj spis treści.”
- „Sprawdź cały dokument pod kątem brakujących polskich twardych spacji i podaj raport. Niczego nie zmieniaj.”
- „Wykryj tylko jednoliterowe sierotki, które rzeczywiście stoją na końcach wierszy, i podaj stronę oraz numer wiersza. Niczego nie zmieniaj.”
- „Napraw jednoliterowe sierotki stojące na końcach rzeczywistych wierszy. Zachowaj naturalne odstępy w tekście wyjustowanym.”
- „Dopisz na końcu dwa akapity podsumowania i zapisz.”
- „W zaznaczonym miejscu wstaw ten kod Pythona z kolorowaniem składni: …”
- „Na końcu dokumentu wstaw jako natywne, automatycznie numerowane równanie Worda wzór LaTeX: `\frac{-b\pm\sqrt{b^2-4ac}}{2a}`.”
- „W tym zdaniu wstaw śródtekstowo wzór UnicodeMath `x^2+y^2` — bez numeru.”
- „Na początku strony 5 znajdź istniejący wadliwy wzór `E=mc2`, usuń cały jego błędny akapit i zastąp go poprawnym natywnym równaniem z automatycznym numerem.”
- „Wyczyść cały aktywny dokument i wpisz: udało się.”

Przed pierwszą zmianą Codex sprawdza nazwę aktywnego dokumentu. Pełne zastąpienie dokumentu jest używane tylko na wyraźne polecenie.

## Jak to działa

- Most łączy się z klasyczną aplikacją Microsoft Word przez jej lokalny model dokumentu.
- Nasłuchuje wyłącznie na `127.0.0.1:8766` i wymaga losowego tokenu zapisanego w profilu użytkownika.
- Udostępnia ograniczone operacje tekstowe, formatowanie czcionek i akapitów, wbudowane style Worda, układ strony, profil akademicki, tabele oraz formatowanie Pythona. Nie wykonuje makr, dowolnych wywołań COM ani poleceń systemowych.
- Odczytuje układ każdej sekcji osobno: zakres i strony fizyczne, format i wymiary papieru, orientację, marginesy, oprawę, odległości nagłówka i stopki oraz liczbę, szerokości i odstępy kolumn.
- Ustawienia strony można ograniczyć do jednej sekcji lub zakresu sekcji. Kolumny mogą mieć równą albo podaną osobno szerokość, regulowany odstęp i linię rozdzielającą; operacja jest weryfikowana i wycofywana przy niezgodności. Fragment dokumentu należy wcześniej wydzielić podziałami sekcji (ciągłymi albo od następnej strony).
- Obrazy można osadzać z pliku albo publicznego adresu HTTPS, a następnie skalować, kadrować, obracać, wyrównywać, zmieniać opływanie, tekst alternatywny i źródło. Pobieranie internetowe odrzuca hosty lokalne/prywatne, ogranicza przekierowania i rozmiar do 25 MB.
- Wykresy pozostają natywnymi edytowalnymi obiektami Office. Można zmieniać ich dane, serie, kolory, typ, tytuł, legendę, osie i rozmiar.
- Podpisy pod rysunkami i wykresami oraz nad tabelami korzystają z automatycznych pól Worda, opcjonalnej numeracji rozdziałowej i formatowania akademickiego. Word Live tworzy także spisy rysunków/wykresów/tabel i aktualizowane odsyłacze.
- Komentarze pozostają natywnymi wątkami recenzji Worda. Można je listować, dodawać do zaznaczenia lub dokładnego tekstu, odpowiadać, poprawiać, rozwiązywać, ponownie otwierać i usuwać. Autor nowych wpisów pochodzi z bieżącej tożsamości recenzenta skonfigurowanej w Wordzie.
- Tryb korekty tworzy trwały, ponumerowany audyt bez zmiany tekstu. Czerwony fragment oznacza propozycję zatwierdzoną do późniejszej naprawy; ręczne usunięcie czerwonego koloru oznacza odrzucenie. Komentarze mogą być osobne albo zbiorcze dla strony. Zatwierdzone poprawki są później nanoszone z rejestrowaniem zmian w jednym wspólnym kroku Cofnij.
- Domyślnie zapisuje dokument po każdej zmianie.
- Dokładne korekty tekstu najpierw wyszukują trafienia przez natywny zakres Worda. Przed zapisem most ponownie sprawdza treść i pozycję, a po zmianie weryfikuje wynik. Cała zamiana jest pojedynczą operacją cofania i zostaje automatycznie wycofana bez zapisu, jeżeli dokument zmienił się w międzyczasie albo wynik trafiłby w niewłaściwe miejsce.
- Obsługuje natywne tabele Worda: odczyt i zapis komórek, tworzenie, dodawanie lub usuwanie wierszy i kolumn, scalanie, dzielenie oraz podstawowe formatowanie.
- Przy pełnej podmianie dokumentu domyślnie usuwa stare bezpośrednie formatowanie, dzięki czemu np. Consolas i tło bloku kodu nie przechodzą na zwykły tekst.
- Profil akademicki ustawia A4, marginesy, czcionkę tekstu głównego, justowanie, interlinię, wcięcia oraz rozpoznaje nagłówki `Rozdział …`, `1. …`, `1.1. …`. Parametry można dostosować do wytycznych uczelni.
- Profil akademicki omija natywne równania oraz kompletne automatycznie numerowane lub 1×3 bloki równań. Przed zapisem porównuje strukturę i czcionkę wzoru, układ komórek, nawiasy i wynik pola `SEQ EQU`; rozbieżność powoduje automatyczne wycofanie całego formatowania. Przypisy są formatowane oddzielnie — domyślnie Times New Roman 10 pkt i pojedyncza interlinia, z możliwością zmiany tych parametrów.
- Mapa stron wymusza ponowną paginację Worda i zwraca tekst, sekcję oraz pozycje znakowe każdej strony, dzięki czemu Codex może sprawdzić efekt składu po zmianach.
- Obsługuje natywne podziały stron i sekcji, automatyczne spisy treści oparte na stylach nagłówków, numery stron w nagłówkach lub stopkach oraz automatycznie numerowane przypisy dolne.
- Wstawia edytowalne równania Office Math z formatu liniowego Worda (UnicodeMath) albo z obsługiwanego podzbioru LaTeX. Domyślnie każde równanie otrzymuje akademicki układ: bezramkowa tabela 1×3, równe wąskie kolumny boczne, wyśrodkowany wzór w szerokiej kolumnie środkowej oraz wyrównany do prawej automatyczny numer `(SEQ EQU)`. Jawnie zamówione wzory śródtekstowe są wstawiane bez tabeli i numeru. Word Live potrafi także wyliczyć istniejące obiekty `OMath`, odczytać ich strony, zakresy, akapity i numerowanie oraz bez ręcznego zaznaczania zastąpić sam wzór, cały potwierdzony wadliwy akapit albo numerowany blok. Operacja aktualizuje pola `SEQ EQU`, sprawdza wynik i w razie niezgodności jest wycofywana bez zapisywania dokumentu.
- Udostępnia dwa wyłącznie odczytowe audyty: ogólny audyt reguł polskiej typografii oraz audyt jednoliterowych sierotek oparty na rzeczywistych stronach i wierszach wyliczonych przez Worda. Audyty chronią pola Worda, automatyczny spis treści, hiperłącza, równania, kod, adresy i ścieżki.
- Dedykowana naprawa zmienia wyłącznie sierotki potwierdzone przez rzeczywisty układ wierszy. Zachowuje zwykłą spację U+0020, dodaje za nią niewidoczną blokadę przełamania U+FEFF, nie używa U+00A0, ponownie przelicza strony i wycofuje całość, jeżeli audyt końcowy nie jest czysty. Przypisy oraz nagłówki i stopki są domyślnie wyłączone z naprawy.

## Ograniczenia i diagnostyka

- Działa z klasycznym Wordem na Windows, uruchomionym na tym samym koncie użytkownika.
- Word i Word Live Bridge powinny działać z tym samym poziomem uprawnień. Nie uruchamiaj Worda jako administrator.
- Otwarte okno modalne Worda (np. „Zapisz jako”) może chwilowo zablokować edycję; zamknij je i ponów polecenie.
- Nieregularne tabele z rozbudowanymi scaleniami mogą nie udostępniać prostokątnej siatki wierszy i kolumn; most zgłosi wtedy czytelny błąd zamiast ryzykować zmianę niewłaściwej komórki.
- Most działa w tle bez okna i ikony w zasobniku. Stan sprawdzisz skryptem `plugins\word-live\scripts\test-bridge.ps1`.
- Rozszerzenie automatycznie uruchamia zainstalowany most przed pierwszą operacją, gdy port odmawia połączenia. `word_manage_bridge` obsługuje status, start, łagodne zamknięcie i restart niezależnie od HTTP. Most pozostaje uruchomiony między operacjami. Domyślnie instalator wyłącza autostart Windows, zachowując stary skrót jako kopię w katalogu aplikacji; autostart można włączyć parametrem `-NoStartup:$false`.
- Ponowne uruchomienie mostu prosi poprzednią instancję o zakończenie, czeka na dokończenie bieżącej operacji i uruchamia wybraną wersję. Po 45 sekundach oczekiwania zgłasza błąd bez wymuszania zakończenia procesu. Starszą wersję bez obsługi restartu należy jednorazowo zakończyć z jej ikony w zasobniku.

Odinstalowanie: zapisz dokumenty, zakończ operacje i zatrzymaj Bridge przez
`word_manage_bridge` z `operation=stop`, następnie usuń plugin w Codex.
Dopiero wtedy uruchom `plugins\word-live\scripts\uninstall-bridge.ps1`.
Skrypt może wymusić zakończenie procesu. Token zostaje zachowany;
opcjonalny `-PurgeToken` usuwa także token. Pełna procedura w instrukcji powyżej.
# Installation from the local plugin

Once the plugin is installed, ask it to configure Word Live. The local MCP
tool `word_manage_bridge` supports `diagnose` without the bridge running.
After explicit consent, `install` with `consent: true` installs the packaged
bridge in `%LOCALAPPDATA%\WordLive\app`. No separate download or PowerShell
installer is needed for a fresh installation.

Setup does not install Microsoft Word or .NET and does not require them to
copy the bridge. Diagnostics distinguish installation from readiness for
live editing. The current bridge requires .NET 6 Desktop Runtime x64 and
desktop Word. No startup entry or shortcut is created by this setup path.
Use the existing installer below to update a different or incomplete version.
Never bypass antivirus alerts.
