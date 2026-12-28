# Word Live — pobranie z GitHuba i instalacja na drugim komputerze

Autor: Arkadiusz Pajda (Artllex), 2026. Instrukcja zaktualizowana 2026-09-14.

## Co instalujesz

To lokalny dodatek dla Codex na Windows i pomocnik Word Live Bridge.
Most steruje klasycznym, otwartym Microsoft Wordem na tym samym komputerze.
Nie potrzebujesz własnego serwera internetowego, domeny ani tunelu.

Lokalny proces MCP pozostaje częścią dodatku: udostępnia Codex narzędzia
i komunikuje się z Bridge przez uwierzytelniony adres `127.0.0.1:8766`.
Nie wpisuj tego adresu w formularzu zdalnego MCP w ChatGPT Web.
Załączenie ZIP-a do rozmowy w przeglądarce nie instaluje lokalnego dodatku.
Ta instrukcja nie potwierdza działania w innych klientach ani publikacji
w publicznym katalogu OpenAI.

Pakiet ma status pre-release. Instalacja na czystym, drugim komputerze
wymaga jeszcze potwierdzenia. Nie jest to podpisany instalator EXE/MSI.

## 1. Wymagania

- Windows x64 i lokalna aplikacja Codex z obsługą lokalnych pluginów.
- Klasyczny Microsoft Word desktop, zainstalowany i aktywowany oddzielnie.
  Word w przeglądarce, na telefonie i na macOS nie zastępuje tego wymagania.
- .NET **Desktop Runtime 6 x64** dla obecnego wydania; sam .NET SDK,
  ASP.NET Runtime lub instalacja wyłącznie nowszej wersji nie potwierdza
  dostępności wymaganego środowiska. To starszy target projektu;
  migracja do wspieranego runtime pozostaje warunkiem szerokiej dystrybucji.
- Node.js: z runtime dostarczonego przez Codex albo dostępny w `PATH`.
- Word, Codex i Bridge uruchamiane na tym samym koncie Windows, bez
  uruchamiania Worda jako administrator.

Pakiet zawiera skompilowany Bridge — nie wymaga kompilatora ani Visual Studio.
Nie zawiera instalatorów Worda, Codex, Node.js ani .NET. Brak Worda nie musi
blokować skopiowania Bridge, ale blokuje rzeczywistą edycję dokumentów.

## 2. Pobierz właściwą paczkę

1. Otwórz [wydania artllex/word-live](https://github.com/artllex/word-live/releases).
2. Jeżeli repozytorium jest prywatne, zaloguj się na konto z dostępem.
   Błąd 404 może oznaczać brak uprawnień. Przekazanie samego linku nie nadaje dostępu.
3. Wybierz opublikowane wydanie, nie szkic. W sekcji **Assets** pobierz
   `Word-Live-<wersja>-windows-x64.zip` i `SHA256SUMS.txt` z tego samego wydania.
   Preferuj tę paczkę zamiast automatycznego `Source code (zip)` lub ZIP-a gałęzi main.
4. Porównaj SHA-256 pobranego ZIP-a z wpisem o identycznej nazwie w `SHA256SUMS.txt`.
   Przykład w PowerShell, po zastąpieniu ścieżki rzeczywistą nazwą pliku:

   ```powershell
   Get-FileHash -LiteralPath 'C:\Users\TWOJE_KONTO\Downloads\Word-Live-WERSJA-windows-x64.zip' -Algorithm SHA256
   ```

   Wielkość liter skrótu nie ma znaczenia. Przy różnicy nie instaluj.
   Zgodność skrótu potwierdza zgodność paczki z sumą, nie podpis wydawcy
   ani brak zagrożeń.
5. Rozpakuj **całą** paczkę do stałego katalogu należącego do użytkownika,
   np. `Dokumenty\Word-Live`. Nie uruchamiaj instalatora wewnątrz ZIP-a.
   Zachowaj katalog po instalacji — jest źródłem lokalnego marketplace.

W katalogu `Word-Live` powinny znajdować się m.in.:

```text
Word-Live/
  Install Word Live.cmd
  Install-WordLive.ps1
  INSTALL.md
  .agents/plugins/marketplace.json
  plugins/word-live/
    .codex-plugin/plugin.json
    .mcp.json
    assets/word-live.png
    bridge/package-files.json
    bridge/publish/WordLiveBridge.dll
    bridge/publish/WordLiveBridge.runtimeconfig.json
    bridge/publish/StartWordLiveBridge.vbs
    bridge/publish/word-live.ico
    mcp/server.mjs
    scripts/
    skills/word-live/SKILL.md
```

## 3. Zainstaluj Bridge i dodatek

1. Zapisz otwarte dokumenty. Zamknij dialogi Worda, np. „Zapisz jako”.
2. Uruchom `Install Word Live.cmd` z rozpakowanego katalogu.
   Instalator używa Windows PowerShell 5.1, kopiuje Bridge do
   `%LOCALAPPDATA%\WordLive\app`, tworzy skrót w menu Start i próbuje go uruchomić.
   Instalacja nie wymaga administratora. Autostart Windows jest domyślnie wyłączony.
3. Na stronie Word Live otwartej w Codex wybierz **Install/Zainstaluj**
   (przy aktualizacji odpowiednią opcję Update/Reinstall).
   Samo zainstalowanie Bridge nie kończy instalacji dodatku.
4. Rozpocznij **nowe lokalne zadanie** w Codex.

Jeżeli strona dodatku nie otworzyła się, instalator wypisuje odnośnik
`codex://plugins/word-live?marketplacePath=...`. Otwórz go na tym samym komputerze.
Jeżeli potrzebujesz odtworzyć odnośnik, wykonaj poniższe w PowerShell
**z katalogu rozpakowanego Word-Live**:

```powershell
$marketplaceFile = (Resolve-Path -LiteralPath '.\.agents\plugins\marketplace.json').Path
$wordLiveUri = 'codex://plugins/word-live?marketplacePath=' + [Uri]::EscapeDataString($marketplaceFile)
$wordLiveUri
Start-Process -FilePath $wordLiveUri
```

Brak obsługi odnośnika oznacza konieczność sprawdzenia instalacji/wersji
Codex, a nie wystawiania portu Bridge do internetu.

### Alternatywa: instalacja Bridge przez już dodany plugin

Możesz najpierw otworzyć powyższą stronę pluginu, zainstalować go i rozpocząć
nowe zadanie. Następnie poproś:

> Użyj word_manage_bridge z operation=diagnose. Niczego jeszcze nie instaluj.
> Pokaż brakujące zależności i stan plików Bridge.

Po zapoznaniu się z wynikiem możesz wyraźnie zezwolić na instalację:

> Zgadzam się na lokalną instalację dołączonego Word Live Bridge.
> Użyj word_manage_bridge z operation=install i consent=true, następnie
> ponów diagnozę i zgłoś, czy most jest gotowy do uruchomienia.

Ta ścieżka nie używa instalatora PowerShell, nie pobiera zależności i nie
dodaje skrótów ani autostartu. Nie nadpisuje innej istniejącej wersji;
do takiej aktualizacji służy instalator z paczki.

## 4. Potwierdź działanie — bez ryzyka dla właściwych dokumentów

Nie traktuj samego komunikatu „Word Live Bridge jest gotowy” jako testu:
obecny instalator może wypisać go również przy `Running: False`.

1. Poproś o `word_manage_bridge` z `operation=diagnose`; usuń zgłoszone braki
   zależności. Nie publikuj tokenu uwierzytelniającego w rozmowie ani zgłoszeniu.
2. Otwórz nowy dokument testowy w desktop Word, wpisz `Test Word Live 123`
   i zapisz jako `WordLive-test.docx` poza katalogiem instalacji.
3. W nowym zadaniu Codex poproś:

   > Użyj Word Live. Wyświetl listę otwartych dokumentów i odczytaj tekst
   > z WordLive-test.docx. Nie wprowadzaj zmian.

4. Po zgodnym odczycie poproś:

   > Tylko w WordLive-test.docx znajdź „Test Word Live 123” i zamień
   > dokładnie to wystąpienie na „Word Live działa”. Zweryfikuj wynik.

5. Sprawdź tekst w Wordzie i możliwość cofnięcia zmiany. Dopiero potem
   przejdź do kopii rzeczywistego dokumentu.

Bridge działa bez okna i ikony zasobnika, startuje na żądanie i pozostaje
aktywny między operacjami. Nie trzeba zamykać go po każdym poleceniu.

## 5. Aktualizacja i powrót do poprzedniej wersji

- Zapisz dokumenty i zakończ wykonywanie poleceń Word Live.
- Zachowaj poprzedni ZIP i katalog. Nową paczkę sprawdź i rozpakuj do
  oddzielnego katalogu; nie mieszaj plików dwóch wydań.
- Uruchom nowy `Install Word Live.cmd`, dokończ aktualizację/reinstalację
  pluginu w Codex i rozpocznij nowe zadanie. Ponów test z punktu 4.
- Jeśli Bridge nie zakończy się w ciągu 45 sekund, instalator przerywa
  aktualizację. Nie wymuszaj zamknięcia podczas operacji Worda.
- Przy powrocie do starej wersji użyj całej poprzedniej paczki, w tym jej
  Bridge i pluginu. Nie jest to automatyczny rollback transakcyjny.

## 6. Odinstalowanie

1. Zapisz dokumenty, poczekaj na zakończenie operacji i poproś o
   `word_manage_bridge` z `operation=stop`.
2. Usuń/odinstaluj plugin Word Live w Codex, aby nie uruchamiał mostu ponownie.
3. W Windows PowerShell z katalogu rozpakowanej paczki uruchom:

   ```powershell
   & '.\plugins\word-live\scripts\uninstall-bridge.ps1'
   ```

   Usuwa pliki aplikacji i skróty, domyślnie zachowuje token. Skrypt potrafi
   wymusić zakończenie procesu, dlatego nie uruchamiaj go podczas edycji.
   Opcjonalny `-PurgeToken` usuwa też token; nie używaj go przy zwykłej aktualizacji.
   Dokumenty użytkownika nie są celem deinstalacji.
4. Dopiero po odłączeniu dodatku możesz usunąć jego rozpakowaną paczkę.

## Rozwiązywanie problemów i bezpieczeństwo

### Kolizja portu (wersje z obsługą bridge-config.json)

Domyślny port to 8766. Jeżeli używa go np. serwer makiety Pythona, wybierz
wolny port i zapisz w `%LOCALAPPDATA%\WordLive\bridge-config.json`:

```json
{"port":18766}
```

Przy ustawionym `WORD_LIVE_DATA_DIR` plik należy umieścić w tym katalogu.
Dozwolone są liczby całkowite 1024–65535. Zainstaluj z tej samej paczki
zaktualizowany Bridge i plugin, a potem użyj `word_manage_bridge` z
`operation=restart` i `operation=diagnose`. Proces MCP odczytuje konfigurację
przy kolejnych operacjach; nie trzeba ponownie instalować go po samej zmianie portu.
Aktualizacja zachowuje plik konfiguracji. Starsze wydania ignorują ten plik.
Nie zatrzymuj serwera innej aplikacji. Diagnoza rozróżnia obcą usługę,
nieodpowiadający port i zatrzymany Bridge.

- **Brak narzędzi Word Live:** sprawdź instalację pluginu, zachowanie folderu
  paczki, dostępność Node.js i rozpocznij nowe lokalne zadanie.
- **Brak Worda:** zainstaluj/aktywuj desktop Word oddzielnie; most go nie zastępuje.
- **Brak .NET / Running: False:** sprawdź `diagnose`; samo skopiowanie DLL
  nie zapewnia gotowości do edycji.
- **Błąd połączenia:** sprawdź `diagnose` i `operation=start`; nie otwieraj portu
  8766 w routerze/firewallu i nie podawaj go jako publicznego MCP.
- **Zajęty Word:** zamknij okno modalne i sprawdź stan dokumentu przed
  ponowieniem operacji. Po timeout nie powtarzaj w ciemno zapisu.
- **Blokada skryptu/SmartScreen/antywirus:** zatrzymaj instalację, sprawdź
  źródło i hash. Nie wyłączaj ochrony, nie dodawaj szerokich wyjątków ani
  nie zmieniaj globalnej polityki skryptów. W środowisku zarządzanym uzgodnij
  instalację z administratorem. Zgodność hash nie unieważnia alertu antywirusa.
- **Zgłoszenie błędu:** podaj wersję paczki, Windows/Word/Codex, wynik diagnozy
  po usunięciu danych prywatnych i minimalny przykład na pliku testowym.
  Użyj [Issues](https://github.com/artllex/word-live/issues), jeśli masz dostęp.
  Nie dołączaj haseł, tokenów ani rzeczywistych poufnych dokumentów.

## Lista odbioru na drugim komputerze

- [ ] Paczka i suma SHA-256 z tego samego wydania zostały sprawdzone.
- [ ] Plugin zainstalowany; nowe lokalne zadanie widzi jego narzędzia.
- [ ] Diagnoza potwierdza wymagane zależności i zgodność plików.
- [ ] Odczyt i pojedyncza zmiana w dokumencie testowym działają.
- [ ] Start na żądanie działa po łagodnym zatrzymaniu Bridge.
- [ ] Aktualizacja i odinstalowanie sprawdzone bez aktywnej operacji Worda.

Puste pola nie oznaczają wykonanych testów. Instrukcja została sprawdzona
względem kodu instalatorów; nie zastępuje testu na drugiej maszynie.
