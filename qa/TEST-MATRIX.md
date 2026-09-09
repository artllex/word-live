# Macierz testów Word Live

Statusy: **A** — automatyczny test integracyjny, **S** — test statyczny/kontraktowy, **W** — kontrola wizualna, **O** — opcjonalny test zależny od sieci lub środowiska. Każde narzędzie przechodzi również test kontraktu `MCP-001`.

## Pokrycie wszystkich narzędzi

| Narzędzie | Przypadek | Typ | Sprawdzane zachowanie |
|---|---|:---:|---|
| `word_get_usage` | MCP-001 | S | jawny szacunek danych narzędzi, suma sesji i zastrzeżenie, że nie jest to oficjalne zużycie Codex |
| `word_live_status` | DOC-001 | A | dokładny wybór dokumentu |
| `word_list_documents` | DOC-001 | A | dwa pliki i aktywny dokument |
| `word_get_text` | TEXT-001 | A | pełny Unicode i brak końcowego znacznika akapitu |
| `word_replace_document` | TEXT-001 | A | pełna podmiana bez wycieku starego formatowania |
| `word_replace_selection` | TEXT-004 | A | zmiana bieżącego natywnego zaznaczenia |
| `word_insert_text` | TEXT-002 | A | początek i koniec dokumentu |
| `word_find_text` | TEXT-003, SAFE-002 | A | trafienia, kontekst i natywne pozycje |
| `word_replace_text` | TEXT-003, SAFE-002 | A | świeże guardy oraz odrzucenie starej pozycji |
| `word_insert_python_code` | CODE-001 | A/W | kod, kolorowe zakresy i ocena wyglądu |
| `word_insert_equation` | EQU-001 | A/W | LaTeX, UnicodeMath, inline i numerowany blok 1×3 |
| `word_list_equations` | EQU-001 | A | pełna lista OMath |
| `word_get_equation` | EQU-002 | A | świeża pozycja i kontener numerowania |
| `word_replace_equation` | EQU-002 | A | atomowa zamiana całego bloku |
| `word_delete_equation` | EQU-002 | A | usunięcie samego wzoru inline |
| `word_get_formatting` | FMT-001 | A | odczyt zakresu akapitowego |
| `word_clear_formatting` | FMT-001 | A | usunięcie bezpośredniego fontu i tła |
| `word_format_text` | FMT-001 | A | font, rozmiar, kolor i wyróżnienia |
| `word_format_paragraphs` | FMT-001 | A | justowanie, interlinia, wcięcia i kontrola wdów |
| `word_apply_style` | FMT-001, STRUCT-002 | A | style zwykłe i nagłówkowe |
| `word_set_page_layout` | LAYOUT-001, REG-LAYOUT-001 | A/W | papier, orientacja, marginesy i izolacja sekcji |
| `word_list_visuals` | IMG-001, CHART-001 | A | wspólny indeks obrazów i wykresów |
| `word_insert_image` | IMG-001, SEC-NET-001 | A/O | plik lokalny, prywatny URL oraz publiczny HTTPS |
| `word_update_visual` | IMG-001 | A | świeży indeks, wymiary, wyrównanie i alt text |
| `word_delete_visual` | IMG-001 | A | usunięcie obiektu pomocniczego bez naruszenia głównego |
| `word_insert_chart` | CHART-001 | A/W | natywny wykres, serie, kolory, osie i rozmiar |
| `word_get_chart` | CHART-001 | A | natywne serie i właściwości |
| `word_update_chart` | CHART-001, SAFE-ALL-001 | A | aktualizacja oraz rollback błędnych wymiarów danych |
| `word_list_captions` | CAP-001 | A | trzy etykiety i automatyczne numery |
| `word_insert_caption` | CAP-001 | A/W | obraz, wykres, tabela, źródło i położenie |
| `word_list_tables_of_figures` | REF-001 | A | spisy dla dwóch etykiet |
| `word_insert_table_of_figures` | REF-001 | A | pola spisu rysunków i wykresów |
| `word_update_tables_of_figures` | REG-ALL-001 | A | aktualizacja po zmianach składu |
| `word_insert_caption_cross_reference` | REF-001 | A/W | odsyłacz z hiperłączem |
| `word_apply_academic_format` | REG-EQU-001, REG-VIS-001, REG-ALL-001 | A/W | profil pracy i ochrona obiektów specjalnych |
| `word_get_pages` | LAYOUT-002 | A | repaginacja, rosnące pozycje i rozsądna liczba stron |
| `word_insert_break` | STRUCT-001 | A | strona, sekcja następnej strony i sekcja ciągła |
| `word_list_tables_of_contents` | STRUCT-002 | A | natywny TOC |
| `word_insert_table_of_contents` | STRUCT-002 | A/W | nagłówek, zakres poziomów i podział strony |
| `word_update_tables_of_contents` | LAYOUT-002, REG-ALL-001 | A | aktualizacja po repaginacji |
| `word_set_page_numbers` | STRUCT-003 | A/W | pominięcie wcześniejszej sekcji i start od 1 |
| `word_list_comments` | COM-001 | A | wątki, odpowiedzi i świeże zakresy |
| `word_get_comment` | COM-001 | A | stan rozwiązania i metadane |
| `word_insert_comment` | COM-001 | A/W | komentarz zakotwiczony w tekście |
| `word_add_comment_reply` | COM-001 | A | natywna odpowiedź i licznik |
| `word_update_comment` | COM-001 | A | tekst odpowiedzi, rozwiązanie i ponowne otwarcie |
| `word_delete_comment` | COM-001 | A | usunięcie odpowiedzi i całego wątku pomocniczego |
| `word_get_language_review_guide` | LANG-001 | A | instrukcja zatwierdzania kolorem |
| `word_get_proofing_errors` | LANG-001 | A | natywne zakresy korektora Worda |
| `word_create_language_audit` | LANG-002, LANG-004 | A/W | czerwony font, czerwone tło i dwa tryby komentarzy |
| `word_list_language_audits` | LANG-002, LANG-004 | A | pending, declined i trwałe pozycje |
| `word_apply_language_fixes` | LANG-002, LANG-003 | A | odrzucenie przez kolor, Track Changes i jeden Undo |
| `word_clear_language_audit` | LANG-004 | A | usunięcie markerów/metadanych bez zmiany tekstu |
| `word_list_footnotes` | STRUCT-003 | A | natywny przypis |
| `word_insert_footnote` | STRUCT-003 | A/W | automatyczny odsyłacz i treść przypisu |
| `word_audit_polish_nonbreaking_spaces` | TYPO-001 | A | pełna operacja tylko do odczytu |
| `word_audit_polish_line_end_orphans` | TYPO-002 | A/W | rzeczywiste strony i wiersze |
| `word_get_page_layout` | STRUCT-001, LAYOUT-001 | A | komplet sekcji, marginesów i kolumn |
| `word_fix_polish_line_end_orphans` | TYPO-002 | A/W | U+0020 + U+FEFF, bez U+00A0, finalny audyt |
| `word_set_columns` | LAYOUT-001, REG-LAYOUT-001, SAFE-ALL-001 | A/W | 1↔2 kolumny, linia i błędne szerokości |
| `word_list_tables` | TABLE-002 | A | stabilne indeksy tabel |
| `word_get_table` | TABLE-001, TABLE-002 | A | dane i wymiary |
| `word_insert_table` | TABLE-001, TABLE-002 | A | tabela danych i obiekty pomocnicze |
| `word_set_table_cell` | TABLE-001, SAFE-003 | A | pojedyncza komórka i błędny adres |
| `word_set_table_data` | TABLE-001 | A | blok danych z pozycją początkową |
| `word_change_table_structure` | TABLE-002 | A | wiersze, kolumny, scalenie, podział i usunięcie |
| `word_format_table` | TABLE-001 | A/W | nagłówek, kolory, granice, font i wyrównanie |
| `word_save` | każdy etap | A | zapis bez zmiany dokumentu kontrolnego |

## Interakcje między funkcjami

| Regresja | Operacja poprzedzająca | Operacja ryzykowna | Inwariant |
|---|---|---|---|
| REG-EQU-001 | dwa numerowane OMath | format akademicki | wzór, font matematyczny, tabela 1×3, nawiasy i `SEQ EQU` bez zmian |
| REG-VIS-001 | obraz, wykres i trzy podpisy | czyszczenie formatowania w profilu akademickim | obiekty, wymiary, podpisy i pola sekwencji bez zmian |
| REG-LANG-001 | równania, tabele, grafika, pola | audyt i śledzone poprawki | struktura obiektów identyczna |
| TYPO-002 | komplet dokumentu | naprawa sierotek i aktualizacja TOC | brak utraty obiektów; brak U+00A0 |
| REG-ALL-001 | pełny dokument | formatowanie + TOC + spisy ilustracji + repaginacja | identyczny odcisk strukturalny |
| REG-LAYOUT-001 | pełny dokument wielosekcyjny | orientacja, marginesy i kolumny 2→1→2 | brak utraty obiektów i mniej niż 40 stron |
| PERSIST-001 | wszystkie funkcje | zapis, zamknięcie i ponowne otwarcie | ten sam odcisk strukturalny |
| SAFE-002 | świeży wynik wyszukiwania | przesunięcie tekstu przed zamianą | stary zakres odrzucony, tekst bez zmian |
| SAFE-003 | tabela z danymi | komórka poza zakresem | identyczna serializacja tabeli |
| SAFE-EQU-001 | pełny dokument | nieobsługiwany LaTeX | identyczny tekst i liczba równań |
| SAFE-ALL-001 | pełny dokument | niemożliwe kolumny i niespójne dane wykresu | identyczny tekst i struktura |
| SEC-NET-001 | jeden obraz | URL do `127.0.0.1` | żądanie odrzucone przed pobieraniem |
| DOC-001 | dwa otwarte dokumenty | wszystkie etapy | sentinel drugiego dokumentu zawsze identyczny |

## Testy parametryczne przed wydaniem publicznym

Pełny kandydat do wydania powinien dodatkowo przejść poniższe warianty, uruchamiane na nowych sesjach QA:

- Word Microsoft 365 w bieżącym kanale i jednej starszej wspieranej wersji;
- Windows z polskim oraz angielskim interfejsem Worda;
- dokument `.docx` utworzony od zera i dokument pochodzący z wcześniejszej wersji Worda;
- skalowanie Windows 100%, 125% i 150% — wpływa na kontrolę wizualną, nie na COM;
- domyślna drukarka fizyczna i „Microsoft Print to PDF” — sterownik może zmieniać paginację;
- publiczny obraz HTTPS: poprawny PNG/JPEG, przekierowanie, błędny MIME, plik ponad limitem i domena rozwiązująca się do adresu prywatnego;
- tabela prostokątna oraz tabela z istniejącymi scaleniami;
- dokument bez sekcji dodatkowych oraz dokument z wieloma nagłówkami/stopkami;
- Track Changes początkowo wyłączone i początkowo włączone;
- komentarze klasyczne i nowoczesne, o ile dana wersja Worda udostępnia je przez COM;
- 0, 1, 12 i 13 propozycji językowych — granica komentarzy per-item/per-page;
- równanie inline w zdaniu, numerowany blok, dwa równania na jednej stronie i uszkodzony mieszany akapit;
- ponowne uruchomienie Worda pomiędzy etapami 5 i 6 oraz pomiędzy 8 i 9.

## Kryterium braku regresji układu

Zmiana układu jest zaliczona tylko wtedy, gdy jednocześnie:

1. sekcje mają oczekiwane zakresy i ustawienia;
2. początki stron są rosnące i mieszczą się w zakresie dokumentu;
3. liczba stron nie wzrosła skokowo bez uzasadnienia;
4. nie powstały puste strony poza jawnie wstawionym podziałem;
5. żaden obraz, wykres, podpis, przypis, równanie, tabela ani pole nie został utracony;
6. DOCX po ponownym otwarciu i PDF mają ten sam logiczny skład;
7. kontrola wizualna nie wykazuje obcięć, nałożeń, samotnych nawiasów ani rozbitych numerów.
