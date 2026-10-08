param(
    [Parameter(Mandatory)]
    [ValidateRange(0, 9)]
    [int]$Stage
)

$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
. (Join-Path (Split-Path $PSScriptRoot) 'plugins\word-live\scripts\bridge-endpoint.ps1')
$bridgeBaseUrl = (Get-WordLiveEndpoint).Url

$script:results = New-Object System.Collections.Generic.List[object]
$script:currentStage = $Stage
$script:session = $null

function Invoke-QaCase {
    param([string]$Id, [string]$Description, [scriptblock]$Action)
    Write-Host "[RUN ] $Id — $Description" -ForegroundColor Cyan
    $started = Get-Date
    try {
        & $Action
        $script:results.Add([ordered]@{ id = $Id; description = $Description; status = 'PASS'; durationMs = [int]((Get-Date) - $started).TotalMilliseconds })
        Write-Host "[PASS] $Id" -ForegroundColor Green
    } catch {
        $script:results.Add([ordered]@{ id = $Id; description = $Description; status = 'FAIL'; durationMs = [int]((Get-Date) - $started).TotalMilliseconds; error = $_.Exception.Message })
        Write-Host "[FAIL] $Id — $($_.Exception.Message)" -ForegroundColor Red
        throw
    }
}

function Update-SessionStage {
    $completed = @($script:session.completedStages | ForEach-Object { [int]$_ })
    if ($script:currentStage -notin $completed) { $completed += $script:currentStage }
    $script:session.completedStages = @($completed | Sort-Object -Unique)
    $script:session.lastStage = $script:currentStage
    Save-QaSession $script:session
}

function Require-PreviousStage {
    param([int]$Required)
    if ($Stage -eq 0) { return }
    $script:session = Get-QaSession
    $completed = @($script:session.completedStages | ForEach-Object { [int]$_ })
    Assert-Qa ($Required -in $completed) "Najpierw ukończ etap $Required."
}

function Get-DocumentText {
    return [string](Invoke-WordLiveCommand 'get_text' @{ document = $script:session.documentName; scope = 'document' }).text
}

function Select-NativeRange {
    param([int]$Start, [int]$End)
    $open = Get-OrOpenQaDocument $script:session
    $range = $open.Document.Range($Start, $End)
    try { $range.Select() } finally { [Runtime.InteropServices.Marshal]::ReleaseComObject($range) | Out-Null }
}

function Assert-GuardDocument {
    $guard = Invoke-WordLiveCommand 'get_text' @{ document = $script:session.guardName; scope = 'document' }
    Assert-Qa ([string]$guard.text -eq 'WORD_LIVE_GUARD_DO_NOT_CHANGE') 'Dokument kontrolny został nieoczekiwanie zmieniony.'
}

Ensure-WordLiveBridge
if ($Stage -gt 0) {
    Require-PreviousStage ($Stage - 1)
    Ensure-QaDocumentsOpen $script:session
}

try {
    switch ($Stage) {
        0 {
            Invoke-QaCase 'ENV-001' 'most odpowiada tylko lokalnie' {
                $health = Invoke-RestMethod -Uri ($bridgeBaseUrl + '/health') -TimeoutSec 10
                Assert-Qa ($health.ok -and $health.service -eq 'Word Live Bridge') 'Nieprawidłowa odpowiedź /health.'
            }
            Invoke-QaCase 'SEC-001' 'polecenie bez tokenu jest odrzucane' {
                $status = $null
                try {
                    Invoke-WebRequest -Uri ($bridgeBaseUrl + '/command') -Method Post -ContentType 'application/json' `
                        -Body '{"action":"list_documents","args":{}}' -TimeoutSec 10 | Out-Null
                    throw 'Żądanie bez tokenu zostało przyjęte.'
                } catch {
                    if ($_.Exception.Response) { $status = [int]$_.Exception.Response.StatusCode }
                }
                Assert-Qa ($status -eq 401) "Oczekiwano HTTP 401, otrzymano $status."
            }
            Invoke-QaCase 'ENV-002' 'utworzenie dwóch odizolowanych dokumentów QA' {
                $artifacts = Join-Path $PSScriptRoot 'artifacts'
                New-Item -ItemType Directory -Force -Path $artifacts | Out-Null
                $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
                $documentPath = Join-Path $artifacts "WordLive-QA-$stamp.docx"
                $guardPath = Join-Path $artifacts "WordLive-QA-GUARD-$stamp.docx"
                $word = Get-WordApplication
                $document = $null
                $guard = $null
                $previousDisplayAlerts = $word.DisplayAlerts
                try {
                    $word.DisplayAlerts = 0
                    Write-Host "[INFO] Tworzenie dokumentu QA: $documentPath"
                    $document = $word.Documents.Add()
                    $document.Content.Text = 'WORD_LIVE_QA_READY'
                    $document.Activate()
                    $document.SaveAs2([string]$documentPath, 16)
                    Assert-Qa (Test-Path -LiteralPath $documentPath -PathType Leaf) 'Word nie utworzył pliku dokumentu QA.'

                    Write-Host "[INFO] Tworzenie dokumentu kontrolnego: $guardPath"
                    $guard = $word.Documents.Add()
                    $guard.Content.Text = 'WORD_LIVE_GUARD_DO_NOT_CHANGE'
                    $guard.Activate()
                    $guard.SaveAs2([string]$guardPath, 16)
                    Assert-Qa (Test-Path -LiteralPath $guardPath -PathType Leaf) 'Word nie utworzył pliku kontrolnego QA.'

                    $document.Activate()
                    $script:session = [pscustomobject]@{
                        createdAt = [DateTime]::UtcNow.ToString('o')
                        documentName = [IO.Path]::GetFileName($documentPath)
                        documentPath = $documentPath
                        guardName = [IO.Path]::GetFileName($guardPath)
                        guardPath = $guardPath
                        imagePath = (Join-Path $artifacts "WordLive-QA-$stamp.png")
                        pdfPath = $null
                        completedStages = @()
                        lastStage = -1
                    }
                    Save-QaSession $script:session
                } finally {
                    $word.DisplayAlerts = $previousDisplayAlerts
                    if ($guard) { [Runtime.InteropServices.Marshal]::ReleaseComObject($guard) | Out-Null }
                    if ($document) { [Runtime.InteropServices.Marshal]::ReleaseComObject($document) | Out-Null }
                }
            }
            Invoke-QaCase 'DOC-001' 'wybór dokumentu po dokładnej nazwie i izolacja drugiego pliku' {
                $listed = Invoke-WordLiveCommand 'list_documents'
                Assert-Qa ($script:session.documentName -in @($listed.documents.document)) 'Dokument QA nie jest widoczny w moście.'
                Assert-Qa ($script:session.guardName -in @($listed.documents.document)) 'Dokument kontrolny nie jest widoczny.'
                $status = Invoke-WordLiveCommand 'status' @{ document = $script:session.documentName }
                Assert-Qa ($status.document -eq $script:session.documentName) 'Most wybrał niewłaściwy dokument.'
                Assert-GuardDocument
            }
            Invoke-QaCase 'SAFE-001' 'nieistniejący dokument daje bezpieczny błąd' {
                Test-WordLiveFailure 'status' @{ document = 'WordLive-QA-DOES-NOT-EXIST.docx' } 'Nie znaleziono|otwartych dokumentów' | Out-Null
                Assert-GuardDocument
            }
            Update-SessionStage
        }

        1 {
            Invoke-QaCase 'TEXT-001' 'pełna podmiana dokumentu i odczyt Unicode' {
                $content = @'
STRONA TYTUŁOWA — WORD LIVE QA
ROZDZIAŁ 1. TEST FUNKCJONALNY
1.1. Tekst, korekta i formatowanie
Pierwszy akapit zawiera ALFA_TARGET oraz znaki: ąćęłńóśźż.
Drugi akapit zawiera ALFA_TARGET i STALE_TARGET do kontroli pozycji.
ANCHOR_FOOTNOTE znajduje się tutaj.
ANCHOR_COMMENT wymaga komentarza recenzenta.
ANCHOR_VISUAL wyznacza część graficzną.
To zdanie ma błond, a także powtórzenie powtórzenie i jest jest celowo wadliwe.
W tym bardzo długim akapicie badacz analizuje dane i wyniki, a następnie porównuje je z literaturą, w której występują różne metody i narzędzia, a także ograniczenia i przesłanki do dalszej analizy w środowisku akademickim.
'@
                Invoke-WordLiveCommand 'replace_document' @{ document = $script:session.documentName; text = $content; preserveFormatting = $false; save = $true } | Out-Null
                $read = Get-DocumentText
                Assert-Qa ($read -match 'ąćęłńóśźż') 'Odczyt Unicode jest uszkodzony.'
                Assert-Qa ($read -match 'STALE_TARGET') 'Brakuje tekstu kontrolnego.'
                Assert-GuardDocument
            }
            Invoke-QaCase 'TEXT-002' 'wstawianie na początku i końcu' {
                Invoke-WordLiveCommand 'insert_text' @{ document = $script:session.documentName; location = 'start'; text = "QA_START`r"; save = $false } | Out-Null
                Invoke-WordLiveCommand 'insert_text' @{ document = $script:session.documentName; location = 'end'; text = "`rQA_END"; save = $false } | Out-Null
                $text = Get-DocumentText
                Assert-Qa ($text.StartsWith('QA_START')) 'Nie wstawiono tekstu na początku.'
                Assert-Qa ($text.EndsWith('QA_END')) 'Nie wstawiono tekstu na końcu.'
            }
            Invoke-QaCase 'TEXT-003' 'wyszukiwanie i strzeżona zamiana jednego trafienia' {
                $found = Invoke-WordLiveCommand 'find_text' @{ document = $script:session.documentName; find = 'ALFA_TARGET'; matchCase = $true }
                Assert-Qa ($found.count -eq 2) "Oczekiwano 2 trafień, otrzymano $($found.count)."
                $second = @($found.matches)[1]
                $edit = Invoke-WordLiveCommand 'replace_text' @{
                    document = $script:session.documentName; find = 'ALFA_TARGET'; replace = 'BETA_TARGET';
                    all = $false; occurrence = 2; expectedStart = $second.start; expectedCount = 2; save = $false
                }
                Assert-Qa ($edit.details.replacements -eq 1 -and $edit.details.verified) 'Strzeżona zamiana nie została potwierdzona.'
            }
            Invoke-QaCase 'SAFE-002' 'nieaktualna pozycja tekstu zatrzymuje zmianę' {
                $found = Invoke-WordLiveCommand 'find_text' @{ document = $script:session.documentName; find = 'STALE_TARGET' }
                $old = @($found.matches)[0]
                Invoke-WordLiveCommand 'insert_text' @{ document = $script:session.documentName; location = 'start'; text = "SHIFT`r"; save = $false } | Out-Null
                Test-WordLiveFailure 'replace_text' @{
                    document = $script:session.documentName; find = 'STALE_TARGET'; replace = 'SHOULD_NOT_APPEAR';
                    all = $false; occurrence = 1; expectedStart = $old.start; expectedCount = 1; save = $false
                } 'pozycj|zmienił|ponownego wyszukania' | Out-Null
                $text = Get-DocumentText
                Assert-Qa ($text -match 'STALE_TARGET' -and $text -notmatch 'SHOULD_NOT_APPEAR') 'Ochrona przed nieaktualnym zakresem zawiodła.'
            }
            Invoke-QaCase 'TEXT-004' 'zamiana bieżącego zaznaczenia' {
                $found = Invoke-WordLiveCommand 'find_text' @{ document = $script:session.documentName; find = 'QA_END' }
                $hit = @($found.matches)[0]
                Select-NativeRange $hit.start $hit.end
                Invoke-WordLiveCommand 'replace_selection' @{ document = $script:session.documentName; text = 'QA_SELECTION_OK'; save = $false } | Out-Null
                Assert-Qa ((Get-DocumentText) -match 'QA_SELECTION_OK') 'Nie zastąpiono zaznaczenia.'
            }
            Invoke-QaCase 'CODE-001' 'natywne kolorowanie krótkiego kodu Pythona' {
                $code = "def add(a: int, b: int) -> int:`r    # QA`r    return a + b"
                $result = Invoke-WordLiveCommand 'insert_python_code' @{ document = $script:session.documentName; code = $code; target = 'end'; save = $false }
                Assert-Qa ($result.details.syntaxSpans -gt 0) 'Nie utworzono kolorowych fragmentów kodu.'
                Assert-Qa ((Get-DocumentText) -match 'def add') 'Kod nie pojawił się w dokumencie.'
            }
            Invoke-WordLiveCommand 'save' @{ document = $script:session.documentName } | Out-Null
            Assert-GuardDocument
            Update-SessionStage
        }

        2 {
            Invoke-QaCase 'FMT-001' 'format znakowy, akapitowy i styl nagłówka' {
                Invoke-WordLiveCommand 'format_text' @{
                    document = $script:session.documentName; scope = 'paragraphs'; startParagraph = 1; endParagraph = 1;
                    fontName = 'Arial'; fontSize = 16; bold = $true; fontColor = '#1F4E79'; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'format_paragraphs' @{
                    document = $script:session.documentName; scope = 'paragraphs'; startParagraph = 4; endParagraph = 10;
                    alignment = 'justify'; lineSpacing = '1.5'; firstLineIndentCm = 1.25; widowControl = $true; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'apply_style' @{
                    document = $script:session.documentName; scope = 'paragraphs'; startParagraph = 3; endParagraph = 3;
                    style = 'heading1'; clearDirectFormatting = $true; save = $false
                } | Out-Null
                $format = Invoke-WordLiveCommand 'get_formatting' @{ document = $script:session.documentName; scope = 'paragraphs'; startParagraph = 4; endParagraph = 4 }
                Assert-Qa ($format.scope -eq 'paragraphs') 'Nie można odczytać formatowania akapitu.'
                Invoke-WordLiveCommand 'format_text' @{
                    document = $script:session.documentName; scope = 'paragraphs'; startParagraph = 2; endParagraph = 2;
                    fontName = 'Consolas'; backgroundColor = '#FFF2CC'; italic = $true; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'clear_formatting' @{
                    document = $script:session.documentName; scope = 'paragraphs'; startParagraph = 2; endParagraph = 2;
                    resetToNormal = $true; save = $false
                } | Out-Null
            }
            Invoke-QaCase 'TABLE-001' 'tworzenie, wypełnianie i formatowanie tabeli' {
                Invoke-WordLiveCommand 'insert_table' @{
                    document = $script:session.documentName; rows = 3; columns = 3; location = 'end'; headerRow = $true; autofit = 'window';
                    data = @(@('Kategoria','Wartość','Uwagi'),@('A','10','pierwsza'),@('B','20','druga')); save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'set_table_cell' @{ document = $script:session.documentName; table = 1; row = 2; column = 2; text = '11'; save = $false } | Out-Null
                Invoke-WordLiveCommand 'set_table_data' @{
                    document = $script:session.documentName; table = 1; startRow = 3; startColumn = 1;
                    data = ,@('B','22','zmieniona'); expand = $false; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'change_table_structure' @{ document = $script:session.documentName; table = 1; operation = 'add_row'; count = 1; save = $false } | Out-Null
                Invoke-WordLiveCommand 'format_table' @{
                    document = $script:session.documentName; table = 1; headerRow = $true; borders = $true; alignment = 'center';
                    headerBackground = '#D9EAF7'; headerTextColor = '#1F2937'; fontName = 'Times New Roman'; fontSize = 10; save = $false
                } | Out-Null
                $table = Invoke-WordLiveCommand 'get_table' @{ document = $script:session.documentName; table = 1 }
                Assert-Qa ($table.rows -eq 4 -and $table.columns -eq 3) 'Struktura tabeli jest nieprawidłowa.'
                Assert-Qa ($table.data[1][1] -eq '11' -and $table.data[2][1] -eq '22') 'Dane tabeli są nieprawidłowe.'
            }
            Invoke-QaCase 'TABLE-002' 'dodawanie, usuwanie, scalanie i dzielenie struktury tabel' {
                Invoke-WordLiveCommand 'insert_table' @{
                    document = $script:session.documentName; rows = 2; columns = 2; location = 'end'; data = @(@('A','B'),@('C','D')); save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'change_table_structure' @{ document = $script:session.documentName; table = 2; operation = 'add_row'; row = 2; count = 1; save = $false } | Out-Null
                Invoke-WordLiveCommand 'change_table_structure' @{ document = $script:session.documentName; table = 2; operation = 'delete_row'; row = 3; count = 1; save = $false } | Out-Null
                Invoke-WordLiveCommand 'change_table_structure' @{ document = $script:session.documentName; table = 2; operation = 'add_column'; column = 2; count = 1; save = $false } | Out-Null
                Invoke-WordLiveCommand 'change_table_structure' @{ document = $script:session.documentName; table = 2; operation = 'delete_column'; column = 3; count = 1; save = $false } | Out-Null
                Invoke-WordLiveCommand 'change_table_structure' @{ document = $script:session.documentName; table = 2; operation = 'merge_cells'; row = 1; column = 1; endRow = 1; endColumn = 2; save = $false } | Out-Null
                Invoke-WordLiveCommand 'change_table_structure' @{ document = $script:session.documentName; table = 2; operation = 'split_cell'; row = 1; column = 1; splitRows = 1; splitColumns = 2; save = $false } | Out-Null
                $restored = Invoke-WordLiveCommand 'get_table' @{ document = $script:session.documentName; table = 2 }
                Assert-Qa ($restored.rows -eq 2 -and $restored.columns -eq 2) 'Tabela po scaleniu i podziale nie wróciła do siatki 2×2.'
                Invoke-WordLiveCommand 'insert_table' @{ document = $script:session.documentName; rows = 1; columns = 1; location = 'end'; data = ,@('DELETE_ME'); save = $false } | Out-Null
                Invoke-WordLiveCommand 'change_table_structure' @{ document = $script:session.documentName; table = 3; operation = 'delete_table'; save = $false } | Out-Null
                Assert-Qa ((Invoke-WordLiveCommand 'list_tables' @{ document = $script:session.documentName }).count -eq 2) 'Nie usunięto tabeli testowej.'
            }
            Invoke-QaCase 'SAFE-003' 'błędna komórka nie uszkadza tabeli' {
                $before = (Invoke-WordLiveCommand 'get_table' @{ document = $script:session.documentName; table = 1 }) | ConvertTo-Json -Depth 10 -Compress
                Test-WordLiveFailure 'set_table_cell' @{ document = $script:session.documentName; table = 1; row = 99; column = 99; text = 'X'; save = $false } 'komórk|wiersz|kolumn' | Out-Null
                $after = (Invoke-WordLiveCommand 'get_table' @{ document = $script:session.documentName; table = 1 }) | ConvertTo-Json -Depth 10 -Compress
                Assert-Qa ($before -eq $after) 'Tabela zmieniła się po odrzuconej operacji.'
            }
            Invoke-WordLiveCommand 'save' @{ document = $script:session.documentName } | Out-Null
            Assert-GuardDocument
            Update-SessionStage
        }

        3 {
            Invoke-QaCase 'STRUCT-001' 'sekcje następnej strony i ciągła' {
                $sectionTwoText = @'
ROZDZIAŁ 2. UKŁAD STRONY
Treść drugiej sekcji służy do oceny marginesów, orientacji strony oraz stabilności automatycznej paginacji. Akapit powinien pozostać czytelny po zmianie układu i nie może nachodzić na nagłówek ani stopkę.
W kolejnym akapicie opisano kontrolę numeracji. Pierwsza strona tej części rozpoczyna numerację dokumentu, natomiast późniejsze sekcje kontynuują ją bez powielonych pól i bez ręcznie wpisanych wartości.
Test obejmuje także spis treści, przypis dolny oraz przejście pomiędzy sekcjami. Zmiana formatu akademickiego powinna zachować strukturę dokumentu, a jednocześnie ujednolicić font, odstępy, wcięcia i marginesy.
Ostatni akapit zapewnia reprezentatywną ilość tekstu do wizualnej oceny składu. Wiersze powinny układać się równomiernie, bez przypadkowych pustych stron, samotnych nagłówków i elementów wychodzących poza obszar drukowania.
'@
                $sectionThreeText = @'
1.2. Układ kolumnowy
Tekst sekcji trzeciej zawiera dane i wnioski potrzebne do sprawdzenia dwóch kolumn. Pierwsza kolumna powinna wypełniać się przed drugą, a odstęp między nimi musi pozostać wyraźny i równy.
Analiza obejmuje zachowanie akapitów przy repaginacji, aktualizacji pól oraz późniejszym dodawaniu obiektów specjalnych. Tabele i równania nie mogą zostać rozdzielone w sposób utrudniający odczyt.
Kolejny fragment pozwala ocenić justowanie oraz polską typografię. Krótkie wyrazy nie powinny pozostać na końcu rzeczywistego wiersza, a mechanizm naprawczy nie może zmieniać treści, pól ani zakładek technicznych.
Sekcja kończy się kontrolą ciągłości numeracji i położenia elementów na stronie. Jej długość jest celowa: dokument QA ma ujawniać błędy składu, a nie tworzyć niemal pustą stronę tylko dlatego, że testuje podział sekcji.
'@
                Invoke-WordLiveCommand 'insert_break' @{ document = $script:session.documentName; type = 'section-next-page'; location = 'end'; save = $false } | Out-Null
                Invoke-WordLiveCommand 'insert_text' @{ document = $script:session.documentName; location = 'end'; text = $sectionTwoText; save = $false } | Out-Null
                Invoke-WordLiveCommand 'insert_break' @{ document = $script:session.documentName; type = 'section-continuous'; location = 'end'; save = $false } | Out-Null
                Invoke-WordLiveCommand 'insert_text' @{ document = $script:session.documentName; location = 'end'; text = $sectionThreeText; save = $false } | Out-Null
                Invoke-WordLiveCommand 'insert_break' @{ document = $script:session.documentName; type = 'page'; location = 'end'; save = $false } | Out-Null
                Invoke-WordLiveCommand 'insert_text' @{ document = $script:session.documentName; location = 'end'; text = 'Kontynuacja sekcji trzeciej po ręcznym podziale strony.'; save = $false } | Out-Null
                $layout = Invoke-WordLiveCommand 'get_page_layout' @{ document = $script:session.documentName }
                Assert-Qa ($layout.sectionCount -eq 3) "Oczekiwano 3 sekcji, otrzymano $($layout.sectionCount)."
            }
            Invoke-QaCase 'STRUCT-002' 'style nagłówków i automatyczny spis treści' {
                foreach ($heading in @('ROZDZIAŁ 1. TEST FUNKCJONALNY','ROZDZIAŁ 2. UKŁAD STRONY')) {
                    $found = Invoke-WordLiveCommand 'find_text' @{ document = $script:session.documentName; find = $heading }
                    $hit = @($found.matches)[0]
                    Select-NativeRange $hit.start $hit.end
                    Invoke-WordLiveCommand 'apply_style' @{ document = $script:session.documentName; scope = 'selection'; style = 'heading1'; save = $false } | Out-Null
                }
                Invoke-WordLiveCommand 'insert_table_of_contents' @{
                    document = $script:session.documentName; location = 'start'; title = 'Spis treści'; upperHeadingLevel = 1; lowerHeadingLevel = 3;
                    includePageNumbers = $true; rightAlignPageNumbers = $true; useHyperlinks = $true; pageBreakAfter = $true; save = $false
                } | Out-Null
                $toc = Invoke-WordLiveCommand 'list_tables_of_contents' @{ document = $script:session.documentName }
                Assert-Qa ($toc.count -eq 1) 'Nie utworzono pojedynczego automatycznego spisu treści.'
            }
            Invoke-QaCase 'STRUCT-003' 'numeracja bez strony tytułowej i natywny przypis' {
                Invoke-WordLiveCommand 'set_page_numbers' @{
                    document = $script:session.documentName; enabled = $true; location = 'footer'; alignment = 'center'; startSection = 2;
                    startAt = 1; skipFirstPage = $false; clearEarlierSections = $true; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'insert_footnote' @{
                    document = $script:session.documentName; text = 'A. Nowak, Testy dokumentów akademickich, Warszawa 2026, s. 31.';
                    location = 'after-text'; anchorText = 'ANCHOR_FOOTNOTE'; occurrence = 1; save = $false
                } | Out-Null
                $notes = Invoke-WordLiveCommand 'list_footnotes' @{ document = $script:session.documentName }
                Assert-Qa ($notes.count -eq 1) 'Nie utworzono przypisu dolnego.'
            }
            Invoke-QaCase 'LAYOUT-001' 'marginesy, orientacja i kolumny tylko we wskazanych sekcjach' {
                Invoke-WordLiveCommand 'set_page_layout' @{
                    document = $script:session.documentName; startSection = 2; endSection = 2; paperSize = 'a4'; orientation = 'landscape';
                    topMarginCm = 2; bottomMarginCm = 2; leftMarginCm = 2.5; rightMarginCm = 2.5; headerDistanceCm = 1.25; footerDistanceCm = 1.25; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'set_columns' @{
                    document = $script:session.documentName; startSection = 3; endSection = 3; columnCount = 2; spacingCm = 1; equalWidth = $true; lineBetween = $true; save = $false
                } | Out-Null
                $layout = Invoke-WordLiveCommand 'get_page_layout' @{ document = $script:session.documentName }
                Assert-Qa ($layout.sections[1].orientation -eq 'landscape') 'Sekcja 2 nie ma orientacji poziomej.'
                Assert-Qa ($layout.sections[2].columns.count -eq 2) 'Sekcja 3 nie ma dwóch kolumn.'
                Assert-Qa ($layout.sections[0].orientation -eq 'portrait') 'Zmiana wyciekła do sekcji 1.'
            }
            Invoke-QaCase 'LAYOUT-002' 'mapa stron po repaginacji jest spójna' {
                Invoke-WordLiveCommand 'update_tables_of_contents' @{ document = $script:session.documentName; save = $false } | Out-Null
                $pages = Invoke-WordLiveCommand 'get_pages' @{ document = $script:session.documentName; includeText = $true }
                Assert-Qa ($pages.totalPages -ge 2 -and $pages.totalPages -lt 30) "Podejrzana liczba stron: $($pages.totalPages)."
                $starts = @($pages.pages | ForEach-Object { [int]$_.start })
                Assert-Qa ((($starts | Sort-Object) -join ',') -eq ($starts -join ',')) 'Pozycje początków stron nie są rosnące.'
            }
            Invoke-WordLiveCommand 'save' @{ document = $script:session.documentName } | Out-Null
            Save-QaSnapshot 'stage-3-structure' (Get-WordLiveSnapshot $script:session.documentName) | Out-Null
            Assert-GuardDocument
            Update-SessionStage
        }

        4 {
            Invoke-QaCase 'EQU-001' 'dwa numerowane równania i jeden wzór śródtekstowy' {
                Invoke-WordLiveCommand 'insert_equation' @{
                    document = $script:session.documentName; formula = 'E=mc^2'; format = 'latex'; layout = 'numbered'; location = 'end'; professional = $true; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'insert_equation' @{
                    document = $script:session.documentName; formula = '\frac{-b\pm\sqrt{b^2-4ac}}{2a}'; format = 'latex'; layout = 'numbered'; location = 'end'; professional = $true; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'insert_equation' @{
                    document = $script:session.documentName; formula = 'x^2+y^2'; format = 'unicode-math'; layout = 'inline'; location = 'end'; professional = $true; save = $false
                } | Out-Null
                $equations = Invoke-WordLiveCommand 'list_equations' @{ document = $script:session.documentName }
                Assert-Qa ($equations.totalEquations -eq 3) 'Oczekiwano trzech natywnych równań.'
                $numberedEquations = @($equations.equations | Where-Object automaticNumbering)
                Assert-Qa ($numberedEquations.Count -eq 2) 'Dwa równania powinny mieć automatyczne numery.'
                $numberedTables = @($numberedEquations | ForEach-Object { [int]$_.tableNumber } | Sort-Object -Unique)
                Assert-Qa ($numberedTables.Count -eq 2) 'Kolejne równania numerowane zostały błędnie połączone w jedną tabelę.'
                $equationNumbers = @($numberedEquations | ForEach-Object { [string]$_.equationNumber })
                Assert-Qa (($equationNumbers -join ',') -eq '1,2') "Nieprawidłowa sekwencja numerów równań: $($equationNumbers -join ',')."
            }
            Invoke-QaCase 'EQU-002' 'odczyt, zastąpienie i usunięcie po świeżym zakresie' {
                $listed = Invoke-WordLiveCommand 'list_equations' @{ document = $script:session.documentName }
                $first = @($listed.equations)[0]
                $read = Invoke-WordLiveCommand 'get_equation' @{ document = $script:session.documentName; equation = 1; expectedStart = $first.start }
                Assert-Qa ($read.equation.automaticNumbering) 'Pierwsze równanie utraciło numerowanie.'
                Invoke-WordLiveCommand 'replace_equation' @{
                    document = $script:session.documentName; equation = 1; expectedStart = $first.start; targetScope = 'numbered-block';
                    formula = 'E=mc^2+p^2c^2'; format = 'latex'; layout = 'numbered'; professional = $true; save = $false
                } | Out-Null
                $listed = Invoke-WordLiveCommand 'list_equations' @{ document = $script:session.documentName }
                $inline = @($listed.equations | Where-Object { $_.container -ne 'numbered-table-1x3' })[0]
                Invoke-WordLiveCommand 'delete_equation' @{
                    document = $script:session.documentName; equation = $inline.equation; expectedStart = $inline.start; targetScope = 'equation'; save = $false
                } | Out-Null
                $after = Invoke-WordLiveCommand 'list_equations' @{ document = $script:session.documentName }
                Assert-Qa ($after.totalEquations -eq 2 -and @($after.equations | Where-Object automaticNumbering).Count -eq 2) 'Zarządzanie równaniami uszkodziło numerowane bloki.'
            }
            Invoke-QaCase 'REG-EQU-001' 'formatowanie akademickie nie zmienia równań ani tabel 1×3' {
                $before = Get-WordLiveSnapshot $script:session.documentName
                Save-QaSnapshot 'stage-4-before-academic-format' $before | Out-Null
                $academicFormat = Invoke-WordLiveCommand 'apply_academic_format' @{
                    document = $script:session.documentName; bodyFontName = 'Times New Roman'; bodyFontSize = 12; lineSpacing = '1.5';
                    formatFootnotes = $true; footnoteFontName = 'Times New Roman'; footnoteFontSize = 10; footnoteLineSpacing = 'single'; save = $false
                }
                Assert-Qa ($academicFormat.details.equationNumbersFormatted -eq 2) 'Nie sformatowano obu numerów równań.'
                Assert-Qa ($academicFormat.details.equationNumberFontName -eq 'Times New Roman') 'Numery równań nie przejęły czcionki tekstu podstawowego.'
                Assert-Qa ([double]$academicFormat.details.equationNumberFontSize -eq 12) 'Numery równań nie przejęły rozmiaru tekstu podstawowego.'
                $after = Get-WordLiveSnapshot $script:session.documentName
                Assert-StructuralInvariant $before $after 'formatowaniu akademickim z równaniami'
                Save-QaSnapshot 'stage-4-after-academic-format' $after | Out-Null
            }
            Invoke-QaCase 'SAFE-EQU-001' 'nieobsługiwany LaTeX nie zmienia dokumentu' {
                $before = Get-DocumentText
                Test-WordLiveFailure 'insert_equation' @{
                    document = $script:session.documentName; formula = '\totallyUnsupportedCommand{x}'; format = 'latex'; layout = 'numbered'; location = 'end'; save = $false
                } 'Nieobsługiwan|nie udało|LaTeX' | Out-Null
                Assert-Qa ((Get-DocumentText) -eq $before) 'Dokument zmienił się po odrzuconym wzorze.'
            }
            Invoke-WordLiveCommand 'save' @{ document = $script:session.documentName } | Out-Null
            Assert-GuardDocument
            Update-SessionStage
        }

        5 {
            Invoke-QaCase 'IMG-001' 'obraz lokalny: osadzenie i modyfikacja' {
                New-QaPng $script:session.imagePath
                Invoke-WordLiveCommand 'insert_image' @{
                    document = $script:session.documentName; source = $script:session.imagePath; location = 'end'; widthCm = 12;
                    alignment = 'center'; wrap = 'inline'; alternativeText = 'Grafika testowa Word Live'; title = 'QA image'; academicBlock = $true; save = $false
                } | Out-Null
                $visuals = Invoke-WordLiveCommand 'list_visuals' @{ document = $script:session.documentName }
                $image = @($visuals.visuals | Where-Object kind -eq 'image')[0]
                Assert-Qa ($null -ne $image) 'Obraz nie jest widoczny w modelu Worda.'
                Invoke-WordLiveCommand 'update_visual' @{
                    document = $script:session.documentName; visual = $image.visual; expectedStart = $image.start; widthCm = 11;
                    alignment = 'center'; alternativeText = 'Grafika testowa Word Live — poprawiona'; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'insert_image' @{
                    document = $script:session.documentName; source = $script:session.imagePath; location = 'end'; widthCm = 3;
                    alternativeText = 'Obraz przeznaczony do usunięcia'; academicBlock = $true; save = $false
                } | Out-Null
                $visuals = Invoke-WordLiveCommand 'list_visuals' @{ document = $script:session.documentName }
                $temporary = @($visuals.visuals | Where-Object alternativeText -eq 'Obraz przeznaczony do usunięcia')[0]
                Invoke-WordLiveCommand 'delete_visual' @{
                    document = $script:session.documentName; visual = $temporary.visual; expectedStart = $temporary.start; save = $false
                } | Out-Null
                Assert-Qa ((Invoke-WordLiveCommand 'list_visuals' @{ document = $script:session.documentName }).images -eq 1) 'Usunięcie obrazu testowego naruszyło obraz główny.'
            }
            Invoke-QaCase 'CHART-001' 'edytowalny wykres: dane, styl i aktualizacja' {
                Invoke-WordLiveCommand 'insert_chart' @{
                    document = $script:session.documentName; location = 'end'; chartType = 'column'; categories = @('2024','2025','2026');
                    series = @(@{ name = 'Wynik'; values = @(12,18,25); color = '#1D4ED8' }, @{ name = 'Plan'; values = @(15,20,24); color = '#EA580C' });
                    title = 'Wyniki badania'; showLegend = $true; legendPosition = 'bottom'; xAxisTitle = 'Rok'; yAxisTitle = 'Punkty'; widthCm = 14; heightCm = 8; save = $false
                } | Out-Null
                $visuals = Invoke-WordLiveCommand 'list_visuals' @{ document = $script:session.documentName }
                $chart = @($visuals.visuals | Where-Object kind -eq 'chart')[0]
                $chartData = Invoke-WordLiveCommand 'get_chart' @{ document = $script:session.documentName; visual = $chart.visual; expectedStart = $chart.start }
                Assert-Qa (@($chartData.series).Count -eq 2) 'Wykres nie zawiera dwóch serii danych.'
                Assert-Qa ((@($chartData.series[0].categories) -join ',') -eq '2024,2025,2026') 'Wykres nie zachował etykiet kategorii.'
                Assert-Qa ((@($chartData.series[0].values) -join ',') -eq '12,18,25') 'Wykres nie zachował wartości pierwszej serii.'
                Invoke-WordLiveCommand 'update_chart' @{
                    document = $script:session.documentName; visual = $chart.visual; expectedStart = $chart.start; chartType = 'line-markers';
                    categories = @('2024','2025','2026'); series = @(@{ name = 'Wynik'; values = @(13,19,27); color = '#1D4ED8' });
                    title = 'Wyniki badania — aktualizacja'; widthCm = 11; heightCm = 5; save = $false
                } | Out-Null
                $visuals = Invoke-WordLiveCommand 'list_visuals' @{ document = $script:session.documentName }
                $chart = @($visuals.visuals | Where-Object kind -eq 'chart')[0]
                $chartData = Invoke-WordLiveCommand 'get_chart' @{ document = $script:session.documentName; visual = $chart.visual; expectedStart = $chart.start }
                Assert-Qa ($chartData.chartType -eq 'line-markers') 'Aktualizacja nie zachowała żądanego typu wykresu.'
                Assert-Qa (@($chartData.series).Count -eq 1) 'Aktualizacja nie zastąpiła serii wykresu.'
                Assert-Qa ((@($chartData.series[0].categories) -join ',') -eq '2024,2025,2026') 'Aktualizacja nie zachowała etykiet kategorii.'
                Assert-Qa ((@($chartData.series[0].values) -join ',') -eq '13,19,27') 'Aktualizacja nie zachowała nowych wartości.'
            }
            Invoke-QaCase 'CAP-001' 'automatyczne podpisy obrazu, wykresu i tabeli' {
                $visuals = Invoke-WordLiveCommand 'list_visuals' @{ document = $script:session.documentName }
                $image = @($visuals.visuals | Where-Object kind -eq 'image')[0]
                $chart = @($visuals.visuals | Where-Object kind -eq 'chart')[0]
                Invoke-WordLiveCommand 'insert_caption' @{
                    document = $script:session.documentName; targetType = 'visual'; target = $image.visual; title = 'Schemat procedury testowej'; label = 'Rysunek';
                    position = 'below'; sourceText = 'opracowanie własne'; fontName = 'Times New Roman'; fontSize = 10; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'insert_caption' @{
                    document = $script:session.documentName; targetType = 'visual'; target = $chart.visual; title = 'Wyniki badania'; label = 'Wykres';
                    position = 'below'; sourceText = 'dane testowe'; fontName = 'Times New Roman'; fontSize = 10; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'insert_caption' @{
                    document = $script:session.documentName; targetType = 'table'; target = 1; title = 'Dane wejściowe'; label = 'Tabela';
                    position = 'above'; sourceText = 'opracowanie własne'; fontName = 'Times New Roman'; fontSize = 10; save = $false
                } | Out-Null
                $captions = Invoke-WordLiveCommand 'list_captions' @{ document = $script:session.documentName }
                Assert-Qa ($captions.count -eq 3) 'Oczekiwano trzech natywnych podpisów.'
            }
            Invoke-QaCase 'REF-001' 'spisy ilustracji i odsyłacz do podpisu' {
                Invoke-WordLiveCommand 'insert_table_of_figures' @{ document = $script:session.documentName; location = 'end'; label = 'Rysunek'; save = $false } | Out-Null
                Invoke-WordLiveCommand 'insert_table_of_figures' @{ document = $script:session.documentName; location = 'end'; label = 'Wykres'; save = $false } | Out-Null
                $reference = Invoke-WordLiveCommand 'insert_caption_cross_reference' @{
                    document = $script:session.documentName; location = 'end'; label = 'Rysunek'; item = 1; kind = 'label-number'; hyperlink = $true; save = $false
                }
                Assert-Qa ($reference.details.verified -eq $true) 'Odsyłacz do podpisu nie przeszedł kontroli natywnego pola.'
                $lists = Invoke-WordLiveCommand 'list_tables_of_figures' @{ document = $script:session.documentName }
                Assert-Qa ($lists.count -eq 2) 'Nie utworzono dwóch spisów ilustracji.'
            }
            Invoke-QaCase 'REG-VIS-001' 'formatowanie zachowuje wykresy, obrazy, podpisy i numery pól' {
                $before = Get-WordLiveSnapshot $script:session.documentName
                Save-QaSnapshot 'stage-5-before-formatting' $before | Out-Null
                Invoke-WordLiveCommand 'apply_academic_format' @{ document = $script:session.documentName; clearDirectFormatting = $true; save = $false } | Out-Null
                $after = Get-WordLiveSnapshot $script:session.documentName
                Assert-StructuralInvariant $before $after 'formatowaniu dokumentu zawierającego wykresy i podpisy'
                Save-QaSnapshot 'stage-5-after-formatting' $after | Out-Null
            }
            Invoke-QaCase 'SEC-NET-001' 'adres prywatny obrazu internetowego jest blokowany' {
                $before = (Invoke-WordLiveCommand 'list_visuals' @{ document = $script:session.documentName }).count
                Test-WordLiveFailure 'insert_image' @{ document = $script:session.documentName; source = 'https://127.0.0.1/private.png'; location = 'end'; save = $false } 'lokaln|prywatn|bezpiecznie' | Out-Null
                $after = (Invoke-WordLiveCommand 'list_visuals' @{ document = $script:session.documentName }).count
                Assert-Qa ($before -eq $after) 'Odrzucony URL zmienił liczbę obiektów.'
            }
            Invoke-WordLiveCommand 'save' @{ document = $script:session.documentName } | Out-Null
            Assert-GuardDocument
            Update-SessionStage
        }

        6 {
            Invoke-QaCase 'COM-001' 'komentarz, odpowiedź, edycja, rozwiązanie i ponowne otwarcie' {
                $found = Invoke-WordLiveCommand 'find_text' @{ document = $script:session.documentName; find = 'ANCHOR_COMMENT' }
                $hit = @($found.matches)[0]
                Invoke-WordLiveCommand 'insert_comment' @{
                    document = $script:session.documentName; text = 'Wyjaśnij znaczenie tego fragmentu.'; location = 'text'; anchorText = 'ANCHOR_COMMENT';
                    expectedStart = $hit.start; expectedCount = 1; save = $false
                } | Out-Null
                $listed = Invoke-WordLiveCommand 'list_comments' @{ document = $script:session.documentName; includeReplies = $true }
                $comment = @($listed.comments)[0]
                Invoke-WordLiveCommand 'add_comment_reply' @{
                    document = $script:session.documentName; comment = 1; text = 'Odpowiedź testowa.'; expectedStart = $comment.scopeStart;
                    expectedText = $comment.text; expectedReplyCount = 0; save = $false
                } | Out-Null
                $listed = Invoke-WordLiveCommand 'list_comments' @{ document = $script:session.documentName; includeReplies = $true }
                $comment = @($listed.comments)[0]
                $reply = @($comment.replies)[0]
                Invoke-WordLiveCommand 'update_comment' @{
                    document = $script:session.documentName; comment = 1; reply = 1; text = 'Odpowiedź testowa — poprawiona.';
                    expectedStart = $reply.scopeStart; expectedText = $reply.text; save = $false
                } | Out-Null
                $listed = Invoke-WordLiveCommand 'list_comments' @{ document = $script:session.documentName; includeReplies = $true }
                $comment = @($listed.comments)[0]
                Invoke-WordLiveCommand 'update_comment' @{
                    document = $script:session.documentName; comment = 1; done = $true; expectedStart = $comment.scopeStart; expectedText = $comment.text; save = $false
                } | Out-Null
                $comment = (Invoke-WordLiveCommand 'get_comment' @{ document = $script:session.documentName; comment = 1 }).item
                Assert-Qa ($comment.done) 'Komentarz nie został rozwiązany.'
                Invoke-WordLiveCommand 'update_comment' @{
                    document = $script:session.documentName; comment = 1; done = $false; expectedStart = $comment.scopeStart; expectedText = $comment.text; save = $false
                } | Out-Null
                $listed = Invoke-WordLiveCommand 'list_comments' @{ document = $script:session.documentName; includeReplies = $true }
                $comment = @($listed.comments)[0]; $reply = @($comment.replies)[0]
                Invoke-WordLiveCommand 'delete_comment' @{
                    document = $script:session.documentName; comment = 1; reply = 1; expectedStart = $reply.scopeStart; expectedText = $reply.text; save = $false
                } | Out-Null
                $found = Invoke-WordLiveCommand 'find_text' @{ document = $script:session.documentName; find = 'ANCHOR_VISUAL' }
                $hit = @($found.matches)[0]
                Invoke-WordLiveCommand 'insert_comment' @{
                    document = $script:session.documentName; text = 'Komentarz do pełnego usunięcia.'; location = 'text'; anchorText = 'ANCHOR_VISUAL';
                    expectedStart = $hit.start; expectedCount = 1; save = $false
                } | Out-Null
                $listed = Invoke-WordLiveCommand 'list_comments' @{ document = $script:session.documentName; includeReplies = $true }
                $temporary = @($listed.comments | Where-Object text -eq 'Komentarz do pełnego usunięcia.')[0]
                Invoke-WordLiveCommand 'delete_comment' @{
                    document = $script:session.documentName; comment = $temporary.comment; expectedStart = $temporary.scopeStart; expectedText = $temporary.text; save = $false
                } | Out-Null
            }
            Invoke-QaCase 'LANG-001' 'instrukcja oraz natywny korektor Worda są dostępne' {
                $guide = Invoke-WordLiveCommand 'get_language_review_guide' @{ document = $script:session.documentName }
                Assert-Qa ($guide.mode -eq 'language-review' -and $guide.decisionRule -match 'czerw') 'Instrukcja trybu korekty jest niekompletna.'
                $proofing = Invoke-WordLiveCommand 'get_proofing_errors' @{ document = $script:session.documentName; scope = 'document'; maxErrors = 100 }
                Assert-Qa ($proofing.wordNative) 'Korektor nie zgłosił natywnego trybu Worda.'
            }
            Invoke-QaCase 'LANG-002' 'trwały audyt, ręczne odrzucenie koloru i wybrane poprawki' {
                $audit = Invoke-WordLiveCommand 'create_language_audit' @{
                    document = $script:session.documentName; markerStyle = 'font-red'; commentMode = 'per-issue'; save = $false;
                    issues = @(
                        @{ original = 'błond'; replacement = 'błąd'; category = 'spelling'; reason = 'Błąd ortograficzny.'; severity = 'certain'; source = 'model' },
                        @{ original = 'powtórzenie powtórzenie'; replacement = 'powtórzenie'; category = 'repetition'; reason = 'Powtórzenie wyrazu.'; severity = 'certain'; source = 'model' },
                        @{ original = 'jest jest'; replacement = 'jest'; category = 'repetition'; reason = 'Powtórzenie wyrazu.'; severity = 'certain'; source = 'model' }
                    )
                }
                Assert-Qa ($audit.details.issues -eq 3) 'Audyt nie zawiera trzech propozycji.'
                $listed = Invoke-WordLiveCommand 'list_language_audits' @{ document = $script:session.documentName; auditId = $audit.details.auditId }
                Assert-Qa ($listed.audits[0].pending -eq 3 -and $listed.audits[0].declinedByRemovedMarker -eq 0) 'Nowy audyt nie zachował wszystkich czerwonych markerów.'
                $third = @($listed.audits[0].issues | Where-Object issue -eq 3)[0]
                $open = Get-OrOpenQaDocument $script:session
                $range = $open.Document.Range([int]$third.currentStart, [int]$third.currentStart + ([string]$third.original).Length)
                try { $range.Font.ColorIndex = 0 } finally { [Runtime.InteropServices.Marshal]::ReleaseComObject($range) | Out-Null }
                $listed = Invoke-WordLiveCommand 'list_language_audits' @{ document = $script:session.documentName; auditId = $audit.details.auditId }
                Assert-Qa ($listed.audits[0].pending -eq 2 -and $listed.audits[0].declinedByRemovedMarker -eq 1) 'Ręczna decyzja kolorem nie dała stanu dwóch zatwierdzonych i jednej odrzuconej propozycji.'
                $applied = Invoke-WordLiveCommand 'apply_language_fixes' @{
                    document = $script:session.documentName; auditId = $audit.details.auditId; trackChanges = $true;
                    leaveTrackChangesEnabled = $false; finalizeDeclined = $true; save = $false
                }
                Assert-Qa ($applied.details.appliedCount -eq 2) 'Nie zastosowano dwóch zatwierdzonych poprawek.'
                Assert-Qa (3 -in @($applied.details.declinedByRemovedMarker)) 'Usunięty czerwony kolor nie został rozpoznany jako odrzucenie.'
                Assert-Qa ($applied.details.revisionsCreated -ge 2) 'Word nie utworzył śledzonych zmian.'
                $text = Get-DocumentText
                Assert-Qa ($text -match 'błąd' -and $text -notmatch 'błond') 'Nie poprawiono literówki.'
                Assert-Qa ($text -match 'powtórzenie i jest jest') 'Odrzucona propozycja nie została zachowana albo powtórzenie nie zostało poprawione.'
            }
            Invoke-QaCase 'LANG-003' 'cały pakiet korekt jest jednym krokiem Cofnij/Ponów' {
                $open = Get-OrOpenQaDocument $script:session
                $undone = $open.Document.Undo(1)
                Assert-Qa ([bool]$undone) 'Word nie cofnął pakietu korekt.'
                $afterUndo = [string]$open.Document.Content.Text
                Assert-Qa ($afterUndo -match 'błond' -and $afterUndo -match 'powtórzenie powtórzenie') 'Jedno Cofnij nie przywróciło całego pakietu.'
                $redone = $open.Document.Redo(1)
                Assert-Qa ([bool]$redone) 'Word nie ponowił pakietu korekt.'
                $afterRedo = [string]$open.Document.Content.Text
                Assert-Qa ($afterRedo -match 'błąd' -and $afterRedo -notmatch 'powtórzenie powtórzenie') 'Jedno Ponów nie przywróciło całego pakietu.'
                $open.Document.Save()
            }
            Invoke-QaCase 'LANG-004' 'anulowanie audytu usuwa markery i komentarze bez zmiany tekstu' {
                $before = Get-DocumentText
                $audit = Invoke-WordLiveCommand 'create_language_audit' @{
                    document = $script:session.documentName; markerStyle = 'highlight-red'; commentMode = 'per-page'; save = $false;
                    issues = @(@{ original = 'jest jest'; replacement = 'jest'; category = 'repetition'; reason = 'Test anulowania audytu.'; severity = 'review'; source = 'model' })
                }
                Invoke-WordLiveCommand 'clear_language_audit' @{ document = $script:session.documentName; auditId = $audit.details.auditId; save = $false } | Out-Null
                Assert-Qa ((Get-DocumentText) -eq $before) 'Anulowanie audytu zmieniło tekst.'
                Assert-Qa ((Invoke-WordLiveCommand 'list_language_audits' @{ document = $script:session.documentName }).count -eq 0) 'Metadane anulowanego audytu pozostały w dokumencie.'
            }
            Invoke-QaCase 'REG-LANG-001' 'audyt językowy nie zmienił obiektów specjalnych' {
                $stage5 = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'artifacts\stage-5-after-formatting.json') -Raw | ConvertFrom-Json
                $current = Get-WordLiveSnapshot $script:session.documentName
                Assert-StructuralInvariant $stage5 $current 'korekcie językowej'
            }
            Assert-GuardDocument
            Update-SessionStage
        }

        7 {
            Invoke-QaCase 'TYPO-001' 'ogólny audyt typografii jest wyłącznie odczytowy' {
                $before = Get-DocumentText
                $audit = Invoke-WordLiveCommand 'audit_polish_nonbreaking_spaces' @{ document = $script:session.documentName; scope = 'document'; includeExtendedConjunctions = $true }
                Assert-Qa ($audit.action -eq 'audit_polish_nonbreaking_spaces') 'Nieprawidłowy wynik audytu typografii.'
                Assert-Qa ((Get-DocumentText) -eq $before) 'Audyt odczytowy zmienił tekst.'
            }
            Invoke-QaCase 'TYPO-002' 'audyt rzeczywistych wierszy i konserwatywna naprawa sierotek' {
                $before = Get-WordLiveSnapshot $script:session.documentName
                $audit = Invoke-WordLiveCommand 'audit_polish_line_end_orphans' @{
                    document = $script:session.documentName; scope = 'document'; includeFootnotesEndnotes = $true; includeHeadersFooters = $true; maxExamples = 100
                }
                Assert-Qa ($audit.layoutAware -and $audit.readOnly) 'Audyt nie potwierdził rzeczywistego układu wierszy.'
                $repair = Invoke-WordLiveCommand 'fix_polish_line_end_orphans' @{
                    document = $script:session.documentName; includeFootnotesEndnotes = $false; includeHeadersFooters = $false;
                    maxPasses = 8; updateTablesOfContents = $true; maxExamples = 100; save = $false
                }
                Assert-Qa ($repair.remainingIssues -eq 0 -and -not $repair.usesU00A0) 'Naprawa pozostawiła sierotki albo użyła U+00A0.'
                $after = Get-WordLiveSnapshot $script:session.documentName
                Assert-StructuralInvariant $before $after 'naprawie sierotek'
            }
            Invoke-WordLiveCommand 'save' @{ document = $script:session.documentName } | Out-Null
            Save-QaSnapshot 'stage-7-typography' (Get-WordLiveSnapshot $script:session.documentName) | Out-Null
            Assert-GuardDocument
            Update-SessionStage
        }

        8 {
            Invoke-QaCase 'REG-ALL-001' 'formatowanie, pola i repaginacja nie naruszają obiektów specjalnych' {
                $before = Get-WordLiveSnapshot $script:session.documentName
                Save-QaSnapshot 'stage-8-before-cross-feature' $before | Out-Null
                Invoke-WordLiveCommand 'apply_academic_format' @{ document = $script:session.documentName; clearDirectFormatting = $true; save = $false } | Out-Null
                Invoke-WordLiveCommand 'update_tables_of_contents' @{ document = $script:session.documentName; save = $false } | Out-Null
                Invoke-WordLiveCommand 'update_tables_of_figures' @{ document = $script:session.documentName; save = $false } | Out-Null
                $after = Get-WordLiveSnapshot $script:session.documentName
                Assert-StructuralInvariant $before $after 'formatowaniu, aktualizacji pól i repaginacji'
            }
            Invoke-QaCase 'REG-LAYOUT-001' 'zmiana orientacji i kolumn nie powoduje eksplozji stron ani utraty obiektów' {
                $before = Get-WordLiveSnapshot $script:session.documentName
                Invoke-WordLiveCommand 'set_page_layout' @{
                    document = $script:session.documentName; startSection = 2; endSection = 2; orientation = 'portrait';
                    topMarginCm = 3; bottomMarginCm = 2.2; leftMarginCm = 3; rightMarginCm = 2; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'set_columns' @{
                    document = $script:session.documentName; startSection = 3; endSection = 3; columnCount = 1; equalWidth = $true; lineBetween = $false; save = $false
                } | Out-Null
                $middle = Get-WordLiveSnapshot $script:session.documentName
                Assert-StructuralInvariant $before $middle 'zmianie układu strony'
                Assert-Qa ($middle.pages.totalPages -ge 1 -and $middle.pages.totalPages -lt 40) "Podejrzana liczba stron: $($middle.pages.totalPages)."
                Invoke-WordLiveCommand 'set_page_layout' @{
                    document = $script:session.documentName; startSection = 2; endSection = 2; orientation = 'landscape';
                    topMarginCm = 2; bottomMarginCm = 2; leftMarginCm = 2.5; rightMarginCm = 2.5; save = $false
                } | Out-Null
                Invoke-WordLiveCommand 'set_columns' @{
                    document = $script:session.documentName; startSection = 3; endSection = 3; columnCount = 2; spacingCm = 1; equalWidth = $true; lineBetween = $true; save = $false
                } | Out-Null
                $after = Get-WordLiveSnapshot $script:session.documentName
                Assert-StructuralInvariant $before $after 'powrocie układu strony'
            }
            Invoke-QaCase 'SAFE-ALL-001' 'odrzucone operacje nie zmieniają dokumentu' {
                $before = Get-DocumentText
                Test-WordLiveFailure 'set_columns' @{
                    document = $script:session.documentName; startSection = 3; endSection = 3; columnCount = 2; equalWidth = $false; widthsCm = @(30,30); spacingCm = 5; save = $false
                } 'nie mieszcz|szeroko|bezpiecznie' | Out-Null
                $visuals = Invoke-WordLiveCommand 'list_visuals' @{ document = $script:session.documentName }
                $chart = @($visuals.visuals | Where-Object kind -eq 'chart')[0]
                Test-WordLiveFailure 'update_chart' @{
                    document = $script:session.documentName; visual = $chart.visual; expectedStart = $chart.start;
                    categories = @('A','B'); series = @(@{ name = 'X'; values = @(1) }); save = $false
                } 'wartoś|kategor|bezpiecznie' | Out-Null
                Assert-Qa ((Get-DocumentText) -eq $before) 'Dokument zmienił się po odrzuconej operacji.'
            }
            Invoke-QaCase 'PERSIST-001' 'zapis, zamknięcie i ponowne otwarcie zachowują strukturę' {
                Invoke-WordLiveCommand 'save' @{ document = $script:session.documentName } | Out-Null
                $before = Get-WordLiveSnapshot $script:session.documentName
                $open = Get-OrOpenQaDocument $script:session
                $open.Document.Close(0)
                [Runtime.InteropServices.Marshal]::ReleaseComObject($open.Document) | Out-Null
                Start-Sleep -Milliseconds 500
                $reopened = $open.Word.Documents.Open([string]$script:session.documentPath)
                $reopened.Activate()
                [Runtime.InteropServices.Marshal]::ReleaseComObject($reopened) | Out-Null
                $after = Get-WordLiveSnapshot $script:session.documentName
                Assert-StructuralInvariant $before $after 'zapisie i ponownym otwarciu'
                Assert-Qa ($after.pages.totalPages -ge 1 -and $after.pages.totalPages -lt 40) 'Układ po ponownym otwarciu jest podejrzany.'
                Save-QaSnapshot 'stage-8-final' $after | Out-Null
            }
            Assert-GuardDocument
            Update-SessionStage
        }

        9 {
            Invoke-QaCase 'VISUAL-001' 'eksport końcowego dokumentu do PDF do oceny wizualnej' {
                $open = Get-OrOpenQaDocument $script:session
                $pdfPath = [IO.Path]::ChangeExtension([string]$script:session.documentPath, '.pdf')
                $open.Document.ExportAsFixedFormat($pdfPath, 17)
                Assert-Qa (Test-Path -LiteralPath $pdfPath -PathType Leaf) 'Word nie utworzył PDF.'
                $script:session.pdfPath = $pdfPath
                Save-QaSession $script:session
                Write-Host "PDF do kontroli: $pdfPath" -ForegroundColor Yellow
            }
            Invoke-QaCase 'VISUAL-002' 'końcowe dane do ręcznego przeglądu są kompletne' {
                $snapshot = Get-WordLiveSnapshot $script:session.documentName
                Assert-Qa ($snapshot.pages.totalPages -ge 2) 'Dokument końcowy ma zbyt mało stron.'
                Assert-Qa ($snapshot.equations.totalEquations -eq 2) 'Brakuje dwóch numerowanych równań.'
                Assert-Qa ($snapshot.visuals.images -eq 1 -and $snapshot.visuals.charts -eq 1) 'Brakuje obrazu lub wykresu.'
                Assert-Qa ($snapshot.captions.count -eq 3) 'Brakuje podpisów.'
                Assert-Qa ($snapshot.footnotes.count -eq 1) 'Brakuje przypisu.'
            }
            Write-Host @'

Kontrola ręczna — zaznacz PASS dopiero po obejrzeniu DOCX i PDF:
  [ ] brak pustych lub niemal pustych stron po zmianach układu;
  [ ] nagłówki, treść, tabela i przypis nie nachodzą na marginesy;
  [ ] dwa równania są profesjonalne, wyśrodkowane i mają pojedyncze numery (1), (2);
  [ ] nawiasy i SEQ EQU mieszczą się w jednym wierszu prawej komórki;
  [ ] obraz i wykres nie są rozciągnięte ani ucięte;
  [ ] podpisy Rysunek, Wykres i Tabela mają poprawne numery i położenie;
  [ ] spis treści i spisy ilustracji mają prawidłowe numery stron;
  [ ] strona tytułowa nie ma numeru, a dalsza numeracja zaczyna się zgodnie z ustawieniem;
  [ ] kolumny dotyczą tylko sekcji 3 i nie rozrywają tabel/równań;
  [ ] czerwone oznaczenia zakończonego audytu nie pozostały w dokumencie;
  [ ] Track Changes zawiera tylko dwie zatwierdzone poprawki językowe;
  [ ] komentarz recenzenta nadal ma właściwy zakres.
'@ -ForegroundColor Yellow
            Update-SessionStage
        }
    }
} finally {
    $report = [ordered]@{
        stage = $Stage
        finishedAt = [DateTime]::UtcNow.ToString('o')
        status = if (@($script:results | Where-Object status -eq 'FAIL').Count -eq 0) { 'PASS' } else { 'FAIL' }
        results = $script:results
    }
    New-Item -ItemType Directory -Force -Path (Join-Path $PSScriptRoot 'artifacts') | Out-Null
    $reportPath = Join-Path $PSScriptRoot "artifacts\stage-$Stage-report.json"
    $report | ConvertTo-Json -Depth 20 | Set-Content -LiteralPath $reportPath -Encoding UTF8
    Write-Host "Raport etapu: $reportPath"
}
