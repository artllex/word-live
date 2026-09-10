$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
Ensure-WordLiveBridge
$word = Get-WordApplication
$doc = $null
$columnDoc = $null
$stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
$path = Join-Path $PSScriptRoot "artifacts/WordLive-Visual-$stamp.docx"
function Add-Text([string]$Text, [bool]$Heading = $false) {
    $start = [int]$doc.Content.End - 1
    $doc.Range($start,$start).Text = $Text + "`r"
    # This native-COM fixture explicitly starts body paragraphs after code;
    # otherwise Word inherits the preceding paragraph's direct formatting.
    $body = $doc.Range($start,[int]$doc.Content.End)
    $body.Style = -1
    $body.Font.Reset()
    $body.ParagraphFormat.Reset()
    $body.Shading.BackgroundPatternColor = -16777216
    $body.Shading.ForegroundPatternColor = -16777216
    $body.Shading.Texture = 0
    if ($Heading) { $doc.Range($start,$start + $Text.Length).Style = -2 }
}
function Next-Section { $pos = [int]$doc.Content.End - 1; $doc.Range($pos,$pos).InsertBreak(2) }
function Call([string]$Action,[hashtable]$Request) {
    $Request.document = [string]$doc.Name
    return Invoke-WordLiveCommand $Action $Request
}
try {
    $doc = $word.Documents.Add()
    $doc.PageSetup.TopMargin = 65
    $doc.PageSetup.BottomMargin = 60
    $doc.PageSetup.LeftMargin = 65
    $doc.PageSetup.RightMargin = 65
    $doc.Styles.Item(-1).Font.Name = 'Times New Roman'
    $doc.Styles.Item(-1).Font.Size = 11
    $doc.Styles.Item(-1).ParagraphFormat.SpaceAfter = 6
    $doc.Styles.Item(-1).ParagraphFormat.LineSpacingRule = 0
    $doc.Styles.Item(-2).Font.Name = 'Times New Roman'
    $doc.Styles.Item(-2).Font.Size = 16
    $doc.Styles.Item(-2).Font.Color = 0
    $doc.Styles.Item(-2).ParagraphFormat.PageBreakBefore = 0
    $doc.Styles.Item(-2).ParagraphFormat.SpaceAfter = 12
    $doc.SaveAs2([string]$path,16)
    Write-Host 'Building cover and TOC'
    Add-Text 'Kontrola wizualna Word Live'
    $doc.Paragraphs.Item(1).Range.Style = -63
    $doc.Paragraphs.Item(1).Range.Font.Name = 'Times New Roman'
    $doc.Paragraphs.Item(1).Range.Font.Size = 24
    $doc.Paragraphs.Item(1).Range.Font.Color = 0
    Add-Text 'Próbka wydania do oceny składu dokumentów w Microsoft Word'
    Add-Text 'Dokument służy do sprawdzenia wyglądu wyników Word Live. Zawiera spis treści, przypis, tabelę, dwie kolumny, edytowalne równania, ilustrację, wykres i automatyczne podpisy. Dane na wykresie są przykładowe.'
    Add-Text 'Kontrola obejmuje czytelność polskich znaków, marginesy, ciągłość numeracji stron i położenie obiektów. Pierwsza strona pozostaje bez numeru; część zasadnicza rozpoczyna numerację od 1. Szerokie obiekty znajdują się w osobnej sekcji jednokolumnowej.'
    $null = Call 'insert_table_of_contents' @{location='end'; title='Spis treści'; upperHeadingLevel=1; lowerHeadingLevel=1; pageBreakAfter=$false; save=$false}
    Next-Section
    Write-Host 'Building body, anchored footnote and table'
    Add-Text 'Tekst i dane tabelaryczne' $true
    Add-Text 'Zażółć gęślą jaźń. Ten akapit sprawdza polskie znaki oraz odstępy między wyrazami. Poniższa tabela zachowuje prostą siatkę i czytelne nagłówki kolumn.'
    Add-Text 'Odwołanie do źródła znajduje się bezpośrednio po tej frazie.'
    $anchor = Call 'find_text' @{find='tej frazie'; contextChars=0}
    $expectedReference = [int]$anchor.matches[0].end
    $note = Call 'insert_footnote' @{location='after-text'; anchorText='tej frazie'; text='Przypis testowy umieszczony przy wskazanej frazie, mimo poprzedzającego spisu treści.'; save=$false}
    if ([int]$doc.Footnotes.Item(1).Reference.Start -ne $expectedReference) { throw 'Footnote native anchor regression.' }
    $null = Call 'insert_table' @{location='end'; rows=4; columns=3; data=@(@('Rok','Wynik','Opis'),@('2024','13','Pomiar pierwszy'),@('2025','19','Pomiar drugi'),@('2026','27','Pomiar trzeci')); save=$false}
    $null = Call 'format_table' @{table=1; headerRow=$true; save=$false}
    $null = Call 'insert_caption' @{targetType='table'; target=1; title='Zestawienie wyników'; label='Tabela'; position='above'; fontSize=10; save=$false}
    Add-Text 'Każdy wiersz zawiera jedną obserwację. Tabela nie powinna wychodzić poza marginesy ani rozdzielać nagłówka od danych. Wszystkie obiekty pozostają edytowalne w Wordzie.'
    $null = Call 'insert_python_code' @{code="def suma(a, b):`n    return a + b"; location='end'; save=$false}
    Next-Section
    Add-Text 'Układ dwukolumnowy' $true
    Write-Host 'Building columns'
    $paragraph = 'Tekst w kolumnach służy do kontroli szerokości wierszy, odstępów i przejścia do następnej kolumny. Zmiana układu dotyczy wyłącznie tej sekcji. Kolejne strony z ilustracjami zachowują pełną szerokość obszaru tekstowego.'
    foreach ($i in 1..4) { Add-Text $paragraph }
    $pos = [int]$doc.Content.End - 1
    $doc.Range($pos,$pos).InsertBreak(8)
    foreach ($i in 1..4) { Add-Text $paragraph }
    Next-Section
    $null = Call 'set_columns' @{startSection=3; endSection=3; columnCount=2; spacingCm=0.8; lineBetween=$true; save=$false}
    $null = Call 'set_columns' @{startSection=4; endSection=4; columnCount=1; save=$false}
    Add-Text 'Równania i ilustracje' $true
    Write-Host 'Building equations and visuals'
    Add-Text 'Wykładniki przy kolejnych symbolach muszą być rozdzielone, a numery równań wyrównane do prawej.'
    $null = Call 'insert_equation' @{formula='E=mc^2+p^2c^2'; format='latex'; layout='numbered'; location='end'; save=$false}
    $mathXml = [xml]$doc.OMaths.Item(1).Range.WordOpenXML
    $ns = New-Object Xml.XmlNamespaceManager $mathXml.NameTable
    $ns.AddNamespace('m','http://schemas.openxmlformats.org/officeDocument/2006/math')
    $superscripts = @($mathXml.SelectNodes('//m:oMath//m:sSup/m:sup',$ns))
    if ($superscripts.Count -ne 3 -or @($superscripts | Where-Object InnerText -ne '2').Count -ne 0) { throw ("Adjacent superscript regression: count=" + $superscripts.Count + "; " + (($superscripts | ForEach-Object OuterXml) -join ' ')) }
    $null = Call 'insert_equation' @{formula='\frac{-b\pm\sqrt{b^2-4ac}}{2a}'; format='latex'; layout='numbered'; location='end'; save=$false}
    $imagePath = Join-Path $PSScriptRoot "artifacts/Visual-$stamp.png"
    New-QaPng $imagePath
    $null = Call 'insert_image' @{source=$imagePath; location='end'; widthCm=8; alignment='center'; academicBlock=$true; alternativeText='Proste kształty do kontroli proporcji obrazu'; save=$false}
    $null = Call 'insert_caption' @{targetType='visual'; target=1; title='Kontrola proporcji obrazu'; label='Rysunek'; position='below'; fontSize=10; save=$false}
    $null = Call 'insert_chart' @{location='end'; chartType='line-markers'; categories=@('2024','2025','2026'); series=@(@{name='Wynik';values=@(13,19,27);color='#1D4ED8'}); title='Wyniki przykładowe'; widthCm=11; heightCm=4.3; showLegend=$false; save=$false}
    $null = Call 'insert_caption' @{targetType='visual'; target=2; title='Wyniki w kolejnych latach'; label='Wykres'; position='below'; fontSize=10; save=$false}
    $null = Call 'set_page_numbers' @{startSection=2; startAt=1; clearEarlierSections=$true; skipFirstPage=$false; location='footer'; alignment='center'; save=$false}
    $null = Call 'update_tables_of_contents' @{save=$false}
    $doc.Repaginate()
    $null = Call 'update_tables_of_contents' @{pageNumbersOnly=$true; save=$false}
    $doc.Save()
    $pdfPath = [IO.Path]::ChangeExtension($path,'.pdf')
    $doc.ExportAsFixedFormat([string]$pdfPath,17)
    Write-Host "Visual PDF: $pdfPath"
    Write-Host "Visual DOCX: $path"
    # Separate narrow-column regression, without disturbing the visual specimen.
    $columnDoc = $word.Documents.Add()
    $columnDoc.Content.Text = "Column equation`r"
    $columnDoc.PageSetup.TextColumns.SetCount(2)
    $columnDoc.PageSetup.LeftMargin = 50
    $columnDoc.PageSetup.RightMargin = 50
    $columnName = [string]$columnDoc.Name
    $null = Invoke-WordLiveCommand 'insert_equation' @{document=$columnName; formula='x^2'; location='end'; save=$false}
    $table = $columnDoc.Tables.Item(1)
    $width = [double]$table.Cell(1,1).Width + [double]$table.Cell(1,2).Width + [double]$table.Cell(1,3).Width
    if ($width -gt [double]$columnDoc.PageSetup.TextColumns.Item(1).Width + 1) { throw 'Equation exceeds text column.' }
    Write-Host 'PASS: native footnote anchor after TOC, three separate superscripts, equation width within column.'
} finally {
    if ($null -ne $columnDoc) { $columnDoc.Close(0) }
    if ($null -ne $doc) { $doc.Close(0) }
}
