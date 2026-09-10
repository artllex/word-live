$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'WordLiveQa.psm1') -Force -DisableNameChecking
$word = Get-WordApplication
$doc = $word.Documents.Add()
try {
    foreach ($formula in @('p^2c^2','p^(2)c^(2)','p^2 c^2','p^(2) c^(2)','p^(2) c^(2) ','p^2 c^2 ')) {
        $doc.Content.Text = $formula
        $null = $doc.OMaths.Add($doc.Range(0,$formula.Length))
        $doc.OMaths.Item(1).BuildUp()
        $xml = [xml]$doc.OMaths.Item(1).Range.WordOpenXML
        $ns = New-Object Xml.XmlNamespaceManager $xml.NameTable
        $ns.AddNamespace('m','http://schemas.openxmlformats.org/officeDocument/2006/math')
        $values = @($xml.SelectNodes('//m:oMath//m:sSup/m:sup',$ns) | ForEach-Object InnerText)
        Write-Host ($formula + ' => ' + ($values -join '|'))
    }
} finally { $doc.Close(0) }
