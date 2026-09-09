$ErrorActionPreference = 'Stop'
$signal = $null
if ([Threading.EventWaitHandle]::TryOpenExisting('Local\WordLiveBridge-5B64FA8D-127F-47B7-9B56-90889EAE37D8-Stop', [ref]$signal)) {
    try { [void]$signal.Set() } finally { $signal.Dispose() }
    $gate = [Threading.Mutex]::new($false, 'Local\WordLiveBridge-5B64FA8D-127F-47B7-9B56-90889EAE37D8')
    try {
        $owned = $false
        try { $owned = $gate.WaitOne(45000) }
        catch [Threading.AbandonedMutexException] { $owned = $true }
        if (-not $owned) { throw 'Most nadal wykonuje operację. Nie wymuszono zakończenia.' }
        $gate.ReleaseMutex()
    } finally { $gate.Dispose() }
}
