$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$docPath = Join-Path $root 'Testing Files\Regression - Structural Safety.docx'
$installed = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP\CleanupSuite.dotm'
if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) {
    throw 'A Word session is open. Run this check in an isolated session with Word closed.'
}
$expected = (Get-FileHash -LiteralPath (Join-Path $root 'release\CleanupSuite.dotm')).Hash
if ((Get-FileHash -LiteralPath $installed).Hash -ne $expected) {
    throw 'Install the matching release template in a disposable Word profile first.'
}
$word = $null
$doc = $null
$owned = $false
try {
    $word = New-Object -ComObject Word.Application
    if ($word.Documents.Count -ne 0) { throw 'Not an isolated Word instance.' }
    $owned = $true
    $word.AutomationSecurity = 2  # Follow the user's normal Word policy.
    $word.Visible = $false
    $doc = $word.Documents.Open($docPath, $false, $true, $false)
    if ($doc.FullName -ne $docPath) { throw 'Unexpected macro host.' }
    foreach ($test in 'RunUnicodeVbaSmokeCheck','RunCleanupTargetDocumentSmokeCheck','RunCapitalizationAlphaSmokeCheck','RunStructuralSafetySmokeCheck') {
        $doc.Activate()
        $result = [string]$word.Run("modAlphaSmokeRunner.$test")
        if ($result -notlike 'PASS|*') { throw "Check failed ($test): $result" }
        Write-Output $result
    }
    $fixture = Join-Path $root 'Testing Files\TTF-16_MetaDataSuite.docx'
    $package = [string]$word.Run('modMetaDataSuite.RunPackageRoundTripSmoke', $fixture)
    Write-Output $package
    if ($package -notlike 'PASS|*') { throw 'Package check failed.' }
    $output = Join-Path ([IO.Path]::GetTempPath()) ([IO.Path]::GetRandomFileName())
    try {
        $word.Run('modMetaDataSuite.RunMetadataDashboardSmokeTest', $fixture, $output, $true, $true)
        $audit = Get-Content -LiteralPath $output -Raw
        if (!$audit.StartsWith("Target: $fixture") -or $audit -notmatch 'PackageParts=[1-9]' -or $audit -notmatch 'Core=[1-9]') {
            throw 'Metadata dashboard returned incomplete results.'
        }
        Write-Output 'PASS|MetaDataSuite|Selected fixture, package properties and investigations.'
    } finally {
        if (Test-Path -LiteralPath $output) { Remove-Item -LiteralPath $output }
    }
    $doc.Activate()
    $structural = [string]$word.Run('modAlphaSmokeRunner.RunStructuralFixtureSmokeCheck')
    if ($structural -notlike 'PASS|*') { throw $structural }
    Write-Output $structural
    $report = [string]$word.Run("modAlphaSmokeRunner.RunAlphaSmokeChecklist", $root)
    Write-Output $report
    if (!$report -or $report.Contains('FAIL|') -or !$report.Contains('20 forms initialized')) {
        throw 'Incomplete or failed Word checklist.'
    }
} finally {
    if ($doc) { $doc.Close(0) }
    if ($owned -and $word.Documents.Count -eq 0) { $word.Quit(0) }
    if ($word) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word) }
}
