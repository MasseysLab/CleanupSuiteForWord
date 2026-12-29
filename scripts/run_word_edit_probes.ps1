# Run on a test desktop with project access already allowed. No Office policy changes.
Set-Location -LiteralPath (Split-Path -Parent $PSScriptRoot)
$null = New-Item -ItemType Directory -Force -Path build
$ErrorActionPreference='Stop'
if (Get-Process WINWORD -ErrorAction SilentlyContinue) {throw 'Word open'}
$dir=New-Item -ItemType Directory -Path ('build\edit-check-'+[guid]::NewGuid())
$target=Join-Path $dir.FullName 'probe.docm'
Copy-Item -LiteralPath CleanupSuite.docm -Destination $target
$word=New-Object -ComObject Word.Application
try{
 $word.AutomationSecurity=2
 $word.Visible=$false
 $doc=$word.Documents.Open($target,$false,$false,$false)
 $mod=$doc.VBProject.VBComponents.Add(1)
 $mod.Name="modWordEditProbes"
 $mod.CodeModule.AddFromString([IO.File]::ReadAllText((Resolve-Path 'tests/WordEditProbes.bas')))
 $out=$word.Run('modWordEditProbes.RunEditProbes',$dir.FullName)
 Write-Output $out
 if(!$out -or $out.Contains('FAIL') -or ([regex]::Matches($out,'PASS\|')).Count -ne 16) {throw 'Edit probes failed'}
}finally{
 if($doc){$doc.Close(0)}
 if($word.Documents.Count -eq 0){$word.Quit(0)}
}
