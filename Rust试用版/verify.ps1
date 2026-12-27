param([string]$Executable = "$PSScriptRoot\dist\MDWord-Rust.exe")
$ErrorActionPreference = 'Stop'
$run = Join-Path $PSScriptRoot ('target\validation-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($run)
$exe = Join-Path $run 'MDWord-Rust.exe'
Copy-Item -LiteralPath $Executable -Destination $exe
$proc = Start-Process -FilePath $exe -ArgumentList '--verify' -WindowStyle Hidden -PassThru
if (-not $proc.WaitForExit(180000)) {throw "Time limit exceeded. Check process $($proc.Id)."}
if ($proc.ExitCode -ne 0) {
 if (Test-Path -LiteralPath "$run\error.log") {Get-Content -LiteralPath "$run\error.log" -Encoding UTF8}
 throw "Verification failed with exit code $($proc.ExitCode)"
}
$json=Get-Content -LiteralPath "$run\verify.json" -Encoding UTF8 -Raw | ConvertFrom-Json
if ($json.error) {throw $json.error}
if (-not $json.passed) {throw "No verification results"}
$report = Join-Path $PSScriptRoot 'tests'
Copy-Item -LiteralPath "$run\verify.json","$run\validation.docx" -Destination $report -Force
Remove-Item -LiteralPath $exe,"$run\verify.json","$run\validation.docx"
# Remove only this test run's private data, never the installed app's profile.
$base = (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot 'target')).Path
$exact = (Resolve-Path -LiteralPath $run).Path
if ((Split-Path -Parent $exact) -ne $base -or (Split-Path -Leaf $exact) -notmatch '^validation-[a-f0-9]{32}$') { throw "Unexpected test path" }
$cache = Join-Path $exact 'MDWordRust-Data'
if (Test-Path -LiteralPath $cache) {
 if ((Resolve-Path -LiteralPath $cache).Path -ne $cache -or (Get-Item -LiteralPath $cache).LinkType) {throw "Unexpected cache link"}
 for($i=0;$i -lt 6 -and (Test-Path -LiteralPath $cache);$i++){
  Start-Sleep -Milliseconds 450
  Remove-Item -LiteralPath $cache -Recurse -Force -ErrorAction SilentlyContinue
 }
}
if (-not (Get-ChildItem -LiteralPath $exact -Force)) {Remove-Item -LiteralPath $exact}
Write-Output "Passed: $($json.passed.Count)   Failed: $($json.failed.Count)"
$json.passed
foreach ($f in $json.failed) {Write-Warning ($f[0]+' '+$f[1])}
foreach ($s in $json.warnings) {Write-Warning $s}
if ($json.failed.Count) {throw "See tests\verify.json for details."}