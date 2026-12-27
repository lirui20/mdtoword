param([string]$Bin='mdword-rust',[switch]$Test)
$ErrorActionPreference='Stop'
Set-Location -LiteralPath $PSScriptRoot
$env:Path="$HOME\.rustup\toolchains\stable-x86_64-pc-windows-gnu\bin;"+$env:Path
$env:CARGO_BUILD_JOBS=6
$env:CARGO_TARGET_DIR=Join-Path $env:TEMP "mdword-rust-cargo"
$dst=Join-Path $PSScriptRoot 'target\release'
[void][IO.Directory]::CreateDirectory($dst)
if($Test){cargo test --release --locked --bin $Bin} else {cargo build --locked --release --bin $Bin}
if($LASTEXITCODE -ne 0){throw 'Rust build failed'}
if(-not $Test){
 Copy-Item -LiteralPath "$env:CARGO_TARGET_DIR\release\$Bin.exe" -Destination $dst -Force
 Copy-Item -LiteralPath "$env:CARGO_TARGET_DIR\release\WebView2Loader.dll" -Destination $dst -Force
}