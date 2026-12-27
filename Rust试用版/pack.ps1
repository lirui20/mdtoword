param([switch]$AssembleOnly,[string]$Pandoc,[string]$OutputDirectory="$PSScriptRoot\dist")
$ErrorActionPreference='Stop'
Set-Location -LiteralPath $PSScriptRoot
if(!$AssembleOnly){
 & .\build.ps1
 & .\build.ps1 -Bin portable
}
if(!$Pandoc){$Pandoc=(Get-Command pandoc.exe).Source}
$files=@('target\accept\mdword-rust.exe','target\accept\WebView2Loader.dll',$Pandoc,'vendor\COPYING.rtf','vendor\COPYRIGHT.txt','LICENSE')
$hashes=[ordered]@{}
foreach($f in $files){$hashes[[IO.Path]::GetFileName($f)]=(Get-FileHash -LiteralPath $f -Algorithm SHA256).Hash.ToLowerInvariant()}
[IO.File]::WriteAllText("$PSScriptRoot\target\hashes.json",($hashes|ConvertTo-Json),[Text.UTF8Encoding]::new($false))
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zipPath="$PSScriptRoot\target\payload.zip"
if(Test-Path -LiteralPath $zipPath){Remove-Item -LiteralPath $zipPath}
$zip=[IO.Compression.ZipFile]::Open($zipPath,'Create')
try{
foreach($f in ($files+@('target\hashes.json'))){
 [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip,(Resolve-Path -LiteralPath $f).Path,[IO.Path]::GetFileName($f),[IO.Compression.CompressionLevel]::Optimal)
}
}finally{$zip.Dispose()}
[void][IO.Directory]::CreateDirectory($OutputDirectory)
$out=Join-Path $OutputDirectory 'MDWord-Rust.exe'
$stage=Join-Path $OutputDirectory ('MDWord-Rust-'+[guid]::NewGuid().ToString('N')+'.tmp')
Copy-Item -LiteralPath target\accept\portable.exe -Destination $stage
$stream=[IO.File]::Open($stage,'Append')
try{$source=[IO.File]::OpenRead($zipPath);try{$source.CopyTo($stream)}finally{$source.Dispose()}}finally{$stream.Dispose()}
if(Test-Path -LiteralPath $out){
 $bak=Join-Path $OutputDirectory ('previous-'+[guid]::NewGuid().ToString('N')+'.tmp')
 [IO.File]::Replace($stage,$out,$bak)
 Remove-Item -LiteralPath $bak
}else{[IO.File]::Move($stage,$out)}
Get-Item -LiteralPath $out | Select-Object FullName,Length
Get-FileHash -LiteralPath $out | Format-List Hash