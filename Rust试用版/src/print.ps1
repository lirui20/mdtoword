[Console]::OutputEncoding=[Text.UTF8Encoding]::new($false)
$ErrorActionPreference='Stop'
$word=$null
$doc=$null
try {
 $word=New-Object -ComObject Word.Application
 $word.Visible=$false
 $word.DisplayAlerts=0
 $word.AutomationSecurity=3
 $doc=$word.Documents.Open($env:MDW_IN,$false,$true,$false)
 $doc.ExportAsFixedFormat($env:MDW_OUT,17)
} finally {
 if ($doc) { $doc.Close(0) }
 if ($word) { $word.Quit() }
}