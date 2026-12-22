# Opens a macro file in a separate Word, saves it as a new file, and prints the user name that Word knows.
param([Parameter(Mandatory)][string]$From, [Parameter(Mandatory)][string]$To)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue).Id
$word = New-Object -ComObject Word.Application
$mine = @(Get-Process WINWORD | Where-Object Id -notin $before)
if ($mine.Count -ne 1 -or $word.Documents.Count) { throw 'Could not tell which Word is new. Do not run this together with the tests.' }
try {
    $word.DisplayAlerts = 0
    $document = $word.Documents.Open($From, $false, $false, $false)
    $document.Saved = $false
    $document.SaveAs2($To, 15) # macro template
    $document.Close(0)
    $word.UserName
} finally { $word.Quit(0) }
