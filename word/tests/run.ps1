# Runs the tests in a separate Word. A Word that is already open is not touched.
# Usage: pwsh tests/run.ps1 [-Only <part of a test name>]
param([string]$Only = '', [int]$TimeoutSeconds = 45)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$env:PYTHONDONTWRITEBYTECODE = '1'
$root = Split-Path $PSScriptRoot
if (-not $Only) {
    # Each test file gets its own Word, at the same time.
    $files = (Get-ChildItem $PSScriptRoot -Filter '*Tests.bas').BaseName
    $script = $PSCommandPath
    $runs = $files | ForEach-Object -Parallel {
        $lines = pwsh -NoProfile -File $using:script -Only "$_." -TimeoutSeconds $using:TimeoutSeconds
        [pscustomobject]@{ Lines = $lines; Failed = $LASTEXITCODE }
    }
    $runs.Lines
    exit [int](@($runs | Where-Object Failed).Count -gt 0)
}
# Each run has its own file, so two runs can work at the same time.
$target = Join-Path $root "dist/tests-$PID.dotm"
$null = python (Join-Path $root 'build.py') $target --tests
if ($LASTEXITCODE) { exit 1 }
$names = @(python -c "import sys; sys.path.insert(0, sys.argv[1]); import build; print(*build.test_names(), sep=chr(10))" $root) -like "*$Only*"

$mutex = [Threading.Mutex]::new($false, 'cbs-start-word')
$null = $mutex.WaitOne()
try {
    $before = @(Get-Process WINWORD -ErrorAction SilentlyContinue).Id
    $word = New-Object -ComObject Word.Application
    $mine = @(Get-Process WINWORD | Where-Object Id -notin $before)
} finally { $mutex.ReleaseMutex() }
if ($mine.Count -ne 1 -or $word.Documents.Count) { throw 'Could not start a separate Word.' }
$wordId = $mine[0].Id
# A macro that does not compile opens a dialog and waits for ever.
$guard = Start-ThreadJob {
    Add-Type -Path (Join-Path $using:PSScriptRoot 'dialogs.cs')
    $end = (Get-Date).AddSeconds($using:TimeoutSeconds)
    do { Start-Sleep -Milliseconds 500; $text = [Dialogs]::TextOf($using:wordId) } until ($text -or (Get-Date) -gt $end)
    if ($text) { "Word shows: $text" } else { "Stopped after $using:TimeoutSeconds seconds" }
    Stop-Process -Id $using:wordId -Force
}
$failed = 0
$name = 'start'
try {
    $word.DisplayAlerts = 0
    $null = $word.AddIns.Add($target, $true)
    $folder = Join-Path $PSScriptRoot 'fixtures'
    foreach ($name in $names) {
        $result = [string]$word.Run('TestList.RunTest', [ref]$name, [ref]$folder)
        if ($result -eq 'ok') { "ok   $name" } else { $failed++; "FAIL $name - $($result -replace '^FAIL ')" }
    }
} catch {
    $failed++
    "FAIL $name - $($_.Exception.Message) $(Receive-Job $guard)"
} finally {
    Stop-Job $guard
    try {
        # Word remembers add-ins that were loaded by hand.
        foreach ($addIn in @($word.AddIns)) { if ($addIn.Name -like 'tests-*.dotm') { $addIn.Delete() } }
        $word.Quit(0)
    } catch { 'Word was stopped.' }
    Start-Sleep -Milliseconds 300
    Remove-Item $target -ErrorAction SilentlyContinue
}
"$($names.Count) tests, $failed failed"
exit [int]($failed -gt 0)
