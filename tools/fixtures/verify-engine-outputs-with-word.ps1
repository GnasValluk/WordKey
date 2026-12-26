# Smoke-test the files produced by the WordKey engine in real Microsoft Word (Windows).
#   1. Runs tools/engine/run-fixtures.cs over fixtures/manifest.json into a temp folder
#      (or uses -EngineOutDir when given).
#   2. Opens every engine output and its golden expected .docx hidden, read-only and
#      compares Word statistics (pages, chars, comments, notes, shapes, tables, fields,
#      revisions, equations).
#   3. Writes fixtures/engine-word-report.json (git-ignored).
#
# Usage:
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools/fixtures/verify-engine-outputs-with-word.ps1
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools/fixtures/verify-engine-outputs-with-word.ps1 -EngineOutDir C:\temp\wk_out -KeepOutputs

[CmdletBinding()]
param(
    [string]$EngineOutDir,
    [string]$ReportPath,
    [switch]$KeepOutputs
)

$ErrorActionPreference = 'Stop'
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = (Resolve-Path -LiteralPath (Join-Path $scriptDir '..\..')).Path
$fixturesRoot = Join-Path $repoRoot 'fixtures'
if (-not $ReportPath) { $ReportPath = Join-Path $fixturesRoot 'engine-word-report.json' }
$manifest = Get-Content -LiteralPath (Join-Path $fixturesRoot 'manifest.json') -Raw -Encoding UTF8 | ConvertFrom-Json

$ownsOutDir = $false
if (-not $EngineOutDir) {
    $EngineOutDir = Join-Path ([System.IO.Path]::GetTempPath()) ("wordkey-engine-out-" + [Guid]::NewGuid().ToString('N'))
    $ownsOutDir = $true
    $runner = Join-Path $repoRoot 'tools\engine\run-fixtures.cs'
    Write-Host "Running engine over fixtures -> $EngineOutDir"
    & dotnet run $runner -- --fixtures $fixturesRoot --out $EngineOutDir 2>&1 | Out-Host
    if ($LASTEXITCODE -ne 0) { throw "Engine fixture runner failed with exit code $LASTEXITCODE" }
}
$EngineOutDir = (Resolve-Path -LiteralPath $EngineOutDir).Path

function Get-DocStats {
    param($Document)
    $fields = 0
    try { $fields = $Document.Fields.Count } catch { $fields = -1 }
    $math = 0
    try { $math = $Document.OMaths.Count } catch { $math = -1 }
    [ordered]@{
        pages      = [int]$Document.ComputeStatistics(2)   # wdStatisticPages
        characters = [int]$Document.ComputeStatistics(3)   # wdStatisticCharacters
        paragraphs = [int]$Document.ComputeStatistics(4)   # wdStatisticParagraphs
        comments   = [int]$Document.Comments.Count
        footnotes  = [int]$Document.Footnotes.Count
        endnotes   = [int]$Document.Endnotes.Count
        shapes     = [int]$Document.Shapes.Count
        inline     = [int]$Document.InlineShapes.Count
        tables     = [int]$Document.Tables.Count
        fields     = [int]$fields
        revisions  = [int]$Document.Revisions.Count
        math       = [int]$math
    }
}

function Open-DocStats {
    param($Word, [string]$Path)
    $doc = $null
    try {
        $doc = $Word.Documents.Open($Path, $false, $true, $false)
        $stats = Get-DocStats -Document $doc
        if ($stats.characters -le 0) { throw 'Word reports an empty document' }
        return $stats
    }
    finally {
        if ($doc -ne $null) {
            try { $doc.Close($false) } catch { }
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc)
        }
    }
}

$results = @()
$failed = 0
$word = $null
$wordVersion = $null
try {
    $word = New-Object -ComObject Word.Application
    try { $wordVersion = [string]$word.Version } catch { }
    $word.Visible = $false
    $word.DisplayAlerts = 0
    try { $word.AutomationSecurity = 3 } catch { }

    foreach ($fx in $manifest.fixtures) {
        if ($fx.id -eq '13_already_clean') { continue }
        $stem = [System.IO.Path]::GetFileNameWithoutExtension($fx.file)
        $outputPath = Join-Path (Join-Path $EngineOutDir $fx.id) ($stem + '_Unicode.docx')
        $expectedPath = [System.IO.Path]::GetFullPath((Join-Path $fixturesRoot $fx.expected))
        $entry = [ordered]@{
            id           = $fx.id
            output       = $outputPath
            expected     = $expectedPath
            ok           = $false
            error        = $null
            stats        = $null
            expected_stats = $null
            diff         = $null
        }
        try {
            if (-not (Test-Path -LiteralPath $outputPath)) { throw "Missing engine output: $outputPath" }
            $actual = Open-DocStats -Word $word -Path $outputPath
            $golden = Open-DocStats -Word $word -Path $expectedPath
            $entry.stats = $actual
            $entry.expected_stats = $golden
            $diff = @{}
            foreach ($key in $golden.Keys) {
                if ($actual[$key] -ne $golden[$key]) { $diff[$key] = @($actual[$key], $golden[$key]) }
            }
            if ($diff.Count -gt 0) {
                $entry.diff = $diff
                throw ("Word statistics differ from golden: " + (($diff.Keys | ForEach-Object { "$_=$($diff[$_][0]) vs $($diff[$_][1])" }) -join ', '))
            }
            $entry.ok = $true
        }
        catch {
            $entry.error = $_.Exception.Message
            $failed++
        }
        $results += [pscustomobject]$entry
        $flag = if ($entry.ok) { 'PASS' } else { 'FAIL' }
        if ($entry.ok) {
            $s = $entry.stats
            Write-Host ("{0} {1,-30} pages={2} chars={3} comments={4} footnotes={5} endnotes={6} shapes={7} tables={8} fields={9} revisions={10} math={11}" -f `
                $flag, $fx.id, $s.pages, $s.characters, $s.comments, $s.footnotes, $s.endnotes, $s.shapes, $s.tables, $s.fields, $s.revisions, $s.math)
        }
        else {
            Write-Host ("{0} {1,-30} {2}" -f $flag, $fx.id, $entry.error)
        }
    }
}
finally {
    if ($word -ne $null) {
        try { $word.Quit() } catch { }
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($word)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    if ($ownsOutDir -and -not $KeepOutputs) {
        try { Remove-Item -LiteralPath $EngineOutDir -Recurse -Force -ErrorAction SilentlyContinue } catch { }
    }
}

$report = [ordered]@{
    schema         = 1
    generated_at   = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    script         = 'tools/fixtures/verify-engine-outputs-with-word.ps1'
    word_version   = $wordVersion
    engine_out_dir = $EngineOutDir
    total          = $results.Count
    passed         = @($results | Where-Object { $_.ok }).Count
    failed         = $failed
    results        = $results
}
$report | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $ReportPath -Encoding UTF8
Write-Host ("`n{0}/{1} engine outputs opened cleanly in Microsoft Word and matched golden statistics. Report: {2}" -f $report.passed, $report.total, $ReportPath)
if ($failed -gt 0) { exit 1 }
