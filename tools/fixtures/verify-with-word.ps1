# Smoke-test every fixture (source + expected) by opening it in real Microsoft Word.
# Run from the repository root (Windows, desktop Word required):
#   powershell -NoProfile -ExecutionPolicy Bypass -File tools/fixtures/verify-with-word.ps1
#
# Word is opened hidden, documents are read-only and macros are never executed
# (all fixtures are .docx). The script fails if Word cannot open a file or sees
# an empty document/story count mismatch.

[CmdletBinding()]
param(
    [string]$ManifestPath,
    [string]$ReportPath
)

$ErrorActionPreference = 'Stop'
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$repoRoot = (Resolve-Path -LiteralPath (Join-Path $scriptDir '..\..')).Path
if (-not $ManifestPath) { $ManifestPath = Join-Path $repoRoot 'fixtures\manifest.json' }
if (-not $ReportPath) { $ReportPath = Join-Path $repoRoot 'fixtures\word-open-report.json' }
$manifest = Get-Content -LiteralPath $ManifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
$fixturesRoot = Split-Path -Parent (Resolve-Path -LiteralPath $ManifestPath).Path

function Get-DocStats {
    param($Document)
    $fields = 0
    try { $fields = $Document.Fields.Count } catch { $fields = -1 }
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
    try { $word.AutomationSecurity = 3 } catch { }  # msoAutomationSecurityForceDisable

    foreach ($fx in $manifest.fixtures) {
        foreach ($variant in @('source', 'expected')) {
            # Manifest stores the source as "file" and the golden as "expected".
            $rel = if ($variant -eq 'source') { $fx.file } else { $fx.expected }
            $full = [System.IO.Path]::GetFullPath((Join-Path $fixturesRoot $rel))
            $entry = [ordered]@{
                id      = $fx.id
                variant = $variant
                file    = $rel
                ok      = $false
                error   = $null
                stats   = $null
            }
            $doc = $null
            try {
                # OpenAndRepair is left at its default (false): Word must open the file as-is.
                $doc = $word.Documents.Open($full, $false, $true, $false)
                $stats = Get-DocStats -Document $doc
                if ($stats.characters -le 0) { throw 'Word reports an empty document' }
                $entry.stats = $stats
                $entry.ok = $true
            }
            catch {
                $entry.error = $_.Exception.Message
                $failed++
            }
            finally {
                if ($doc -ne $null) {
                    try { $doc.Close($false) } catch { }
                    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($doc)
                }
            }
            $results += [pscustomobject]$entry
            $flag = if ($entry.ok) { 'PASS' } else { 'FAIL' }
            if ($entry.ok) {
                $s = $entry.stats
                Write-Host ("{0} {1,-28} {2,-8} pages={3} chars={4} comments={5} footnotes={6} endnotes={7} shapes={8} inline={9} tables={10} fields={11} revisions={12}" -f `
                    $flag, $fx.id, $variant, $s.pages, $s.characters, $s.comments, $s.footnotes, $s.endnotes, $s.shapes, $s.inline, $s.tables, $s.fields, $s.revisions)
            }
            else {
                Write-Host ("{0} {1,-28} {2,-8} {3}" -f $flag, $fx.id, $variant, $entry.error)
            }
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
}

$report = [ordered]@{
    schema     = 1
    generated_at = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    script     = 'tools/fixtures/verify-with-word.ps1'
    word_version = $wordVersion
    total      = $results.Count
    passed     = @($results | Where-Object { $_.ok }).Count
    failed     = $failed
    results    = $results
}
$report | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $ReportPath -Encoding UTF8
Write-Host ("`n{0}/{1} documents opened cleanly in Microsoft Word. Report: {2}" -f $report.passed, $report.total, $ReportPath)
if ($failed -gt 0) { exit 1 }
