#Requires -Version 5.1
<#
.SYNOPSIS
    Generate legacy Word 97-2003 (.doc) fixtures from selected source .docx fixtures using Word COM.

.DESCRIPTION
    Requires Windows and Microsoft Word. Delegates to the small .NET tool in
    tools/fixtures/make_doc_fixtures (late-bound Word COM, hidden/read-only). For every id it
    opens fixtures/source/<id>.docx read-only and saves fixtures/legacy-doc/<id>.doc
    (wdFormatDocument97). The generated .doc files are committed so tests do not regenerate them.

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tools\fixtures\make_doc_fixtures.ps1
#>
[CmdletBinding()]
param(
    [string[]]$Ids = @('01_tcvn3_vntime', '05_unicode_nfd', '12_english_in_legacy_fonts')
)

$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$project = Join-Path $root 'tools\fixtures\make_doc_fixtures\MakeDocFixtures.csproj'
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:DOTNET_NOLOGO = '1'
Push-Location $root
try {
    & dotnet run --project $project -- @Ids
    if ($LASTEXITCODE -ne 0) { throw "make_doc_fixtures failed with exit code $LASTEXITCODE" }
}
finally {
    Pop-Location
}
