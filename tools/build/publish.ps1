#Requires -Version 5.1
<#
.SYNOPSIS
    Publish WordKey as a self-contained single-file win-x64 app, smoke-test it, and build the release zip.

.DESCRIPTION
    Outputs (under artifacts/, git-ignored):
      artifacts/publish/win-x64/WordKey.exe                  self-contained single-file executable
      artifacts/release/WordKey-v<Version>-win-x64.zip       zip with WordKey.exe + README.txt
      artifacts/release/WordKey-v<Version>-win-x64.zip.sha256

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File tools\build\publish.ps1
#>
[CmdletBinding()]
param(
    [string]$Configuration = 'Release',
    [string]$Runtime = 'win-x64',
    [string]$Version = '1.0.0',
    [switch]$SkipSmokeTest
)

$ErrorActionPreference = 'Stop'
$root = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$project = Join-Path $root 'src\WordKey.App\WordKey.App.csproj'
$readmeTemplate = Join-Path $PSScriptRoot 'README-release.txt'
$publishDir = Join-Path $root "artifacts\publish\$Runtime"
$releaseDir = Join-Path $root 'artifacts\release'
$packageName = "WordKey-v$Version-$Runtime"
$stageDir = Join-Path $releaseDir $packageName
$zipPath = Join-Path $releaseDir "$packageName.zip"
$hashPath = "$zipPath.sha256"

$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'
$env:DOTNET_NOLOGO = '1'

Write-Host "Publishing WordKey v$Version ($Runtime, self-contained single file)..."
if (Test-Path -LiteralPath $publishDir) { Remove-Item -LiteralPath $publishDir -Recurse -Force }
if (Test-Path -LiteralPath $stageDir) { Remove-Item -LiteralPath $stageDir -Recurse -Force }
if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
if (Test-Path -LiteralPath $hashPath) { Remove-Item -LiteralPath $hashPath -Force }

& dotnet publish $project `
    -c $Configuration `
    -r $Runtime `
    --self-contained true `
    -p:PublishSingleFile=true `
    -p:IncludeNativeLibrariesForSelfExtract=true `
    -p:EnableCompressionInSingleFile=true `
    -p:PublishTrimmed=false `
    -p:DebugType=none `
    -p:DebugSymbols=false `
    -p:Version=$Version `
    -p:InformationalVersion=$Version `
    -p:IncludeSourceRevisionInInformationalVersion=false `
    -o $publishDir
if ($LASTEXITCODE -ne 0) { throw "dotnet publish failed with exit code $LASTEXITCODE" }

$exe = Join-Path $publishDir 'WordKey.exe'
if (-not (Test-Path -LiteralPath $exe)) { throw "Published executable not found: $exe" }
$extra = @(Get-ChildItem -LiteralPath $publishDir -File | Where-Object { $_.Name -ne 'WordKey.exe' -and $_.Extension -ne '.pdb' })
if ($extra.Count -gt 0) {
    Write-Host ("Published files besides WordKey.exe: " + (($extra | ForEach-Object { $_.Name }) -join ', '))
}

if (-not $SkipSmokeTest) {
    Write-Host 'Smoke-testing published executable (--smoke-test)...'
    $proc = Start-Process -FilePath $exe -ArgumentList '--smoke-test' -PassThru
    if (-not $proc.WaitForExit(30000)) {
        try { $proc.Kill() } catch { }
        throw 'Published executable did not exit within 30 seconds during smoke test.'
    }
    if ($proc.ExitCode -ne 0) { throw "Published executable smoke test failed: exit code $($proc.ExitCode)" }
    Write-Host 'Smoke test OK (exit 0).'
}

New-Item -ItemType Directory -Path $stageDir -Force | Out-Null
Copy-Item -LiteralPath $exe -Destination (Join-Path $stageDir 'WordKey.exe')
$readme = [System.IO.File]::ReadAllText($readmeTemplate, [System.Text.Encoding]::UTF8).Replace('__VERSION__', "v$Version")
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
[System.IO.File]::WriteAllText((Join-Path $stageDir 'README.txt'), $readme, $utf8Bom)

Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageDir, $zipPath, [System.IO.Compression.CompressionLevel]::Optimal, $false)

$hash = (Get-FileHash -LiteralPath $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
[System.IO.File]::WriteAllText($hashPath, "$hash  $packageName.zip`n", [System.Text.Encoding]::ASCII)

$exeMb = [Math]::Round((Get-Item -LiteralPath $exe).Length / 1MB, 1)
$zipMb = [Math]::Round((Get-Item -LiteralPath $zipPath).Length / 1MB, 1)
Write-Host "Published: $exe ($exeMb MB)"
Write-Host "Package:   $zipPath ($zipMb MB)"
Write-Host "SHA-256:   $hash"
