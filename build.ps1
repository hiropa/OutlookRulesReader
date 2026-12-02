# Builds, tests and publishes OutlookRulesReader for Windows.
# Requirements: .NET 8 SDK (dotnet --version must report 8.x).
# Usage: .\build.ps1            (build + test + publish to .\dist\)
#        .\build.ps1 -SkipTests (build + publish without tests)

param(
    [switch]$SkipTests
)

$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
if (-not $root) {
    $root = Split-Path -Parent $MyInvocation.MyCommand.Path
}

Write-Host "== OutlookRulesReader build ==" -ForegroundColor Cyan

dotnet --version | ForEach-Object { Write-Host ".NET SDK: $_" }

Write-Host "`n== Restore ==" -ForegroundColor Cyan
dotnet restore (Join-Path $root "csharp\OutlookRules.sln")
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "`n== Build (Release) ==" -ForegroundColor Cyan
dotnet build (Join-Path $root "csharp\OutlookRules.sln") -c Release --no-restore
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

if (-not $SkipTests) {
    Write-Host "`n== Tests ==" -ForegroundColor Cyan
    dotnet test (Join-Path $root "csharp\tests\OutlookRules.Tests\OutlookRules.Tests.csproj") -c Release --no-build
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}

Write-Host "`n== Publish (single file, self-contained, win-x64) ==" -ForegroundColor Cyan
$dist = Join-Path $root "dist"
if (Test-Path $dist) {
    Remove-Item $dist -Recurse -Force
}
dotnet publish (Join-Path $root "csharp\src\OutlookRules.App\OutlookRules.App.csproj") `
    -c Release `
    -r win-x64 `
    --self-contained true `
    -p:PublishSingleFile=true `
    -p:IncludeNativeLibrariesForSelfExtract=true `
    -p:EnableCompressionInSingleFile=true `
    -o $dist
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

$exe = Join-Path $dist "OutlookRulesReader.exe"
if (-not (Test-Path $exe)) {
    Write-Error "Expected $exe was not produced."
    exit 1
}

Write-Host ""
Write-Host "== Done ==" -ForegroundColor Green
Write-Host "Single file exe: $exe"
Write-Host "No installer, no admin rights, no registry entries, no runtime to install."
Write-Host "Portable mode: create an empty file 'portable.flag' next to the exe to store"
Write-Host "settings next to it instead of %APPDATA%\OutlookRulesReader."
