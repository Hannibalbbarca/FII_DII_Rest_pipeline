param(
    [int]$Lookback = 10,
    [switch]$Offline,
    [switch]$SkipFetch
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot
$Python = Join-Path $RepoRoot ".venv\Scripts\python.exe"

if (-not (Test-Path -LiteralPath $Python)) {
    throw "Run scripts\setup.ps1 first."
}

$Arguments = @(
    (Join-Path $RepoRoot "src\fii_dii_pipeline.py"),
    "daily",
    "--lookback", $Lookback,
    "--baseline", (Join-Path $RepoRoot "data\baseline\historical_daily.csv"),
    "--data-dir", (Join-Path $RepoRoot "data\runtime"),
    "--output-dir", (Join-Path $RepoRoot "outputs")
)
if ($Offline) { $Arguments += "--offline" }
if ($SkipFetch) { $Arguments += "--skip-fetch" }

& $Python @Arguments
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
