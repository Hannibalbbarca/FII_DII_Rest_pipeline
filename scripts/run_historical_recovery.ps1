param(
    [Parameter(Mandatory = $true)][string]$Start,
    [Parameter(Mandatory = $true)][string]$End
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot
$Python = Join-Path $RepoRoot ".venv\Scripts\python.exe"

if (-not (Test-Path -LiteralPath $Python)) {
    throw "Run scripts\setup.ps1 first."
}

& $Python (Join-Path $RepoRoot "src\rebuild_history.py") --start $Start --end $End
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
