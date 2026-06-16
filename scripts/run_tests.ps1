$ErrorActionPreference = "Stop"
. "$PSScriptRoot\common.ps1"

$ProjectRoot = Get-ProjectRoot
Set-Location -LiteralPath $ProjectRoot
$PythonExe = Assert-Venv -ProjectRoot $ProjectRoot
Assert-PythonVersion -PythonExe $PythonExe

Write-Host "Running pytest..." -ForegroundColor Green
& $PythonExe -m pytest -v
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "Running ruff..." -ForegroundColor Green
& $PythonExe -m ruff check .
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "Running mypy..." -ForegroundColor Green
& $PythonExe -m mypy .
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }

Write-Host "All tests and static checks passed." -ForegroundColor Green
pause
