$ErrorActionPreference = "Stop"
. "$PSScriptRoot\common.ps1"

$ProjectRoot = Get-ProjectRoot
Set-Location -LiteralPath $ProjectRoot
Write-Host "Project root: $ProjectRoot"

$PythonExe = Assert-Venv -ProjectRoot $ProjectRoot
Assert-PythonVersion -PythonExe $PythonExe

Assert-Package -PythonExe $PythonExe -PackageName "Streamlit" -ImportName "streamlit"
Assert-Package -PythonExe $PythonExe -PackageName "python-docx" -ImportName "docx"
Assert-Package -PythonExe $PythonExe -PackageName "lxml" -ImportName "lxml"
Assert-Package -PythonExe $PythonExe -PackageName "Pydantic" -ImportName "pydantic"
Assert-Package -PythonExe $PythonExe -PackageName "pytest" -ImportName "pytest"
Assert-Package -PythonExe $PythonExe -PackageName "ruff" -ImportName "ruff"
Assert-Package -PythonExe $PythonExe -PackageName "mypy" -ImportName "mypy"

if (Test-PortOpen -Port 8501) {
    Write-Host "Port 8501: in use" -ForegroundColor Yellow
}
else {
    Write-Host "Port 8501: available" -ForegroundColor Green
}

Write-Host "Environment check passed." -ForegroundColor Green
pause
