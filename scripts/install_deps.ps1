$ErrorActionPreference = "Stop"
. "$PSScriptRoot\common.ps1"

$ProjectRoot = Get-ProjectRoot
Set-Location -LiteralPath $ProjectRoot
$PythonExe = Get-VenvPython -ProjectRoot $ProjectRoot

if (-not (Test-Path -LiteralPath $PythonExe)) {
    Write-Host ".venv was not found. Creating a project-local virtual environment." -ForegroundColor Yellow
    $Candidates = @("py", "python")
    $Created = $false
    foreach ($Candidate in $Candidates) {
        $Command = Get-Command $Candidate -ErrorAction SilentlyContinue
        if ($null -ne $Command) {
            if ($Candidate -eq "py") {
                & py -3.12 -m venv ".venv"
            }
            else {
                & python -m venv ".venv"
            }
            if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $PythonExe)) {
                $Created = $true
                break
            }
        }
    }
    if (-not $Created) {
        Write-Host "Could not create .venv. Install Python 3.12 and retry." -ForegroundColor Red
        exit 1
    }
}

Assert-PythonVersion -PythonExe $PythonExe
Write-Host "Installing dependencies declared by pyproject.toml only." -ForegroundColor Green
& $PythonExe -m pip install --upgrade pip
& $PythonExe -m pip install -e '.[dev]'
if ($LASTEXITCODE -ne 0) {
    Write-Host "Dependency installation failed. Check pip output." -ForegroundColor Red
    exit 1
}
Write-Host "Dependencies installed." -ForegroundColor Green
pause
