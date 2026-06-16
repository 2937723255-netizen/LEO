function Get-ProjectRoot {
    return (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot "..")).Path
}

function Get-VenvPython {
    param([string]$ProjectRoot)
    return Join-Path $ProjectRoot ".venv\Scripts\python.exe"
}

function Assert-Venv {
    param([string]$ProjectRoot)
    $python = Get-VenvPython -ProjectRoot $ProjectRoot
    if (-not (Test-Path -LiteralPath $python)) {
        Write-Host "Project virtual environment was not found: .venv" -ForegroundColor Red
        Write-Host "Please run install dependencies script first." -ForegroundColor Yellow
        exit 1
    }
    return $python
}

function Test-PortOpen {
    param([int]$Port)
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $result = $client.BeginConnect("127.0.0.1", $Port, $null, $null)
        $success = $result.AsyncWaitHandle.WaitOne(500, $false)
        if ($success) {
            $client.EndConnect($result)
            return $true
        }
        return $false
    }
    catch {
        return $false
    }
    finally {
        $client.Close()
    }
}

function Assert-PythonVersion {
    param([string]$PythonExe)
    $versionText = & $PythonExe -c "import sys; print(f'{sys.version_info.major}.{sys.version_info.minor}.{sys.version_info.micro}'); raise SystemExit(0 if sys.version_info >= (3, 12) else 1)"
    if ($LASTEXITCODE -ne 0) {
        Write-Host "Python version is too old: $versionText. Python 3.12+ is required." -ForegroundColor Red
        exit 1
    }
    Write-Host "Python version: $versionText" -ForegroundColor Green
}

function Assert-Package {
    param(
        [string]$PythonExe,
        [string]$PackageName,
        [string]$ImportName
    )
    & $PythonExe -c "import $ImportName" 2>$null
    if ($LASTEXITCODE -ne 0) {
        Write-Host "Missing dependency: $PackageName" -ForegroundColor Red
        Write-Host "Please run install dependencies script first." -ForegroundColor Yellow
        exit 1
    }
}
