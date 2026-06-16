$ErrorActionPreference = "Stop"
. "$PSScriptRoot\common.ps1"

$ProjectRoot = Get-ProjectRoot
Set-Location -LiteralPath $ProjectRoot
$Port = 8501
$Url = "http://127.0.0.1:$Port"

if (Test-PortOpen -Port $Port) {
    Write-Host "Port $Port is already in use. The app may already be running." -ForegroundColor Yellow
    Write-Host "URL: $Url"
    pause
    exit 1
}

$PythonExe = Assert-Venv -ProjectRoot $ProjectRoot
Assert-PythonVersion -PythonExe $PythonExe
Assert-Package -PythonExe $PythonExe -PackageName "Streamlit" -ImportName "streamlit"
Assert-Package -PythonExe $PythonExe -PackageName "python-docx" -ImportName "docx"
Assert-Package -PythonExe $PythonExe -PackageName "Pydantic" -ImportName "pydantic"
Assert-Package -PythonExe $PythonExe -PackageName "lxml" -ImportName "lxml"

Write-Host "Starting local app: $Url" -ForegroundColor Green
Write-Host "Close this window or press Ctrl+C to stop the local service." -ForegroundColor Yellow

Start-Job -ScriptBlock {
    param($TargetPort, $TargetUrl)
    for ($i = 0; $i -lt 30; $i++) {
        $client = New-Object System.Net.Sockets.TcpClient
        try {
            $result = $client.BeginConnect("127.0.0.1", $TargetPort, $null, $null)
            if ($result.AsyncWaitHandle.WaitOne(500, $false)) {
                $client.EndConnect($result)
                Start-Process $TargetUrl
                break
            }
        }
        catch {
        }
        finally {
            $client.Close()
        }
        Start-Sleep -Milliseconds 500
    }
} -ArgumentList $Port, $Url | Out-Null

& $PythonExe -m streamlit run "$ProjectRoot\app.py" --server.address 127.0.0.1 --server.port $Port
