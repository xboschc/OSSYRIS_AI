# Makes sure the OSSYRIS parameters questionnaire is running (hidden) at http://localhost:8501
#  -Project <KTB folder>: project whose workbook the next questionnaire window opens
#   (written to current_project.txt; one shared server serves all projects);
#  - a healthy server for THIS app is reused;
#  - an old/stale questionnaire server (e.g. started before files were moved) is replaced;
#  - "Close questionnaire" in the app's left pane stops it when no other window uses it.
param([string] $Project)
$here = $PSScriptRoot
if ($Project) {
    $Project = (Resolve-Path -LiteralPath $Project).Path
    [IO.File]::WriteAllText((Join-Path $here 'current_project.txt'), $Project)   # no BOM
}
$app  = Join-Path $here 'OSSYRIS_parameters_app.py'
$py   = Join-Path $env:LOCALAPPDATA 'miniconda3\python.exe'
$url  = 'http://localhost:8501'
$log  = Join-Path $env:TEMP 'OSSYRIS_parameters_server.log'

function Test-Up {
    # direct request, bypassing any system proxy (Invoke-WebRequest may route localhost via a proxy)
    try {
        # 127.0.0.1, not 'localhost': .NET may try IPv6 (::1) first, where the server does not listen
        $req = [System.Net.HttpWebRequest]::Create("http://127.0.0.1:8501/_stcore/health")
        $req.Proxy = $null
        $req.Timeout = 2000
        $res = $req.GetResponse()
        $ok = [int]$res.StatusCode -eq 200
        $res.Close()
        $ok
    } catch { $false }
}

$conn = Get-NetTCPConnection -LocalPort 8501 -State Listen -ErrorAction SilentlyContinue | Select-Object -First 1
if ($conn) {
    $p = Get-CimInstance Win32_Process -Filter "ProcessId=$($conn.OwningProcess)"
    if ($p.CommandLine -like "*$app*" -and (Test-Up)) {
        Write-Host "Questionnaire already running at $url"
        exit 0
    }
    if ($p.CommandLine -match 'streamlit') {
        Stop-Process -Id $p.ProcessId -Force
        Start-Sleep -Milliseconds 800
        Write-Host "Stopped old questionnaire server (PID $($p.ProcessId))"
    } else {
        Write-Host "Port 8501 is used by another program ($($p.Name)); questionnaire not started."
        exit 1
    }
}

Start-Process -FilePath $py -WorkingDirectory $here -WindowStyle Hidden `
    -ArgumentList '-m', 'streamlit', 'run', "`"$app`"" `
    -RedirectStandardOutput $log -RedirectStandardError "$log.err"

for ($i = 0; $i -lt 60; $i++) {
    if (Test-Up) { Write-Host "Questionnaire running at $url"; exit 0 }
    Start-Sleep -Milliseconds 500
}
Write-Host "The questionnaire server did not start; see $log and $log.err"
exit 1
