# Start the tool on a PC without Python: PATH has only Windows itself, then the browser
# edition must start, answer health and a screen, and stop. ASCII only (Windows PowerShell 5.1).
param([Parameter(Mandatory = $true)][string]$Exe)
$ErrorActionPreference = 'Stop'
$Exe = (Resolve-Path $Exe).Path
$env:PATH = "$env:SystemRoot\System32;$env:SystemRoot;$env:SystemRoot\System32\WindowsPowerShell\v1.0"
# py.exe (the launcher) lives in the Windows folder on the runner; the tool never calls it
foreach ($n in 'python', 'python3', 'pythonw') {
    if (Get-Command $n -ErrorAction SilentlyContinue) { Write-Host "FAILED: $n is still on PATH"; exit 1 }
}
Remove-Item Env:PYTHONHOME -ErrorAction SilentlyContinue
Remove-Item Env:PYTHONPATH -ErrorAction SilentlyContinue
$data = Join-Path $env:RUNNER_TEMP ('aim_nopy_' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Force $data | Out-Null
$env:INSPECTION_TOOL_DATA_DIR = $data
$env:AIM_TOOL_NO_DIALOG = '1'
$psi = New-Object System.Diagnostics.ProcessStartInfo
$psi.FileName = $Exe
$psi.Arguments = '--browser --no-browser --launcher-protocol 1'
$psi.UseShellExecute = $false
$psi.RedirectStandardOutput = $true
$psi.StandardOutputEncoding = New-Object System.Text.UTF8Encoding($false)
$psi.CreateNoWindow = $true
$p = [System.Diagnostics.Process]::Start($psi)
$line = $p.StandardOutput.ReadLine()
Write-Host "first line: $line"
$ev = $line | ConvertFrom-Json
if ($ev.event -ne 'ready') { Write-Host 'FAILED: no ready event'; exit 1 }
$h = Invoke-RestMethod -Uri ($ev.url + 'api/health') -TimeoutSec 20
if ($h.app_id -ne 'nlm.aim-inspection' -or -not $h.ready) { Write-Host 'FAILED: health'; exit 1 }
$page = Invoke-WebRequest -Uri ($ev.url + 'lots') -UseBasicParsing -TimeoutSec 20
if ($page.StatusCode -ne 200 -or $page.Content -notmatch 'app.js') { Write-Host 'FAILED: screen'; exit 1 }
foreach ($f in 'inspection.db', 'settings.json') {
    if ($f -eq 'inspection.db' -and -not (Test-Path (Join-Path $data $f))) { Write-Host "FAILED: $f was not made"; exit 1 }
}
& $Exe --stop | Out-Host
if ($LASTEXITCODE -ne 0) { Write-Host "FAILED: --stop exit $LASTEXITCODE"; exit 1 }
if (-not $p.WaitForExit(20000)) { Write-Host 'FAILED: did not exit'; exit 1 }
Write-Host 'no-python probe: all passed'
exit 0
