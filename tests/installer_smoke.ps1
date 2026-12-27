# CI: install, reinstall over a running copy, then uninstall.
$ErrorActionPreference = "Stop"
$app = "$env:LOCALAPPDATA\Programs\PDF Studio"
function Setup($n) {
  $p = Start-Process .\PDFStudio-Setup.exe -ArgumentList "/VERYSILENT /SUPPRESSMSGBOXES /NORESTART /LOG=setup$n.log" -PassThru
  if (-not $p.WaitForExit(240000)) { throw "setup $n timed out" }
  if ($p.ExitCode) { Get-Content "setup$n.log" -Tail 30; throw "setup $n exit $($p.ExitCode)" }
}
Setup 1
if (-not (Test-Path "$app\PDFStudio.exe")) { throw "not installed" }
$cmd = (Get-Item "HKCU:\Software\Classes\PDFStudio.pdf\shell\open\command").GetValue("")
if ($cmd -notlike "*$app*") { throw "registration points elsewhere: $cmd" }
$running = Start-Process "$app\PDFStudio.exe" -ArgumentList "--background" -PassThru
Start-Sleep 8
if ($running.HasExited) { throw "app did not stay running" }
Setup 2
if (-not $running.WaitForExit(5000)) { throw "old copy was not closed" }
if (-not (Test-Path "$app\PDFStudio.exe")) { throw "missing after update" }
Get-Process PDFStudio -ErrorAction SilentlyContinue | Stop-Process -Force
$u = Start-Process "$app\unins000.exe" -ArgumentList "/VERYSILENT /SUPPRESSMSGBOXES /NORESTART" -PassThru -Wait
Start-Sleep 10
if (Test-Path "$app\PDFStudio.exe") { throw "uninstall left the app" }
Write-Host "INSTALLER-OK"
