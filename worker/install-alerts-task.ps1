<#
  Installs the PO Tracker email alert sender on this PC and runs it every hour.

  Run from the worker folder (PowerShell):
    powershell -ExecutionPolicy Bypass -File .\install-alerts-task.ps1

  First run: copies the sender to a permanent folder, creates local.env there and opens it in
  Notepad. Fill it in, save, and run this script again: it sends a test run and creates the task.
  Run it again after app updates to copy the new version.
#>
param(
  [string]$InstallDir = (Join-Path $env:LOCALAPPDATA 'POTrackerAlerts'),
  [string]$TaskName = 'PO Tracker email alerts',
  # Copy and check only; do not create the scheduled task.
  [switch]$NoTask
)
$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot

$node = (Get-Command node -ErrorAction SilentlyContinue).Source
if (-not $node) { throw 'Node.js is not installed. Install the LTS version from https://nodejs.org and run this again.' }

# 1. Build the sender if needed.
$bundle = Join-Path $here 'dist\index.js'
if (-not (Test-Path $bundle)) {
  Write-Host 'Building the sender...'
  Push-Location $here
  try { & npx.cmd --yes wrangler@4 deploy --dry-run --outdir dist | Out-Null } finally { Pop-Location }
  if (-not (Test-Path $bundle)) { throw 'Build failed: dist\index.js was not created.' }
}

# 2. Copy to the permanent folder (the project folder may move or be deleted).
New-Item -ItemType Directory -Force (Join-Path $InstallDir 'dist') | Out-Null
Copy-Item $bundle (Join-Path $InstallDir 'dist\index.js') -Force
Copy-Item (Join-Path $here 'local.mjs') (Join-Path $InstallDir 'local.mjs') -Force
Write-Host "Sender installed in $InstallDir"

# 3. Settings.
$envFile = Join-Path $InstallDir 'local.env'
if (-not (Test-Path $envFile)) {
  Copy-Item (Join-Path $here 'local.env.example') $envFile
  Write-Host ''
  Write-Host "Fill in $envFile (opening it in Notepad), save it, then run this script again." -ForegroundColor Yellow
  if (-not $NoTask) { Start-Process notepad.exe $envFile }
  exit 0
}
if ((Get-Content $envFile -Raw) -match '=\s*REPLACE') {
  Write-Host "Some settings in $envFile still say REPLACE. Fill them in and run this script again." -ForegroundColor Yellow
  if (-not $NoTask) { Start-Process notepad.exe $envFile }
  exit 1
}

# 4. Test run (sends only alerts that are due now, or marked "send now").
Write-Host 'Test run...'
& $node (Join-Path $InstallDir 'local.mjs')
if ($LASTEXITCODE -ne 0) { throw 'The test run failed (see the message above). Fix local.env or the Entra permissions and run this again.' }
if ($NoTask) { Write-Host 'Skipped creating the scheduled task (-NoTask).'; exit 0 }

# 5. Hourly task at :05, catching up after sleep or restart. Output goes to alerts.log.
$log = Join-Path $InstallDir 'alerts.log'
$cmd = "`"$node`" `"$(Join-Path $InstallDir 'local.mjs')`" >> `"$log`" 2>&1"
$action = New-ScheduledTaskAction -Execute 'cmd.exe' -Argument "/c $cmd" -WorkingDirectory $InstallDir
$start = (Get-Date).Date.AddHours((Get-Date).Hour + 1).AddMinutes(5)
$trigger = New-ScheduledTaskTrigger -Once -At $start -RepetitionInterval (New-TimeSpan -Hours 1)
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -WakeToRun -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 30) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings -Description 'Sends PO Tracker email alerts that are due (checks every hour).' -Force | Out-Null

Write-Host ''
Write-Host "Done. '$TaskName' runs every hour (next: $start)." -ForegroundColor Green
Write-Host "Log: $log"
Write-Host 'It runs while you are signed in to Windows. To run it even when signed out, open Task Scheduler,'
Write-Host "open '$TaskName', and choose 'Run whether user is logged on or not'."
