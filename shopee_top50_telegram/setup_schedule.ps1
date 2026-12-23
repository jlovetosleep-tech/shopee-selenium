param(
    [string]$PythonExe,
    [string]$TaskName = "Shopee Popular Top 50 Every 2 Hours"
)

$ErrorActionPreference = 'Stop'
$collectorPath = Join-Path $PSScriptRoot 'shopee_top50.py'
if (-not (Test-Path -LiteralPath $collectorPath -PathType Leaf)) {
    throw 'Extract the ZIP first. Keep setup_schedule.ps1 and shopee_top50.py in the same folder.'
}

if (-not $PythonExe) {
    $pythonCommand = Get-Command python.exe -ErrorAction SilentlyContinue
    if ($pythonCommand) {
        $PythonExe = $pythonCommand.Source
    } else {
        $launcher = Get-Command py.exe -ErrorAction SilentlyContinue
        if (-not $launcher) {
            throw 'Python was not found. Pass -PythonExe with the full path to the Python used for this collector.'
        }
        $PythonExe = & $launcher.Source -3 -c 'import sys; print(sys.executable)'
        if ($LASTEXITCODE -ne 0) { throw 'Python launcher could not find Python 3.' }
    }
}
if (-not (Test-Path -LiteralPath $PythonExe -PathType Leaf)) {
    throw 'Python executable was not found. Supply its full path using -PythonExe.'
}
$PythonExe = (Resolve-Path -LiteralPath $PythonExe).ProviderPath

& $PythonExe -c 'import selenium, openpyxl, bs4'
if ($LASTEXITCODE -ne 0) {
    throw 'Use the same Python that already runs the collector, or install selenium openpyxl beautifulsoup4 in that Python.'
}

$arguments = '-X utf8 -u "' + $collectorPath + '" --scheduled'
$action = New-ScheduledTaskAction -Execute $PythonExe -Argument $arguments -WorkingDirectory $PSScriptRoot
$firstRun = (Get-Date).AddMinutes(1)
$trigger = New-ScheduledTaskTrigger -Once -At $firstRun -RepetitionInterval (New-TimeSpan -Hours 2)
$currentUser = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$principal = New-ScheduledTaskPrincipal -UserId $currentUser -LogonType Interactive -RunLevel Limited
$settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero)
$task = New-ScheduledTask -Action $action -Trigger $trigger -Principal $principal -Settings $settings
Register-ScheduledTask -TaskName $TaskName -InputObject $task -Force | Out-Null

Write-Output "Task registered: $TaskName"
Write-Output "First run (Windows local time): $firstRun"
Write-Output 'Repeats every 2 hours while this Windows user is signed in and the PC is awake.'
