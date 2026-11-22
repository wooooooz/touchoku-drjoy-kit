# Register-TouchokuTasks.ps1  20261122
# Register (or remove) the two scheduled tasks of the duty-roster tools on the administrator's PC:
#   Touchoku_DTX14_sync   every day at -At (default 15:00): tools\dtx14_daily_sync.py
#                         (swap records -> DTX14 -> public PDF; also makes next months' folders)
#   Touchoku_kotai_quick  every 10 minutes: tools\kotai_record.py --quick
#                         (puts new swap requests on the record at once, watches that the daily run ran,
#                          and places public PDFs that were open at the daily run)
# Both run as the current user, only while that user is logged on (Excel is driven through COM and needs
# the user's desktop session). pythonw.exe is used so that no console window appears. No elevation needed.
#
#   pwsh -File tools\Register-TouchokuTasks.ps1                      register (daily run at 15:00)
#   pwsh -File tools\Register-TouchokuTasks.ps1 -At 16:00            another time (also change quiet_from / quiet_to in data\site.json)
#   pwsh -File tools\Register-TouchokuTasks.ps1 -Python C:\Python312\pythonw.exe
#   pwsh -File tools\Register-TouchokuTasks.ps1 -Unregister
#Requires -Version 7

param(
    [string]$At = '15:00',
    [string]$Python = '',
    [string]$TaskPath = '\Touchoku\',
    [switch]$Unregister
)

$ErrorActionPreference = 'Stop'
$kit = Split-Path $PSScriptRoot -Parent
$names = 'Touchoku_DTX14_sync', 'Touchoku_kotai_quick'

if ($Unregister) {
    foreach ($n in $names) {
        Unregister-ScheduledTask -TaskName $n -TaskPath $TaskPath -Confirm:$false -ErrorAction SilentlyContinue
        Write-Host "removed: $TaskPath$n"
    }
    exit 0
}

if (-not $Python) {
    $py = (Get-Command pythonw.exe -ErrorAction SilentlyContinue).Source
    if (-not $py) { $py = (Get-Command python.exe -ErrorAction SilentlyContinue).Source }
    if (-not $py) { throw 'Python was not found. Pass -Python <path to pythonw.exe>.' }
    if ($py -like '*\python.exe') {
        $w = Join-Path (Split-Path $py) 'pythonw.exe'
        if (Test-Path $w) { $py = $w }
    }
    $Python = $py
}

$user = [Security.Principal.WindowsIdentity]::GetCurrent().Name
$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive -RunLevel Limited

# daily run: 3 hours at most (a stuck Excel must not block the next day's run)
$daily = New-ScheduledTaskAction -Execute $Python -Argument '-X utf8 -W ignore tools\dtx14_daily_sync.py' -WorkingDirectory $kit
$dailyTrigger = New-ScheduledTaskTrigger -Daily -At $At
$dailySettings = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 3) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName $names[0] -TaskPath $TaskPath -Action $daily -Trigger $dailyTrigger -Principal $principal `
    -Settings $dailySettings -Description "当直勤務表: 毎日 $At の反映（tools\dtx14_daily_sync.py）" -Force | Out-Null
Write-Host "registered: $TaskPath$($names[0])  daily $At  ($Python)"

# every 10 minutes: 9 minutes at most
$quick = New-ScheduledTaskAction -Execute $Python -Argument '-X utf8 -W ignore tools\kotai_record.py --quick' -WorkingDirectory $kit
$quickTrigger = New-ScheduledTaskTrigger -Once -At (Get-Date).Date -RepetitionInterval (New-TimeSpan -Minutes 10)
$quickSettings = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 9) -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName $names[1] -TaskPath $TaskPath -Action $quick -Trigger $quickTrigger -Principal $principal `
    -Settings $quickSettings -Description '当直勤務表: 10分おきの回（tools\kotai_record.py --quick）' -Force | Out-Null
Write-Host "registered: $TaskPath$($names[1])  every 10 minutes"
