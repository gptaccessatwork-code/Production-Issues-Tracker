[CmdletBinding()]
param([string]$BackupTime = '07:00', [switch]$RunWhenLoggedOff)
$ErrorActionPreference = 'Stop'
$TaskRoot = $PSScriptRoot
$ServerExe = Join-Path $TaskRoot 'PIT Server.exe'
$BackupExe = Join-Path $TaskRoot 'PIT Backup.exe'
if (!(Test-Path -LiteralPath $ServerExe) -or !(Test-Path -LiteralPath $BackupExe)) { throw 'Run this script from the extracted PIT distribution folder.' }
$TaskUser = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
$ServerAction = New-ScheduledTaskAction -Execute $ServerExe -WorkingDirectory $TaskRoot
$BackupAction = New-ScheduledTaskAction -Execute $BackupExe -WorkingDirectory $TaskRoot
$ServerSettings = New-ScheduledTaskSettingsSet -StartWhenAvailable -RestartCount 999 -RestartInterval (New-TimeSpan -Minutes 1) -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
$BackupSettings = New-ScheduledTaskSettingsSet -StartWhenAvailable -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 10) -ExecutionTimeLimit (New-TimeSpan -Hours 1) -MultipleInstances IgnoreNew -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
$BackupTrigger = New-ScheduledTaskTrigger -Daily -At $BackupTime
if ($RunWhenLoggedOff) {
    $Credential = Get-Credential -UserName $TaskUser -Message 'Windows account password for unattended PIT tasks (not the PIT admin password).'
    if (!$Credential) { throw 'Task installation cancelled.' }
    $ServerTrigger = New-ScheduledTaskTrigger -AtStartup
    $WindowsPassword = $Credential.GetNetworkCredential().Password
    try {
        Register-ScheduledTask -TaskName 'PIT Server' -Action $ServerAction -Trigger $ServerTrigger -Settings $ServerSettings -User $Credential.UserName -Password $WindowsPassword -Force | Out-Null
        Register-ScheduledTask -TaskName 'PIT Daily Backup' -Action $BackupAction -Trigger $BackupTrigger -Settings $BackupSettings -User $Credential.UserName -Password $WindowsPassword -Force | Out-Null
    } finally { $WindowsPassword = $null; $Credential = $null }
} else {
    $Principal = New-ScheduledTaskPrincipal -UserId $TaskUser -LogonType Interactive -RunLevel Limited
    Register-ScheduledTask -TaskName 'PIT Server' -Action $ServerAction -Trigger (New-ScheduledTaskTrigger -AtLogOn -User $TaskUser) -Settings $ServerSettings -Principal $Principal -Force | Out-Null
    Register-ScheduledTask -TaskName 'PIT Daily Backup' -Action $BackupAction -Trigger $BackupTrigger -Settings $BackupSettings -Principal $Principal -Force | Out-Null
}
Write-Host "Installed PIT Server and daily backup at $BackupTime. Tasks use this folder: $TaskRoot"
Write-Host 'Keep OneDrive signed in to sync completed backup files. Run Start PIT.cmd to start the server now.'
