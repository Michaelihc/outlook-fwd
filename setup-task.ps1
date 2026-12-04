<#
.SYNOPSIS
  Install, check, or remove the Windows Scheduled Task for outlook-fwd.

.EXAMPLE
  .\setup-task.ps1 -Install
  .\setup-task.ps1 -Install -IntervalMinutes 5
  .\setup-task.ps1 -Status
  .\setup-task.ps1 -Uninstall
#>
[CmdletBinding(DefaultParameterSetName = 'Status')]
param(
  [Parameter(ParameterSetName = 'Install', Mandatory)]
  [switch]$Install,

  [Parameter(ParameterSetName = 'Uninstall', Mandatory)]
  [switch]$Uninstall,

  [Parameter(ParameterSetName = 'Status')]
  [switch]$Status,

  [ValidateRange(1, 1440)]
  [int]$IntervalMinutes = 3,

  [string]$TaskName = 'OutlookAutoForward'
)

$ErrorActionPreference = 'Stop'
$vbsPath = Join-Path $PSScriptRoot 'run-hidden.vbs'
$configPath = Join-Path $PSScriptRoot 'config.js'

if ($Uninstall) {
  if (Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false
    Write-Host "Removed scheduled task '$TaskName'." -ForegroundColor Green
  } else {
    Write-Host "Scheduled task '$TaskName' does not exist." -ForegroundColor Yellow
  }
  return
}

if ($Install) {
  if (-not (Test-Path -LiteralPath $vbsPath)) {
    throw "Launcher not found: $vbsPath"
  }
  if (-not (Test-Path -LiteralPath $configPath)) {
    Write-Warning "config.js not found in $PSScriptRoot. Copy config.example.js to config.js and set TARGET before running scheduled mode."
  }

  $currentUser = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name

  $action = New-ScheduledTaskAction `
    -Execute 'wscript.exe' `
    -Argument "//B `"$vbsPath`"" `
    -WorkingDirectory $PSScriptRoot

  $trigger = New-ScheduledTaskTrigger -AtLogOn -User $currentUser
  $trigger.Delay = 'PT1M'
  $rep = (New-ScheduledTaskTrigger -Once -At (Get-Date) `
    -RepetitionInterval (New-TimeSpan -Minutes $IntervalMinutes)).Repetition
  $rep.Duration = $null
  $trigger.Repetition = $rep

  $settings = New-ScheduledTaskSettingsSet `
    -MultipleInstances IgnoreNew `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -StartWhenAvailable

  $principal = New-ScheduledTaskPrincipal `
    -UserId $currentUser `
    -LogonType Interactive `
    -RunLevel Limited

  Register-ScheduledTask `
    -TaskName $TaskName `
    -Action $action `
    -Trigger $trigger `
    -Settings $settings `
    -Principal $principal `
    -Description "Headless Outlook Web mail forwarder ($PSScriptRoot)" `
    -Force | Out-Null

  Write-Host "Installed scheduled task '$TaskName' (every $IntervalMinutes min) -> $vbsPath" -ForegroundColor Green
  return
}

$task = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
if (-not $task) {
  Write-Host "Scheduled task '$TaskName' is not installed." -ForegroundColor Yellow
  Write-Host "Run '.\setup-task.ps1 -Install' to register it."
  return
}

$info = Get-ScheduledTaskInfo -TaskName $TaskName
[PSCustomObject]@{
  TaskName       = $task.TaskName
  State          = $task.State
  LastRunTime    = $info.LastRunTime
  LastTaskResult = $info.LastTaskResult
  NextRunTime    = $info.NextRunTime
  Action         = "$($task.Actions[0].Execute) $($task.Actions[0].Arguments)"
} | Format-List
