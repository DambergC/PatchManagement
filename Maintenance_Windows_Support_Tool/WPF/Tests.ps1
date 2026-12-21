$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'MaintenanceWindows.psm1') -Force

function Assert-Equal($Actual, $Expected, $Message) {
    if ($Actual -ne $Expected) {
        throw "${Message}: expected '$Expected', got '$Actual'."
    }
}

$windows = @(
    [pscustomobject]@{ Name = 'general'; StartTime = [datetime]'2026-01-19T10:00:00'; Duration = 120; ServiceWindowType = 1 }
    [pscustomobject]@{ Name = 'updates'; ServiceWindowType = 4 }
    [pscustomobject]@{ Name = 'task sequence'; ServiceWindowType = 5 }
    [pscustomobject]@{ Name = 'unknown'; ServiceWindowType = 42 }
    [pscustomobject]@{ Name = 'missing' }
)
$display = @($windows | ConvertTo-MaintenanceWindowDisplay)
Assert-Equal ($display.'Maintenance Window Type' -join ',') 'Any,SoftWareUpdates,TaskTequenceOnly,Unknown (42),Unknown (not available)' 'Maintenance window types'
Assert-Equal $display[0].Name 'general' 'Display preserves name'
Assert-Equal $display[0].StartTime ([datetime]'2026-01-19T10:00:00') 'Display preserves start time'
Assert-Equal $display[0].Duration 120 'Display preserves duration'

$global:Calls = [System.Collections.Generic.List[string]]::new()
$global:FailSchedule = $false
$global:FailCreate = $false
function global:New-CMSchedule {
    param([switch]$Nonrecurring, $Start, $End)
    if ($global:FailSchedule) { throw 'Schedule failed' }
    $global:Calls.Add("schedule:$Start")
    return 'schedule-token'
}
function global:Get-CMMaintenanceWindow {
    param($CollectionId)
    $global:Calls.Add("get:$CollectionId")
    return [pscustomobject]@{ Name = 'old' }
}
function global:Remove-CMMaintenanceWindow {
    param($CollectionId, $MaintenanceWindowName, [switch]$Force)
    $global:Calls.Add("remove:$CollectionId")
}
function global:New-CMMaintenanceWindow {
    param($CollectionId, $Schedule, $Name, $ApplyTo)
    if ($global:FailCreate) { throw 'Create failed' }
    $global:Calls.Add("create:${CollectionId}:${Name}:${ApplyTo}")
}

Assert-Equal (Get-PatchTuesday -Year 2026 -Month 9) ([datetime]'2026-09-08') 'Second Tuesday when month begins on Tuesday'
Assert-Equal (Get-PatchTuesday -Year 2026 -Month 2) ([datetime]'2026-02-10') 'Second Tuesday when month begins on Sunday'
$plan = @(New-MaintenanceWindowPlan -Year 2026 -Months @(12, 1, 1) -OffsetDays 10 `
    -StartHour 23 -StartMinute 30 -DurationMinutes 120)
Assert-Equal $plan.Count 2 'Duplicate months'
Assert-Equal $plan[0].Name 'MW_January_2026' 'Name uses requested month'
Assert-Equal $plan[0].Start ([datetime]'2026-01-23T23:30:00') 'Positive offset'
Assert-Equal $plan[0].End ([datetime]'2026-01-24T01:30:00') 'Duration crosses midnight'
try {
    New-MaintenanceWindowPlan -Year 2026 -Months @(1) -OffsetDays -1 `
        -StartHour 10 -StartMinute 0 -DurationMinutes 60 | Out-Null
    throw 'Expected negative offset to be rejected'
}
catch {
    Assert-Equal $_.FullyQualifiedErrorId 'ParameterArgumentValidationError,New-MaintenanceWindowPlan' 'Negative offsets are rejected'
}

$global:ProgressMessages = [System.Collections.Generic.List[string]]::new()
$progress = { param($message) $global:ProgressMessages.Add($message) }
Invoke-MaintenanceWindowPlan -CollectionId 'ABC00001' -Plan $plan -ApplyTo SoftwareUpdatesOnly `
    -RemoveExisting -OnProgress $progress
Assert-Equal $global:Calls.Count 6 'Expected operation count'
Assert-Equal $global:Calls[2] 'get:ABC00001' 'All schedules created before removal'
Assert-Equal $global:Calls[3] 'remove:ABC00001' 'Removal targets selected collection'
Assert-Equal $global:Calls[4] 'create:ABC00001:MW_January_2026:SoftwareUpdatesOnly' 'Creation uses selected collection and apply-to'
Assert-Equal @($global:ProgressMessages | Where-Object { $_ -like 'Created *' }).Count 2 'Each created window is reported'
Assert-Equal $global:ProgressMessages[-3] 'Created MW_January_2026. Apply to: SoftwareUpdatesOnly.' 'First creation reports workload'
Assert-Equal $global:ProgressMessages[-1] 'Created MW_December_2026. Apply to: SoftwareUpdatesOnly.' 'Second creation reports workload'

foreach ($applyTo in @('Any', 'TaskSequencesOnly')) {
    $global:ProgressMessages.Clear()
    Invoke-MaintenanceWindowPlan -CollectionId 'ABC00001' -Plan @($plan[0]) -ApplyTo $applyTo -OnProgress $progress
    Assert-Equal $global:ProgressMessages[-1] "Created MW_January_2026. Apply to: $applyTo." 'Creation reports selected workload'
}

$global:Calls.Clear()
$global:FailSchedule = $true
try {
    Invoke-MaintenanceWindowPlan -CollectionId 'ABC00001' -Plan $plan -ApplyTo Any -RemoveExisting -OnProgress $progress
    throw 'Expected schedule failure'
}
catch {
    Assert-Equal $_.Exception.Message 'Schedule failed' 'Schedule failure is surfaced'
}
Assert-Equal $global:Calls.Count 0 'Schedule failure must not remove windows'
$global:FailSchedule = $false

$global:Calls.Clear()
Invoke-MaintenanceWindowPlan -CollectionId 'ABC00001' -Plan @() -ApplyTo Any -RemoveExisting -OnProgress $progress
Assert-Equal ($global:Calls -join ',') 'get:ABC00001,remove:ABC00001' 'Removal without new months'

$global:Calls.Clear()
$global:FailCreate = $true
$global:ProgressMessages.Clear()
try {
    Invoke-MaintenanceWindowPlan -CollectionId 'ABC00001' -Plan $plan -ApplyTo Any -OnProgress $progress
    throw 'Expected creation failure'
}
catch {
    Assert-Equal $_.Exception.Message 'Create failed' 'Creation failure is surfaced'
}
Assert-Equal @($global:ProgressMessages | Where-Object { $_ -like 'Created *' }).Count 0 'Failed creation is not reported as created'
Write-Output 'All maintenance-window tests passed.'
