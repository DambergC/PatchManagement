function Get-PatchTuesday {
    param(
        [Parameter(Mandatory = $true)][ValidateRange(1, 9999)][int]$Year,
        [Parameter(Mandatory = $true)][ValidateRange(1, 12)][int]$Month
    )

    $first = [datetime]::new($Year, $Month, 1)
    $daysUntilTuesday = (2 - [int]$first.DayOfWeek + 7) % 7
    $first.AddDays($daysUntilTuesday + 7)
}

function ConvertTo-MaintenanceWindowDisplay {
    param(
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)][object]$MaintenanceWindow
    )

    process {
        $type = $MaintenanceWindow.ServiceWindowType
        $typeLabel = switch ($type) {
            1 { 'Any' }
            4 { 'SoftWareUpdates' }
            5 { 'TaskTequenceOnly' }
            $null { 'Unknown (not available)' }
            default { "Unknown ($type)" }
        }
        [pscustomobject]@{
            Name = $MaintenanceWindow.Name
            StartTime = $MaintenanceWindow.StartTime
            Duration = $MaintenanceWindow.Duration
            'Maintenance Window Type' = $typeLabel
        }
    }
}

function New-MaintenanceWindowPlan {
    param(
        [Parameter(Mandatory = $true)][ValidateRange(1, 9999)][int]$Year,
        [Parameter(Mandatory = $true)][ValidateNotNull()][int[]]$Months,
        [Parameter(Mandatory = $true)][ValidateRange(0, 31)][int]$OffsetDays,
        [Parameter(Mandatory = $true)][ValidateRange(0, 23)][int]$StartHour,
        [Parameter(Mandatory = $true)][ValidateRange(0, 59)][int]$StartMinute,
        [Parameter(Mandatory = $true)][ValidateRange(1, 10079)][int]$DurationMinutes
    )

    foreach ($month in ($Months | Sort-Object -Unique)) {
        $start = (Get-PatchTuesday -Year $Year -Month $month).AddDays($OffsetDays).
            AddHours($StartHour).AddMinutes($StartMinute)
        $monthName = [System.Globalization.CultureInfo]::InvariantCulture.DateTimeFormat.GetMonthName($month)
        [pscustomobject]@{
            Name = "MW_${monthName}_${Year}"
            Start = $start
            End = $start.AddMinutes($DurationMinutes)
        }
    }
}

function Invoke-MaintenanceWindowPlan {
    param(
        [Parameter(Mandatory = $true)][string]$CollectionId,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Plan,
        [Parameter(Mandatory = $true)][ValidateSet('Any', 'SoftwareUpdatesOnly', 'TaskSequencesOnly')][string]$ApplyTo,
        [switch]$RemoveExisting,
        [Parameter(Mandatory = $true)][scriptblock]$OnProgress
    )

    # Create all schedule tokens before removing any existing windows.
    $scheduled = @(
        foreach ($item in $Plan) {
            $schedule = New-CMSchedule -Nonrecurring -Start $item.Start -End $item.End -ErrorAction Stop
            [pscustomobject]@{ Item = $item; Schedule = $schedule }
        }
    )

    if ($RemoveExisting) {
        $existing = @(Get-CMMaintenanceWindow -CollectionId $CollectionId -ErrorAction Stop)
        if ($existing.Count -gt 0) {
            & $OnProgress "Removing all existing maintenance windows from $CollectionId..."
            Remove-CMMaintenanceWindow -CollectionId $CollectionId -MaintenanceWindowName '*' -Force -ErrorAction Stop
            & $OnProgress 'Existing maintenance windows removed.'
        }
        else {
            & $OnProgress 'No existing maintenance windows to remove.'
        }
    }

    foreach ($entry in $scheduled) {
        & $OnProgress "Creating $($entry.Item.Name): $($entry.Item.Start) - $($entry.Item.End)"
        New-CMMaintenanceWindow -CollectionId $CollectionId -Schedule $entry.Schedule -Name $entry.Item.Name -ApplyTo $ApplyTo -ErrorAction Stop | Out-Null
        & $OnProgress "Created $($entry.Item.Name). Apply to: $ApplyTo."
    }
}

Export-ModuleMember -Function Get-PatchTuesday, ConvertTo-MaintenanceWindowDisplay, New-MaintenanceWindowPlan, Invoke-MaintenanceWindowPlan
