param(
    [string]$SiteCode
)

$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSEdition -ne 'Desktop' -or [Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') {
    throw 'Run this application in Windows PowerShell 5.1 with the -STA option.'
}

Add-Type -AssemblyName PresentationFramework
Import-Module (Join-Path $PSScriptRoot 'MaintenanceWindows.psm1') -Force

try {
    $logDirectory = Join-Path $env:LOCALAPPDATA 'MaintenanceWindowsSupportTool'
    [void](New-Item -ItemType Directory -Path $logDirectory -Force)
    $logPath = Join-Path $logDirectory ("MaintenanceWindows_{0:yyyy-MM-dd}.log" -f (Get-Date))
    $writeLog = {
        param([string]$message)
        Add-Content -LiteralPath $logPath -Value ("{0:yyyy-MM-dd HH:mm:ss} {1}" -f (Get-Date), $message) -Encoding UTF8
    }
    if (-not $env:SMS_ADMIN_UI_PATH) {
        throw 'Configuration Manager console was not found. Install the console before starting the tool.'
    }
    $modulePath = Join-Path (Split-Path $env:SMS_ADMIN_UI_PATH) 'ConfigurationManager.psd1'
    Import-Module $modulePath -ErrorAction Stop
    $sites = @(Get-PSDrive -PSProvider CMSite -ErrorAction Stop)
    if ($SiteCode) {
        $sites = @($sites | Where-Object { $_.Name -eq $SiteCode })
    }
    if ($sites.Count -ne 1) {
        throw 'Select exactly one Configuration Manager site. If multiple site drives exist, restart with -SiteCode <site code>.'
    }

    Push-Location ($sites[0].Name + ':\')
    try {
        [xml]$xaml = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'MainWindow.xaml') -Raw
        $reader = [System.Xml.XmlNodeReader]::new($xaml)
        $window = [Windows.Markup.XamlReader]::Load($reader)
        $controls = @{}
        foreach ($name in @('Collection', 'ReloadCollections', 'RefreshWindows', 'Months', 'SelectAllMonths', 'Year', 'Offset', 'StartHour',
                'StartMinute', 'RunHours', 'RunMinutes', 'ApplyTo', 'RemoveExisting', 'Create', 'Results')) {
            $controls[$name] = $window.FindName($name)
        }

        foreach ($month in 1..12) {
            $check = [Windows.Controls.CheckBox]::new()
            $check.Content = [Globalization.CultureInfo]::CurrentCulture.DateTimeFormat.GetAbbreviatedMonthName($month)
            $check.Tag = $month
            $check.Margin = [Windows.Thickness]::new(0, 0, 14, 5)
            $controls.Months.Children.Insert($controls.Months.Children.Count - 1, $check)
        }
        $controls.SelectAllMonths.Add_Click({
            foreach ($check in $controls.Months.Children | Where-Object { $_ -is [Windows.Controls.CheckBox] }) {
                $check.IsChecked = $true
            }
        })
        foreach ($year in (Get-Date).Year..((Get-Date).Year + 5)) { [void]$controls.Year.Items.Add($year) }
        foreach ($value in 0..31) { [void]$controls.Offset.Items.Add($value) }
        foreach ($value in 0..23) {
            [void]$controls.StartHour.Items.Add($value)
            [void]$controls.RunHours.Items.Add($value)
        }
        foreach ($value in 0..59) {
            [void]$controls.StartMinute.Items.Add($value)
            [void]$controls.RunMinutes.Items.Add($value)
        }
        foreach ($value in @('Any', 'SoftwareUpdatesOnly', 'TaskSequencesOnly')) {
            [void]$controls.ApplyTo.Items.Add($value)
        }
        $controls.Year.SelectedIndex = 0
        $controls.Offset.SelectedItem = 0
        $controls.StartHour.SelectedItem = 10
        $controls.StartMinute.SelectedItem = 0
        $controls.RunHours.SelectedItem = 2
        $controls.RunMinutes.SelectedItem = 0
        $controls.ApplyTo.SelectedIndex = 0

        $reloadCollections = {
            param([bool]$ReportReload = $false)
            $selectedId = $controls.Collection.SelectedItem.CollectionId
            $collections = @(Get-CMCollection -ErrorAction Stop | Sort-Object Name, CollectionID)
            $controls.Collection.Items.Clear()
            foreach ($collection in $collections) {
                [void]$controls.Collection.Items.Add([pscustomobject]@{
                    DisplayName = "$($collection.Name) ($($collection.CollectionID))"
                    CollectionId = $collection.CollectionID
                })
            }
            if ($selectedId) {
                $selectedIndex = -1
                for ($index = 0; $index -lt $controls.Collection.Items.Count; $index++) {
                    if ($controls.Collection.Items[$index].CollectionId -eq $selectedId) {
                        $selectedIndex = $index
                        break
                    }
                }
                $controls.Collection.SelectedIndex = $selectedIndex
            }
            if ($null -eq $controls.Collection.SelectedItem -and $controls.Collection.Items.Count -gt 0) {
                $controls.Collection.SelectedIndex = 0
            }
            if ($ReportReload) {
                $controls.Results.Clear()
                $controls.Results.AppendText("Reloaded $($collections.Count) collections.`r`n")
                & $writeLog "Reloaded $($collections.Count) collections."
            }
        }
        & $reloadCollections
        $controls.Results.Text = "Connected to site $($sites[0].Name). Select a collection."
        & $writeLog "Connected to site $($sites[0].Name)."

        $showExisting = {
            $selected = $controls.Collection.SelectedItem
            if ($null -eq $selected) { throw 'Select a collection first.' }
            $existing = @(Get-CMMaintenanceWindow -CollectionId $selected.CollectionId -ErrorAction Stop |
                Sort-Object StartTime)
            $controls.Results.AppendText("`r`nExisting windows for $($selected.DisplayName):`r`n")
            if ($existing.Count -eq 0) {
                $controls.Results.AppendText("No maintenance windows found.`r`n")
            }
            else {
                $text = $existing | Select-Object Name, StartTime, Duration,
                    @{Name='Maintenance Window Type'; Expression={
                        switch ([int]$_.MaintenanceWindowType) {
                            1 { 'Any' }
                            4 { 'SoftwareUpdatesOnly' }
                            5 { 'TaskSequencesOnly' }
                            default { "Unknown ($($_.MaintenanceWindowType))" }
                        }
                    }} | Format-Table -AutoSize | Out-String -Width 200
                $controls.Results.AppendText($text)
            }
            & $writeLog "Retrieved $($existing.Count) maintenance windows for $($selected.DisplayName)."
            $controls.Results.ScrollToEnd()
        }
        $controls.RefreshWindows.Add_Click({
            try {
                $controls.Results.Clear()
                & $showExisting
            }
            catch {
                [Windows.MessageBox]::Show($_.Exception.Message, 'Unable to retrieve windows', 'OK', 'Error') | Out-Null
            }
        })
        $controls.ReloadCollections.Add_Click({
            try {
                & $reloadCollections $true
            }
            catch {
                [Windows.MessageBox]::Show($_.Exception.Message, 'Unable to reload collections', 'OK', 'Error') | Out-Null
            }
        })
        $controls.Create.Add_Click({
            try {
                $selected = $controls.Collection.SelectedItem
                if ($null -eq $selected) { throw 'Select a collection first.' }
                $months = @($controls.Months.Children | Where-Object {
                    $_ -is [Windows.Controls.CheckBox] -and $_.IsChecked
                } | ForEach-Object { [int]$_.Tag })
                $remove = $controls.RemoveExisting.IsChecked -eq $true
                if ($months.Count -eq 0 -and -not $remove) { throw 'Select at least one month or choose to remove existing windows.' }
                $duration = [int]$controls.RunHours.SelectedItem * 60 + [int]$controls.RunMinutes.SelectedItem
                if ($months.Count -gt 0 -and $duration -eq 0) { throw 'Duration must be greater than zero.' }
                $plan = @()
                if ($months.Count -gt 0) {
                    $plan = @(New-MaintenanceWindowPlan -Year $controls.Year.SelectedItem -Months $months `
                        -OffsetDays $controls.Offset.SelectedItem -StartHour $controls.StartHour.SelectedItem `
                        -StartMinute $controls.StartMinute.SelectedItem -DurationMinutes $duration)
                }
                $message = "Collection: $($selected.DisplayName)`nNew windows: $($plan.Count)"
                if ($remove) { $message += "`n`nALL existing maintenance windows will be removed first. This cannot be undone." }
                $confirmation = [Windows.MessageBox]::Show($message, 'Confirm changes', 'YesNo', 'Warning')
                if ($confirmation -ne 'Yes') { return }
                $controls.Results.Clear()
                & $writeLog "Starting changes for $($selected.DisplayName); remove existing: $remove; new windows: $($plan.Count); apply to: $($controls.ApplyTo.SelectedItem)."
                $progress = {
                    param($text)
                    $controls.Results.AppendText("$text`r`n")
                    $controls.Results.ScrollToEnd()
                    & $writeLog $text
                }
                Invoke-MaintenanceWindowPlan -CollectionId $selected.CollectionId -Plan $plan `
                    -ApplyTo $controls.ApplyTo.SelectedItem -RemoveExisting:$remove -OnProgress $progress
                $controls.Results.AppendText("Operation complete.`r`n")
                & $showExisting
            }
            catch {
                $errorMessage = $_.Exception.Message
                $controls.Results.AppendText("ERROR: $errorMessage`r`nChanges already made were not rolled back. Refresh existing windows before retrying.`r`n")
                try { & $writeLog "ERROR: $errorMessage" }
                catch { $controls.Results.AppendText("Unable to write the log: $($_.Exception.Message)`r`n") }
                [Windows.MessageBox]::Show($errorMessage, 'Operation failed', 'OK', 'Error') | Out-Null
            }
        })
        [void]$window.ShowDialog()
    }
    finally {
        Pop-Location
    }
}
catch {
    [Windows.MessageBox]::Show($_.Exception.Message, 'Maintenance Windows Support Tool', 'OK', 'Error') | Out-Null
    throw
}
