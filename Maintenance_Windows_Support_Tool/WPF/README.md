# Maintenance Windows Support Tool - WPF

This is a Windows PowerShell/WPF version of the original tool. It uses the
Configuration Manager console's PowerShell module to list collections and
view, create, or remove their maintenance windows.

## Requirements and launch

- Windows with Windows PowerShell 5.1 and the Configuration Manager console.
- Configuration Manager permissions to view collections and manage their
  maintenance windows.
- Network access to the Configuration Manager site.

From a Windows PowerShell prompt, run:

```powershell
powershell.exe -NoProfile -STA -File ".\Start-MaintenanceWindowsWpf.ps1"
```

Run the command from this directory, or specify the full path to the script.
If more than one Configuration Manager site drive is available, append
`-SiteCode ABC` with the desired site code. The console installation supplies
`SMS_ADMIN_UI_PATH` and the Configuration Manager module.

## Usage

Select a collection (the collection ID is shown to distinguish duplicate
names), then use **Reload Collections** to refresh the collection list or
**Get existing windows** to inspect its windows and their workload types.
Unrecognized or unavailable types are shown as unknown. Select the
months (or use **Select all months**) and year, offset in days from the second
Tuesday, local start time, duration, and workload type. **Create maintenance windows** creates
nonrecurring windows named `MW_<English month>_<year>`, matching the original
tool's convention. The results show the workload type for each created window.

Selecting **Remove all existing maintenance windows first** removes every
existing window for the selected collection, not only windows created by this
tool. A confirmation is required. With no months selected, this option only
removes existing windows. Schedule tokens are prepared before removal, but
Configuration Manager changes are not transactional: if a later operation
fails, earlier removals or creations are not rolled back. Review the results
and refresh existing windows before retrying.

Activity is logged under `%LOCALAPPDATA%\MaintenanceWindowsSupportTool`, in a
daily `MaintenanceWindows_<date>.log` file.

To run the scheduling and mocked command tests without a Configuration Manager
site, use `powershell.exe -NoProfile -File .\Tests.ps1`. The WPF interface and
live site operations require Windows and the Configuration Manager console.
