$ErrorActionPreference = "SilentlyContinue"

# ============================================================
# IT INVENTORY COLLECTION
# Output: IT_Inventory.xlsx
# Sheets: ComputerInfo, HDDInfo, DIMMInfo
# Requires: Windows PowerShell + Microsoft Excel installed
# ============================================================

# -------------------------
# CONFIGURATION
# -------------------------

$ExcelFile = Join-Path $PSScriptRoot "WVN_DataInfoDevices.xlsx"
$Computer = $env:COMPUTERNAME
$Now = Get-Date
$SiteName = "WVN"   # Change this value for each site/factory

# -------------------------
# FUNCTIONS
# -------------------------

function Get-Value {
    param(
        [object]$Value,
        [string]$Default = "N/A"
    )

    if ($null -eq $Value) {
        return $Default
    }

    $Text = ([string]$Value).Trim()

    if ([string]::IsNullOrWhiteSpace($Text)) {
        return $Default
    }

    return $Text
}

function Get-GB {
    param([object]$Bytes)

    if ($null -eq $Bytes -or [double]$Bytes -le 0) {
        return "0"
    }

    return ([math]::Round(([double]$Bytes / 1GB), 2)).ToString(
        [System.Globalization.CultureInfo]::InvariantCulture
    )
}

function Convert-ToExcelText {
    param([object]$Value)

    if ($null -eq $Value) {
        return ""
    }

    return [string]$Value
}

function Get-FirstIPv4 {
    try {
        $Address = Get-NetIPAddress -AddressFamily IPv4 -ErrorAction Stop |
            Where-Object {
                $_.IPAddress -notmatch "^169\.254\." -and
                $_.IPAddress -ne "127.0.0.1" -and
                $_.InterfaceAlias -notmatch "Loopback"
            } |
            Select-Object -First 1 -ExpandProperty IPAddress

        if ($Address) {
            return $Address
        }
    }
    catch {}

    return "0.0.0.0"
}

function Get-ExcelWorksheet {
    param(
        [object]$Workbook,
        [string]$Name
    )

    for ($Index = 1; $Index -le $Workbook.Worksheets.Count; $Index++) {
        $Candidate = $Workbook.Worksheets.Item($Index)

        if ($Candidate.Name -eq $Name) {
            return $Candidate
        }

        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Candidate)
    }

    $NewSheet = $Workbook.Worksheets.Add()
    $NewSheet.Name = $Name

    return $NewSheet
}

function Add-ExcelRows {
    param(
        [object]$Sheet,
        [object[]]$Rows
    )

    if ($null -eq $Rows -or $Rows.Count -eq 0) {
        return 0
    }

    # Read existing headers. Existing columns are preserved.
    $HeaderMap = @{}
    $UsedColumnCount = $Sheet.UsedRange.Columns.Count

    if ($Sheet.Cells.Item(1, 1).Text -ne "") {
        for ($Column = 1; $Column -le $UsedColumnCount; $Column++) {
            $HeaderName = [string]$Sheet.Cells.Item(1, $Column).Text

            if (-not [string]::IsNullOrWhiteSpace($HeaderName)) {
                $HeaderMap[$HeaderName.ToLowerInvariant()] = $Column
            }
        }
    }

    # Add any new headers that are missing from an older workbook.
    $FirstRow = $Rows[0]

    foreach ($Header in $FirstRow.Keys) {
        $Key = ([string]$Header).ToLowerInvariant()

        if (-not $HeaderMap.ContainsKey($Key)) {
            $NewColumn = $Sheet.UsedRange.Columns.Count + 1

            if ($Sheet.Cells.Item(1, 1).Text -eq "" -and $NewColumn -eq 2) {
                $NewColumn = 1
            }

            $Sheet.Cells.Item(1, $NewColumn) = [string]$Header
            $Sheet.Cells.Item(1, $NewColumn).Font.Bold = $true

            $HeaderMap[$Key] = $NewColumn
        }
    }

    # Determine append row.
    $LastRow = $Sheet.Cells.Item(
        $Sheet.Rows.Count, 1
    ).End(-4162).Row  # xlUp

    if ($Sheet.Cells.Item(1, 1).Text -eq "") {
        $LastRow = 0
    }

    $NextRow = $LastRow + 1
    $Written = 0

    foreach ($DataRow in $Rows) {
        foreach ($Header in $DataRow.Keys) {
            $Key = ([string]$Header).ToLowerInvariant()
            $Column = $HeaderMap[$Key]

            $Sheet.Cells.Item(
                $NextRow, $Column
            ).NumberFormat = "@"

            $Sheet.Cells.Item(
                $NextRow, $Column
            ) = (Convert-ToExcelText $DataRow[$Header])
        }

        $NextRow++
        $Written++
    }

    $Sheet.Rows.Item(1).Font.Bold = $true
    $Sheet.Columns.AutoFit() | Out-Null

    return $Written
}

# ============================================================
# COLLECT WINDOWS / COMPUTER INFORMATION
# ============================================================

Write-Host "Collecting computer information..." -ForegroundColor Cyan

$OS = Get-CimInstance Win32_OperatingSystem
$CS = Get-CimInstance Win32_ComputerSystem
$BIOS = Get-CimInstance Win32_BIOS
$CPU = @(Get-CimInstance Win32_Processor)
$Board = Get-CimInstance Win32_BaseBoard
$Battery = @(Get-CimInstance Win32_Battery)
$Power = @(Get-CimInstance Win32_PowerSupply)

$User = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
$Domain = $CS.Domain
$IP = Get-FirstIPv4

# -------------------------
# OS INFORMATION
# -------------------------

$OSVersion = Get-Value $OS.Caption
$OSType = Get-Value $OS.OSArchitecture
$OSVersionNum = Get-Value $OS.BuildNumber

$OSInstallTime = ""
$OSStartTime = ""

try {
    $OSInstallTime = ([Management.ManagementDateTimeConverter]::ToDateTime(
        $OS.InstallDate
    )).ToString("yyyy-MM-dd HH:mm:ss")
}
catch {}

try {
    $OSStartTime = ([Management.ManagementDateTimeConverter]::ToDateTime(
        $OS.LastBootUpTime
    )).ToString("yyyy-MM-dd HH:mm:ss")
}
catch {}

# -------------------------
# CPU
# -------------------------

$CPUName = ($CPU | ForEach-Object {
    (Get-Value $_.Name "").Trim()
}) -join "; "

$TotalCPU = ($CPU | Measure-Object NumberOfLogicalProcessors -Sum).Sum
if ($null -eq $TotalCPU) {
    $TotalCPU = 0
}

try {
    $ProcessCount = (Get-Process -ErrorAction Stop).Count
}
catch {
    $ProcessCount = 0
}

# -------------------------
# MEMORY SUMMARY
# -------------------------

$TotalMemory = Get-GB $CS.TotalPhysicalMemory
$AvailableMemory = Get-GB ([double]$OS.FreePhysicalMemory * 1KB)

# -------------------------
# HDD SUMMARY + DETAIL
# Excludes USB disks, matching the original script.
# spacesize is stored in bytes.
# -------------------------

$Disks = @(Get-CimInstance Win32_DiskDrive |
    Where-Object { $_.InterfaceType -ne "USB" })

$HDDNames = ($Disks | ForEach-Object {
    Get-Value $_.Model ""
}) -join "; "

$HDDSize = ($Disks | ForEach-Object {
    Get-GB $_.Size
}) -join "; "

$HDDRows = @(
    foreach ($Disk in $Disks) {
        [ordered]@{
            computername  = Get-Value $Computer
            caption       = Get-Value $Disk.Caption
            description   = Get-Value $Disk.Description
            interfacetype = Get-Value $Disk.InterfaceType
            manufacturer  = Get-Value $Disk.Manufacturer
            model         = Get-Value $Disk.Model
            name          = Get-Value $Disk.DeviceID
            partitions    = Get-Value $Disk.Partitions "0"
            serialnumber  = Get-Value $Disk.SerialNumber
            spacesize     = Get-Value $Disk.Size "0"
            createdate    = $Now.ToString("yyyy-MM-dd HH:mm:ss")
            sitename      = $SiteName
        }
    }
)

# -------------------------
# DIMM DETAIL
# One row per physical memory module.
# capacity is stored in bytes.
# -------------------------

$MemoryModules = @(Get-CimInstance Win32_PhysicalMemory)

$DIMMRows = @(
    foreach ($Memory in $MemoryModules) {
        [ordered]@{
            computername = Get-Value $Computer
            banklabe     = Get-Value $Memory.BankLabel
            capacity     = Get-Value $Memory.Capacity "0"
            caption      = Get-Value $Memory.Caption
            manufacturer = Get-Value $Memory.Manufacturer
            partnumber    = Get-Value $Memory.PartNumber
            serialnumber  = Get-Value $Memory.SerialNumber
            speed         = Get-Value $Memory.Speed
            createdate    = $Now.ToString("yyyy-MM-dd HH:mm:ss")
            sitename      = $SiteName
        }
    }
)

# -------------------------
# MOTHERBOARD
# -------------------------

$MBInfo = "{0} {1} SN:{2}" -f `
    (Get-Value $Board.Manufacturer), `
    (Get-Value $Board.Product), `
    (Get-Value $Board.SerialNumber)

# -------------------------
# POWER / BATTERY
# -------------------------

$PowerStatus = if ($Battery.Count -gt 0) {
    "Battery"
}
else {
    "AC"
}

$BatteryStatus = if ($Battery.Count -gt 0) {
    "$($Battery[0].EstimatedChargeRemaining)%"
}
else {
    "No Battery"
}

# -------------------------
# APEX ONE SERVICES
# -------------------------

$NTService = Get-Service -Name "ntrtscan" -ErrorAction SilentlyContinue
$TMService = Get-Service -Name "tmlisten" -ErrorAction SilentlyContinue

$OFcntRscan = if ($NTService) {
    $NTService.Status.ToString()
}
else {
    "N/A"
}

$OFCTMListen = if ($TMService) {
    $TMService.Status.ToString()
}
else {
    "N/A"
}

# -------------------------
# SOFTWARE VERSION
# -------------------------

$RegPaths = @(
    "HKLM:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*",
    "HKLM:\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*",
    "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\*"
)

$Apps = foreach ($Path in $RegPaths) {
    Get-ItemProperty $Path -ErrorAction SilentlyContinue |
        Where-Object { $_.DisplayName }
}

$ApexApp = $Apps |
    Where-Object { $_.DisplayName -match "Apex One|OfficeScan" } |
    Select-Object -First 1

$ISMSApp = $Apps |
    Where-Object { $_.DisplayName -match "ISMS" } |
    Select-Object -First 1

$OFCVersion = if ($ApexApp) {
    Get-Value $ApexApp.DisplayVersion
}
else {
    "NotFound"
}

# ISMS process version
$ISMSVersion = "N/A"

try {
    $ISMSProcessObjects = @(Get-Process -Name "SvcCompareVer" -ErrorAction Stop)

    $ISMSVersionFound = $ISMSProcessObjects |
        ForEach-Object {
            if ($_.Path -and (Test-Path $_.Path)) {
                (Get-Item $_.Path).VersionInfo.FileVersion
            }
        } |
        Where-Object { $_ } |
        Sort-Object -Descending |
        Select-Object -First 1

    $ISMSVersion = Get-Value $ISMSVersionFound
}
catch {
    if ($ISMSApp) {
        $ISMSVersion = Get-Value $ISMSApp.DisplayVersion
    }
}

# Keep appversion defined (it was referenced but not assigned in the original script).
$AppVersion = Get-Value $ISMSVersion

# -------------------------
# ISMS STATUS
# -------------------------

$ISMSProcessList = tasklist.exe /FI "IMAGENAME eq SvcCompareVer.exe" /NH 2>$null

$ISMSStatus = if ($ISMSProcessList -match "SvcCompareVer\.exe") {
    "RUNNING"
}
else {
    "N/A"
}

# -------------------------
# USB
# -------------------------

$path = "HKLM:\SOFTWARE\WOW6432Node\TrendMicro\PC-cillinNTCorp\CurrentVersion"

$data = Get-ItemProperty $path -ErrorAction Stop

$domain = $data.Domain

switch ($domain) {
    "0301_usb non usb control" {
        $permission = "USB ALLOWED"
    }
    "01_default" {
        $permission = "USB BLOCKED"
    }
    default {
        $permission = "UNKNOWN - CHECK IT"
    }
}

$USBPolicy    = $permission

# -------------------------
# NETWORK WLAN
# -------------------------

$Wireless = @(Get-NetAdapter -ErrorAction SilentlyContinue |
    Where-Object {
        $_.Name -match "Wi-Fi|Wireless|WLAN" -or
        $_.InterfaceDescription -match "Wireless|Wi-Fi|802.11"
    })

$WirelessInfo = ($Wireless | ForEach-Object {
    "$($_.Name):$($_.MacAddress)"
}) -join "; "

# ============================================================
# COMPUTER INFO ROW
# ============================================================

$Row = [ordered]@{
    computername     = Get-Value $Computer
    ipaddress        = Get-Value $IP "0.0.0.0"
    osuserid         = Get-Value $User
    trndate          = $Now.ToString("yyyy-MM-dd HH:mm:ss")
    updatedate       = $Now.ToString("yyyy-MM-dd HH:mm:ss")
    domainname       = Get-Value $Domain
    osversion        = Get-Value $OSVersion
    ostype           = Get-Value $OSType
    cpu              = Get-Value $CPUName
    memory           = Get-Value $TotalMemory
    availablememory  = Get-Value $AvailableMemory
    hdddrivesname    = Get-Value $HDDNames
    hddsize          = Get-Value $HDDSize
    processcount     = "$ProcessCount"
    osinstalltime    = Get-Value $OSInstallTime
    osstarttime      = Get-Value $OSStartTime
    mbinfo           = Get-Value $MBInfo
    powerstatus      = Get-Value $PowerStatus
    batterystatus    = Get-Value $BatteryStatus
    ofcntrtscan      = Get-Value $OFcntRscan
    ofctmlisten      = Get-Value $OFCTMListen
    ofcversion       = Get-Value $OFCVersion
    usbpolicy    = Get-Value $USBPolicy
    computersn       = Get-Value $BIOS.SerialNumber
    osversionnum     = Get-Value $OSVersionNum
    totalcpu         = "$TotalCPU"
    appversion       = Get-Value $AppVersion
    sitename         = $SiteName
    wirelessname     = Get-Value $WirelessInfo
    ismsstatus       = Get-Value $ISMSStatus
    ismsversion      = Get-Value $ISMSVersion
    SyncStatus       = "PENDING"
    SyncTime         = ""
    SyncError        = ""
    InsertDate       = $Now.ToString("yyyy-MM-dd HH:mm:ss")
}

# ============================================================
# WRITE EXCEL: ComputerInfo / HDDInfo / DIMMInfo
# ============================================================

$Excel = $null
$Workbook = $null
$ComputerSheet = $null
$HDDSheet = $null
$DIMMSheet = $null
$CreatedNewWorkbook = $false

try {
    if (-not (Test-Path $ExcelFile)) {
        $CreatedNewWorkbook = $true
    }

    $Excel = New-Object -ComObject Excel.Application
    $Excel.Visible = $false
    $Excel.DisplayAlerts = $false

    if ($CreatedNewWorkbook) {
        $Workbook = $Excel.Workbooks.Add()
    }
    else {
        $Workbook = $Excel.Workbooks.Open($ExcelFile)
    }

    $ComputerSheet = Get-ExcelWorksheet -Workbook $Workbook -Name "ComputerInfo"
    $HDDSheet = Get-ExcelWorksheet -Workbook $Workbook -Name "HDDInfo"
    $DIMMSheet = Get-ExcelWorksheet -Workbook $Workbook -Name "DIMMInfo"

    $ComputerWritten = Add-ExcelRows -Sheet $ComputerSheet -Rows @($Row)
    $HDDWritten = Add-ExcelRows -Sheet $HDDSheet -Rows $HDDRows
    $DIMMWritten = Add-ExcelRows -Sheet $DIMMSheet -Rows $DIMMRows

    if ($CreatedNewWorkbook) {
        $Workbook.SaveAs($ExcelFile, 51)  # xlsx
    }
    else {
        $Workbook.Save()
    }

    Write-Host ""
    Write-Host "SUCCESS: Data saved to Excel." -ForegroundColor Green
    Write-Host "ComputerInfo rows added: $ComputerWritten"
    Write-Host "HDDInfo rows added:      $HDDWritten"
    Write-Host "DIMMInfo rows added:     $DIMMWritten"
    Write-Host "File: $ExcelFile"
}
catch {
    Write-Host "Excel Error: $($_.Exception.Message)" -ForegroundColor Red
}
finally {
    if ($Workbook) {
        try { $Workbook.Close($true) } catch {}
    }

    if ($Excel) {
        try { $Excel.Quit() } catch {}
    }

    foreach ($ComObject in @(
        $ComputerSheet,
        $HDDSheet,
        $DIMMSheet,
        $Workbook,
        $Excel
    )) {
        if ($null -ne $ComObject) {
            try {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ComObject)
            }
            catch {}
        }
    }

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}

Write-Host ""
Write-Host "Data collection completed!" -ForegroundColor Cyan
