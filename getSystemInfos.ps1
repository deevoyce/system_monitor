<#
.SYNOPSIS
    Collects Windows system summary and storage/disk details (PS 5.1 compatible),
    flattens all drive fields to the top level of the combined JSON object,
    supports Choice A (line-by-line console output) and Choice B (object output),
    and saves the JSON to Desktop\Web Test\nginx-1.30.9\html\data\SystemSummary.json.txt.
#>

[CmdletBinding()]
param(
    [ValidateSet('A', 'B')]
    [string]$Choice = 'A',

    [string]$OutputPath
)

Set-StrictMode -Version Latest

function Get-CleanText {
    param([object]$Value)
    if ($null -eq $Value) { return 'N/A' }
    $text = ([string]$Value).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) { return 'N/A' }
    return $text
}

$os        = Get-CimInstance -ClassName Win32_OperatingSystem
$cs        = Get-CimInstance -ClassName Win32_ComputerSystem
$cpu       = Get-CimInstance -ClassName Win32_Processor | Select-Object -First 1
$bios      = Get-CimInstance -ClassName Win32_BIOS
$board     = Get-CimInstance -ClassName Win32_BaseBoard
$pageFiles = Get-CimInstance -ClassName Win32_PageFileUsage

$biosVersion = if ($bios -and $bios.SMBIOSBIOSVersion) { $bios.SMBIOSBIOSVersion } elseif ($bios) { $bios.Version } else { 'N/A' }
$biosDate    = if ($bios -and $bios.ReleaseDate) { (Get-Date $bios.ReleaseDate -Format 'yyyy-MM-dd') } else { 'N/A' }

$biosMode = try {
    $peFirmwareType = (Get-ItemProperty -Path 'HKLM:\SYSTEM\CurrentControlSet\Control\SystemInformation' -ErrorAction Stop).PEFirmwareType
    switch ($peFirmwareType) {
        1 { 'Legacy BIOS' }
        2 { 'UEFI' }
        default { 'Unknown' }
    }
}
catch {
    if ($env:firmware_type -eq 'UEFI') { 'UEFI' } else { 'Unknown' }
}

$totalPhysGB = if ($cs -and $cs.TotalPhysicalMemory) { [math]::Round($cs.TotalPhysicalMemory / 1GB, 2) } else { 0 }
$availPhysGB = if ($os -and $os.FreePhysicalMemory) { [math]::Round($os.FreePhysicalMemory / 1MB, 2) } else { 0 }
$totalVirtGB = if ($os -and $os.TotalVirtualMemorySize) { [math]::Round($os.TotalVirtualMemorySize / 1MB, 2) } else { 0 }
$availVirtGB = if ($os -and $os.FreeVirtualMemory) { [math]::Round($os.FreeVirtualMemory / 1MB, 2) } else { 0 }

$pageFileInfo = if ($pageFiles) {
    ($pageFiles | ForEach-Object {
        $allocGB = [math]::Round($_.AllocatedBaseSize / 1024, 2)
        $usedGB  = [math]::Round($_.CurrentUsage / 1024, 2)
        "{0} (Allocated: {1} GB, In Use: {2} GB)" -f $_.Name, $allocGB, $usedGB
    }) -join '; '
}
else {
    'None / System-managed or disabled'
}

# Physical disk media/bus map for PS 5.1
$busMap = @{
    0  = 'Unknown'; 1 = 'SCSI'; 2 = 'ATAPI'; 3 = 'ATA'; 4 = '1394'; 5 = 'SSA'
    6  = 'Fibre Channel'; 7 = 'USB'; 8 = 'RAID'; 9 = 'iSCSI'; 10 = 'SAS'
    11 = 'SATA'; 12 = 'SD'; 13 = 'MMC'; 14 = 'MAX'; 15 = 'File Backed Virtual'
    16 = 'Storage Spaces'; 17 = 'NVMe'; 18 = 'Microsoft Reserved'
}

$physicalDisks    = Get-CimInstance -Namespace root\microsoft\windows\storage -ClassName MSFT_PhysicalDisk -ErrorAction SilentlyContinue
$partitionsToDisk = @{}

try {
    foreach ($disk in (Get-CimInstance -Namespace root\microsoft\windows\storage -ClassName MSFT_Disk -ErrorAction SilentlyContinue)) {
        $phys = $physicalDisks | Where-Object { $_.DeviceId -eq [string]$disk.Number } | Select-Object -First 1
        $mediaType = if ($phys) {
            switch ($phys.MediaType) {
                3 { 'HDD' }
                4 { 'SSD' }
                5 { 'SCM' }
                default { 'Unspecified' }
            }
        }
        else { 'Unknown' }

        $busType = if ($phys) {
            if ($busMap.ContainsKey([int]$phys.BusType)) { $busMap[[int]$phys.BusType] } else { "Bus $($phys.BusType)" }
        }
        else { 'Unknown' }

        $partitions = Get-CimAssociatedInstance -InputObject $disk -ResultClassName MSFT_Partition -ErrorAction SilentlyContinue
        foreach ($part in $partitions) {
            foreach ($driveLetter in @($part.DriveLetter)) {
                if ($driveLetter) {
                    $key = ($driveLetter.ToString().TrimEnd(':') + ':').ToUpperInvariant()
                    $partitionsToDisk[$key] = "$mediaType ($busType)"
                }
            }
        }
    }
}
catch {
    # Fallback handled below
}

$storageSummary = @(
    Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DriveType = 3" | ForEach-Object {
        $driveId  = (Get-CleanText $_.DeviceID).ToUpperInvariant()
        $totalGB  = if ($_.Size) { [math]::Round($_.Size / 1GB, 2) } else { 0 }
        $freeGB   = if ($_.FreeSpace) { [math]::Round($_.FreeSpace / 1GB, 2) } else { 0 }
        $freePct  = if ($_.Size -gt 0) { [math]::Round(($_.FreeSpace / $_.Size) * 100, 1) } else { 0 }
        $diskType = if ($partitionsToDisk.ContainsKey($driveId)) { $partitionsToDisk[$driveId] } else { 'Unknown' }

        [PSCustomObject]@{
            Drive    = $driveId
            Label    = Get-CleanText $_.VolumeName
            DiskType = $diskType
            TotalGB  = $totalGB
            FreeGB   = $freeGB
            FreePct  = $freePct
        }
    }
)

# Build flat ordered dictionary so all storage properties sit at the top level
$summaryMap = [ordered]@{
    CollectedAt           = (Get-Date).ToString('o')
    ComputerName          = Get-CleanText $env:COMPUTERNAME
    OSName                = Get-CleanText $os.Caption
    OSVersion             = Get-CleanText $os.Version
    OSBuild               = Get-CleanText $os.BuildNumber
    SystemManufacturer    = Get-CleanText $cs.Manufacturer
    SystemModel           = Get-CleanText $cs.Model
    SystemType            = Get-CleanText $cs.SystemType
    Processor             = Get-CleanText $cpu.Name
    CpuMaxClockMHz        = Get-CleanText $cpu.MaxClockSpeed
    CpuCores              = Get-CleanText $cpu.NumberOfCores
    CpuLogicalProcessors  = Get-CleanText $cpu.NumberOfLogicalProcessors
    BiosVersion           = Get-CleanText $biosVersion
    BiosDate              = $biosDate
    BiosMode              = Get-CleanText $biosMode
    BaseBoardManufacturer = Get-CleanText $board.Manufacturer
    BaseBoardProduct      = Get-CleanText $board.Product
    PhysicalRamTotalGB    = $totalPhysGB
    PhysicalRamFreeGB     = $availPhysGB
    VirtualRamTotalGB     = $totalVirtGB
    VirtualRamFreeGB      = $availVirtGB
}

foreach ($drive in $storageSummary) {
    $prefix = 'Drive_' + ($drive.Drive -replace '[^A-Za-z0-9]', '')
    $summaryMap["${prefix}_Drive"]    = $drive.Drive
    $summaryMap["${prefix}_TotalGB"]  = $drive.TotalGB
    $summaryMap["${prefix}_FreeGB"]   = $drive.FreeGB
    $summaryMap["${prefix}_FreePct"]  = $drive.FreePct
}

$combinedSummary = [PSCustomObject]$summaryMap

# Resolve target output path under logged-in user's Desktop\Web Test\nginx-1.30.9\html\data
if (-not $OutputPath) {
    $desktopPath = [Environment]::GetFolderPath('Desktop')

    if (-not $desktopPath -or $desktopPath -match '\\system32\\config\\systemprofile\\Desktop$') {
        $activeUser = (Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction SilentlyContinue).UserName
        if ($activeUser) {
            $shortName = ($activeUser -split '\\')[-1]
            $candidate = Join-Path -Path "C:\Users\$shortName" -ChildPath 'Desktop'
            if (Test-Path -Path $candidate) {
                $desktopPath = $candidate
            }
        }
    }

    $targetFolder = Join-Path -Path $desktopPath -ChildPath 'Web Test\nginx-1.30.9\html\data'
    $OutputPath   = Join-Path -Path $targetFolder -ChildPath 'SystemSummary.json'
}

$outputDir = Split-Path -Path $OutputPath -Parent
if ($outputDir -and -not (Test-Path -Path $outputDir)) {
    New-Item -Path $outputDir -ItemType Directory -Force | Out-Null
}

$jsonText = $combinedSummary | ConvertTo-Json -Depth 5
Set-Content -Path $OutputPath -Value $jsonText -Encoding UTF8

switch ($Choice) {
    'A' {
        Write-Host "=== Combined System Summary ===" -ForegroundColor Cyan
        foreach ($prop in $combinedSummary.PSObject.Properties) {
            "{0,-28}: {1}" -f $prop.Name, $prop.Value
        }
        Write-Host "`nSaved JSON to: $OutputPath" -ForegroundColor Green
    }
    'B' {
        $combinedSummary
    }
}
