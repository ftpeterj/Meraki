#Requires -Version 5.1
<#
.SYNOPSIS
    Ingest cable-run workbooks and emit a grouped CSV by cable color guideline.

.DESCRIPTION
    Compatible with Windows PowerShell 5.1 and PowerShell 7+.

.PARAMETER InputPath
    Path to the source .xlsx workbook.

.PARAMETER OutputPath
    Optional path for the grouped CSV output. When omitted, the output is named
    from the input file as {InputName}_output.csv, incrementing the suffix if
    the file already exists ({InputName}_output2.csv, {InputName}_output3.csv, ...).

.EXAMPLE
    .\Ingest-CableRuns.ps1

.EXAMPLE
    .\Ingest-CableRuns.ps1 -InputPath ".\M934_Fiber_Copper Cable Runs.xlsx"
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0)]
    [string]$InputPath = "M934_Fiber_Copper Cable Runs.xlsx",

    [Parameter()]
    [Alias('o')]
    [string]$OutputPath
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = 'Stop'

function Import-ImportExcelModule {
    $loaded = Get-Module -Name ImportExcel -ErrorAction SilentlyContinue
    if ($loaded) {
        return
    }

    if (Get-Module -ListAvailable -Name ImportExcel) {
        Import-Module ImportExcel -ErrorAction Stop
        return
    }

    $moduleRoots = @(
        (Join-Path $HOME 'Documents\WindowsPowerShell\Modules')
        (Join-Path $HOME 'Documents\PowerShell\Modules')
        (Join-Path $HOME 'OneDrive\Documents\WindowsPowerShell\Modules')
        (Join-Path $HOME 'OneDrive\Documents\PowerShell\Modules')
    )

    foreach ($moduleRoot in $moduleRoots) {
        if (-not (Test-Path -LiteralPath $moduleRoot)) {
            continue
        }

        $moduleBase = Join-Path $moduleRoot 'ImportExcel'
        if (-not (Test-Path -LiteralPath $moduleBase)) {
            continue
        }

        $versionDir = Get-ChildItem -LiteralPath $moduleBase -Directory |
            Sort-Object { [version]$_.Name } -Descending |
            Select-Object -First 1

        if ($null -eq $versionDir) {
            continue
        }

        $manifest = Join-Path $versionDir.FullName 'ImportExcel.psd1'
        if (Test-Path -LiteralPath $manifest) {
            Import-Module -Name $manifest -ErrorAction Stop
            return
        }
    }

    $installHint = if ($PSVersionTable.PSEdition -eq 'Core') {
        'Install-Module ImportExcel -Scope CurrentUser'
    }
    else {
        @(
            'Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Force -Scope CurrentUser'
            'Install-Module ImportExcel -Scope CurrentUser'
        ) -join '; '
    }

    throw "ImportExcel module is required. Install it with: $installHint"
}

function Get-IncrementedOutputPath {
    param(
        [string]$Path,
        [string]$Extension = '.csv'
    )

    $directory = [System.IO.Path]::GetDirectoryName($Path)
    if ([string]::IsNullOrWhiteSpace($directory)) {
        $directory = (Get-Location).Path
    }

    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($Path)
    $candidate = Join-Path $directory ("{0}_output{1}" -f $baseName, $Extension)
    if (-not (Test-Path -LiteralPath $candidate)) {
        return [System.IO.Path]::GetFullPath($candidate)
    }

    $counter = 2
    while ($true) {
        $candidate = Join-Path $directory ("{0}_output{1}{2}" -f $baseName, $counter, $Extension)
        if (-not (Test-Path -LiteralPath $candidate)) {
            return [System.IO.Path]::GetFullPath($candidate)
        }
        $counter++
    }
}

Import-ImportExcelModule

$InputPath = (Resolve-Path -LiteralPath $InputPath).Path
if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Get-IncrementedOutputPath -Path $InputPath
}
elseif ([System.IO.Path]::IsPathRooted($OutputPath)) {
    $OutputPath = [System.IO.Path]::GetFullPath($OutputPath)
}
else {
    $OutputPath = [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $OutputPath))
}

$Script:CableColorGuidelines = @(
    @{ Category = 'AP Data';                 Color = 'White';  SortOrder = 1 }
    @{ Category = 'Security Device/Cameras'; Color = 'Purple'; SortOrder = 2 }
    @{ Category = 'AV Equipment';            Color = 'Grey';   SortOrder = 3 }
    @{ Category = 'Management';              Color = 'Yellow'; SortOrder = 4 }
    @{ Category = 'Data Cable';              Color = 'Blue';   SortOrder = 5 }
    @{ Category = "Don't Punch Down";        Color = 'Green';  SortOrder = 6 }
    @{ Category = 'Trunk';                  Color = 'Red';    SortOrder = 7 }
    @{ Category = 'Fiber';                  Color = 'Black';  SortOrder = 8 }
)

$Script:FiberCableTypes = @('MMF', 'SMF', 'FIBER', 'OM3', 'OM4', 'OS2')

$Script:OutputColumns = @(
    'sheet_name', 'table_type', 'cable_color_category', 'cable_color',
    'category_sort_order', 'source_device_model', 'source_device_name', 'source_label',
    'source_port', 'notes', 'dest_device_model', 'dest_device_name', 'dest_port',
    'PortType', 'VLAN', 'VLAN Allowed', 'PoE', 'RSTP', 'Status',
    'cable_length', 'cable_type', 'excel_row'
)

function Normalize-Key {
    param([object]$Value)

    if ($null -eq $Value) { return '' }
    $text = [string]$Value
    $text = $text.Replace([char]0x2019, "'").Trim().ToLowerInvariant()
    return ([regex]::Replace($text, '\s+', ' '))
}

function Initialize-GuidelineLookup {
    $Script:GuidelineByKey = @{}
    foreach ($guideline in $Script:CableColorGuidelines) {
        $key = Normalize-Key $guideline.Category
        $Script:GuidelineByKey[$key] = $guideline
    }
    $Script:GuidelineByKey['av  equipment'] = $Script:GuidelineByKey['av equipment']
    $Script:GuidelineByKey["don't punch down"] = $Script:GuidelineByKey["don't punch down"]
    $Script:GuidelineByKey['don''t punch down'] = $Script:GuidelineByKey["don't punch down"]
}

function Test-FiberCableType {
    param([string]$CableType)

    if ([string]::IsNullOrWhiteSpace($CableType)) {
        return $false
    }

    foreach ($fiberType in $Script:FiberCableTypes) {
        if ($CableType.Equals($fiberType, [System.StringComparison]::OrdinalIgnoreCase)) {
            return $true
        }
    }

    return $false
}

function Get-WorksheetMaxRow {
    param($Worksheet)

    if ($null -eq $Worksheet.Dimension) {
        return 0
    }

    return [int]$Worksheet.Dimension.End.Row
}

function Get-GuidelineFromKey {
    param([object]$Key)

    $normalized = Normalize-Key $Key
    if ($Script:GuidelineByKey.ContainsKey($normalized)) {
        return $Script:GuidelineByKey[$normalized]
    }
    return $null
}

function Get-CellValue {
    param(
        $Worksheet,
        [int]$Row,
        [int]$Column
    )

    $value = $Worksheet.Cells[$Row, $Column].Value
    if ($null -eq $value) { return $null }
    if ($value -is [string] -and [string]::IsNullOrWhiteSpace($value)) { return $null }
    return $value
}

function Test-RowIsBlank {
    param(
        $Worksheet,
        [int]$Row,
        [int]$MaxColumn = 10
    )

    for ($col = 1; $col -le $MaxColumn; $col++) {
        $value = Get-CellValue -Worksheet $Worksheet -Row $Row -Column $col
        if ($null -ne $value -and "$value".Length -gt 0) {
            return $false
        }
    }
    return $true
}

function Test-ValidCableRun {
    param($Row)

    $fields = @(
        $Row.source_device_model,
        $Row.source_device_name,
        $Row.source_label,
        $Row.notes,
        $Row.dest_device_model,
        $Row.dest_device_name
    )

    foreach ($field in $fields) {
        if ($null -ne $field -and "$field".Length -gt 0) {
            return $true
        }
    }
    return $false
}

function New-OutputRow {
    param(
        [string]$RecordType,
        [string]$SheetName = '',
        [string]$TableType = '',
        [string]$Category = '',
        [string]$Color = '',
        $SortOrder = '',
        $SourceDeviceModel = '',
        $SourceDeviceName = '',
        $SourceLabel = '',
        $SourcePort = '',
        $Notes = '',
        $DestDeviceModel = '',
        $DestDeviceName = '',
        $DestPort = '',
        $PortType = '',
        $Vlan = '',
        $VlanAllowed = '',
        $PoE = '',
        $Rstp = '',
        $Status = '',
        $CableLength = '',
        $CableType = '',
        $ExcelRow = ''
    )

    [ordered]@{
        record_type            = $RecordType
        sheet_name             = $SheetName
        table_type             = $TableType
        cable_color_category   = $Category
        cable_color            = $Color
        category_sort_order    = $SortOrder
        source_device_model    = $SourceDeviceModel
        source_device_name     = $SourceDeviceName
        source_label           = $SourceLabel
        source_port            = $SourcePort
        notes                  = $Notes
        dest_device_model      = $DestDeviceModel
        dest_device_name       = $DestDeviceName
        dest_port              = $DestPort
        PortType               = $PortType
        VLAN                   = $Vlan
        'VLAN Allowed'         = $VlanAllowed
        PoE                    = $PoE
        RSTP                   = $Rstp
        Status                 = $Status
        cable_length           = $CableLength
        cable_type             = $CableType
        excel_row              = $ExcelRow
    }
}

function Get-DetectedTables {
    param($Worksheet)

    $tables = New-Object System.Collections.Generic.List[object]
    $maxRow = Get-WorksheetMaxRow -Worksheet $Worksheet

    for ($row = 1; $row -le $maxRow; $row++) {
        $headers = for ($col = 1; $col -le 11; $col++) {
            Get-CellValue -Worksheet $Worksheet -Row $row -Column $col
        }
        $joined = (($headers | Where-Object { $null -ne $_ }) -join ' ')

        if ($headers[0] -eq 'Device Model' -and $joined -match 'Cable Length' -and $joined -match 'AP Name/Notes') {
            if ($headers[1] -eq 'Device Name') {
                $tables.Add(@{ Type = 'standard'; HeaderRow = $row })
            }
            elseif ($headers[1] -eq 'AP Name/Notes') {
                $tables.Add(@{ Type = 'trunk_fiber'; HeaderRow = $row })
            }
        }

        if ($headers[0] -eq 'Cable' -and $headers[1] -eq 'Building/Room') {
            $tables.Add(@{ Type = 'power'; HeaderRow = $row })
        }
    }

    return $tables
}

function Get-StandardRowClassification {
    param(
        [object]$ColumnA,
        [object]$Notes
    )

    $explicit = Get-GuidelineFromKey $ColumnA
    if ($explicit) { return $explicit }

    $notesText = if ($null -eq $Notes) { '' } else { "$Notes".Trim() }
    $notesKey = Normalize-Key $notesText

    $fromNotes = Get-GuidelineFromKey $notesText
    if ($fromNotes) { return $fromNotes }

    if ($notesKey -match 'don' -and $notesKey -match 'punch') {
        return $Script:GuidelineByKey["don't punch down"]
    }
    if ($notesKey -match 'pc and voice') {
        return $Script:GuidelineByKey['data cable']
    }
    if ($notesText -match 'M934-MV\d+') {
        return $Script:GuidelineByKey['ap data']
    }
    if ($notesText -match 'M932-MR') {
        return $Script:GuidelineByKey['management']
    }
    foreach ($token in @('security', 'camera', 'cam ', 'cctv')) {
        if ($notesKey.Contains($token)) {
            return $Script:GuidelineByKey['security device/cameras']
        }
    }
    foreach ($token in @(' av ', 'audio', 'video', 'av equip')) {
        if ($notesKey.Contains($token)) {
            return $Script:GuidelineByKey['av equipment']
        }
    }
    if ($notesText.ToUpperInvariant().StartsWith('AV')) {
        return $Script:GuidelineByKey['av equipment']
    }
    foreach ($token in @('mgmt', 'management', 'oob', 'console')) {
        if ($notesKey.Contains($token)) {
            return $Script:GuidelineByKey['management']
        }
    }

    return @{ Category = 'Unclassified'; Color = ''; SortOrder = 99 }
}

function Get-TrunkFiberRowClassification {
    param(
        [object]$Notes,
        [object]$CableType
    )

    if (Test-FiberCableType -CableType $(if ($null -eq $CableType) { '' } else { "$CableType".Trim() })) {
        return $Script:GuidelineByKey['fiber']
    }

    $notesKey = Normalize-Key $Notes
    if ($notesKey.Contains('fiber')) {
        return $Script:GuidelineByKey['fiber']
    }

    return $Script:GuidelineByKey['trunk']
}

function Get-StandardTableRows {
    param(
        $Worksheet,
        [string]$SheetName,
        [int]$HeaderRow
    )

    $rows = New-Object System.Collections.Generic.List[object]
    $maxRow = Get-WorksheetMaxRow -Worksheet $Worksheet
    $row = $HeaderRow + 1
    $blankStreak = 0

    while ($row -le $maxRow) {
        if (Test-RowIsBlank -Worksheet $Worksheet -Row $row) {
            $blankStreak++
            if ($blankStreak -ge 3) { break }
            $row++
            continue
        }
        $blankStreak = 0

        $colA = Get-CellValue -Worksheet $Worksheet -Row $row -Column 1
        if ($colA -in @('Source', 'Device Model')) { break }

        $notes = Get-CellValue -Worksheet $Worksheet -Row $row -Column 5
        $guideline = Get-StandardRowClassification -ColumnA $colA -Notes $notes
        $categoryInColA = $null -ne (Get-GuidelineFromKey $colA)

        $candidate = New-OutputRow `
            -RecordType 'cable_run' `
            -SheetName $SheetName `
            -TableType 'standard' `
            -Category $guideline.Category `
            -Color $guideline.Color `
            -SortOrder $guideline.SortOrder `
            -SourceDeviceModel ($(if ($categoryInColA) { '' } else { $colA })) `
            -SourceDeviceName (Get-CellValue -Worksheet $Worksheet -Row $row -Column 2) `
            -SourceLabel (Get-CellValue -Worksheet $Worksheet -Row $row -Column 3) `
            -SourcePort (Get-CellValue -Worksheet $Worksheet -Row $row -Column 4) `
            -Notes $notes `
            -DestDeviceModel (Get-CellValue -Worksheet $Worksheet -Row $row -Column 6) `
            -DestDeviceName (Get-CellValue -Worksheet $Worksheet -Row $row -Column 7) `
            -DestPort (Get-CellValue -Worksheet $Worksheet -Row $row -Column 8) `
            -CableLength (Get-CellValue -Worksheet $Worksheet -Row $row -Column 9) `
            -ExcelRow $row

        if (Test-ValidCableRun $candidate) {
            $rows.Add($candidate)
        }
        $row++
    }

    return $rows
}

function Get-TrunkFiberTableRows {
    param(
        $Worksheet,
        [string]$SheetName,
        [int]$HeaderRow
    )

    $rows = New-Object System.Collections.Generic.List[object]
    $maxRow = Get-WorksheetMaxRow -Worksheet $Worksheet
    $row = $HeaderRow + 1
    $blankStreak = 0
    $hasCableLengthColumn = (Get-CellValue -Worksheet $Worksheet -Row $HeaderRow -Column 10) -eq 'Cable Length'

    while ($row -le $maxRow) {
        if (Test-RowIsBlank -Worksheet $Worksheet -Row $row) {
            $blankStreak++
            if ($blankStreak -ge 3) { break }
            $row++
            continue
        }
        $blankStreak = 0

        $colA = Get-CellValue -Worksheet $Worksheet -Row $row -Column 1
        if ($colA -in @('Source', 'Device Model')) { break }

        $notes = Get-CellValue -Worksheet $Worksheet -Row $row -Column 2
        $cableType = Get-CellValue -Worksheet $Worksheet -Row $row -Column 9
        $cableLength = if ($hasCableLengthColumn) {
            Get-CellValue -Worksheet $Worksheet -Row $row -Column 10
        } else {
            ''
        }

        $guideline = Get-TrunkFiberRowClassification -Notes $notes -CableType $cableType
        $candidate = New-OutputRow `
            -RecordType 'cable_run' `
            -SheetName $SheetName `
            -TableType 'trunk_fiber' `
            -Category $guideline.Category `
            -Color $guideline.Color `
            -SortOrder $guideline.SortOrder `
            -SourceDeviceModel $colA `
            -SourceDeviceName (Get-CellValue -Worksheet $Worksheet -Row $row -Column 4) `
            -SourceLabel (Get-CellValue -Worksheet $Worksheet -Row $row -Column 3) `
            -SourcePort (Get-CellValue -Worksheet $Worksheet -Row $row -Column 5) `
            -Notes $notes `
            -DestDeviceModel (Get-CellValue -Worksheet $Worksheet -Row $row -Column 6) `
            -DestDeviceName (Get-CellValue -Worksheet $Worksheet -Row $row -Column 7) `
            -DestPort (Get-CellValue -Worksheet $Worksheet -Row $row -Column 8) `
            -CableLength $cableLength `
            -CableType $cableType `
            -ExcelRow $row

        if (Test-ValidCableRun $candidate) {
            $rows.Add($candidate)
        }
        $row++
    }

    return $rows
}

function Get-PowerTableRows {
    param(
        $Worksheet,
        [string]$SheetName,
        [int]$HeaderRow
    )

    $rows = New-Object System.Collections.Generic.List[object]
    $maxRow = Get-WorksheetMaxRow -Worksheet $Worksheet

    for ($row = $HeaderRow + 1; $row -le $maxRow; $row++) {
        if (Test-RowIsBlank -Worksheet $Worksheet -Row $row -MaxColumn 14) {
            continue
        }

        $cable = Get-CellValue -Worksheet $Worksheet -Row $row -Column 1
        if ($null -eq $cable -or $cable -eq 'Cable') {
            continue
        }

        $building = Get-CellValue -Worksheet $Worksheet -Row $row -Column 2
        $location = Get-CellValue -Worksheet $Worksheet -Row $row -Column 3
        $notes = ("$building / $location").Trim(' /')

        $candidate = New-OutputRow `
            -RecordType 'cable_run' `
            -SheetName $SheetName `
            -TableType 'power' `
            -Category 'Power' `
            -Color '' `
            -SortOrder 100 `
            -SourceDeviceModel (Get-CellValue -Worksheet $Worksheet -Row $row -Column 4) `
            -SourceDeviceName (Get-CellValue -Worksheet $Worksheet -Row $row -Column 5) `
            -SourceLabel (Get-CellValue -Worksheet $Worksheet -Row $row -Column 6) `
            -SourcePort (Get-CellValue -Worksheet $Worksheet -Row $row -Column 7) `
            -Notes $notes `
            -DestDeviceModel (Get-CellValue -Worksheet $Worksheet -Row $row -Column 11) `
            -DestDeviceName (Get-CellValue -Worksheet $Worksheet -Row $row -Column 12) `
            -DestPort (Get-CellValue -Worksheet $Worksheet -Row $row -Column 13) `
            -CableType (Get-CellValue -Worksheet $Worksheet -Row $row -Column 8) `
            -ExcelRow $row

        if (Test-ValidCableRun $candidate) {
            $rows.Add($candidate)
        }
    }

    return $rows
}

function Get-IngestedCableRuns {
    param([string]$Path)

    $excel = Open-ExcelPackage -Path $Path
    $parsedRows = New-Object System.Collections.Generic.List[object]

    try {
        foreach ($worksheet in $excel.Workbook.Worksheets) {
            $sheetName = $worksheet.Name
            $tables = Get-DetectedTables -Worksheet $worksheet

            foreach ($table in $tables) {
                switch ($table.Type) {
                    'standard' {
                        $tableRows = Get-StandardTableRows -Worksheet $worksheet -SheetName $sheetName -HeaderRow $table.HeaderRow
                    }
                    'trunk_fiber' {
                        $tableRows = Get-TrunkFiberTableRows -Worksheet $worksheet -SheetName $sheetName -HeaderRow $table.HeaderRow
                    }
                    'power' {
                        $tableRows = Get-PowerTableRows -Worksheet $worksheet -SheetName $sheetName -HeaderRow $table.HeaderRow
                    }
                    default {
                        $tableRows = @()
                    }
                }

                foreach ($tableRow in $tableRows) {
                    $parsedRows.Add($tableRow) | Out-Null
                }
            }
        }
    }
    finally {
        Close-ExcelPackage $excel -NoSave
    }

    return $parsedRows
}

function Get-GroupedCableRunOutput {
    param($ParsedRows)

    $groupedRows = New-Object System.Collections.Generic.List[object]
    $knownCategories = $Script:CableColorGuidelines | ForEach-Object { $_.Category }

    foreach ($guideline in $Script:CableColorGuidelines) {
        $categoryRows = @(
            $ParsedRows |
                Where-Object {
                    $_.record_type -eq 'cable_run' -and
                    $_.cable_color_category -eq $guideline.Category
                } |
                Sort-Object sheet_name, @{
                    Expression = {
                        if ($null -eq $_.excel_row -or "$($_.excel_row)" -eq '') { 0 }
                        else { [int]$_.excel_row }
                    }
                }
        )

        foreach ($categoryRow in $categoryRows) {
            $groupedRows.Add($categoryRow) | Out-Null
        }
    }

    $extras = @(
        $ParsedRows |
            Where-Object {
                $_.record_type -eq 'cable_run' -and
                ($knownCategories -notcontains $_.cable_color_category)
            } |
            Sort-Object category_sort_order, sheet_name, @{
                Expression = {
                    if ($null -eq $_.excel_row -or "$($_.excel_row)" -eq '') { 0 }
                    else { [int]$_.excel_row }
                }
            }
    )

    if ($extras.Count -gt 0) {
        foreach ($extra in $extras) {
            $groupedRows.Add($extra) | Out-Null
        }
    }

    return $groupedRows
}

Initialize-GuidelineLookup

$parsedRows = Get-IngestedCableRuns -Path $InputPath
$outputRows = Get-GroupedCableRunOutput -ParsedRows $parsedRows
$outputObjects = foreach ($row in $outputRows) {
    [PSCustomObject]$row
}

$outputObjects | Select-Object $Script:OutputColumns | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8

$runCounts = $outputObjects |
    Group-Object cable_color_category |
    ForEach-Object {
        [PSCustomObject]@{
            Name     = $_.Name
            RunCount = $_.Count
        }
    }

Write-Host "Wrote $($outputObjects.Count) rows to $OutputPath"
Write-Host 'Cable runs by category:'
foreach ($guideline in $Script:CableColorGuidelines) {
    $match = $runCounts | Where-Object { $_.Name -eq $guideline.Category } | Select-Object -First 1
    $count = if ($null -eq $match) { 0 } else { $match.RunCount }
    Write-Host ("  {0} ({1}): {2}" -f $guideline.Category, $guideline.Color, $count)
}
$knownCategoryNames = $Script:CableColorGuidelines | ForEach-Object { $_.Category }
foreach ($entry in ($runCounts | Where-Object { $knownCategoryNames -notcontains $_.Name })) {
    Write-Host ("  {0}: {1}" -f $entry.Name, $entry.RunCount)
}