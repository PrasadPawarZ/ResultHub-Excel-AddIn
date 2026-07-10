#requires -Version 5.1
<#
Builds ResultHub.xlam from the source-controlled VBA modules and Ribbon XML.

Requirements:
- Microsoft Excel installed on Windows.
- Excel Trust Center setting enabled:
  File -> Options -> Trust Center -> Trust Center Settings -> Macro Settings ->
  "Trust access to the VBA project object model".
#>

[CmdletBinding()]
param(
    [string]$OutputPath = "..\dist\ResultHub.xlam"
)

$ErrorActionPreference = "Stop"

$projectRoot = Resolve-Path (Join-Path $PSScriptRoot "..")
$vbaFolder = Join-Path $projectRoot "vba"
$customUiPath = Join-Path $projectRoot "customUI\customUI14.xml"
if ([System.IO.Path]::IsPathRooted($OutputPath)) {
    $outputFullPath = [System.IO.Path]::GetFullPath($OutputPath)
}
else {
    $outputFullPath = [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot $OutputPath))
}
$outputFolder = Split-Path -Parent $outputFullPath
$tempOutputPath = Join-Path $outputFolder ("~ResultHub-" + [guid]::NewGuid().ToString("N") + ".xlam")

New-Item -ItemType Directory -Force -Path $outputFolder | Out-Null

$excel = $null
$workbook = $null
$suspendedExcelOpenEntries = @()

function Suspend-ExcelOpenEntries {
    param(
        [string]$TargetPath
    )

    $normalizedTarget = [System.IO.Path]::GetFullPath($TargetPath).Trim('"')
    $backups = @()
    $officeRoot = "HKCU:\Software\Microsoft\Office"
    if (-not (Test-Path $officeRoot)) {
        return $backups
    }

    foreach ($versionKey in Get-ChildItem $officeRoot -ErrorAction SilentlyContinue) {
        $optionsPath = Join-Path $versionKey.PSPath "Excel\Options"
        if (-not (Test-Path $optionsPath)) {
            continue
        }

        $properties = Get-ItemProperty -Path $optionsPath -ErrorAction SilentlyContinue
        foreach ($property in $properties.PSObject.Properties) {
            if ($property.Name -notlike "OPEN*") {
                continue
            }

            $value = [string]$property.Value
            $normalizedValue = $value.Trim().Trim('"')
            if ([string]::Compare($normalizedValue, $normalizedTarget, $true) -eq 0) {
                $backups += [pscustomobject]@{
                    Path = $optionsPath
                    Name = $property.Name
                    Value = $property.Value
                }
                Remove-ItemProperty -Path $optionsPath -Name $property.Name -ErrorAction SilentlyContinue
            }
        }
    }

    return $backups
}

function Restore-ExcelOpenEntries {
    param(
        [object[]]$Backups
    )

    foreach ($backup in $Backups) {
        Set-ItemProperty -Path $backup.Path -Name $backup.Name -Value $backup.Value
    }
}

try {
    $suspendedExcelOpenEntries = Suspend-ExcelOpenEntries -TargetPath $outputFullPath

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false

    $workbook = $excel.Workbooks.Add()
    $workbook.IsAddin = $true

    try {
        $vbProject = $workbook.VBProject
    }
    catch {
        throw "Excel blocked VBA project access. Enable 'Trust access to the VBA project object model' in Excel Trust Center, then rerun this script."
    }

    $moduleOrder = @(
        "modResultHubGlobals.bas",
        "modResultHubUtilities.bas",
        "modResultHubEngine.bas",
        "modResultHubSetup.bas",
        "modResultHubValidation.bas",
        "modResultHubImport.bas",
        "modResultHubAnalysis.bas",
        "modResultHubAI.bas",
        "modResultHubCharts.bas",
        "modResultHubDemo.bas",
        "modResultHubRibbon.bas"
    )

    foreach ($moduleName in $moduleOrder) {
        $modulePath = Join-Path $vbaFolder $moduleName
        if (-not (Test-Path $modulePath)) {
            throw "Missing VBA module: $modulePath"
        }
        [void]$vbProject.VBComponents.Import($modulePath)
    }

    # 55 = xlOpenXMLAddIn (.xlam). Save to a temporary file first so an
    # installed add-in path remains valid while Excel starts.
    $workbook.SaveAs($tempOutputPath, 55)
    $workbook.Close($false)
    $workbook = $null
}
finally {
    if ($workbook -ne $null) {
        $workbook.Close($false)
    }
    if ($excel -ne $null) {
        $excel.Quit()
    }
    Restore-ExcelOpenEntries -Backups $suspendedExcelOpenEntries
}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Get-ZipEntryText {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$EntryName
    )

    $entry = $Zip.GetEntry($EntryName)
    if ($null -eq $entry) {
        return $null
    }

    $stream = $entry.Open()
    try {
        $reader = [System.IO.StreamReader]::new($stream, [System.Text.Encoding]::UTF8)
        try {
            return $reader.ReadToEnd()
        }
        finally {
            $reader.Dispose()
        }
    }
    finally {
        $stream.Dispose()
    }
}

function Set-ZipEntryText {
    param(
        [System.IO.Compression.ZipArchive]$Zip,
        [string]$EntryName,
        [string]$Text
    )

    $entry = $Zip.GetEntry($EntryName)
    if ($null -ne $entry) {
        $entry.Delete()
    }

    $entry = $Zip.CreateEntry($EntryName)
    $stream = $entry.Open()
    try {
        $writer = [System.IO.StreamWriter]::new($stream, [System.Text.UTF8Encoding]::new($false))
        try {
            $writer.Write($Text)
        }
        finally {
            $writer.Dispose()
        }
    }
    finally {
        $stream.Dispose()
    }
}

$zip = [System.IO.Compression.ZipFile]::Open($tempOutputPath, [System.IO.Compression.ZipArchiveMode]::Update)
try {
    $customUiXml = Get-Content -LiteralPath $customUiPath -Raw
    Set-ZipEntryText -Zip $zip -EntryName "customUI/customUI14.xml" -Text $customUiXml

    $rels = Get-ZipEntryText -Zip $zip -EntryName "_rels/.rels"
    if ($rels -notmatch "customUI/customUI14\.xml") {
        $customUiRelationship = '<Relationship Id="RHCustomUI" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
        $rels = $rels -replace "</Relationships>", "$customUiRelationship</Relationships>"
        Set-ZipEntryText -Zip $zip -EntryName "_rels/.rels" -Text $rels
    }
}
finally {
    $zip.Dispose()
}

if (Test-Path $outputFullPath) {
    Remove-Item -LiteralPath $outputFullPath -Force
}
Move-Item -LiteralPath $tempOutputPath -Destination $outputFullPath
Write-Host "Created $outputFullPath"
