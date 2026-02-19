# Excel Password Cracking Method 1: XML Manipulation
# Works by treating the XLSX file as a ZIP archive and removing protection tags from the XML
# Only works for sheet/workbook protection, not for strong encryption. Fast and doesn't require Excel installed.
#
# ⚠️ LEGAL WARNING: Only use on files you own or have explicit authorisation to test
# See LEGAL_WARNING.md for complete terms and conditions
#
# Author: Simon Jackson
# Date: 2026-02-11

# Import common functions
. "$PSScriptRoot\Common-Functions.ps1"

param([string]$Excel="")

if ([string]::IsNullOrWhiteSpace($Excel)) {
    Write-Host "Usage: .\Method 1.ps1 -Excel 'path\to\file.xlsx'" -ForegroundColor Yellow
    Write-Host "Removes worksheet and workbook protection from unprotected XLSX files" -ForegroundColor Gray
    Write-Host "⚠️  Read LEGAL_WARNING.md before use" -ForegroundColor Red
    exit 1
}

try {
    Test-ExcelFile $Excel
} catch {
    Write-ErrorWithContext "Invalid Excel file" $_.Exception $Excel
    exit 1
}

$ExcelName = Split-Path -Path $Excel -Leaf
$ExcelTempDir = New-TempWorkspace "Method1"
$ExcelFileSaved = Join-Path $PWD ($ExcelName -replace '\.xlsx$', '_unprotected.xlsx')

if (Test-Path $ExcelFileSaved) {
    Remove-Item $ExcelFileSaved -Force
    Write-Host "🗑️ Removed existing output file" -ForegroundColor Gray
}

Write-Progress "Starting XML manipulation method"

Add-Type -A System.IO.Compression.FileSystem
try {
    Write-Progress "Extracting XLSX archive"
    [IO.Compression.ZipFile]::ExtractToDirectory($Excel, $ExcelTempDir)
    Write-Host "✅ Successfully extracted XLSX archive" -ForegroundColor Green
} catch {
    Write-ErrorWithContext "Failed to extract ZIP archive" $_.Exception "File may be binary encoded, corrupted, or password-protected"
    Remove-Item $ExcelTempDir -Recurse -Force -ErrorAction SilentlyContinue
    exit 1
}

# Function to remove protection from XML
function Remove-Protection {
    param([string]$XmlPath, [string[]]$TagsToRemove)
    if (Test-Path $XmlPath) {
        try {
            $doc = [xml](Get-Content $XmlPath)
            $root = $doc.DocumentElement
            foreach ($tag in $TagsToRemove) {
                $nodes = $root.SelectNodes("//$tag")
                foreach ($node in $nodes) {
                    [void]$node.ParentNode.RemoveChild($node)
                }
            }
            $doc.Save($XmlPath)
        } catch {
            Write-Output "Warning: Failed to process $XmlPath - $($_.Exception.Message)"
        }
    }
}

# Remove sheet protection from all worksheets
$worksheetsDir = Join-Path $ExcelTempDir "xl\worksheets"
if (Test-Path $worksheetsDir) {
    Get-ChildItem $worksheetsDir -Filter "sheet*.xml" | ForEach-Object {
        Remove-Protection -XmlPath $_.FullName -TagsToRemove "sheetProtection"
    }
}

# Remove workbook protection
$workbookXml = Join-Path $ExcelTempDir "xl\workbook.xml"
Remove-Protection -XmlPath $workbookXml -TagsToRemove "workbookProtection"

# Function to repackage the XLSX
function Repackage-Xlsx {
    param([string]$SourceDir, [string]$OutputFile)
    try {
        [System.IO.Compression.ZipFile]::CreateFromDirectory($SourceDir, $OutputFile)
        Write-Output "Success: Unprotected file saved as $OutputFile"
    } catch {
        Write-Output "Failed to repackage the XLSX file."
        Write-Output "Error: $($_.Exception.Message)"
        throw "Repackaging failed"
    }
}

Repackage-Xlsx -SourceDir $ExcelTempDir -OutputFile $ExcelFileSaved

[Environment]::Exit(200)

