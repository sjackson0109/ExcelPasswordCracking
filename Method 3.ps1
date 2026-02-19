# Excel Password Cracking Method 3: COM-Based Brute Force
# Uses Excel COM objects to try passwords from a wordlist
# Faster than hashcat for short/weak passwords, but requires Excel installed
#
# ⚠️ LEGAL WARNING: Only use on files you own or have explicit authorization to test
# See LEGAL_WARNING.md for complete terms and conditions
#
# Author: Simon Jackson
# Date: 2026-02-11

# Import common functions
. "$PSScriptRoot\Common-Functions.ps1"

param([string]$Excel="", [string]$Wordlist="passwords.txt")

if ([string]::IsNullOrWhiteSpace($Excel)) {
    Write-Host "Usage: .\Method 3.ps1 -Excel 'path\to\file.xlsx' [-Wordlist 'wordlist.txt']" -ForegroundColor Yellow
    Write-Host "Wordlist should contain one password per line" -ForegroundColor Gray
    Write-Host "⚠️  Read LEGAL_WARNING.md before use" -ForegroundColor Red
    exit 1
}

try {
    Test-ExcelFile $Excel
} catch {
    Write-ErrorWithContext "Invalid Excel file" $_.Exception $Excel
    exit 1
}

# Check Excel availability
if (!(Test-SystemRequirements @("excel"))) {
    Write-ErrorWithContext "Microsoft Excel is required for this method" $null "Install Office or use Methods 1, 2, or 4"
    exit 1
}

# Get password list using common function
try {
    $passwords = Get-PasswordList $Wordlist
    Write-Host "📝 Loaded $($passwords.Count) passwords from wordlist" -ForegroundColor Blue
} catch {
    Write-ErrorWithContext "Failed to load password list" $_.Exception $Wordlist
    exit 1
}

# Initialize Excel with enhanced error handling
try {
    Write-Progress "Initializing Excel COM interface"
    $excelApp = New-Object -ComObject Excel.Application -ErrorAction Stop
    $excelApp.Visible = $false
    $excelApp.DisplayAlerts = $false
    $excelApp.ScreenUpdating = $false
    Write-Host "✅ Excel COM interface ready" -ForegroundColor Green
} catch {
    Write-ErrorWithContext "Failed to initialize Excel COM" $_.Exception "Ensure Excel is properly installed and accessible"
    exit 1
}
$excelApp = New-Object -ComObject Excel.Application
$excelApp.Visible = $false
$excelApp.DisplayAlerts = $false

$found = $false
foreach ($pass in $passwords) {
    Write-Output "Trying password: $pass"
    try {
        $workbook = $excelApp.Workbooks.Open($Excel, $false, $false, 5, $pass)
        if ($workbook) {
            Write-Output "SUCCESS! Password found: $pass" -ForegroundColor Green
            # Remove protection
            foreach ($sheet in $workbook.Sheets) {
                try { $sheet.Unprotect($pass) } catch {}
            }
            try { $workbook.Unprotect($pass) } catch {}
            # Save unprotected
            $outputPath = [IO.Path]::ChangeExtension($Excel, "_Cracked.xlsx")
            $workbook.SaveAs($outputPath, 51)  # 51 = xlWorkbookNormal
            $workbook.Close($false)
            $found = $true
            break
        }
    } catch {
        # Password wrong, continue
    }
}

$excelApp.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excelApp) | Out-Null

if ($found) {
    Write-Output "File saved as: $outputPath"
} else {
    Write-Output "Password not found in wordlist."
}