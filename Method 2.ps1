# Excel Password Cracking Method 2: Automated Hash Extraction and Cracking
# Uses office2john.py to extract the hash and Hashcat to crack it
# Requires Python and Hashcat, but can handle strong encryption if the password is in the wordlist or can be brute-forced
#
# ⚠️ LEGAL WARNING: Only use on files you own or have explicit authorisation to test
# See LEGAL_WARNING.md for complete terms and conditions
#
# Author: Simon Jackson
# Date: 2026-02-11

# Import common functions
. "$PSScriptRoot\Common-Functions.ps1"

param([string]$Excel="", [string]$Wordlist="rockyou.txt", [string]$AttackMode="0", [string]$Mask="?a?a?a?a?a?a")

if ([string]::IsNullOrWhiteSpace($Excel)) {
    Write-Host "Usage: .\Method 2.ps1 -Excel 'path\to\file.xlsx' [-Wordlist 'wordlist.txt'] [-AttackMode '0'] [-Mask '?a?a?a?a?a?a']" -ForegroundColor Yellow
    Write-Host "AttackMode: 0=dictionary, 3=brute-force" -ForegroundColor Gray
    Write-Host "⚠️  Read LEGAL_WARNING.md before use" -ForegroundColor Red
    exit 1
}

try {
    Test-ExcelFile $Excel
} catch {
    Write-ErrorWithContext "Invalid Excel file" $_.Exception $Excel
    exit 1
}

Write-Progress "Initialising GPU-accelerated cracking"
Test-GPUAvailability | Out-Null

# Check if Python is installed
if (!(Get-Command python -ErrorAction SilentlyContinue)) {
    Write-Progress "Python not found, downloading portable version"
    $pythonZip = "python.zip"
    $success = Get-FileWithRetry $Global:Config.PythonUrl $pythonZip
    if (-not $success) {
        Write-ErrorWithContext "Failed to download Python" $null $Global:Config.PythonUrl
        exit 1
    }
    
    try {
        Expand-Archive -Path $pythonZip -DestinationPath "python" -Force
        $pythonExe = Join-Path $PWD "python\python.exe"
        Write-Host "🐍 Portable Python installed: $pythonExe" -ForegroundColor Green
    } catch {
        Write-ErrorWithContext "Failed to extract Python" $_.Exception
        exit 1
    }
} else {
    $pythonExe = "python"
    Write-Host "✅ Using system Python" -ForegroundColor Green
}

# Download office2john.py
Write-Progress "Downloading office2john.py"
$success = Get-FileWithRetry $Global:Config.Office2JohnUrl "office2john.py"
if (-not $success) {
    Write-ErrorWithContext "Failed to download office2john.py" $null $Global:Config.Office2JohnUrl
    exit 1
}

# Extract hash
Write-Output "Extracting hash from $Excel..."
& $pythonExe office2john.py $Excel > hash.txt
if (!(Test-Path "hash.txt") -or ((Get-Content "hash.txt") -eq "")) {
    Write-Output "Failed to extract hash. The file may not be encrypted or unsupported format."
    exit
}

# Download and extract Hashcat
Write-Output "Downloading Hashcat..."
$hashcatUrl = "https://hashcat.net/files/hashcat-6.2.6.7z"
$hashcatFile = "hashcat.7z"
Invoke-WebRequest -Uri $hashcatUrl -OutFile $hashcatFile

# Extract using 7z if available, else prompt
if (Get-Command 7z -ErrorAction SilentlyContinue) {
    7z x $hashcatFile
} else {
    Write-Output "7zip not found. Please extract $hashcatFile manually to 'hashcat-6.2.6' folder, then re-run."
    exit
}

$hashcatExe = Join-Path $PWD "hashcat-6.2.6\hashcat.exe"

# Check if wordlist exists for dictionary attack
if ($AttackMode -eq "0" -and !(Test-Path $Wordlist)) {
    Write-Output "Wordlist $Wordlist not found. Downloading rockyou.txt..."
    Invoke-WebRequest -Uri "https://github.com/brannondorsey/naive-hashcat/releases/download/data/rockyou.txt" -OutFile $Wordlist
}

# Run Hashcat
Write-Output "Starting password cracking..."
if ($AttackMode -eq "0") {
    & $hashcatExe -m 9600 hash.txt $Wordlist
} elseif ($AttackMode -eq "3") {
    & $hashcatExe -m 9600 -a 3 hash.txt $Mask
} else {
    Write-Output "Unsupported attack mode. Use 0 for dictionary, 3 for brute-force."
}

Write-Output "Cracking complete. Check hashcat.potfile for found passwords."