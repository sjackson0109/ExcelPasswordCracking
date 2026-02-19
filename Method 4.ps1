# Excel Password Cracking Method 4: Python-Based Brute Force for Binary XLS Files
# Uses Python with msoffice-crypt library to try passwords on binary XLS files
# Useful for older Excel files, performs brute force directly without hashing

param([string]$Excel="", [string]$Wordlist="passwords.txt")

If ($Excel -eq "" -or !(Test-Path $Excel)) {
    Write-Output "Usage: .\Method 4.ps1 -Excel 'path\to\file.xls' [-Wordlist 'wordlist.txt']"
    Write-Output "Requires Python and will install msoffice-crypt if needed"
    exit
}

# Check if Python is installed
if (!(Get-Command python -ErrorAction SilentlyContinue)) {
    Write-Output "Python is not installed. Attempting to download portable Python..."
    $pythonUrl = "https://www.python.org/ftp/python/3.11.5/python-3.11.5-embed-amd64.zip"
    $pythonZip = "python.zip"
    Invoke-WebRequest -Uri $pythonUrl -OutFile $pythonZip
    Expand-Archive -Path $pythonZip -DestinationPath "python"
    $pythonExe = Join-Path $PWD "python\python.exe"
    $pipExe = Join-Path $PWD "python\Scripts\pip.exe"
    Write-Output "Portable Python downloaded. Installing pip..."
    # For embeddable Python, pip may need to be installed
    Invoke-WebRequest -Uri "https://bootstrap.pypa.io/get-pip.py" -OutFile "get-pip.py"
    & $pythonExe get-pip.py --no-warn-script-location
} else {
    $pythonExe = "python"
    $pipExe = "pip"
}

# Install msoffice-crypt
Write-Output "Installing msoffice-crypt..."
& $pipExe install msoffice-crypt

# Create Python script for cracking
$pythonScript = @"
import sys
from msoffice_crypt import OfficeFile

def crack_password(file_path, wordlist_path):
    with open(wordlist_path, 'r', encoding='utf-8', errors='ignore') as f:
        passwords = f.read().splitlines()

    for password in passwords:
        try:
            office_file = OfficeFile.open(file_path, password=password)
            print(f"SUCCESS: Password found: {password}")
            # Save unprotected
            output_path = file_path.rsplit('.', 1)[0] + '_cracked.' + file_path.rsplit('.', 1)[1]
            with open(output_path, 'wb') as out:
                office_file.write(out)
            print(f"Unprotected file saved as: {output_path}")
            return True
        except:
            continue
    print("Password not found in wordlist.")
    return False

if __name__ == "__main__":
    crack_password(sys.argv[1], sys.argv[2])
"@

$pythonScript | Out-File -FilePath "crack_xls.py" -Encoding UTF8

# Create default wordlist if not exists
if (!(Test-Path $Wordlist)) {
    Write-Output "Downloading rockyou.txt wordlist..."
    try {
        Invoke-WebRequest -Uri "https://github.com/brannondorsey/naive-hashcat/releases/download/data/rockyou.txt" -OutFile $Wordlist
    } catch {
        Write-Output "Failed to download wordlist. Creating small default list..."
        @(
            "password",
            "123456",
            "123456789",
            "qwerty",
            "abc123",
            "password123",
            "admin",
            "letmein",
            "welcome",
            "monkey",
            "1234567890",
            "iloveyou",
            "princess",
            "rockyou",
            "1234567",
            "12345678",
            "password1",
            "123123",
            "football",
            "baseball"
        ) | Out-File -FilePath $Wordlist -Encoding UTF8
    }
}

Write-Output "Starting password cracking with Python..."
& $pythonExe crack_xls.py $Excel $Wordlist 

