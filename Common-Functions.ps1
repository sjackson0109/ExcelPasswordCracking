# Common Functions and Configuration
# Shared utilities for Excel Password Cracking methods
# Author: Simon Jackson
# Date: 2026-02-11

# Configuration - Update URLs as needed
$Global:Config = @{
    RockyouUrl = "https://github.com/brannondorsey/naive-hashcat/releases/download/data/rockyou.txt"
    Office2JohnUrl = "https://raw.githubusercontent.com/openwall/john/bleeding-jumbo/contrib/office2john.py"
    HashcatUrl = "https://hashcat.net/files/hashcat-6.2.6.7z"
    PythonUrl = "https://www.python.org/ftp/python/3.11.5/python-3.11.5-embed-amd64.zip"
    GetPipUrl = "https://bootstrap.pypa.io/get-pip.py"
}

# Enhanced error handling function
function Write-ErrorWithContext {
    param(
        [string]$Message,
        [Exception]$Exception = $null,
        [string]$Context = ""
    )
    
    Write-Host "❌ ERROR: $Message" -ForegroundColor Red
    if ($Context) { Write-Host "   Context: $Context" -ForegroundColor Yellow }
    if ($Exception) { Write-Host "   Details: $($Exception.Message)" -ForegroundColor Gray }
}

# Progress indicator
function Write-Progress {
    param([string]$Status, [int]$PercentComplete = -1)
    
    if ($PercentComplete -ge 0) {
        Write-Host "⏳ $Status ($PercentComplete%)" -ForegroundColor Cyan
    } else {
        Write-Host "⏳ $Status" -ForegroundColor Cyan
    }
}

# Validate file exists and is readable
function Test-ExcelFile {
    param([string]$FilePath)
    
    if ([string]::IsNullOrWhiteSpace($FilePath)) {
        throw "File path cannot be empty"
    }
    
    if (!(Test-Path $FilePath)) {
        throw "File not found: $FilePath"
    }
    
    $file = Get-Item $FilePath
    if ($file.Length -eq 0) {
        throw "File is empty: $FilePath"
    }
    
    $extension = [System.IO.Path]::GetExtension($FilePath).ToLower()
    $validExtensions = @('.xlsx', '.xls', '.xlsm', '.xlsb')
    if ($extension -notin $validExtensions) {
        Write-Warning "File extension '$extension' is not a typical Excel format. Supported: $($validExtensions -join ', ')"
    }
    
    return $true
}

# Download file with retry logic and progress
function Get-FileWithRetry {
    param(
        [string]$Url,
        [string]$OutputPath,
        [int]$MaxRetries = 3,
        [int]$TimeoutSeconds = 30
    )
    
    for ($i = 1; $i -le $MaxRetries; $i++) {
        try {
            Write-Progress "Downloading $(Split-Path $OutputPath -Leaf) (Attempt $i/$MaxRetries)"
            
            $webClient = New-Object System.Net.WebClient
            $webClient.DownloadFile($Url, $OutputPath)
            $webClient.Dispose()
            
            if (Test-Path $OutputPath) {
                Write-Host "✅ Download completed: $OutputPath" -ForegroundColor Green
                return $true
            }
        }
        catch {
            Write-ErrorWithContext "Download failed (attempt $i/$MaxRetries)" $_.Exception $Url
            if ($i -lt $MaxRetries) {
                Start-Sleep -Seconds (2 * $i)  # Exponential backoff
            }
        }
    }
    
    return $false
}

# Check system requirements
function Test-SystemRequirements {
    param([string[]]$RequiredSoftware)
    
    $missing = @()
    
    foreach ($software in $RequiredSoftware) {
        switch ($software.ToLower()) {
            "excel" {
                try {
                    $excel = New-Object -ComObject Excel.Application -ErrorAction Stop
                    $excel.Quit()
                    Write-Host "✅ Excel COM available" -ForegroundColor Green
                }
                catch {
                    $missing += "Microsoft Excel"
                }
            }
            "python" {
                if (!(Get-Command python -ErrorAction SilentlyContinue)) {
                    $missing += "Python"
                } else {
                    Write-Host "✅ Python available" -ForegroundColor Green
                }
            }
            "7zip" {
                if (!(Get-Command 7z -ErrorAction SilentlyContinue)) {
                    $missing += "7-Zip"
                } else {
                    Write-Host "✅ 7-Zip available" -ForegroundColor Green
                }
            }
        }
    }
    
    if ($missing.Count -gt 0) {
        Write-Warning "Missing requirements: $($missing -join ', ')"
        return $false
    }
    
    return $true
}

# GPU detection with enhanced checking
function Test-GPUAvailability {
    $gpuInfo = @{
        Available = $false
        Type = "None"
        Details = ""
    }

    # Check for CUDA (NVIDIA)
    try {
        $cudaVersion = & nvidia-smi --query-gpu=driver_version --format=csv,noheader,nounits 2>$null
        if ($cudaVersion) {
            $gpuInfo.Available = $true
            $gpuInfo.Type = "CUDA"
            $gpuInfo.Details = "NVIDIA driver version: $cudaVersion"
            Write-Host "✅ CUDA GPU detected ($($gpuInfo.Details))" -ForegroundColor Green
        }
    } catch {
        # CUDA not available
    }

    # Check for OpenCL if CUDA not found
    if (-not $gpuInfo.Available) {
        try {
            Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public class OpenCL {
    [DllImport("OpenCL.dll")]
    public static extern int clGetPlatformIDs(uint num_entries, IntPtr platforms, out uint num_platforms);
}
"@
            $numPlatforms = 0
            $result = [OpenCL]::clGetPlatformIDs(0, [IntPtr]::Zero, [ref]$numPlatforms)
            if ($result -eq 0 -and $numPlatforms -gt 0) {
                $gpuInfo.Available = $true
                $gpuInfo.Type = "OpenCL"
                $gpuInfo.Details = "$numPlatforms platform(s)"
                Write-Host "✅ OpenCL GPU detected ($($gpuInfo.Details))" -ForegroundColor Green
            }
        } catch {
            # OpenCL not available
        }
    }

    if (-not $gpuInfo.Available) {
        Write-Host "⚠️ No GPU acceleration detected. Performance may be limited." -ForegroundColor Yellow
    }

    return $gpuInfo
}

# Create secure temporary directory
function New-TempWorkspace {
    param([string]$Prefix = "ExcelCrack")
    
    do {
        $tempPath = Join-Path $env:TEMP "$Prefix_$(Get-Random)"
    } while (Test-Path $tempPath)
    
    New-Item -ItemType Directory -Path $tempPath -Force | Out-Null
    Write-Host "📁 Created workspace: $tempPath" -ForegroundColor Blue
    
    # Register cleanup on exit
    Register-EngineEvent PowerShell.Exiting -Action {
        if (Test-Path $tempPath) {
            Remove-Item $tempPath -Recurse -Force -ErrorAction SilentlyContinue
        }
    } | Out-Null
    
    return $tempPath
}

# Enhanced password list management
function Get-PasswordList {
    param([string]$WordlistPath)
    
    if (!(Test-Path $WordlistPath)) {
        Write-Progress "Creating default password list"
        
        # Create comprehensive default list
        $defaultPasswords = @(
            # Common passwords
            "password", "123456", "123456789", "qwerty", "abc123", "password123",
            "admin", "letmein", "welcome", "monkey", "1234567890", "iloveyou",
            "princess", "rockyou", "1234567", "12345678", "password1", "123123",
            "football", "baseball", "master", "jordan", "dragon", "sunshine",
            
            # Excel-specific common passwords
            "excel", "spreadsheet", "data", "budget", "financial", "report",
            "confidential", "private", "secure", "protected", "locked",
            
            # Date-based patterns (current year variations)
            "2026", "password2026", "excel2026", "data2026",
            
            # Simple patterns
            "111111", "000000", "123321", "654321", "qwertyuiop",
            "asdfghjkl", "zxcvbnm", "password!", "Password1"
        )
        
        $defaultPasswords | Out-File -FilePath $WordlistPath -Encoding UTF8
        Write-Host "📝 Created default password list: $WordlistPath" -ForegroundColor Blue
    }
    
    return Get-Content $WordlistPath -ErrorAction Stop
}