# Function to check GPU availability
function Test-GPUAvailability {
    $gpuAvailable = $false
    $gpuType = "None"

    # Check for CUDA (NVIDIA)
    try {
        $cudaVersion = & nvidia-smi --query-gpu=driver_version --format=csv,noheader,nounits 2>$null
        if ($cudaVersion) {
            $gpuType = "CUDA"
            $gpuAvailable = $true
            Write-Output "CUDA GPU detected (NVIDIA driver version: $cudaVersion)"
        }
    } catch {
        # CUDA not available
    }

    # Check for OpenCL
    if (-not $gpuAvailable) {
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
                $gpuType = "OpenCL"
                $gpuAvailable = $true
                Write-Output "OpenCL GPU detected ($numPlatforms platforms)"
            }
        } catch {
            # OpenCL not available
        }
    }

    if (-not $gpuAvailable) {
        Write-Output "No GPU acceleration available. Attempting to install CUDA Toolkit..."
        try {
            if (Get-Command winget -ErrorAction SilentlyContinue) {
                winget install --id=Nvidia.CUDA --version 12.0 --accept-source-agreements --accept-package-agreements
                Write-Output "CUDA Toolkit installed. Please restart and re-run for GPU acceleration."
            } else {
                Write-Output "winget not available. Please manually install CUDA Toolkit from https://developer.nvidia.com/cuda-downloads"
            }
        } catch {
            Write-Output "Failed to install CUDA. Please install manually."
        }

        # Try to install .NET GPU library
        try {
            Install-Package CUDA.NET -ProviderName NuGet -Force
            Write-Output "CUDA.NET library installed for GPU hash computation."
        } catch {
            Write-Output "Could not install CUDA.NET. GPU acceleration not available."
        }
    }

    return @{Available = $gpuAvailable; Type = $gpuType}
}

# Check GPU at start
$gpuInfo = Test-GPUAvailability if needed

param([string]$Excel="", [int]$Threads=4)

If ($Excel -eq "" -or !(Test-Path $Excel)) {
    Write-Output "Usage: .\Method 5.ps1 -Excel 'path\to\file.xlsx' [-Threads 4]"
    Write-Output "Cracks worksheet and workbook passwords using multi-threaded brute-force"
    Write-Output "Note: File must not have password protection to open"
    exit
}

Add-Type -A System.IO.Compression.FileSystem

# Extract to temp directory
$tempDir = Join-Path $PWD "temp"
If (Test-Path $tempDir) { Remove-Item $tempDir -Recurse }
[IO.Compression.ZipFile]::ExtractToDirectory($Excel, $tempDir)

# Function to compute Excel password hash
function Get-ExcelPasswordHash {
    param([string]$password)
    $pwd = $password.ToUpper()
    $hash = 0
    foreach ($char in $pwd.ToCharArray()) {
        $hash = ($hash -shl 1) + [int]$char
        $hash = $hash -band 0xFFFF  # Keep 16-bit
    }
    return $hash
}

# Find protected sheets and workbook
$xlDir = Join-Path $tempDir "xl"
$worksheetsDir = Join-Path $xlDir "worksheets"
$workbookXml = Join-Path $xlDir "workbook.xml"

$targets = @()

# Check worksheets
if (Test-Path $worksheetsDir) {
    Get-ChildItem $worksheetsDir -Filter "sheet*.xml" | ForEach-Object {
        $xml = [xml](Get-Content $_.FullName)
        $protection = $xml.worksheet.sheetProtection
        if ($protection -and $protection.password) {
            $targets += @{
                Type = "Sheet"
                Name = $_.BaseName
                Hash = [convert]::ToInt32($protection.password, 16)
                File = $_.FullName
            }
        }
    }
}

# Check workbook
if (Test-Path $workbookXml) {
    $xml = [xml](Get-Content $workbookXml)
    $protection = $xml.workbook.workbookProtection
    if ($protection -and $protection.password) {
        $targets += @{
            Type = "Workbook"
            Name = "Workbook"
            Hash = [convert]::ToInt32($protection.password, 16)
            File = $workbookXml
        }
    }
}

if ($targets.Count -eq 0) {
    Write-Output "No password-protected worksheets or workbook found."
    Remove-Item $tempDir -Recurse
    exit
}

Write-Output "Found $($targets.Count) protected items. Starting multi-threaded cracking with $Threads threads..."

# Multi-threaded cracking function
function Crack-Passwords {
    param($targets, $threadId, $start, $end)

    $results = @()
    for ($pwd = $start; $pwd -le $end; $pwd++) {
        $hash = Get-ExcelPasswordHash ([string]$pwd)
        foreach ($target in $targets) {
            if ($target.Hash -eq $hash) {
                $results += @{
                    Type = $target.Type
                    Name = $target.Name
                    Password = $pwd
                    File = $target.File
                }
            }
        }
    }
    return $results
}

# Split work among threads
$rangeSize = [math]::Ceiling(65536 / $Threads)
$runspaces = @()

for ($i = 0; $i -lt $Threads; $i++) {
    $start = $i * $rangeSize
    $end = [math]::Min(($i + 1) * $rangeSize - 1, 65535)

    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.Open()
    $runspace.SessionStateProxy.SetVariable("targets", $targets)

    $powershell = [powershell]::Create()
    $powershell.Runspace = $runspace
    $powershell.AddScript({
        param($targets, $threadId, $start, $end)
        function Get-ExcelPasswordHash {
            param([string]$password)
            $pwd = $password.ToUpper()
            $hash = 0
            foreach ($char in $pwd.ToCharArray()) {
                $hash = ($hash -shl 1) + [int]$char
                $hash = $hash -band 0xFFFF
            }
            return $hash
        }
        $results = @()
        for ($pwd = $start; $pwd -le $end; $pwd++) {
            $hash = Get-ExcelPasswordHash ([string]$pwd)
            foreach ($target in $targets) {
                if ($target.Hash -eq $hash) {
                    $results += @{
                        Type = $target.Type
                        Name = $target.Name
                        Password = $pwd
                        File = $target.File
                    }
                }
            }
        }
        return $results
    }).AddArgument($targets).AddArgument($i).AddArgument($start).AddArgument($end)

    $runspaces += @{
        PowerShell = $powershell
        Handle = $powershell.BeginInvoke()
    }
}

# Collect results
$foundPasswords = @()
foreach ($rs in $runspaces) {
    $result = $rs.PowerShell.EndInvoke($rs.Handle)
    $foundPasswords += $result
    $rs.PowerShell.Dispose()
    $rs.PowerShell.Runspace.Close()
}

# Remove protections and save
if ($foundPasswords.Count -gt 0) {
    foreach ($pwd in $foundPasswords) {
        Write-Output "Found: $($pwd.Type) '$($pwd.Name)' password: $($pwd.Password)"
        # Remove protection from XML
        $xml = [xml](Get-Content $pwd.File)
        if ($pwd.Type -eq "Sheet") {
            $xml.worksheet.sheetProtection | Where-Object { $_ } | ForEach-Object { $_.ParentNode.RemoveChild($_) }
        } else {
            $xml.workbook.workbookProtection | Where-Object { $_ } | ForEach-Object { $_.ParentNode.RemoveChild($_) }
        }
        $xml.Save($pwd.File)
    }

    # Repackage
    $outputPath = [IO.Path]::ChangeExtension($Excel, "_cracked.xlsx")
    [System.IO.Compression.ZipFile]::CreateFromDirectory($tempDir, $outputPath)
    Write-Output "Unprotected file saved as: $outputPath"
} else {
    Write-Output "No passwords found in range 0-65535."
}

Remove-Item $tempDir -Recurse
