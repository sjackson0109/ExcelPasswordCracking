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
$gpuInfo = Test-GPUAvailability

param([string]$Excel="", [int]$Threads=4, [int]$MaxPassword=65535)

If ($Excel -eq "" -or !(Test-Path $Excel)) {
    Write-Output "Usage: .\Method 6.ps1 -Excel 'path\to\file.xlsm' [-Threads 4] [-MaxPassword 65535]"
    Write-Output "Cracks VBA project passwords using multi-threaded brute-force"
    Write-Output "Note: File must not have password protection to open"
    exit
}

# Check if VBA project is protected (quick check with one instance)
$excelApp = New-Object -ComObject Excel.Application
$excelApp.Visible = $false
$excelApp.DisplayAlerts = $false

try {
    $workbook = $excelApp.Workbooks.Open($Excel)
} catch {
    Write-Output "Failed to open $Excel. It may be password-protected at file level."
    $excelApp.Quit()
    exit
}

$vbProj = $workbook.VBProject
if (-not $vbProj.Protection) {
    Write-Output "VBA project is not protected."
    $workbook.Close($false)
    $excelApp.Quit()
    exit
}

$workbook.Close($false)
$excelApp.Quit()

Write-Output "VBA project is protected. Starting multi-threaded brute-force (0-$MaxPassword) with $Threads threads..."

# Multi-threaded cracking using runspaces with separate Excel instances
$rangeSize = [math]::Ceiling(($MaxPassword + 1) / $Threads)
$runspaces = @()

for ($i = 0; $i -lt $Threads; $i++) {
    $start = $i * $rangeSize
    $end = [math]::Min(($i + 1) * $rangeSize - 1, $MaxPassword)

    $runspace = [runspacefactory]::CreateRunspace()
    $runspace.Open()
    $runspace.SessionStateProxy.SetVariable("Excel", $Excel)

    $powershell = [powershell]::Create()
    $powershell.Runspace = $runspace
    $powershell.AddScript({
        param($excelPath, $startPwd, $endPwd)
        $excelApp = New-Object -ComObject Excel.Application
        $excelApp.Visible = $false
        $excelApp.DisplayAlerts = $false

        try {
            $workbook = $excelApp.Workbooks.Open($excelPath)
            $vbProj = $workbook.VBProject

            for ($pwd = $startPwd; $pwd -le $endPwd; $pwd++) {
                try {
                    $vbProj.Unprotect([string]$pwd)
                    if (-not $vbProj.Protection) {
                        $workbook.Close($false)
                        $excelApp.Quit()
                        return $pwd
                    }
                } catch {
                    # Wrong password
                }
            }
        } catch {
            # Error opening
        } finally {
            if ($workbook) { $workbook.Close($false) }
            $excelApp.Quit()
        }
        return $null
    }).AddArgument($Excel).AddArgument($start).AddArgument($end)

    $runspaces += @{
        PowerShell = $powershell
        Handle = $powershell.BeginInvoke()
    }
}

# Wait for results
$foundPassword = $null
foreach ($rs in $runspaces) {
    $result = $rs.PowerShell.EndInvoke($rs.Handle)
    if ($result -ne $null) {
        $foundPassword = $result
        break
    }
    $rs.PowerShell.Dispose()
    $rs.PowerShell.Runspace.Close()
}

# Clean up remaining
foreach ($rs in $runspaces) {
    if (-not $rs.Handle.IsCompleted) {
        $rs.PowerShell.Stop()
    }
    $rs.PowerShell.Dispose()
    $rs.PowerShell.Runspace.Close()
}

if ($foundPassword -ne $null) {
    Write-Output "SUCCESS! VBA project password: $foundPassword"

    # Save with unprotected VBA
    $excelApp = New-Object -ComObject Excel.Application
    $excelApp.Visible = $false
    $excelApp.DisplayAlerts = $false
    $workbook = $excelApp.Workbooks.Open($Excel)
    $workbook.VBProject.Unprotect([string]$foundPassword)
    $outputPath = [IO.Path]::ChangeExtension($Excel, "_vba_cracked.xlsm")
    $workbook.SaveAs($outputPath, 52)  # xlOpenXMLWorkbookMacroEnabled
    $workbook.Close($false)
    $excelApp.Quit()

    Write-Output "File saved with unprotected VBA project: $outputPath"
} else {
    Write-Output "VBA project password not found in range 0-$MaxPassword."
}