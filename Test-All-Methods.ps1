# Automated Testing Framework for Excel Password Cracking
# Validates all methods against various protection types
# Author: Simon Jackson

param(
    [switch]$Comprehensive,
    [switch]$Performance,
    [string]$TestDirectory = ".\TestFiles",
    [int]$TimeoutMinutes = 10
)

# Import common functions
. .\Common-Functions.ps1

Write-Host "🧪 Excel Password Cracking Test Suite" -ForegroundColor Cyan
Write-Host "=====================================" -ForegroundColor Cyan

# Test configuration
$testResults = @()
$startTime = Get-Date

# Create test files if they don't exist
if (!(Test-Path $TestDirectory)) {
    Write-Progress "Creating test files"
    try {
        .\CreateTestFiles.ps1 -OutputDir $TestDirectory
    }
    catch {
        Write-ErrorWithContext "Failed to create test files" $_.Exception
        exit 1
    }
}

# Test cases definition
$testCases = @(
    @{
        Name = "Worksheet Protection Removal"
        File = "Test1_WorksheetProtection.xlsx"
        Method = "Method 1.ps1"
        ExpectedPassword = "password123"
        TimeoutMinutes = 1
        ShouldSucceed = $true
    },
    @{
        Name = "Workbook Protection Removal"
        File = "Test2_WorkbookProtection.xlsx"
        Method = "Method 1.ps1"
        ExpectedPassword = "password456"
        TimeoutMinutes = 1
        ShouldSucceed = $true
    },
    @{
        Name = "COM-Based Brute Force"
        File = "Test1_WorksheetProtection.xlsx"
        Method = "Method 3.ps1"
        ExpectedPassword = "password123"
        TimeoutMinutes = 5
        ShouldSucceed = $true
        RequiredSoftware = @("excel")
    },
    @{
        Name = "Multi-threaded Worksheet Cracking"
        File = "Test6_WorksheetOnly.xlsx"
        Method = "Method 5.ps1"
        ExpectedPassword = "complexsheet"
        TimeoutMinutes = 3
        ShouldSucceed = $true
        Parameters = "-Threads 4"
    }
)

# Add comprehensive tests
if ($Comprehensive) {
    $testCases += @(
        @{
            Name = "VBA Project Protection (if available)"
            File = "Test5_VBAProtection.xlsm"
            Method = "Method 6.ps1"
            ExpectedPassword = "vbapass"
            TimeoutMinutes = 5
            ShouldSucceed = $true
            RequiredSoftware = @("excel")
            Optional = $true
        }
    )
}

# Performance benchmarks
$performanceTests = @()
if ($Performance) {
    Write-Host "🏃 Performance benchmarking enabled" -ForegroundColor Yellow
}

# Run tests
foreach ($test in $testCases) {
    $testStart = Get-Date
    Write-Host "`n🔍 Testing: $($test.Name)" -ForegroundColor Yellow
    Write-Host "   File: $($test.File)" -ForegroundColor Gray
    Write-Host "   Method: $($test.Method)" -ForegroundColor Gray
    
    # Check prerequisites
    $canRun = $true
    if ($test.RequiredSoftware) {
        $canRun = Test-SystemRequirements $test.RequiredSoftware
        if (-not $canRun -and $test.Optional) {
            Write-Host "   ⏭️  Skipped (missing requirements)" -ForegroundColor Yellow
            continue
        }
        elseif (-not $canRun) {
            Write-Host "   ❌ Failed (missing requirements)" -ForegroundColor Red
            $testResults += @{
                Name = $test.Name
                Result = "Failed"
                Reason = "Missing requirements"
                Duration = 0
            }
            continue
        }
    }
    
    # Check if test file exists
    $testFile = Join-Path $TestDirectory $test.File
    if (!(Test-Path $testFile)) {
        Write-Host "   ⏭️  Skipped (test file not found)" -ForegroundColor Yellow
        continue
    }
    
    # Prepare command
    $methodScript = ".\$($test.Method)"
    $parameters = "-Excel `"$testFile`""
    if ($test.Parameters) {
        $parameters += " " + $test.Parameters
    }
    
    # Run test with timeout
    try {
        Write-Progress "Running $($test.Name)"
        
        $job = Start-Job -ScriptBlock {
            param($script, $params)
            Set-Location $using:PWD
            Invoke-Expression "$script $params"
        } -ArgumentList $methodScript, $parameters
        
        $completed = Wait-Job $job -Timeout ([TimeSpan]::FromMinutes($test.TimeoutMinutes))
        
        if ($completed) {
            $output = Receive-Job $job
            $success = $output -match "SUCCESS|password found|unprotected"
            
            if ($success) {
                $duration = (Get-Date) - $testStart
                Write-Host "   ✅ Passed ($([Math]::Round($duration.TotalSeconds, 1))s)" -ForegroundColor Green
                
                $testResults += @{
                    Name = $test.Name
                    Result = "Passed"
                    Duration = $duration.TotalSeconds
                    Output = $output -join "`n"
                }
                
                if ($Performance) {
                    $performanceTests += @{
                        Method = $test.Method
                        File = $test.File
                        Duration = $duration.TotalSeconds
                    }
                }
            }
            else {
                Write-Host "   ❌ Failed (no success message found)" -ForegroundColor Red
                $testResults += @{
                    Name = $test.Name
                    Result = "Failed"
                    Reason = "No success indicator"
                    Duration = ((Get-Date) - $testStart).TotalSeconds
                    Output = $output -join "`n"
                }
            }
        }
        else {
            Stop-Job $job
            Write-Host "   ⏰ Timeout ($($test.TimeoutMinutes) minutes)" -ForegroundColor Red
            $testResults += @{
                Name = $test.Name
                Result = "Timeout"
                Duration = $test.TimeoutMinutes * 60
            }
        }
        
        Remove-Job $job -Force
    }
    catch {
        Write-Host "   💥 Exception: $($_.Exception.Message)" -ForegroundColor Red
        $testResults += @{
            Name = $test.Name
            Result = "Exception"
            Reason = $_.Exception.Message
            Duration = ((Get-Date) - $testStart).TotalSeconds
        }
    }
}

# Generate test report
$totalDuration = (Get-Date) - $startTime
$passed = ($testResults | Where-Object { $_.Result -eq "Passed" }).Count
$failed = ($testResults | Where-Object { $_.Result -ne "Passed" }).Count

Write-Host "`n📊 Test Results Summary" -ForegroundColor Cyan
Write-Host "======================" -ForegroundColor Cyan
Write-Host "✅ Passed: $passed" -ForegroundColor Green
Write-Host "❌ Failed: $failed" -ForegroundColor Red
Write-Host "⏱️  Total Time: $([Math]::Round($totalDuration.TotalMinutes, 1)) minutes" -ForegroundColor Blue

# Detailed results
Write-Host "`n📋 Detailed Results:" -ForegroundColor Cyan
foreach ($result in $testResults) {
    $status = switch ($result.Result) {
        "Passed" { "✅" }
        "Failed" { "❌" }
        "Timeout" { "⏰" }
        "Exception" { "💥" }
    }
    
    Write-Host "   $status $($result.Name) ($([Math]::Round($result.Duration, 1))s)"
    
    if ($result.Reason) {
        Write-Host "      Reason: $($result.Reason)" -ForegroundColor Gray
    }
}

# Performance analysis
if ($Performance -and $performanceTests.Count -gt 0) {
    Write-Host "`n🏃 Performance Analysis:" -ForegroundColor Cyan
    $performanceTests | Sort-Object Duration | ForEach-Object {
        Write-Host "   $($_.Method): $([Math]::Round($_.Duration, 2))s ($($_.File))"
    }
}

# Save detailed report
$reportPath = "TestResults_$(Get-Date -Format 'yyyyMMdd_HHmmss').json"
$testResults | ConvertTo-Json -Depth 3 | Out-File $reportPath -Encoding UTF8
Write-Host "`n💾 Detailed report saved: $reportPath" -ForegroundColor Blue

# System information
Write-Host "`n🖥️  System Information:" -ForegroundColor Cyan
Write-Host "   OS: $($env:OS)"
Write-Host "   PowerShell: $($PSVersionTable.PSVersion)"
Write-Host "   .NET: $([System.Runtime.InteropServices.RuntimeInformation]::FrameworkDescription)"

$gpu = Test-GPUAvailability
Write-Host "   GPU: $($gpu.Type) - $($gpu.Details)"

# Exit code based on results
if ($failed -eq 0) {
    Write-Host "`n🎉 All tests passed!" -ForegroundColor Green
    exit 0
} else {
    Write-Host "`n⚠️  Some tests failed. Review the results above." -ForegroundColor Yellow
    exit 1
}