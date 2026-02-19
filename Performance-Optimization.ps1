# Performance Optimisation Module
# Advanced techniques for Excel password cracking optimisation
# Author: Simon Jackson

# Memory-efficient password generator
function New-PasswordGenerator {
    param(
        [string]$Charset = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789",
        [int]$MinLength = 1,
        [int]$MaxLength = 8
    )
    
    return [PSCustomObject]@{
        Charset = $Charset
        MinLength = $MinLength
        MaxLength = $MaxLength
        Current = $null
        Position = 0
    }
}

# High-performance hash computation using vectorisation
function Invoke-VectorisedHashComputation {
    param(
        [string[]]$Passwords,
        [string]$Salt,
        [int]$Iterations = 50000
    )
    
    # Use parallel processing for hash computation
    $results = $Passwords | ForEach-Object -Parallel {
        $password = $_
        $salt = $using:Salt
        $iterations = $using:Iterations
        
        # Optimised SHA-1 computation
        $sha1 = [System.Security.Cryptography.SHA1]::Create()
        $saltBytes = [System.Text.Encoding]::Unicode.GetBytes($salt)
        $passwordBytes = [System.Text.Encoding]::Unicode.GetBytes($password)
        
        $hash = $passwordBytes + $saltBytes
        
        for ($i = 0; $i -lt $iterations; $i++) {
            $hash = $sha1.ComputeHash($hash)
        }
        
        $sha1.Dispose()
        
        [PSCustomObject]@{
            Password = $password
            Hash = [System.Convert]::ToBase64String($hash)
        }
    } -ThrottleLimit ([Environment]::ProcessorCount)
    
    return $results
}

# Intelligent password priority scoring
function Get-PasswordPriority {
    param([string]$Password)
    
    $score = 0
    
    # Length penalty (shorter = higher priority)
    $score += (10 - $Password.Length) * 10
    
    # Common password bonus
    $commonPatterns = @("password", "123", "admin", "excel", "data")
    foreach ($pattern in $commonPatterns) {
        if ($Password.ToLower().Contains($pattern)) {
            $score += 50
        }
    }
    
    # Dictionary word bonus
    $dictionaryWords = @("love", "money", "home", "work", "life")
    foreach ($word in $dictionaryWords) {
        if ($Password.ToLower().Contains($word)) {
            $score += 30
        }
    }
    
    # Year pattern bonus
    if ($Password -match '\b20\d{2}\b') {
        $score += 25
    }
    
    # Simple pattern bonus
    if ($Password -match '^(.)\1+$') {  # Repeating character
        $score += 40
    }
    
    return $score
}

# Optimised batch processing
function Invoke-BatchPasswordTest {
    param(
        [scriptblock]$TestFunction,
        [string[]]$Passwords,
        [int]$BatchSize = 100,
        [int]$MaxConcurrency = 4
    )
    
    $batches = @()
    for ($i = 0; $i -lt $Passwords.Count; $i += $BatchSize) {
        $end = [Math]::Min($i + $BatchSize - 1, $Passwords.Count - 1)
        $batches += ,@($Passwords[$i..$end])
    }
    
    $jobs = @()
    $activeJobs = 0
    $completedBatches = 0
    
    foreach ($batch in $batches) {
        # Limit concurrent jobs
        while ($activeJobs -ge $MaxConcurrency) {
            $finished = $jobs | Where-Object { $_.State -ne "Running" }
            if ($finished) {
                $finished | ForEach-Object {
                    $result = Receive-Job $_
                    Remove-Job $_
                    $jobs = $jobs | Where-Object { $_ -ne $_ }
                    $activeJobs--
                    $completedBatches++
                    
                    $progressPercent = [Math]::Round(($completedBatches / $batches.Count) * 100)
                    Write-Progress "Processing passwords ($completedBatches/$($batches.Count) batches)" -PercentComplete $progressPercent
                    
                    if ($result) {
                        return $result  # Password found
                    }
                }
            } else {
                Start-Sleep -Milliseconds 100
            }
        }
        
        # Start new job
        $job = Start-Job -ScriptBlock $TestFunction -ArgumentList $batch
        $jobs += $job
        $activeJobs++
    }
    
    # Wait for remaining jobs
    while ($jobs.Count -gt 0) {
        $finished = $jobs | Where-Object { $_.State -ne "Running" }
        $finished | ForEach-Object {
            $result = Receive-Job $_
            Remove-Job $_
            $jobs = $jobs | Where-Object { $_ -ne $_ }
            $completedBatches++
            
            if ($result) {
                # Cancel remaining jobs
                $jobs | Stop-Job
                $jobs | Remove-Job
                return $result
            }
        }
        
        if ($jobs.Count -gt 0) {
            Start-Sleep -Milliseconds 100
        }
    }
    
    return $null
}

# Smart resource monitoring
function Start-ResourceMonitor {
    param([int]$IntervalSeconds = 5)
    
    $script:monitoring = $true
    
    Start-Job -ScriptBlock {
        param($interval)
        
        while ($using:script:monitoring) {
            $cpu = (Get-Counter "\Processor(_Total)\% Processor Time").CounterSamples.CookedValue
            $memory = (Get-Counter "\Memory\Available MBytes").CounterSamples.CookedValue
            $processes = (Get-Process | Where-Object { $_.ProcessName -like "*excel*" -or $_.ProcessName -like "*python*" }).Count
            
            Write-Host "📊 CPU: $([Math]::Round($cpu))% | RAM Available: $([Math]::Round($memory))MB | Active Processes: $processes" -ForegroundColor DarkGray
            
            Start-Sleep -Seconds $interval
        }
    } -ArgumentList $IntervalSeconds
}

function Stop-ResourceMonitor {
    $script:monitoring = $false
}

# Cache for frequently accessed data
$Global:PasswordCache = @{}
$Global:HashCache = @{}

function Get-CachedHash {
    param([string]$Input, [string]$Algorithm = "SHA1")
    
    $cacheKey = "$Algorithm`:$Input"
    
    if ($Global:HashCache.ContainsKey($cacheKey)) {
        return $Global:HashCache[$cacheKey]
    }
    
    $hasher = [System.Security.Cryptography.HashAlgorithm]::Create($Algorithm)
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($Input)
    $hash = $hasher.ComputeHash($bytes)
    $result = [System.Convert]::ToBase64String($hash)
    $hasher.Dispose()
    
    # Cache with size limit
    if ($Global:HashCache.Count -lt 10000) {
        $Global:HashCache[$cacheKey] = $result
    }
    
    return $result
}