# Configuration file for Excel Password Cracking Toolkit
# Customize settings without modifying the main scripts
# Author: Simon Jackson

@{
    # Global Settings
    Global = @{
        MaxPasswordLength = 15
        DefaultTimeoutMinutes = 30
        TempDirectory = $env:TEMP
        LogLevel = "Info"  # Debug, Info, Warning, Error
        CleanupOnExit = $true
    }
    
    # Download URLs (update if URLs become unavailable)
    Downloads = @{
        RockyouWordlist = "https://github.com/brannondorsey/naive-hashcat/releases/download/data/rockyou.txt"
        Office2John = "https://raw.githubusercontent.com/openwall/john/bleeding-jumbo/contrib/office2john.py"
        Hashcat = "https://hashcat.net/files/hashcat-6.2.6.7z"
        PythonPortable = "https://www.python.org/ftp/python/3.11.5/python-3.11.5-embed-amd64.zip"
        GetPip = "https://bootstrap.pypa.io/get-pip.py"
        BackupRockyou = "https://download.openwall.net/pub/wordlists/rockyou.txt.gz"  # Alternate source
    }
    
    # Method 1 Settings (XML Manipulation)
    Method1 = @{
        BackupOriginal = $true
        OutputSuffix = "_unprotected"
        VerifyExtraction = $true
        MaxFileSize = 100MB  # Abort if file too large for memory
    }
    
    # Method 2 Settings (Hashcat GPU)
    Method2 = @{
        DefaultAttackMode = 0  # 0=dictionary, 3=brute-force
        DefaultMask = "?a?a?a?a?a?a?a?a"  # 8-char all characters
        HashcatTimeout = 3600  # seconds
        GPUWorkloadProfile = 3  # 1=low, 2=medium, 3=high, 4=nightmare
        CustomRules = ""  # Additional hashcat rules
        WordlistPriority = @("rockyou.txt", "passwords.txt", "common.txt")
    }
    
    # Method 3 Settings (COM Brute Force)
    Method3 = @{
        ExcelVisible = $false
        ExcelDisplayAlerts = $false
        MaxPasswordsPerBatch = 1000
        DelayBetweenAttempts = 10  # milliseconds
        RestartExcelAfter = 5000  # attempts (prevents memory leaks)
        SmartPasswordOrdering = $true
    }
    
    # Method 4 Settings (Python Library)
    Method4 = @{
        PythonPackages = @("msoffice-crypt", "oletools", "olefile")
        BatchSize = 100
        MemoryLimit = 512MB
        UsePortablePython = $true  # Download if system Python not found
    }
    
    # Method 5 Settings (Multi-threaded Worksheet)
    Method5 = @{
        DefaultThreads = [Environment]::ProcessorCount
        MaxThreads = 16
        ThreadPoolQueueSize = 1000
        ProgressUpdateInterval = 1000  # passwords checked
        HashCacheSize = 10000
        OptimizeForCPU = $true
    }
    
    # Method 6 Settings (VBA Project)
    Method6 = @{
        DefaultThreads = 4
        MaxConcurrentExcelInstances = 8
        VBATimeoutSeconds = 30
        RestartExcelAfter = 1000  # VBA attempts
        SaveUnprotectedFile = $true
    }
    
    # Password Generation
    PasswordGeneration = @{
        # Character sets for different complexity levels
        Charset_Simple = "abcdefghijklmnopqrstuvwxyz0123456789"
        Charset_Mixed = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789"
        Charset_Complex = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789!@#$%^&*"
        
        # Common password patterns
        CommonPatterns = @(
            "password", "123456", "admin", "excel", "data", "budget", "report",
            "password123", "Password1", "admin123", "letmein", "welcome"
        )
        
        # Date-based patterns (will be populated with current year)
        DatePatterns = @("YYYY", "passwordYYYY", "excelYYYY", "dataYYYY")
        
        # Intelligent ordering (high to low priority)
        PriorityOrder = @("Length", "CommonWords", "DatePatterns", "Complexity")
    }
    
    # Performance Optimization
    Performance = @{
        EnableCaching = $true
        CacheMaxSize = 50000
        EnableLogging = $true
        LogRetentionDays = 7
        MemoryMonitoring = $true
        AutoGarbageCollection = $true
        CPUThrottling = $false  # Set to true on laptops to prevent overheating
    }
    
    # Security Settings
    Security = @{
        RequireConfirmation = $true  # Confirm before starting crack attempt
        LogPasswords = $false  # Never log found passwords for security
        SecureCleanup = $true  # Overwrite temp files
        MaxLogFileSize = 10MB
        WarnOnSuspiciousFiles = $true
    }
    
    # Error Handling
    ErrorHandling = @{
        MaxRetries = 3
        RetryDelay = @(1, 3, 5)  # seconds for each retry
        ContinueOnError = $true
        DetailedErrorLogging = $true
        EmailOnFailure = $false  # Set SMTP settings below if enabled
        SMTPServer = ""
        SMTPFrom = ""
        SMTPTo = ""
    }
    
    # Default Wordlists (created automatically if missing)
    DefaultWordlists = @{
        Common = @(
            "password", "123456", "123456789", "qwerty", "abc123", "password123",
            "admin", "letmein", "welcome", "monkey", "1234567890", "iloveyou",
            "princess", "rockyou", "1234567", "12345678", "password1", "123123"
        )
        
        Excel_Specific = @(
            "excel", "spreadsheet", "workbook", "worksheet", "data", "budget",
            "financial", "report", "confidential", "private", "secure", "protected",
            "locked", "office", "microsoft", "xlsx", "xls"
        )
        
        Organizational = @(
            "company", "corporate", "business", "finance", "accounting", "sales",
            "marketing", "hr", "admin", "manager", "director", "ceo", "cfo"
        )
    }
    
    # File Extensions and Types
    FileTypes = @{
        SupportedExtensions = @(".xlsx", ".xls", ".xlsm", ".xlsb", ".xltx", ".xltm")
        BinaryFormats = @(".xls", ".xlsb")
        XMLFormats = @(".xlsx", ".xlsm", ".xltx", ".xltm")
        MacroEnabled = @(".xlsm", ".xltm")
    }
    
    # Advanced Features
    Advanced = @{
        EnableGPUAcceleration = $true
        UseHardwareRNG = $false  # Use hardware random number generator if available
        EnableNetworkWordlists = $true  # Download wordlists from internet
        ParallelMethodExecution = $false  # Run multiple methods simultaneously
        AdaptivePerformance = $true  # Adjust settings based on system performance
        IntelligentMethodSelection = $true  # Auto-select best method for file type
    }
}