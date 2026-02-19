# Excel Password Cracking Toolkit

A comprehensive collection of PowerShell scripts for removing or cracking passwords from Microsoft Excel files (.xlsx, .xls, .xlsm). Features robust error handling, performance optimization, and automated testing.

⚠️ **LEGAL WARNING**: Only use on files you own or have explicit authorization to test. See [LEGAL_WARNING.md](LEGAL_WARNING.md) for complete terms.

## 🚀 Quick Start

New users should start with our [Quick Start Guide](QUICK_START.md) for a 30-second setup.

## 📁 Repository Structure

| File | Purpose |
|------|---------|
| **Method 1-6.ps1** | Six different cracking approaches |
| **Common-Functions.ps1** | Shared utilities and error handling |
| **Performance-Optimization.ps1** | Advanced performance features |
| **Config.psd1** | Centralized configuration settings |
| **Test-All-Methods.ps1** | Automated testing framework |
| **CreateTestFiles.ps1** | Generate test files for validation |
| **QUICK_START.md** | 30-second setup guide |
| **COURSE.md** | Complete educational course |
| **LEGAL_WARNING.md** | Important legal information |

## Overview

This toolkit provides 6 different methods for handling Excel password protection, from simple XML manipulation to advanced GPU-accelerated cracking. Choose the method based on your file type, protection level, and available resources.

## Methods Summary

| Method | Description | Target Files | Requirements | When to Use | Speed/Effectiveness |
|--------|-------------|--------------|--------------|-------------|-------------------|
| **Method 1** | XML manipulation to remove protection tags from worksheets/workbooks | Unprotected XLSX (ZIP-based) | PowerShell, .NET | Files with worksheet/workbook protection but no file encryption | Instant (no passwords needed) |
| **Method 2** | Extracts password hash and uses hashcat GPU cracking | Encrypted XLSX | Python, hashcat, GPU | Strong file-level passwords on modern XLSX with GPU available | Fast (GPU-accelerated), depends on password strength |
| **Method 3** | Excel COM brute-force trying passwords from wordlist | Any Excel file (weak passwords) | Excel installed | Common/weak passwords on any Excel format | Fast for common passwords, slow for large lists |
| **Method 4** | Python direct brute-force using msoffice-crypt library | Binary XLS files | Python, msoffice-crypt | Older XLS files with CPU-based cracking | CPU-based, good for XLS format |
| **Method 5** | XML hash extraction and multi-threaded brute-force | Worksheet/workbook protected XLSX | PowerShell, .NET | Worksheet/workbook protection (not file-level) | Fast multi-threaded (65k max, scalable) |
| **Method 6** | Multi-threaded VBA project brute-force with Excel instances | Macro-enabled files (.xlsm) with protected VBA code | Excel installed | Protected VBA code in macro files | Fast multi-threaded (scalable range) |

## Detailed Method Descriptions

### Method 1: XML Manipulation
- **Purpose**: Remove worksheet and workbook protection from files that are not encrypted at the file level
- **How it works**: Treats XLSX as ZIP, extracts, removes `<sheetProtection>` and `<workbookProtection>` XML tags, repackages
- **Best for**: Files with only worksheet/workbook protection (no file open password)
- **Limitations**: Fails on encrypted files

### Method 2: Hashcat GPU Cracking
- **Purpose**: Crack file-level passwords on modern XLSX files
- **How it works**: Uses office2john to extract password hash, then hashcat for GPU-accelerated dictionary/brute-force attacks
- **Best for**: Strong passwords on XLSX files with GPU available
- **Requirements**: Python, hashcat, powerful GPU

### Method 3: COM-Based Brute Force
- **Purpose**: Try common passwords using Excel's COM interface
- **How it works**: Opens Excel, attempts each password from wordlist using `Workbooks.Open()`
- **Best for**: Weak/common passwords on any Excel format
- **Requirements**: Microsoft Excel installed

### Method 4: Python Library Brute Force
- **Purpose**: Direct password attempts on binary XLS files
- **How it works**: Uses msoffice-crypt Python library to try passwords sequentially
- **Best for**: Older XLS files with CPU-based cracking
- **Requirements**: Python, msoffice-crypt library

### Method 5: Multi-threaded Worksheet/Workbook Cracking
- **Purpose**: Extract password hashes from XLSX XML and brute-force with multi-threading
- **How it works**: Parses sheetProtection/workbookProtection XML for hashes, computes password hashes in parallel threads
- **Best for**: Worksheet/workbook protection (not file-level), scalable beyond 65k if needed
- **Requirements**: PowerShell, .NET (no Excel needed)

### Method 6: Multi-threaded VBA Project Cracking
- **Purpose**: Brute-force VBA project passwords using multiple Excel instances
- **How it works**: Splits password range across threads, each with separate Excel COM instance
- **Best for**: Protected VBA code in macro files, scalable range for future encryption
- **Requirements**: Excel installed, multi-threading for performance

## Requirements

- **PowerShell 5.1+**
- **Internet connection** (for downloading tools/wordlists)
- **Microsoft Excel** (for Methods 3 and 5)
- **Python 3.6+** (for Methods 2 and 4, auto-downloaded if needed)
- **GPU** (recommended for Method 2)
- **7-Zip** (for extracting hashcat in Method 2)

## Installation

1. Clone or download this repository
2. Ensure PowerShell execution policy allows scripts: `Set-ExecutionPolicy RemoteSigned`
3. Run the desired method script

## Usage Examples

### Remove protection from unprotected XLSX
```powershell
.\Method 1.ps1 -Excel "C:\path\to\file.xlsx"
```

### Crack encrypted XLSX with hashcat
```powershell
.\Method 2.ps1 -Excel "C:\path\to\encrypted.xlsx"
```

### Brute-force with Excel COM
```powershell
.\Method 3.ps1 -Excel "C:\path\to\file.xlsx" -Wordlist "rockyou.txt"
```

### Crack binary XLS file
```powershell
.\Method 4.ps1 -Excel "C:\path\to\file.xls" -Wordlist "passwords.txt"
```

### VBA-based worksheet cracking
```powershell
.\Method 5.ps1 -Excel "C:\path\to\file.xlsx" -Threads 8
```

### VBA project password cracking
```powershell
.\Method 6.ps1 -Excel "C:\path\to\macro_file.xlsm" -Threads 4 -MaxPassword 100000
```

## Testing the Methods

The toolkit includes a script to generate test files with various password protections:

```powershell
# Run in Windows PowerShell (not PowerShell Core)
powershell.exe -File .\CreateTestFiles.ps1
```

This creates test files in the `TestFiles` directory with known passwords:

- **Test1_WorksheetProtection.xlsx**: Worksheet password `password123`
- **Test2_WorkbookProtection.xlsx**: Workbook password `password456`
- **Test3_BothProtections.xlsx**: Sheet `sheetpass`, Book `bookpass`
- **Test5_VBAProtection.xlsm**: VBA password `vbapass` (if VBA access enabled)
- **Test6_WorksheetOnly.xlsx**: Sheet `complexsheet`

**Note**: File-level passwords cannot be created programmatically via Excel COM. Test Methods 2 and 4 with manually created password-protected files.

**VBA Access Requirement**: To create and test VBA-protected files (Method 6), enable VBA project access in Excel:
1. Open Excel
2. File > Options > Trust Center > Trust Center Settings
3. Macro Settings > Check "Trust access to the VBA project object model"
4. Restart Excel and re-run `CreateTestFiles.ps1`

## Security Disclaimer

These tools are for educational and legitimate (authorised) purposes only, such as recovering your own forgotten passwords from your own spreadsheets. Unauthorizsd password cracking may violate laws and terms of service. Use responsibly. I accept no accountability for your actions using this free collection of password cracking methods.

## Author

Simon Jackson - 2026-02-11

## References

- Excel file formats and protection: Microsoft Office documentation
- Hashcat modes: https://hashcat.net/hashcat/
- VBA cracking techniques: https://exceloffthegrid.com/removing-cracking-excel-passwords-with-vba/
- msoffice-crypt: Python library for Office file decryption