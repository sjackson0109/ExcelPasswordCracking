# Excel Password Cracking Toolkit - Quick Start Guide

## 🚀 Quick Method Selection

**Need help choosing the right method?** Use this decision tree:

```
Is your file...
├── 📄 Just worksheet/workbook protected? → Method 1 (Instant)
├── 🔒 File-level encrypted?
│   ├── 💪 Have GPU + strong password? → Method 2 (Hashcat)
│   ├── 🎯 Suspect weak password? → Method 3 (COM brute force)
│   └── 📊 Old .xls format? → Method 4 (Python library)
├── 📋 Worksheet protection only? → Method 5 (Multi-threaded)
└── 🔧 VBA/Macro protected? → Method 6 (VBA cracking)
```

## ⚡ 30-Second Start

1. **Download** the repository
2. **Run** PowerShell as Administrator
3. **Execute**: `Set-ExecutionPolicy RemoteSigned`
4. **Test**: `.\CreateTestFiles.ps1`
5. **Crack**: `.\Method 1.ps1 -Excel ".\TestFiles\Test1_WorksheetProtection.xlsx"`

## 🎯 Common Scenarios

### Forgot Your Own Password
```powershell
# Try common passwords first (fastest)
.\Method 3.ps1 -Excel "MyFile.xlsx"

# If that fails, try comprehensive cracking
.\Method 2.ps1 -Excel "MyFile.xlsx" -AttackMode "0"
```

### Security Testing
```powershell
# Test worksheet protection strength
.\Method 5.ps1 -Excel "TestFile.xlsx" -Threads 8

# Test file-level encryption
.\Method 2.ps1 -Excel "TestFile.xlsx" -Mask "?u?l?l?l?l?d?d"
```

### Legacy File Recovery
```powershell
# Old .xls files
.\Method 4.ps1 -Excel "OldFile.xls" -Wordlist "rockyou.txt"
```

## 📊 Performance Guide

| File Size | Method | Expected Time | Hardware |
|-----------|--------|---------------|----------|
| < 10MB    | Method 1 | < 1 second | Any |
| Any       | Method 3 (weak pwd) | < 1 minute | Excel required |
| Any       | Method 5 | 1-30 minutes | CPU-dependent |
| > 50MB    | Method 2 | Hours to days | GPU recommended |

## ⚠️ Before You Start

1. **Read** [LEGAL_WARNING.md](LEGAL_WARNING.md)
2. **Ensure** you have authorisation
3. **Backup** your original files
4. **Test** with the provided test files first

## 🆘 Troubleshooting

| Issue | Solution |
|-------|----------|
| "Excel not found" | Install Microsoft Office or use Methods 1, 2, 4 |
| "Python not found" | Script will auto-download portable Python |
| "Permission denied" | Run PowerShell as Administrator |
| "Script won't run" | `Set-ExecutionPolicy RemoteSigned` |
| GPU not detected | Methods will fallback to CPU mode |

## 📚 Learn More

- **Full Documentation**: [README.md](README.md)
- **Complete Course**: [COURSE.md](COURSE.md)
- **Legal Information**: [LEGAL_WARNING.md](LEGAL_WARNING.md)

---
*💡 Tip: Start with Method 1 - it works instantly for most common Excel protections!*