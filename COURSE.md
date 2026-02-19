# Excel Password Cracking Course

## Course Overview

Welcome to the **Excel Password Cracking Course**! This comprehensive guide will teach you how to remove or crack passwords from Microsoft Excel files using various techniques. We'll start with the simplest methods and progress to advanced GPU-accelerated approaches.

**Prerequisites:**
- Windows 10/11
- PowerShell 5.1+
- Basic understanding of Excel file types (.xlsx, .xls, .xlsm)

**What You'll Learn:**
- Different types of Excel password protection
- Manual and automated cracking techniques
- Performance optimization with multi-threading and GPU acceleration
- Ethical considerations and legal implications

**Course Structure:**
- **Module 1:** Understanding Excel Password Protection
- **Module 2:** Basic XML Manipulation (Method 1)
- **Module 3:** COM-Based Brute Force (Method 3)
- **Module 4:** Multi-threaded Hash Cracking (Method 5)
- **Module 5:** GPU-Accelerated Cracking (Method 2)
- **Module 6:** Python Library Approach (Method 4)
- **Module 7:** Advanced VBA Project Cracking (Method 6)

---

## Module 1: Understanding Excel Password Protection

### 1.1 Types of Excel Passwords

Excel supports several levels of password protection:

1. **File-Level Password** (Open Password)
   - Prevents opening the file
   - Strong encryption (AES-256 in modern versions)
   - Most secure, hardest to crack

2. **Worksheet/Workbook Protection**
   - Prevents editing cells, adding/deleting sheets
   - Weak protection (16-bit hash)
   - Easy to remove if file is accessible

3. **VBA Project Protection**
   - Protects macro code from viewing/editing
   - Also uses weak 16-bit hashing
   - Common in macro-enabled files (.xlsm)

### 1.2 Excel File Formats

- **.xlsx**: Modern XML-based format (ZIP archive)
- **.xls**: Legacy binary format (BIFF)
- **.xlsm**: Macro-enabled .xlsx

### 1.3 Ethical and Legal Considerations

⚠️ **Important:** Only crack passwords on files you own or have explicit permission to access. Unauthorized password cracking may violate laws and terms of service.

### 1.4 Tools and Requirements

- PowerShell scripts (provided)
- Microsoft Excel (for some methods)
- Python (for advanced methods)
- GPU (optional, for acceleration)

---

## Module 2: Basic XML Manipulation (Method 1)

### 2.1 How Excel Protection Works

In .xlsx files, worksheet and workbook protection is stored as XML tags:

```xml
<sheetProtection password="hashed_password" .../>
<workbookProtection password="hashed_password" .../>
```

These tags can be simply removed to disable protection.

### 2.2 Method 1 Process

1. Extract the .xlsx file (it's a ZIP archive)
2. Parse XML files in `xl/worksheets/` and `xl/workbook.xml`
3. Remove protection tags
4. Repackage as new .xlsx file

### 2.3 When to Use Method 1

- File has worksheet/workbook protection but no file-open password
- Quick removal without cracking
- No special software required beyond PowerShell

### 2.4 Step-by-Step Guide

1. Open PowerShell in the project directory
2. Run: `.\Method 1.ps1 -Excel "C:\path\to\protected.xlsx"`
3. The script creates `protected_unprotected.xlsx`

### 2.5 Limitations

- Only works on unprotected files
- Doesn't handle file-level passwords

### 2.6 Demo

/Image: /images/method1_workflow.png
*Figure 1: Method 1 workflow - extract, modify XML, repackage*

---

## Module 3: COM-Based Brute Force (Method 3)

### 3.1 Introduction to COM Automation

Excel's Component Object Model (COM) allows programmatic control. We can use PowerShell to open Excel and try passwords automatically.

### 3.2 Method 3 Process

1. Load a wordlist of common passwords
2. Use Excel COM to attempt each password
3. If successful, unprotect and save

### 3.3 Wordlist Management

Method 3 includes a default wordlist of 20 common passwords. For better results, provide your own wordlist.

### 3.4 When to Use Method 3

- Suspected weak/common passwords
- Any Excel file format
- When Excel is installed on the system

### 3.5 Step-by-Step Guide

1. Prepare a wordlist file (one password per line)
2. Run: `.\Method 3.ps1 -Excel "file.xlsx" -Wordlist "passwords.txt"`
3. Wait for success or exhaustion of wordlist

### 3.6 Performance Tips

- Smaller wordlists = faster
- Common passwords first
- Stop when found (script does this automatically)

### 3.7 Demo

/Image: /images/method3_com_attempt.png
*Figure 2: Excel COM attempting passwords*

---

## Module 4: Multi-threaded Hash Cracking (Method 5)

### 4.1 Understanding Password Hashes

Excel stores passwords as hashes. For worksheet protection, it's a 16-bit hash of the uppercase password.

### 4.2 Hash Extraction

Method 5 extracts hashes from XML and brute-forces them locally.

### 4.3 Multi-threading Benefits

- Split 0-65535 range across CPU cores
- Significantly faster than single-threaded
- Scalable beyond 16-bit limits

### 4.4 GPU Integration

The script checks for CUDA/OpenCL and can install GPU libraries for future acceleration.

### 4.5 When to Use Method 5

- Worksheet/workbook protection
- When speed is important
- No Excel installation required

### 4.6 Step-by-Step Guide

1. Run: `.\Method 5.ps1 -Excel "protected.xlsx" -Threads 8`
2. Script extracts hashes and brute-forces
3. Outputs unprotected file

### 4.7 Technical Details

Hash function: `hash = (hash << 1) + char_code` for each uppercase character.

### 4.8 Demo

/Image: /images/method5_hash_extraction.png
*Figure 3: Extracting password hashes from XML*

---

## Module 5: GPU-Accelerated Cracking (Method 2)

### 5.1 Introduction to Hashcat

Hashcat is a GPU-accelerated password cracker supporting thousands of hash types, including Office documents.

### 5.2 Method 2 Process

1. Extract password hash using office2john
2. Run hashcat with appropriate mode (9500/9600 for Excel)
3. GPU acceleration provides massive speed boost

### 5.3 Hashcat Modes

- Mode 9500: Office 2003 (.xls)
- Mode 9600: Office 2007+ (.xlsx)

### 5.4 When to Use Method 2

- Strong file-level passwords
- Large-scale cracking
- GPU available

### 5.5 Setup Requirements

- Python (for office2john)
- Hashcat binary
- NVIDIA/AMD GPU

### 5.6 Step-by-Step Guide

1. Install prerequisites (script auto-downloads)
2. Run: `.\Method 2.ps1 -Excel "encrypted.xlsx"`
3. Choose dictionary or brute-force mode

### 5.7 Performance Comparison

- CPU: ~100 passwords/second
- GPU: ~10,000+ passwords/second

### 5.8 Demo

/Image: /images/method2_hashcat_gpu.png
*Figure 4: Hashcat utilizing GPU for cracking*

---

## Module 6: Python Library Approach (Method 4)

### 6.1 msoffice-crypt Library

This Python library can decrypt Office files directly, allowing brute-force attempts without hash extraction.

### 6.2 Method 4 Process

1. Install msoffice-crypt
2. Try passwords sequentially
3. Save decrypted file on success

### 6.3 Advantages

- Direct decryption (no intermediate hashes)
- Works offline
- Handles various Office formats

### 6.4 When to Use Method 4

- Binary .xls files
- CPU-based cracking preferred
- Python environment available

### 6.5 Step-by-Step Guide

1. Run: `.\Method 4.ps1 -Excel "file.xls" -Wordlist "rockyou.txt"`
2. Script handles Python setup and library installation

### 6.6 Demo

/Image: /images/method4_python_decrypt.png
*Figure 5: Python library decrypting XLS file*

---

## Module 7: Advanced VBA Project Cracking (Method 6)

### 7.1 VBA Project Protection

VBA code can be password-protected to prevent viewing. This uses similar weak hashing.

### 7.2 Method 6 Process

1. Check if VBA project is protected
2. Brute-force passwords using multiple Excel instances
3. Save with unprotected VBA project

### 7.3 Multi-threading with COM

Uses runspaces to parallelize across multiple Excel processes.

### 7.4 When to Use Method 6

- Macro-enabled files (.xlsm)
- VBA code needs to be accessed
- Excel COM automation acceptable

### 7.5 Step-by-Step Guide

1. Run: `.\Method 6.ps1 -Excel "macro.xlsm" -Threads 4 -MaxPassword 100000`
2. Script uses multiple Excel instances for parallel cracking

### 7.6 Advanced Features

- Configurable password range
- GPU library installation for future enhancements

### 7.7 Demo

/Image: /images/method6_vba_unlock.png
*Figure 6: Unlocking VBA project protection*

---

## Course Conclusion

You've now learned 6 different methods for Excel password cracking, from basic XML editing to advanced GPU acceleration. Remember to use these techniques responsibly and only on files you have permission to access.

### Next Steps

- Practice with sample protected files
- Experiment with different wordlists
- Contribute improvements to the toolkit

### Resources

- [Excel Password Cracking Toolkit GitHub](https://github.com/example/excel-cracking)
- [Hashcat Documentation](https://hashcat.net/hashcat/)
- [msoffice-crypt Library](https://pypi.org/project/msoffice-crypt/)

### Quiz

Test your knowledge:

1. What method would you use for a .xlsx file with worksheet protection but no file password?
2. Which method requires Excel to be installed?
3. What provides the biggest performance boost for strong passwords?

*Answers at the end of this document*

---

## Answers to Quiz

1. Method 1 (XML manipulation)
2. Methods 3 and 6 (COM-based)
3. Method 2 (GPU acceleration with hashcat)