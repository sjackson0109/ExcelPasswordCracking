# Security Policy

## 🛡️ Security Overview

This repository contains password cracking tools that must be used responsibly and legally. Security is our top priority.

## 🚨 Reporting Security Vulnerabilities

If you discover a security vulnerability, please follow these steps:

### ✅ DO:
- Email security reports to: [your-email@domain.com]
- Include detailed description of the vulnerability
- Provide steps to reproduce (if safe to do so)
- Allow 48 hours for initial response
- Work with maintainers to address the issue

### ❌ DON'T:
- Open public issues for security vulnerabilities
- Share vulnerability details publicly until patched
- Use vulnerabilities for malicious purposes

## 🔒 Supported Versions

| Version | Supported          |
| ------- | ------------------ |
| Latest  | ✅ Yes             |
| Older   | ❌ No              |

We only support the latest version due to the security-sensitive nature of this software.

## 🛠️ Security Measures

### Code Security
- All scripts undergo security review
- PowerShell Script Analyser validation
- No hardcoded credentials or sensitive data
- Secure temporary file handling
- Input validation for all user inputs

### Legal Protection
- Comprehensive legal warnings
- Usage tracking and logging capabilities
- Clear terms of use and disclaimers
- Regular legal compliance reviews

### Access Controls
- Branch protection on main branch
- Required PR reviews for all changes
- Automated security scanning
- Code owner requirements

## ⚖️ Legal Compliance

This tool is designed for:
- ✅ Legal password recovery (own files)
- ✓️ Authorised security testing
- ✓️ Educational purposes
- ✓️ Research with proper permissions

**Prohibited uses:**
- ❌ Unauthorised access to files
- ❌ Breaking encryption without permission
- ❌ Any illegal activities
- ❌ Violating terms of service

## 🔧 Security Configuration

### Recommended PowerShell Execution Policy
```powershell
Set-ExecutionPolicy RemoteSigned -Scope CurrentUser
```

### Required Permissions
- No elevated privileges required for basic operations
- Excel COM requires Excel installation
- GPU methods may require driver installations

## 📋 Security Checklist for Contributors

Before submitting code:
- [ ] Code review completed
- [ ] No sensitive information hardcoded
- [ ] Input validation implemented
- [ ] Error messages don't leak information  
- [ ] Temporary files cleaned up properly
- [ ] Legal warnings maintained
- [ ] Security implications documented

## 🚀 Deployment Security

### Production Use
1. Test thoroughly in isolated environment
2. Ensure legal authorisation documentation
3. Configure appropriate logging
4. Implement access controls
5. Regular security updates

### Enterprise Considerations
- Network isolation recommended
- Audit logging capabilities
- Compliance with corporate policies
- Regular security assessments

## 📞 Contact Information

For security concerns:
- **Security Email**: [security-email@domain.com]
- **Response Time**: Within 48 hours
- **Escalation**: [escalation-contact]

## 🔄 Security Update Process

1. Security issue identified
2. Impact assessment performed
3. Fix developed and tested
4. Security advisory published (if needed)
5. Patch released with security notes
6. Community notification

## ⚠️ Disclaimer

Users assume all responsibility for legal and ethical use of this software. Maintainers are not liable for misuse or legal consequences of using these tools.

---
*This security policy is subject to change. Check back regularly for updates.*