# Create Test Excel Files with Various Password Protections
# Uses Excel COM to generate sample files for testing the cracking methods

param([string]$OutputDir = ".\TestFiles")

# Check if running on Windows PowerShell (Excel COM requires it)
if ($PSVersionTable.PSEdition -eq "Core") {
    Write-Warning "Excel COM automation requires Windows PowerShell. Please run with 'powershell.exe' instead of 'pwsh.exe'."
    exit
}

# Ensure output directory exists
$fullOutputDir = Resolve-Path $OutputDir -ErrorAction SilentlyContinue
if (!$fullOutputDir) {
    try {
        New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
        $fullOutputDir = Resolve-Path $OutputDir
    } catch {
        Write-Error "Failed to create output directory: $_"
        exit
    }
}

Write-Output "Creating test Excel files in $fullOutputDir..."

# Check Excel availability
try {
    $excelApp = New-Object -ComObject Excel.Application
    $excelApp.Visible = $false
    $excelApp.DisplayAlerts = $false
} catch {
    Write-Error "Excel is not installed or COM automation is not available: $_"
    exit
}

# Check VBA access
$workbookTest = $excelApp.Workbooks.Add()
$vbProjTest = $workbookTest.VBProject
if ($vbProjTest -eq $null) {
    Write-Warning "VBA project access is not enabled. Test5_VBAProtection.xlsm will be skipped."
    Write-Warning "To enable: Excel > File > Options > Trust Center > Trust Center Settings > Macro Settings > Trust access to the VBA project object model"
}
$workbookTest.Close($false)

# Test 1: Worksheet Protection Only
Write-Output "Creating Test1_WorksheetProtection.xlsx..."
$workbook1 = $excelApp.Workbooks.Add()
$worksheet1 = $workbook1.Worksheets.Item(1)
$worksheet1.Cells.Item(1,1) = "Test Data"
$worksheet1.Cells.Item(2,1) = "Worksheet Protection Test"
$worksheet1.Protect("password123")  # Worksheet password
$workbook1.SaveAs((Join-Path $fullOutputDir "Test1_WorksheetProtection.xlsx"))
$workbook1.Close($false)

# Test 2: Workbook Protection Only
Write-Output "Creating Test2_WorkbookProtection.xlsx..."
$workbook2 = $excelApp.Workbooks.Add()
$worksheet2 = $workbook2.Worksheets.Item(1)
$worksheet2.Cells.Item(1,1) = "Test Data"
$worksheet2.Cells.Item(2,1) = "Workbook Protection Test"
$workbook2.Protect("password456")  # Workbook password
$workbook2.SaveAs((Join-Path $fullOutputDir "Test2_WorkbookProtection.xlsx"))
$workbook2.Close($false)

# Test 3: Both Worksheet and Workbook Protection
Write-Output "Creating Test3_BothProtections.xlsx..."
$workbook3 = $excelApp.Workbooks.Add()
$worksheet3 = $workbook3.Worksheets.Item(1)
$worksheet3.Cells.Item(1,1) = "Test Data"
$worksheet3.Cells.Item(2,1) = "Both Protections Test"
$worksheet3.Protect("sheetpass")
$workbook3.Protect("bookpass")
$workbook3.SaveAs((Join-Path $fullOutputDir "Test3_BothProtections.xlsx"))
$workbook3.Close($false)

# Test 4: File-Level Password Protection (Note: Cannot be created via COM for security reasons)
Write-Output "Skipping Test4_FilePassword.xlsx - File passwords cannot be set programmatically via COM"
# $workbook4 = $excelApp.Workbooks.Add()
# $worksheet4 = $workbook4.Worksheets.Item(1)
# $worksheet4.Cells.Item(1,1) = "Test Data"
# $worksheet4.Cells.Item(2,1) = "File Password Test"
# $workbook4.SaveAs((Join-Path $OutputDir "Test4_FilePassword.xlsx"), 51, "filepass789")
# $workbook4.Close($false)

# Test 5: Macro-Enabled with VBA Project Protection
if ($vbProjTest -ne $null) {
    Write-Output "Creating Test5_VBAProtection.xlsm..."
    $workbook5 = $excelApp.Workbooks.Add(1)  # xlWBATWorksheet
    $worksheet5 = $workbook5.Worksheets.Item(1)
    $worksheet5.Cells.Item(1,1) = "Test Data"
    $worksheet5.Cells.Item(2,1) = "VBA Protection Test"

    # Add a simple VBA macro
    $vbProj = $workbook5.VBProject
    $vbComp = $vbProj.VBComponents.Add(1)  # vbext_ct_StdModule
    $vbComp.CodeModule.AddFromString(@"
Sub TestMacro()
    MsgBox "Hello from protected VBA!"
End Sub
"@)
    $vbComp.Name = "TestModule"

    # Protect VBA project
    $vbProj.Protect("vbapass", $true, $true)

    $workbook5.SaveAs((Join-Path $fullOutputDir "Test5_VBAProtection.xlsm"), 52)  # xlOpenXMLWorkbookMacroEnabled
    $workbook5.Close($false)
} else {
    Write-Output "Skipping Test5_VBAProtection.xlsm - VBA access not available"
}

# Test 6: Complex - File Password + Worksheet Protection (Skipping file password part)
Write-Output "Creating Test6_WorksheetOnly.xlsx (complex file password cannot be set via COM)..."
$workbook6 = $excelApp.Workbooks.Add()
$worksheet6 = $workbook6.Worksheets.Item(1)
$worksheet6.Cells.Item(1,1) = "Test Data"
$worksheet6.Cells.Item(2,1) = "Worksheet Only Test (was complex)"
$worksheet6.Protect("complexsheet")
$workbook6.SaveAs((Join-Path $fullOutputDir "Test6_WorksheetOnly.xlsx"))
$workbook6.Close($false)

$excelApp.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($excelApp) | Out-Null

Write-Output "Test files created successfully!"
Write-Output ""
Write-Output "Test Files Summary:"
Write-Output "==================="
Write-Output "Test1_WorksheetProtection.xlsx - Password: password123 (worksheet only)"
Write-Output "Test2_WorkbookProtection.xlsx - Password: password456 (workbook only)"
Write-Output "Test3_BothProtections.xlsx - Sheet: sheetpass, Book: bookpass"
if ($vbProjTest -ne $null) {
    Write-Output "Test5_VBAProtection.xlsm - VBA Password: vbapass"
} else {
    Write-Output "Test5_VBAProtection.xlsm - Skipped (VBA access not enabled)"
}
Write-Output "Test6_WorksheetOnly.xlsx - Sheet: complexsheet (file password not set)"
Write-Output ""
Write-Output "Note: File-level passwords cannot be created programmatically via Excel COM for security reasons."
Write-Output "Use Methods 2 and 4 to test file password cracking on manually created protected files."
Write-Output ""
Write-Output "Use these files to test the cracking methods!"