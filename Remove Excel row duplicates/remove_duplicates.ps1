<#
REMOVE_DUPLICATES.ps1
Removes duplicate rows from an Excel file. Actions are logged.

This script allows you to select an Excel file, removes duplicate rows,
saves a new cleaned copy, and logs all actions with timestamps.

REQUIREMENTS:
Import Excel must be installed. Install the ImportExcel PowerShell module if not already installed:
    Install-Module -Name ImportExcel -Scope CurrentUser

#>

# Load required module
Import-Module ImportExcel -ErrorAction SilentlyContinue

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Host "The ImportExcel module is required. Installing now..."
    Install-Module -Name ImportExcel -Scope CurrentUser -Force
}

# Create log folder if it doesn't exist
$logFolder = "C:\remove_duplicate\logs"
if (-not (Test-Path $logFolder)) {
    New-Item -ItemType Directory -Path $logFolder -Force | Out-Null
}

# Create timestamped log file
$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$logFile = Join-Path $logFolder "remove_duplicate_log_$timestamp.txt"

# Open file dialog to select Excel file
Add-Type -AssemblyName System.Windows.Forms
$dialog = New-Object System.Windows.Forms.OpenFileDialog
$dialog.Filter = "Excel Files|*.xlsx;*.xls"
$dialog.Title = "Select an Excel file to remove duplicates"

if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
    $excelFile = $dialog.FileName
    $excelFolder = Split-Path $excelFile
    $excelBaseName = [System.IO.Path]::GetFileNameWithoutExtension($excelFile)
    $cleanedFile = Join-Path $excelFolder "$excelBaseName`_cleaned.xlsx"

    try {
        Add-Content $logFile "[$(Get-Date)] Starting duplicate removal for file: $excelFile"

        # Import Excel data
        $data = Import-Excel -Path $excelFile

        if ($data.Count -eq 0) {
            Add-Content $logFile "[$(Get-Date)] The Excel file appears to be empty. No action taken."
            Write-Host "The Excel file is empty. No duplicates to remove."
            exit
        }

        # Remove duplicate rows
        $uniqueData = $data | Sort-Object * -Unique

        # Export cleaned Excel file
        $uniqueData | Export-Excel -Path $cleanedFile -AutoSize -TableName "CleanedData" -WorksheetName "Cleaned"

        Add-Content $logFile "[$(Get-Date)] Duplicate removal completed successfully."
        Add-Content $logFile "[$(Get-Date)] Cleaned file saved as: $cleanedFile"
        Write-Host "Duplicate removal complete! Cleaned file saved to: $cleanedFile"
    }
    catch {
        Add-Content $logFile "[$(Get-Date)] ERROR: $($_.Exception.Message)"
        Write-Host "An error occurred: $($_.Exception.Message)"
    }
}
else {
    Add-Content $logFile "[$(Get-Date)] Operation cancelled by user."
    Write-Host "Operation cancelled."
}

Add-Content $logFile "[$(Get-Date)] Script finished."
Write-Host "Log saved to: $logFile"
