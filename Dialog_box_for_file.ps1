# Note: this code will not work if the user has Execution Policy is 'Restricted'
# You can run the following command if you want to set the Execution Policy to 'Remote Signed':
#    Set-ExecutionPolicy RemoteSigned -Scope CurrentUser


$ExecPolicy = Get-ExecutionPolicy
Write-Host $ExecPolicy
    Add-Type -AssemblyName System.Windows.Forms
$OpenFileDialog = New-Object System.Windows.Forms.OpenFileDialog
$OpenFileDialog.InitialDirectory = [Environment]::GetFolderPath("Desktop")
$OpenFileDialog.Filter = "Excel Files (*.xlsx)|*.xlsx|All Files (*.*)|*.*"
$OpenFileDialog.Title = "Select a file to process"

if ($OpenFileDialog.ShowDialog() -eq "OK") {
    $SelectedFile = $OpenFileDialog.FileName
    Write-Host "You selected: $SelectedFile"
    # You can now process the file here
} else {
    Write-Host "No file selected."
}