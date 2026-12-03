$ErrorActionPreference = 'Stop'
$backendSource = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\apps-script\Code.gs'))
Set-Clipboard -Value $backendSource
Write-Host 'Google backend code copied.'
Write-Host 'Paste into the existing Apps Script project, save, and deploy a new version.'
