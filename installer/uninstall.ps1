# Uninstaller for PPT Group Scale
$ErrorActionPreference = 'SilentlyContinue'

Remove-Item 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\AddIns\GroupScaleText' -Recurse -Force
Remove-Item 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Security\Trusted Locations\LocGroupScale' -Recurse -Force
Remove-Item (Join-Path $env:APPDATA 'Microsoft\AddIns\GroupScaleText.ppam') -Force

Write-Host 'Uninstalled. (Restart PowerPoint if it is running.)' -ForegroundColor Green
