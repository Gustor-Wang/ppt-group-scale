# One-click installer for PPT Group Scale
# Copies the pre-built add-in to the user's AddIns folder, registers it to
# auto-load with PowerPoint, and adds the folder to Trusted Locations.
$ErrorActionPreference = 'Stop'

$src = Join-Path $PSScriptRoot '..\dist\GroupScaleText.ppam'
if (-not (Test-Path $src)) { throw "add-in not found: $src" }

$dstDir = Join-Path $env:APPDATA 'Microsoft\AddIns'
New-Item -Path $dstDir -ItemType Directory -Force | Out-Null
$dst = Join-Path $dstDir 'GroupScaleText.ppam'
Copy-Item $src $dst -Force

# register add-in (auto-load on PowerPoint start)
$a = 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\AddIns\GroupScaleText'
New-Item -Path $a -Force | Out-Null
Set-ItemProperty -Path $a -Name Path -Value $dst -Type String
Set-ItemProperty -Path $a -Name AutoLoad -Value 1 -Type DWord

# trusted location -> no macro security prompts
$t = 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Security\Trusted Locations\LocGroupScale'
New-Item -Path $t -Force | Out-Null
Set-ItemProperty -Path $t -Name Path -Value ($dstDir + '\') -Type String
Set-ItemProperty -Path $t -Name AllowSubFolders -Value 1 -Type DWord

Write-Host 'Installed successfully.' -ForegroundColor Green
Write-Host 'Restart PowerPoint and look for the ribbon tab: 组合缩放 (Group Scale)'
Write-Host "Add-in location: $dst"
