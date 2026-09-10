# Builds the .ppam add-in from VBA source using desktop PowerPoint COM.
# Requires "Trust access to the VBA project object model" - the script
# enables it temporarily and restores your original setting afterwards.
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$vba = [IO.File]::ReadAllText((Join-Path $dir 'GroupScale.bas'), [Text.Encoding]::UTF8)

$secKey = 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Security'
if (-not (Test-Path $secKey)) { New-Item -Path $secKey -Force | Out-Null }
$oldVBOM = $null
try { $oldVBOM = (Get-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction Stop).AccessVBOM } catch {}
Set-ItemProperty -Path $secKey -Name AccessVBOM -Value 1 -Type DWord

$userUsing = $false
Get-Process POWERPNT -ErrorAction SilentlyContinue | ForEach-Object {
  if ($_.MainWindowTitle -ne '') { $userUsing = $true }
}

$out = Join-Path $dir 'GroupScaleText.ppam'
try {
  $pp = New-Object -ComObject PowerPoint.Application
  foreach ($ai in @($pp.AddIns)) { if ($ai.Name -like '*GroupScaleText*') { $ai.Loaded = 0 } }
  $pres = $pp.Presentations.Add(0)
  $mod = $pres.VBProject.VBComponents.Add(1)          # standard module
  $mod.Name = 'GroupScaleModule'
  $null = $mod.CodeModule.AddFromString($vba)
  if (Test-Path $out) { Remove-Item $out -Force }
  $pres.SaveAs($out, 30)                              # 30 = ppSaveAsOpenXMLAddin (.ppam)
  $pres.Close()
  if (-not $userUsing) { $pp.Quit() }
  Write-Output "BUILT: $out"
  Write-Output 'Next: python repack_customui.py <this file> packed.ppam  (adds the ribbon tab)'
} finally {
  if ($null -ne $oldVBOM) { Set-ItemProperty -Path $secKey -Name AccessVBOM -Value $oldVBOM -Type DWord }
  else { Remove-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue }
}
