$ErrorActionPreference = 'Stop'
$base = Split-Path -Parent $MyInvocation.MyCommand.Path
$test = Join-Path $base 'test.pptx'
$beforePptx = Join-Path $base 'test_before.pptx'
$afterPptx = Join-Path $base 'test_after.pptx'
$ppam = Join-Path $env:APPDATA 'Microsoft\AddIns\GroupScaleText.ppam'

$wasRunning = $null -ne (Get-Process POWERPNT -ErrorAction SilentlyContinue)
$pp = New-Object -ComObject PowerPoint.Application
$pres = $null
try {
$pres = $pp.Presentations.Open($test, 0, 0, -1)   # ReadOnly=msoFalse, WithWindow=msoTrue
$slide = $pres.Slides.Item(1)

$rng = $slide.Shapes.Range([object[]]@(2,3,4,5,6))
$g = $rng.Group()
$g.Name = 'TESTGROUP'

$names = @()
foreach ($ai in $pp.AddIns) { $names += $ai.Name }
if ($names -notcontains 'GroupScaleText') {
  $n = $pp.AddIns.Add($ppam)
  $n.Loaded = -1
  Write-Output 'addin loaded in-session'
} else {
  Write-Output 'addin already loaded (AutoLoad)'
}

$pres.Save()
Copy-Item $test $beforePptx -Force
$null = $slide.Export((Join-Path $base 'before.png'), 'PNG', 1920, 1080)

$gidx = 0
for ($i = 1; $i -le $slide.Shapes.Count; $i++) {
  if ($slide.Shapes.Item($i).Name -eq 'TESTGROUP') { $gidx = $i }
}
Write-Output "group index=$gidx, scaling by 1.5"
[void]($pp.GetType().InvokeMember('Run', [Reflection.BindingFlags]::InvokeMethod, $null, $pp,
  @('ScaleShapeOnSlide', [int]1, [int]$gidx, [double]1.5)))

$pres.Save()
Copy-Item $test $afterPptx -Force
$null = $slide.Export((Join-Path $base 'after.png'), 'PNG', 1920, 1080)
Write-Output 'TEST DONE'
} finally {
  if ($null -ne $pres) { $pres.Close() }
  if (-not $wasRunning) { $pp.Quit() }
}
