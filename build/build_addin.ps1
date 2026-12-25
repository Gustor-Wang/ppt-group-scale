# Builds the v2.0 GroupScaleText.ppam add-in (VBA module + live slider UserForm + Ribbon UI).
# Delegates to build_addin.py (requires Python + pywin32 + desktop PowerPoint).
$ErrorActionPreference = 'Stop'
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
$script = Join-Path $dir 'build_addin.py'
python $script @args
if ($LASTEXITCODE -ne 0) {
  throw "Build failed with exit code $LASTEXITCODE"
}
