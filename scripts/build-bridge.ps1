$ErrorActionPreference = 'Stop'

$Root = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$PyInstaller = Join-Path $Root 'python-bridge\.venv\Scripts\pyinstaller.exe'
if (-not (Test-Path $PyInstaller)) {
  throw "PyInstaller not found at $PyInstaller. Please run: uv pip install --python python-bridge\.venv\Scripts\python.exe pyinstaller"
}

$DistDir = Join-Path $Root 'build-resources\bridge'
$TempWork = Join-Path $env:TEMP 'officemate-pyi-build'
$SpecDir = Join-Path $env:TEMP 'officemate-pyi-spec'

if (Test-Path $DistDir) { Remove-Item -Recurse -Force $DistDir }
if (Test-Path $TempWork) { Remove-Item -Recurse -Force $TempWork }
if (Test-Path $SpecDir) { Remove-Item -Recurse -Force $SpecDir }

New-Item -ItemType Directory -Force -Path $DistDir | Out-Null
New-Item -ItemType Directory -Force -Path $TempWork | Out-Null
New-Item -ItemType Directory -Force -Path $SpecDir | Out-Null

$ServerPy = Join-Path $Root 'python-bridge\server.py'
$BridgePaths = Join-Path $Root 'python-bridge'

& $PyInstaller `
  --onedir `
  --noconsole `
  --clean `
  --noconfirm `
  --name office-bridge `
  --distpath $DistDir `
  --workpath $TempWork `
  --specpath $SpecDir `
  --paths $BridgePaths `
  --hidden-import=win32timezone `
  --hidden-import=pythoncom `
  --hidden-import=pywintypes `
  --hidden-import=win32com.client `
  --hidden-import=win32gui `
  --hidden-import=win32con `
  --hidden-import=win32process `
  --hidden-import=com_utils `
  --hidden-import=action_registry `
  --hidden-import=actions `
  --hidden-import=actions.excel_actions `
  --hidden-import=actions.word_actions `
  --hidden-import=actions.ppt_actions `
  --collect-binaries=pywin32_system32 `
  --collect-all=pywin32 `
  $ServerPy

if ($LASTEXITCODE -ne 0) {
  exit $LASTEXITCODE
}

$ExeOut = Join-Path $DistDir 'office-bridge\office-bridge.exe'
if (-not (Test-Path $ExeOut)) {
  throw "Expected bridge executable missing: $ExeOut"
}

Write-Host "BRIDGE_EXE_READY=$ExeOut"
Get-ChildItem (Join-Path $DistDir 'office-bridge') -Recurse -Include 'pythoncom*.dll', 'pywintypes*.dll' | Select-Object FullName
