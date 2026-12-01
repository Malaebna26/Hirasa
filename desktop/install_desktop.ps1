# تثبيت جدول الحراسة: ينسخ البرنامج إلى مجلد ثابت، وينشئ اختصاراً على سطح المكتب بالأيقونة.
$ErrorActionPreference = "Stop"
$here    = Split-Path -Parent $MyInvocation.MyCommand.Path
$exeSrc  = Join-Path $here "dist\HirasaSetup.exe"
$icoSrc  = Join-Path $here "app.ico"

if (-not (Test-Path $exeSrc)) {
    Write-Host "لم يُعثر على dist\HirasaSetup.exe. شغّل build_windows.bat أولاً." -ForegroundColor Red
    exit 1
}

$installDir = Join-Path $env:LOCALAPPDATA "Hirasa"
New-Item -ItemType Directory -Force -Path $installDir | Out-Null
Copy-Item $exeSrc (Join-Path $installDir "HirasaSetup.exe") -Force
if (Test-Path $icoSrc) { Copy-Item $icoSrc (Join-Path $installDir "app.ico") -Force }

$desktop = [Environment]::GetFolderPath("Desktop")
$lnkPath = Join-Path $desktop "Hirasa Invigilation.lnk"
$shell = New-Object -ComObject WScript.Shell
$lnk = $shell.CreateShortcut($lnkPath)
$lnk.TargetPath       = Join-Path $installDir "HirasaSetup.exe"
$lnk.WorkingDirectory = $installDir
$lnk.Description      = "جدول حراسة الامتحانات (يعمل بدون إنترنت)"
$lnk.IconLocation     = (Join-Path $installDir "app.ico") + ",0"
$lnk.Save()

Write-Host "Installed. Shortcut on Desktop: Hirasa Invigilation" -ForegroundColor Green
Write-Host "البيانات تبقى في المجلد: $env:USERPROFILE\HirasaData"
