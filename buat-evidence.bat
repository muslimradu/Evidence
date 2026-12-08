@echo off
setlocal EnableExtensions
chcp 65001 >nul
set "SCRIPT=%~dp0buat_evidence.py"
if not exist "%SCRIPT%" set "SCRIPT=%~dp0..\buat_evidence.py"
if not exist "%SCRIPT%" (
  echo File buat_evidence.py tidak ada di folder ini atau di folder di atasnya.
  pause
  exit /b 1
)

set "PY="
where py >nul 2>&1 && set "PY=py -3"
if not defined PY (
  where python >nul 2>&1 && set "PY=python"
)
if not defined PY (
  echo Python belum terpasang. Install dari https://www.python.org/downloads/ lalu jalankan lagi.
  pause
  exit /b 1
)

%PY% -c "import openpyxl, PIL" >nul 2>&1
if errorlevel 1 (
  echo Memasang library yang dibutuhkan ^(openpyxl, pillow^)...
  %PY% -m pip install --quiet openpyxl pillow
  if errorlevel 1 (
    echo Gagal memasang library. Cek koneksi internet lalu coba lagi.
    pause
    exit /b 1
  )
)

%PY% "%SCRIPT%" %*
if errorlevel 1 (
  pause
  exit /b 1
)
echo.
echo Selesai.
timeout /t 5 >nul
exit /b 0
