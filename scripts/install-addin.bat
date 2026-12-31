@echo off
setlocal
set "DST=%USERPROFILE%\excel-addin"
set "MAN=%DST%\manifest.xml"
set "ID=3f2b9a54-6c1e-4c77-9a0e-2d7f8b1c4e11"

if not exist "%DST%" mkdir "%DST%"
if exist "%~dp0manifest.xml" (
  copy /Y "%~dp0manifest.xml" "%MAN%" >nul
) else (
  curl -fsSL -o "%MAN%" "https://raw.githubusercontent.com/Areschocolate/excel-ai-chat/master/addin/manifest.xml"
)
if not exist "%MAN%" (
  echo Gagal: manifest.xml tidak tersedia.
  pause
  exit /b 1
)

taskkill /F /IM EXCEL.EXE >nul 2>&1

set "VER=16.0"
reg query "HKCR\Excel.Application\CurVer" 2>nul | find "15" >nul && set "VER=15.0"
reg add "HKCU\Software\Microsoft\Office\%VER%\WEF\Developer" /v "%ID%" /t REG_SZ /d "%MAN%" /f
if errorlevel 1 (
  echo Gagal menulis registry.
  pause
  exit /b 1
)

echo.
echo Terpasang: %MAN%
echo Buka Excel ^> Insert ^> My Add-ins ^> Developer Add-ins ^> Excel AI Chat
echo Base URL & Model sudah otomatis terisi; tinggal masukkan API Key lalu Simpan.
pause
