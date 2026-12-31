@echo off
setlocal
set "DST=%USERPROFILE%\excel-addin"
set "MAN=%DST%\llmaddin-manifest.xml"
set "ID=fb886658-68fe-4712-90d5-0cf1c32e4913"

if not exist "%DST%" mkdir "%DST%"
if exist "%~dp0llmaddin-manifest.xml" (
  copy /Y "%~dp0llmaddin-manifest.xml" "%MAN%" >nul
) else (
  curl -fsSL -o "%MAN%" "https://crispstrobe.github.io/ExcelLLMAddin/manifest.xml"
)
if not exist "%MAN%" (
  echo Gagal: file manifest tidak ada.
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
echo 1. Buka Excel ^> tab Home ^> klik "LLM Settings" (atau Insert ^> My Add-ins ^> Developer Add-ins).
echo 2. Provider: OpenAI ^| Model: opencode ^| Base URL override: https://rikz3zg.abc-tunnel.us/v1
pause
