@echo off
setlocal
set "SRC=%~dp0manifest.xml"
set "DST=%USERPROFILE%\excel-addin"
if not exist "%DST%" mkdir "%DST%"
copy /Y "%SRC%" "%DST%\manifest.xml" >nul
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "3f2b9a54-6c1e-4c77-9a0e-2d7f8b1c4e11" /t REG_SZ /d "%DST%\manifest.xml" /f
echo Selesai. Buka Excel ^> Insert ^> My Add-ins ^> Developer Add-ins ^> Excel AI Chat
pause
