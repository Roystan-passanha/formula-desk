@echo off
rem Formula Desk for Excel on Windows: downloads the add-in file and tells Excel where it is.
rem It writes one entry under HKEY_CURRENT_USER (your user only, no admin rights needed). Run uninstall-windows.cmd to remove it.
setlocal
set "DIR=%LOCALAPPDATA%\FormulaDesk"
echo.
echo Installing Formula Desk for Excel...
if not exist "%DIR%" mkdir "%DIR%"
curl -fsSL "https://roystan-passanha.github.io/formula-desk/addin/manifest.xml" -o "%DIR%\manifest.xml"
if errorlevel 1 (
  echo Could not download the add-in file. Check the internet connection and try again.
  pause
  exit /b 1
)
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "1143f8bb-ac1a-4247-a5c0-9d4d7a06be3e" /t REG_SZ /d "%DIR%\manifest.xml" /f >nul
if errorlevel 1 (
  echo Could not register the add-in with Excel.
  pause
  exit /b 1
)
echo.
echo Done. Close Excel completely and open it again.
echo Then open a workbook and choose Home ^> Add-ins ^> Formula Desk.
echo.
pause
