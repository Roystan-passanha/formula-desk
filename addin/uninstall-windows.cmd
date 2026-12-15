@echo off
rem Removes Formula Desk from Excel on Windows.
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "1143f8bb-ac1a-4247-a5c0-9d4d7a06be3e" /f >nul 2>&1
if exist "%LOCALAPPDATA%\FormulaDesk\manifest.xml" del "%LOCALAPPDATA%\FormulaDesk\manifest.xml"
echo Formula Desk removed. Close Excel and open it again.
pause
