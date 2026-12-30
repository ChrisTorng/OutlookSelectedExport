@echo off
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File "%~dp0uninstall.ps1"
if errorlevel 1 echo Uninstallation failed. See the message above.
pause
