@echo off
powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File "%~dp0install.ps1"
if errorlevel 1 echo Installation failed. See the message above.
pause
