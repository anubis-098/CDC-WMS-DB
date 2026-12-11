@echo off
rem Double-click on the server to import the dashboard layout (asks for the Edit PIN).
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0import-layout.ps1" %*
echo.
pause
