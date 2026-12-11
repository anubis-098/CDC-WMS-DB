@echo off
setlocal
rem Step 3.2: make this PC trust the agent's code-signing certificate.
rem Put this file next to trust-signing-cert.ps1 and CJWmsAgent-signing.cer, then double-click it.
rem   install-trust-cert.bat          install
rem   install-trust-cert.bat remove   uninstall

net session >nul 2>&1
if errorlevel 1 (
    echo Asking for Administrator rights...
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -ArgumentList '\"%~1\"' -Verb RunAs"
    exit /b
)

set "SCRIPT=%~dp0trust-signing-cert.ps1"
set "CER=%~dp0CJWmsAgent-signing.cer"
if not exist "%SCRIPT%" set "MISSING=%SCRIPT%"
if not exist "%CER%" set "MISSING=%CER%"
if defined MISSING goto missing

if /i "%~1"=="remove" (
    powershell -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" -CerPath "%CER%" -Remove
) else (
    powershell -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" -CerPath "%CER%"
)
if errorlevel 1 goto fail

echo.
echo Done.
pause
exit /b 0

:missing
echo Not found: %MISSING%
echo Keep this file in the same folder as trust-signing-cert.ps1 and CJWmsAgent-signing.cer.
:fail
echo.
echo FAILED. Read the message above.
pause
exit /b 1
