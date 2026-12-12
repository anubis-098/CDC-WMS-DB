@echo off
setlocal
rem Makes this PC trust what the agent needs. Keep this file in the agent folder (C:\CJWMSAgent) and double-click it.
rem   1. CJWmsAgent-signing.cer : the agent's code-signing certificate (Windows trusts CJWmsAgent.exe)
rem   2. hdc-root-ca.cer        : the root CA of the server's HTTPS certificate (the agent can reach https://10.84.185.1:8085)
rem A file that is not in the folder is skipped.
rem   install-trust-cert.bat          install
rem   install-trust-cert.bat remove   uninstall

set "SIGNING_CER=%~dp0CJWmsAgent-signing.cer"
set "SERVER_CA_CER=%~dp0hdc-root-ca.cer"

net session >nul 2>&1
if errorlevel 1 (
    echo Asking for Administrator rights...
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -ArgumentList '\"%~1\"' -Verb RunAs"
    exit /b
)

set "MODE="
if /i "%~1"=="remove" set "MODE=-Remove"
set "DONE=0"
set "FAILED=0"

if exist "%SIGNING_CER%" (
    echo [1/2] Agent code-signing certificate
    if not exist "%~dp0trust-signing-cert.ps1" (
        echo Not found: trust-signing-cert.ps1 must be in this folder
        set "FAILED=1"
    ) else (
        powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0trust-signing-cert.ps1" -CerPath "%SIGNING_CER%" %MODE%
        if errorlevel 1 (set "FAILED=1") else (set "DONE=1")
    )
) else (
    echo [1/2] Skipped: CJWmsAgent-signing.cer is not in this folder
)
echo.

if exist "%SERVER_CA_CER%" (
    echo [2/2] Server HTTPS root CA
    if not exist "%~dp0trust-server-cert.ps1" (
        echo Not found: trust-server-cert.ps1 must be in this folder
        set "FAILED=1"
    ) else (
        powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0trust-server-cert.ps1" -CerPath "%SERVER_CA_CER%" %MODE%
        if errorlevel 1 (set "FAILED=1") else (set "DONE=1")
    )
) else (
    echo [2/2] Skipped: hdc-root-ca.cer is not in this folder
)
echo.

if "%FAILED%"=="1" goto fail
if "%DONE%"=="0" (
    echo Nothing to do: put CJWmsAgent-signing.cer and/or hdc-root-ca.cer next to this file.
    goto fail
)
echo Done.
pause
exit /b 0

:fail
echo FAILED. Read the message above.
pause
exit /b 1
