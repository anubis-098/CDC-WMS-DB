@echo off
setlocal
rem Step 3.5: start CJWmsAgent.exe in the tray every time the agent's user signs in.
rem Double-click it while signed in as the user who filled in the agent's Settings
rem (the agent key is stored for that user only). It asks for Administrator rights itself.
rem   install-startup-task.bat          create or update the task
rem   install-startup-task.bat remove   delete the task

set "TASK=CJ WMS Excel Agent (tray)"
set "AGENT_EXE=%~dp0CJWmsAgent.exe"

net session >nul 2>&1
if errorlevel 1 (
    echo Asking for Administrator rights...
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -ArgumentList '\"%~1\" \"%USERDOMAIN%\%USERNAME%\"' -Verb RunAs"
    exit /b
)

rem After elevation the second argument is the user who double-clicked the file.
set "AGENT_USER=%~2"
if "%AGENT_USER%"=="" set "AGENT_USER=%USERDOMAIN%\%USERNAME%"

if /i "%~1"=="remove" (
    schtasks /Delete /F /TN "%TASK%"
    if errorlevel 1 goto fail
    goto done
)

if not exist "%AGENT_EXE%" goto missing

echo The agent will start in the tray when this user signs in:
echo     %AGENT_USER%
echo Program: %AGENT_EXE%
echo It must be the same user who entered the agent key in Settings.
choice /C YN /M "Continue"
if errorlevel 2 exit /b 1

rem No time limit (the default 72 hours would stop the tray app), runs on battery, one copy only.
powershell -NoProfile -Command "$ErrorActionPreference = 'Stop'; $u = $env:AGENT_USER; $a = New-ScheduledTaskAction -Execute $env:AGENT_EXE -WorkingDirectory (Split-Path $env:AGENT_EXE); $t = New-ScheduledTaskTrigger -AtLogOn -User $u; $p = New-ScheduledTaskPrincipal -UserId $u -LogonType Interactive -RunLevel Limited; $s = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit ([TimeSpan]::Zero) -MultipleInstances IgnoreNew; Register-ScheduledTask -TaskName $env:TASK -Action $a -Trigger $t -Principal $p -Settings $s -Force | Out-Null"
if errorlevel 1 goto fail
echo Task "%TASK%" created. It starts at the next sign-in of %AGENT_USER%.

:done
echo.
echo Done.
pause
exit /b 0

:missing
echo Not found: %AGENT_EXE%
echo Keep this file in the same folder as CJWmsAgent.exe.
:fail
echo.
echo FAILED. Read the message above.
pause
exit /b 1
