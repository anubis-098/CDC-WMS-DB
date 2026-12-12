@echo off
setlocal
rem Updates the dashboard on the server: git pull, rebuild the containers, then (optionally) import the layout.
rem Double-click it on the server. .env, certs\ (HTTPS certificate) and the Excel folder are not in git, so they are kept.

cd /d "%~dp0.."
echo Folder: %CD%
echo.

where git >nul 2>&1
if errorlevel 1 (
    echo git was not found. Install Git for Windows or run this from a Git-enabled prompt.
    goto fail
)
docker info >nul 2>&1
if errorlevel 1 (
    echo Docker is not running. Start Docker Desktop and try again.
    goto fail
)

rem Stop before pulling if files from git were edited on this server, so nothing is overwritten or half-merged.
set "CHANGED="
for /f "delims=" %%L in ('git status --porcelain --untracked-files^=no') do set "CHANGED=1"
if defined CHANGED (
    echo These files from git were changed on this server:
    git status --short --untracked-files=no
    echo.
    echo Keep a copy of them, then undo the changes with "git checkout -- <file>" and run this again.
    goto fail
)

if exist "certs\server.crt" if exist "certs\server.key" goto cert_ok
echo WARNING: certs\server.crt or certs\server.key is missing - the website will start as plain HTTP.
choice /c YN /m "Continue anyway"
if errorlevel 2 goto fail
goto pull
:cert_ok
echo HTTPS certificate found in certs\ - it is kept as it is.

:pull
echo.
echo [1/3] git pull
git pull --ff-only
if errorlevel 1 (
    echo git pull failed. Read the message above.
    goto fail
)

echo.
echo [2/3] docker compose up -d --build  (takes a few minutes)
docker compose up -d --build
if errorlevel 1 (
    echo docker compose failed. Read the message above.
    goto fail
)

echo.
echo Waiting for the backend...
powershell -NoProfile -Command "for ($i = 0; $i -lt 60; $i++) { try { Invoke-RestMethod http://127.0.0.1:8000/health -TimeoutSec 3 | Out-Null; exit 0 } catch { Start-Sleep 2 } }; exit 1"
if errorlevel 1 (
    echo The backend did not answer within 2 minutes. Check: docker compose logs backend
    goto fail
)
docker compose logs frontend 2>nul | findstr /c:"cj-wms:"

echo.
echo [3/3] Layout
echo Import layouts\dry-operation-dashboard.json? It replaces the current layout - a backup is saved first.
echo Choose N to keep the layout that is on the dashboard now.
choice /c YN /m "Import the layout"
if errorlevel 2 goto done
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0import-layout.ps1"
if errorlevel 1 goto fail

:done
echo.
echo Update finished.
pause
exit /b 0

:fail
echo.
echo FAILED. Read the message above.
pause
exit /b 1
