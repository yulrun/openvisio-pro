@echo off
setlocal EnableDelayedExpansion

rem Run from the repository root regardless of where the script is launched.
cd /d "%~dp0"

where node >nul 2>&1
if errorlevel 1 goto :nonode
where npm >nul 2>&1
if errorlevel 1 goto :nonode

if "%PORT%"=="" set "PORT=5173"
set "CHECK_ONLY=0"
set "OPEN_BROWSER=1"
set "EXTRA_ARGS="

:parse
if "%~1"=="" goto :parsed
if /i "%~1"=="--check" (
  set "CHECK_ONLY=1"
) else if /i "%~1"=="--no-open" (
  set "OPEN_BROWSER=0"
) else (
  set "EXTRA_ARGS=!EXTRA_ARGS! %~1"
)
shift
goto :parse
:parsed

if not exist "node_modules" (
  echo node_modules not found. Installing dependencies with npm install...
  call npm install
  if errorlevel 1 exit /b 1
)

if "%CHECK_ONLY%"=="1" (
  echo OpenVisio Pro environment check passed.
  echo   Directory: %CD%
  for /f "delims=" %%v in ('node -v') do echo   Node:      %%v
  for /f "delims=" %%v in ('npm -v') do echo   npm:       %%v
  echo   Port:      %PORT%
  exit /b 0
)

set "VITE_ARGS=--port %PORT%"
if "%OPEN_BROWSER%"=="1" set "VITE_ARGS=!VITE_ARGS! --open"
set "VITE_ARGS=!VITE_ARGS!!EXTRA_ARGS!"

echo Starting OpenVisio Pro at http://localhost:%PORT%/
echo Press Ctrl+C to stop the server.
call npm run dev -- !VITE_ARGS!
exit /b %ERRORLEVEL%

:nonode
echo Error: Node.js and npm are required to run OpenVisio Pro. 1>&2
echo Install Node.js from https://nodejs.org/ or via winget (winget install OpenJS.NodeJS.LTS). 1>&2
exit /b 1
