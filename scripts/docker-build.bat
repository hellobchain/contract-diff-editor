@echo off
rem Build the production Docker image.
rem Pass --no-convert to skip the local .doc->.docx toolchain (LibreOffice + CJK fonts)
rem when a third-party service handles /api/convert-docx.
setlocal
cd /d "%~dp0.."

if "%IMAGE%"=="" set IMAGE=contract-diff-editor:latest
set WITH_CONVERT=true
if /i "%~1"=="--no-convert" set WITH_CONVERT=false

where docker >nul 2>nul || (echo [ERROR] docker not found. & exit /b 1)

docker build --build-arg WITH_CONVERT=%WITH_CONVERT% -t "%IMAGE%" .
if errorlevel 1 exit /b 1

echo Image built: %IMAGE% ^(WITH_CONVERT=%WITH_CONVERT%^)
