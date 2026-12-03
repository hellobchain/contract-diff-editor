@echo off
rem Build the production Docker image.
setlocal
cd /d "%~dp0.."

if "%IMAGE%"=="" set IMAGE=contract-diff-editor:latest

where docker >nul 2>nul || (echo [ERROR] docker not found. & exit /b 1)

docker build -t "%IMAGE%" .
if errorlevel 1 exit /b 1

echo Image built: %IMAGE%
