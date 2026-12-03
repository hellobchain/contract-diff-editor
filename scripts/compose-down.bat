@echo off
rem Stop and remove the stack.
setlocal
cd /d "%~dp0.."

where docker >nul 2>nul || (echo [ERROR] docker not found. & exit /b 1)

docker compose down --remove-orphans
if errorlevel 1 exit /b 1

echo Service stopped
