@echo off
rem Build the frontend: install dependencies and produce dist\.
setlocal
cd /d "%~dp0.."

where node >nul 2>nul || (echo [ERROR] node not found. Install Node.js 20.19+ or 22.12+. & exit /b 1)
where npm >nul 2>nul || (echo [ERROR] npm not found. & exit /b 1)

node -v
npm -v

echo [1/2] Installing dependencies: npm ci
call npm ci --no-audit --no-fund
if errorlevel 1 exit /b 1

echo [2/2] Type-checking and building
call npm run build
if errorlevel 1 exit /b 1

echo Build complete: dist\
