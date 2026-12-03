@echo off
rem Build and start the stack in the background.
setlocal
cd /d "%~dp0.."

if "%APP_PORT%"=="" set APP_PORT=8080

where docker >nul 2>nul || (echo [ERROR] docker not found. & exit /b 1)

docker compose version >nul 2>nul
if errorlevel 1 (
  echo [ERROR] Docker Compose v2 required: docker compose
  exit /b 1
)

docker compose up -d --build --remove-orphans
if errorlevel 1 exit /b 1

echo Service started: http://localhost:%APP_PORT%
