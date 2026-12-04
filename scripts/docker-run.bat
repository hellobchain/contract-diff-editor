@echo off
rem Run the built image as a container (requires scripts\docker-build.bat).
setlocal
cd /d "%~dp0.."

if "%IMAGE%"=="" set IMAGE=contract-diff-editor:latest
if "%APP_PORT%"=="" set APP_PORT=8080
if "%CONTAINER_NAME%"=="" set CONTAINER_NAME=contract-diff-editor

where docker >nul 2>nul || (echo [ERROR] docker not found. & exit /b 1)

docker image inspect "%IMAGE%" >nul 2>nul
if errorlevel 1 (
  echo [ERROR] Image %IMAGE% not found. Run scripts\docker-build.bat first.
  exit /b 1
)

docker container inspect "%CONTAINER_NAME%" >nul 2>nul
if not errorlevel 1 (
  echo [ERROR] Container %CONTAINER_NAME% already exists. Run: docker rm -f %CONTAINER_NAME%
  exit /b 1
)

docker run -d --name "%CONTAINER_NAME%" -p %APP_PORT%:80 -v "%CD%\tasks:/app/tasks" -v "%CD%\docs:/app/docs" --restart unless-stopped "%IMAGE%" >nul
if errorlevel 1 exit /b 1

echo Service started: http://localhost:%APP_PORT%
