@echo off
rem Local runner: no argument starts the dev server; "preview" serves dist\ with Vite;
rem "serve" starts the single-process static + API server.
setlocal
cd /d "%~dp0.."

if "%APP_HOST%"=="" set APP_HOST=127.0.0.1

where node >nul 2>nul || (echo [ERROR] node not found. & exit /b 1)

if not exist node_modules (
  echo node_modules not found, installing dependencies...
  call npm ci --no-audit --no-fund
  if errorlevel 1 exit /b 1
)

if /i "%~1"=="preview" goto preview
if /i "%~1"=="serve" goto serve
if /i "%~1"=="dev" goto dev
if not "%~1"=="" goto usage

:dev

if "%APP_PORT%"=="" set APP_PORT=5173
echo Dev server: http://%APP_HOST%:%APP_PORT%
call npm run dev -- --host %APP_HOST% --port %APP_PORT%
exit /b %errorlevel%

:preview
if not exist dist (
  echo [ERROR] dist\ not found. Run scripts\build.bat first.
  exit /b 1
)
if "%APP_PORT%"=="" set APP_PORT=4173
echo Preview server: http://%APP_HOST%:%APP_PORT%
call npm run preview -- --host %APP_HOST% --port %APP_PORT%
exit /b %errorlevel%

:serve
if not exist dist (
  echo [ERROR] dist\ not found. Run scripts\build.bat first.
  exit /b 1
)
rem The API runs the TypeScript sources directly, which needs Node's type stripping.
for /f "delims=" %%v in ('node -v') do set NODE_VERSION=%%v
node -e "const [major, minor] = process.versions.node.split('.').map(Number); process.exit(major > 22 || (major === 22 && minor >= 18) ? 0 : 1)"
if errorlevel 1 (
  echo [ERROR] serve needs Node.js 22.18+ ^(current: %NODE_VERSION%^).
  exit /b 1
)
if "%APP_PORT%"=="" set APP_PORT=8080
echo Static + API server: http://%APP_HOST%:%APP_PORT%
call npm run server
exit /b %errorlevel%

:usage
echo Usage: scripts\run.bat [dev^|preview^|serve]
exit /b 1
