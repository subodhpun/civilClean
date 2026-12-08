@echo off
setlocal
echo ============================================================
echo CivicRedact - Offline Government Document Sanitization
echo ============================================================

where node >nul 2>nul
if %ERRORLEVEL% NEQ 0 (
  echo [ERROR] Node.js 20+ is required. Install Node.js LTS before running CivicRedact.
  pause
  exit /b 1
)

if not exist "node_modules" (
  echo [INFO] Installing local dependencies...
  call npm ci --offline || call npm install
)

if not exist "dist" (
  echo [INFO] Building offline production bundle...
  call npm run build
)

echo [INFO] Starting CivicRedact locally on http://127.0.0.1:3000 (Offline Loopback Mode)
set HOST=127.0.0.1
set NODE_ENV=production
start "" http://127.0.0.1:3000
call npm start
