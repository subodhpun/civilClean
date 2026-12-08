@echo off
setlocal
set "APP_DIR=%~dp0"
set "APP_DIR=%APP_DIR:~0,-1%"

if not exist "%APP_DIR%\node_modules" (
  echo [INFO] Installing dependencies first...
  cd /d "%APP_DIR%"
  call npm ci --offline || call npm install
)

if not exist "%APP_DIR%\dist" (
  echo [INFO] Building offline bundle...
  cd /d "%APP_DIR%"
  call npm run build
)

powershell -NoProfile -ExecutionPolicy Bypass -Command "$ws = New-Object -ComObject WScript.Shell; $desk = [Environment]::GetFolderPath('Desktop'); $s = $ws.CreateShortcut((Join-Path $desk 'CivicRedact.lnk')); $s.TargetPath = 'wscript.exe'; $s.Arguments = '\"%APP_DIR%\CivicRedact-App.vbs\"'; $s.WorkingDirectory = '%APP_DIR%'; $s.Description = 'Ministry of Home Affairs — CivicRedact Offline Workstation'; $s.IconLocation = '%APP_DIR%\public\desktop-icon.ico,0'; $s.Save()"

echo.
echo [DONE] Created "CivicRedact" shortcut on your Desktop.
echo You can now double-click the CivicRedact Desktop icon anytime to launch the app directly with no terminal or code window!
pause
