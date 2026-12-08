$ErrorActionPreference = "Stop"
Write-Host "============================================================"
Write-Host "CivicRedact - Offline Document Sanitization Workstation"
Write-Host "============================================================"

if (-not (Get-Command node -ErrorAction SilentlyContinue)) {
  Write-Error "Node.js 20+ is required. Please install Node.js LTS."
  exit 1
}

if (-not (Test-Path "node_modules")) {
  Write-Host "Installing dependencies..."
  npm ci --offline 2>$null
  if ($LASTEXITCODE -ne 0) { npm install }
}

if (-not (Test-Path "dist")) {
  Write-Host "Building production bundle..."
  npm run build
}

$env:HOST = "127.0.0.1"
$env:NODE_ENV = "production"
Start-Process "http://127.0.0.1:3000"
npm start
