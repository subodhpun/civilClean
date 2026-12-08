#!/usr/bin/env bash
set -euo pipefail

echo "============================================================"
echo "CivicRedact - Offline Government Document Sanitization"
echo "============================================================"

if ! command -v node >/dev/null 2>&1; then
  echo "[ERROR] Node.js 20+ is required. Install Node.js LTS before running CivicRedact."
  exit 1
fi

if [ ! -d "node_modules" ]; then
  echo "[INFO] Installing local dependencies..."
  npm ci --offline 2>/dev/null || npm install
fi

if [ ! -d "dist" ]; then
  echo "[INFO] Building offline production bundle..."
  npm run build
fi

export HOST="127.0.0.1"
export NODE_ENV="production"

echo "[INFO] Starting CivicRedact locally on http://127.0.0.1:3000 (Offline Loopback Mode)"
if command -v open >/dev/null 2>&1; then
  (sleep 1 && open "http://127.0.0.1:3000") &
elif command -v xdg-open >/dev/null 2>&1; then
  (sleep 1 && xdg-open "http://127.0.0.1:3000") &
fi

npm start
