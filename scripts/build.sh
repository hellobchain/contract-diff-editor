#!/usr/bin/env bash
# Build the frontend: install dependencies and produce dist/.
set -euo pipefail

cd "$(dirname "${BASH_SOURCE[0]}")/.."

command -v node >/dev/null 2>&1 || { echo "[ERROR] node not found. Install Node.js 20.19+ or 22.12+."; exit 1; }
command -v npm >/dev/null 2>&1 || { echo "[ERROR] npm not found."; exit 1; }

echo "Node: $(node -v)  npm: $(npm -v)"
echo "[1/2] Installing dependencies: npm ci"
npm ci --no-audit --no-fund

echo "[2/2] Type-checking and building"
npm run build

echo "Build complete: dist/"
