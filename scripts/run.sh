#!/usr/bin/env bash
# Local runner: no argument starts the dev server; "preview" serves dist/ with Vite;
# "serve" starts the single-process static + API server.
set -euo pipefail

cd "$(dirname "${BASH_SOURCE[0]}")/.."

MODE="${1:-dev}"
HOST="${APP_HOST:-127.0.0.1}"

command -v node >/dev/null 2>&1 || { echo "[ERROR] node not found."; exit 1; }

if [ ! -d node_modules ]; then
  echo "node_modules not found, installing dependencies..."
  npm ci --no-audit --no-fund
fi

if [ "$MODE" = "preview" ]; then
  [ -d dist ] || { echo "[ERROR] dist/ not found. Run scripts/build.sh first."; exit 1; }
  PORT="${APP_PORT:-4173}"
  echo "Preview server: http://${HOST}:${PORT}"
  exec npm run preview -- --host "$HOST" --port "$PORT"
fi

if [ "$MODE" = "serve" ]; then
  [ -d dist ] || { echo "[ERROR] dist/ not found. Run scripts/build.sh first."; exit 1; }
  # The API runs the TypeScript sources directly, which needs Node's type stripping.
  node -e 'const [major, minor] = process.versions.node.split(".").map(Number); process.exit(major > 22 || (major === 22 && minor >= 18) ? 0 : 1)' \
    || { echo "[ERROR] serve needs Node.js 22.18+ (current: $(node -v))."; exit 1; }
  export APP_HOST="$HOST"
  export APP_PORT="${APP_PORT:-8080}"
  echo "Static + API server: http://${HOST}:${APP_PORT}"
  exec npm run server
fi

if [ "$MODE" != "dev" ]; then
  echo "Usage: scripts/run.sh [dev|preview|serve]"
  exit 1
fi

PORT="${APP_PORT:-5173}"
echo "Dev server: http://${HOST}:${PORT}"
exec npm run dev -- --host "$HOST" --port "$PORT"
