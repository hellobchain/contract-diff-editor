#!/usr/bin/env bash
# Build and start the stack in the background.
set -euo pipefail

cd "$(dirname "${BASH_SOURCE[0]}")/.."

command -v docker >/dev/null 2>&1 || { echo "[ERROR] docker not found."; exit 1; }
docker compose version >/dev/null 2>&1 || { echo "[ERROR] Docker Compose v2 required: docker compose"; exit 1; }

docker compose up -d --build --remove-orphans
echo "Service started: http://localhost:${APP_PORT:-8080}"
