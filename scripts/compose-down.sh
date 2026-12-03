#!/usr/bin/env bash
# Stop and remove the stack.
set -euo pipefail

cd "$(dirname "${BASH_SOURCE[0]}")/.."

command -v docker >/dev/null 2>&1 || { echo "[ERROR] docker not found."; exit 1; }
docker compose down --remove-orphans
echo "Service stopped"
