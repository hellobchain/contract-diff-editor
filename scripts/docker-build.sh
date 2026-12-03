#!/usr/bin/env bash
# Build the production Docker image.
set -euo pipefail

cd "$(dirname "${BASH_SOURCE[0]}")/.."

IMAGE="${IMAGE:-contract-diff-editor:latest}"

command -v docker >/dev/null 2>&1 || { echo "[ERROR] docker not found."; exit 1; }

docker build -t "$IMAGE" .
echo "Image built: $IMAGE"
