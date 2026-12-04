#!/usr/bin/env bash
# Run the built image as a container (requires scripts/docker-build.sh).
set -euo pipefail

cd "$(dirname "${BASH_SOURCE[0]}")/.."

IMAGE="${IMAGE:-contract-diff-editor:latest}"
PORT="${APP_PORT:-8080}"
NAME="${CONTAINER_NAME:-contract-diff-editor}"

command -v docker >/dev/null 2>&1 || { echo "[ERROR] docker not found."; exit 1; }

if ! docker image inspect "$IMAGE" >/dev/null 2>&1; then
  echo "[ERROR] Image $IMAGE not found. Run scripts/docker-build.sh first."
  exit 1
fi

if docker container inspect "$NAME" >/dev/null 2>&1; then
  echo "[ERROR] Container $NAME already exists. Run: docker rm -f $NAME"
  exit 1
fi

docker run -d --name "$NAME" -p "${PORT}:80" -v "$(pwd)/tasks:/app/tasks" -v "$(pwd)/docs:/app/docs" --restart unless-stopped "$IMAGE" >/dev/null
echo "Service started: http://localhost:${PORT}"
