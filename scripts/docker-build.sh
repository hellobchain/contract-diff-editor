#!/usr/bin/env bash
# Build the production Docker image.
# Pass --no-convert (or WITH_CONVERT=false) to skip the local .doc→.docx toolchain
# (LibreOffice + CJK fonts) when a third-party service handles /api/convert-docx.
set -euo pipefail

cd "$(dirname "${BASH_SOURCE[0]}")/.."

IMAGE="${IMAGE:-contract-diff-editor:latest}"
WITH_CONVERT="${WITH_CONVERT:-true}"

for arg in "$@"; do
  case "$arg" in
    --no-convert) WITH_CONVERT=false ;;
    *) echo "[ERROR] unknown argument: $arg"; exit 1 ;;
  esac
done

command -v docker >/dev/null 2>&1 || { echo "[ERROR] docker not found."; exit 1; }

docker build --build-arg WITH_CONVERT="$WITH_CONVERT" -t "$IMAGE" .
echo "Image built: $IMAGE (WITH_CONVERT=$WITH_CONVERT)"
