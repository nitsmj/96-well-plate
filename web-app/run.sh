#!/usr/bin/env bash
set -euo pipefail

DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PORT="${WELL_PLATE_PORT:-5050}"
URL="http://127.0.0.1:${PORT}"

echo "Starting WellPlate Studio at ${URL} ..."
(sleep 1 && command -v xdg-open >/dev/null 2>&1 && xdg-open "${URL}" >/dev/null 2>&1 || true) &
exec "${DIR}/.venv/bin/python3" "${DIR}/app.py"
