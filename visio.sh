#!/usr/bin/env bash
set -euo pipefail

# Resolve repository root relative to this script so it works from any directory.
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"

# Ensure common macOS Node/npm locations are on PATH when launched outside a login shell.
export PATH="/opt/homebrew/bin:/usr/local/bin:${PATH:-/usr/bin:/bin:/usr/sbin:/sbin}"

if ! command -v node >/dev/null 2>&1; then
  NVM_DIR="${NVM_DIR:-$HOME/.nvm}"
  if [[ -s "$NVM_DIR/nvm.sh" ]]; then
    # shellcheck disable=SC1090
    source "$NVM_DIR/nvm.sh"
  fi
fi

if ! command -v node >/dev/null 2>&1 || ! command -v npm >/dev/null 2>&1; then
  echo "Error: Node.js and npm are required to run OpenVisio Pro." >&2
  echo "Install Node.js from https://nodejs.org/ or via Homebrew (brew install node)." >&2
  exit 1
fi

PORT="${PORT:-5173}"
CHECK_ONLY=false
OPEN_BROWSER=true
EXTRA_ARGS=()

for arg in "$@"; do
  case "$arg" in
    --check)
      CHECK_ONLY=true
      ;;
    --no-open)
      OPEN_BROWSER=false
      ;;
    *)
      EXTRA_ARGS+=("$arg")
      ;;
  esac
done

if [[ ! -d "$SCRIPT_DIR/node_modules" ]]; then
  echo "node_modules not found. Installing dependencies with npm install..."
  npm install
fi

if [[ "$CHECK_ONLY" == true ]]; then
  echo "OpenVisio Pro environment check passed."
  echo "  Directory: $SCRIPT_DIR"
  echo "  Node:      $(node -v)"
  echo "  npm:       $(npm -v)"
  echo "  Port:      $PORT"
  exit 0
fi

VITE_ARGS=("--port" "$PORT")
if [[ "$OPEN_BROWSER" == true ]]; then
  VITE_ARGS+=("--open")
fi
if [[ ${#EXTRA_ARGS[@]} -gt 0 ]]; then
  VITE_ARGS+=("${EXTRA_ARGS[@]}")
fi

echo "Starting OpenVisio Pro at http://localhost:${PORT}/"
echo "Press Ctrl+C to stop the server."
exec npm run dev -- "${VITE_ARGS[@]}"
