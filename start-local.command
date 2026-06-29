#!/bin/zsh

cd "$(dirname "$0")"

echo "Starting Cost Checker..."

if ! lsof -nP -iTCP:8787 -sTCP:LISTEN >/dev/null 2>&1; then
  npm run dev:api &
fi

if ! lsof -nP -iTCP:5175 -sTCP:LISTEN >/dev/null 2>&1; then
  npm run dev &
fi

sleep 2
open http://127.0.0.1:5175/

echo ""
echo "Cost Checker is open at http://127.0.0.1:5175/"
echo "Keep this window open while using the app."
echo "Close this window to stop services started by this script."

wait
