#!/bin/sh
cd "$(dirname "$0")" || exit 1
[ -f app.py ] || cd ..
if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3.11 or newer is required. Install it and run this file again."
  exit 1
fi
if [ ! -x .venv/bin/python ]; then
  echo "Creating the Python environment..."
  python3 -m venv .venv || { echo "Could not create the virtual environment. On Debian/Ubuntu install python3-venv."; exit 1; }
fi
echo "Installing dependencies; internet is required..."
.venv/bin/python -m pip install -r requirements.txt || { echo "Dependency installation failed."; exit 1; }
echo "Open http://localhost:3000 in your browser. Keep this window open while using the app."
if command -v open >/dev/null 2>&1; then open http://localhost:3000; elif command -v xdg-open >/dev/null 2>&1; then xdg-open http://localhost:3000 >/dev/null 2>&1 & fi
.venv/bin/python app.py
