#!/bin/bash
# Double-click this file to launch the Content Upload Validator (macOS).
cd "$(dirname "$0")/DO NOT TOUCH" || { echo "Cannot find the 'DO NOT TOUCH' folder — keep it next to this launcher."; read -p "Press Enter to close."; exit 1; }
echo "Setting up (first run only, may take a minute)..."
if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3 is not installed. Get it from https://www.python.org/downloads/ then re-run."
  read -p "Press Enter to close."; exit 1
fi
python3 -m venv .venv 2>/dev/null
source .venv/bin/activate
pip install -q --disable-pip-version-check -r requirements.txt
python app.py
read -p "Press Enter to close."
