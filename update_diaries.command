#!/bin/bash
set -e
cd "$(dirname "$0")"

if [ "$#" -lt 1 ]; then
  echo "Usage: Drag your Excel workbook onto this file, or run:"
  echo "  ./update_diaries.command \"/path/to/Treadmill master excel.xlsx\""
  echo
  read -r -p "Path to your Excel workbook: " WORKBOOK
else
  WORKBOOK="$1"
fi

if [ ! -f "$WORKBOOK" ]; then
  echo "Workbook not found: $WORKBOOK"
  read -r -p "Press Return to close..."
  exit 1
fi

if [ -x ".venv/bin/python" ]; then
  PYTHON=".venv/bin/python"
else
  PYTHON="python3"
fi

"$PYTHON" update_diaries.py "$WORKBOOK"
echo
read -r -p "Finished. Press Return to close..."
