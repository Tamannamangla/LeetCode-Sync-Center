#!/bin/bash
DIR="$( cd "$( dirname "${BASH_SOURCE[0]}" )" >/dev/null 2>&1 && pwd )"
cd "$DIR"

# Activate Python virtual environment
source venv/bin/activate

# Open browser automatically after 1 second
(sleep 1 && open "http://127.0.0.1:5050") &

# Start application server
python3 app.py
