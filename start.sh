#!/bin/bash
echo ""
echo " =========================================="
echo "  ResultSync - Starting..."
echo " =========================================="
echo ""

# Check Python
if ! command -v python3 &> /dev/null; then
    echo " ERROR: Python 3 is not installed."
    echo " Install it from https://python.org"
    exit 1
fi

# Install dependencies
echo " Checking dependencies..."
pip3 install -r requirements.txt -q 2>/dev/null || pip install -r requirements.txt -q

echo ""
echo " Opening ResultSync in your browser..."
echo " If it does not open, go to: http://127.0.0.1:5000"
echo ""
echo " Press Ctrl+C to stop ResultSync."
echo ""

# Open browser after delay
(sleep 2 && open http://127.0.0.1:5000 2>/dev/null || \
           xdg-open http://127.0.0.1:5000 2>/dev/null) &

# Run the app
python3 server.py
