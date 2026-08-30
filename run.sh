#!/bin/bash
# Daily Sales Receipt to ExcelGLJNL Runner Script (Mac / Linux)

# Change directory to the script's location
cd "$(dirname "$0")"

echo "============================================================"
echo " Starting Daily Sales Receipt to ExcelGLJNL Conversion..."
echo "============================================================"

# Check if python3 is installed
if ! command -v python3 &> /dev/null; then
    echo "[ERROR] python3 could not be found. Please install Python 3."
    exit 1
fi

# Run the python conversion script
python3 convert_receipts.py "$@"

EXIT_CODE=$?
if [ $EXIT_CODE -eq 0 ]; then
    echo "============================================================"
    echo " [DONE] Conversion completed successfully!"
    echo " Output files are saved in: ./RV/ExcelGLJNL.xlsx and ./RV/GLJNL.TXT"
    echo "============================================================"
else
    echo "============================================================"
    echo " [ERROR] Conversion failed with exit code $EXIT_CODE"
    echo "============================================================"
fi

exit $EXIT_CODE
