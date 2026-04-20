#!/bin/bash
# PubMed MSL Summarizer - Launch Script

cd "$(dirname "$0")"

echo "🔬 Starting PubMed MSL Summarizer..."
echo ""

# Check Python
if ! command -v python3 &> /dev/null; then
    echo "❌ Python 3 is required. Please install it first."
    exit 1
fi

# Install dependencies if needed
echo "📦 Checking dependencies..."
pip3 install -q -r requirements.txt

echo ""
echo "🚀 Launching app at http://localhost:8501"
echo "   Press Ctrl+C to stop."
echo ""

python3 -m streamlit run app.py --server.port 8501
