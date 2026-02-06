#!/bin/bash

# Donation Receipt Generator - Setup and Run Script for macOS
# This script sets up the environment and runs the donor receipt generator

set -e  # Exit on any error

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
VENV_DIR="$SCRIPT_DIR/.venv"
PYTHON_CMD=""
SHELL_RC=""

echo "========================================"
echo "Donation Receipt Generator - Setup"
echo "========================================"
echo ""

# Determine which shell to use
if [ -n "$ZSH_VERSION" ]; then
    SHELL_RC="$HOME/.zshrc"
    SHELL_NAME="zsh"
elif [ -n "$BASH_VERSION" ]; then
    SHELL_RC="$HOME/.bash_profile"
    SHELL_NAME="bash"
else
    SHELL_RC="$HOME/.zshrc"  # Default to zsh for modern macOS
    SHELL_NAME="zsh"
fi

echo "[1/5] Checking if Python 3 is installed..."
if ! command -v python3 &> /dev/null; then
    echo "Python 3 not found. Installing via Homebrew..."
    
    # Check if Homebrew is installed
    if ! command -v brew &> /dev/null; then
        echo "Homebrew not found. Installing Homebrew..."
        /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
    fi
    
    brew install python3
    echo "✓ Python 3 installed"
else
    echo "✓ Python 3 is already installed"
    python3 --version
fi

PYTHON_CMD=$(command -v python3)

echo ""
echo "[2/5] Creating virtual environment and installing requirements..."
if [ ! -d "$VENV_DIR" ]; then
    echo "Creating venv at $VENV_DIR..."
    $PYTHON_CMD -m venv "$VENV_DIR"
fi

echo "Activating venv and installing requirements..."
source "$VENV_DIR/bin/activate"
pip install --upgrade pip > /dev/null 2>&1
pip install -r "$SCRIPT_DIR/requirements.txt"
echo "✓ Virtual environment created and requirements installed"

echo ""
echo "[3/5] Checking if LibreOffice is installed..."
if [ ! -d "/Applications/LibreOffice.app" ]; then
    echo "LibreOffice not found. Installing via Homebrew..."
    
    if ! command -v brew &> /dev/null; then
        echo "Homebrew not found. Installing Homebrew..."
        /bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"
    fi
    
    brew install libreoffice
    echo "✓ LibreOffice installed"
else
    echo "✓ LibreOffice is already installed"
fi

echo ""
echo "[4/5] Adding soffice to PATH (non-sudo option)..."

SOFFICE_BIN="/Applications/LibreOffice.app/Contents/MacOS/soffice"

# Check if soffice is already available
if command -v soffice &> /dev/null; then
    echo "✓ soffice is already on PATH"
else
    echo "Adding soffice to PATH in $SHELL_RC..."
    
    # Check if the export is already in the shell config
    if ! grep -q 'export PATH.*LibreOffice' "$SHELL_RC" 2>/dev/null; then
        echo 'export PATH="/Applications/LibreOffice.app/Contents/MacOS:$PATH"' >> "$SHELL_RC"
        echo "✓ Added soffice PATH to $SHELL_RC"
    else
        echo "✓ soffice PATH already in $SHELL_RC"
    fi
    
    # Source the shell config for this session
    export PATH="/Applications/LibreOffice.app/Contents/MacOS:$PATH"
fi

# Verify soffice is now available
if command -v soffice &> /dev/null; then
    echo "✓ soffice is available:"
    which soffice
else
    echo "⚠ Warning: soffice not found. PDF conversion may not work."
    echo "  Try restarting your terminal or running: source $SHELL_RC"
fi

echo ""
echo "[5/5] Running Donation Receipt Generator..."
echo "========================================"
echo ""

# Run the main script with venv activated
cd "$SCRIPT_DIR"
source "$VENV_DIR/bin/activate"
python3 "$SCRIPT_DIR/donation_receipt_generator.py"

echo ""
echo "========================================"
echo "Setup and run complete!"
echo "========================================"
