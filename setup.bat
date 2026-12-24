@echo off
setlocal

echo ==================================================
echo Setting up Windows Recursive File Copy Environment
echo ==================================================

python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not added to PATH.
    echo Please install Python 3.10+ from https://python.org
    pause
    exit /b 1
)

if not exist ".venv" (
    echo Creating virtual environment...
    python -m venv .venv
)

echo Activating virtual environment and installing dependencies...
call .venv\Scripts\activate.bat
python -m pip install --upgrade pip
pip install -r requirements.txt

echo.
echo [SUCCESS] Environment setup complete!
echo To run the tool, use: .venv\Scripts\python.exe copy_files.py --help
pause
