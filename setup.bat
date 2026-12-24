@echo off
setlocal

echo ==================================================
echo Setting up Windows Recursive File Copy Environment
echo ==================================================

:: Use py -3 if available (defaults to latest Python 3 on Windows), otherwise fallback to python
py -3 --version >nul 2>&1
if %errorlevel% equ 0 (
    set "PYTHON_CMD=py -3"
) else (
    set "PYTHON_CMD=python"
)

echo Using Python command: %PYTHON_CMD%

%PYTHON_CMD% --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not added to PATH.
    echo Please install Python 3.10+ from https://python.org
    pause
    exit /b 1
)

if not exist ".venv" (
    echo Creating virtual environment...
    %PYTHON_CMD% -m venv .venv
)

echo Activating virtual environment and installing dependencies...
call .venv\Scripts\activate.bat

:: Once activated, 'python' inside the .venv automatically points to the new interpreter
python -m pip install --upgrade pip
pip install -r requirements.txt

echo.
echo [SUCCESS] Environment setup complete!
echo To run the tool, use: .venv\Scripts\python.exe copy_files.py --help
pause
