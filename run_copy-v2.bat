@echo off
setlocal

if not exist "%~dp0.venv\Scripts\activate.bat" (
    echo [ERROR] Virtual environment not found. Please run setup.bat first.
    pause
    exit /b 1
)

:: Edit these settings for your regular transfers
set "SOURCE_DIR=This PC\Apple iPhone\Internal Storage\DCIM"
set "TARGET_DIR=C:\Backups\iPhone"
set "EXTENSIONS=.jpg .heic .mov"

call "%~dp0.venv\Scripts\activate.bat"
python "%~dp0copy_files.py" "%SOURCE_DIR%" "%TARGET_DIR%" --extensions %EXTENSIONS% --skipExisting %*
pause
