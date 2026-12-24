@echo off
setlocal

:: Edit these settings for your regular transfers
set "SOURCE_DIR=This PC\Apple iPhone\Internal Storage\DCIM"
set "TARGET_DIR=C:\Backups\iPhone"
set "EXTENSIONS=.jpg .heic .mov"

call "%~dp0.venv\Scripts\activate.bat"
python "%~dp0copy_files.py" "%SOURCE_DIR%" "%TARGET_DIR%" --extensions %EXTENSIONS% %*
pause
