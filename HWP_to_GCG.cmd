@echo off
python "%~dp0notices.py" %*
if errorlevel 1 pause
