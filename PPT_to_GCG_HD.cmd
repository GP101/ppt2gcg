@echo off
python "%~dp0convert.py" --hd %*
if errorlevel 1 pause
