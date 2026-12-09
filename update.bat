@echo off
cd /d "%~dp0"
python update_site.py %*
pause
