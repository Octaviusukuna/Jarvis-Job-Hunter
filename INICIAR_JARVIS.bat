@echo off
cd /d "%~dp0"
python -m pip install --quiet openpyxl
python jarvis_job_hunter.py
pause
