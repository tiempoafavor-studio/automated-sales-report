@echo off
cd /d "%~dp0"
venv\Scripts\python.exe reporte.py >> registro.txt 2>&1