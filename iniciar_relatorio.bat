@echo off
cd /d "%~dp0"
if exist ".venv\Scripts\pythonw.exe" (
    ".venv\Scripts\pythonw.exe" relatorio_app.py
) else (
    pythonw relatorio_app.py
)
