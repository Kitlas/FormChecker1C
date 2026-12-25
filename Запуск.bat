@echo off
if exist "%~dp0.venv\Scripts\pythonw.exe" (
  start "" "%~dp0.venv\Scripts\pythonw.exe" "%~dp0monitor_1c.py"
) else (
  start "" pythonw.exe "%~dp0monitor_1c.py"
)
