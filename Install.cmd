@echo off
cd /d "%~dp0"
py -3 -m venv .venv
if errorlevel 1 goto failed
".venv\Scripts\python.exe" -m pip install -r requirements.txt
if errorlevel 1 goto failed
echo Installation complete. Double-click Run Report.cmd.
pause
exit /b 0
:failed
echo Installation failed. Install Python 3.10 or newer with the Python launcher and Tkinter, then try again.
pause
exit /b 1
