@echo off
rem Start the Outlook bridge in the background (no window). Does nothing if it is already running.
rem Uses pythonw.exe next to the same python.exe that 1_install.bat installed packages into.
cd /d "%~dp0"
set PY=python
where python >nul 2>nul || set PY=py
set PYW=
for /f "usebackq delims=" %%i in (`%PY% -c "import sys,os;print(os.path.join(os.path.dirname(sys.executable),'pythonw.exe'))"`) do set "PYW=%%i"
if not exist "%PYW%" set PYW=pythonw
start "" "%PYW%" web_app.py --bridge
