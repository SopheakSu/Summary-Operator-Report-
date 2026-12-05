@echo off
REM ==========================================================
REM  Build OperatorEvaluation.exe  (run once on a Windows PC)
REM  Needs Python 3.10 - 3.12 from https://www.python.org
REM  (tick "Add python.exe to PATH" when installing)
REM ==========================================================
cd /d "%~dp0"
echo.
echo [1/3] Checking Python...
python --version || (echo Python not found. Install Python from python.org first. & pause & exit /b 1)

echo [2/3] Installing libraries (needs internet, only first time)...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt pyinstaller || (echo Install failed & pause & exit /b 1)

echo [3/3] Building exe... (2-5 minutes)
python -m PyInstaller --noconfirm --onefile --windowed ^
  --name OperatorEvaluation ^
  --hidden-import babel.numbers --hidden-import PIL._tkinter_finder ^
  --collect-data tkcalendar ^
  app.py || (echo Build failed & pause & exit /b 1)

echo.
echo ==========================================================
echo  DONE!  Your program is here:  dist\OperatorEvaluation.exe
echo  Copy that one file to any Windows PC - no Python needed.
echo ==========================================================
explorer dist
pause
