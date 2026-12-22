@echo off
rem Installs the Python packages WeatherScope uses. Uses the offline_packages folder when it is present (no internet needed).
cd /d "%~dp0"
set PY=
for %%P in ("%USERPROFILE%\radioconda\python.exe" "C:\ProgramData\radioconda\python.exe" "%USERPROFILE%\miniforge3\python.exe" "%USERPROFILE%\miniconda3\python.exe" "%USERPROFILE%\anaconda3\python.exe") do (
  if not defined PY if exist %%P set PY=%%P
)
if not defined PY ( where py >nul 2>nul && set PY=py -3 )
if not defined PY ( where python >nul 2>nul && set PY=python )
if not defined PY (
  echo Python was not found. Install radioconda ^(GNU Radio^) or Python 3 from python.org ^(tick "Add Python to PATH"^), then run this again.
  pause
  exit /b 1
)
if exist offline_packages (
  %PY% -m pip install --no-index --find-links offline_packages numpy pandas scipy matplotlib pyqt5 xlrd openpyxl python-docx python-pptx pillow
) else (
  %PY% -m pip install numpy pandas scipy matplotlib pyqt5 xlrd openpyxl python-docx python-pptx pillow
)
if errorlevel 1 goto failed
echo.
echo Finished. Start the program with Run_WeatherScope_V2.6_221226.bat
pause
exit /b 0
:failed
echo.
echo FAILED - a step above did not work (see the messages). Nothing was finished.
pause
exit /b 1
