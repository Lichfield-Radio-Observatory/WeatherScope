@echo off
rem Makes dist\WeatherScope.exe for computers with no Python (needs: pip install pyinstaller)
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
%PY% -m pip install pyinstaller
if errorlevel 1 goto failed
%PY% -m PyInstaller --onefile --windowed --name WeatherScope "WeatherScope_V2.6_221226.py"
if errorlevel 1 goto failed
echo.
echo The program is in the dist folder.
pause
exit /b 0
:failed
echo.
echo FAILED - a step above did not work (see the messages). Nothing was finished.
pause
exit /b 1
