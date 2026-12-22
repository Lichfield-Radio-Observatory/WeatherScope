@echo off
rem Run this on a computer WITH the internet. It downloads every package into offline_packages.
rem Then copy this whole folder to the other computer and run Install_WeatherScope.bat there.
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
%PY% -m pip download -d offline_packages numpy pandas scipy matplotlib pyqt5 xlrd openpyxl python-docx python-pptx pillow
if errorlevel 1 goto failed
echo.
echo Finished. Copy this whole folder (with offline_packages) to the other computer.
echo Both computers need the same version of Python and the same kind of Windows.
pause
exit /b 0
:failed
echo.
echo FAILED - a step above did not work (see the messages). Nothing was finished.
pause
exit /b 1
