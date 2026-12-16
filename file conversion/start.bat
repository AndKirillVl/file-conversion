@echo off
cd /d "%~dp0"
py -m pip install pywin32 pillow openpyxl pypdf tkinterdnd2 imageio-ffmpeg
if errorlevel 1 goto fail
py converter.py
if errorlevel 1 goto fail
exit /b
:fail
echo.
echo Error. Check that Python is installed from python.org and internet is available.
pause
