@echo off
rem Start the K-SACCR desktop preview (#861).
rem
rem Double-click this file in File Explorer, or run it from a terminal. It finds
rem the repository checkout from its own folder, checks the checkout's Python
rem environment, PySide6 and the demo data with the preview's --check, and says
rem what to install when something is missing; otherwise it starts the preview
rem with pythonw.exe, without a console, and closes. The workbook's Ribbon
rem command K-SACCR Desktop copies the path of this file; Excel starts no program.

setlocal
for %%I in ("%~dp0..\..") do set "CHECKOUT=%%~fI"
set "SCRIPT=%CHECKOUT%\desktop\preview\ksaccr_desktop_preview.py"
set "PYTHON=%CHECKOUT%\.venv\Scripts\python.exe"
set "PYTHONW=%CHECKOUT%\.venv\Scripts\pythonw.exe"

if not exist "%SCRIPT%" goto :noscript
if not exist "%PYTHON%" goto :novenv
if not exist "%PYTHONW%" goto :novenv

"%PYTHON%" "%SCRIPT%" --check
set "CODE=%ERRORLEVEL%"
if "%CODE%"=="0" goto :start
if "%CODE%"=="2" goto :nopyside
if "%CODE%"=="3" goto :nodata
echo.
echo The check of the desktop preview ended with code %CODE%; the lines above say why.
echo Errors of the preview are written to %TEMP%\K-SACCR_desktop_preview.log.
goto :failed

:start
start "" "%PYTHONW%" "%SCRIPT%"
endlocal
exit /b 0

:noscript
echo The desktop preview is not in this checkout:
echo   %SCRIPT%
echo Update the checkout with git pull.
goto :failed

:novenv
echo The desktop preview needs a Python environment in the checkout, which has none:
echo   %CHECKOUT%\.venv
echo.
echo In a terminal, once, with Python 3.10 or later:
echo   cd /d "%CHECKOUT%"
echo   python -m venv .venv
echo   .venv\Scripts\python.exe -m pip install PySide6
goto :failed

:nopyside
echo.
echo The desktop preview cannot use PySide6 in the checkout's Python environment.
echo The lines above say which Python was used, what went wrong and the next step: a PySide6
echo that is missing is installed, one that is damaged is removed and installed again.
goto :failed

:nodata
echo.
echo The demo data of the desktop preview is missing from the checkout: the five
echo CRE99 examples of tests\fixtures and tests\expected, the parameters of
echo desktop\preview\demo_params.json or the calendar rule of tools\business_calendar.py.
echo Restore them, for example with: git checkout -- tests desktop tools
goto :failed

:failed
echo.
pause
endlocal
exit /b 1
