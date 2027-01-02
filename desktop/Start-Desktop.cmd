@echo off
rem Start the K-SACCR desktop application (#1012).
rem
rem Double-click this file in File Explorer, or run it from a terminal. It finds the
rem repository checkout from its own folder, checks the checkout's Python environment
rem and PySide6 with the application's --check, and says what to do when something is
rem missing; otherwise it starts the application with pythonw.exe, without a console,
rem and closes. Arguments are passed on: Start-Desktop.cmd --demo starts the
rem demonstration engine. The Run button uses the engine workbook of Settings,
rem Application. An error after the start is not shown without a console: run
rem   ..\.venv\Scripts\python.exe -m ksaccr_desktop
rem in the desktop folder of the checkout to see it. A wrong argument (--theme takes
rem Light or Dark) ends without a message for the same reason.

setlocal
for %%I in ("%~dp0..") do set "CHECKOUT=%%~fI"
set "APP=%CHECKOUT%\desktop\ksaccr_desktop\__main__.py"
set "PYTHON=%CHECKOUT%\.venv\Scripts\python.exe"
set "PYTHONW=%CHECKOUT%\.venv\Scripts\pythonw.exe"

if not exist "%APP%" goto :noapp
if not exist "%PYTHON%" goto :novenv
if not exist "%PYTHONW%" goto :novenv

cd /d "%CHECKOUT%\desktop"
"%PYTHON%" -m ksaccr_desktop --check
set "CODE=%ERRORLEVEL%"
if not "%CODE%"=="0" goto :failed

start "" "%PYTHONW%" -m ksaccr_desktop %*
endlocal
exit /b 0

:noapp
echo The desktop application is not in this checkout:
echo   %APP%
echo Update the checkout with git pull.
goto :failed

:novenv
echo The desktop application needs a Python environment in the checkout, which has none:
echo   %CHECKOUT%\.venv
echo.
echo In a terminal, once, with Python 3.10 or later:
echo   cd /d "%CHECKOUT%"
echo   python -m venv .venv
echo   .venv\Scripts\python.exe -m pip install PySide6
echo   .venv\Scripts\python.exe -m pip install pywin32
goto :failed

:failed
echo.
echo The desktop application did not start; the lines above say why.
pause
endlocal
exit /b 1
