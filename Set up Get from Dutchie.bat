@echo off
rem  Emerald Triangle Brand Report - one-time setup for "Get from Dutchie" on Windows.
rem
rem  Double-click this file. It checks for Google Chrome (or Edge) and Python 3.9
rem  or newer, and adds the one Python package the Dutchie helper needs
rem  ("playwright"). It installs nothing else, changes no settings and never asks
rem  for a password. Running it again is harmless.
setlocal EnableDelayedExpansion
echo.
echo Emerald Triangle Brand Report - set up Get from Dutchie
echo =======================================================
echo.

rem 1. Chrome or Edge: the helper drives the browser that is already installed.
set "BROWSER="
if exist "%ProgramFiles%\Google\Chrome\Application\chrome.exe"       set "BROWSER=Google Chrome"
if exist "%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"  set "BROWSER=Google Chrome"
if exist "%LocalAppData%\Google\Chrome\Application\chrome.exe"       set "BROWSER=Google Chrome"
if not defined BROWSER if exist "%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe" set "BROWSER=Microsoft Edge"
if not defined BROWSER if exist "%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"      set "BROWSER=Microsoft Edge"
if not defined BROWSER (
  echo STOP Google Chrome is not installed.
  echo      Install it from https://www.google.com/chrome/ and run this again.
  goto :done
)
echo OK   !BROWSER! is installed.

rem 2. Python 3.9 or newer.
set "PY="
call :trypy py -3
if not defined PY call :trypy python
if not defined PY (
  echo STOP Python is not installed on this computer ^(version 3.9 or newer is needed^).
  echo.
  echo      1. The Python download page is opening in your browser now.
  echo      2. Click the yellow Download button and run what it downloads.
  echo         On its first screen tick "Add python.exe to PATH", then Install Now.
  echo      3. Then double-click this file again.
  start "" "https://www.python.org/downloads/windows/"
  goto :done
)
for /f "delims=" %%V in ('!PY! --version 2^>^&1') do echo OK   Found %%V.

rem 3. The playwright package (it does NOT download a browser; Chrome is used).
!PY! -c "import playwright" >nul 2>&1
if not errorlevel 1 (
  echo OK   The playwright package is already there.
  goto :allset
)
echo ..   Adding the playwright package ^(about a minute, needs internet^)...
!PY! -m pip install --user --quiet playwright
!PY! -c "import playwright" >nul 2>&1
if errorlevel 1 (
  echo STOP The playwright package could not be added. Check the internet
  echo      connection and run this again. If it still stops here, send a
  echo      picture of this window to whoever looks after the tool.
  goto :done
)
echo OK   The playwright package was added.

:allset
echo.
echo All set. Close the Brand Report tool if it is open, then open it again:
echo a "Get from Dutchie" box now shows under the drop area.

:done
echo.
pause
endlocal
exit /b 0

rem  :trypy <command>  sets PY to that command if it is Python 3.9 or newer
:trypy
%* -c "import sys; sys.exit(0 if sys.version_info[:2] in [(3, n) for n in range(9, 40)] else 1)" >nul 2>&1
if not errorlevel 1 set "PY=%*"
exit /b 0
