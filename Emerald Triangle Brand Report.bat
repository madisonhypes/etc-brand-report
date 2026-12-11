@echo off
rem  Emerald Triangle Brand Report Tool - launcher for Windows
rem
rem  Opens app.html, which sits next to this file, in its own window.
rem  It never downloads, writes or installs anything: the app keeps itself
rem  up to date from GitHub once it is open.
rem
rem  Optional "Get from Dutchie": if dutchie_helper.py sits next to this file
rem  and this computer was set up for it once (Python with the playwright
rem  package: see "Set up Get from Dutchie.bat"), the helper opens the same
rem  app.html with a Get from Dutchie box in it. If anything for that is
rem  missing, the tool opens the ordinary way, exactly as before.
rem  (The old .vbs launcher did the downloading itself, and virus scanners
rem  learned to dislike that. This one gives them nothing to look at.)
setlocal EnableDelayedExpansion

set "HERE=%~dp0"
set "PAGE=%HERE%app.html"
if not exist "%PAGE%" (
  echo app.html was not found next to this launcher. Keep the files together.
  pause
  exit /b 1
)

rem turn the path into a file:/// address - forward slashes, spaces written as %%20
set "PCT=%%20"
set "URL=!PAGE:\=/!"
set "URL=!URL: =%PCT%!"
set "URL=file:///!URL!"

rem Chrome first, then Edge, else whatever opens .html files
set "BROWSER="
if not defined BROWSER if exist "%ProgramFiles%\Google\Chrome\Application\chrome.exe"      set "BROWSER=%ProgramFiles%\Google\Chrome\Application\chrome.exe"
if not defined BROWSER if exist "%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe" set "BROWSER=%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe"
if not defined BROWSER if exist "%LocalAppData%\Google\Chrome\Application\chrome.exe"      set "BROWSER=%LocalAppData%\Google\Chrome\Application\chrome.exe"
if not defined BROWSER if exist "%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe" set "BROWSER=%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe"
if not defined BROWSER if exist "%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"      set "BROWSER=%ProgramFiles%\Microsoft\Edge\Application\msedge.exe"

rem Get from Dutchie: needs the helper file, Chrome or Edge, and a Python that has playwright
set "HELPER=%HERE%dutchie_helper.py"
set "PYW="
if exist "%HELPER%" if defined BROWSER (
  call :trypy py -3
  if not defined PYW call :trypy python
)

rem ETCBR_DRYRUN=1 prints what would be run instead of running it (for testing)
if defined ETCBR_DRYRUN (
  echo BROWSER=!BROWSER!
  echo URL=!URL!
  echo HELPER_PYTHON=!PYW!
  exit /b 0
)

if defined PYW (
  start "" "!PYW!" "%HELPER%" --app "%PAGE%" --log --plain-on-failure
) else if defined BROWSER (
  start "" "!BROWSER!" --app="!URL!" --window-size=780,960
) else (
  start "" "%PAGE%"
)
endlocal
exit /b 0

rem  :trypy <command>  sets PYW to that Python's windowless program (pythonw.exe)
rem  if it is Python 3.9 or newer and has the playwright package; else leaves it unset.
:trypy
for /f "usebackq delims=" %%P in (`%* -c "import sys, os, playwright; ok = sys.version_info[:2] in [(3, n) for n in range(9, 40)]; print(os.path.join(os.path.dirname(sys.executable), 'pythonw.exe') if ok else '')" 2^>nul`) do set "PYW=%%P"
if defined PYW if not exist "!PYW!" set "PYW="
exit /b 0
