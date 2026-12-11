@echo off
rem  Emerald Triangle Brand Report Tool - launcher for Windows
rem
rem  Opens app.html, which sits next to this file, in its own window.
rem  That is ALL this file does. It never downloads, writes or installs
rem  anything: the app keeps itself up to date from GitHub once it is open.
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

rem ETCBR_DRYRUN=1 prints what would be run instead of running it (for testing)
if defined ETCBR_DRYRUN (
  echo BROWSER=!BROWSER!
  echo URL=!URL!
  exit /b 0
)

if defined BROWSER (
  start "" "!BROWSER!" --app="!URL!" --window-size=780,960
) else (
  start "" "%PAGE%"
)
endlocal
