#!/bin/bash
# Emerald Triangle Brand Report - one-time setup for "Get from Dutchie" on a Mac.
#
# Double-click this file. It checks for Python 3.9 or newer and Google Chrome,
# and adds the one Python package the Dutchie helper needs ("playwright").
# It installs nothing else, changes no settings, and never asks for a password.
# Running it again is harmless.

echo
echo "Emerald Triangle Brand Report - set up Get from Dutchie"
echo "======================================================="
echo

finish() {
  echo
  read -r -p "Press Return to close this window. " _
  exit "$1"
}

# 1. Chrome (or Edge): the helper drives the browser that is already installed.
if [ -d "/Applications/Google Chrome.app" ]; then
  echo "OK   Google Chrome is installed."
elif [ -d "/Applications/Microsoft Edge.app" ]; then
  echo "OK   Microsoft Edge is installed."
else
  echo "STOP Google Chrome is not installed."
  echo "     Install it from https://www.google.com/chrome/ and run this again."
  finish 1
fi

# 2. Python 3.9 or newer.
CANDIDATES="/Library/Frameworks/Python.framework/Versions/Current/bin/python3
/usr/local/bin/python3
/opt/homebrew/bin/python3"
# /usr/bin/python3 is only a placeholder unless Apple's command line tools are present
xcode-select -p >/dev/null 2>&1 && CANDIDATES="$CANDIDATES
/usr/bin/python3"
PY=""
OLDIFS="$IFS"; IFS='
'
for P in $CANDIDATES; do
  [ -x "$P" ] || continue
  if "$P" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 9) else 1)' >/dev/null 2>&1; then
    PY="$P"; break
  fi
done
IFS="$OLDIFS"

if [ -z "$PY" ]; then
  echo "STOP Python is not installed on this Mac (version 3.9 or newer is needed)."
  echo
  echo "     1. The Python download page is opening in your browser now."
  echo "     2. Click the yellow Download button and install it like any other program."
  echo "     3. Then double-click this file again."
  open "https://www.python.org/downloads/macos/"
  finish 1
fi
echo "OK   Python found: $("$PY" --version 2>&1)  ($PY)"

# 3. The playwright package (it does NOT download a browser; Chrome is used).
if "$PY" -c 'import playwright' >/dev/null 2>&1; then
  echo "OK   The playwright package is already there."
else
  echo "..   Adding the playwright package (about a minute, needs internet)..."
  if ! "$PY" -m pip install --user --quiet playwright; then
    # some Pythons (Homebrew) refuse without this extra word
    "$PY" -m pip install --user --quiet --break-system-packages playwright
  fi
  if "$PY" -c 'import playwright' >/dev/null 2>&1; then
    echo "OK   The playwright package was added."
  else
    echo "STOP The playwright package could not be added. Check the internet"
    echo "     connection and run this again. If it still stops here, send a"
    echo "     picture of this window to whoever looks after the tool."
    finish 1
  fi
fi

echo
echo "All set. Close the Brand Report tool if it is open, then open it again:"
echo "a \"Get from Dutchie\" box now shows under the drop area."
finish 0
