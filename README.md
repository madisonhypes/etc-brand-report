# Emerald Triangle Brand Report Tool

A one-file tool for Emerald Triangle Cannabis. An employee drags in a Dutchie POS
sales export (`.xlsx` or `.csv`), picks one or more brands or vendors, picks days on a
calendar, and gets a filtered `.xlsx` in Downloads.

Everything runs on the employee's own computer. **Sales data is never uploaded.**
The only thing that ever travels over the internet is the program itself, when it
updates.

## For staff

You do not need anything from this page. Get the install zip for Windows or Mac from
the owner and follow the READ ME inside it. Once installed, the program keeps itself
up to date.

## How updates reach every computer

`app.html` and `version.txt` at the top of the `main` branch **are** the release.
Each installed copy compares its own version with `version.txt` here and, when the
number here is higher, downloads `app.html`, checks that it is whole, and switches to
it. No internet or a bad download means it keeps the copy it has.

Because of that:

- `app.html` and `version.txt` must stay at the top of `main` with exactly those names.
- This repo must stay public (the download needs no login).
- `version.txt` holds only a number like `1.2.3`, and it must go up with every release.
- **Never put a sales report in this repo.**

## For whoever maintains it

| File | What it is |
|---|---|
| `app.template.html` | The source: the page, the self-update code and the app code. Edit this. |
| `build-assets/xlsx.full.min.js` | SheetJS (npm `xlsx` 0.18.5), pasted into the app so it works offline. |
| `version.txt` | The one place the version number is typed. |
| `build.py` | Builds `app.html` and stamps the version into it. |
| `tests/run_tests.py` | Clicks through the real app in a headless browser, in three time zones. |
| `publish.py` | Build, test, commit and push in one step. Refuses if anything is off. |
| `make_installers.py` | Makes the Windows and Mac install zips in `dist/`. |
| `Emerald Triangle Brand Report.bat`, `icon.ico` | Windows launcher and icon. |
| `mac/` | The pieces of the Mac app (launcher script, Info.plist, icon). |
| `old-launcher/` | The earlier Windows `.vbs` launcher, still installed on some computers. Kept for reference. |
| `app.html` | **Built. Never edit by hand.** |

To make a change:

```
edit app.template.html
raise the number in version.txt
python tests/run_tests.py
python publish.py "what changed"
```

The tests need Python with `playwright` and `openpyxl`
(`pip install playwright openpyxl`, then `python -m playwright install chromium`).

`CLAUDE.md` has the full rules, including the date bug that must never come back.
