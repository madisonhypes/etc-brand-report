# Emerald Triangle Brand Report Tool: notes for Claude

Read this before changing anything. This repo is PUBLIC: keep personal names, email
addresses and details of any one computer out of every file here, this one included.

## What this is

A single-file HTML tool for Emerald Triangle Cannabis. An employee drags in a Dutchie POS
sales export (.xlsx or .csv), picks one or more brands or vendors, picks days on a calendar,
and gets a filtered .xlsx in Downloads. Everything runs on their computer. Sales data is
never uploaded.

GitHub: `madisonhypes/etc-brand-report`, branch `main`, public.

The owner is not a programmer. Use plain language, keep anything they must do by hand
short, and show a picture when something visible changes. **Ask before changing the look**
(dark emerald theme, leaf icon).

## Layout

| File | What it is |
|---|---|
| `app.template.html` | The source: page, self-update block, app code. Edit this. |
| `build-assets/xlsx.full.min.js` | SheetJS, npm `xlsx` 0.18.5 `dist/xlsx.full.min.js`, taken byte-for-byte out of release 1.2.0. |
| `version.txt` | The one place the version is typed. Three numbers, no trailing newline. |
| `build.py` | Builds `app.html`; stamps the version into both spots in the page. |
| `tests/run_tests.py` | The checks. Headless Chromium through Playwright, three time zones. |
| `publish.py` | Build, test, commit, push. The only way a release goes out. |
| `make_installers.py` | Makes the Windows and Mac zips in `dist/` (git-ignored). |
| `Emerald Triangle Brand Report.bat`, `icon.ico` | Windows launcher (opens `app.html`, through the Dutchie helper when that is set up) and icon. |
| `Set up Get from Dutchie.bat` | One-time Windows setup for Get from Dutchie. CRLF on purpose, like the launcher. |
| `mac/launcher`, `mac/Info.plist`, `mac/icon.icns` | Pieces of the Mac `.app`. `launcher` must stay executable and LF-only. |
| `mac/Set up Get from Dutchie.command` | One-time Mac setup for Get from Dutchie. Executable and LF-only too. |
| `helper/dutchie_helper.py` | The optional Get from Dutchie helper (see its section below). |
| `old-launcher/*.vbs` | The earlier Windows launcher. Still installed on store computers. Reference only. |
| `READ ME FIRST.txt`, `READ ME - MAC.txt` | Staff instructions; they go inside the install zips. |
| `app.html` | BUILT. Never edit by hand. Committed at the top level because it is the release. |
| `test-data/` | Git-ignored. The only place a real sales report may ever be put. |

## The seven rules. Copies are installed on store computers and their launchers cannot be changed from here.

1. `app.html` and `version.txt` stay at the top level of `main` with exactly those names.
2. The repo stays public. The launchers download without a login.
3. `app.html` stays one self-contained file, over 100,000 bytes, containing `</html>`.
4. `version.txt` holds only a three-part number and goes UP on every release, or no
   computer downloads anything.
5. The version lives in three places that must match: `version.txt`, `var VERSION` in the
   self-update block, and the `<span id="appver">` text. `build.py` sets the last two from
   the first. Never type a version into the template; keep the `__VERSION__` markers.
6. Pushing to `main` IS the release to every store computer. Never push a half-finished
   `app.html`. Work on a branch or leave commits unpushed; release only with `publish.py`,
   which refuses unless every check passes.
7. Never commit sales reports or exports. `.gitignore` blocks `test-data/`, `*.xlsx`,
   `*.xls`, `*.csv` and `*.zip`; `publish.py` sends only its `SHIP` list. Do not weaken either.

`.gitattributes` holds `* -text` so Git never rewrites line endings. Without it a Windows
checkout turns `app.html` into a different file from the one on GitHub. Source files use LF;
`build.py` stops if the built page contains a carriage return. (The `.bat` uses CRLF on purpose.)

## How installed copies update

Three kinds of copies are out there. All of them read the same two files:
`https://raw.githubusercontent.com/madisonhypes/etc-brand-report/main/version.txt` and
`.../app.html`.

- **Old Windows `.vbs` launcher** (most store computers): on each launch it compares
  versions, downloads `app.html` if GitHub's is higher, accepts it only if it is over
  100,000 bytes and contains `</html>`, and keeps the working copy in
  `%LocalAppData%\EmeraldTriangleBrandReport\`.
- **Mac `.app`**: the bash script at `Contents/MacOS/launcher` does the same; working copy in
  `~/Library/Application Support/EmeraldTriangleBrandReport/`.
- **New Windows `.bat` launcher**: only opens the `app.html` beside it (through the Dutchie helper
  when that is set up). It downloads nothing. The app updates itself.
- **The app itself** (every copy, however opened): the first `<script>` block checks on load
  and switches the new page in with `document.open(); document.write(html)`. It asks both
  raw.githubusercontent.com (can lag 5 minutes and ignores `?nocache`) and the GitHub API
  (`api.github.com/repos/.../contents/...` with `Accept: application/vnd.github.raw`, never
  cached, no 1 MB limit), takes the higher version, and accepts a download only if it is
  whole and really is the newer version. The footer has a "Check for update" button. With a
  report loaded it offers "Update to vX" instead of switching, so nobody loses their place.

Things that follow from this:

- The app code runs inside function wrappers. Keep it that way: a page that is written in over
  an older one shares its window, and a top-level `const` or `let` would collide.
- An older page hands the new one `window.__ETC_SWAPPED` and `window.__ETC_CAME_FROM`. The new
  page must not auto-check again when it sees them (no loops).
- The unauthenticated GitHub API allows 60 requests an hour per internet address. One check
  uses one or two. If it refuses, the raw address still works; keep both.
- If the update flow ever has to change (other file names, GitHub Releases, a manifest), do
  not switch over. Tell the owner and propose a way that keeps the old address working.

## How to make a change

1. Work on a branch. Edit `app.template.html`.
2. Raise the number in `version.txt` (no trailing newline).
3. `python tests/run_tests.py` (add `--quick` while working; run the full set before release).
4. Show the owner a picture if anything visible changed.
5. `python publish.py "what changed"`. It builds, runs every check, refuses if the version did
   not go up or GitHub has commits this folder lacks, stages only the `SHIP` list, commits with
   the account's noreply address, pushes to `main`, and confirms GitHub shows the new version.
   The owner asked for releases to go to GitHub this way without a hand upload. `--check` shows
   what would be sent and sends nothing.
6. `python make_installers.py` when fresh install zips are wanted. Existing computers do not
   need them. The Mac zip cannot be tried on Windows: say so when handing it over.

A new file that should be on GitHub must be added to `SHIP` in `publish.py`.

## Behaviour to keep

- **Header row**: Dutchie exports have a 4-row banner and the header on row 5, but the app
  finds the header by scanning the first 30 rows for a row with at least 3 known column
  names. Column matching ignores case, spaces and punctuation.
- **Filter column**: Brand Name if present, otherwise Vendor Name. Labels switch to match.
- **Columns kept**, in this order, only those present in the file: Location, Order ID,
  Order Time, solddate, Vendor Name, Brand Name, Product Name, Category, ProductID,
  Package ID, External Package ID, QuantitySold, Total Inventory Sold, Gross Sales,
  Inventory Cost, Discounted Amount (also "Discount Amount" or "Discount"), Net Sales.
- **Picker**: multi-select with removable chips, type-to-search, row count beside each name,
  every unique name from the file listed.
- **Calendar**: the date column is the first found of Order Time, solddate, Sold Date,
  Order Date, Sale Date, Date. Small (about 250 px), starts with nothing selected, click
  toggles a day, shift-click selects a range, All / Weekdays / Weekends / Clear, and the
  button shows the days picked. Export is disabled until a day is picked.
- **Export**: one sheet, original row order, kept columns only. File name is
  `<Name>_Sales_<MonthYear>_<dates>.xlsx`; two names become `A_and_B`; three or more become
  `3_Vendors` (or `3_Brands`).
- **Look**: dark emerald theme with a leaf icon. Ask before changing it.

## THE BUG THAT MUST NEVER COME BACK

SheetJS (`cellDates: true`) builds dates in the computer's LOCAL time, so `cellDay()` must
read them with `getFullYear()`, `getMonth()`, `getDate()`. An early version used the UTC
getters, and in California every sale after about 5 PM landed on the next day. It was
invisible on a machine set to UTC.

The tests run every date check in America/Los_Angeles, UTC and Pacific/Auckland by setting
the browser's time zone, so they do not depend on the computer's clock. Putting the UTC
getters back makes them fail in Los Angeles and Auckland and pass in UTC, which is exactly
how the bug hid. Never drop Los Angeles from `ZONES`, and never test dates in one zone only.

(The `getUTC...` calls in `buildDates`, `renderCalendar` and `applyPreset` are fine: they do
calendar arithmetic on year/month/day numbers the app built itself with `Date.UTC`, not on
dates read from the file.)

## Get from Dutchie (helper/dutchie_helper.py)

Added on the `dutchie-fetch` branch, December 2026. Not published until the owner says so.

What it is: an optional helper (Python + the `playwright` package, using the Chrome already
installed) that opens the tool in its own Chrome window and adds `window.etcDutchie` to that one
page. The page then shows "Get from Dutchie": pick From and To, and the helper opens the Dutchie
backoffice, types the two dates on the Sales Report and on the Product Sales Report, clicks Run
and Actions > Export on each, and hands both files to the page. Without the helper the block is
hidden and the tool is exactly as before; drag-and-drop always stays.

Rules the owner set. Keep them:

1. A person signs in to Dutchie. Never store, type or ask for the password or a sign-in code.
   The Dutchie account used for this can only see reports.
2. Work the visible page like a person: go to the page, type dates, click Run, click Export.
   Never call Dutchie's internal addresses directly and never click anything else.
3. Never load a wrong report. The page checks every file: right columns for its kind, the dates
   written at the top of the file equal the dates asked for, no row outside them. On any doubt it
   loads nothing and says "export it by hand".
4. The export holds customer names. It goes from Dutchie to the page in memory; the downloaded
   file is deleted at once. Nothing is uploaded anywhere.
5. Dutchie's own sign-in is forgotten when the browser closes. The helper remembers it in
   `dutchie-session.json` next to the working copy for `SIGN_IN_AGAIN_DAYS` (7), then a person
   signs in again. "Sign out of Dutchie" in the page removes it. That file is as sensitive as
   being signed in; it must never be copied anywhere or committed.

6. THE LOCK. The tool page updates itself from GitHub, so it is the one part someone else could
   change by getting into the GitHub account, and the helper hands that page reports with
   customer names. So the tool window runs in a browser of its own that cannot reach the
   internet: every address goes to a dead end (`LOCK_ARGS`), every request is refused
   (`lock_tool_window`), and the page's update check and its Google fonts are fetched by the
   helper itself from a fixed list (`UPDATE_URLS`, `FONT_CSS`), with nothing of the page's sent
   along. Dutchie opens in a second browser only for the length of a fetch. Never loosen this:
   no new allowed address without the owner, never pass the page's own query or headers on, and
   never put the tool page and Dutchie back in one browser. If the page's font link or update
   addresses change, change the lists in the helper to match (the helper only reaches computers
   through a new install zip, so plan that).

Why two reports: the Sales Report has Vendor Name (plus time of sale, cost, package IDs) but no
Brand Name; the Product Sales Report has Brand Name but no Vendor Name. A brand with its own
vendor line in Dutchie is pulled from the Sales Report; a brand that arrives through a shared
distributor can only be pulled from the Product Sales Report. The page loads both, shows the
Sales Report first, and typing a name also searches the other report (click to switch).
After a Dutchie fetch every day in the range starts selected; a hand-dropped file still starts
with no days selected.

If Dutchie changes its pages, fix the `SEL_*` lines at the top of the helper; they are the only
place that knows what Dutchie's page looks like.

Tests: `python tests/run_dutchie_tests.py`. They run the real helper against a pretend Dutchie
built inside the test file (same page addresses and buttons, made-up sales) and NEVER touch the
real Dutchie. Do not add a test that signs in to the real one.

First real run (December 2026, Windows): both reports fetched from the real Dutchie with no
change to the `SEL_*` lines. One thing the pretend Dutchie had hidden: the helper's Chrome catches
every download, so the tool's own Export never reached Downloads. `keep_tool_exports` now saves
those to the person's Downloads folder; there is a check for it.

The helper prints each step it takes (never report contents). On a Mac that log is
`dutchie-helper.log` next to the working copy.

Mac: `make_installers.py` puts the helper inside the `.app` (`Contents/Resources/dutchie_helper.py`)
and `mac/Set up Get from Dutchie.command` beside it. That one-time setup checks for Chrome and
Python 3.9+ and adds the `playwright` package. `mac/launcher` starts the helper only when it finds
a Python that has playwright (and Chrome or Edge); otherwise, or if the helper gives up within a
few seconds, it opens the tool the ordinary way. `ETCBR_DRYRUN=1` makes the launcher print what it
would do. NONE OF THE MAC PART HAS BEEN RUN ON A MAC: it was written and dry-run on Windows only.
Say so when handing the zip over.

The helper is not downloaded by any launcher (they still fetch only `app.html` and `version.txt`),
so a helper fix reaches a Mac only through a new install zip.

Windows: the `.bat` launcher starts the helper when `dutchie_helper.py` sits beside it, Chrome or
Edge is installed, and `py -3` or `python` is 3.9+ with playwright (`Set up Get from Dutchie.bat`
does that one-time setup). It runs it windowless (`pythonw`) with `--log --plain-on-failure`; the
step log is `dutchie-helper.log` in `%LocalAppData%\EmeraldTriangleBrandReport\`. Otherwise it
opens `app.html` as before. The old `.vbs` launcher cannot start the helper: a computer that wants
Get from Dutchie needs the new folder from the Windows zip.

The helper is deliberately NOT updated from GitHub (owner's decision, December 2026): a page
runs inside the browser, a helper is a program. Fixes to it go out as a new install zip.

A second helper for the same folder steps aside (`only_one`, a lock file), so a second click on
the icon while the tool is open does nothing.

## Tests

`python tests/run_tests.py` builds the source to a temporary file and, in each time zone,
loads made-up reports and clicks through the app like an employee: header detection, brand
or vendor wording, picker, calendar, day bucketing, daylight-saving days, csv, export
contents, file names, offline. Then the self-update tests (pretend GitHub answers; includes
the real 1.2.0 release switching itself to the new build), then the real-report checks.

`--app FILE` runs the behaviour tests against any other `app.html`. The released 1.2.0
passes them, and `python build.py` at version 1.2.0 on commit `35e2ab0` reproduces the
released 1.2.0 byte-for-byte, which is the proof the rebuilt source matches what was lost.

### Real-report regression checks

These compare the app with reports an employee pulled by hand from real Dutchie exports.
Everything they need is real sales data (the vendor-level export even has customer and
employee names in it), so all of it lives in the git-ignored `test-data/` folder and must
never be committed, quoted in a commit message, or pasted into a file that is published:

- the raw exports for one month, both kinds: the vendor-level "Sales Report" (header on
  row 5, 25 columns, has Order Time and Vendor Name) and the brand-level "Product Sales
  Report" (header on row 5, 14 columns, has solddate and Brand Name);
- the hand-made reports for that month;
- `test-data/real-checks.json`, the list of what to compare. Its format is described at the
  top of the real-report section in `tests/run_tests.py`.

For each hand-made report the test reads the names and days out of the report itself, asks
the app for exactly those from the raw export, and compares the rows:

- `same`: the app's rows are exactly the hand-made rows, and sale times are within a second.
- `contains`: every hand-made row is in the app's output. Use this where the person then
  removed rows the app does not filter on (one category only, promo lines, accessories).
- `ignore`: columns the person edited afterwards (seen so far: Product Name, Inventory Cost).

As set up on 2026-12-11 with the May 2026 data: 14 hand-made reports, 5 `same`, 9 `contains`,
3 of those with the two ignored columns. All pass in all three zones. With the UTC-getter bug
put back, the timestamped ones fail in Los Angeles and Auckland and pass in UTC.

On a computer without `test-data/real-checks.json` these two checks report "skip" and
`publish.py` says so. Do not publish a change to date handling, header detection or the
export from a computer where they were skipped.

Known differences from the hand-made reports that are NOT bugs: on brand-level reports the
app writes Brand Name before Product Name (the hand-made ones have Product Name first); the
app adds no Total row; it keeps only the columns in `COLUMNS_TO_KEEP`. Ask the owner before
changing any of these.

The owner's original list named three other files (a June export, a hand-made report for one
vendor and the wrong output from the old bug). They were never supplied; the May data above
covers the same ground.
