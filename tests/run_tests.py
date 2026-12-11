#!/usr/bin/env python
"""Checks for the Brand Report Tool.  Run before every release:

    python tests/run_tests.py                 test a fresh build of the source
    python tests/run_tests.py --app FILE      test some other app.html (e.g. an old release)
    python tests/run_tests.py --quick         Los Angeles only (while working)

Everything runs in a real (headless) Chromium through Playwright, clicking the same
buttons an employee would, with the browser's clock set to each time zone in ZONES.

WHY THE TIME ZONES MATTER: SheetJS builds dates in the computer's LOCAL time. An early
version read them back with the UTC getters, and in California every sale after about
5 PM landed on the next day. That bug cannot be seen on a machine set to UTC, so the
date checks always run in America/Los_Angeles and in other zones as well.

The sample reports are made up on the spot (invented vendors, invented numbers) and
written to a temporary folder. Real reports for the regression checks go in the
git-ignored test-data/ folder and NOWHERE else: the repo is public.

Needs:  pip install playwright openpyxl   and   python -m playwright install chromium
"""
import argparse, csv, datetime as dt, pathlib, re, subprocess, sys, tempfile, traceback

ROOT = pathlib.Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import build as builder                     # noqa: E402

import openpyxl                             # noqa: E402
from playwright.sync_api import sync_playwright   # noqa: E402

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

ZONES = ["America/Los_Angeles", "UTC", "Pacific/Auckland"]
RAW = "https://raw.githubusercontent.com/madisonhypes/etc-brand-report/main"
API = "https://api.github.com/repos/madisonhypes/etc-brand-report/contents"

# ─────────────────────────── made-up sample reports ───────────────────────────

VENDORS = ["Acme Farms", "blue river", "Cedar & Co.", "Delta 9 Labs"]
# sale times through the day, including the evening ones the old bug moved to "tomorrow"
TIMES = [(0, 0, 30), (0, 5, 0), (9, 15, 0), (16, 59, 0), (17, 1, 0), (20, 30, 0), (23, 55, 0), (23, 59, 30)]
JUNE_DAYS = [d for d in range(1, 31) if d != 10]        # no sales on the 10th

# 25 columns, like the real export; spelling/case/spacing deliberately messy in places
VENDOR_HEADER = [
    "Order ID", "order time", "Customer Type", "Budtender", "Vendor  Name", "Product Name",
    "Category", "Package ID", "External Package ID", "Batch", "Unit Weight",
    "Total Inventory Sold", "Unit Price", "GROSS SALES", "Inventory Cost", "Discounted Amount",
    "Loyalty", "Net Sales", "Tax", "Total", "Payment", "Register", "Terminal", "Strain", "Notes",
]
VENDOR_KEPT = ["Order ID", "order time", "Vendor  Name", "Product Name", "Category", "Package ID",
               "External Package ID", "Total Inventory Sold", "GROSS SALES", "Inventory Cost",
               "Discounted Amount", "Net Sales"]


def vendor_rows():
    """The made-up sales, in file order: (order id, wall-clock datetime, vendor, gross)."""
    rows, n = [], 0
    for day in JUNE_DAYS:
        for (h, m, s) in TIMES:
            n += 1
            rows.append((100000 + n, dt.datetime(2026, 6, day, h, m, s), VENDORS[n % len(VENDORS)], round(10 + n * 0.25, 2)))
    return rows


def make_vendor_report(path):
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Vendor Sales"
    ws.append(["Vendor Sales Report"])
    ws.append(["Location:", "Sample Store"])
    ws.append(["From Date:", "6/1/2026", "To Date:", "6/30/2026"])
    ws.append(["Generated for testing"])
    ws.append(VENDOR_HEADER)                                    # header on row 5
    for (oid, when, vendor, gross) in vendor_rows():
        ws.append([oid, when, "Rec", "Sam", vendor, "Sample Product %d" % (oid % 7), "Flower",
                   "PKG%d" % oid, "EXT%d" % oid, "B1", 3.5, 1, gross, gross, round(gross / 2, 2),
                   1.0, 0, gross - 1.0, 2.0, gross + 1.0, "Cash", "R1", "T1", "Hybrid", ""])
    wb.save(path)


PRODUCT_HEADER = ["NetSales", "Location", "Brand Name", "Vendor Name", "ProductName", "Something Else",
                  "Category", "ProductID", "solddate", "QuantitySold", "GrossSales", "Discount"]
PRODUCT_KEPT = ["Location", "solddate", "Vendor Name", "Brand Name", "ProductName", "Category",
                "ProductID", "QuantitySold", "GrossSales", "Discount", "NetSales"]


def make_product_report(path):
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["Product Sales Report"]); ws.append(["Location:", "Sample Store"])
    ws.append(["From Date:", dt.datetime(2026, 6, 1), "To Date:", dt.datetime(2026, 6, 30)])
    ws.append(["Generated for testing"])
    ws.append(PRODUCT_HEADER)
    n = 0
    for day in (4, 5, 6):
        for (h, m, s) in TIMES:
            n += 1
            ws.append([9.0, "Sample Store", ["Brand One", "Brand Two"][n % 2], "Some Vendor", "Thing %d" % n,
                       "x", "Edible", 500 + n, dt.datetime(2026, 6, day, h, m, s), 1, 10.0, 1.0])
    wb.save(path)


# days on which clocks change somewhere, plus ordinary neighbours
DST_DAYS = [(2026, 3, 7), (2026, 3, 8), (2026, 3, 9), (2026, 4, 5), (2026, 9, 27), (2026, 11, 1)]
DST_TIMES = [(0, 10, 0), (2, 30, 0), (18, 36, 0), (23, 50, 0)]


def make_dst_report(path):
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["Order ID", "Order Time", "Vendor Name", "Product Name", "Category", "Gross Sales", "Net Sales"])
    n = 0
    for (y, mo, d) in DST_DAYS:
        for (h, m, s) in DST_TIMES:
            n += 1
            ws.append([n, dt.datetime(y, mo, d, h, m, s), "Acme Farms", "P", "Flower", 5, 4])
    wb.save(path)


def make_csv_report(path):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["Order ID", "Order Time", "Vendor Name", "Product Name", "Category", "Gross Sales", "Net Sales"])
        n = 0
        for day in (5, 6):
            for (h, m, s) in TIMES:
                n += 1
                when = dt.datetime(2026, 6, day, h, m, s)
                stamp = "%d/%d/%d %d:%02d:%02d %s" % (when.month, when.day, when.year, (h % 12) or 12, m, s, "AM" if h < 12 else "PM")
                w.writerow([n, stamp, "Acme Farms", "P", "Flower", "5.00", "4.00"])


# ─────────────────────────────── page helpers ────────────────────────────────

class Env:
    def __init__(self, browser, zone, app, tmp, files):
        self.browser, self.zone, self.app, self.tmp, self.files = browser, zone, app, tmp, files
        self._open = []

    def page(self, routes=None, app=None):
        """A fresh copy of the app in this time zone. The internet is switched off unless
        a test hands in pretend GitHub answers (routes: {address-start: (status, body)})."""
        ctx = self.browser.new_context(timezone_id=self.zone, locale="en-US", viewport={"width": 780, "height": 960})
        routes = routes or {}

        def handle(route):
            url = route.request.url
            for start, (status, body) in routes.items():
                if url.startswith(start):
                    if isinstance(body, str):
                        body = body.encode("utf-8")
                    return route.fulfill(status=status, body=body,
                                         headers={"Access-Control-Allow-Origin": "*", "Content-Type": "text/plain; charset=utf-8"})
            return route.abort()

        ctx.route(re.compile(r"^https?://"), handle)
        page = ctx.new_page()
        page.goto(pathlib.Path(app or self.app).as_uri())
        self._open.append(ctx)
        return page

    def close(self):
        for c in self._open:
            try: c.close()
            except Exception: pass
        self._open = []


def eq(got, want, what):
    if got != want:
        raise AssertionError("%s: expected %r, got %r" % (what, want, got))


def ok(cond, what):
    if not cond:
        raise AssertionError(what)


def text(page, sel):
    return re.sub(r"\s+", " ", page.locator(sel).text_content()).strip()


def load(page, path):
    page.set_input_files("#file", str(path))
    page.wait_for_selector("#manifest.show", timeout=30000)


def open_list(page):
    """Open the name list the way a person does: click the box, or press the down arrow
    if the box already has the cursor in it."""
    page.click("#brandInput")
    if not page.locator("#brandList.show").count():
        page.keyboard.press("ArrowDown")
    page.wait_for_selector("#brandList.show")


def pick(page, *names):
    for n in names:
        open_list(page)
        page.click('#brandList .opt[data-brand="%s"]' % n)
    page.keyboard.press("Escape")


def open_cal(page):
    if not page.locator("#calPop.show").count():
        page.click("#dateBtn")


def day(page, key, shift=False):
    open_cal(page)
    page.click('.cal-day[data-key="%s"]' % key, modifiers=["Shift"] if shift else None)


def preset(page, name):
    open_cal(page)
    page.click('#calPresets button[data-preset="%s"]' % name)


def selected_days(page):
    return page.eval_on_selector_all(".cal-day.sel", "els => els.map(e => e.dataset.key)")


def day_counts(page):
    """{day: rows} as the calendar itself reports them."""
    pairs = page.eval_on_selector_all(".cal-day.avail", "els => els.map(e => [e.dataset.key, e.title])")
    return {k: int(t.split()[0].replace(",", "")) for k, t in pairs}


def export(env, page):
    """Click Export; return (file name, sheet names, rows as lists)."""
    with page.expect_download(timeout=30000) as d:
        page.click("#go")
    name = d.value.suggested_filename
    out = pathlib.Path(env.tmp) / ("out-%d-%s" % (len(list(pathlib.Path(env.tmp).iterdir())), name))
    d.value.save_as(str(out))
    wb = openpyxl.load_workbook(out)
    ws = wb[wb.sheetnames[0]]
    return name, wb.sheetnames, [list(r) for r in ws.iter_rows(values_only=True)]


# ─────────────────────────────────── tests ───────────────────────────────────

def t_header_row_and_columns(env):
    """Header found under a 4-row banner; 12 of the 25 columns kept; vendor wording."""
    p = env.page(); load(p, env.files["vendor"])
    eq(text(p, "#stRows"), "232", "rows found")
    eq(text(p, "#stBrands"), "4", "vendors found")
    eq(text(p, "#stItemsLabel"), "Vendors found", "label under the count")
    eq(text(p, "#step2label"), "Choose vendors", "step 2 label")
    eq(text(p, "#stRange"), "Jun 2026", "period from the banner")
    ok("output will keep 12 columns" in text(p, "#status"), "status should say 12 columns kept: " + text(p, "#status"))
    ok("Vendor Name" in text(p, "#status"), "status should say it is filtering by Vendor Name")


def t_brand_wins_over_vendor(env):
    """Brand Name is used when present; kept columns come out in the standard order."""
    p = env.page(); load(p, env.files["product"])
    eq(text(p, "#step2label"), "Choose brands", "step 2 label")
    eq(text(p, "#stItemsLabel"), "Brands found", "label under the count")
    pick(p, "Brand One"); preset(p, "all")
    name, sheets, rows = export(env, p)
    eq(rows[0], PRODUCT_KEPT, "kept columns, in order")
    eq(len(rows) - 1, 12, "Brand One rows")
    eq(name, "Brand_One_Sales_June2026.xlsx", "file name")


def t_picker(env):
    """Every name listed with its row count; type-to-search; removable chips."""
    p = env.page(); load(p, env.files["vendor"])
    open_list(p)
    names = p.eval_on_selector_all("#brandList .opt", "els => els.map(e => e.dataset.brand)")
    eq(names, ["Acme Farms", "blue river", "Cedar & Co.", "Delta 9 Labs"], "names listed (sorted ignoring case)")
    counts = p.eval_on_selector_all("#brandList .opt .cnt", "els => els.map(e => e.textContent)")
    eq(counts, ["58 rows"] * 4, "row count beside each name")
    p.fill("#brandInput", "RIV")
    eq(p.eval_on_selector_all("#brandList .opt", "els => els.map(e => e.dataset.brand)"), ["blue river"], "type-to-search")
    p.fill("#brandInput", "")
    pick(p, "Acme Farms", "Cedar & Co.")
    eq(p.eval_on_selector_all("#chips .chip", "els => els.map(e => e.dataset.brand)"), ["Acme Farms", "Cedar & Co."], "chips")
    p.click('#chips .chip-x[data-remove="Acme Farms"]')
    eq(p.eval_on_selector_all("#chips .chip", "els => els.map(e => e.dataset.brand)"), ["Cedar & Co."], "chip removed")
    p.click('#chips .chip-x[data-remove="Cedar & Co."]')
    ok(p.locator("#go").is_disabled(), "Export must be off with no name picked")
    eq(text(p, "#goText"), "Select a vendor to export", "button wording with nothing picked")


def t_calendar(env):
    """Starts empty; click toggles; shift-click ranges; All / Weekdays / Weekends / Clear."""
    p = env.page(); load(p, env.files["vendor"]); pick(p, "Acme Farms")
    eq(selected_days(p), [], "calendar starts with nothing selected")
    eq(text(p, "#dateLabel"), "Select dates…", "date button before picking")
    ok(p.locator("#go").is_disabled(), "Export must be off until a day is picked")
    eq(text(p, "#goText"), "Select at least one date", "button wording before a day is picked")
    open_cal(p)
    w = p.locator("#calPop").bounding_box()["width"]
    ok(200 <= w <= 300, "calendar should be about 250 px wide, is %s" % w)

    day(p, "2026-06-05")
    eq(selected_days(p), ["2026-06-05"], "one click selects"); eq(text(p, "#dateLabel"), "Jun 5", "date button shows the day")
    ok(not p.locator("#go").is_disabled(), "Export turns on once a day is picked")
    day(p, "2026-06-05")
    eq(selected_days(p), [], "second click unselects")
    day(p, "2026-06-10")
    eq(selected_days(p), [], "a day with no sales cannot be picked")
    day(p, "2026-06-05"); day(p, "2026-06-08", shift=True)
    eq(selected_days(p), ["2026-06-05", "2026-06-06", "2026-06-07", "2026-06-08"], "shift-click selects the range")
    eq(text(p, "#dateLabel"), "Jun 5 – Jun 8", "date button shows the range")
    day(p, "2026-06-20")
    eq(text(p, "#dateLabel"), "Jun 5, 6, 7, 8, 20", "date button lists the days")

    preset(p, "all");      eq(len(selected_days(p)), 29, "All"); eq(text(p, "#dateLabel"), "All of June 2026", "All wording")
    preset(p, "weekdays"); eq(len(selected_days(p)), 21, "Weekdays (June 2026 has 22, the 10th has no sales)")
    preset(p, "weekends"); eq(selected_days(p), ["2026-06-%02d" % d for d in (6, 7, 13, 14, 20, 21, 27, 28)], "Weekends")
    preset(p, "clear");    eq(selected_days(p), [], "Clear")
    ok(p.locator("#go").is_disabled(), "Export off again after Clear")


def t_days_are_wall_clock_days(env):
    """THE BUG THAT MUST NEVER COME BACK: every sale counts on the day it was rung up,
    whatever the computer's time zone - including sales after 5 PM and near midnight."""
    p = env.page(); load(p, env.files["vendor"]); pick(p, *VENDORS)
    want = {"2026-06-%02d" % d: len(TIMES) for d in JUNE_DAYS}
    eq(day_counts(p), want, "rows per day on the calendar")

    day(p, "2026-06-05"); day(p, "2026-06-06")
    name, sheets, rows = export(env, p)
    src = [r for r in vendor_rows() if r[1].day in (5, 6)]
    eq([r[0] for r in rows[1:]], [r[0] for r in src], "exported order IDs (the 5th and 6th only, in file order)")
    for got, want_row in zip(rows[1:], src):
        when = got[1]
        ok(isinstance(when, dt.datetime), "Order Time should come out as a date, got %r" % (when,))
        ok(abs((when - want_row[1]).total_seconds()) < 1.5, "Order Time changed in export: %s -> %s" % (want_row[1], when))


def t_daylight_saving_days(env):
    """Days when the clocks change (here or elsewhere) still count on the right day."""
    p = env.page(); load(p, env.files["dst"]); pick(p, "Acme Farms")
    want = {"%04d-%02d-%02d" % d: len(DST_TIMES) for d in DST_DAYS}
    eq(day_counts(p), want, "rows per day across clock changes")


def t_csv(env):
    """A .csv export buckets evening sales on the right day too."""
    p = env.page(); load(p, env.files["csv"]); pick(p, "Acme Farms")
    eq(day_counts(p), {"2026-06-05": 8, "2026-06-06": 8}, "rows per day from a csv")
    day(p, "2026-06-05")
    name, sheets, rows = export(env, p)
    eq([r[0] for r in rows[1:]], list(range(1, 9)), "csv: the 5th only")


def t_export_contents(env):
    """One sheet, kept columns only, original row order, values untouched."""
    p = env.page(); load(p, env.files["vendor"]); pick(p, "Cedar & Co."); preset(p, "all")
    eq(text(p, "#goText"), "Export 58 Cedar & Co. rows", "button says how many rows")
    name, sheets, rows = export(env, p)
    eq(len(sheets), 1, "number of sheets"); eq(sheets[0], "Cedar & Co.", "sheet name")
    eq(rows[0], VENDOR_KEPT, "kept columns, in order, spelled as in the file")
    src = [r for r in vendor_rows() if r[2] == "Cedar & Co."]
    eq([(r[0], r[2], r[8]) for r in rows[1:]], [(s[0], s[2], s[3]) for s in src], "order id / vendor / gross, in file order")
    eq(name, "Cedar_Co._Sales_June2026.xlsx", "file name (all days)")


def t_file_names(env):
    """<Name>_Sales_<MonthYear>_<dates>.xlsx ; two names A_and_B ; three or more 3_Vendors."""
    p = env.page(); load(p, env.files["vendor"])
    pick(p, "Acme Farms"); day(p, "2026-06-05")
    eq(export(env, p)[0], "Acme_Farms_Sales_June2026_Jun5.xlsx", "one name, one day")
    day(p, "2026-06-06")
    eq(export(env, p)[0], "Acme_Farms_Sales_June2026_Jun5-Jun6.xlsx", "one name, a run of days")
    day(p, "2026-06-20")
    eq(export(env, p)[0], "Acme_Farms_Sales_June2026_3days.xlsx", "one name, scattered days")
    pick(p, "blue river")
    name, sheets, rows = export(env, p)
    eq(name, "Acme_Farms_and_blue_river_Sales_June2026_3days.xlsx", "two names")
    eq(sheets[0], "2 Vendors", "sheet name for two")
    pick(p, "Delta 9 Labs")
    eq(export(env, p)[0], "3_Vendors_Sales_June2026_3days.xlsx", "three names")


def t_offline(env):
    """No internet: the app keeps working and says so."""
    p = env.page()
    p.wait_for_function("document.getElementById('updstatus').textContent.indexOf('checking') === -1", timeout=15000)
    ok("offline" in text(p, "#updstatus") or "unavailable" in text(p, "#updstatus"), "status when offline: " + text(p, "#updstatus"))
    ok(re.fullmatch(r"v\d+\.\d+\.\d+", text(p, "#appver")), "version shown in the corner: " + text(p, "#appver"))


BEHAVIOUR = [t_header_row_and_columns, t_brand_wins_over_vendor, t_picker, t_calendar,
             t_days_are_wall_clock_days, t_daylight_saving_days, t_csv, t_export_contents,
             t_file_names, t_offline]


# ───────────────────────── the self-update (new builds only) ─────────────────
# GitHub is never really contacted: each test hands the page pretend answers.

RELEASED_1_2_0 = "8f7faff"      # the commit that holds the 1.2.0 store computers run today


def stamped(data, old, new):
    """The same page, pretending to be another version."""
    s = data.decode("utf-8")
    a1, a2 = 'var VERSION = "%s"' % old, '<span id="appver">v%s</span>' % old
    assert s.count(a1) == 1 and s.count(a2) == 1
    return s.replace(a1, 'var VERSION = "%s"' % new).replace(a2, '<span id="appver">v%s</span>' % new).encode("utf-8")


def github(raw_version=None, raw_app=None, api_version=None, api_app=None):
    r = {}
    for start, body in ((RAW + "/version.txt", raw_version), (RAW + "/app.html", raw_app),
                        (API + "/version.txt", api_version), (API + "/app.html", api_app)):
        r[start] = (200, body) if body is not None else (403, "no")
    return r


def settle(page):
    page.wait_for_function(
        "(() => { const e = document.getElementById('updstatus'); if (!e) return false; const t = e.textContent;"
        " return t.indexOf('checking') === -1 && t.indexOf('downloading') === -1; })()", timeout=20000)


def works(env, page):
    """After an update the tool must still do its job."""
    load(page, env.files["vendor"]); pick(page, "Acme Farms"); day(page, "2026-06-05")
    eq(export(env, page)[0], "Acme_Farms_Sales_June2026_Jun5.xlsx", "export after updating")


def u_same_version_is_up_to_date(env):
    """GitHub has the same number: nothing is downloaded."""
    p = env.page(github(env.version, env.data, env.version, env.data)); settle(p)
    eq(text(p, "#updstatus"), "up to date", "status"); eq(text(p, "#updbtn"), "Check for update", "button")
    eq(text(p, "#appver"), "v" + env.version, "version shown")


def u_newer_version_switches_in(env):
    """GitHub has a higher number: the app switches to it on the spot and still works."""
    new = stamped(env.data, env.version, "9.9.9")
    p = env.page(github("9.9.9", new, "9.9.9", new)); settle(p)
    eq(text(p, "#appver"), "v9.9.9", "version shown after the switch")
    eq(text(p, "#updstatus"), "updated from GitHub ✓ (was v%s)" % env.version, "status after the switch")
    works(env, p)


def u_github_five_minute_delay(env):
    """The usual address is still handing out the old copy (GitHub's 5-minute delay):
    the uncached address is used instead, so a release shows up straight away."""
    new = stamped(env.data, env.version, "9.9.9")
    p = env.page(github(env.version, env.data, "9.9.9", new)); settle(p)
    eq(text(p, "#appver"), "v9.9.9", "version shown")


def u_uncached_address_blocked(env):
    """The uncached address refuses (busy / rate limit): the usual one still updates the app."""
    new = stamped(env.data, env.version, "9.9.9")
    p = env.page(github("9.9.9", new, None, None)); settle(p)
    eq(text(p, "#appver"), "v9.9.9", "version shown")


def u_bad_download_is_refused(env):
    """A cut-off download is thrown away; this copy keeps running and keeps working."""
    p = env.page(github("9.9.9", "<html>cut off</html>", "9.9.9", "<html>cut off</html>")); settle(p)
    eq(text(p, "#appver"), "v" + env.version, "version unchanged")
    eq(text(p, "#updstatus"), "update failed — using this copy", "status")
    eq(text(p, "#updbtn"), "Update to v9.9.9", "button offers another try")
    works(env, p)


def u_wrong_version_download_is_refused(env):
    """version.txt went up but app.html on GitHub is still the old one (half-finished upload)."""
    p = env.page(github("9.9.9", env.data, "9.9.9", env.data)); settle(p)
    eq(text(p, "#appver"), "v" + env.version, "version unchanged")
    eq(text(p, "#updstatus"), "update failed — using this copy", "status")


def u_button_waits_when_a_report_is_loaded(env):
    """Check for update with a report on screen: it offers the update instead of wiping the report."""
    routes = github(env.version, env.data, env.version, env.data)
    p = env.page(routes); settle(p)
    load(p, env.files["vendor"])
    new = stamped(env.data, env.version, "9.9.9")
    routes.update(github("9.9.9", new, "9.9.9", new))
    p.click("#updbtn"); settle(p)
    eq(text(p, "#updstatus"), "v9.9.9 is available", "status"); eq(text(p, "#updbtn"), "Update to v9.9.9", "button")
    eq(text(p, "#stRows"), "232", "the loaded report is still there")
    p.click("#updbtn"); settle(p)
    eq(text(p, "#appver"), "v9.9.9", "version after clicking Update")
    works(env, p)


def u_button_updates_at_once_when_nothing_is_loaded(env):
    routes = github(env.version, env.data, env.version, env.data)
    p = env.page(routes); settle(p)
    new = stamped(env.data, env.version, "9.9.9")
    routes.update(github("9.9.9", new, "9.9.9", new))
    p.click("#updbtn"); settle(p)
    eq(text(p, "#appver"), "v9.9.9", "version after Check for update")


def u_old_1_2_0_copy_switches_to_this_build(env):
    """A store computer still running the real 1.2.0 (opened with no launcher) must be able
    to pull this build in with ITS update code, and the result must work."""
    r = subprocess.run(["git", "show", RELEASED_1_2_0 + ":app.html"], cwd=ROOT, capture_output=True)
    if r.returncode or len(r.stdout) < 100000:
        env.why = "git history with the 1.2.0 release is not available"; return "skip"
    old = pathlib.Path(env.tmp) / "released-1.2.0.html"; old.write_bytes(r.stdout)
    new = stamped(env.data, env.version, "9.9.9")
    p = env.page(github("9.9.9", new, "9.9.9", new), app=old); settle(p)
    eq(text(p, "#appver"), "v9.9.9", "version shown after the old copy switched")
    ok("updated from GitHub" in text(p, "#updstatus"), "status after the switch: " + text(p, "#updstatus"))
    eq(text(p, "#updbtn"), "Check for update", "the new button is there")
    works(env, p)


UPDATER = [u_same_version_is_up_to_date, u_newer_version_switches_in, u_github_five_minute_delay,
           u_uncached_address_blocked, u_bad_download_is_refused, u_wrong_version_download_is_refused,
           u_button_waits_when_a_report_is_loaded, u_button_updates_at_once_when_nothing_is_loaded,
           u_old_1_2_0_copy_switches_to_this_build]


# ───────────────── regression checks on real reports (test-data/) ────────────
# Real exports and the hand-made reports they are checked against are sales data, so they
# live only in the git-ignored test-data/ folder. So does the list of what to compare,
# test-data/real-checks.json - nothing about real sales is written in this file.
#
#   {"exports": {"vendor":  {"file": "...xlsx", "header_row": 5, "columns": 25, "rows": 17864, "kept_columns": 12},
#                "product": {...}},
#    "reports": [{"file": "...xlsx", "export": "vendor", "expect": "same"},
#                {"file": "...xlsx", "export": "product", "expect": "contains"},
#                {"file": "...xlsx", "export": "vendor", "expect": "contains", "ignore": ["Product Name"]}]}
#
# For each hand-made report the names (brands or vendors) and the days are read from the
# report itself; the app is then asked for exactly those names and days from the raw export.
#   "same"      the app's rows are exactly the hand-made rows
#   "contains"  every hand-made row is in the app's output (the person then removed some by hand)
#   "ignore"    columns that were edited by hand afterwards and are left out of the comparison

DATA = ROOT / "test-data"
MANIFEST = DATA / "real-checks.json"


def manifest(env):
    if not MANIFEST.exists():
        env.why = "no test-data/real-checks.json on this computer"; return None
    import json
    m = json.loads(MANIFEST.read_text(encoding="utf-8"))
    missing = [e["file"] for e in list(m["exports"].values()) + m["reports"] if not (DATA / e["file"]).exists()]
    if missing:
        raise AssertionError("listed in real-checks.json but not in test-data/: " + "; ".join(missing[:5]))
    return m


def nk(s):
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def cell(v):
    """A cell as comparable text. Dates count by their DAY (rounded to the second first, so a
    midnight that comes back as 23:59:59.9999 is still the right day); numbers to the cent."""
    if v is None: return ""
    if isinstance(v, dt.datetime): return (v + dt.timedelta(microseconds=500000)).strftime("%Y-%m-%d")
    if isinstance(v, dt.date): return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)) and not isinstance(v, bool): return "%.2f" % float(v)
    t = str(v).strip()
    return "%.2f" % float(t) if re.fullmatch(r"-?\d+(\.\d+)?", t) else t


def hand_made(path):
    """(header, rows, name column, date column) of a hand-made report; total/blank lines dropped."""
    ws = openpyxl.load_workbook(path, data_only=True).worksheets[0]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    rows = [r for r in rows if any(c not in (None, "") for c in r)]
    header = [("" if c is None else str(c).strip()) for c in rows[0]]
    keys = [nk(h) for h in header]
    f = keys.index("brandname") if "brandname" in keys else keys.index("vendorname")
    d = next(keys.index(k) for k in ("ordertime", "solddate") if k in keys)
    body = [r for r in rows[1:] if r[f] not in (None, "") and isinstance(r[d], dt.datetime)]
    return header, body, f, d


def r_real_exports_load_correctly(env):
    """Each real export: header row, column count, row count, columns kept, brand or vendor wording."""
    m = manifest(env)
    if not m: return "skip"
    known = {nk(n) for n in ["Location", "Order ID", "Order Time", "solddate", "Vendor Name", "Brand Name", "Product Name",
                             "Category", "ProductID", "Package ID", "External Package ID", "QuantitySold",
                             "Total Inventory Sold", "Gross Sales", "Inventory Cost", "Discounted Amount", "Discount Amount",
                             "Discount", "Net Sales"]}
    for kind, e in m["exports"].items():
        ws = openpyxl.load_workbook(DATA / e["file"], read_only=True).worksheets[0]
        top = [list(r) for r in ws.iter_rows(min_row=1, max_row=e["header_row"], values_only=True)]
        hits = [sum(1 for c in row if c is not None and nk(c) in known) for row in top]
        ok(hits[-1] >= 3 and max(hits[:-1] or [0]) < 3, "%s export: header should be on row %d (known names per row: %s)" % (kind, e["header_row"], hits))
        eq(len([c for c in top[-1] if c not in (None, "")]), e["columns"], kind + " export: columns in the header")
        p = env.page(); load(p, DATA / e["file"])
        eq(text(p, "#stRows"), format(e["rows"], ","), kind + " export: rows the app finds")
        ok("output will keep %d columns" % e["kept_columns"] in text(p, "#status"), kind + " export: " + text(p, "#status"))
        eq(text(p, "#step2label"), "Choose vendors" if kind == "vendor" else "Choose brands", kind + " export: step 2 label")


def r_matches_the_hand_made_reports(env):
    """The app, given the same names and days, gives the rows a person pulled by hand."""
    m = manifest(env)
    if not m: return "skip"
    problems, checked = [], 0
    for kind, e in m["exports"].items():
        todo = [r for r in m["reports"] if r["export"] == kind]
        if not todo: continue
        p = env.page(); load(p, DATA / e["file"])
        for r in todo:
            label = pathlib.Path(r["file"]).name
            try:
                header, body, f, d = hand_made(DATA / r["file"])
                names = sorted({str(x[f]).strip() for x in body})
                days = sorted({(x[d] + dt.timedelta(microseconds=500000)).strftime("%Y-%m-%d") for x in body})
                if p.locator("#chips .chip").count():
                    p.click("#clearBtn"); p.keyboard.press("Escape")
                pick(p, *names); preset(p, "clear")
                have = day_counts(p)
                eq([x for x in days if x not in have], [], "days in the hand-made report that the app says have no sales")
                for x in days: day(p, x)
                p.keyboard.press("Escape")
                eq(sorted(selected_days(p)), days, "days selected")
                fname, sheets, out = export(env, p)
                oh = [str(c).strip() for c in out[0]]
                skip = {nk(c) for c in r.get("ignore", [])}
                common = [c for c in oh if c in header and nk(c) not in skip]
                ok(len(common) >= 6, "too few columns in common to compare: %s" % common)
                hi, oi = [header.index(c) for c in common], [oh.index(c) for c in common]
                import collections
                hers = collections.Counter(tuple(cell(x[i]) for i in hi) for x in body)
                tool = collections.Counter(tuple(cell(x[i]) for i in oi) for x in out[1:])
                only_hers, only_tool = sum((hers - tool).values()), sum((tool - hers).values())
                if r["expect"] == "same":
                    ok(not only_hers and not only_tool, "%d hand-made rows missing from the app's output, %d extra rows (of %d)" % (only_hers, only_tool, len(body)))
                    # and the times of day came through untouched (within a rounding second)
                    oc = oh.index(header[d])
                    a = sorted(x[d] for x in body); b = sorted(x[oc] for x in out[1:])
                    worst = max(abs((x - y).total_seconds()) for x, y in zip(a, b))
                    ok(worst < 1.5, "a sale time moved by %.1f seconds" % worst)
                elif r["expect"] == "contains":
                    ok(not only_hers, "%d of %d hand-made rows are not in the app's output" % (only_hers, len(body)))
                else:
                    raise AssertionError("unknown expect %r" % r["expect"])
                checked += 1
            except Exception as ex:
                problems.append("%s: %s" % (label, str(ex).splitlines()[0][:200]))
    env.why = "%d hand-made reports compared" % checked
    if problems:
        raise AssertionError("%d of %d hand-made reports do not match  ->  " % (len(problems), checked + len(problems)) + "  ||  ".join(problems))


REAL = [r_real_exports_load_correctly, r_matches_the_hand_made_reports]


# ─────────────────────────── checks without a browser ────────────────────────

def static_checks(app_bytes, version):
    """Promises the installed launchers rely on, checked on the built file itself."""
    out = []
    def chk(name, fn):
        try: fn(); out.append((name, None))
        except Exception as e: out.append((name, e))
    s = app_bytes.decode("utf-8")
    chk("app.html is over 100,000 bytes", lambda: ok(len(app_bytes) > 100000, "only %d bytes" % len(app_bytes)))
    chk("app.html contains </html>", lambda: ok("</html>" in s, "missing"))
    chk("version matches in all three places", lambda: (
        eq(re.findall(r'var VERSION = "(\d+\.\d+\.\d+)"', s), [version], "var VERSION"),
        eq(re.findall(r'<span id="appver">v(\d+\.\d+\.\d+)</span>', s), [version], "appver")))
    def getters():
        m = re.search(r"function cellDay\(v\)\{(.*?)\n  \}", s, re.S)
        ok(m, "cellDay() not found")
        body = m.group(1)
        ok("getFullYear()" in body and "getMonth()" in body and "getDate()" in body, "cellDay must use the LOCAL getters")
        ok("getUTC" not in re.sub(r"//.*", "", body), "cellDay must never use getUTC...")
    chk("dates are read with the LOCAL getters", getters)
    chk("still points at the same GitHub address", lambda: ok(RAW in s, "update address changed"))
    return out


# ─────────────────────────────────── runner ──────────────────────────────────

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--app", help="test this app.html instead of building the source")
    ap.add_argument("--quick", action="store_true", help="Los Angeles only")
    ap.add_argument("--only", help="run only tests whose name contains this")
    a = ap.parse_args()

    tmp = tempfile.mkdtemp(prefix="etcbr-tests-")
    if a.app:
        app = pathlib.Path(a.app).resolve(); data = app.read_bytes()
        version = (re.findall(r'var VERSION = "(\d+\.\d+\.\d+)"', data.decode("utf-8")) or ["?"])[0]
        is_build = False
    else:
        version = builder.read_version(); data = builder.build(version)
        app = pathlib.Path(tmp) / "app.html"; app.write_bytes(data)
        is_build = True
    print("Testing v%s  (%s bytes)%s" % (version, format(len(data), ","), "" if is_build else "  from " + str(app)))

    files = {k: pathlib.Path(tmp) / n for k, n in
             {"vendor": "vendor-sample.xlsx", "product": "product-sample.xlsx", "dst": "dst-sample.xlsx", "csv": "csv-sample.csv"}.items()}
    make_vendor_report(files["vendor"]); make_product_report(files["product"])
    make_dst_report(files["dst"]); make_csv_report(files["csv"])

    passed, failed, skipped = 0, [], []
    for name, err in static_checks(data, version):
        if a.only: break
        if err: failed.append(("build", name, err)); print("  FAIL  " + name + "  ->  " + str(err))
        else: passed += 1; print("  ok    " + name)

    zones = ZONES[:1] if a.quick else ZONES
    with sync_playwright() as pw:
        browser = pw.chromium.launch()
        plan = [(z, t) for z in zones for t in BEHAVIOUR]
        if is_build:
            plan += [(zones[0] + "  ·  self-update", t) for t in UPDATER]
        plan += [(z + "  ·  real reports", t) for z in zones for t in REAL]
        last = None
        for zone, t in plan:
            if a.only and a.only not in t.__name__: continue
            if zone != last:
                print("\n" + zone); last = zone
            env = Env(browser, zone.split("  ")[0], app, tmp, files)
            env.version, env.data = version, data
            label = t.__name__[2:].replace("_", " ")
            try:
                r = t(env)
                if r == "skip": skipped.append(label); print("  skip  " + label + "  (" + (getattr(env, "why", "") or "not available") + ")")
                else: passed += 1; print("  ok    " + label)
            except Exception as e:
                failed.append((zone, label, e))
                print("  FAIL  " + label + "  ->  " + str(e).splitlines()[0][:300])
                if not isinstance(e, AssertionError): traceback.print_exc()
            finally:
                env.close()
        browser.close()

    print("\n%d passed, %d failed, %d skipped" % (passed, len(failed), len(skipped)))
    if failed:
        print("NOT SAFE TO PUBLISH.")
        sys.exit(1)
    print("All checks passed.")


if __name__ == "__main__":
    main()
