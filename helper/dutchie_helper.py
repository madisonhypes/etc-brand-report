#!/usr/bin/env python3
"""
Emerald Triangle Brand Report - Dutchie helper.

Opens the Brand Report Tool in its own Chrome window and gives that one window
an extra button: "Get from Dutchie". When it is clicked, this helper opens the
Dutchie backoffice in the same browser, sets the two dates on the Sales Report
and the Product Sales Report, clicks Export on each, and hands both files to
the tool window. It does by machine exactly what a person does by hand.

Rules this file keeps (see CLAUDE.md, "Get from Dutchie"):

  * A PERSON signs in to Dutchie. This file never sees, stores or types a
    password or a sign-in code.
  * It opens two report pages, types two dates and clicks Run and Export.
    It never clicks anything else, and it never talks to Dutchie behind the page.
  * Reports go from Dutchie straight to the tool window on this computer.
    Nothing is uploaded anywhere. The downloaded file is deleted as soon as it
    has been handed over (it holds customer names).
  * When a page does not look the way it expects, it stops with a plain message
    ("export it by hand") instead of guessing.
  * The sign-in is remembered for SIGN_IN_AGAIN_DAYS at most, then a person has
    to sign in again.

Needs Python 3.9+ and the "playwright" package. Uses the Chrome (or Edge) that
is already installed; it downloads no browser.
"""

import argparse
import asyncio
import base64
import datetime as dt
import json
import os
import pathlib
import re
import shutil
import sys
import tempfile
import time
import traceback

PROTOCOL = 1                      # the tool page checks this number
SIGN_IN_AGAIN_DAYS = 7            # 0 = never remember the sign-in between launches
MAX_DAYS = 100                    # longest date range it will ask Dutchie for

BASE = "https://willow.backoffice.dutchie.com"
REPORTS = {
    "sales":   {"title": "Sales Report",         "path": "/reports/sales/reports/sales-report"},
    "product": {"title": "Product Sales Report", "path": "/reports/sales/reports/product-sales-report"},
}

# What the helper looks for on Dutchie's pages. If Dutchie renames these, the
# helper stops and says so; this is the one place to fix.
SEL_SIGNED_IN = '[data-testid="sidebar-menu_svg_icon"], [data-testid="account-icon_svg_icon"]'
SEL_DATES     = "input#input-input_"                               # first = From, second = To
SEL_RUN       = '[data-testid="reports-control-bar-run-button"]'
SEL_ACTIONS   = '[data-testid="user-actions-menu-button"]'
SEL_POPUP     = ".MuiPopover-root"
EXPORT_LABEL  = "Export"

# THE LOCK. The tool page updates itself from GitHub, so it is the one part of
# this that someone else could change (by getting into the GitHub account). The
# tool window therefore runs in a browser of its own that has no way out to the
# internet at all: every address is sent to a dead end, and the page's update
# check is answered by this helper, which itself asks only the four addresses
# below and sends nothing of the page's along. Reports the page was given have
# nowhere to go. Dutchie is opened in a second, separate browser.
UPDATE_REPO = "madisonhypes/etc-brand-report"
UPDATE_URLS = {
    "https://raw.githubusercontent.com/%s/main/version.txt" % UPDATE_REPO: None,
    "https://raw.githubusercontent.com/%s/main/app.html" % UPDATE_REPO: None,
    "https://api.github.com/repos/%s/contents/version.txt" % UPDATE_REPO: "?ref=main",
    "https://api.github.com/repos/%s/contents/app.html" % UPDATE_REPO: "?ref=main",
}
# The page's lettering comes from Google Fonts. The helper fetches that one style
# sheet (this exact address) and only the font files that sheet itself names.
FONT_CSS = ("https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@400;500;600;700"
            "&family=Inter:wght@400;500;600&family=JetBrains+Mono:wght@400;500;600&display=swap")
FONT_FILES = "https://fonts.gstatic.com/"
DEAD_END = "http://127.0.0.1:9"     # nothing listens there
LOCK_ARGS = [
    "--proxy-server=" + DEAD_END, "--proxy-bypass-list=<-loopback>",
    "--force-webrtc-ip-handling-policy=disable_non_proxied_udp",
    "--disable-quic", "--dns-prefetch-disable",
]
LOCK_SCRIPT = """(() => { for (const n of ['RTCPeerConnection', 'webkitRTCPeerConnection', 'RTCDataChannel',
  'WebTransport', 'WebSocket', 'WebSocketStream', 'EventSource', 'PresentationRequest'])
  { try { delete window[n]; Object.defineProperty(window, n, {value: undefined, configurable: false, writable: false}); } catch (e) {} } })();"""

BY_HAND = " You can still export it from Dutchie by hand and drop the file in."


def log(text):
    """Steps only, for fixing problems. Never report contents."""
    print(time.strftime("%H:%M:%S ") + text, flush=True)


class Problem(Exception):
    """Something the person should be told in plain words."""
    def __init__(self, kind, message):
        super().__init__(message)
        self.kind = kind


class Options:
    def __init__(self, **kw):
        self.base = BASE
        self.page_wait = 20        # seconds for a Dutchie page to show its controls
        self.login_wait = 300      # seconds a person gets to sign in
        self.run_wait = 180        # seconds for Run to bring the report up
        self.export_wait = 180     # seconds for the export file to arrive
        self.remember_days = SIGN_IN_AGAIN_DAYS
        self.__dict__.update(kw)


def default_data_dir():
    if sys.platform == "darwin":
        return pathlib.Path.home() / "Library" / "Application Support" / "EmeraldTriangleBrandReport"
    if os.name == "nt":
        return pathlib.Path(os.environ.get("LOCALAPPDATA") or pathlib.Path.home()) / "EmeraldTriangleBrandReport"
    return pathlib.Path.home() / ".emerald-triangle-brand-report"


def downloads_dir():
    """The person's own Downloads folder (Windows may have moved it, e.g. to OneDrive)."""
    if os.name == "nt":
        try:
            import ctypes
            from ctypes import wintypes
            class GUID(ctypes.Structure):
                _fields_ = [("a", wintypes.DWORD), ("b", wintypes.WORD), ("c", wintypes.WORD), ("d", ctypes.c_ubyte * 8)]
            fid = GUID(0x374DE290, 0x123F, 0x4565, (ctypes.c_ubyte * 8)(0x91, 0x64, 0x39, 0xC4, 0x92, 0x5E, 0x46, 0x7B))
            out = ctypes.c_wchar_p()
            if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(fid), 0, None, ctypes.byref(out)) == 0:
                path = out.value
                ctypes.windll.ole32.CoTaskMemFree(out)
                if path and os.path.isdir(path):
                    return pathlib.Path(path)
        except Exception:
            pass
    return pathlib.Path.home() / "Downloads"


def free_name(folder, name):
    """name.xlsx, or name (1).xlsx etc. if it is taken, the way Chrome does it."""
    name = os.path.basename(name or "") or "Brand Report.xlsx"
    stem, ext = os.path.splitext(name)
    path, n = folder / name, 0
    while path.exists():
        n += 1
        path = folder / ("%s (%d)%s" % (stem, n, ext))
    return path


def keep_tool_exports(tool_page, folder=None):
    """The helper's Chrome catches every download (that is how it gets Dutchie's
    files), so the tool's own Export is put in Downloads here, as Chrome would."""
    tool_page.on("download", lambda d: asyncio.ensure_future(save_to_downloads(d, folder)))


async def save_to_downloads(download, folder=None):
    try:
        folder = pathlib.Path(folder) if folder else downloads_dir()
        folder.mkdir(parents=True, exist_ok=True)
        path = free_name(folder, download.suggested_filename)
        await download.save_as(str(path))
        log("saved the tool's export to Downloads: " + path.name)
    except Exception:
        log("could not save the tool's export:\n" + traceback.format_exc())
    finally:
        try:
            await download.delete()
        except Exception:
            pass


_lock_handle = None


def only_one(data_dir):
    """True if this is the only helper running for this folder. A second copy would
    fight the first over the browser profile, so it steps aside instead."""
    global _lock_handle
    try:
        data_dir.mkdir(parents=True, exist_ok=True)
        f = open(data_dir / "dutchie-helper.lock", "a+")
        if os.name == "nt":
            import msvcrt
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(f.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        _lock_handle = f                      # held until this program ends
        return True
    except OSError:
        return False
    except Exception:
        return True                           # cannot tell: carry on as before


def open_plain(app):
    """Open the tool the ordinary way, without Get from Dutchie."""
    try:
        if os.name == "nt":
            os.startfile(str(app))
        else:
            import webbrowser
            webbrowser.open(pathlib.Path(app).resolve().as_uri())
    except Exception:
        pass


async def open_tool_window(pw, profile, downloads, channels, headless=False):
    """The tool's own browser: no way out to the internet (see THE LOCK above)."""
    last = None
    for channel in channels:
        try:
            context = await pw.chromium.launch_persistent_context(
                str(profile), channel=channel, headless=headless, no_viewport=not headless,
                accept_downloads=True, downloads_path=str(downloads),
                args=["--app=about:blank", "--window-size=780,960"] + LOCK_ARGS)
            return context, channel
        except Exception as e:
            last = e
    raise RuntimeError("Could not start Chrome or Edge: %s" % last)


def github_fetcher(pw):
    """Asks GitHub for one of the four update addresses. Nothing from the page goes along."""
    box = {}

    async def fetch_update(url, agent=None):
        if "api" not in box:
            box["api"] = await pw.request.new_context()
        headers = {"Cache-Control": "no-cache"}
        if url.startswith("https://api.github.com/"):
            headers["Accept"] = "application/vnd.github.raw"
        if agent:                             # the browser's own name, so Google sends the right font format
            headers["User-Agent"] = agent
        r = await box["api"].get(url, headers=headers, timeout=60000, max_redirects=0)
        return r.status, r.headers.get("content-type", "text/plain"), await r.body()

    return fetch_update


async def lock_tool_window(context, tool_page, app_url, fetch_update):
    """Let the tool page load itself and ask for its update; refuse everything else."""

    fonts = set()                             # font files named by the style sheet the helper fetched

    async def gate(route, request):
        try:
            url = request.url
            if request.method == "GET" and (url == FONT_CSS or url in fonts):
                try:
                    status, kind, body = await fetch_update(url, request.headers.get("user-agent"))
                except Exception:
                    return await route.abort("internetdisconnected")
                if url == FONT_CSS and status == 200:
                    fonts.update(re.findall(r"url\((" + re.escape(FONT_FILES) + r"[^)\s'\"]+)\)", body.decode("utf-8", "replace")))
                return await route.fulfill(status=status, body=body, headers={
                    "content-type": kind, "access-control-allow-origin": "*", "cache-control": "max-age=86400"})
            bare = url.split("#")[0].split("?")[0]
            if url.startswith(("data:", "blob:", "about:")):
                return await route.continue_()
            if url.startswith("file:"):
                if bare == app_url:
                    return await route.continue_()
                return await route.abort("blockedbyclient")
            if bare in UPDATE_URLS:
                cors = {"access-control-allow-origin": "*", "access-control-allow-headers": "*", "cache-control": "no-store"}
                if request.method == "OPTIONS":
                    return await route.fulfill(status=204, headers=cors)
                if request.method == "GET":
                    try:
                        status, kind, body = await fetch_update(bare + (UPDATE_URLS[bare] or ""))
                    except Exception:
                        return await route.abort("internetdisconnected")
                    cors["content-type"] = kind
                    return await route.fulfill(status=status, headers=cors, body=body)
            log("lock: refused %s %s" % (request.method, bare[:80]))
            await route.abort("blockedbyclient")
        except Exception:
            try:
                await route.abort("blockedbyclient")
            except Exception:
                pass

    await context.route("**/*", gate)
    if hasattr(context, "route_web_socket"):
        await context.route_web_socket("**/*", lambda ws: asyncio.ensure_future(ws.close()))
    await context.add_init_script(LOCK_SCRIPT)

    def no_other_windows(page):
        if page is not tool_page:
            asyncio.ensure_future(page.close())
    context.on("page", no_other_windows)


def parse_day(text, what):
    try:
        return dt.datetime.strptime(str(text), "%Y-%m-%d").date()
    except ValueError:
        raise Problem("dates", "The %s date is not a real date." % what)


def check_dates(frm, to, today=None):
    a, b = parse_day(frm, "From"), parse_day(to, "To")
    today = today or dt.date.today()
    if a > b:
        raise Problem("dates", "The From date is after the To date.")
    if b > today:
        raise Problem("dates", "The To date is in the future.")
    if (b - a).days + 1 > MAX_DAYS:
        raise Problem("dates", "That is more than %d days. Pick a shorter range." % MAX_DAYS)
    return a.strftime("%m/%d/%Y"), b.strftime("%m/%d/%Y")


class Dutchie:
    """Everything that touches Dutchie. One instance per open tool window."""

    def __init__(self, context, data_dir, options=None, open_context=None, profile=None):
        # Either a browser that is already open (context), or a way to open one
        # just for the length of each fetch (open_context) with its folder (profile).
        self.context = context
        self.open_context = open_context
        self.profile = profile
        self.opts = options or Options()
        self.data_dir = pathlib.Path(data_dir)
        self.session_file = self.data_dir / "dutchie-session.json"
        self.lock = asyncio.Lock()
        self.page = None

    # ── remembering the sign-in ─────────────────────────────────────────
    # Dutchie's sign-in cookie is forgotten when the browser closes. To spare a
    # sign-in at every launch the helper keeps that cookie in a file on this
    # computer, for remember_days at most. The file is as sensitive as being
    # signed in: it never leaves the computer and is removed on sign out.

    def _read_session(self):
        try:
            return json.loads(self.session_file.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None

    def _fresh(self, saved):
        if not saved or self.opts.remember_days <= 0:
            return False
        age = time.time() - float(saved.get("signed_in_at") or 0)
        return 0 <= age < self.opts.remember_days * 86400

    def days_left(self):
        saved = self._read_session()
        if not self._fresh(saved):
            return 0
        left = self.opts.remember_days * 86400 - (time.time() - float(saved["signed_in_at"]))
        return max(1, int(left // 86400) + (1 if left % 86400 else 0))

    async def restore_session(self):
        """At launch: put a still-fresh sign-in back, or forget an old one."""
        saved = self._read_session()
        if self._fresh(saved) and saved.get("base") == self.opts.base and saved.get("cookies"):
            if self.context is None:
                return True                   # put back when the Dutchie browser opens
            try:
                await self.context.add_cookies(saved["cookies"])
                return True
            except Exception:
                pass
        await self.forget_session()
        return False

    async def save_session(self, just_signed_in=False):
        if self.opts.remember_days <= 0:
            return
        saved = self._read_session() or {}
        when = time.time() if just_signed_in or not self._fresh(saved) else saved["signed_in_at"]
        cookies = [c for c in await self.context.cookies(self.opts.base) if c.get("expires", -1) in (-1, 0, None)]
        self.data_dir.mkdir(parents=True, exist_ok=True)
        tmp = self.session_file.with_suffix(".tmp")
        tmp.write_text(json.dumps({"base": self.opts.base, "signed_in_at": when, "cookies": cookies}), encoding="utf-8")
        try:
            os.chmod(tmp, 0o600)
        except OSError:
            pass
        os.replace(tmp, self.session_file)

    async def forget_session(self):
        try:
            self.session_file.unlink()
        except OSError:
            pass
        if self.context is not None:
            await self.context.clear_cookies()
        elif self.profile:
            shutil.rmtree(self.profile, ignore_errors=True)   # the Dutchie browser's own memory, too

    # ── small page helpers ──────────────────────────────────────────────
    async def _there(self, selector):
        try:
            return await self.page.locator(selector).count() > 0
        except Exception:
            return False

    async def _shown(self, selector):
        try:
            return await self.page.locator(selector).first.is_visible()
        except Exception:
            return False

    async def _close_popups(self):
        """Dutchie's calendar stays open until something outside it is clicked."""
        for _ in range(3):
            if not await self._shown(SEL_POPUP):
                return
            box = None
            for h in await self.page.locator("h1, h2, h3").all():
                if await h.is_visible():
                    box = await h.bounding_box()
                    break
            if box:
                await self.page.mouse.click(box["x"] + box["width"] - 2, box["y"] + box["height"] / 2)
            else:
                await self.page.mouse.click(await self.page.evaluate("innerWidth / 2"), 30)
            try:
                await self.page.locator(SEL_POPUP).first.wait_for(state="hidden", timeout=2000)
            except Exception:
                pass

    # ── the steps a person would take ───────────────────────────────────
    async def _open_report(self, key, say):
        """Go to a report page. Returns True if a person had to sign in on the way."""
        url = self.opts.base + REPORTS[key]["path"]
        title = REPORTS[key]["title"]
        page = self.page
        await page.goto(url, wait_until="domcontentloaded")
        started = arrived = time.monotonic()
        asked, tries = False, 0
        while True:
            if page.is_closed():
                raise Problem("closed", "The Dutchie window was closed before the report was ready.")
            on_report = page.url.split("?")[0].rstrip("/") == url
            if on_report and await self._shown(SEL_RUN) and await self._there(SEL_DATES):
                return asked
            now = time.monotonic()
            if await self._there(SEL_SIGNED_IN):
                if not on_report:
                    tries += 1
                    if tries > 3:
                        raise Problem("changed", "Dutchie would not open the %s page. Does this account still have reports turned on?%s" % (title, BY_HAND))
                    await page.goto(url, wait_until="domcontentloaded")
                    arrived = time.monotonic()
                elif now - arrived > self.opts.page_wait:
                    raise Problem("changed", "Dutchie's %s page looks different from what this program expects, so it stopped.%s" % (title, BY_HAND))
            elif not asked and (now - started > min(self.opts.page_wait, 8) or await self._shown('input[type="password"]')):
                asked = True
                started = now
                say("Sign in to Dutchie in the window that just opened. This continues by itself afterwards.")
                try:
                    await page.bring_to_front()
                except Exception:
                    pass
            elif asked and now - started > self.opts.login_wait:
                raise Problem("signin", "Nobody signed in to Dutchie, so nothing was fetched. Click Get from Dutchie to try again.")
            await page.wait_for_timeout(400)

    async def _set_date(self, index, value):
        box = self.page.locator(SEL_DATES).nth(index)
        for _ in range(3):
            await self._close_popups()
            await box.click()
            await box.press("ControlOrMeta+a")
            await self.page.keyboard.type(value, delay=35)
            await self.page.keyboard.press("Enter")
            await self.page.wait_for_timeout(250)
            await self._close_popups()
            if (await box.input_value()).strip() == value:
                return
        raise Problem("changed", "Dutchie would not take the date %s, so this program stopped.%s" % (value, BY_HAND))

    async def _export(self, key, frm, to):
        page, title = self.page, REPORTS[key]["title"]
        await self._set_date(0, frm)
        await self._set_date(1, to)
        boxes = page.locator(SEL_DATES)
        got = ((await boxes.nth(0).input_value()).strip(), (await boxes.nth(1).input_value()).strip())
        if got != (frm, to):
            raise Problem("changed", "Dutchie shows %s to %s instead of the dates asked for, so this program stopped.%s" % (got[0], got[1], BY_HAND))

        # Run first, the way a person does, and let the report come up on screen.
        await page.locator(SEL_RUN).click()
        await page.wait_for_timeout(600)
        try:
            await page.wait_for_function(
                """() => { const g = document.querySelector('[role=grid]'); const t = document.body.innerText;
                           return /\\d\\s*-\\s*[\\d,]+\\s+of\\s+[\\d,]+/.test(t) || (g && !/Select your search criteria/i.test(g.innerText) && !document.querySelector('[role=progressbar]')); }""",
                timeout=self.opts.run_wait * 1000)
        except Exception:
            raise Problem("slow", "Dutchie did not show the %s in time. Try a shorter date range.%s" % (title, BY_HAND))

        if not await self._shown(SEL_ACTIONS):
            raise Problem("changed", "The Actions button is missing on Dutchie's %s page, so this program stopped.%s" % (title, BY_HAND))
        await self._close_popups()
        await page.locator(SEL_ACTIONS).click()
        item = page.get_by_role("menuitem", name=EXPORT_LABEL, exact=True)
        try:
            await item.wait_for(state="visible", timeout=5000)
        except Exception:
            raise Problem("changed", "There is no Export choice on Dutchie's %s page, so this program stopped.%s" % (title, BY_HAND))
        try:
            async with page.expect_download(timeout=self.opts.export_wait * 1000) as waiting:
                await item.click()
            download = await waiting.value
        except Exception:
            raise Problem("slow", "Dutchie did not hand over the %s file in time.%s" % (title, BY_HAND))

        # Read it into memory and delete the file at once: it holds customer names.
        name = download.suggested_filename or (title + ".xlsx")
        path = await download.path()
        try:
            data = pathlib.Path(path).read_bytes()
        finally:
            try:
                await download.delete()
            except Exception:
                pass
        if len(data) < 200:
            raise Problem("changed", "The %s file from Dutchie was empty.%s" % (title, BY_HAND))
        return {"name": name, "data": base64.b64encode(data).decode("ascii"), "bytes": len(data)}

    async def fetch(self, frm, to, say=lambda text: None):
        """Get both reports for one date range. frm and to are YYYY-MM-DD."""
        a, b = check_dates(frm, to)
        async with self.lock:
            signed_in_now = False
            own = None
            if self.open_context:
                try:
                    own = self.context = await self.open_context()
                except Exception as e:
                    self.context = None
                    log("could not open the Dutchie browser: %s" % str(e).splitlines()[0])
                    raise Problem("browser", "Could not open a browser window for Dutchie.%s" % BY_HAND)
                await self.restore_session()
                self.page = self.context.pages[0] if self.context.pages else await self.context.new_page()
            else:
                self.page = await self.context.new_page()
            try:
                out = {}
                for key in ("sales", "product"):
                    say("Opening the %s in Dutchie…" % REPORTS[key]["title"])
                    if await self._open_report(key, say):
                        signed_in_now = True
                        await self.save_session(just_signed_in=True)
                    say("Getting the %s for %s to %s…" % (REPORTS[key]["title"], a, b))
                    out[key] = await self._export(key, a, b)
                await self.save_session(just_signed_in=signed_in_now)
                return {"ok": True, "from": frm, "to": to, "reports": out, "daysLeft": self.days_left()}
            finally:
                try:
                    if not self.page.is_closed():
                        await self.page.close()
                except Exception:
                    pass
                self.page = None
                if own is not None:
                    try:
                        await own.close()
                    except Exception:
                        pass
                    self.context = None

    # ── the one doorway from the tool window ────────────────────────────
    async def attach(self, tool_page, allowed_url):
        """Give the tool page (and only it) a window.etcDutchie(request) function."""

        async def door(source, request):
            if source["page"] is not tool_page or source["frame"] is not tool_page.main_frame:
                return {"ok": False, "error": "Not allowed from here."}
            if not tool_page.url.split("#")[0].split("?")[0] == allowed_url:
                return {"ok": False, "error": "Not allowed from here."}
            action = (request or {}).get("action")
            try:
                if action == "hello":
                    return {"ok": True, "protocol": PROTOCOL, "daysLeft": self.days_left(),
                            "rememberDays": self.opts.remember_days, "maxDays": MAX_DAYS}
                if action == "fetch":
                    def say(text):
                        log("step: " + text)
                        asyncio.ensure_future(self._tell(tool_page, text))
                    result = await self.fetch(request.get("from"), request.get("to"), say)
                    log("fetched: " + ", ".join("%s %s (%d bytes)" % (k, r["name"], r["bytes"]) for k, r in result["reports"].items()))
                    try:
                        await tool_page.bring_to_front()
                    except Exception:
                        pass
                    return result
                if action == "signout":
                    async with self.lock:
                        await self.forget_session()
                    return {"ok": True, "daysLeft": 0}
                return {"ok": False, "error": "Unknown request."}
            except Problem as p:
                log("stopped (%s): %s  [page: %s]" % (p.kind, p, self._where()))
                return {"ok": False, "kind": p.kind, "error": str(p)}
            except Exception as e:                       # never leave the page waiting
                log("error  [page: %s]\n%s" % (self._where(), traceback.format_exc()))
                return {"ok": False, "kind": "error", "error": "Something went wrong talking to Dutchie (%s).%s" % (type(e).__name__, BY_HAND)}

        await tool_page.expose_binding("etcDutchie", door)

    def _where(self):
        try:
            return self.page.url.split("?")[0] if self.page and not self.page.is_closed() else "-"
        except Exception:
            return "-"

    async def _tell(self, tool_page, text):
        try:
            await tool_page.evaluate("t => window.__etcDutchieSays && window.__etcDutchieSays(t)", text)
        except Exception:
            pass


# ── starting up ──────────────────────────────────────────────────────────
async def run(args):
    from playwright.async_api import async_playwright

    data_dir = pathlib.Path(args.data_dir) if args.data_dir else default_data_dir()
    app = pathlib.Path(args.app) if args.app else data_dir / "app.html"
    if not app.is_file():
        here = pathlib.Path(__file__).resolve().parent.parent / "app.html"
        if not args.app and here.is_file():
            app = here
        else:
            print("Cannot find the Brand Report Tool page at %s" % app)
            return 2
    if not only_one(data_dir):
        log("The tool is already open with Get from Dutchie; not starting a second one.")
        return 0
    app_url = app.resolve().as_uri()
    tool_profile = data_dir / "tool-profile"          # the tool window's browser (locked)
    profile = data_dir / "dutchie-profile"            # the Dutchie browser, open only during a fetch
    tool_profile.mkdir(parents=True, exist_ok=True)

    async with async_playwright() as pw:
        downloads = tempfile.mkdtemp(prefix="etcbr-")
        try:
            context, channel = await open_tool_window(pw, tool_profile, downloads, [args.channel] if args.channel else ["chrome", "msedge"])
        except Exception as e:
            log(str(e).splitlines()[0])
            shutil.rmtree(downloads, ignore_errors=True)
            if args.plain_on_failure:
                open_plain(app)
            return 3

        async def open_dutchie():
            profile.mkdir(parents=True, exist_ok=True)
            return await pw.chromium.launch_persistent_context(
                str(profile), channel=channel, headless=False, no_viewport=True,
                accept_downloads=True, downloads_path=downloads, args=["--window-size=1200,900"])

        dutchie = Dutchie(None, data_dir, Options(base=args.base), open_context=open_dutchie, profile=profile)
        await dutchie.restore_session()               # forgets a sign-in that is too old
        tool = context.pages[0] if context.pages else await context.new_page()
        await lock_tool_window(context, tool, app_url, github_fetcher(pw))
        await dutchie.attach(tool, app_url)
        keep_tool_exports(tool)
        await tool.goto(app_url)

        if args.self_test:
            ok = await tool.evaluate("async () => { const r = await window.etcDutchie({action: 'hello'}); return r && r.ok && r.protocol; }")
            shown = await tool.evaluate("() => { const b = document.getElementById('dutchie'); return !!b && !b.hidden; }")
            out = await tool.evaluate("() => fetch('https://example.com/', {mode: 'no-cors'}).then(() => true, () => false)")
            print("self-test: page answered protocol %s; Get from Dutchie shown: %s; page can reach the internet: %s" % (ok, shown, out))
            await context.close()
            shutil.rmtree(downloads, ignore_errors=True)
            return 0 if ok == PROTOCOL and not out else 4

        closed = asyncio.Event()
        tool.on("close", lambda *_: closed.set())
        context.on("close", lambda *_: closed.set())
        await closed.wait()
        try:
            await context.close()
        except Exception:
            pass
    shutil.rmtree(downloads, ignore_errors=True)
    return 0


def main():
    ap = argparse.ArgumentParser(description="Brand Report Tool with Get from Dutchie")
    ap.add_argument("--app", help="the tool page to open (default: the installed copy)")
    ap.add_argument("--data-dir", help="where the browser profile and sign-in are kept")
    ap.add_argument("--base", default=BASE, help="Dutchie backoffice address")
    ap.add_argument("--channel", help="chrome or msedge (default: try both)")
    ap.add_argument("--self-test", action="store_true", help="open, check the button is wired up, close")
    ap.add_argument("--log", action="store_true", help="write the step log to dutchie-helper.log in the data folder")
    ap.add_argument("--plain-on-failure", action="store_true", help="if the helper cannot start, open the tool the ordinary way")
    args = ap.parse_args()
    if args.log:                      # started from an icon there is no window to print to
        try:
            folder = pathlib.Path(args.data_dir) if args.data_dir else default_data_dir()
            folder.mkdir(parents=True, exist_ok=True)
            sys.stdout = sys.stderr = open(folder / "dutchie-helper.log", "w", encoding="utf-8", buffering=1)
        except OSError:
            pass
    if sys.stdout is None:            # pythonw without --log
        sys.stdout = sys.stderr = open(os.devnull, "w")
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    began = time.monotonic()
    try:
        code = asyncio.run(run(args))
    except Exception:
        log("The helper stopped:\n" + traceback.format_exc())
        code = 1
        # only when it never got going; a tool that was open for a while is not reopened
        if args.plain_on_failure and args.app and time.monotonic() - began < 20:
            open_plain(args.app)
    sys.exit(code)


if __name__ == "__main__":
    main()
