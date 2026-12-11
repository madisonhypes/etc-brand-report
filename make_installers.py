#!/usr/bin/env python
"""Make the two zips you hand to a NEW computer. Existing computers never need these:
they update themselves.

    python make_installers.py

Writes into dist/ (git-ignored):

  Emerald Triangle Brand Report (Windows).zip
      Emerald Triangle Brand Report/
          Emerald Triangle Brand Report.bat     the launcher (what staff click)
          app.html  version.txt  icon.ico  READ ME FIRST.txt
          dutchie_helper.py                     the Dutchie helper (used only on a computer set up for it)
          Set up Get from Dutchie.bat           optional one-time setup for Get from Dutchie

  Emerald Triangle Brand Report (Mac).zip
      Emerald Triangle Brand Report (Mac)/
          Emerald Triangle Brand Report.app     built from mac/ + the current app.html
                                                (+ the Dutchie helper, used only on a Mac set up for it)
          Set up Get from Dutchie.command       optional one-time setup for Get from Dutchie
          READ ME - MAC.txt

The Mac launcher is stored in the zip marked as executable; without that the app
will not open. The zip is re-read afterwards to prove the mark is there.
"""
import pathlib, sys, time, zipfile

ROOT = pathlib.Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
import build as builder      # noqa: E402

DIST = ROOT / "dist"
NAME = "Emerald Triangle Brand Report"


def add(z, arcname, data, mode=0o644):
    info = zipfile.ZipInfo(arcname, date_time=time.localtime()[:6])
    info.create_system = 3                       # "made on Unix", so the permission bits are honoured on a Mac
    info.external_attr = (0o100000 | mode) << 16
    info.compress_type = zipfile.ZIP_DEFLATED
    z.writestr(info, data)


def add_dir(z, arcname):
    info = zipfile.ZipInfo(arcname.rstrip("/") + "/", date_time=time.localtime()[:6])
    info.create_system = 3
    info.external_attr = ((0o040000 | 0o755) << 16) | 0x10
    z.writestr(info, b"")


def main():
    version = builder.read_version()
    app = builder.build(version)                 # always a fresh build, never a stale app.html
    DIST.mkdir(exist_ok=True)

    def need(rel):
        p = ROOT / rel
        if not p.exists():
            sys.exit("missing: " + rel)
        return p.read_bytes()

    # ── Windows ──
    win = DIST / (NAME + " (Windows).zip")
    with zipfile.ZipFile(win, "w") as z:
        top = NAME + "/"
        add_dir(z, top)
        add(z, top + NAME + ".bat", need(NAME + ".bat"))
        add(z, top + "app.html", app)
        add(z, top + "version.txt", version.encode("ascii"))
        add(z, top + "icon.ico", need("icon.ico"))
        add(z, top + "READ ME FIRST.txt", need("READ ME FIRST.txt"))
        add(z, top + "dutchie_helper.py", need("helper/dutchie_helper.py"))
        add(z, top + "Set up Get from Dutchie.bat", need("Set up Get from Dutchie.bat"))

    # ── Mac ──
    mac = DIST / (NAME + " (Mac).zip")
    launcher = need("mac/launcher")
    if b"\r" in launcher or not launcher.startswith(b"#!/bin/bash"):
        sys.exit("mac/launcher is damaged (it must start with #!/bin/bash and have no Windows line endings)")
    setup = need("mac/Set up Get from Dutchie.command")
    if b"\r" in setup or not setup.startswith(b"#!/bin/bash"):
        sys.exit("mac/Set up Get from Dutchie.command is damaged (it must start with #!/bin/bash and have no Windows line endings)")
    helper = need("helper/dutchie_helper.py")
    if b"\r" in helper:
        sys.exit("helper/dutchie_helper.py has Windows line endings")
    plist = need("mac/Info.plist").decode("utf-8")
    if plist.count("__VERSION__") != 2:
        sys.exit("mac/Info.plist must hold __VERSION__ twice")
    with zipfile.ZipFile(mac, "w") as z:
        top = NAME + " (Mac)/"
        appdir = top + NAME + ".app/"
        for d in (top, appdir, appdir + "Contents/", appdir + "Contents/MacOS/", appdir + "Contents/Resources/"):
            add_dir(z, d)
        add(z, appdir + "Contents/Info.plist", plist.replace("__VERSION__", version).encode("utf-8"))
        add(z, appdir + "Contents/MacOS/launcher", launcher, mode=0o755)
        add(z, appdir + "Contents/Resources/app.html", app)
        add(z, appdir + "Contents/Resources/version.txt", version.encode("ascii"))
        add(z, appdir + "Contents/Resources/icon.icns", need("mac/icon.icns"))
        add(z, appdir + "Contents/Resources/dutchie_helper.py", helper)
        add(z, top + "Set up Get from Dutchie.command", setup, mode=0o755)
        add(z, top + "READ ME - MAC.txt", need("READ ME - MAC.txt"))

    # ── prove what was made ──
    with zipfile.ZipFile(mac) as z:
        for inside in (NAME + ".app/Contents/MacOS/launcher", "Set up Get from Dutchie.command"):
            info = z.getinfo(NAME + " (Mac)/" + inside)
            if not (info.external_attr >> 16) & 0o111:
                sys.exit("%s lost its executable mark in the Mac zip - do not hand this zip out" % inside)
        if z.read(NAME + " (Mac)/" + NAME + ".app/Contents/Resources/app.html") != app:
            sys.exit("the Mac zip holds the wrong app.html")
    with zipfile.ZipFile(win) as z:
        if z.read(NAME + "/app.html") != app:
            sys.exit("the Windows zip holds the wrong app.html")

    for p in (win, mac):
        print("Made dist/%s   v%s   %s bytes" % (p.name, version, format(p.stat().st_size, ",")))


if __name__ == "__main__":
    main()
