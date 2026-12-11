#!/usr/bin/env python
"""Build the single-file app.html from app.template.html.

    python build.py                 build app.html next to this file
    python build.py --out FILE      build somewhere else (used by the tests)

What goes in:
  app.template.html              the page, the self-update code and the app code (edit this)
  build-assets/xlsx.full.min.js  the SheetJS spreadsheet library (npm "xlsx" 0.18.5,
                                 dist/xlsx.full.min.js), pasted in whole so the app works offline
  version.txt                    the ONE place the version number is typed

The version is stamped into both spots in the page (var VERSION in the self-update
block and the <span id="appver"> text), so the three places can never disagree.

Never edit app.html by hand: it is built. To release, use publish.py.
"""
import pathlib, re, sys

ROOT = pathlib.Path(__file__).resolve().parent
MIN_SIZE = 100_000          # the installed launchers refuse anything smaller


def read_version():
    v = (ROOT / "version.txt").read_text(encoding="utf-8").strip()
    if not re.fullmatch(r"\d+\.\d+\.\d+", v):
        sys.exit("build stopped - version.txt must hold only a number like 1.2.3 (found %r)" % v)
    return v


def build(version=None):
    """Return the finished page as bytes."""
    version = version or read_version()
    html = (ROOT / "app.template.html").read_bytes().decode("utf-8")
    lib = (ROOT / "build-assets" / "xlsx.full.min.js").read_bytes().decode("utf-8")

    if html.count('var VERSION = "__VERSION__"') != 1:
        sys.exit('build stopped - the template must have exactly one  var VERSION = "__VERSION__"')
    if html.count('<span id="appver">v__VERSION__</span>') != 1:
        sys.exit('build stopped - the template must have exactly one  <span id="appver">v__VERSION__</span>')
    if html.count("__SHEETJS__") != 1:
        sys.exit("build stopped - the template must have exactly one __SHEETJS__ marker")

    html = html.replace("__VERSION__", version)
    left = sorted(set(re.findall(r"__[A-Z][A-Z_]+__", html)) - {"__SHEETJS__"})
    if left:
        sys.exit("build stopped - placeholders never filled in: " + ", ".join(left))
    html = html.replace("__SHEETJS__", lib)

    data = html.encode("utf-8")
    check(data, version)
    return data


def check(data, version):
    """The promises every installed launcher relies on."""
    text = data.decode("utf-8")
    if len(data) <= MIN_SIZE:
        sys.exit("build stopped - app.html is %s bytes; launchers reject anything under %s" % (len(data), MIN_SIZE))
    if "</html>" not in text:
        sys.exit("build stopped - app.html does not contain </html>")
    if b"\r" in data:
        sys.exit("build stopped - app.html has Windows line endings; the source files must use plain LF")
    in_js = re.findall(r'var VERSION = "(\d+\.\d+\.\d+)"', text)
    in_page = re.findall(r'<span id="appver">v(\d+\.\d+\.\d+)</span>', text)
    if in_js != [version] or in_page != [version]:
        sys.exit("build stopped - version mismatch: version.txt %s, updater %s, page %s" % (version, in_js, in_page))


def main():
    args = sys.argv[1:]
    out = ROOT / "app.html"
    if "--out" in args:
        out = pathlib.Path(args[args.index("--out") + 1])
    version = read_version()
    data = build(version)
    out.write_bytes(data)
    print("Built %s  v%s  %s bytes" % (out.name, version, format(len(data), ",")))


if __name__ == "__main__":
    main()
