#!/usr/bin/env python
"""Build the app, test it, and send it to GitHub in one step, so every store computer
picks it up the next time it opens the Brand Report Tool.

    python publish.py "what changed"          build, test, commit, push
    python publish.py --check                 do everything except commit and push
    (--trailer="Some-Line: value" adds a line to the end of the commit note)

PUSHING TO main IS THE RELEASE. Installed launchers download app.html and version.txt
from the top of main and cannot be changed from here, so this script refuses unless:

  * the build succeeds and the three version spots agree            (build.py)
  * every check passes, in every time zone                          (tests/run_tests.py)
  * version.txt is HIGHER than the one on GitHub (or no computer would notice)
  * GitHub has nothing this folder lacks (nobody uploaded by hand in the meantime)
  * only the files named in SHIP below are being sent

It never sends anything else in this folder. Never put sales reports in this repo:
it is public. Real reports for testing live in the git-ignored test-data/ folder.

You can run it from any local branch: it pushes the finished commit to main.
"""
import pathlib, re, subprocess, sys

ROOT = pathlib.Path(__file__).resolve().parent
REMOTE, BRANCH = "origin", "main"
RAW = "https://raw.githubusercontent.com/madisonhypes/etc-brand-report/main"

# commits are signed with the GitHub account's private "noreply" address, never a personal email
AUTHOR = ["-c", "user.name=madisonhypes", "-c", "user.email=99423292+madisonhypes@users.noreply.github.com"]

# the only things that may go to GitHub
SHIP = [
    "app.html", "version.txt",                                   # what the store computers download
    "app.template.html", "build-assets/xlsx.full.min.js",        # the source
    "build.py", "publish.py", "make_installers.py", "tests/run_tests.py",
    "helper/dutchie_helper.py", "tests/run_dutchie_tests.py",
    "Emerald Triangle Brand Report.bat", "Set up Get from Dutchie.bat", "icon.ico",
    "mac/launcher", "mac/Info.plist", "mac/icon.icns", "mac/Set up Get from Dutchie.command",
    "old-launcher/Emerald Triangle Brand Report.vbs",
    "READ ME FIRST.txt", "READ ME - MAC.txt", "README.md", "CLAUDE.md",
    ".gitignore", ".gitattributes",
]
# belt and braces: these never go up, whatever the list says
NEVER = re.compile(r"(^|/)test-data/|\.(xlsx|xls|csv|zip)$", re.I)


def git(*args, check=True):
    r = subprocess.run(["git", *args], cwd=ROOT, text=True, capture_output=True, encoding="utf-8", errors="replace")
    if check and r.returncode:
        sys.exit("git %s failed:\n%s" % (" ".join(args), (r.stderr or r.stdout).strip()))
    return r


def vernum(v):
    try:
        a, b, c = (int(x) for x in v.strip().split("."))
        return a * 1_000_000 + b * 1_000 + c
    except Exception:
        return -1


def main():
    args = sys.argv[1:]
    check_only = "--check" in args
    msg = " ".join(a for a in args if not a.startswith("--")).strip()
    trailers = [a.split("=", 1)[1] for a in args if a.startswith("--trailer=")]
    if not check_only and not msg:
        sys.exit('Say what changed:   python publish.py "what changed"')

    # 1. build
    r = subprocess.run([sys.executable, str(ROOT / "build.py")], cwd=ROOT, text=True, capture_output=True)
    print((r.stdout + r.stderr).strip())
    if r.returncode:
        sys.exit("Build failed - nothing published.")
    version = (ROOT / "version.txt").read_text(encoding="utf-8").strip()

    # 2. what is on GitHub right now
    git("fetch", REMOTE, BRANCH)
    live = git("show", "%s/%s:version.txt" % (REMOTE, BRANCH), check=False).stdout.strip() or "0.0.0"
    behind = git("rev-list", "--count", "HEAD..%s/%s" % (REMOTE, BRANCH)).stdout.strip()
    if behind != "0":
        sys.exit("GitHub has %s change(s) this folder does not (someone uploaded by hand?). "
                 "Not published - sort that out first so nothing gets overwritten." % behind)
    ahead = git("rev-list", "--count", "%s/%s..HEAD" % (REMOTE, BRANCH)).stdout.strip() != "0"
    app_differs = git("diff", "--quiet", "%s/%s" % (REMOTE, BRANCH), "--", "app.html", check=False).returncode != 0
    if app_differs and vernum(version) <= vernum(live):
        sys.exit("version.txt says %s but GitHub already has %s. Raise the number in version.txt first, "
                 "or no computer will notice the update." % (version, live))

    # 3. every check must pass before anything is committed
    print("\nRunning the checks (a minute or two)...")
    t = subprocess.run([sys.executable, str(ROOT / "tests" / "run_tests.py")], cwd=ROOT, text=True,
                       capture_output=True, encoding="utf-8", errors="replace")
    tail = [l for l in (t.stdout or "").splitlines() if l.strip()]
    for line in tail:
        if line.lstrip().startswith(("FAIL", "skip")):
            print(line)
    print(tail[-2] if len(tail) > 1 else "")
    if t.returncode:
        print((t.stderr or "").strip()[-2000:])
        sys.exit("Checks failed - nothing published.")
    if any(l.strip().startswith("skip") for l in tail):
        print("NOTE: the real-report checks were skipped because test-data/ is missing those files on this computer.")
    d = subprocess.run([sys.executable, str(ROOT / "tests" / "run_dutchie_tests.py")], cwd=ROOT, text=True,
                       capture_output=True, encoding="utf-8", errors="replace")
    dtail = [l for l in (d.stdout or "").splitlines() if l.strip()]
    for line in dtail:
        if line.lstrip().startswith("FAIL"):
            print(line)
    print("Get from Dutchie: " + (dtail[-1] if dtail else "no output"))
    if d.returncode:
        print((d.stderr or "").strip()[-2000:])
        sys.exit("Get from Dutchie checks failed - nothing published.")

    # 4. stage only the allow-list
    paths = [p for p in SHIP if (ROOT / p).exists()]
    missing = [p for p in ("app.html", "version.txt", "app.template.html", "build.py") if p not in paths]
    if missing:
        sys.exit("missing: " + ", ".join(missing))
    git("reset", "-q")
    git("add", "--", *paths)
    git("update-index", "--chmod=+x", "mac/launcher", check=False)      # the Mac launcher must stay executable
    git("update-index", "--chmod=+x", "mac/Set up Get from Dutchie.command", check=False)
    staged = [l.strip().strip('"') for l in git("diff", "--cached", "--name-only").stdout.splitlines() if l.strip()]
    stray = [s for s in staged if s not in set(paths) or NEVER.search(s)]
    if stray:
        git("reset", "-q")
        sys.exit("Refusing: these are not on the publish list: " + ", ".join(stray))
    other = [l[3:] for l in git("status", "--porcelain").stdout.splitlines() if l[:2] in ("??", " M", " D")]
    if other:
        print("Left alone (not on the publish list): " + ", ".join(other))

    if not staged and not ahead:
        print("\nNothing has changed since v%s on GitHub - nothing to publish." % live)
        return

    size = (ROOT / "app.html").stat().st_size
    print("\nGitHub has v%s  ->  publishing v%s  (app.html %s bytes)" % (live, version, format(size, ",")))
    for s in staged:
        print("   " + s)
    if check_only:
        git("reset", "-q")
        print("\n--check: nothing was sent.")
        return

    # 5. commit + push
    if staged:
        git(*AUTHOR, "commit", "-q", "-m", "v%s: %s" % (version, msg), *[x for tr in trailers for x in ("-m", tr)])
    p = git("push", REMOTE, "HEAD:" + BRANCH, check=False)
    if p.returncode:
        err = (p.stderr or p.stdout).strip()
        print("\nThe update is saved here but could NOT be sent to GitHub:\n" + err)
        if "could not read Username" in err or "Authentication failed" in err or "terminal prompts disabled" in err:
            print("\nThis PC is not signed in to GitHub yet. Open a terminal and run this once,\n"
                  "then sign in as the repo owner in the window that pops up:\n\n"
                  '   git -C "%s" push origin HEAD:main\n' % ROOT)
        sys.exit(1)

    # 6. confirm it really landed
    git("fetch", REMOTE, BRANCH)
    now = git("show", "%s/%s:version.txt" % (REMOTE, BRANCH)).stdout.strip()
    same = git("rev-parse", "HEAD").stdout.strip() == git("rev-parse", "%s/%s" % (REMOTE, BRANCH)).stdout.strip()
    if not (now == version and same):
        sys.exit("Pushed, but GitHub shows v%s - check the repo." % now)
    # keep the local main in step when publishing from a work branch
    if git("rev-parse", "--abbrev-ref", "HEAD").stdout.strip() != BRANCH:
        git("branch", "-f", BRANCH, "HEAD", check=False)
    print("\nPublished. GitHub now has v%s." % now)
    print("Each computer switches to it the next time the program opens (the old launchers can lag up to 5 minutes).")
    print("Then run   python make_installers.py   if you want fresh install zips with this version inside.")


if __name__ == "__main__":
    main()
