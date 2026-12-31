"""python test/test_update.py   (offline)
A new version of the add-in: found, downloaded, checked, put in place, and taken back when it does not start. On made-up folders and a stand-in for GitHub."""
import asyncio
import hashlib
import http.server
import io
import json
import os
import shutil
import sys
import tempfile
import threading
import time
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(HERE / "server"))
import main
import update

TEMP = Path(tempfile.mkdtemp())
ROOT, GITHUB, bad = TEMP / "Thử nghiệm" / "Claude x Databricks", {}, []
SETUP = """param([switch]$Window)
$root = Split-Path $PSScriptRoot
[IO.File]::AppendAllText("$root\\home\\setups.txt", (Get-Content "$root\\server\\main.py") + ' ')
if (Test-Path "$root\\server\\slow.py") { Start-Sleep 4 }
if (Test-Path "$root\\server\\broken.py") { Write-Host '@error The packages could not be installed.'; exit 1 }
Write-Host "@done added $root"
"""


def check(what, got, want=True):
    if got != want:
        bad.append(f"{what}: {got!r}, not {want!r}"[:1500])


def project(version, xll="xll 1", **more):
    """The files of one version, as far as they matter here"""
    return {"server/main.py": version, "pane/app.js": version, "README.md": version, "Claude x Databricks.xll": xll, "addin/x64/Loader.dll": "dll", "setup/stop.ps1": "", "setup/install.ps1": SETUP,
            "setup/update.ps1": (HERE / "setup" / "update.ps1").read_text(encoding="utf-8")} | more


def release(files, tag="v9.1.0", **more):
    data = io.BytesIO()
    with zipfile.ZipFile(data, "w") as z:
        for name, text in files.items():
            z.writestr("Claude x Databricks/" + name, text)
    data = data.getvalue()
    GITHUB["/releases/latest/download/latest.json"] = json.dumps({"tag": tag, "date": "2027-01-05T08:00:00Z", "notes": "- New", "size": len(data), "sha256": hashlib.sha256(data).hexdigest()} | more).encode()
    GITHUB[f"/releases/download/{tag}/{update.ZIP}"] = data


def fresh(files):
    """A folder with this version installed"""
    shutil.rmtree(ROOT, ignore_errors=True)
    for name, text in (files | {"home/prefs.json": "mine", "server/old.py": "only in the old version"}).items():
        (ROOT / name).parent.mkdir(parents=True, exist_ok=True)
        (ROOT / name).write_text(text, encoding="utf-8")
    update.doing = {}


def files():
    return {p.relative_to(ROOT).as_posix(): p.read_text(encoding="utf-8") for p in ROOT.rglob("*") if p.is_file() and p.name != "update.log" and p.relative_to(ROOT).parts[0] not in ("home", ".update")}


def until(what, ok, seconds=40):
    end = time.time() + seconds
    while not ok():
        if time.time() > end:
            bad.append(f"{what}: not after {seconds} s, {update.state()}")
            return
        time.sleep(0.1)


class GitHub(http.server.BaseHTTPRequestHandler):
    def do_GET(self):
        body = GITHUB.get(self.path)
        self.send_response(200 if body else 404)
        self.end_headers()
        self.wfile.write(body or b"")

    def log_message(self, *a):
        pass


server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), GitHub)
threading.Thread(target=server.serve_forever, daemon=True).start()
update.REPO, update.ROOT, update.WORK, update.STATE = f"http://127.0.0.1:{server.server_port}", ROOT, ROOT / ".update", ROOT / ".update" / "state.json"
OLD, NEW = project("1"), project("2", **{"docs/new.md": "new"})

# is there a newer version?
update.check()
check("no release yet", update.latest, None)
release(NEW, tag="v" + update.VERSION)
update.check()
check("the same version", update.latest, None)
release(NEW)
update.check()
check("asked a moment ago", update.latest, None)
update.check(True)
check("a newer version", update.latest and update.latest["version"], "9.1.0")
check("2.10 is newer than 2.9", update.number("2.10.0") > update.number("2.9.3"))

# download and check
fresh(OLD)
new, excel = update.download()
check("the .xll is the same", excel, False)
check("downloaded files", (new / "server" / "main.py").read_text(), "2")
release(project("2", xll="xll 2"))
update.check(True)
check("the .xll is another one", update.download()[1])
release(NEW, sha256="0" * 64)
update.check(True)


async def upgrade(jobs=0, later=False):
    pane = type("Pane", (), {"jobs": jobs, "open": False, "running": {}, "sent": []})()

    async def send(**m):
        pane.sent.append(m)
    pane.send = send
    main.PANES.add(pane)
    await main.upgrade(later)
    main.PANES.discard(pane)
    return pane.sent[-1]
got = asyncio.run(upgrade())
check("a file that is not complete", (got["state"], got["error"], files()), ("failed", "The file from GitHub did not arrive complete.", files()))
update.clear()
check("after that", (update.state(), update.WORK.exists()), ({}, False))
check("while an auto table runs", asyncio.run(upgrade(1))["busy"].startswith("Claude or an auto table is still working"))
check("nobody asked for it, so nobody hears that it went wrong", asyncio.run(upgrade(later=True)).get("state"), None)

# Claude Code: once a day, unless its updates are switched off
runs, home, real = [], TEMP / "home", (main.Path.home, main.subprocess.run)
(home / ".local" / "bin").mkdir(parents=True)
(home / ".claude").mkdir()
os.environ.pop("DISABLE_AUTOUPDATER", None)
main.Path.home, main.subprocess.run = staticmethod(lambda: home), lambda args, **kw: runs.append(args[1:])
main.newest_claude()
check("without Claude Code", runs, [])
(home / ".local" / "bin" / "claude.exe").touch()
(home / ".claude" / "settings.json").write_text('{"env": {"DISABLE_AUTOUPDATER": "1"}}')
main.newest_claude()
check("updates of Claude Code are switched off", runs, [])
(home / ".claude" / "settings.json").unlink()
main.newest_claude()
main.newest_claude()
check("Claude Code, once a day", runs, [["update"]])
main.Path.home, main.subprocess.run = real

if sys.platform == "win32":  # update.ps1 itself
    def start(release_files):
        fresh(OLD)
        release(release_files)
        update.check(True)
        update.install(*update.download())
    ended = lambda: update.state().get("state") in ("done", "failed") and not update.works()

    start(NEW)
    until("new version", ended)
    check("new version", (update.state()["state"], files()), ("done", NEW))
    check("the settings stay", (ROOT / "home" / "prefs.json").read_text(), "mine")
    check("nothing is left behind", sorted(p.name for p in update.WORK.iterdir()), [update.ZIP, "state.json"])

    start(NEW | {"server/broken.py": ""})
    until("a version that does not start", ended)
    check("a version that does not start", (update.state()["state"], update.state()["error"], files()), ("failed", "The packages could not be installed.", OLD | {"server/old.py": "only in the old version"}))
    check("then the old one is set up again", (ROOT / "home" / "setups.txt").read_text().split(), ["2", "1"])
    check("the reason is in the log", "Going back to the old version" in update.view().get("log", ""))

    both = project("2", xll="xll 2")
    fresh(OLD)
    release(both)
    update.check(True)
    ready = update.download()
    with (ROOT / "Claude x Databricks.xll").open("rb"):  # as Excel does
        update.install(*ready)
        until("Excel is open", update.works)
        time.sleep(3)
        check("Excel is open", (update.state()["state"], files()), ("waiting", OLD | {"server/old.py": "only in the old version"}))
    until("Excel is closed", ended)
    check("Excel is closed", (update.state()["state"], files()), ("done", both))

    def by_itself():
        fresh(OLD)
        release(NEW)
        update.check(True)
        return asyncio.run(upgrade(later=True))
    by_itself()
    until("by itself, with Excel closed", ended)
    check("by itself, with Excel closed", files(), NEW)

    fresh(OLD)
    with (ROOT / "Claude x Databricks.xll").open("rb"):
        got = asyncio.run(upgrade(later=True))
        check("by itself, with Excel open", (got["state"], got["excel"], got["latest"]["version"]), ("waiting", False, "9.1.0"))
        until("it waits", update.works)
        check("it is not left over, it still works", update.resume(), False)
        check("Update now", asyncio.run(upgrade())["state"], "installing")
        update.doing = {}  # this assistant would have been stopped
        until("Update now, with Excel open", ended)
    check("Update now, with Excel open", (update.state()["state"], files()), ("done", NEW))

    # the computer is switched off while it installs: the next start of the assistant goes on with it
    for what, more, end in (("switched off halfway", {}, "done"), ("switched off halfway, and broken", {"server/broken.py": ""}, "failed")):
        started, popen = [], update.subprocess.Popen
        update.subprocess.Popen = lambda *a, **kw: started.append(popen(*a, **kw)) or started[-1]
        start(NEW | {"server/slow.py": ""} | more)
        update.subprocess.Popen = popen
        until(what, lambda: (ROOT / "server" / "slow.py").exists())
        time.sleep(1)
        popen(["taskkill", "/f", "/t", "/pid", str(started[0].pid)], stdout=-3, stderr=-3).wait()
        until(what, lambda: not update.works())
        check(what, update.saved()["state"], "installing")
        try:
            update.hold()
            check(what + ": this assistant leaves", False)
        except SystemExit:
            pass
        check(what + ", then installed", (update.state()["state"], files()), (end, NEW | {"server/slow.py": ""} if end == "done" else OLD | {"server/old.py": "only in the old version"}))
    update.hold()  # and nothing more to do

    fresh(OLD)
    release(NEW)
    update.check(True)
    update.run, real = lambda: None, update.run  # the computer is switched off before Excel is closed
    asyncio.run(upgrade(later=True))
    update.run, update.latest = real, None
    check("left over from yesterday", update.resume())
    asyncio.run(upgrade())
    update.doing = {}
    until("left over from yesterday", ended)
    check("left over from yesterday, installed", files(), NEW)
    release(both)
    update.check(True)

    fresh(OLD)
    ready = update.download()
    with (ROOT / "Claude x Databricks.xll").open("rb"):
        update.install(*ready)
        until("waiting", update.works)
        update.clear()
        until("cancelled", lambda: not update.works())
    check("cancelled", files(), OLD | {"server/old.py": "only in the old version"})
    update.WORK.mkdir(exist_ok=True)
    update.STATE.write_text('{"state": "waiting"}')
    reading = update.STATE.open("rb")
    threading.Timer(0.2, reading.close).start()
    update.clear()
    check("cancelled while update.ps1 reads the state", update.WORK.exists(), False)

server.shutdown()
shutil.rmtree(TEMP, ignore_errors=True)
print("\n".join(["FAIL", *bad]) if bad else "PASS")
sys.exit(bool(bad))
