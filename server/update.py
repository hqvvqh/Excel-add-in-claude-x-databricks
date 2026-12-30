"""New versions of the add-in. They come from the releases on GitHub, where .github/workflows/release.yml puts the ZIP file and latest.json.

The assistant looks for a newer version, downloads it into .update and checks it. Then setup/update.ps1 of the new version puts it
in place: the assistant cannot replace itself. .update/state.json says how far that is, also to the assistant that starts afterwards.
Only modules of Python itself in here: main.py needs hold() before the packages are loaded."""
import contextlib
import ctypes
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import time
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

VERSION = "2.10.0"
REPO = "https://github.com/hqvvqh/Excel-add-in-claude-x-databricks"
ZIP = "Claude-x-Databricks.zip"
ROOT = Path(__file__).resolve().parents[1]
WORK = ROOT / ".update"
STATE = WORK / "state.json"
EVERY = 12 * 3600
MUTEX = "Claude x Databricks update"  # update.ps1 holds it while it runs

latest = None  # the newer version on GitHub: version, tag, date, notes, size, sha256
asked = 0      # when GitHub gave an answer
doing = {}     # what this assistant does itself: {"state": "downloading", ...}, or {"state": "failed", ...} when that went wrong


def number(version):
    if not re.fullmatch(r"\d+(\.\d+){1,3}", version):
        raise ValueError(f"Not a version: {version}")
    return [int(n) for n in version.split(".")]


def fetch(path):
    return urllib.request.urlopen(urllib.request.Request(f"{REPO}/releases/{path}", headers={"User-Agent": "Claude-x-Databricks"}), timeout=20)


def check(again=False):
    """Is there a newer version? GitHub is asked at most twice a day, unless the user wants to know it now."""
    global latest, asked
    if not again and time.time() - asked < EVERY:
        return
    try:
        with fetch("latest/download/latest.json") as r:
            found = json.load(r)
    except urllib.error.HTTPError as e:
        if e.code != 404:
            raise
        latest = None  # no release yet, or GitHub is still making its files
        return
    found["version"] = found["tag"].removeprefix("v")
    latest = found if number(found["version"]) > number(VERSION) else None
    asked = time.time()


def works():
    """Is update.ps1 running?"""
    handle = sys.platform == "win32" and ctypes.windll.kernel32.OpenMutexW(0x100000, False, MUTEX)
    if handle:
        ctypes.windll.kernel32.CloseHandle(handle)
    return bool(handle)


def saved():
    for _ in range(4):
        with contextlib.suppress(OSError, ValueError):
            return json.loads(STATE.read_text(encoding="utf-8"))
        if not WORK.exists():
            break
        time.sleep(0.03)  # update.ps1 is writing it at this moment
    return {}


def state():
    """downloading, waiting (until Excel is closed), installing, done or failed. Empty when there is no update going on."""
    now = doing or saved()
    if now is not doing and now.get("state") == "installing" and time.time() - STATE.stat().st_mtime > 20 and not works():
        return now | {"state": "failed", "error": f"It was interrupted. Close Excel and double-click Install in the folder {ROOT}."}
    return now


def view():
    """What the pane has to know."""
    now = state()
    out = {"version": VERSION, "clone": (ROOT / ".git").exists()} | now | {"latest": latest and {k: latest[k] for k in ("version", "date", "notes", "size")}}
    if now.get("state") == "failed":
        try:
            out["log"] = (ROOT / "update.log").read_text(encoding="utf-8", errors="replace")[-4000:]
        except OSError:
            pass
    return out


def download(later=False):
    """Get the new version and check it. Returns its folder, and whether the part that Excel holds (the .xll) is another one too."""
    global doing
    now = {"state": "downloading", "to": latest["version"], "got": 0}
    doing = {} if later else now  # one that nobody asked for shows nothing
    shutil.rmtree(WORK, ignore_errors=True)
    WORK.mkdir()
    sha = hashlib.sha256()
    with fetch(f"download/{latest['tag']}/{ZIP}") as r, (WORK / ZIP).open("wb") as f:
        while part := r.read(1 << 17):
            f.write(part)
            sha.update(part)
            now["got"] += len(part)
    if sha.hexdigest() != latest["sha256"]:
        raise RuntimeError("The file from GitHub did not arrive complete.")
    with zipfile.ZipFile(WORK / ZIP) as z:
        z.extractall(WORK / "new")
    new = next((WORK / "new").iterdir())
    held = [f for f in [*new.glob("*.xll"), *(new / "addin").rglob("*")] if f.is_file()]
    return new, any(not (mine := ROOT / f.relative_to(new)).exists() or mine.read_bytes() != f.read_bytes() for f in held)


def install(new, excel, later=False):
    """Now, or when Excel is closed: later, or because Excel holds a file that is replaced too."""
    global doing
    STATE.write_text(json.dumps({"state": "waiting" if excel or later else "installing", "to": latest["version"], "excel": excel, "latest": latest}), encoding="utf-8")
    doing = {}
    run()


def hurry():
    """The user does not want to wait until Excel is closed."""
    global doing
    (WORK / "now").touch()
    doing = {"state": "installing", "to": state()["to"]}
    if not works():
        run()


def run():
    script = next((WORK / "new").glob("*/setup/update.ps1"), ROOT / "setup" / "update.ps1")  # the one of the new version, also when it is in place already
    subprocess.Popen(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script), "-Root", str(ROOT)], cwd=Path.home(),
                     stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))


def failed(error):
    global doing
    if isinstance(error, urllib.error.URLError):
        error = "The computer could not get the file from GitHub. Check the internet connection, or ask your IT whether github.com is blocked."
    doing = {"state": "failed", "error": str(error)[:400]}
    (ROOT / "update.log").unlink(missing_ok=True)  # it is about an earlier update


def clear():
    """The user has seen how it ended, or does not want the update that waits for Excel: without the state, update.ps1 stops."""
    global doing
    if state().get("state") in ("waiting", "done", "failed"):
        doing = {}
        for _ in range(20):
            with contextlib.suppress(PermissionError):  # update.ps1 is reading it at this moment
                STATE.unlink(missing_ok=True)
                break
            time.sleep(0.05)
        shutil.rmtree(WORK, ignore_errors=True)


def resume():
    """An update still waits for Excel to close, but the computer was switched off in between. True: it can be installed right now, before the work begins."""
    global latest
    now = state()
    if now.get("state") != "waiting" or works():
        return False
    latest = now["latest"]
    if now["excel"]:
        run()
    return not now["excel"]


def hold():
    """Excel can start the assistant while its files are being replaced. Then this one waits, and leaves: the update starts a new one.
    Or the computer was switched off in the middle, for example right after Excel was closed: then the update goes on first."""
    if os.environ.pop("CLAUDE_X_DATABRICKS_UPDATE", None) or saved().get("state") != "installing":
        return
    (WORK / "hold").mkdir(exist_ok=True)
    for pid in (os.getpid(), os.getppid()):  # pythonw.exe of .venv is two programs. Excel waits for them, so stop.ps1 leaves them alone
        (WORK / "hold" / str(pid)).touch()
    if not works():
        run()
        for _ in range(60):
            if works():
                break
            time.sleep(0.25)
    if works():
        while works():
            time.sleep(0.3)
        sys.exit()
