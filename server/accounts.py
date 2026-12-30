"""The Claude accounts of the user, such as work and personal, or two plans on one email. The one in use answers in every chat of this add-in.

Claude Code keeps one sign-in per settings folder (CLAUDE_CONFIG_DIR). "main" is the folder that the terminal and VS Code use too. Each other
account has a folder of its own in PLACE, with links to the chats, task lists, skills and plugins of the main one: so a chat goes on in another
account, and each has the same skills. Claude Code itself signs in, keeps the sign-in and ends it: nothing in here reads one.
Only modules of Python itself: setup/uninstall.ps1 runs this file, to sign out and remove what it has made."""
import contextlib
import datetime
import json
import os
import secrets
import shutil
import subprocess
import threading
import time
from pathlib import Path

MAIN = Path(os.environ.get("CLAUDE_CONFIG_DIR") or Path.home() / ".claude")
PLACE = Path.home() / ".claude-x-databricks"  # not in the folder of the add-in, which can be shared or in OneDrive
SHARED = ("projects", "tasks", "skills", "plugins", "agents", "commands", "rules")
# Claude Code takes these before the sign-in of its folder, so an added account does without them
OTHER_SIGN_INS = ("ANTHROPIC_API_KEY", "ANTHROPIC_AUTH_TOKEN", "CLAUDE_CODE_OAUTH_TOKEN", "CLAUDE_CODE_USE_BEDROCK", "CLAUDE_CODE_USE_VERTEX", "CLAUDE_CODE_USE_FOUNDRY")
LIMITS = {"five_hour": "5-hour limit", "seven_day": "Weekly limit", "seven_day_opus": "Weekly limit, Opus", "seven_day_sonnet": "Weekly limit, Sonnet"}

lock = threading.RLock()  # of the list
used = {}  # how much of each account is used: id -> {"at": when it was asked, "limits": {kind: {name, percent, resets}}}


def claude_path():
    local = Path.home() / ".local" / "bin" / "claude.exe"
    return str(local) if local.exists() else shutil.which("claude")


# ---------- the list ----------

def load():
    """{"use": id, "accounts": [{id, email, org, org_id, plan, out}]}, always with the main one"""
    try:
        state = json.loads((PLACE / "accounts.json").read_text(encoding="utf-8"))
        assert any(a["id"] == state["use"] for a in state["accounts"]) and state["accounts"][0]["id"] == "main"
        return state
    except (OSError, ValueError, KeyError, IndexError, AssertionError):
        return {"use": "main", "accounts": [{"id": "main"}]}


def save(state):
    PLACE.mkdir(exist_ok=True)
    fresh = PLACE / "accounts.new"
    fresh.write_text(json.dumps(state, ensure_ascii=False, indent=1), encoding="utf-8")
    fresh.replace(PLACE / "accounts.json")


def in_use():
    return load()["use"]


def listed(account):
    return any(a["id"] == account for a in load()["accounts"])


def use(account):
    with lock:
        if listed(account):
            save(load() | {"use": account})


def keep(account, said):
    """What `claude auth status` says about it goes into the list. True: it is signed in. Of one that is signed out the list still knows who it was."""
    with lock:
        state, on = load(), bool(said.get("loggedIn"))
        a = next((a for a in state["accounts"] if a["id"] == account), None)
        if not a and not on:
            return False
        if not a:
            a = {"id": account}
            state["accounts"].append(a)
        before = dict(a)
        a["out"] = not on
        if on:
            a |= {"email": said.get("email"), "org": said.get("orgName"), "org_id": said.get("orgId"), "plan": said.get("subscriptionType")}
        if a != before:
            save(state)
        return on


def name(a):
    """Such as "Team plan, Example Co" or "Pro plan, personal". """
    if not a.get("email"):
        return "Claude account" if a.get("out", True) else "API key or company service"
    if not a.get("plan"):
        return f"Console account, {a.get('org') or 'personal'}"
    return f"{a['plan'].capitalize()} plan, {'personal' if a['plan'] in ('free', 'pro', 'max') or not a.get('org') else a['org']}"


def view():
    """For the page. The main one is only there when it was ever signed in, or while it is in use."""
    state = load()
    there = [a for a in state["accounts"] if a["id"] == state["use"] or a.get("email") or a.get("out") is False]
    out = []
    for a in there:
        full, short = name(a), name(a).split(",")[0]
        if sum(name(b).split(",")[0] == short for b in there) > 1:  # two Pro plans, or two teams
            short = full if sum(name(b) == full for b in there) == 1 else a.get("email") or full
        out.append({"id": a["id"], "name": full, "short": short, "email": a.get("email"), "use": a["id"] == state["use"], "main": a["id"] == "main",
                    "out": bool(a.get("out")), "limits": [{"kind": k, **v} for k, v in used.get(a["id"], {}).get("limits", {}).items()]})
    return out


# ---------- a folder for each ----------

def env(account=None):
    """What Claude Code needs to know to run with this account, or with the one in use.
    The last one: the user has chosen the account, so a chat that began with another one goes on without a question."""
    account = account or in_use()
    own = {} if account == "main" else dict.fromkeys(OTHER_SIGN_INS, "") | {"CLAUDE_CONFIG_DIR": str(PLACE / account)}
    return own | {"CLAUDE_CODE_DISABLE_ACCOUNT_DIALOG": "1"}


def link(place, target):
    """A link to a folder: on Windows a junction, which needs no rights of an administrator."""
    if os.name == "nt":
        import _winapi
        _winapi.CreateJunction(str(target), str(place))
    else:
        os.symlink(target, place)


def unlink(place):
    """Take the link away and nothing behind it: neither of these two can remove a folder with something in it."""
    try:
        os.rmdir(place)
    except OSError:
        os.unlink(place)


def same(place, target):
    try:
        return os.path.samefile(place, target)
    except OSError:
        return False


def put(file, content):
    """Not when it is there already: a Claude Code that runs reads its settings again after every change."""
    if not file.exists() or file.read_bytes() != content:
        file.write_bytes(content)


def prepare(account):
    """Before every start of Claude Code in the folder of this account: the same chats, skills and settings as the main one.
    The settings are what keeps old chats: without the number of days that the user has set there, Claude Code would clear the shared ones after 30."""
    if account == "main":
        return
    folder = PLACE / account
    for part in SHARED:
        place, target = folder / part, MAIN / part
        target.mkdir(parents=True, exist_ok=True)
        if not same(place, target):
            if os.path.lexists(place):
                unlink(place)
            link(place, target)
            if not same(place, target):
                unlink(place)
                raise OSError("Another account cannot be used here: Claude Code keeps its chats on a network drive.")
    try:
        settings = (MAIN / "settings.json").read_bytes()
    except FileNotFoundError:
        settings = b"{}"
    with contextlib.suppress(ValueError, AttributeError):  # one with a mistake in it stays as it is: Claude Code treats both the same
        s = json.loads(settings.decode("utf-8-sig"))
        s.pop("apiKeyHelper", None)
        if isinstance(s.get("env"), dict):
            s["env"] = {k: v for k, v in s["env"].items() if k not in OTHER_SIGN_INS}
        settings = json.dumps(s, ensure_ascii=False, indent=2).encode()
    put(folder / "settings.json", settings)
    if MAIN == Path.home() / ".claude":
        put(folder / "CLAUDE.md", b"@~/.claude/CLAUDE.md\n")  # as the documentation of Claude Code says
    elif (MAIN / "CLAUDE.md").exists():
        put(folder / "CLAUDE.md", (MAIN / "CLAUDE.md").read_bytes())


def new(work):
    """The folder of an account that is not signed in yet: it comes into the list with keep().
    What the user has already answered in the main one (colours, and that the folder `work` is trusted) is not asked again."""
    account = secrets.token_hex(4)
    folder = PLACE / account
    folder.mkdir(parents=True)
    answered = {}
    with contextlib.suppress(OSError, ValueError, AttributeError):
        own = MAIN / ".claude.json" if "CLAUDE_CONFIG_DIR" in os.environ else Path.home() / ".claude.json"
        there = json.loads(own.read_text(encoding="utf-8"))
        answered = {k: there[k] for k in ("hasCompletedOnboarding", "lastOnboardingVersion", "theme") if k in there}
        answered["projects"] = {k: {"hasTrustDialogAccepted": True} for k, v in there.get("projects", {}).items()
                                if k in (str(work), work.as_posix()) and v.get("hasTrustDialogAccepted")}
    (folder / ".claude.json").write_text(json.dumps(answered), encoding="utf-8")
    prepare(account)
    return account


def delete(account):
    """The folder of an added account goes. First the links, so nothing behind them can be touched."""
    folder = PLACE / account
    for part in SHARED:
        if os.path.lexists(folder / part):
            unlink(folder / part)
    shutil.rmtree(folder)


def tidy():
    """What is left of a sign-in that was never finished"""
    known = {a["id"] for a in load()["accounts"]}
    for f in PLACE.glob("*"):
        if f.is_dir() and f.name not in known:
            with contextlib.suppress(OSError):
                delete(f.name)


# ---------- signing in and out ----------

def ask(exe, account):
    """Is it signed in, and who is it? Takes some seconds."""
    said = subprocess.run([exe, "auth", "status"], env=os.environ | env(account), stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                          stderr=subprocess.DEVNULL, text=True, encoding="utf-8", timeout=60).stdout
    try:
        return keep(account, json.loads(said))
    except ValueError:
        return keep(account, {})


def sign_out(exe, account):
    subprocess.run([exe, "auth", "logout"], env=os.environ | env(account), stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                   stderr=subprocess.DEVNULL, timeout=60)
    used.pop(account, None)
    if ask(exe, account):
        raise OSError("Claude Code did not sign out. Try again.")
    after(account)


def after(account):
    """This one is signed out: go on with another one that is signed in."""
    with lock:
        state = load()
        if state["use"] == account and (other := next((a["id"] for a in state["accounts"] if a["id"] != account and a.get("out") is False), None)):
            save(state | {"use": other})


def remove(exe, account):
    """Sign out and take it from the list. The main folder itself stays: it belongs to Claude Code."""
    sign_out(exe, account)
    with lock:
        state = load()
        if account == "main":
            state["accounts"][0] = {"id": "main", "out": True}
        else:
            with contextlib.suppress(OSError):  # a program still has a file open: tidy() gets it at the next start
                delete(account)
            state["accounts"] = [a for a in state["accounts"] if a["id"] != account]
            if state["use"] == account:  # the last one that was signed in
                state["use"] = "main"
        save(state)


def signed_in(exe, account):
    """A sign-in in the browser has worked. Gives the account it was: the user can have chosen one that is in the list already."""
    if not ask(exe, account):
        raise OSError("Claude Code did not keep the sign-in. Try again.")
    state = load()
    me = next(a for a in state["accounts"] if a["id"] == account)
    twin = next((a for a in state["accounts"] if a["id"] != account and a.get("email") and (a["email"], a.get("org_id")) == (me["email"], me["org_id"])), None)
    if not twin:
        return account
    stays, goes = (me, twin) if account == "main" or twin.get("out") else (twin, me)
    if state["use"] == goes["id"]:
        use(stays["id"])
    remove(exe, goes["id"])
    return stays["id"]


# ---------- how much is used ----------

def percent(v):
    return max(0, min(100, round(v)))


def old(account, seconds):
    return time.time() - used.get(account, {}).get("at", 0) > seconds


def told(account, said):
    """The answer of Claude Code to `get_usage`. It can change without notice, so what is not there is left out."""
    limits, there = {}, said.get("rate_limits") or {}
    rows = [(k, n, there.get(k)) for k, n in LIMITS.items()]
    rows += [(f"model {m.get('display_name')}", f"Weekly limit, {m.get('display_name')}", m) for m in there.get("model_scoped") or []]
    if (there.get("extra_usage") or {}).get("is_enabled"):
        rows.append(("extra", "Usage credits", there["extra_usage"]))
    for kind, title, v in rows:
        if v and v.get("utilization") is not None and title not in [x["name"] for x in limits.values()]:
            at = v.get("resets_at")
            limits[kind] = {"name": title, "percent": percent(v["utilization"]), "resets": at and datetime.datetime.fromisoformat(at).timestamp()}
    used[account] = {"at": time.time(), "limits": limits or used.get(account, {}).get("limits", {})}


def heard(account, info):
    """What comes with an answer of Claude, without asking for it: how full the limits are. True: something changed."""
    mine = used.setdefault(account, {"at": 0, "limits": {}})["limits"]
    before = json.dumps(mine)
    rows = {k: (v.get("utilization"), v.get("resetsAt")) for k, v in (info.get("unifiedWindows") or {}).items()}
    kind = info.get("rateLimitType")
    if info.get("status") == "rejected":
        rows[kind] = 1, info.get("resetsAt")
    elif info.get("utilization") is not None:
        rows.setdefault(kind, (info["utilization"], info.get("resetsAt")))
    for k, (v, resets) in rows.items():
        if k in LIMITS and v is not None:
            mine[k] = {"name": LIMITS[k], "percent": percent(v * 100), "resets": resets}
    return json.dumps(mine) != before


if __name__ == "__main__":
    for a in load()["accounts"][1:]:
        try:
            remove(claude_path() or "claude", a["id"])
            print(f"  Signed out: {name(a)}, {a.get('email')}")
        except (OSError, subprocess.TimeoutExpired):  # Claude Code is gone, for example
            with contextlib.suppress(OSError):
                delete(a["id"])
    tidy()
    (PLACE / "accounts.json").unlink(missing_ok=True)
    with contextlib.suppress(OSError):  # not empty: a folder that is still open somewhere
        PLACE.rmdir()
