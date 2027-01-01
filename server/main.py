"""Local server behind the task pane of Claude x Databricks.

Serves the pane on http://localhost:PORT, for this computer only, and runs one Claude Code session per open pane.
Excel is only touched by the pane (through the .xll, see addin/): tools here send an operation over the
websocket and wait for the pane's answer.
"""
import asyncio
import base64
import contextlib
import functools
import getpass
import itertools
import json
import os
import re
import secrets
import shutil
import socket as net
import subprocess
import sys
import threading
import time
import uuid
import warnings
from pathlib import Path

if os.environ.get("CLAUDECODE"):  # started from inside a Claude Code session: do not inherit it
    for k in [k for k in os.environ if k.startswith(("CLAUDE", "ANTHROPIC"))]:
        del os.environ[k]

import update

if __name__ == "__main__":
    update.hold()

import uvicorn
from claude_agent_sdk import (
    AssistantMessage, ClaudeAgentOptions, ClaudeSDKClient, HookMatcher, PermissionResultAllow,
    PermissionResultDeny, ResultMessage, SystemMessage, TextBlock, ToolAnnotations, ToolResultBlock,
    ToolUseBlock, UserMessage, create_sdk_mcp_server, get_session_messages, list_sessions, tool)
from claude_agent_sdk._internal import sessions
from claude_agent_sdk.types import RateLimitEvent, StreamEvent
from fastapi import FastAPI, Request, WebSocket, WebSocketDisconnect
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from mcp.server.streamable_http_manager import StreamableHTTPSessionManager

import accounts
import background
import computer
import connection
import db
import edits
import prefs
import tasks
from accounts import claude_path
from explain import explain

ROOT = Path(__file__).resolve().parents[1]
PANE = ROOT / "pane"
HOME = ROOT / "home"  # working folder of the Claude sessions, so their history stays separate
HOME.mkdir(exist_ok=True)
TEAM = connection.TEAM  # a folder that a team shares: its plugins and its notes about the data are used too
PLUGINS = [f.parents[1] for f in TEAM.glob("plugins/*/.claude-plugin/plugin.json")] if TEAM else []
USER_SKILLS = Path.home() / ".claude" / "skills"
PORT = 47831
TOKEN = secrets.token_urlsafe(24)
PREVIEW_ROWS = 50
STOPPED = "Stopped by the user"
CHUNK = 4000
GO_ON = "<go_on>\nThe user's account reached its usage limit before you were done. They have switched to another account. Go on from where you stopped, in the language of this chat.\n</go_on>"

# Built-in tools of a chat. Reading skills is free; everything else here asks the user first (see Pane.gate)
TOOLS = ["Skill", "Read", "Glob", "Grep", "AskUserQuestion", "Bash", "PowerShell", "Write", "Edit", "WebSearch", "WebFetch", "TaskStop", *tasks.TOOLS]
LATER = "The user wants to see a plan before anything changes. Look at what you need, then call show_plan. This works after they have said yes."
SHEETS = "mcp__xl__excel_copy_sheets"  # the one tool for the workbook that can also open a file, see Pane.source
WORKBOOKS = {".xlsx", ".xlsm", ".xlsb", ".xls", ".xltx", ".xltm", ".csv"}
CHANGES = {"Bash", "PowerShell", "Write", "Edit"}  # those that can change something
ATTACHED = HOME / "attachments"  # what the user put in a chat: one folder per file
READ_ROOTS = [ATTACHED, *(p / "skills" for p in PLUGINS), *([TEAM / "claude-databricks" / "_kb"] if TEAM else []), USER_SKILLS, Path.home() / ".claude" / "plugins"]
# Never opened or changed from a chat, whatever the user or a rule allows: sign-ins, and what controls this add-in
SECRET = re.compile(r"databricks\.(?:bin|new)|databrickscfg|token_cache|remote-mcp|\.credentials|(?:^|[\\/\s\"'=])\.env\b|\bid_(?:rsa|ed25519)|\.ssh\b|(?:cookies?|session)\.(?:bin|dat|json|sqlite)", re.I)
PROTECTED = [prefs.FILE, accounts.PLACE, Path.home() / ".claude" / "settings.json", Path.home() / ".claude" / "settings.local.json", Path.home() / ".claude.json"]
PLUGINS_OFF = {"tokeneconomizer@tokeneconomizer": False}  # of the user's own plugins, the ones that get in the way of these chats
# Skills that need another app (browser pane, phone) and cannot work here
HIDDEN_SKILLS = {"android-widget-builder", "iphone-widget-builder", "built-in-browser", "chrome-browser", "computer-use", "setup-claude", "tokens"}
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
NEW_CONSOLE = getattr(subprocess, "CREATE_NEW_CONSOLE", 0)

# The Agent SDK starts Claude Code without NO_WINDOW. This server has no console, so Windows would open a terminal for it.
# Never with a lower priority than normal: on a busy computer its commands then hardly run, and a short script takes minutes
popen_init = subprocess.Popen.__init__


def quiet_init(self, *args, creationflags=0, **kw):
    popen_init(self, *args, creationflags=creationflags or NO_WINDOW, **kw)


subprocess.Popen.__init__ = quiet_init


def start_aside(loop, windows_utils):
    """Windows can need 5 seconds and more to start Claude Code, because security software reads the whole program first. asyncio waits
    for that on the thread that serves every pane, so it is started on another one, and asyncio goes on with what is there then."""
    popen, usual = windows_utils.Popen, loop._make_subprocess_transport

    async def make(self, protocol, args, shell, stdin, stdout, stderr, bufsize, extra=None, **kw):
        job = asyncio.ensure_future(asyncio.to_thread(popen, args, shell=shell, stdin=stdin, stdout=stdout, stderr=stderr, bufsize=bufsize, **kw))
        try:
            there = await asyncio.shield(job)
        except asyncio.CancelledError:  # the pane was closed
            job.add_done_callback(lambda j: j.exception() or j.result().kill())
            raise
        return await usual(self, protocol, args, shell, stdin, stdout, stderr, bufsize, extra, there=there, **kw)
    windows_utils.Popen = lambda *args, there=None, **kw: there or popen(*args, **kw)
    loop._make_subprocess_transport = make


if sys.platform == "win32":
    start_aside(asyncio.ProactorEventLoop, asyncio.windows_utils)

# Every tool is checked in gate(); the callback is only for questions, so this warning does not apply
warnings.filterwarnings("ignore", message="can_use_tool will not be invoked")

app = FastAPI(docs_url=None, redoc_url=None, openapi_url=None)
warehouse = db.Databricks()
PANES = set()    # one per Excel window
OTHER_WAIT = 30  # seconds to wait for cells of another workbook
OTHER_CELLS = 300_000  # of another workbook in one comparison
USED_AGE = 300   # seconds before Claude is asked again how much of an account is used: it answers only so many of these questions
CODE = "CLAUDE_CODE_EXPERIMENTAL_CODE_MODE"  # only counts in the settings that Claude Code is started with, not in its environment
WEB = "mcp__claude-in-chrome__"  # the tools of the extension Claude in Chrome
WEB_LOOKS = {"tabs_context_mcp", "tabs_create_mcp", "tabs_close_mcp", "list_connected_browsers", "navigate", "read_page", "get_page_text", "find"}
NEXT_WAIT = 20   # and for the answer to a message that Claude Code kept until the one before it was complete
CLOSING = set()  # Claude Code processes on their way out
BEHIND = set()   # what goes on when the pane that asked for it is closed
WATCH, watching = computer.Watch(), None


# ---------- Claude Code on this machine ----------

signed_in = None
status_lock = threading.Lock()


def claude_status():
    """The check takes 5-9 seconds, so it starts with the server and a good answer is kept. It is about the account in use."""
    global signed_in
    with status_lock:
        mine = accounts.in_use()
        if signed_in and signed_in["account"] == mine:
            return signed_in
        exe = claude_path()
        if not exe:
            return {"installed": False, "loggedIn": False}
        version, auth = [subprocess.Popen([exe, *a], env=os.environ | accounts.env(mine), stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, stdin=subprocess.DEVNULL,
                                          text=True, encoding="utf-8", creationflags=NO_WINDOW) for a in (["--version"], ["auth", "status"])]
        out = {"installed": True, "version": version.communicate()[0].split(" ")[0].strip(), "account": mine}
        try:
            out["loggedIn"] = accounts.keep(mine, json.loads(auth.communicate()[0]))
        except ValueError:
            out["loggedIn"] = accounts.keep(mine, {})
        signed_in = out if out["loggedIn"] else None
        return out


def check_accounts():
    """At the start: the one in use, then the others. The main one can have changed in the terminal, and a sign-in can have ended."""
    claude_status()
    for a in accounts.load()["accounts"]:
        if a["id"] != accounts.in_use() and (a["id"] == "main" or not a["out"]) and claude_path():
            with contextlib.suppress(OSError, subprocess.TimeoutExpired):
                accounts.ask(claude_path(), a["id"])


INSTALL = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", "[Console]::OutputEncoding = New-Object Text.UTF8Encoding $false; "
           "try { irm https://claude.ai/install.ps1 | iex } catch { \"$_\"; exit 1 }"]
DOWNLOADS = Path.home() / ".claude" / "downloads"  # where that script keeps the program while it downloads
helper = None  # the installation or the sign-in that runs now. It has no window: the pane shows how it goes


upgrading = None    # the task that gets a new version of the add-in
one_upgrade = asyncio.Lock()
left_over = False   # a new version is ready since before this assistant started


async def upgrade(later=False):
    """Get the new version. After that update.ps1 stops this assistant and starts the new one, so nothing else may be going on.
    later: nobody asked for it, so it says nothing and installs when Excel is closed."""
    async def show(**more):
        for p in list(PANES):
            with contextlib.suppress(Exception):  # closed at this moment
                await p.send(t="version", **update.view(), **more)

    def busy():
        return bool(Pane.on_remote or any(p.jobs or p.open or p.running for p in PANES))
    async with one_upgrade:
        if not later and busy():
            return await show(busy="Claude or an auto table is still working, here or in another Excel window. Try again when it is done.")
        try:
            if update.state().get("state") == "waiting":
                if not later and not update.state()["excel"]:
                    update.hurry()
            else:
                job = asyncio.create_task(asyncio.to_thread(update.download, later))
                while not job.done():
                    await asyncio.wait({job}, timeout=0.3)
                    if not later:
                        await show()
                update.install(*job.result(), later=later or busy())
        except Exception as e:
            if not later:
                update.failed(e)
        await show()


claude_asked = 0


def newest_claude():
    """Claude Code brings the models, and it does not update itself when only the add-in uses it. The next chat starts with the new one.
    Once a day; `claude update` follows the settings that a company has for versions."""
    global claude_asked
    exe = Path.home() / ".local" / "bin" / "claude.exe"  # from its own installer. Others (WinGet, npm) are updated where they came from
    if time.time() - claude_asked < 24 * 3600 or helper or not exe.exists() or "DISABLE_AUTOUPDATER" in os.environ:
        return
    with contextlib.suppress(OSError):
        if "DISABLE_AUTOUPDATER" in (Path.home() / ".claude" / "settings.json").read_text(encoding="utf-8"):
            return
    claude_asked = time.time()
    with contextlib.suppress(OSError, subprocess.TimeoutExpired):
        subprocess.run([str(exe), "update"], cwd=HOME, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=900)


def behind(coro):
    task = asyncio.create_task(coro)
    BEHIND.add(task)
    task.add_done_callback(BEHIND.discard)


def end_helper():
    global helper
    old, helper = helper, None
    if old and old.poll() is None:
        old.kill()


# ---------- the accounts of the user, see accounts.py ----------

one_account = asyncio.Lock()  # switching, signing out and the like: one at a time
looking = asyncio.Lock()


async def tell(**msg):
    for p in list(PANES):
        with contextlib.suppress(Exception):  # closed at this moment
            await p.send(**msg)


async def show_accounts():
    await tell(t="accounts", items=accounts.view())


def go_on_with(account):
    """This account answers from now on, in every chat. An answer that runs now is finished by the one before."""
    global signed_in
    accounts.use(account)
    signed_in = None
    for p in PANES:
        p.stale = True  # at once: a message can come right after this
        behind(p.restart())
    behind(show_status())


async def show_status():
    """Is the account in use signed in? For every pane."""
    await show_accounts()
    s = await asyncio.to_thread(claude_status)
    await tell(t="status", **s)
    await show_accounts()  # its name or plan can have changed


async def leave_account(account, away):
    """Sign out, and with away also take it from the list. Its chats go on with another one that is signed in."""
    global signed_in
    if any(p.account == account and (p.open or p.running or p.remote) for p in PANES):
        raise ValueError("Claude is still working with this account. Wait until it is done, or stop it.")
    async with one_account:
        mine, used = [p for p in PANES if p.account == account and p.client], accounts.in_use() == account
        for p in mine:
            async with p.connect_lock:
                await p.disconnect()
        await asyncio.gather(*CLOSING)  # a Claude Code that still runs could write the sign-in back
        try:
            await asyncio.to_thread(accounts.remove if away else accounts.sign_out, claude_path(), account)
        finally:
            if used:
                signed_in = None
                await show_status()
            else:
                await show_accounts()
            for p in mine:
                if signed_in:
                    behind(p.warm())


async def look(pane):
    """How much of each account is used, for who looks at it now. One after the other: each one that is not in use needs a Claude Code for some seconds."""
    async with looking:
        for a in accounts.view():
            if a["email"] and not a["out"] and accounts.old(a["id"], USED_AGE):
                with contextlib.suppress(Exception):
                    if pane.client and pane.account == a["id"]:
                        await ask_used(pane.client, a["id"])
                    else:
                        await asyncio.to_thread(accounts.prepare, a["id"])
                        async with ClaudeSDKClient(ClaudeAgentOptions(
                                cli_path=claude_path(), cwd=HOME, env=accounts.env(a["id"]), tools=[], strict_mcp_config=True,
                                setting_sources=["user"],  # with the days that the user keeps chats, see accounts.prepare
                                settings=json.dumps({"disableAllHooks": True}))) as client:
                            if ((await client.get_server_info() or {}).get("account") or {}).get("tokenSource") == "none":  # it has ended
                                accounts.keep(a["id"], {})
                                await show_accounts()
                            else:
                                await ask_used(client, a["id"])


async def ask_used(client, account):
    # the SDK has no function of its own for this request
    accounts.told(account, await client._query._send_control_request({"subtype": "get_usage", "skip_behaviors": True}))
    await show_accounts()


# ---------- one pane = one session ----------

class Stop:
    """Ends the queries that were started with it: at once for who waits, and within 5 seconds on Databricks."""

    def __init__(self):
        self.off, self.halt = threading.Event(), asyncio.get_running_loop().create_future()

    def now(self):
        self.off.set()
        if not self.halt.done():
            self.halt.set_result(None)


class Pane:
    ids = itertools.count(1)     # of all panes together, because one can ask another for the cells of its workbook

    def __init__(self, ws):
        self.ws = ws
        self.waiting = {}        # id -> (future, operation, the pane that has to answer)
        self.stops = {}          # "run": tables and chat, "form": checking a query, "sign_in": the browser
        self.draft = {}          # a connection to Databricks that waits for the choice of a warehouse
        self.client = None
        self.session_id = None
        self.send_lock = asyncio.Lock()
        self.connect_lock = asyncio.Lock()
        self.mode = prefs.load()["mode"]
        self.allowed = set()     # what the user allowed for this chat
        self.workbook = None     # its name, which the page tells when it starts and when it changes
        self.stale = False       # settings or the account changed during an answer: restart before the next one
        self.account = None      # the one that Claude Code was started with
        self.full = None         # the limit of this account that is reached
        self.stopped = False     # and that has ended this answer
        self.sent_brief = ""     # instructions and memory this chat already knows
        self.remote = None       # the Claude Code window while the chat is on Remote Control
        self.sign_in = None      # the sign-in to Claude that this pane waits for
        self.jobs = 0            # what the auto tables tab is waiting for
        self.unread = {}         # messages that Claude has not read yet: id -> message, see hear()
        self.first = None        # the message that the answer started with
        self.open = False        # an answer is on its way, so a new message can join it
        self.between = None      # one answer is complete, and the next one has not started
        self.running = {}        # what Claude has started in the background: id -> Work
        self.outputs = set()     # the files with what that prints
        self.looking = None      # tells the pane how far it is
        self.runs, self.ran = 0, 0  # auto tables that the user runs now, and when the last one was done
        self.write_lock = asyncio.Lock()
        self.tasks = tasks.Tasks()
        self.planning = False    # "Plan first": nothing is changed until the user has said yes to a plan, see gate()
        self.looks = set()       # the tools of this server that change nothing
        self.browser = False     # may this chat use the browser of the user? Only until they go to another chat

    async def send(self, **msg):
        async with self.send_lock:
            await self.ws.send_text(json.dumps(msg, ensure_ascii=False))

    async def ask(self, t, via=None, **msg):
        """Send a request to the pane and wait for its answer (the user may take their time). via: the pane of another workbook. Stop here ends the wait too"""
        i, fut, via = next(self.ids), asyncio.get_running_loop().create_future(), via or self
        self.waiting[i] = fut, msg.get("op"), via
        try:
            await via.send(t=t, id=i, **msg)
            return await fut
        finally:
            self.waiting.pop(i, None)

    async def excel(self, op, **args):
        r = await self.ask("excel", op=op, args=args, remote=bool(self.remote))
        if not r.get("ok"):
            raise RuntimeError(r.get("error") or "Excel did not complete the operation")
        return r.get("value")

    # ---------- the other open workbooks: Claude can read them, and nothing else ----------

    def others(self):
        """Workbooks with this pane open in another Excel window, by name. A second window of this workbook is not one."""
        if not self.workbook or not prefs.load()["files"]:
            return {}
        return {p.workbook: p for p in list(PANES) if p.workbook and p.workbook != self.workbook}

    def readable(self):
        off = prefs.load()["files_off"]
        return {name: p for name, p in sorted(self.others().items()) if name not in off}

    @staticmethod
    def named(workbook, names):
        want = workbook.strip().strip("[]").lower()
        hits = [n for n in names if n.lower() == want] or [n for n in names if n.rpartition(".")[0].lower() == want]
        return hits[0] if len(hits) == 1 else None

    def source(self, workbook):
        """Where whole sheets are copied from: the name of an open workbook or the path of a file, and whether the user has to say yes first."""
        workbook = workbook.strip()
        path = Path(workbook) if re.search(r"[\\/]", workbook) else None
        name = path.name if path else workbook
        readable = self.named(name, self.readable())
        if not readable and self.named(name, self.others()):
            raise RuntimeError(f"The user does not let Claude read {name}. They can change that with the link button in the message box.")
        if not path:
            if not prefs.load()["files"]:
                raise RuntimeError("The user does not let Claude read other open workbooks. They can change that in Settings.")
            if self.workbook and self.named(name, [self.workbook]):
                raise RuntimeError("That is this workbook. Use excel_sheet to copy a sheet of it.")
            return readable or name, not readable
        path = (HOME / path).resolve()
        if path.suffix.lower() not in WORKBOOKS:
            raise RuntimeError(f"{path.name} is not an Excel workbook.")
        if not path.is_file():
            raise RuntimeError(f"There is no file {path}. Ask the user where it is, or to attach it.")
        return str(path), not any(path.is_relative_to(r.resolve()) for r in READ_ROOTS)

    async def excel_in(self, workbook, op, **args):
        """Read in another workbook. Its own page does that, so this workbook stays in front."""
        if self.workbook and self.named(workbook, [self.workbook]):
            return {"workbook": self.workbook} | await self.excel(op, **args)
        files = self.readable()
        name = self.named(workbook, files)
        if not name:
            if self.named(workbook, self.others()):
                raise RuntimeError(f"The user does not let Claude read {workbook}. They can change that with the link button in the message box.")
            raise RuntimeError(f"{workbook} cannot be read. " + (f"These can: {', '.join(files)}. " if files else "") + "For another one, the user has to open it in Excel, open this pane there "
                               "too, and let Claude read other open workbooks in Settings.")
        try:
            r = await asyncio.wait_for(self.ask("excel", files[name], op=op, args=args, other=True), OTHER_WAIT)
        except asyncio.TimeoutError:
            raise RuntimeError(f"{name} does not answer. Excel is busy there: a cell is being edited, a window is open, or data is loading. Ask the user to finish that, then try again.") from None
        if not r.get("ok"):
            raise RuntimeError(r.get("error") or f"{name} could not be read")
        return {"workbook": name} | r["value"]

    async def rows_in(self, workbook, at):
        """A table of another workbook, in parts: its page may not be busy for long, and 300,000 cells is what two pages can pass on in reasonable time."""
        got = None
        while not got or len(got["values"]) < got["rows"]:
            r = await self.excel_in(workbook, "rows", **at, **{"from": len(got["values"]) if got else 0})
            if r["rows"] * len(r["heads"]) > OTHER_CELLS:
                raise RuntimeError(f"{r['rows']:,} rows of {len(r['heads'])} columns in {r['workbook']} is more than {OTHER_CELLS:,} cells. Give columns with only what you need, or a part of the rows.")
            if got and ((r["ref"], r["rows"], r["heads"]) != (got["ref"], got["rows"], got["heads"]) or not r["values"]):
                raise RuntimeError(f"{r['workbook']} changed while it was read. Try again.")
            got = got | {"values": got["values"] + r["values"]} if got else r
        return got

    async def query(self, sql, limit, used=(), group="run"):
        stop = self.stops.get(group)
        if not stop or stop.off.is_set():
            stop = self.stops[group] = Stop()
        job = asyncio.ensure_future(asyncio.to_thread(warehouse.query, sql, limit, used, stop.off))
        job.add_done_callback(lambda j: j.cancelled() or j.exception())  # nobody may be waiting for it any more
        await asyncio.wait({job, stop.halt}, return_when=asyncio.FIRST_COMPLETED)
        if not job.done():
            raise RuntimeError(STOPPED)
        return job.result()

    def end_queries(self, *groups):
        for g in groups:
            if g in self.stops:
                self.stops[g].now()

    async def bring(self, job, used):
        """Run a query and hand every row to the pane in chunks. Rows never go through Claude. Gives the number that the pane knows them by."""
        cols, kinds, rows, more = await self.query(job["sql"], db.MAX_ROWS, used)
        if more:
            raise RuntimeError(f"The query returns more than {db.MAX_ROWS:,} rows. Aggregate or filter it first.")
        n = next(self.ids)
        try:
            await self.excel("load_start", load=n, job=job, used=used, columns=cols, kinds=kinds, by=await asyncio.to_thread(user_name))
            for i in range(0, len(rows), CHUNK):
                await self.excel("load_rows", load=n, rows=rows[i:i + CHUNK])
            return n
        except RuntimeError:
            await self.drop(n)
            raise

    async def drop(self, n):
        await self.send(t="excel", id=0, op="load_drop", args={"load": n})  # stopped halfway: free the rows

    async def load(self, job, used):
        n = await self.bring(job, used)
        try:
            return await self.excel("load_end", load=n)
        except RuntimeError:
            await self.drop(n)
            raise

    async def run_job(self, job):
        return await self.load(job, await self.excel("params", sql=job["sql"]))

    async def columns(self, sql, used, group="run"):
        """The columns of a query, and any typing error in it. Takes a second, because the query itself does not run."""
        ask, wrapped = db.wrap(sql, "DESCRIBE QUERY")
        cols, kinds, rows, _ = await self.query(ask, 5000, used, group)
        return {"columns": [r[0] for r in rows], "kinds": [db.kind_of(r[1]) for r in rows]} if wrapped else {"columns": cols, "kinds": kinds}

    async def examples(self, sql, used, most=5):
        """The first rows. Can take as long as the whole query."""
        return (await self.query(db.wrap(sql, "SELECT * FROM (", f") LIMIT {most}")[0], most, used, "form"))[2]

    async def databricks(self, do, host="", token="", path="", name=""):
        """The connection screen. The page gets the SQL warehouses to choose from, never a token."""
        global warehouse
        if do in ("sso", "token", "list"):
            if do == "list":  # another warehouse, same sign-in
                self.draft = dict(connection.load())
                access = await asyncio.to_thread(connection.token)
            else:
                host = connection.address(host)
                self.stops["sign_in"] = stop = Stop()
                got = await asyncio.to_thread(connection.sign_in, host, stop.off) if do == "sso" else {"access": token.strip()}
                self.draft, access = {"way": do, "host": host} | got, got["access"]
            return await asyncio.to_thread(connection.warehouses, self.draft["host"], access, self.draft["way"] == "sso")
        if do == "save" and self.draft:
            path = connection.http_path(path)
            connection.save(self.draft | {"path": path, "warehouse": name or path.split("/")[-1]})
        elif do == "forget":
            connection.forget()
        else:
            raise ValueError("Start again: choose how you want to connect")
        self.draft = {}
        old, warehouse = warehouse, db.Databricks()
        threading.Thread(target=old.close, daemon=True).start()
        for p in list(PANES):
            with contextlib.suppress(Exception):  # closed at this moment
                await p.send(t="databricks", **connection.state())

    # ---------- tools ----------

    def tools(self):
        def text(v):
            return {"content": [{"type": "text", "text": v if isinstance(v, str)
                                 else json.dumps(v, ensure_ascii=False)}]}

        def guarded(fn):
            async def run(args):
                await self.excel_free()
                try:
                    return await fn(args)
                except Exception as e:
                    return text(f"Error: {e}") | {"is_error": True}
            return run

        def excel_tool(name, op, desc, props, required=(), read=False, across=False):
            """across: also for the other open workbooks"""
            schema = {"type": "object", "properties": {"workbook": workbook, **props} if across else props, "required": list(required)}

            async def run(args):
                other = args.pop("workbook", None) if across else None
                r = await (self.excel_in(other, op, **args) if other else self.excel(op, **args))
                if op == "overview" and not other and (files := list(self.readable())):
                    r = r | {"other_workbooks": files}
                png = r.pop("png", None)
                return {"content": text(r)["content"] * bool(r) + ([{"type": "image", "data": png, "mimeType": "image/png"}] if png else [])}
            return tool(name, desc, schema, annotations=ToolAnnotations(readOnlyHint=read))(guarded(run))

        async def show_plan(args):
            if self.remote:
                return text({"approved": False, "reason": "The user is on their phone. Write the plan in your answer and wait for their yes."})
            r = await self.ask("plan", title=args["title"], steps=args["steps"], note=args.get("note") or "")
            if r.get("go"):
                self.planning = False
                return text({"approved": True, "next": "Do these steps. With three or more, make them your task list first (TaskCreate), in the same words."})
            for _ in range(100):  # what the user wrote instead: Claude Code must have it before this answer
                if not r.get("change") or self.unread.get(r["change"], {}).get("there", True):
                    break
                await asyncio.sleep(.05)
            return text({"approved": False, "reason": "The user wants something else. Read their message that comes now, change the plan and show it again." if r.get("change")
                         else "The user said no. Ask what they want instead."})

        async def memory_save(args):
            item = prefs.remember(args["text"], self.workbook if args.get("this_workbook_only") else None)
            self.sent_brief = prefs.brief(self.workbook)
            await self.send(t="prefs", prefs=prefs.load(), saved=item)
            return text({"saved": item["id"]})

        async def memory_remove(args):
            done = prefs.forget(args["id"])
            self.sent_brief = prefs.brief(self.workbook)
            await self.send(t="prefs", prefs=prefs.load())
            return text({"removed": done})

        S, N, B = {"type": "string"}, {"type": "number"}, {"type": "boolean"}
        sheet = {"type": "string", "description": "Sheet name. Default: active sheet"}
        workbook = {"type": "string", "description": "One of `other_workbooks`, to read there. Default: the workbook of this chat"}
        params = {"type": "array", "description":
                  "Values for :name markers in the SQL. Parameters are shared by all auto tables and auto ranges of the workbook; giving "
                  "one that exists changes it for all that use it.",
                  "items": {"type": "object", "required": ["name", "type", "value"], "properties": {
                      "name": S, "type": {"type": "string", "enum": ["date", "text", "number"]},
                      "value": {"type": ["string", "number"], "description":
                                "A fixed value (dates as YYYY-MM-DD), 'cell:Sheet1!B1' to read a cell, or for dates one that "
                                "moves with the calendar: today, yesterday, week_start, prev_week_start, prev_week_end, "
                                "month_start, prev_month_start, prev_month_end, year_start, mtd_start and ytd_start (start of "
                                "yesterday's month / year, to pair with yesterday)"}}}}
        mode = {"type": "string", "enum": ["replace", "append", "key"], "description":
                "What happens when it runs again. replace: all rows are replaced, so older periods are lost. append: new rows "
                "are added at the end. key: rows whose key values are in the new data are deleted first, then the new rows are "
                "added, so older periods stay (safe to run twice)."}
        rng = {"type": "string", "description": "A1 address without the sheet name, e.g. B2:F20"}

        async def shape(args):
            if args.get("action") == "add_picture":
                args["data"] = picture(args.pop("file", ""))
            return text(await self.excel("shape", **args))

        async def copy_from(args):
            got = await self.excel_in(args["workbook"], "to_copy", sheet=args.get("sheet"), range=args["range"])
            return text(await self.excel("write", sheet=args.get("to_sheet"), cell=args["to_cell"], values=got["values"], looks=got["looks"]) | {"copied_from": f"[{got['workbook']}]{got['address']}"})

        async def copy_sheets(args):
            return text(await self.excel("copy_sheets", workbook=self.source(args["workbook"])[0], sheets=args.get("sheets") or []))

        async def compare(args):
            only = [*args.get("keys", []), *args["columns"]] if args.get("columns") else None
            for side in ("left", "right"):
                at = args[side]
                name = at.pop("workbook", None)
                if name and not self.named(name, [self.workbook]):
                    args[side] = await self.rows_in(name, at | {"only": only, "match": args.get("match") if side == "right" else None})
            return text(await self.excel("compare", **args))
        own = {"excel_shape": shape, "excel_copy_sheets": copy_sheets, "excel_compare": compare}  # the tools of edits.py that need something from here first

        async def query(args):
            cols, _, rows, more = await self.query(args["sql"], PREVIEW_ROWS)
            return text({"columns": cols, "rows": rows, "more_rows_exist": more,
                         "note": "Dates are Excel serial numbers."})

        async def script_sign_in(args):
            stop = self.stops.get("run")
            if not stop or stop.off.is_set():
                stop = self.stops["run"] = Stop()
            job = asyncio.ensure_future(asyncio.to_thread(connection.renew_team))
            job.add_done_callback(lambda j: j.cancelled() or j.exception())  # nobody may be waiting for it any more
            await asyncio.wait({job, stop.halt}, timeout=connection.SIGN_IN_LIMIT, return_when=asyncio.FIRST_COMPLETED)
            if not job.done():
                raise RuntimeError(STOPPED if stop.off.is_set() else "The user did not finish the sign-in in the browser within 5 minutes. Ask whether to try again.")
            job.result()
            return text("The sign-in works. Run the script again.")

        async def to_excel(args):
            if args.get("mode") == "key" and not args.get("keys"):
                raise RuntimeError("Mode 'key' needs 'keys': columns of the query, e.g. the month column.")
            used = await self.excel("params", sql=args["sql"], params=args.get("params", []))
            return text(await self.load({k: args[k] for k in ("name", "sql", "sheet", "cell", "mode", "keys") if k in args}, used))

        async def auto_save(args):
            used = await self.excel("params", sql=args["sql"], params=args.pop("params", []))
            got = await self.columns(args["sql"], used)  # also finds typing errors
            saved = await self.excel("auto_save", columns=got["columns"], **args)
            return text(saved | {"params_used": used})

        async def range_save(args):
            check, jobs = args.get("check_period") or {}, []
            for r in args["ranges"]:
                months = r["kind"] == "month_table"
                if months and not {"month", "name", "value"} <= set(r.get("columns") or {}):
                    raise RuntimeError(f"{r['name']}: a month_table needs 'columns' with month, name and value (and group when names come more than once).")
                job = {"name": r["name"], "sql": r["sql"], "ref": r["address"]} | (
                    {"kind": "months", "cols": {k: v for k, v in r["columns"].items() if v}, "names": r.get("names_in"), "year": r.get("year"), "roll": r.get("rolling")} if months
                    else {"kind": "list", "map": r.get("map") or {}})
                used = await self.excel("params", sql=r["sql"], params=args.get("params", []))
                jobs.append((job, [p | {"value": check.get(p["name"], p["value"])} for p in used]))
            got = await asyncio.gather(*(self.bring(*j) for j in jobs), return_exceptions=True)
            loads = [n for n in got if isinstance(n, int)]
            try:
                if bad := next((e for e in got if not isinstance(e, int)), None):
                    raise bad
                return text(await self.excel("range_save", loads=loads) | {"checked_with": jobs[0][1]})
            except BaseException:
                for n in loads:
                    await self.drop(n)
                raise

        async def auto_run(args):
            async def one(job):
                try:
                    return job["name"], await self.run_job(job)
                except Exception as e:
                    return job["name"], {"error": str(e)[:500]}
            jobs = await self.excel("auto_find", names=args.get("names", []))
            return text(dict(await asyncio.gather(*map(one, jobs))))  # the pane writes one table at a time

        return [
            excel_tool("excel_overview", "overview",
                       "List the workbook's sheets (used range, visibility), tables, charts, pivot tables, shapes and named ranges.", {}, read=True, across=True),
            excel_tool("excel_read", "read",
                       "Read values and formulas of a range. At most 5000 cells per call. Empty cells at the end of a row are "
                       "left out. A formula copied over a range is listed once, as it is in the first cell of that range.",
                       {"sheet": sheet, "range": rng, "formats": {**B, "description": "Also how the cells look: colours, fonts, number formats, widths"}}, ["range"], read=True, across=True),
            excel_tool("excel_search", "search",
                       "Find cells whose value or formula contains a text (case-insensitive), e.g. a label or an account code. "
                       "'#' finds every formula error in the workbook at once, '#REF!' one kind. Counts the hits per sheet and shows at most 100.",
                       {"text": S, "sheet": {"type": "string", "description": "Default: all visible sheets"}}, ["text"], read=True, across=True),
            tool("excel_copy_from",
                 "Copy cells from another open workbook into this one, at most 50,000. The values go from file to file, so nothing is retyped. "
                 "Formulas arrive as their results. Number formats come along when the cells here have none.",
                 {"type": "object", "properties": {"workbook": {"type": "string", "description": "One of `other_workbooks`"}, "sheet": {"type": "string", "description": "Sheet in that workbook. Default: its active sheet"},
                  "range": rng, "to_sheet": {"type": "string", "description": "Sheet in this workbook, made if it does not exist. Default: active sheet"}, "to_cell": {"type": "string", "description": "Top-left cell, e.g. B2"}},
                  "required": ["workbook", "range", "to_cell"]})(guarded(copy_from)),
            excel_tool("excel_write", "write",
                       "Write a 2D block of values or formulas (strings starting with '='). Use null to leave a cell "
                       "unchanged and '' to clear it. The sheet is created if it does not exist.",
                       {"sheet": sheet, "cell": {"type": "string", "description": "Top-left cell, e.g. B2"},
                        "values": {"type": "array", "items": {"type": "array", "items": {}}}}, ["cell", "values"]),
            excel_tool("excel_format", "format", "Format a range. Only the given properties change.",
                       {"sheet": sheet, "range": rng, "bold": B, "italic": B, "underline": B, "strikethrough": B, "font_name": S, "font_size": N,
                        "font_color": S, "fill": {"type": "string", "description": "Hex colour, or 'none'"},
                        "number_format": {"type": "string", "description": "e.g. #,##0;(#,##0) or 0.0%"},
                        "align": {"type": "string", "enum": ["Left", "Center", "Right"]}, "vertical_align": {"type": "string", "enum": ["Top", "Center", "Bottom"]},
                        "indent": N, "wrap": B, "border": {"type": "string", "enum": ["none", "all", "outline", "bottom", "top", "left", "right"]},
                        "border_style": {"type": "string", "enum": ["thin", "medium", "thick", "double", "dotted"]}, "border_color": S,
                        "autofit": B, "column_width": {**N, "description": "In characters, as Excel shows it"}, "row_height": {**N, "description": "In points"},
                        "freeze_rows": N}, ["range"]),
            excel_tool("excel_chart", "chart",
                       "Create a native chart, or update it when 'name' already exists on the sheet.",
                       {"sheet": sheet, "name": S,
                        "type": {"type": "string", "enum": ["ColumnClustered", "ColumnStacked", "ColumnStacked100", "BarClustered",
                                                            "BarStacked", "Line", "LineMarkers", "Pie", "Doughnut", "Area",
                                                            "AreaStacked", "XYScatter", "Bubble", "Radar", "Waterfall", "Funnel", "Treemap",
                                                            "Sunburst", "Histogram", "Pareto", "BoxWhisker"]},
                        "source": {"type": "string", "description": "Data range with headers, e.g. A1:C13"},
                        "source_sheet": S, "series_by": {"type": "string", "enum": ["Auto", "Columns", "Rows"]},
                        "title": S, "position": {"type": "string", "description": "Cells the chart covers, e.g. H2:P20"},
                        "legend": {"type": "string", "enum": ["none", "Top", "Bottom", "Right"]}, "gridlines": B,
                        "axis_format": S, "axis_min": {"type": ["number", "null"], "description": "null: Excel chooses"}, "axis_max": {"type": ["number", "null"]},
                        "value_title": S, "category_title": S, "labels": B, "label_format": S, "gap_width": N,
                        "series": {"type": "array", "description": "Per series, in order",
                                   "items": {"type": "object", "properties": {
                                       "color": S, "type": S, "secondary_axis": B, "name": S, "trendline": B}}},
                        "delete": B}, ["name"]),
            *(excel_tool(*t, read=False) for t in edits.TOOLS if t[0] not in own),
            *(tool(name, desc, {"type": "object", "properties": props, "required": needed})(guarded(own[name])) for name, _, desc, props, needed in edits.TOOLS + edits.LOOKS if name in own),
            *(excel_tool(*t, read=True, across=True) for t in edits.LOOKS if t[0] not in own),
            excel_tool("excel_look", "look", "See a range or a chart as an image, to check how it looks.", {"sheet": sheet, "range": rng, "chart": S}, read=True),
            tool("databricks_query", f"Run a read-only SQL query and see the first {PREVIEW_ROWS} rows.",
                 {"type": "object", "properties": {"sql": S}, "required": ["sql"]},
                 annotations=ToolAnnotations(readOnlyHint=True))(guarded(query)),
            *([tool("databricks_script_sign_in",
                    "Renew the Databricks sign-in of scripts and skills that connect with db_connection.py. Call it when such a script cannot connect because its sign-in has ended, for example "
                    "KeyError: 'access_token', then run the script again. Tell the user first, in half a sentence, that their browser may open to sign in. It does what a skill says about renaming "
                    "token_cache.json: never touch that file yourself.", {})(guarded(script_sign_in))] if TEAM else []),
            tool("databricks_to_excel",
                 "Run a read-only SQL query and write all rows to the workbook as a NEW Excel table. It is saved as an "
                 "auto table, so the user can run it again later. Default destination is a new sheet.",
                 {"type": "object", "properties": {
                     "sql": S, "name": {"type": "string", "description": "Short name shown to the user"},
                     "sheet": S, "cell": S, "mode": mode,
                     "keys": {"type": "array", "items": S, "description": "Mode key: columns of the query, e.g. the month column"},
                     "params": params}, "required": ["sql", "name", "mode"]})(guarded(to_excel)),
            excel_tool("auto_tables_list", "auto_list",
                       "Read the workbook's auto tables and auto ranges: SQL, where the data goes, last run, and the shared "
                       "parameters with the value they have today. Use it to explain where numbers come from.", {}, read=True),
            tool("auto_table_save",
                 "Link a query to an EXISTING Excel table, or change that link. Does not load data; call "
                 "auto_tables_run after it if the user wants the data now. Columns not filled by the query "
                 "(formulas, notes) are kept.",
                 {"type": "object", "properties": {
                     "table": {"type": "string", "description": "Excel table name, from excel_overview"},
                     "name": {"type": "string", "description": "Short name shown to the user"}, "sql": S,
                     "mode": mode,
                     "keys": {"type": "array", "items": S, "description": "Mode key: table headers, e.g. the month column"},
                     "map": {"type": "object", "additionalProperties": {"type": ["string", "null"]}, "description":
                             "Query column to table header. Only needed for names that differ."},
                     "params": params}, "required": ["table", "name", "sql", "mode"]})(guarded(auto_save)),
            tool("auto_range_save",
                 "Set up cells that are NOT an Excel table to be filled by a query, or change such a setup (same name). Give all ranges of "
                 "one job in one call: the user then gets one card. Runs each query, compares the result with the numbers that are in "
                 "the sheet now, and asks the user to save. Writes no data; auto_tables_run does.",
                 {"type": "object", "properties": {
                     "ranges": {"type": "array", "minItems": 1, "items": {"type": "object", "required": ["name", "sql", "kind", "address"], "properties": {
                         "name": {"type": "string", "description": "Short name shown to the user"},
                         "sql": {"type": "string", "description": "month_table: one row for each month and name, long format, not pivoted. list: one row for each row in the sheet, in the order of the sheet"},
                         "kind": {"type": "string", "enum": ["month_table", "list"], "description":
                                  "month_table: a column for each month, a name on each row. A run fills the columns of the months that the query returns, and adds "
                                  "a column for a new month. list: rows below a heading. A run replaces all rows; the list grows and shrinks"},
                         "address": {"type": "string", "description": "The cells with the sheet, from the row with the headings to the last row, with the columns of the names and the "
                                     "total columns, e.g. Monthly!A4:F11. A list without its total row"},
                         "columns": {"type": "object", "description": "month_table: which query columns these are", "properties": {
                             "month": {"type": "string", "description": "The month, as a date or as text such as 2026-11"}, "name": {"type": "string", "description": "The name on the row, written as in the sheet"},
                             "group": {"type": "string", "description": "The heading above the names, or the column before them. Needed when a name comes more than once"}, "value": S}},
                         "names_in": {"type": "array", "items": S, "description": "month_table: the letters of the columns with the names, such as ['A'], or ['A','B'] for a group and a name in columns of their own. Default: found by itself"},
                         "year": {**N, "description": "month_table: the year of headings that do not show it, such as Nov or T11"},
                         "rolling": {**B, "description": "month_table that always shows the last 12 months, for example: the headings move on instead of a new column. The query returns all these months"},
                         "map": {"type": "object", "additionalProperties": {"type": ["string", "null"]}, "description": "list: query column to heading. Only needed for names that differ"}}}},
                     "params": params,
                     "check_period": {"type": "object", "description": "The period to compare with, when the data period now is not one that is in the sheet. Is not saved",
                                      "properties": {"from_date": S, "to_date": S}}}, "required": ["ranges"]})(guarded(range_save)),
            tool("auto_tables_run", "Run auto tables and auto ranges now and update their data.",
                 {"type": "object", "properties": {"names": {"type": "array", "items": S, "description": "Default: all"}}})(guarded(auto_run)),
            tool("memory_save", "Save one lasting fact or preference of the user, so later chats know it. The user sees it and can undo it.",
                 {"type": "object", "properties": {"text": {**S, "description": "One short sentence that makes sense on its own"},
                  "this_workbook_only": B}, "required": ["text"]})(guarded(memory_save)),
            tool("show_plan", "Show the user what you are going to do and wait for their yes. Needed before the first change when the user chose \"Plan first\"; also use it when they ask for a plan. "
                 "Look first, so that the plan names the real sheets, ranges and tables.",
                 {"type": "object", "properties": {
                     "title": {**S, "description": "What comes out of it, in a few words"},
                     "steps": {"type": "array", "items": S, "minItems": 1, "description": "One short sentence each, in the order in which you do them. Say where: cells in backticks, e.g. `Summary!H4:H28`"},
                     "note": {**S, "description": "What the user should know before they say yes: what is overwritten, what you assume, what you leave out"}},
                  "required": ["title", "steps"]}, annotations=ToolAnnotations(readOnlyHint=True))(guarded(show_plan)),
            tool("memory_remove", "Delete a saved memory by its id.", {"id": str})(guarded(memory_remove)),
            excel_tool("auto_table_remove", "auto_remove", "Unlink an auto table or auto range. Its data stays in the sheet.", {"name": S}, ["name"]),
        ]

    async def on_permission(self, name, args, ctx):
        if name == "AskUserQuestion":
            answers = await self.ask("question", questions=args["questions"])
            if not answers or answers.get("ok") is False:
                return PermissionResultDeny(message="The user closed the question without answering.")
            return PermissionResultAllow(updated_input={"questions": args["questions"], "answers": answers})
        if name.startswith(WEB):
            return await self.on_website(name, args, ctx)
        if self.rule(name, args) in self.allowed:
            return PermissionResultAllow()
        r = await self.ask("permit", **self.describe(name, args))
        if not r or not r.get("allow"):
            return PermissionResultDeny(message="The user said no. Ask what they want instead.")
        if r.get("always"):
            self.allowed.add(self.rule(name, args))
        return PermissionResultAllow()

    async def on_website(self, name, args, ctx):
        """Claude Code knows on which website a step in the browser is, asks once for each, and keeps the answer until it is started again."""
        site = next((r.rule_content for s in ctx.suggestions or [] for r in s.rules or [] if r.tool_name == "ClaudeInChromeDomain" and r.rule_content), None)
        what = re.fullmatch(r"Allow Claude in Chrome to (.+?)\?", ctx.description or "", re.S)
        card = self.describe(name, args) | {"title": f"Use {site} in your browser?" if site else "Use your browser?", "note": f"Claude wants to {what[1]}." if what else ""}
        r = await self.ask("permit", **card | {"code": typed(args), "same": site or "this step"})
        if not r or not r.get("allow"):
            return PermissionResultDeny(message="The user said no. Ask what they want instead.")
        return PermissionResultAllow(updated_permissions=ctx.suggestions if r.get("always") else None)

    @staticmethod
    def rule(name, args):
        """What "Allow for this chat" covers: the same script, folder, website or tool. Never "every command"."""
        if name in ("Bash", "PowerShell"):
            c = re.sub(r"^export (?:PYTHON(?:IOENCODING|UTF8)=[\w-]+\s*)+;\s*", "", args.get("command", "").strip())
            words = re.findall(r'"[^"]*"|\S+', c)
            return name, c if re.search(r"[;&|`$<>\n]", c) or len(words) < 2 or words[1].startswith("-") else " ".join(words[:2])
        if name in ("Read", "Glob", "Grep", "Write", "Edit"):
            target = HOME / (args.get("file_path") or args.get("path") or ".")
            return "read" if name in ("Read", "Glob", "Grep") else "write", str((target.parent if args.get("file_path") else target).resolve())
        if name == "WebFetch":
            return name, re.sub(r"^https?://([^/]+).*", r"\1", args.get("url", ""), flags=re.S)
        return name, args.get("workbook", "").strip().lower() if name == SHEETS else ""

    @staticmethod
    def describe(name, args):
        """The approval card, in plain words."""
        file = args.get("file_path") or args.get("path") or ""

        def cut(v, most=20_000):  # the user says yes to all of it, so nothing is left out without saying so
            return v if len(v) <= most else f"(Long text: only the first {most:,} of {len(v):,} characters are shown)\n\n{v[:most]}"
        if name in ("Bash", "PowerShell"):
            return {"title": "Run this command on your computer?", "note": args.get("description", ""), "code": cut(args.get("command", "")), "yes": "Run",
                    "same": "this command" if re.search(r"\s-|[;&|\n]", Pane.rule(name, args)[1]) else "this script"}
        if name == "Write":
            return {"title": "Save this file?", "note": file, "code": cut(args.get("content", "")), "yes": "Save", "same": "files in this folder"}
        if name == "Edit":
            return {"title": "Change this file?", "note": file, "code": cut(f"- {args.get('old_string', '')}\n+ {args.get('new_string', '')}"), "yes": "Change", "same": "files in this folder"}
        if name in ("Read", "Glob", "Grep"):
            return {"title": "Read this file?" if name == "Read" else "Search this folder?", "note": file or str(HOME), "code": args.get("pattern", ""), "yes": "Allow", "same": "this folder"}
        if name == SHEETS:
            return {"title": "Copy sheets from this workbook?" if args.get("sheets") else "Look at the sheets of this workbook?", "note": args.get("workbook", ""), "code": cut("\n".join(args.get("sheets") or [])),
                    "yes": "Copy" if args.get("sheets") else "Allow", "same": "this workbook"}
        if name == "WebFetch":
            return {"title": "Open this web page?", "note": args.get("url", ""), "code": "", "yes": "Open", "same": "this website"}
        if name == "WebSearch":
            return {"title": "Search the web?", "note": args.get("query", ""), "code": "", "yes": "Search", "same": "web searches"}
        label = name.removeprefix("mcp__").replace("__", ": ").replace("_", " ")
        return {"title": f"Use {label}?", "note": "", "code": cut(json.dumps(args, ensure_ascii=False, indent=1)), "yes": "Allow", "same": "this tool"}

    def only_looks(self, name, args):
        """Whether this step changes nothing. Two tools do so only with some arguments."""
        return (name in self.looks or name == "excel_compare" and not args.get("to_sheet")
                or name == "excel_what_if" and args.get("action") in ("compare", "list"))

    async def gate(self, data, tool_use_id, ctx):
        """Runs before every tool, whatever the user's own Claude settings allow."""
        name, args = data["tool_name"], data["tool_input"]

        def say(decision, reason=""):
            return {"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": decision, "permissionDecisionReason": reason}}
        if self.planning and (name in CHANGES or name.startswith("mcp__xl__") and not self.only_looks(name.removeprefix("mcp__xl__"), args)):
            return say("deny", LATER)
        if self.planning and name.startswith(WEB) and name.removeprefix(WEB) not in WEB_LOOKS:
            return say("deny", LATER)
        if name == SHEETS and self.mode != "auto":
            with contextlib.suppress(RuntimeError):  # the tool itself says what is wrong
                if self.source(args.get("workbook", ""))[1]:
                    return say("ask")
        # REPL is the code of Code Mode: it reaches nothing by itself, and each tool that it calls comes by here too
        if name in ("Skill", "AskUserQuestion", "ToolSearch", "TaskStop", "REPL", *tasks.TOOLS) or name.startswith("mcp__xl__"):
            return {}
        target = args.get("file_path") or args.get("path")
        path = (HOME / target).resolve() if target else HOME
        checked = {k: v for k, v in args.items() if k not in ("content", "old_string", "new_string", "description")}
        if name not in ("WebSearch", "WebFetch") and any(SECRET.search(str(v)) for v in checked.values()):
            return say("deny", "This file holds sign-in data. It cannot be used from the Excel add-in." + (" To renew the Databricks sign-in of scripts, call databricks_script_sign_in." if TEAM else ""))
        if name in (WEB + "tabs_context_mcp", WEB + "tabs_create_mcp"):  # a window or tab of its own. The user switched the browser on for this
            return say("allow")
        if name.startswith(WEB):
            return {}  # Claude Code asks for each website, see on_website()
        if name in ("Write", "Edit") and (path.is_relative_to(ROOT) and not path.is_relative_to(HOME) or any(path.is_relative_to(p) for p in PROTECTED)):
            return say("deny", "This file controls the add-in or Claude itself. It cannot be changed from here.")
        if name in ("Read", "Glob", "Grep") and target and any(path.is_relative_to(r.resolve()) for r in READ_ROOTS) and ".." not in str(args.get("pattern", "")):
            return say("allow")
        if name == "Read" and path in self.outputs:  # what its own command in the background prints
            return say("allow")
        return {} if self.mode == "auto" else say("ask")

    async def connect(self, resume=None):
        await self.disconnect()
        tools, p = self.tools(), prefs.load()
        self.mode, self.stale, self.account, self.full = p["mode"], False, accounts.in_use(), None
        await asyncio.to_thread(accounts.prepare, self.account)
        self.looks = {t.name for t in tools if t.annotations and t.annotations.read_only_hint or t.name.startswith("memory_")}
        self.client = ClaudeSDKClient(ClaudeAgentOptions(
            cli_path=claude_path(), cwd=HOME, env=accounts.env(self.account) | {"PYTHONUNBUFFERED": "1"}, resume=resume, model=p["model"], effort=p["effort"],
            system_prompt=(Path(__file__).parent / "prompt.md").read_text(encoding="utf-8"),
            tools=TOOLS, allowed_tools=["Skill", "TaskStop", *tasks.TOOLS] + [f"mcp__xl__{t.name}" for t in tools],
            mcp_servers={"xl": create_sdk_mcp_server("xl", tools=tools)}, strict_mcp_config=not p["connectors"],
            setting_sources=["user"], permission_mode=self.mode, skills="all",
            settings=json.dumps({"enabledPlugins": PLUGINS_OFF, "env": {CODE: "1" if p["code"] and not self.browser else "0"}}),  # Anthropic does not support the two together
            extra_args={"chrome" if self.browser else "no-chrome": None},
            plugins=[{"type": "local", "path": str(p)} for p in PLUGINS],
            can_use_tool=self.on_permission,
            hooks={"PreToolUse": [HookMatcher(matcher=None, hooks=[self.gate])]},
            # Claude Code sends a picture or file twice in one message. The SDK takes 1 MB and ends the chat above that; twice FILE_MAX as base64 fits in this
            max_buffer_size=100 * 2**20,
            include_partial_messages=True))
        await self.client.connect()
        behind(self.listen(self.client))
        self.session_id = resume
        await self.send(t="code", browser=self.browser)
        await self.send(t="caps", **caps(await self.client.get_server_info() or {}))
        if accounts.old(self.account, USED_AGE):
            behind(self.first_look(self.client))

    async def first_look(self, client):
        with contextlib.suppress(Exception):  # an older Claude Code does not know this question, and the service does not always answer
            await ask_used(client, self.account)

    async def ensure(self):
        async with self.connect_lock:
            if self.stale and (self.full or not self.running):  # what runs in the background would end with it
                await self.disconnect()
            if not self.client:
                await self.connect(self.session_id)

    async def warm(self):
        """Start Claude Code before the first message, so the user does not wait for it. Uses no tokens."""
        try:
            await self.ensure()
        except Exception:
            await self.disconnect()  # the first message tries again and shows the error

    async def show_computer(self):
        """How the computer is doing, and how many chats could be closed to free memory: those where Claude does nothing now."""
        if computer.HERE:
            v = await asyncio.to_thread(WATCH.view, sum(bool(p.client) for p in PANES), len(idle()))
            with contextlib.suppress(Exception):  # the pane was closed
                await self.send(t="computer", **v)

    async def switch(self, session):
        """Go to another chat, or a new one. A message sent right after this waits for it in ensure(), nothing else does."""
        self.going_to = mine = object()
        async with self.connect_lock:
            if self.going_to is not mine:
                return  # the user has already gone on to another chat
            await self.disconnect()
            self.session_id, self.sent_brief, self.allowed, self.outputs, self.tasks, self.browser = session, "", set(), set(), tasks.Tasks(), False
        await self.warm()

    async def usage(self):
        with contextlib.suppress(Exception):
            u = await self.client.get_context_usage()
            await self.send(t="usage", percent=u.get("percentage"))

    async def apply(self, old, new):
        """Use changed settings in the chat that is open."""
        async with self.connect_lock:
            if not self.client:
                return  # read at the next start
            if new["model"] != old["model"]:
                await self.client.set_model(new["model"])
            if new["mode"] != old["mode"]:
                await self.client.set_permission_mode(new["mode"])
            effort = new["effort"] != old["effort"] and not await self.set_effort(new["effort"])
        code = new["code"] != old["code"] and not (new["code"] and self.session_id)  # a chat that began without Code Mode never gets it
        if code or effort or new["connectors"] != old["connectors"]:  # fixed when Claude Code starts
            await self.restart()

    async def set_effort(self, effort):
        """In the chat that is open. False: this needs a new start, as for going back to the standard"""
        if effort:
            with contextlib.suppress(Exception):  # an older Claude Code does not know it, and the SDK has no function of its own for this request
                await self.client._query._send_control_request({"subtype": "apply_flag_settings", "settings": {"effortLevel": effort}})
                return True
        return False

    async def restart(self):
        """Start Claude Code again for this chat, with other settings or another account. After the answer that runs now, see complete() and ensure()."""
        self.stale = True
        async with self.connect_lock:
            if not self.client or self.open or self.running:
                return
            await self.disconnect()
        await self.warm()

    async def disconnect(self):
        """Close the chat's Claude Code. It can take 5 seconds to end, so nobody waits for it."""
        client, self.client = self.client, None
        if self.running:
            self.running = {}
            with contextlib.suppress(Exception):  # the pane was closed
                await self.show_work()

        async def close():
            with contextlib.suppress(Exception):
                await client.disconnect()
        if client:
            task = asyncio.create_task(close())
            CLOSING.add(task)
            task.add_done_callback(CLOSING.discard)

    # ---------- messages and answers ----------

    def hear(self, m, start):
        """A message of the user. While Claude works it joins the answer: Claude Code keeps it until the step that runs now
        is done, or, when it starts a skill, until the answer is complete. start: runs something in the background."""
        m["id"] = str(uuid.UUID(m["id"])) if m.get("id") else str(uuid.uuid4())
        self.unread[m["id"]] = m
        if self.open:
            start(self.join(m))
        else:
            self.open, self.first = True, m["id"]
            start(self.answer(m))

    async def answer(self, m):
        """Start one with this message. What Claude says comes in listen()."""
        try:
            self.begin()
            await self.write(m)
        except Exception as e:
            await self.complete(e)

    async def write(self, m):
        """Hand a message to Claude Code, in the order in which the user sent them."""
        async with self.write_lock:
            if m["id"] not in self.unread:
                return  # taken back meanwhile
            m["going"] = True
            files, context, skill = attached(m.get("files")), m.get("context") or {}, m.get("skill")
            if m["id"] == self.first:
                if starts := not self.client or self.stale or self.connect_lock.locked():
                    await self.send(t="waits", why="start")
                await self.ensure()
                if starts:
                    await self.send(t="waits")
            self.workbook = context.get("workbook") or self.workbook
            if context and (names := list(self.readable())):
                context["other_workbooks"] = names
            if files:
                context["attachments"] = [{"name": f.name, "path": str(f)} for f in files]
            about = f"<excel_context>\n{json.dumps(context, ensure_ascii=False)}\n</excel_context>" if context else ""
            brief = prefs.brief(self.workbook)
            if brief != self.sent_brief and context:
                about = f"<user_settings>\n{brief or '(all instructions and memories were deleted)'}\n</user_settings>\n{about}"
                self.sent_brief = brief
            text = GO_ON if m.get("go_on") else m["text"]
            # a skill is only recognised at the very start of a message
            say = f"/{skill} {text}\n\n{about}" if skill else f"{about}\n\n{text}".strip()
            say = await asyncio.to_thread(content, say, files) if files else say

            async def message():
                yield {"type": "user", "uuid": m["id"], "message": {"role": "user", "content": say}, "parent_tool_use_id": None}
            await self.client.query(message())
            m["there"] = True

    async def join(self, m):
        try:
            await self.write(m)
        except Exception as e:
            await self.send(t="error", text=str(e)[:600])
            await self.take_back([m["id"]])

    async def was_read(self, ids):
        if read := [i for i in ids if self.unread.pop(i, None)]:
            await self.send(t="read", ids=read)

    async def take_back(self, ids):
        """The user wants these messages back. One that Claude reads at this moment stays, and so does the one that the answer started with."""
        ids = [i for i in ids if i != self.first]
        back = [i for i in ids if i in self.unread and not self.unread[i].get("going")]
        for i in back:
            del self.unread[i]
        if gone := [i for i in ids if i in self.unread]:
            async with self.write_lock:
                for i in gone:
                    with contextlib.suppress(Exception):  # the SDK has no function of its own for this request
                        if (await self.client._query._send_control_request({"subtype": "cancel_async_message", "message_uuid": i})).get("cancelled") and self.unread.pop(i, None):
                            back.append(i)
        if back:
            await self.send(t="back", ids=back)
        if self.between and not self.unread:
            await self.complete()  # the next answer does not come any more

    def begin(self):
        self.stopped = False
        self.tasks.begin()
        self.planning = prefs.load()["edits"] == "plan"

    async def complete(self, error=None):
        """The answer is complete, or broken off. From here on a message starts a new one, and what Claude never read goes back."""
        if not self.open:
            return
        left, self.unread, self.open, self.between = list(self.unread), {}, False, None
        if error:
            await self.disconnect()
        with contextlib.suppress(Exception):  # the pane was closed
            if error:
                await self.send(t="error", text=str(error)[:600])
            if left:
                await self.send(t="back", ids=left)
            await self.send(t="done", session=self.session_id)
        if self.stale and self.client:
            behind(self.restart())  # now, so that the next message does not have to wait for it

    async def listen(self, client):
        """Everything that Claude Code says, as long as it runs. Also after an answer: when work in the background is done it goes on
        by itself. And when nobody reads, the SDK keeps 100 messages and then passes on nothing any more, not even a question."""
        error = None
        try:
            async for m in client.receive_messages():
                if self.client is client:
                    await self.take(m, client)
        except Exception as e:
            error = e
        if self.client is client:  # it has ended. The next message starts it again
            await self.disconnect()
            await self.complete(error)

    async def take(self, m, client):
        info = m.data if isinstance(m, SystemMessage) else {}
        starts = isinstance(m, (StreamEvent, AssistantMessage)) or info.get("status") == "requesting"
        if starts and not self.open:
            await self.excel_free()
            if self.client is not client:
                return
            if not self.open:
                self.open, self.first, self.stopped = True, None, False
                await self.send(t="goes_on")
        if starts or info.get("subtype") == "init":
            self.between = None
        await self.forward(m)
        if isinstance(m, ResultMessage) and self.open:
            if not self.unread:
                return await self.complete()
            self.between = mark = object()  # Claude Code goes on with what it kept
            self.begin()
            await self.send(t="next")
            behind(self.expect(mark))

    async def expect(self, mark):
        await asyncio.sleep(NEXT_WAIT)
        if self.between is mark:  # an older one does not say which messages it took into its answer
            await self.was_read([i for i, u in self.unread.items() if u.get("there")])
            await self.complete()

    async def excel_free(self):
        """The user can run auto tables while work goes on in the background. Claude only goes on after them: both would write in the workbook."""
        while self.runs or time.monotonic() - self.ran < 1:  # between two tables there is a moment without one
            await asyncio.sleep(.2)

    async def forward(self, m):
        await self.was_read((m.data.get("user_message_uuids") if isinstance(m, SystemMessage) else getattr(m, "user_message_uuids", None)) or [])
        if isinstance(m, StreamEvent):
            e = m.event
            if e.get("type") == "content_block_delta" and e["delta"].get("type") == "text_delta":
                await self.send(t="text", text=e["delta"]["text"])
            elif e.get("type") == "content_block_start":
                await self.send(t="block", kind=e["content_block"]["type"])
        elif isinstance(m, AssistantMessage):
            self.stopped = self.stopped or bool(m.error == "rate_limit" and self.full)  # Claude Code tells the limit only once, and answers this to every message after it
            for b in m.content:
                if isinstance(b, ToolUseBlock) and b.name in tasks.TOOLS:
                    self.tasks.ask(b.id, b.name, b.input)
                elif isinstance(b, ToolUseBlock) and b.name != "AskUserQuestion":
                    await self.send(t="tool", id=b.id, name=b.name.removeprefix("mcp__xl__"), input=b.input)
        elif isinstance(m, UserMessage) and isinstance(m.content, list):
            for b in m.content:
                if isinstance(b, ToolResultBlock) and b.tool_use_id in self.tasks.asked:
                    if self.tasks.answer(b.tool_use_id, str(b.content), b.is_error):
                        await self.send(t="tasks", items=self.tasks.view())
                elif isinstance(b, ToolResultBlock):
                    said = b.content if isinstance(b.content, str) else "".join(x.get("text") or "" for x in b.content or [])
                    if (found := background.STARTED.search(said)) and (work := self.running.get(found[1])):
                        work.tool, work.path = b.tool_use_id, found[2]
                        self.outputs.add(Path(work.path).resolve())
                        await self.show_work()
                    await self.send(t="tool_end", id=b.tool_use_id, error=bool(b.is_error))
        elif isinstance(m, SystemMessage) and m.subtype == "init":
            self.session_id = m.data.get("session_id")
        elif isinstance(m, SystemMessage) and m.subtype == "notification" and m.data.get("key") == "code-mode-opt-in":  # this chat does not use Code Mode
            await self.send(t="code", **without_code(m.data))
        elif isinstance(m, SystemMessage) and m.subtype == "api_retry":  # no status: the service was not reached at all
            await self.send(t="waits", why="busy" if m.data.get("error_status") else "offline")
        elif isinstance(m, SystemMessage) and m.subtype == "compact_boundary":
            self.sent_brief = ""  # the summary may have dropped the instructions: send them again
            await self.send(t="notice", text="The earlier part of this chat was summarised to make room.")
        elif isinstance(m, SystemMessage) and m.subtype == "task_notification" and m.data.get("task_id") in self.running:
            self.running[m.data["task_id"]].state = m.data.get("status")
        elif isinstance(m, SystemMessage) and m.subtype == "background_tasks_changed":
            was, self.running = self.running, {t["task_id"]: self.running.get(t["task_id"]) or background.Work(t) for t in m.data.get("tasks") or []}
            await self.show_work([w for i, w in was.items() if i not in self.running])
            if self.running and (not self.looking or self.looking.done()):
                self.looking = asyncio.create_task(self.look_at_work())
        elif isinstance(m, RateLimitEvent):
            r = m.rate_limit_info
            self.full = r if r.status == "rejected" else None
            if accounts.heard(self.account, r.raw):
                await show_accounts()
            if r.status == "allowed_warning":
                await self.send(t="limit", used=r.utilization, resets=r.resets_at)
        elif isinstance(m, ResultMessage):
            self.session_id = m.session_id
            if (m.origin or {}).get("kind") != "task-notification":  # that was not the answer to a message
                await self.was_read([self.first])  # /compact and the like name no message
            if m.is_error and self.stopped:
                await self.send(t="hit", account=self.account, kind=self.full.rate_limit_type, resets=self.full.resets_at)
            elif m.is_error and m.terminal_reason not in ("aborted_streaming", "aborted_tools"):
                await self.send(t="error", text=m.result or "; ".join(m.errors or []) or m.subtype)

    async def show_work(self, ended=()):
        await self.send(t="background", items=[w.view() for w in self.running.values()], ended=[{"id": w.id, "tool": w.tool, "state": w.state, "start": w.start} for w in ended])

    async def look_at_work(self):
        """The newest line of each, as long as something runs."""
        with contextlib.suppress(Exception):  # the pane was closed
            while self.running:
                if any(await asyncio.to_thread(lambda all: [w.look() for w in all], list(self.running.values()))):
                    await self.show_work()
                await asyncio.sleep(background.EVERY)

    async def stop_work(self, i):
        if self.client and i in self.running:
            try:
                await self.client.stop_task(i)
            except Exception as e:
                await self.send(t="error", text=str(e)[:400])

    async def go_remote(self):
        """Continue this chat in a Claude Code window with Remote Control, so the user can reach it from the phone.
        Remote Control only works for such a window; it gets the Excel tools from this server (see /mcp)."""
        await self.send(t="remote", on=True)  # closing the chat here takes a few seconds
        async with self.connect_lock:
            await self.disconnect()
            old, sid, self.account = self.session_id, self.session_id or str(uuid.uuid4()), accounts.in_use()
            await asyncio.to_thread(accounts.prepare, self.account)
            tools = self.tools()
            prompt, brief = (Path(__file__).parent / "prompt.md").read_text(encoding="utf-8"), prefs.brief(self.workbook)
            if brief:
                prompt += f"\n\n<user_settings>\n{brief}\n</user_settings>"
            config = HOME / "remote-mcp.json"
            config.write_text(json.dumps({"mcpServers": {"xl": {"type": "http", "url": f"http://localhost:{PORT}/mcp/",
                              "headers": {"Authorization": f"Bearer {TOKEN}"}}}}), encoding="utf-8")
            free = [f"mcp__xl__{t.name}" for t in tools if t.annotations and t.annotations.read_only_hint]
            deny = [f"{t}(**/{f})" for t in ("Read", "Edit") for f in (".env", "token_cache*.json", ".credentials.json", "databricks.bin")]
            command = [claude_path(), *(["--resume", old] if old else ["--session-id", sid]), "--remote-control", "Claude x Databricks",
                       "--mcp-config", str(config), "--strict-mcp-config", "--tools", "Skill,Read,Glob,Grep,AskUserQuestion",
                       "--allowedTools", ",".join(["Skill", *free]), "--system-prompt", prompt,
                       *(x for p in PLUGINS for x in ("--plugin-dir", str(p))),
                       "--settings", json.dumps({"enabledPlugins": PLUGINS_OFF, "permissions": {"deny": deny}, "env": {CODE: "0"}})]  # Remote Control does not work with Code Mode: the chat goes on without it
            manager = StreamableHTTPSessionManager(app=create_sdk_mcp_server("xl", tools=tools)["instance"], stateless=True, json_response=True)
            async with manager.run():
                self.remote = await asyncio.to_thread(subprocess.Popen, command, cwd=HOME, env=os.environ | accounts.env(self.account), creationflags=NEW_CONSOLE)
                Pane.on_remote = (self, manager)
                try:
                    while self.remote.poll() is None:
                        await asyncio.sleep(1)
                finally:
                    if self.remote.poll() is None:
                        self.remote.terminate()
                    self.remote, Pane.on_remote = None, None
                    config.unlink(missing_ok=True)
            self.session_id = sid if old or await asyncio.to_thread(transcript, sid) else None
        await self.send(t="remote", on=False, session=self.session_id)
        if self.session_id:
            await self.send(t="transcript", messages=await asyncio.to_thread(transcript, self.session_id))
        await self.warm()

    on_remote = None  # (pane, manager) while a chat is on Remote Control

    async def stop(self):
        await self.take_back(list(self.unread))  # first, or Claude Code would start with them
        for f, op, _ in list(self.waiting.values()):
            if op != "load_end" and not f.done():  # rows on their way into a table are finished, never left halfway
                f.set_result({"ok": False, "error": STOPPED})
        self.end_queries("run")
        if self.client and self.open and (self.unread or not self.between):
            await self.client.interrupt()


def typed(args):
    """What a step in the browser types, runs, opens or uploads, for the card. A batch has several steps."""
    steps = [a.get("input") or {} for a in args.get("actions") or [] if isinstance(a, dict)] or [args]
    found = [v if isinstance(v, str) else json.dumps(v, ensure_ascii=False) for s in steps for k in ("url", "action_summary", "text", "value", "paths") if (v := s.get(k)) not in (None, "")]
    return "\n".join(found)


def without_code(said):
    """Why a chat does not use Code Mode, in a few words for the menu. Claude Code says: "Code Mode (experimental) isn't available: for now ... Starting with ..." """
    why = said.get("code_mode_refusal")
    if not why:
        return {"old": True}  # it began without
    text = re.search(r"available: (?:for now )?(.+?)\.(?:\s|$)", said.get("text") or "")
    return {"why": "Needs Git for Windows on this computer" if why == "no_bash" else f"Not available: {text[1]}" if text else "Not available in this version of Claude Code"}


def caps(info):
    """Skills and models for the pane's menus. Skills come from this computer, plugins and the user's claude.ai account."""
    skills = []
    for c in info.get("commands") or []:
        name, names = c["name"], [c["name"], *(c.get("aliases") or [])]
        if c.get("builtin") or HIDDEN_SKILLS & {n.split(":")[-1] for n in names}:
            continue
        text = re.sub(r"\s*\(user\)$", "", c.get("description") or "")
        plugin = re.match(r"\(([^)]+)\)\s*", text)
        cloud = any(n.startswith("anthropic-skills:") for n in names)
        source = "claude.ai" if cloud else plugin[1] if plugin and ":" in name else "This computer"
        skills.append({"name": name, "label": name.split(":")[-1], "source": source,
                       "text": (text[plugin.end():] if plugin and source == plugin[1] else text)[:300]})
    return {"skills": skills, "models": [{"value": m["value"], "name": m["displayName"], "note": m.get("description") or "",
                                         "efforts": m.get("supportedEffortLevels") or []} for m in info.get("models") or []]}


@functools.cache
def user_name():
    """Who works on this computer, as Windows shows it. The workbook keeps it with each run of an auto table."""
    with contextlib.suppress(Exception):  # an account of this computer only, or the company network is out of reach
        import win32api
        if name := win32api.GetUserNameEx(3):  # NameDisplay
            return name
    return getpass.getuser()


# ---------- files in the chat ----------

IMAGES = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".gif": "image/gif", ".webp": "image/webp"}
FILE_MAX = 30 * 10**6


def attached(files):
    """The files of a message. The page only knows the names that this server gave it: folder/file."""
    out = []
    for f in files or []:
        path = (ATTACHED / f).resolve()
        if path.parent.parent != ATTACHED.resolve() or not path.is_file():
            raise RuntimeError("An attached file is gone. Attach it again.")
        out.append(path)
    return out


def there(path):
    """Is there a file or folder at a path that the user pasted? Not asked of another computer: that can take long, and Windows signs in there by itself."""
    with contextlib.suppress(OSError, ValueError):
        return path.startswith("\\\\") or os.path.exists(path)
    return False


def content(prompt, paths):
    """A message with files: Claude sees images at once, and the text has the path of everything. It goes last, a skill is only recognised there."""
    return [{"type": "image", "source": {"type": "base64", "media_type": IMAGES[p.suffix.lower()], "data": base64.b64encode(p.read_bytes()).decode()}}
            for p in paths if p.suffix.lower() in IMAGES] + [{"type": "text", "text": prompt}]


def picture(file):
    """An image for a sheet, as base64. Only from the working folder of the chats, where the attached files are too."""
    path = (HOME / file).resolve()
    if not file or not path.is_relative_to(HOME) or path.suffix.lower() not in IMAGES or not path.is_file():
        raise RuntimeError("Give file: the path of an image that the user attached, or that is in the working folder.")
    return base64.b64encode(path.read_bytes()).decode()


def tidy():
    """Attached files go after 60 days."""
    for f in ATTACHED.glob("*"):
        with contextlib.suppress(OSError):
            if time.time() - f.stat().st_mtime > 60 * 24 * 3600:
                shutil.rmtree(f)


# ---------- history ----------

CONTEXT = re.compile(r"\s*<(excel_context|user_settings|go_on)>.*?</\1>\s*", re.S)
COMMAND = re.compile(r"<command-name>(/[^<]*)</command-name>.*?<command-args>(.*?)</command-args>", re.S)


PASTED = re.compile(r'(?<!\S)"(?:[A-Za-z]:|\\\\[^\\"]+)\\(?:[^\\"]+\\)*([^\\"]+)\\?(?:"|$)')  # the path of a file, also one that Claude Code has cut off


def history():
    """The chats of before. A file in a title is its name, as in the chat."""
    return [{"id": s.session_id, "title": PASTED.sub(r"\1", CONTEXT.sub("", s.custom_title or s.first_prompt or s.summary))[:90] or "Attached file",
             "at": s.last_modified} for s in list_sessions(directory=str(HOME), limit=30)]


def joined(session_id):
    """Messages that were sent while Claude worked. Claude Code keeps them apart, and get_session_messages leaves them out:
    here they are by the message that they came after."""
    out, before = {}, None
    for e in sessions._build_conversation_chain(sessions._parse_transcript_entries(sessions._read_session_file(session_id, str(HOME)) or "")):
        a = e.get("attachment") or {}
        if a.get("type") == "queued_command" and a.get("commandMode") == "prompt":
            out.setdefault(before, []).append(a["prompt"])
        elif sessions._is_visible_message(e):
            before = e["uuid"]
    return out


def transcript(session_id):
    out, late = [], joined(session_id)
    for role, content in [x for m in get_session_messages(session_id, directory=str(HOME))
                          for x in [(m.type, m.message.get("content")), *(("user", c) for c in late.get(m.uuid, []))]]:
        blocks = [{"type": "text", "text": content}] if isinstance(content, str) else content or []
        text = "\n\n".join(b["text"] for b in blocks if b.get("type") == "text")
        files = []
        if role == "user":
            about = re.search(r"<excel_context>(.*?)</excel_context>", text, re.S)
            with contextlib.suppress(ValueError):
                files = about and json.loads(about[1]).get("attachments") or []
            command = COMMAND.search(text)
            text = f"/{command[1].split(':')[-1].lstrip('/')} {CONTEXT.sub('', command[2])}" if command else CONTEXT.sub("", text) if CONTEXT.search(text) else ""
        if text.strip() or files:
            out.append({"role": role, "text": text, "files": [{"name": f["name"], "id": "/".join(Path(f["path"]).parts[-2:])} for f in files]})
    return out


# ---------- web ----------

def local_only(headers):
    """Block other websites (and DNS rebinding) from reaching this server."""
    return headers.get("host") == f"localhost:{PORT}" and headers.get("origin") in (None, f"http://localhost:{PORT}")


@app.middleware("http")
async def guard(request, call_next):
    if not local_only(request.headers):
        return JSONResponse({"error": "forbidden"}, status_code=403)
    r = await call_next(request)
    r.headers["Cache-Control"] = "no-store"
    return r


async def remote_tools(scope, receive, send):
    """The Excel tools for the Claude Code window that holds the chat during Remote Control."""
    sent = dict(scope["headers"]).get(b"authorization", b"").decode()
    if not Pane.on_remote or not secrets.compare_digest(sent, f"Bearer {TOKEN}"):
        return await JSONResponse({"error": "forbidden"}, status_code=403)(scope, receive, send)
    await Pane.on_remote[1].handle_request(scope, receive, send)


app.mount("/mcp", remote_tools)


def idle():
    return [p for p in PANES if p.client and not p.open and not p.running and not p.connect_lock.locked()]


async def watch():
    """Tell the panes when the memory of this computer runs full, and that it is over. Goes on while one is open."""
    global watching
    try:
        for n in itertools.count():
            if not PANES:
                break
            if WATCH.look() or WATCH.level and n % 5 == 0:
                await asyncio.gather(*(p.show_computer() for p in PANES))
            await asyncio.sleep(computer.EVERY)
    finally:
        watching = None


@app.get("/")
def index():
    return HTMLResponse((PANE / "index.html").read_text(encoding="utf-8").replace("__TOKEN__", TOKEN))


@app.post("/attach")
async def attach(request: Request, name: str = "file"):
    """A file that the user puts in the chat. It stays on this computer; Claude gets it with the message."""
    if not secrets.compare_digest(request.headers.get("x-token", ""), TOKEN):
        return JSONResponse({"error": "forbidden"}, status_code=403)
    data = bytearray()
    async for part in request.stream():
        data += part
        if len(data) > FILE_MAX:
            return JSONResponse({"error": "too large"}, status_code=413)
    path = ATTACHED / secrets.token_hex(8) / (re.sub(r'[\\/:*?"<>|\x00-\x1f]', " ", name).strip(" .")[-100:] or "file")
    path.parent.mkdir(parents=True)
    path.write_bytes(data)
    return {"id": f"{path.parent.name}/{path.name}", "name": path.name}


@app.get("/attached/{folder}/{name}")
def show_attached(folder: str, name: str):
    """The small pictures in the chat."""
    try:
        path = attached([f"{folder}/{name}"])[0]
    except RuntimeError:
        path = None
    return FileResponse(path, media_type=IMAGES[path.suffix.lower()]) if path and path.suffix.lower() in IMAGES else JSONResponse({"error": "not found"}, status_code=404)


async def show_files():
    """Tell every pane which other workbooks are open, and which of them Claude can read."""
    for p in list(PANES):
        can = p.readable()
        with contextlib.suppress(Exception):  # closed at this moment
            await p.send(t="files", files=[{"name": n, "on": n in can} for n in sorted(p.others())])


@app.websocket("/ws")
async def socket(ws: WebSocket):
    if not local_only(ws.headers) or not ws.headers.get("origin") \
            or not secrets.compare_digest(ws.query_params.get("token", ""), TOKEN):
        await ws.close(code=4403)
        return
    await ws.accept()
    pane = Pane(ws)
    PANES.add(pane)
    global watching
    if computer.HERE and not watching:
        watching = asyncio.create_task(watch())
    held = (ROOT / "addin" / "x64" / "WebView2Loader.dll").open("rb")  # update.ps1 waits for this file. Excel holds it too, unless its .xll is a copy in another folder
    jobs = set()

    def start(coro):
        task = asyncio.create_task(coro)
        jobs.add(task)
        task.add_done_callback(jobs.discard)
        return task

    async def status():
        await pane.send(t="databricks", **connection.state())
        s = await asyncio.to_thread(claude_status)
        await pane.send(t="prefs", prefs=prefs.load())
        await pane.send(t="accounts", items=accounts.view())
        await pane.send(t="status", **s)
        if s["loggedIn"]:
            await pane.warm()

    async def set_up(p, account=None):
        """Follow the installation of Claude Code, or the sign-in to this account: how far it is, what it asks and why it failed."""
        async def downloaded():
            while True:
                await asyncio.sleep(1)
                newest = max((f.stat() for f in DOWNLOADS.glob("claude-*.exe")), key=lambda s: s.st_mtime, default=None)
                if newest:
                    await pane.send(t="setup", mb=newest.st_size // 10**6)
        size, said = None if account else start(downloaded()), ""
        while line := await asyncio.to_thread(p.stdout.readline):
            if link := re.search(r"https://\S+/oauth/\S+", line):
                await pane.send(t="setup", link=link[0])
            said = re.sub(r"\x1b\[[\d;]*m", "", line).rpartition("prompted > ")[2].strip() or said
        if size:
            size.cancel()
        failed = await asyncio.to_thread(p.wait)
        if p is helper and failed:  # not when the user has stopped it or started again
            await pane.send(t="setup", error=said or "It stopped without a reason.")
        elif p is helper and account:
            await arrived(account)
        elif p is helper:
            await status()
        if account and not accounts.listed(account):  # one that was to be added, and is not
            with contextlib.suppress(OSError):
                await asyncio.to_thread(accounts.delete, account)

    async def arrived(account):
        """The sign-in in the browser has worked."""
        global signed_in
        before = accounts.in_use()
        try:
            async with one_account:
                now = await asyncio.to_thread(accounts.signed_in, claude_path(), account)
        except Exception as e:
            return await pane.send(t="setup", error=str(e)[:300])
        if accounts.in_use() != before:
            go_on_with(now)
        elif now == before:
            signed_in = None
            await status()
            await show_status()  # also for the other panes, which can wait for this
        else:
            await show_accounts()
        await pane.send(t="signed", account=now, known=now != account)

    async def leave(m):
        try:
            await leave_account(m["account"], m["t"] == "account_remove")
        except Exception as e:
            await pane.send(t="account_error", account=m["account"], text=str(e)[:300])

    async def remote():
        try:
            await pane.go_remote()
        except Exception as e:
            await pane.send(t="remote", on=False, session=pane.session_id)
            await pane.send(t="error", text=f"Remote Control could not start. {str(e)[:300]}")

    async def call(m):
        """The auto tables tab: try a query, or run a saved one. And the connection screen."""
        run = m["op"] == "run"
        pane.jobs, pane.runs = pane.jobs + 1, pane.runs + run
        try:
            if run:
                r = await pane.load(m["job"], m["used"])
            elif m["op"] == "databricks":
                r = await pane.databricks(**m["with"])
            elif m["op"] == "exists":
                r = await asyncio.to_thread(there, m["path"])
            elif m["op"] == "columns":
                r = await pane.columns(m["sql"], m["params"], "form")
            else:
                r = await pane.examples(m["sql"], m["params"], 5000 if m.get("many") else 5)  # many: all names of a month table, to see that each has a row
            await pane.send(t="reply", rid=m["rid"], value=r)
        except Exception as e:
            sql = m.get("sql") or (m.get("job") or {}).get("sql") or ""
            wrapped = db.wrap(sql, "")[1] if m["op"] in ("columns", "examples") and not isinstance(e, db.SqlRejected) else 0
            await pane.send(t="reply", rid=m["rid"], error=explain(e, sql, wrapped) | {"stopped": str(e) == STOPPED})
        finally:
            pane.jobs, pane.runs = pane.jobs - 1, pane.runs - run
            if run:
                pane.ran = time.monotonic()

    async def news(again):
        """Which version is this, and is there a newer one? Without an answer from GitHub, only a user who asked hears about it."""
        global upgrading, left_over
        said, p, now = None, prefs.load(), update.state().get("state")
        if left_over:
            left_over = False
            upgrading = asyncio.create_task(upgrade())
            return
        if again or p["updates"]:
            asyncio.get_running_loop().run_in_executor(None, newest_claude)
        if now == "failed" or not now and (again or p["updates"]):
            await pane.send(t="version", **update.view())
            try:
                await asyncio.to_thread(update.check, again)
            except Exception:
                said = "GitHub could not be reached. Check the internet connection."
            else:
                said = None if update.latest else "This is the newest version."
                if update.latest and p["updates"] and not now and not update.view()["clone"] and update.latest["version"] != p["update_failed"]:
                    upgrading = asyncio.create_task(upgrade(later=True))
                    await asyncio.shield(upgrading)
        await pane.send(t="version", **update.view(), said=said if again else None)

    async def handle(m):
        global signed_in, helper, upgrading
        t = m["t"]
        if t == "answer":
            fut = next((p.waiting[m["id"]][0] for p in PANES if m["id"] in p.waiting), None)  # of this pane, or of one that reads this workbook
            if fut and not fut.done():
                fut.set_result(m["value"])
        elif t == "file":
            pane.workbook, old = m["name"], pane.workbook
            off = prefs.load()["files_off"]
            if old in off and pane.workbook not in off:  # saved under a new name: it stays closed for other chats
                prefs.save(files_off=[*off, pane.workbook])
            await show_files()
        elif t == "file_on":
            prefs.save(files_off=[n for n in prefs.load()["files_off"] if n != m["name"]] + ([] if m["on"] else [m["name"]]))
            await show_files()
        elif t == "prompt":
            pane.hear(m, start)
        elif t == "take_back":
            start(pane.take_back([m["id"]]))
        elif t == "stop":
            await pane.stop()
        elif t == "stop_work":
            start(pane.stop_work(m["id"]))
        elif t == "stop_check":
            pane.end_queries("form")
        elif t == "stop_sign_in":
            pane.end_queries("sign_in")
        elif t == "status":
            start(status())
        elif t == "install" or t == "login" and claude_path():
            end_helper()
            account = None if t == "install" else m.get("account") or accounts.in_use()  # "new", one of the list, or the one that the sign-in screen is about
            if account == "new":
                account = await asyncio.to_thread(accounts.new, HOME)
            elif account:
                await asyncio.to_thread(accounts.prepare, account)
            if account in (None, accounts.in_use()):
                signed_in = None
            helper = subprocess.Popen(INSTALL if t == "install" else [claude_path(), "auth", "login", *(["--console"] if m.get("console") else [])],
                                      env=os.environ | (accounts.env(account) if account else {}), stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8", errors="replace")
            pane.sign_in = helper if t == "login" else None
            start(set_up(helper, account))
        elif t == "code" and helper:  # the browser shows one when it cannot reach the sign-in on this computer
            helper.stdin.write("".join(m["code"].split()) + "\n")
            helper.stdin.flush()
        elif t == "stop_login":
            end_helper()
            if not m.get("quiet"):  # quiet: another account was to be added
                start(status())
        elif t == "account_use":
            go_on_with(m["account"])
        elif t in ("account_out", "account_remove"):
            start(leave(m))
        elif t == "account_look":
            start(look(pane))
        elif t == "call":
            start(call(m))
        elif t == "version":
            start(news(m.get("again")))
        elif t == "update" and update.latest and update.state().get("state") in (None, "failed", "waiting"):
            upgrading = asyncio.create_task(upgrade())  # goes on when this pane is closed
        elif t == "update_end":
            now = update.state()
            if now.get("state") == "failed" and now.get("to"):  # it was installed and did not work: not again, unless the user wants it
                prefs.save(update_failed=now["to"])
            update.clear()
            start(news(False))
        elif t in ("new", "open", "resume"):
            if t == "open":  # show the messages at once; restarting Claude Code takes a few seconds
                await pane.send(t="transcript", messages=await asyncio.to_thread(transcript, m["session"]))
            start(pane.switch(m.get("session")))
        elif t == "history":
            await pane.send(t="history", items=await asyncio.to_thread(history))
        elif t == "prefs":
            old, new = prefs.load(), prefs.save(**m["set"])
            pane.mode = new["mode"]
            pane.planning = pane.planning and new["edits"] == "plan"
            await pane.send(t="prefs", prefs=new)
            if "files" in m["set"]:
                await show_files()
            if not pane.remote:
                start(pane.apply(old, new))
        elif t == "browser":
            pane.browser = bool(m["on"])
            start(pane.restart())
        elif t == "remember":
            prefs.remember(m["text"])
            await pane.send(t="prefs", prefs=prefs.load())
        elif t == "forget":
            prefs.forget(m["id"])
            await pane.send(t="prefs", prefs=prefs.load())
        elif t == "computer":
            start(pane.show_computer())
        elif t == "close_idle":
            closed = idle()
            for p in closed:
                await p.disconnect()  # ensure() opens the chat again with the next message
            await pane.send(t="closed_idle", count=len(closed))
        elif t == "usage" and pane.client and not pane.open:
            start(pane.usage())
        elif t == "remote":
            if m["on"] and not pane.remote and not Pane.on_remote:
                start(remote())
            elif not m["on"] and pane.remote:
                pane.remote.terminate()

    try:
        while True:
            m = json.loads(await ws.receive_text())
            try:
                await handle(m)
            except Exception as e:
                await pane.send(t="error", text=str(e)[:400])
    except WebSocketDisconnect:
        pass
    finally:
        for f, *_ in pane.waiting.values():
            f.cancel()
        PANES.discard(pane)
        for f, _, via in [w for p in PANES for w in p.waiting.values()]:
            if via is pane and not f.done():
                f.set_result({"ok": False, "error": f"{pane.workbook} was closed"})
        held.close()
        pane.end_queries("run", "form", "sign_in")
        if helper and helper is pane.sign_in:
            end_helper()
        for j in jobs:
            j.cancel()
        await show_files()
        await pane.disconnect()


app.mount("/", StaticFiles(directory=PANE), name="pane")
threading.Thread(target=check_accounts, daemon=True).start()
threading.Thread(target=tidy, daemon=True).start()
threading.Thread(target=accounts.tidy, daemon=True).start()

if __name__ == "__main__":
    listen = []  # both addresses of "localhost", or Windows waits 2 seconds on the one that does not answer
    for family, address in ((net.AF_INET, "127.0.0.1"), (net.AF_INET6, "::1")):
        with contextlib.suppress(OSError):  # already running, or a computer without IPv6
            listen.append(net.create_server((address, PORT), family=family))
    if "--open" in sys.argv:  # the Start menu shortcut
        os.startfile("excel.exe")
    if not listen:
        sys.exit()
    if sys.stdout is None:  # pythonw has no console
        sys.stdout = sys.stderr = open(ROOT / "server.log", "w", encoding="utf-8", buffering=1)
    left_over = update.resume()
    uvicorn.Server(uvicorn.Config(app, log_level="warning")).run(sockets=listen)
