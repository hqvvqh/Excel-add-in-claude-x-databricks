"""python test/test_accounts.py   (offline)
Several Claude accounts: adding, switching, signing out and removing one, how much is used, and going on in the same chat after a limit.
A small program stands in for the sign-in of Claude Code. The last part uses the real Claude Code on a made-up Claude, where it is installed."""
import asyncio
import json
import os
import subprocess
import sys
import tempfile
import time
import types
import uuid
from pathlib import Path

HERE, WORK = Path(__file__).resolve().parent, Path(tempfile.mkdtemp())
MAIN = WORK / "own .claude"
for k in [k for k in os.environ if k.startswith(("CLAUDE", "ANTHROPIC"))]:
    del os.environ[k]
os.environ |= {"CLAUDE_CONFIG_DIR": str(MAIN), "ANTHROPIC_API_KEY": "of-this-computer", "NO_PROXY": "127.0.0.1,localhost"}
sys.path[:0] = [str(HERE.parent / "server"), str(HERE)]
import accounts
accounts.PLACE = WORK / "place"
real_path, accounts.claude_path = accounts.claude_path(), lambda: None  # so nothing starts by itself
import uvicorn
import websockets
import main
from claude_agent_sdk.types import AssistantMessage, RateLimitEvent, RateLimitInfo, ResultMessage, TextBlock

PORT, OWN = 47837, f"localhost:{main.PORT}"
bad, popen, sdk = [], subprocess.Popen, main.ClaudeSDKClient


def stand_in(args, **kw):
    return popen([sys.executable, "-X", "utf8", str(HERE / "fake_claude.py"), *args[1:]] if args[0] == "claude" else args, **kw)


def eq(what, is_, want):
    if is_ != want:
        bad.append(f"{what}\n  is   {is_}\n  want {want}")


def rows():
    return [(a["name"], a["email"], "in use" if a["use"] else "out" if a["out"] else "") for a in accounts.view()]


class Fake:
    """Stands in for Claude Code: knows with which account it was started, and what it was asked"""
    all, script, usage = [], [], {}

    def __init__(self, options):
        self.options, self.heard, self.open, self.asked = options, [], False, asyncio.Queue()
        self.account = Path(options.env.get("CLAUDE_CONFIG_DIR", "main")).name
        self._query = types.SimpleNamespace(_send_control_request=self.ask)

    async def connect(self):
        Fake.all.append(self)
        self.open = True

    async def disconnect(self):
        self.open = False
        self.asked.put_nowait(None)

    async def __aenter__(self):
        await self.connect()
        return self

    async def __aexit__(self, *_):
        await self.disconnect()

    async def get_server_info(self):
        return {"commands": [], "account": {"tokenSource": "none"} if Fake.usage.get(self.account) == "ended" else {"email": "x"}}

    async def ask(self, request):
        self.heard.append(request["subtype"])
        return Fake.usage.get(self.account) or {"rate_limits": None}

    async def query(self, messages):
        async for m in messages:
            self.heard.append(m["message"]["content"])
        self.asked.put_nowait(Fake.script.pop(0))

    async def receive_messages(self):
        while (said := await self.asked.get()) is not None:
            for m in said:
                if callable(m):
                    await m()
                else:
                    yield m


def window(percent, hours=1):
    return {"utilization": percent, "resets_at": time.strftime("%Y-%m-%dT%H:%M:%S.123456+00:00", time.gmtime(time.time() + 3600 * hours))}


def limit(status, **more):
    raw = {"status": status, "rateLimitType": "five_hour", "resetsAt": 1900000000, **more}
    return RateLimitEvent(RateLimitInfo(status=status, resets_at=1900000000, rate_limit_type="five_hour", raw=raw), str(uuid.uuid4()), "s1")


def result(text="", error=False):
    return ResultMessage(subtype="success", duration_ms=1, duration_api_ms=1, is_error=error, num_turns=1, session_id="s1", result=text)


FULL = [limit("rejected"), AssistantMessage([TextBlock("You've hit your 5-hour limit")], "<synthetic>", error="rate_limit"), result("You've hit your 5-hour limit", True)]


async def answered(pane):
    async with asyncio.timeout(60):
        while pane.open:
            await asyncio.sleep(.02)


async def page_tests():
    main.claude_path = accounts.claude_path = lambda: "claude"
    main.subprocess.Popen, main.ClaudeSDKClient = stand_in, Fake
    main.HOME = WORK / "home"
    main.HOME.mkdir()
    main.prefs.FILE = WORK / "prefs.json"
    chat = MAIN / "projects" / "p" / "old chat.jsonl"
    chat.parent.mkdir(parents=True)
    chat.write_text("{}", encoding="utf-8")
    (MAIN / "skills" / "monthly").mkdir(parents=True)
    (MAIN / "skills" / "monthly" / "SKILL.md").write_text("x", encoding="utf-8")
    (MAIN / ".credentials.json").write_text("team")
    (MAIN / "CLAUDE.md").write_text("Rule", encoding="utf-8")
    (MAIN / "settings.json").write_text(json.dumps({"cleanupPeriodDays": 900, "apiKeyHelper": "x", "env": {"ANTHROPIC_API_KEY": "k", "MORE": "1"}}), encoding="utf-8")
    (MAIN / ".claude.json").write_text(json.dumps({"hasCompletedOnboarding": True, "oauthAccount": {"private": 1}, "projects": {str(main.HOME): {"hasTrustDialogAccepted": True}, "/other": {"hasTrustDialogAccepted": True}}}))

    server = uvicorn.Server(uvicorn.Config(main.app, port=PORT, log_level="error"))
    running = asyncio.create_task(server.serve())
    while not server.started:
        await asyncio.sleep(0.05)
    page = lambda: websockets.connect(f"ws://{OWN}/ws?token={main.TOKEN}", host="127.0.0.1", port=PORT, origin=f"http://{OWN}", proxy=None)
    say = lambda ws, **m: ws.send(json.dumps(m))

    async def until(ws, what, wanted):
        try:
            async with asyncio.timeout(20):
                while not wanted(m := json.loads(await ws.recv())):
                    pass
                return m
        except TimeoutError:
            bad.append(f"{what}: no answer")
            return {}

    async def calm(there, what):
        for _ in range(200):
            if there():
                return
            await asyncio.sleep(.05)
        bad.append(f"{what}: did not come")

    async def add(ws, code, account="new"):
        await say(ws, t="login", account=account)
        await until(ws, f"link for {code}", lambda m: "link" in m)
        await say(ws, t="code", code=code)
        return await until(ws, f"signed in as {code}", lambda m: m["t"] == "signed" or m["t"] == "setup" and "error" in m)
    is_ = lambda t: lambda m: m["t"] == t

    async with page() as ws, page() as second:
        # a user who had one account: nothing changes, and it gets a name
        Fake.usage["main"] = {"rate_limits_available": True, "rate_limits": {"five_hour": window(37), "seven_day": window(61.6, 90), "seven_day_opus": None, "seven_day_sonnet": {"utilization": None, "resets_at": None},
                              "model_scoped": [{"display_name": "Fable", **window(4)}], "extra_usage": {"is_enabled": False, "utilization": None}, "something_new": 5}}
        await say(ws, t="status")
        eq("signed in", (await until(ws, "status", is_("status")))["loggedIn"], True)
        eq("the account of this computer", rows(), [("Team plan, Example Co", "lan.nguyen@example.com", "in use")])
        first = await until(ws, "how much is used", lambda m: m["t"] == "accounts" and m["items"][0]["limits"])
        eq("the limits", [(x["name"], x["percent"], round((x["resets"] - time.time()) / 3600)) for x in first["items"][0]["limits"]], [("5-hour limit", 37, 1), ("Weekly limit", 62, 90), ("Weekly limit, Fable", 4, 1)])
        eq("its own folder is not asked for", ("CLAUDE_CONFIG_DIR" in Fake.all[0].options.env, "ANTHROPIC_API_KEY" in Fake.all[0].options.env), (False, False))
        await say(second, t="status")
        await until(second, "the second pane", is_("caps"))
        eq("not asked again by a second pane", [c.heard for c in Fake.all], [["get_usage"], []])

        # another plan on the same email
        eq("cancelled", (await add(ws, "wrong"))["error"], "Login failed.")
        await calm(lambda: not [f for f in accounts.PLACE.glob("*") if f.is_dir()], "nothing is left of it")
        got = await add(ws, "pro")
        pro = got.get("account")
        eq("added, and not in use yet", (got["known"], rows()), (False, [("Team plan, Example Co", "lan.nguyen@example.com", "in use"), ("Pro plan, personal", "lan.nguyen@example.com", "")]))
        folder = accounts.PLACE / pro
        eq("the same chats and skills", [(folder / p).exists() for p in ("projects/p/old chat.jsonl", "skills/monthly/SKILL.md", "plugins", "tasks")], [True] * 4)
        eq("the same settings, without the key", json.loads((folder / "settings.json").read_text(encoding="utf-8")), {"cleanupPeriodDays": 900, "env": {"MORE": "1"}})
        eq("the instructions", (folder / "CLAUDE.md").read_text(encoding="utf-8"), "Rule")
        eq("what the user has answered already", json.loads((folder / ".claude.json").read_text()), {"hasCompletedOnboarding": True, "projects": {str(main.HOME): {"hasTrustDialogAccepted": True}}})
        eq("the same one again", ((await add(ws, "pro")), len(accounts.view()), len([f for f in accounts.PLACE.glob("*") if f.is_dir()])), ({"t": "signed", "account": pro, "known": True}, 2, 1))
        eq("the one in use again", ((await add(ws, "team")), len(accounts.view())), ({"t": "signed", "account": "main", "known": True}, 2))

        # a limit in the middle of the work, then on with the other plan
        for p in main.PANES:
            await p.ensure()
        Fake.script[:] = [[limit("allowed", unifiedWindows={"five_hour": {"utilization": .97, "resetsAt": 1900000000}, "seven_day": {"utilization": .62, "resetsAt": 1900000000}}), *FULL], FULL[1:]]
        Fake.usage[pro] = {"rate_limits": {"five_hour": window(12)}}
        await say(ws, t="prompt", text="Make the report", context={"workbook": "Sales.xlsx"})
        now = await until(ws, "how full it is", lambda m: m["t"] == "accounts" and m["items"][0]["limits"][0]["percent"] == 100)
        eq("its limits", [(x["kind"], x["percent"]) for x in (now.get("items") or [{"limits": []}])[0]["limits"]], [("five_hour", 100), ("seven_day", 62), ("model Fable", 4)])
        eq("the limit is reached", await until(ws, "limit", lambda m: m["t"] in ("hit", "error")), {"t": "hit", "account": "main", "kind": "five_hour", "resets": 1900000000})
        await until(ws, "its end", is_("done"))
        await say(ws, t="prompt", text="Try again", context={"workbook": "Sales.xlsx"})  # Claude Code does not tell the limit a second time
        eq("the limit is still reached", (await until(ws, "limit again", lambda m: m["t"] in ("hit", "error")))["t"], "hit")
        await until(ws, "its end", is_("done"))

        async def busy():  # the other pane works while the account changes
            await say(ws, t="account_use", account=pro)
            await say(ws, t="prompt", text="", go_on=True, context={"workbook": "Sales.xlsx"})
            await asyncio.sleep(.5)
        Fake.script[:] = [[busy, result("ok")], [result("ok")], [result("ok")]]
        old = [p.client for p in main.PANES]
        await say(second, t="prompt", text="In the other pane", context={"workbook": "Costs.xlsx"})
        await until(second, "the answer of the other pane", is_("done"))
        await until(ws, "going on", is_("done"))
        mine, other = sorted(main.PANES, key=lambda p: p.workbook != "Sales.xlsx")
        eq("on with the other account, in the same chat", (mine.client.account, mine.client.options.resume, mine.client.options.env["ANTHROPIC_API_KEY"]), (pro, "s1", ""))
        eq("told to go on", ["<go_on>" in str(h) and "excel_context" in str(h) for h in mine.client.heard if h != "get_usage"], [True])
        eq("the answer that ran was not cut off", ["In the other pane" in str(c.heard) for c in old].count(True), 1)
        await calm(lambda: other.client and other.client.account == pro, "the new one starts as soon as that answer is complete")
        await say(second, t="prompt", text="Next", context={"workbook": "Costs.xlsx"})
        await until(second, "the next answer there", is_("done"))
        eq("and goes on with the new one after it", (other.client.account, "Next" in str(other.client.heard)), (pro, True))
        await calm(lambda: not any(c.open for c in old), "the old ones are closed")
        eq("in use", rows()[1][2], "in use")

        # who looks at the usage
        Fake.usage["main"] = {"rate_limits": {"five_hour": window(3)}}
        accounts.used["main"]["at"] = 0
        n = len(Fake.all)
        await say(ws, t="account_look")
        m = await until(ws, "usage of the other one", lambda m: m["t"] == "accounts" and m["items"][0]["limits"][0]["percent"] == 3)
        eq("the one in use too", m["items"][1]["limits"][0]["percent"], 12)
        await calm(lambda: not main.looking.locked(), "looking ends")
        eq("one Claude Code for some seconds, that keeps the old chats", [(c.account, c.open, c.options.setting_sources) for c in Fake.all[n:]], [("main", False, ["user"])])
        await say(ws, t="account_look")
        await calm(lambda: not main.looking.locked(), "looking again")
        eq("not again so soon", len(Fake.all), n + 1)

        # signing out and removing
        Fake.script[:] = [[lambda: asyncio.sleep(1), result("ok")]]
        await say(ws, t="prompt", text="Work", context={"workbook": "Sales.xlsx"})
        await calm(lambda: any(p.open for p in main.PANES), "Claude works")
        await say(ws, t="account_out", account=pro)
        eq("not while Claude works", (await until(ws, "refused", is_("account_error")))["text"], "Claude is still working with this account. Wait until it is done, or stop it.")
        await until(ws, "its end", is_("done"))
        await say(ws, t="account_out", account=pro)
        await until(ws, "signed out", lambda m: m["t"] == "status" and m.get("account") == "main")
        eq("on with the one that is left", (rows(), (folder / ".credentials.json").exists()), ([("Team plan, Example Co", "lan.nguyen@example.com", "in use"), ("Pro plan, personal", "lan.nguyen@example.com", "out")], False))
        await calm(lambda: all(p.client and p.client.account == "main" for p in main.PANES), "the chats are ready again")
        eq("signed in again", ((await add(ws, "pro", pro)), rows()[1][2]), ({"t": "signed", "account": pro, "known": False}, ""))
        await say(ws, t="account_remove", account=pro)
        await until(ws, "removed", lambda m: m["t"] == "accounts" and len(m["items"]) == 1)
        eq("nothing is left of it", (folder.exists(), [f.name for f in accounts.PLACE.glob("*")]), (False, ["accounts.json"]))
        eq("the chats and skills stay", (chat.exists(), (MAIN / "skills" / "monthly" / "SKILL.md").exists()), (True, True))

        # the main one leaves the list too, and its folder stays
        two = (await add(ws, "max"))["account"]
        await say(ws, t="account_remove", account="main")
        await until(ws, "the main one removed", lambda m: m["t"] == "status" and m.get("account") == two)
        eq("only the other one", (rows(), chat.exists(), (MAIN / "settings.json").exists()), ([("Max plan, personal", "lan@example.net", "in use")], True, True))
        eq("the main one comes back", ((await add(ws, "team"))["known"], rows()), (False, [("Max plan, personal", "lan@example.net", "in use"), ("Team plan, Example Co", "lan.nguyen@example.com", "")]))
        three = accounts.view()[1]["id"]

        # the last one signs out: the sign-in screen, for the account that was in use
        await say(ws, t="account_out", account=three)
        await until(ws, "signed out", lambda m: m["t"] == "accounts" and [a["out"] for a in m["items"]] == [False, True])
        await say(ws, t="account_out", account=two)
        eq("nobody is signed in", (await until(ws, "sign-in screen", is_("status")))["loggedIn"], False)
        eq("each can sign in again", rows(), [("Max plan, personal", "lan@example.net", "in use"), ("Team plan, Example Co", "lan.nguyen@example.com", "out")])
        await say(ws, t="login")
        await until(ws, "link", lambda m: "link" in m)
        await say(ws, t="code", code="max")
        eq("signed in on that screen", (await until(ws, "status", is_("status")))["loggedIn"], True)
        Fake.usage[two] = "ended"
        accounts.used.clear()
        await say(ws, t="account_use", account=three)
        eq("one that is signed out can be chosen, and asks for the sign-in", (await until(ws, "status", lambda m: m["t"] == "status" and m["account"] == three))["loggedIn"], False)
        await say(ws, t="account_look")
        await until(ws, "a sign-in that has ended", lambda m: m["t"] == "accounts" and all(a["out"] for a in m["items"]))

        # a sign-in that is given up
        await say(ws, t="login", account="new")
        await until(ws, "link", lambda m: "link" in m)
        await say(ws, t="stop_login", quiet=True)
        await calm(lambda: len([f for f in accounts.PLACE.glob("*") if f.is_dir()]) == 2, "its folder goes")
    server.should_exit = True
    await running
    main.subprocess.Popen, main.ClaudeSDKClient = popen, sdk

    # uninstalling: signed out, links away, chats there
    r = subprocess.run([sys.executable, "-X", "utf8", str(HERE.parent / "server" / "accounts.py")], capture_output=True, text=True, encoding="utf-8",
                       env=os.environ | {"HOME": str(WORK), "USERPROFILE": str(WORK), "PATH": ""})
    eq("nothing to remove", (r.returncode, r.stdout, r.stderr), (0, "", ""))
    accounts.PLACE.rename(WORK / ".claude-x-databricks")
    r = subprocess.run([sys.executable, "-X", "utf8", str(HERE.parent / "server" / "accounts.py")], capture_output=True, text=True, encoding="utf-8",
                       env=os.environ | {"HOME": str(WORK), "USERPROFILE": str(WORK), "PATH": ""})
    eq("uninstalled", (r.returncode, r.stderr, (WORK / ".claude-x-databricks").exists(), chat.exists(), (MAIN / "skills" / "monthly" / "SKILL.md").exists()), (0, "", False, True, True))


async def real_test():
    """The real Claude Code: a limit in the middle of the work, and on with another account in the same chat"""
    from fastapi import FastAPI, Request
    from fastapi.responses import JSONResponse, StreamingResponse
    api, script, heard, full = FastAPI(), [], [], [False]

    @api.post("/v1/messages")
    async def messages(r: Request):
        body, who = await r.json(), (r.headers.get("authorization") or "")[-5:]
        if full[0] and who == "-MAIN":
            reset = str(int(time.time()) + 7200)
            return JSONResponse({"type": "error", "error": {"type": "rate_limit_error", "message": "This request would exceed your account's rate limit."}}, status_code=429, headers={
                "x-should-retry": "false", "retry-after": "7200", **{f"anthropic-ratelimit-unified-{k}": v for k, v in {
                    "status": "rejected", "reset": reset, "representative-claim": "five_hour", "5h-status": "rejected", "5h-reset": reset, "5h-utilization": "1.0", "overage-status": "rejected"}.items()}})
        if body.get("tools"):
            heard.append((who, json.dumps(body["messages"], ensure_ascii=False)))
        blocks = script.pop(0) if body.get("tools") and script else ["done"]

        async def out():
            event = lambda t, **k: f"event: {t}\ndata: {json.dumps({'type': t, **k})}\n\n"
            yield event("message_start", message={"id": f"msg_{uuid.uuid4().hex}", "type": "message", "role": "assistant", "model": body["model"], "content": [], "stop_reason": None, "stop_sequence": None, "usage": {"input_tokens": 9, "output_tokens": 1}})
            for i, b in enumerate(blocks):
                text = isinstance(b, str)
                yield event("content_block_start", index=i, content_block={"type": "text", "text": ""} if text else {"type": "tool_use", "id": f"toolu_{uuid.uuid4().hex[:20]}", "name": b[0], "input": {}})
                yield event("content_block_delta", index=i, delta={"type": "text_delta", "text": b} if text else {"type": "input_json_delta", "partial_json": json.dumps(b[1])})
                yield event("content_block_stop", index=i)
                full[0] = full[0] or not text and b[1].get("subject") == "Compare"
            yield event("message_delta", delta={"stop_reason": "end_turn" if isinstance(blocks[-1], str) else "tool_use", "stop_sequence": None}, usage={"output_tokens": 5})
            yield event("message_stop")
        return StreamingResponse(out(), media_type="text/event-stream")

    @api.api_route("/{path:path}", methods=["GET", "POST", "HEAD"])
    async def rest(path: str):
        return JSONResponse({"input_tokens": 10} if "count" in path else {})

    server = uvicorn.Server(uvicorn.Config(api, host="127.0.0.1", port=0, log_level="error"))
    serving = asyncio.create_task(server.serve())
    while not server.started:
        await asyncio.sleep(.05)
    os.environ |= {"ANTHROPIC_BASE_URL": f"http://127.0.0.1:{server.servers[0].sockets[0].getsockname()[1]}", "CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC": "1"}
    del os.environ["ANTHROPIC_API_KEY"]
    main.claude_path = lambda: real_path
    accounts.PLACE, env = WORK / "real", accounts.env
    accounts.env = lambda a=None: env(a) | {"CLAUDE_CODE_OAUTH_TOKEN": f"sk-ant-oat01-{'MAIN' if (a or accounts.in_use()) == 'main' else 'OTHER'}"}  # in place of a sign-in
    accounts.used.clear()
    (MAIN / ".credentials.json").unlink(missing_ok=True)
    (MAIN / "settings.json").write_text("{}")
    accounts.keep("main", {"loggedIn": True, "email": "lan.nguyen@example.com", "orgId": "o1", "orgName": "Example Co", "subscriptionType": "team"})
    accounts.PLACE.mkdir(exist_ok=True)
    other = accounts.new(main.HOME)
    accounts.keep(other, {"loggedIn": True, "email": "lan.nguyen@example.com", "orgId": "o2", "orgName": "x", "subscriptionType": "pro"})
    pane, got = main.Pane(None), []

    async def send(**m):
        got.append(m)
    pane.send = send
    main.PANES.add(pane)
    make = lambda *names: [("TaskCreate", {"subject": n, "description": n}) for n in names]
    say = lambda **m: pane.hear({"id": str(uuid.uuid4()), "context": {"workbook": "Sales.xlsx"}, **m}, asyncio.create_task)
    script[:] = [make("Load", "Write", "Compare")]
    say(text="Make the report")
    await answered(pane)
    eq("real: the limit", [{k: v for k, v in m.items() if k != "resets"} for m in got if m["t"] in ("hit", "error")], [{"t": "hit", "account": "main", "kind": "five_hour"}])
    eq("real: the ring is full", [(x["kind"], x["percent"]) for x in accounts.view()[0]["limits"]], [("five_hour", 100)])
    sid = pane.session_id
    script[:] = [[("TaskUpdate", {"taskId": "1", "status": "completed"})], ["All done"]]
    main.go_on_with(other)
    say(text="", go_on=True)
    await answered(pane)
    eq("real: no error, the same chat", ([m for m in got if m["t"] == "error"], pane.session_id), ([], sid))
    who, history = heard[-1]
    eq("real: the other account got the whole chat", (who, "Make the report" in history, "Go on from where you stopped" in history), ("OTHER", True, True))
    eq("real: the task list went along", [(t["text"], t["state"]) for t in ([m["items"] for m in got if m["t"] == "tasks"] or [[]])[-1]], [("Load", "completed"), ("Write", "pending"), ("Compare", "pending")])
    eq("real: going on is not shown as a message of the user", [m["text"].strip() for m in main.transcript(sid) if m["role"] == "user"], ["Make the report"])
    main.go_on_with("main")
    full[0] = False
    script[:] = [["Back again"]]
    say(text="And back")
    await answered(pane)
    eq("real: and back", (heard[-1][0], pane.session_id), ("-MAIN", sid))
    main.PANES.discard(pane)
    await pane.disconnect()
    await asyncio.gather(*main.CLOSING, *main.BEHIND, return_exceptions=True)
    await asyncio.to_thread(accounts.delete, other)
    eq("real: the chat is still there", bool(main.transcript(sid)), True)
    server.should_exit = True
    await serving


async def go():
    await page_tests()
    if real_path:
        await real_test()
    print("\n".join(["FAIL", *bad]) if bad else f"PASS{'' if real_path else ' (without the real Claude Code)'}")
    sys.stdout.flush()
    os._exit(bool(bad))

asyncio.run(go())
