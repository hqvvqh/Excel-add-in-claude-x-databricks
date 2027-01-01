"""python test/test_tools.py   What Claude asks for is what the pane gets. Offline: a stand-in for Databricks and for the pane."""
import asyncio
import base64
import json
import re
import sys
import tempfile
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import edits
import main


class Data:
    def query(self, sql, limit, params=(), off=None):
        return ["month", "net"], ["date", "number"], [[46296, 5]], False


async def check():
    main.warehouse, pane, got = Data(), main.Pane(None), []

    async def excel(op, **args):
        got.append((op, args))
        return {"params": [], "load_end": {"written": True}}.get(op)
    pane.excel = excel
    tool = next(t for t in pane.tools() if t.name == "databricks_to_excel")
    assert "mode" in tool.input_schema["required"], "a new table that loses its history must be a choice, not a default"
    job = {"sql": "select month, net", "name": "Net sales", "mode": "key", "keys": ["month"]}
    r = await tool.handler(dict(job))
    assert not r.get("is_error") and json.loads(r["content"][0]["text"]) == {"written": True}, r
    start = next(a for op, a in got if op == "load_start")
    assert start["job"] == job and start["by"] == main.user_name() != "", got
    got.clear()
    r = await tool.handler({**job, "keys": []})
    assert r.get("is_error") and "needs 'keys'" in r["content"][0]["text"] and not got, r

    # auto ranges: each query runs for the period to compare with, the rows go to the pane, and only the numbers of the check come back
    got.clear()
    said, sent = {"saved": True, "ranges": [{"name": "Net sales", "check": {"compared": 4, "same": 4}}]}, []

    async def excel2(op, **args):
        got.append((op, args))
        return {"params": [{"name": "from_date", "type": "date", "value": "2026-12-01"}, {"name": "store", "type": "text", "value": "01"}], "range_save": dict(said)}.get(op)

    async def send(**m):
        sent.append(m)
    pane.excel, pane.send = excel2, send
    save = next(t for t in pane.tools() if t.name == "auto_range_save")
    month = {"name": "Net sales", "sql": "select 1", "kind": "month_table", "address": "Monthly!A4:E11", "columns": {"month": "month", "group": "", "name": "store", "value": "net"}, "names_in": ["A"]}
    lines = {"name": "Orders", "sql": "select 2", "kind": "list", "address": "Data!A1:F9", "map": {"net": "Net sales"}}
    r = await save.handler({"ranges": [month, lines], "check_period": {"from_date": "2026-11-01"}})
    back = json.loads(r["content"][0]["text"])
    assert not r.get("is_error") and back["saved"] and back["checked_with"][0]["value"] == "2026-11-01" and "46296" not in r["content"][0]["text"], r
    starts = sorted((a for op, a in got if op == "load_start"), key=lambda a: a["job"]["name"])  # the queries run at the same time
    assert [a["job"]["kind"] for a in starts] == ["months", "list"] and starts[0]["job"] == {"name": "Net sales", "sql": "select 1", "ref": "Monthly!A4:E11", "kind": "months", "cols": {"month": "month", "name": "store", "value": "net"}, "names": ["A"], "year": None, "roll": None}, starts
    assert starts[1]["job"]["map"] == {"net": "Net sales"} and [p["value"] for p in starts[0]["used"]] == ["2026-11-01", "01"], starts
    assert got[-1] == ("range_save", {"loads": [a["load"] for a in starts]}) and not any(op == "load_end" for op, _ in got) and not sent, got

    def half(sql, *args):
        if sql == "select 2":
            raise RuntimeError("No such table")
        return Data().query(sql, *args)
    main.warehouse.query = half
    got.clear()
    r = await save.handler({"ranges": [month, lines]})
    assert r.get("is_error") and "No such table" in r["content"][0]["text"] and [m["op"] for m in sent] == ["load_drop"] and not any(op == "range_save" for op, _ in got), (r, sent)
    got.clear()
    r = await save.handler({"ranges": [{**month, "columns": {"month": "month"}}]})
    assert r.get("is_error") and "needs 'columns'" in r["content"][0]["text"] and not got, r
    pane.excel = excel

    # every tool has its part in the pane, a picture for a sheet goes along as data, and only from the working folder
    for file, listed in (("edit.js", edits.TOOLS), ("check.js", edits.LOOKS)):
        page = (Path(main.__file__).parents[1] / "pane" / file).read_text("utf-8")
        assert {op for _, op, *_ in listed} == set(re.findall(r"^  ops\.(\w+) = ", page, re.M)) - {"rows"}, f"edits.py and {file} do not have the same operations"  # rows: for excel_compare in another workbook
    tools = {t.name: t for t in pane.tools()}
    assert all(set(needed) <= set(props) and tools[name].input_schema["properties"] == props for name, _, _, props, needed in edits.TOOLS)
    assert {t.name for t in tools.values() if t.annotations and t.annotations.read_only_hint} >= {"excel_calculate", "excel_trace", "excel_check"} and tools["excel_compare"].input_schema["required"] == ["left", "right"]
    with tempfile.TemporaryDirectory() as tmp:
        main.HOME = Path(tmp).resolve()
        main.ATTACHED = main.HOME / "attachments"
        logo, secret, notes = main.ATTACHED / "ab12" / "Logo.PNG", main.HOME.parent / "x.png", main.ATTACHED / "cd34" / "notes.csv"
        for f in (logo, notes):
            f.parent.mkdir(parents=True)
            f.write_bytes(b"data")
        got.clear()
        await tools["excel_shape"].handler({"action": "add_picture", "file": str(logo), "cells": "A1"})
        assert got == [("shape", {"action": "add_picture", "cells": "A1", "data": base64.b64encode(b"data").decode()})], got
        for bad in ("", str(secret), "../x.png", str(notes)):
            assert (await tools["excel_shape"].handler({"action": "add_picture", "file": bad})).get("is_error"), bad

        # the files of a message: images as images, the text last
        paths = main.attached(["ab12/Logo.PNG", "cd34/notes.csv"])
        assert [b["type"] for b in main.content("/skill x", paths)] == ["image", "text"] and main.content("/skill x", paths)[-1]["text"] == "/skill x"
        for bad in ("../prefs.json", "ab12/../../prefs.json", "ab12", "ab12/none.png", str(secret)):
            try:
                main.attached([bad])
            except RuntimeError:
                continue
            raise AssertionError(bad)
        # a file in the title of an old chat is its name, also when Claude Code cut the path off; code stays as it is
        for text, title in ((r'copy "C:\Users\lan\My files\Budget.xlsx" here', "copy Budget.xlsx here"), (r'"\\server\share\2026\"', "2026"), (r'sum "D:\Reports\Nov…', "sum Nov…"), (r'read("C:\x\a.csv")', r'read("C:\x\a.csv")')):
            assert main.PASTED.sub(r"\1", text) == title, (text, main.PASTED.sub(r"\1", text))
        # is there a file at a path that was pasted? Another computer is not asked
        assert [main.there(str(p)) for p in (logo, logo.parent, logo.parent / "none.png", "\0")] + [main.there(r"\\no-such-server\share\a.xlsx")] == [True, True, False, False, True]

    # a picture of a sheet or an attached file is twice in a message of Claude Code, and may not end the chat
    class Client:
        def __init__(self, options):
            self.options = options

        async def connect(self):
            pass

        async def get_server_info(self):
            return {}

    async def nothing(**m):
        pass
    main.ClaudeSDKClient, main.claude_path, pane.send = Client, lambda: "claude", nothing
    await pane.connect()
    assert pane.client.options.max_buffer_size > 2 * main.FILE_MAX * 4 / 3, pane.client.options.max_buffer_size

    # the sign-in of scripts: a tool only where a team shares a connection. Stop ends the wait for the browser
    names = lambda: [t.name for t in pane.tools()]
    assert ("databricks_script_sign_in" in names()) == bool(main.TEAM)
    team, main.TEAM, renew, busy = main.TEAM, Path("."), main.connection.renew_team, []
    sign_in = next(t for t in pane.tools() if t.name == "databricks_script_sign_in").handler
    main.connection.renew_team = lambda: None
    assert "Run the script again" in (await sign_in({}))["content"][0]["text"]

    def fails():
        raise RuntimeError("no access")
    main.connection.renew_team = fails
    r = await sign_in({})
    assert r["is_error"] and "no access" in r["content"][0]["text"], r
    main.connection.renew_team = lambda: busy.append(1) or __import__("time").sleep(1)
    waits = asyncio.ensure_future(sign_in({}))
    while not busy:
        await asyncio.sleep(.01)
    pane.end_queries("run")
    r = await asyncio.wait_for(waits, .5)
    assert r["is_error"] and main.STOPPED in r["content"][0]["text"], r
    main.TEAM, main.connection.renew_team = team, renew

    # Code Mode: in the settings, where Claude Code wants it. Switching starts a chat again, but not one that has begun without it
    prefs, main.prefs.load, used = main.prefs.load, lambda: dict(main.prefs.DEFAULT), []
    code = lambda: json.loads(pane.client.options.settings)["env"][main.CODE]
    pane.disconnect = pane.warm = lambda: asyncio.sleep(0, used.append(1))
    await pane.connect()
    assert code() == "1", "on at first"
    on, off = main.prefs.DEFAULT, main.prefs.DEFAULT | {"code": False}
    main.prefs.load = lambda: dict(off)
    await pane.connect()
    assert code() == "0", "off"
    for chat, old, new, again in ((None, off, on, True), ("s1", off, on, False), ("s1", on, off, True), ("s1", on, on, False)):
        pane.session_id, used[:] = chat, []
        await pane.apply(old, new)
        assert bool(used) == again, (chat, old["code"], new["code"], used)
    # the browser: without Code Mode, and only in this chat
    main.prefs.load, chrome = (lambda: dict(on)), lambda: (code(), pane.client.options.extra_args)
    await pane.connect()
    assert chrome() == ("1", {"no-chrome": None}), chrome()
    pane.browser = True
    await pane.connect()
    assert chrome() == ("0", {"chrome": None}), chrome()
    await pane.switch("s2")
    assert not pane.browser
    from claude_agent_sdk.types import PermissionRuleValue, PermissionUpdate, ToolPermissionContext
    site = [PermissionUpdate(type="addRules", rules=[PermissionRuleValue("ClaudeInChromeDomain", "example.com")], behavior="allow", destination="session")]
    ctx = ToolPermissionContext(suggestions=site, description="Allow Claude in Chrome to click and type on example.com?")
    batch = {"actions": [{"name": "navigate", "input": {"url": "https://example.com", "tabId": 1}}, {"name": "computer", "input": {"action": "type", "text": "42"}}]}
    seen, real_ask = [], pane.ask
    for answer, want in (({"allow": True}, (True, None)), ({"allow": True, "always": True}, (True, site)), ({"allow": False}, (False, None)), (None, (False, None))):
        async def ask(t, **m):
            seen.append(m)
            return answer
        pane.ask = ask
        r = await pane.on_permission(main.WEB + "browser_batch", batch, ctx)
        assert (r.behavior == "allow", getattr(r, "updated_permissions", None)) == want, r
    assert seen[0] == {"title": "Use example.com in your browser?", "note": "Claude wants to click and type on example.com.", "code": "https://example.com\n42", "yes": "Allow", "same": "example.com"}, seen[0]
    pane.ask = real_ask

    pane.session_id, main.prefs.load, told = None, prefs, []

    async def tell(**m):
        told.append(m)
    pane.send = tell
    says = lambda **m: pane.forward(main.SystemMessage("notification", {"key": "code-mode-opt-in", **m}))
    await says(text="Code Mode is on, but this session isn't using it, so it continues with the ordinary tools.")
    await says(code_mode_refusal="no_bash", text="Code Mode (experimental) isn't available: for now it needs Git for Windows (Bash) on Windows. Starting with the ordinary tools.")
    await says(code_mode_refusal="policy", text="Code Mode (experimental) isn't available: your organization's settings don't allow it. Starting with the ordinary tools.")
    await says(code_mode_refusal="new", text="Something else")
    await pane.forward(main.SystemMessage("notification", {"key": "other", "text": "x"}))
    assert told == [{"t": "code", "old": True}, {"t": "code", "why": "Needs Git for Windows on this computer"}, {"t": "code", "why": "Not available: your organization's settings don't allow it"},
                    {"t": "code", "why": "Not available in this version of Claude Code"}], told

    # an old chat: files come back with the message, and what is not from the user stays out
    say = lambda kind, content: type("Message", (), {"type": kind, "uuid": "", "message": {"content": content}})
    about = '<excel_context>{"attachments": [{"name": "a.png", "path": "C:\\\\x\\\\attachments\\\\ab12\\\\a.png"}]}</excel_context>'
    main.get_session_messages = lambda *a, **k: [say("user", [{"type": "image"}, {"type": "text", "text": about + "\n\nSee this"}]), say("user", about), say("assistant", [{"type": "text", "text": "Yes"}]),
                                                 say("user", [{"type": "tool_result", "content": "x"}]), say("user", "<excel_context>{}</excel_context>\n\nNext"), say("user", "Caveat: not the user")]
    if sys.platform == "win32":
        assert [(m["role"], m["text"].strip(), [f["id"] for f in m["files"]]) for m in main.transcript("x")] == [("user", "See this", ["ab12/a.png"]), ("user", "", ["ab12/a.png"]), ("assistant", "Yes", []), ("user", "Next", [])], main.transcript("x")
    print("PASS")

asyncio.run(check())
