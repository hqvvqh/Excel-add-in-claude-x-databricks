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

    # every tool has its part in the pane, a picture for a sheet goes along as data, and only from the working folder
    page = (Path(main.__file__).parents[1] / "pane" / "edit.js").read_text("utf-8")
    assert {op for _, op, *_ in edits.TOOLS} == set(re.findall(r"^  ops\.(\w+) = ", page, re.M)), "edits.py and edit.js do not have the same operations"
    tools = {t.name: t for t in pane.tools()}
    assert all(set(needed) <= set(props) and tools[name].input_schema["properties"] == props for name, _, _, props, needed in edits.TOOLS)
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

    # an old chat: files come back with the message, and what is not from the user stays out
    say = lambda kind, content: type("Message", (), {"type": kind, "message": {"content": content}})
    about = '<excel_context>{"attachments": [{"name": "a.png", "path": "C:\\\\x\\\\attachments\\\\ab12\\\\a.png"}]}</excel_context>'
    main.get_session_messages = lambda *a, **k: [say("user", [{"type": "image"}, {"type": "text", "text": about + "\n\nSee this"}]), say("user", about), say("assistant", [{"type": "text", "text": "Yes"}]),
                                                 say("user", [{"type": "tool_result", "content": "x"}]), say("user", "<excel_context>{}</excel_context>\n\nNext"), say("user", "Caveat: not the user")]
    if sys.platform == "win32":
        assert [(m["role"], m["text"].strip(), [f["id"] for f in m["files"]]) for m in main.transcript("x")] == [("user", "See this", ["ab12/a.png"]), ("user", "", ["ab12/a.png"]), ("assistant", "Yes", []), ("user", "Next", [])], main.transcript("x")
    print("PASS")

asyncio.run(check())
