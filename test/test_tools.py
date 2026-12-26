"""python test/test_tools.py   What Claude asks for is what the pane gets. Offline: a stand-in for Databricks and for the pane."""
import asyncio
import json
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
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
    assert next(a["job"] for op, a in got if op == "load_start") == job, got
    got.clear()
    r = await tool.handler({**job, "keys": []})
    assert r.get("is_error") and "needs 'keys'" in r["content"][0]["text"] and not got, r
    print("PASS")

asyncio.run(check())
