"""Real Claude session against a scripted pane. Start test/serve.py first."""
import asyncio
import json
import re
import sys
import time
import urllib.request
import websockets

BASE = "localhost:47831"
token = re.search(r'name="token" content="([^"]+)"', urllib.request.urlopen(f"http://{BASE}/").read().decode()).group(1)


async def ask(ws, text, answer, timeout=150):
    t0, out, tools, first = time.time(), "", [], None
    await ws.send(json.dumps({"t": "prompt", "text": text, "context": {"workbook": "T.xlsx", "active_sheet": "Data", "selection": ["Data!A1:B3"], "today": "2026-12-23"}}))
    while True:
        m = json.loads(await asyncio.wait_for(ws.recv(), timeout))
        if m["t"] == "text":
            first = first or time.time() - t0
            out += m["text"]
        elif m["t"] == "tool":
            tools.append((m["name"], m["input"]))
        elif m["t"] == "tool_end" and m["error"]:
            tools.append(("ERROR", m["id"]))
        elif m["t"] == "excel":
            await ws.send(json.dumps({"t": "answer", "id": m["id"], "value": answer(m["op"], m["args"])}))
        elif m["t"] == "error":
            print("ERROR", m["text"])
        elif m["t"] == "done":
            print(f"\n### {text}\n[{time.time()-t0:.0f}s, first text {first or 0:.0f}s] tools:", json.dumps(tools, ensure_ascii=False)[:1500], "\n" + out)
            return m["session"]


def answer(op, a):
    if op == "read":
        return {"ok": True, "value": {"address": "Data!A1:B3", "values": [["Store", "Sales"], ["A01", 120], ["A02", 80]], "formulas": {}}}
    return {"ok": True, "value": {"written": True, "address": "Data!B4", "errors": [], "first_rows": [[200]]}}


async def main():
    for origin, tok, want in [("https://evil.com", token, False), (f"http://{BASE}", "wrong", False)]:
        try:
            async with websockets.connect(f"ws://{BASE}/ws?token={tok}", origin=origin):
                raise SystemExit("SECURITY: connection accepted")
        except websockets.exceptions.InvalidStatus as e:
            print("refused", origin, e.response.status_code)
    async with websockets.connect(f"ws://{BASE}/ws?token={token}", origin=f"http://{BASE}", max_size=None) as ws:
        await ws.send(json.dumps({"t": "status"}))
        s = json.loads(await ws.recv())
        print({k: v for k, v in s.items() if k != "email"})
        for q in sys.argv[1:]:
            await ask(ws, q, answer)

asyncio.run(main())
