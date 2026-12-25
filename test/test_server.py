"""python test/test_server.py   (offline)
Who may talk to the assistant: only its own page, and for the Excel tools only the Claude Code window that has the token."""
import asyncio
import json
import sys
import urllib.error
import urllib.request
from pathlib import Path

import uvicorn
import websockets
from claude_agent_sdk import create_sdk_mcp_server, tool

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import main

PORT, OWN = 47839, f"localhost:{main.PORT}"  # another port than the real one, which may be running
bad = []


def ask(path, body=None, host=OWN, **head):
    r = urllib.request.Request(f"http://127.0.0.1:{PORT}{path}", json.dumps(body).encode() if body else None, {"host": host, **head})
    try:
        with urllib.request.urlopen(r, timeout=10) as f:
            return f.status, f.read().decode(), f.headers
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode(), e.headers
    except ConnectionError:  # Windows, when the assistant refuses before it has read the whole request
        return 403, "", {}


async def check(what, want, path, *args, **kw):
    code, text, head = await asyncio.to_thread(ask, path, *args, **kw)
    if code != want:
        bad.append(f"{what}: {code}, expected {want}: {text[:200]}")
    return text, head


async def page(what, let_in, token=main.TOKEN, origin=f"http://{OWN}", host=OWN):
    try:
        async with websockets.connect(f"ws://{host}/ws?token={token}", host="127.0.0.1", port=PORT, origin=origin, proxy=None):
            got = True
    except websockets.exceptions.InvalidStatus:
        got = False
    if got != let_in:
        bad.append(f"{what}: {'let in' if got else 'refused'}")


@tool("hello", "Say hello", {"name": str})
async def hello(a):
    return {"content": [{"type": "text", "text": "hi " + a["name"]}]}


async def go():
    async def idle(self):  # do not start Claude Code
        pass
    main.Pane.warm, main.claude_status = idle, lambda: {"installed": False, "loggedIn": False}
    server = uvicorn.Server(uvicorn.Config(main.app, host="127.0.0.1", port=PORT, log_level="error"))
    running = asyncio.create_task(server.serve())
    while not server.started:
        await asyncio.sleep(.05)

    text, head = await check("the page", 200, "/")
    if main.TOKEN not in text or head["Cache-Control"] != "no-store":
        bad.append("the page has no token, or may be cached")
    for f in ("app.js", "connect.js", "app.css"):
        await check(f, 200, f"/{f}")
    await check("from another website", 403, "/", origin="https://evil.test")
    await check("under another name", 403, "/", host="evil.test")
    for path in ("/../home/prefs.json", "/..%2fhome%2fprefs.json", "/..%5chome%5cprefs.json", "/home/prefs.json", "/docs", "/openapi.json"):
        await check(path, 404, path)

    await page("its own page", True)
    await page("a wrong token", False, token="wrong")
    await page("another website with the token", False, origin="https://evil.test")
    await page("a program without a page", False, origin=None)
    await page("another name", False, host="evil.test")

    tools = main.StreamableHTTPSessionManager(app=create_sdk_mcp_server("xl", tools=[hello])["instance"], stateless=True, json_response=True)
    mine = {"content-type": "application/json", "accept": "application/json, text/event-stream", "authorization": f"Bearer {main.TOKEN}"}
    call = {"jsonrpc": "2.0", "id": 3, "method": "tools/call", "params": {"name": "hello", "arguments": {"name": "Ada"}}}
    await check("Excel tools while no chat is on Remote Control", 403, "/mcp/", call, **mine)
    async with tools.run():
        main.Pane.on_remote = (None, tools)
        await check("Excel tools with a wrong token", 403, "/mcp/", call, **mine | {"authorization": "Bearer wrong"})
        await check("Excel tools without a token", 403, "/mcp/", call, **mine | {"authorization": ""})
        text, _ = await check("Excel tools", 200, "/mcp/", call, **mine)
        if "hi Ada" not in text:
            bad.append(f"Excel tools: {text[:200]}")
        main.Pane.on_remote = None
    server.should_exit = True
    await running
    print("\n".join(["FAIL", *bad]) if bad else "PASS")
    sys.exit(bool(bad))

asyncio.run(go())
