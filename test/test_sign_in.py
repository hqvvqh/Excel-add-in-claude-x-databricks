"""python test/test_sign_in.py   (offline)
Installing Claude Code and signing in to Claude from the pane, without a window. A small program stands in for both."""
import asyncio
import json
import subprocess
import sys
import tempfile
from pathlib import Path

import uvicorn
import websockets

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import accounts
WORK = Path(tempfile.mkdtemp())
accounts.PLACE = WORK / "accounts"
import main

PORT, OWN = 47838, f"localhost:{main.PORT}"
LOGIN = """import sys
print('Opening browser to sign in\\u2026\\nIf the browser did not open, visit: https://claude.example/cai/oauth/authorize?code=true&state=a', flush=True)
print('Paste code here if prompted > ', end='', flush=True)
if sys.stdin.readline().strip() != 'good#code': sys.exit(print('Login failed: That code was not accepted.') or 1)
open(sys.argv[1], 'w').close(); print('Login successful.')"""
STATUS = "import json, os, sys; print(json.dumps({'loggedIn': os.path.exists(sys.argv[1]), 'email': 'lan.nguyen@example.com', 'subscriptionType': 'pro'}))"
INSTALL = "import sys, time; open(sys.argv[1], 'wb').write(b'x' * 3_000_000); time.sleep(2.5); print('\\x1b[31mNo connection\\x1b[0m'); sys.exit(1)"
started, bad, popen = [], [], subprocess.Popen


def stand_in(args, **kw):
    if "login" in args:
        args = [sys.executable, "-X", "utf8", "-c", LOGIN, str(WORK / "signed-in")]
    elif "status" in args:
        args = [sys.executable, "-c", STATUS, str(WORK / "signed-in")]
    started.append(popen(args, **kw))
    return started[-1]


main.subprocess.Popen = stand_in
main.INSTALL = [sys.executable, "-c", INSTALL, str(WORK / "claude-9.9.9.exe")]
main.DOWNLOADS = WORK
main.claude_path = lambda: "claude"
main.claude_status = lambda: {"installed": True, "version": "9", "loggedIn": (WORK / "signed-in").exists()}


async def warm(pane):
    pass
main.Pane.warm = warm


async def go():
    server = uvicorn.Server(uvicorn.Config(main.app, port=PORT, log_level="error"))
    running = asyncio.create_task(server.serve())
    while not server.started:
        await asyncio.sleep(0.05)
    page = lambda: websockets.connect(f"ws://{OWN}/ws?token={main.TOKEN}", host="127.0.0.1", port=PORT, origin=f"http://{OWN}", proxy=None)

    async def until(ws, what, wanted):
        """The first message of the assistant that is wanted"""
        try:
            async with asyncio.timeout(15):
                while not wanted(m := json.loads(await ws.recv())):
                    pass
                return m
        except TimeoutError:
            bad.append(f"{what}: no answer")
            return {}
    say = lambda ws, **m: ws.send(json.dumps(m))
    is_status, link, error = lambda m: m["t"] == "status", lambda m: "link" in m, lambda m: m["t"] == "setup" and "error" in m

    async with page() as ws:
        await say(ws, t="install")
        if (await until(ws, "size of the download", lambda m: "mb" in m)).get("mb") != 3:
            bad.append("size of the download")
        if (m := await until(ws, "installation fails", error)).get("error") != "No connection":
            bad.append(f"installation fails: {m}")
        await say(ws, t="login")
        if "https://claude.example/cai/oauth/authorize?code=true&state=a" != (m := await until(ws, "link", link)).get("link"):
            bad.append(f"link: {m}")
        await say(ws, t="code", code=" wrong\n")
        if (m := await until(ws, "wrong code", error)).get("error") != "Login failed: That code was not accepted.":
            bad.append(f"wrong code: {m}")
        await say(ws, t="login")
        await until(ws, "second link", link)
        await say(ws, t="stop_login")
        if (m := await until(ws, "cancelled", lambda m: is_status(m) or error(m))).get("loggedIn") is not False:
            bad.append(f"cancelled: {m}")
        await say(ws, t="login")
        await until(ws, "third link", link)
        await say(ws, t="code", code="good#code ")
        if not (m := await until(ws, "right code", lambda m: is_status(m) or error(m))).get("loggedIn"):
            bad.append(f"right code: {m}")
        await say(ws, t="login")
        await until(ws, "fourth link", link)
    for _ in range(50):  # the pane is closed: nothing goes on waiting for the browser
        if all(p.poll() is not None for p in started):
            break
        await asyncio.sleep(0.1)
    else:
        bad.append("a sign-in goes on after the pane is closed")
    server.should_exit = True
    await running
    print("\n".join(["FAIL", *bad]) if bad else "PASS")
    sys.exit(bool(bad))

asyncio.run(go())
