"""The assistant in a normal browser, on a made-up Excel at http://localhost:47831/mock:   python test/serve.py
With --demo also on a made-up Databricks, with made-up Claude accounts and without Claude Code: nothing leaves this computer."""
import os
import sys
import tempfile
import time
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "server"), str(ROOT / "test")]
DEMO = Path(tempfile.mkdtemp()) if "--demo" in sys.argv else None
if DEMO:
    import fake_databricks
    fake_databricks.start(DEMO / "databricks.bin")
    for k in [k for k in os.environ if k.startswith(("CLAUDE", "ANTHROPIC"))]:
        del os.environ[k]
    os.environ["CLAUDE_CONFIG_DIR"] = str(DEMO / ".claude")  # with the accounts of fake_claude.py
    import accounts
    accounts.PLACE = DEMO / "accounts"
    for folder, who in ((DEMO / ".claude", "team"), (accounts.PLACE / "a2", "pro"), (accounts.PLACE / "a3", "")):
        folder.mkdir(parents=True)
        if who:
            (folder / ".credentials.json").write_text(who)
    mail = "lan.nguyen@example.com"
    accounts.save({"use": "main", "accounts": [
        {"id": "main", "email": mail, "org": "Example Co", "org_id": "o1", "plan": "team", "out": False}, {"id": "a2", "email": mail, "org": "", "org_id": "o2", "plan": "pro", "out": False},
        {"id": "a3", "email": "lan@example.net", "org": "", "org_id": "o3", "plan": "max", "out": True}]})
    accounts.claude_path = lambda: None  # until its stand-in is there: main asks at once who is signed in
import main
import uvicorn

# Tests must never open a real Remote Control session on the user's account: start a window-less stand-in instead
real_popen = main.subprocess.Popen


def popen(args, **kw):
    if "--remote-control" in args:
        kw.pop("creationflags", None)
        args = [sys.executable, "-c", "import time; time.sleep(600)"]
    elif DEMO and args[0] == "claude":
        args = [sys.executable, str(ROOT / "test" / "fake_claude.py"), *args[1:]]
    return real_popen(args, **kw)


main.subprocess.Popen = popen
main.newest_claude = lambda: None  # nor change the Claude Code of this computer
if DEMO:
    main.claude_path = accounts.claude_path = lambda: "claude"
    main.prefs.FILE = DEMO / "prefs.json"
    main.READ_ROOTS[0] = main.ATTACHED = DEMO / "attachments"
    main.update.REPO, main.update.WORK, main.update.STATE = "http://localhost:9", DEMO / ".update", DEMO / ".update" / "state.json"  # no question to GitHub
    main.user_name = lambda: "Lan Nguyen"

    async def warm(pane):
        await pane.send(t="caps", skills=[], models=[])
    main.Pane.warm = warm

    def full(percent, hours):
        return {"utilization": percent, "resets_at": time.strftime("%Y-%m-%dT%H:%M:%S+00:00", time.gmtime(time.time() + 3600 * hours))}

    async def look(pane):
        for account, *n in (("main", 37, 62, 5), ("a2", 12, 8, 2)):
            if accounts.old(account, main.USED_AGE):
                accounts.told(account, {"rate_limits": {"five_hour": full(n[0], 2), "seven_day": full(n[1], 80), "seven_day_sonnet": full(n[2], 80)}})
                await main.show_accounts()
    main.look = look
from fastapi.responses import HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from starlette.routing import Mount, Route


def mock_page(request):
    html = main.index().body.decode()
    return HTMLResponse(html.replace('<script src="bridge.js">', '<script src="test/mock-excel.js"></script><script src="bridge.js">'))


def change_fake(request):
    """What the made-up Databricks does from now on, e.g. /fake?says=nothing. See the class Databricks there."""
    for k, v in request.query_params.items():
        setattr(fake_databricks.fake, k, {"True": True, "False": False}.get(v, v))
    return HTMLResponse("ok")


async def use_tool(request):
    """What Claude would do in the pane of a workbook: /tool?in=Sales.xlsx&name=excel_read with the input as JSON in the body. Gives what Claude gets back."""
    pane = next(p for p in main.PANES if p.workbook == request.query_params["in"])
    tool = next(t for t in pane.tools() if t.name == request.query_params["name"])
    return JSONResponse(await tool.handler(await request.json()))


main.app.router.routes[:0] = [Route("/mock", mock_page), Route("/tool", use_tool, methods=["POST"]), *([Route("/fake", change_fake)] if DEMO else []),
                              Mount("/test", StaticFiles(directory=ROOT / "test"))]
if __name__ == "__main__":
    uvicorn.run(main.app, host="127.0.0.1", port=main.PORT, log_level="warning")
