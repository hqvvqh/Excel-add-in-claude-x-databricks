"""The assistant in a normal browser, on a made-up Excel at http://localhost:47831/mock:   python test/serve.py
With --demo also on a made-up Databricks, and without Claude Code: the pane as a new user sees it, nothing leaves this computer."""
import sys
import tempfile
from pathlib import Path
ROOT = Path(__file__).resolve().parents[1]
sys.path[:0] = [str(ROOT / "server"), str(ROOT / "test")]
DEMO = Path(tempfile.mkdtemp()) if "--demo" in sys.argv else None
if DEMO:
    import fake_databricks
    fake_databricks.start(DEMO / "databricks.bin")
import main
import uvicorn

# Tests must never open a real Remote Control session on the user's account: start a window-less stand-in instead
real_popen = main.subprocess.Popen


def popen(args, **kw):
    if "--remote-control" in args:
        kw.pop("creationflags", None)
        args = [sys.executable, "-c", "import time; time.sleep(600)"]
    return real_popen(args, **kw)


main.subprocess.Popen = popen
main.newest_claude = lambda: None  # nor change the Claude Code of this computer
if DEMO:
    main.prefs.FILE = DEMO / "prefs.json"
    main.READ_ROOTS[0] = main.ATTACHED = DEMO / "attachments"
    main.update.REPO, main.update.WORK, main.update.STATE = "http://localhost:9", DEMO / ".update", DEMO / ".update" / "state.json"  # no question to GitHub
    main.claude_status = lambda: {"installed": True, "version": "0", "loggedIn": True}  # also where the real one is signed out
    main.user_name = lambda: "Lan Nguyen"

    async def warm(pane):
        await pane.send(t="caps", skills=[], models=[])
    main.Pane.warm = warm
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
