"""Run with pythonw: starting a chat must not open a terminal window. Writes the result to the file given."""
import asyncio, ctypes, sys, time
from pathlib import Path
out = Path(sys.argv[1])
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import main
u = ctypes.windll.user32


def terminals():
    found = set()

    @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
    def each(h, _):
        c = ctypes.create_unicode_buffer(80)
        u.GetClassNameW(ctypes.c_void_p(h), c, 80)
        if u.IsWindowVisible(ctypes.c_void_p(h)) and c.value in ("CASCADIA_HOSTING_WINDOW_CLASS", "ConsoleWindowClass"):
            found.add(h)
        return True
    u.EnumWindows(each, 0)
    return found


async def go():
    before, new = terminals(), set()
    c = main.ClaudeSDKClient(main.ClaudeAgentOptions(cli_path=main.claude_path(), cwd=main.HOME, tools=main.TOOLS, allowed_tools=["Bash", "PowerShell"], strict_mcp_config=True, settings=main.json.dumps({"enabledPlugins": main.PLUGINS_OFF})))
    task = asyncio.create_task(run(c))
    while not task.done():
        new |= terminals() - before
        await asyncio.sleep(0.2)
    out.write_text(f"{'FAIL' if new else 'PASS'} new terminal windows: {len(new)}, open before: {len(before)}, answer: {task.result()}")


async def run(c):
    await c.connect()
    await c.query("Use the Bash tool to run: date +%s%N | md5sum   Then repeat the output exactly.")
    text = []
    async for m in c.receive_response():
        if isinstance(m, main.UserMessage) and isinstance(m.content, list):
            text += ["ran: " + str(b.content)[:60] for b in m.content if isinstance(b, main.ToolResultBlock)]
    await c.disconnect()
    return text

try:
    asyncio.run(go())
except Exception as e:
    out.write_text(f"ERROR {e!r}")
