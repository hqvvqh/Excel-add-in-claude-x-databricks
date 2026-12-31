"""Work in the background: the newest line that it printed, and Claude who goes on by itself.   python test/test_background.py   (offline)
The same with the real Claude Code is in test_busy.py."""
import asyncio
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import background
import main
from claude_agent_sdk import AssistantMessage, ResultMessage, SystemMessage, TextBlock, ToolResultBlock, UserMessage


def eq(what, is_, want):
    assert is_ == want, f"{what}\n  is   {is_}\n  want {want}"


# where it prints, on Windows too. In a command that took too long there is something before it
for said, want in (
    (r"Command running in background with ID: b1x. Output is being written to: C:\Users\Lan Nguyen\AppData\Local\Temp\claude\C--x\s1\tasks\b1x.output. You will be notified when it completes.", ("b1x", r"C:\Users\Lan Nguyen\AppData\Local\Temp\claude\C--x\s1\tasks\b1x.output")),
    ("row 1\nCommand did not complete within its 120s timeout and was moved to the background (ID: b2). Output is being written to: /tmp/tasks/b2.output. You will be", ("b2", "/tmp/tasks/b2.output")),
    ("Output is being written to: /home/x/other.output.", None), ("ID: b3. Output is being written to: /home/x/other.output.", None)):
    found = background.STARTED.search(said)
    eq(said[:40], found and found.groups(), want)

folder = tempfile.TemporaryDirectory()
file = Path(folder.name) / "b1.output"
w = background.Work({"task_id": "b1", "description": "Reading", "start_time": 5})
eq("no file yet", (w.look(), w.view()), (False, {"id": "b1", "tool": None, "text": "Reading", "start": 5, "last": "", "at": None}))
w.path = str(file)
eq("nothing printed", (w.look(), w.last), (False, ""))
for text, last in (("Store 1 of 31\nStore 2 of 31\n", "Store 2 of 31"), ("10%\r20%\r\x1b[32m30% done\x1b[0m\r", "30% done"), ("\n\n", "30% done"), ("Đọc xong cửa hàng 3\n", "Đọc xong cửa hàng 3"), ("x" * 9000 + "\nlast " + "y" * 500, "last " + "y" * 195)):
    with file.open("a", encoding="utf-8", newline="") as f:  # it stays open while the script runs
        f.write(text)
        f.flush()
        eq(f"new: {last[:20]}", (w.look(), w.last, time.time() * 1000 - w.at < 5000), (True, last, True))
        eq("nothing new", w.look(), False)


def result(origin=None):
    return ResultMessage(subtype="success", duration_ms=1, duration_api_ms=1, is_error=False, num_turns=1, session_id="s1", result="x", origin=origin and {"kind": origin})


OWN, says = "task-notification", lambda t: AssistantMessage([TextBlock(t)], "x")
tasks = lambda *ids: SystemMessage("background_tasks_changed", {"tasks": [{"task_id": i, "description": f"Work {i}", "start_time": 1} for i in ids]})
ended = lambda i, how: SystemMessage("task_notification", {"task_id": i, "status": how})
asks, init = SystemMessage("status", {"status": "requesting"}), SystemMessage("init", {"subtype": "init", "session_id": "s1"})


class Claude:
    """Stands in for Claude Code"""
    def __init__(self):
        self.said, self.heard, self.stopped = asyncio.Queue(), [], []

    async def query(self, messages):
        self.heard += [m["message"]["content"] async for m in messages]

    async def receive_messages(self):
        while (m := await self.said.get()) is not None:
            if isinstance(m, Exception):
                raise m
            yield m

    async def stop_task(self, i):
        self.stopped.append(i)

    async def disconnect(self):
        self.said.put_nowait(None)


async def check():
    main.NEXT_WAIT, background.EVERY = .3, .05
    pane, got = main.Pane(None), []

    async def send(**m):
        got.append(m)
    pane.send = send

    async def says_(*all):
        for m in all:
            pane.client.said.put_nowait(m)
        await asyncio.sleep(.05)

    def start():
        got.clear()
        pane.client = Claude()
        return asyncio.create_task(pane.listen(pane.client))

    def say(text):
        pane.hear({"text": text, "context": None}, asyncio.create_task)
    kinds = lambda: [m["t"] for m in got if m["t"] not in ("read", "tool_end")]

    listens = start()
    say("go")
    await says_(init, asks, tasks("b1"), UserMessage([ToolResultBlock("t1", f"Command running in background with ID: b1. Output is being written to: {file}. You will be", False)]), says("It runs"), result())
    eq("the answer is complete, the work is not", (pane.open, list(pane.running), "done" in kinds(), file.resolve() in pane.outputs), (False, ["b1"], True, True))
    shown = lambda: [(m["items"][0]["tool"], m["items"][0]["last"][:6]) for m in got if m["t"] == "background"][-1]
    for _ in range(100):  # it looks at the file every now and then, and a busy computer needs longer for that
        if shown()[1]:
            break
        await asyncio.sleep(.05)
    eq("which step it is, and what it says", shown(), ("t1", "last y"))
    await pane.stop_work("other")
    await pane.stop_work("b1")
    eq("only what runs can be stopped", pane.client.stopped, ["b1"])
    got.clear()
    await says_(ended("b1", "completed"), tasks(), init, result(OWN))
    eq("nothing to say: no answer", (kinds(), got[0]["items"], [(e["tool"], e["state"]) for e in got[0]["ended"]]), (["background"], [], [("t1", "completed")]))
    got.clear()
    await says_(init, asks, says("Here it is"), result(OWN))
    eq("an answer that nobody asked for", kinds(), ["goes_on", "done"])

    # the message of the user crosses with it: that answer is not theirs
    got.clear()
    await says_(init)
    say("How far are you?")
    await says_(asks, says("The work is done"), result(OWN))
    eq("theirs comes after it", (pane.open, kinds()), (True, ["next"]))
    await says_(init, asks)
    await asyncio.sleep(.4)
    eq("and may take long", pane.open, True)
    await says_(says("Very far"), result())
    eq("it is complete", (kinds(), len([m for m in got if m["t"] == "read"])), (["next", "done"], 1))
    got.clear()
    say("One")
    await says_(asks, says("Both at once"), result(OWN))
    await asyncio.sleep(.5)
    eq("an older one gives no second answer", (pane.open, kinds()), (False, ["next", "done"]))

    # the user runs auto tables at the moment that Claude goes on
    got.clear()
    pane.runs = 1
    await says_(asks, says("I go on"), result(OWN))
    eq("they go first", kinds(), [])
    pane.runs = 0
    await asyncio.sleep(.3)
    eq("then Claude", kinds(), ["goes_on", "done"])

    # Claude Code ends by itself
    await says_(tasks("b2"))
    got.clear()
    await says_(None)
    eq("while something runs", (pane.client, kinds(), got[0]["items"]), (None, ["background"], []))
    await listens
    listens = start()
    say("go")
    await says_(asks, RuntimeError("It broke"))
    eq("in an answer", (pane.client, pane.open, kinds()), (None, False, ["error", "back", "done"]))
    await listens
    listens, old = start(), pane.client
    await pane.disconnect()
    await asyncio.wait_for(listens, 1)
    eq("closed by us: not a word", (kinds(), old.heard), ([], []))
    await asyncio.wait_for(pane.looking, 1)  # nothing is looked at any more

asyncio.run(check())
folder.cleanup()
print("PASS")
