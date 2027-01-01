"""Messages that are sent while Claude works, its task list, and work in the background, with the real Claude Code on a made-up Claude.   python test/test_busy.py
Needs no account and nothing leaves this computer. Without Claude Code it is skipped."""
import asyncio
import json
import os
import sys
import tempfile
import time
import uuid
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "server"))
import main
import uvicorn
from fastapi import FastAPI, Request
from fastapi.responses import JSONResponse, StreamingResponse

if not main.claude_path():
    print("PASS (skipped: Claude Code is not on this computer)")
    sys.exit()

api, script, heard, efforts = FastAPI(), [], [], []


@api.post("/v1/messages")
async def messages(r: Request):
    body = await r.json()
    if body.get("tools"):  # not the question for a title of the chat
        blocks = script.pop(0) if script else ["done"]
        if blocks == "busy":
            return JSONResponse({"type": "error", "error": {"type": "overloaded_error", "message": "Overloaded"}}, status_code=529)
        heard.append(json.dumps([m for m in body["messages"] if m["role"] != "system"][-1], ensure_ascii=False))
        efforts.append((body.get("output_config") or {}).get("effort"))
    else:
        blocks = ["title"]

    async def out():
        def event(t, **k):
            return f"event: {t}\ndata: {json.dumps({'type': t, **k})}\n\n"
        yield event("message_start", message={"id": f"msg_{uuid.uuid4().hex}", "type": "message", "role": "assistant", "model": body["model"], "content": [], "stop_reason": None, "stop_sequence": None, "usage": {"input_tokens": 9, "output_tokens": 1}})
        for i, b in enumerate(blocks):
            if isinstance(b, str):
                yield event("content_block_start", index=i, content_block={"type": "text", "text": ""})
                for word in b.split(" "):
                    yield event("content_block_delta", index=i, delta={"type": "text_delta", "text": word + " "})
                    await asyncio.sleep(.2 if b.startswith("slowly") else 0)
            else:
                yield event("content_block_start", index=i, content_block={"type": "tool_use", "id": f"toolu_{uuid.uuid4().hex[:20]}", "name": b[0], "input": {}})
                yield event("content_block_delta", index=i, delta={"type": "input_json_delta", "partial_json": json.dumps(b[1])})
            yield event("content_block_stop", index=i)
        yield event("message_delta", delta={"stop_reason": "end_turn" if isinstance(blocks[-1], str) else "tool_use", "stop_sequence": None}, usage={"output_tokens": 5})
        yield event("message_stop")
    return StreamingResponse(out(), media_type="text/event-stream")


@api.api_route("/{path:path}", methods=["GET", "POST", "HEAD"])
async def rest(path: str):
    return JSONResponse({"input_tokens": 10} if "count" in path else {})

READ = ("mcp__xl__excel_overview", {})


def make(*names):
    return [("TaskCreate", {"subject": n, "description": n}) for n in names]


def state(number, to):
    return ("TaskUpdate", {"taskId": str(number), "status": to})


async def check(home):
    server = uvicorn.Server(uvicorn.Config(api, host="127.0.0.1", port=0, log_level="error"))
    serving = asyncio.create_task(server.serve())
    while not server.started:
        await asyncio.sleep(.05)
    port = server.servers[0].sockets[0].getsockname()[1]
    (home / "config" / "skills" / "hello").mkdir(parents=True)
    (home / "config" / "skills" / "hello" / "SKILL.md").write_text("---\nname: hello\ndescription: Says hello\n---\nSPECIAL: greet $ARGUMENTS", encoding="utf-8")
    os.environ |= {"ANTHROPIC_BASE_URL": f"http://127.0.0.1:{port}", "ANTHROPIC_API_KEY": "sk-ant-made-up", "CLAUDE_CONFIG_DIR": str(home / "config"), "NO_PROXY": "127.0.0.1,localhost",
                   "CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC": "1"}
    main.HOME = home / "work"
    main.HOME.mkdir()
    main.prefs.FILE = home / "prefs.json"
    pane, got, slow, yes = main.Pane(None), [], [1.5], [True]

    async def send(**m):
        got.append(m)
        if m["t"] == "excel":  # the page: every step in Excel takes a moment
            asyncio.get_running_loop().call_later(slow[0], lambda: (f := pane.waiting.get(m["id"])) and not f[0].done() and f[0].set_result({"ok": True, "value": {"sheets": []}}))
        if m["t"] == "permit":
            pane.waiting[m["id"]][0].set_result({"allow": yes[0]})
    pane.send = send

    def say(text, **more):
        i = str(uuid.uuid4())
        pane.hear({"id": i, "text": text, "context": {"workbook": "Sales.xlsx"}, **more}, asyncio.create_task)
        return i

    def kinds(*wanted):
        return [(m["t"], m.get("ids") or m.get("items") or m.get("text")) for m in got if m["t"] in wanted]

    async def until(there, what):
        end = time.time() + 20
        while not there():
            assert time.time() < end, f"{what}: {got[-6:]}, {heard[-1:]}"
            await asyncio.sleep(.05)

    async def answered():
        await until(lambda: not pane.open, "the end of the answer")

    def eq(what, is_, want):
        assert is_ == want, f"{what}\n  is   {is_}\n  want {want}"

    # a list of tasks, and a message that Claude reads after the step that runs now
    script[:] = [make("Load", "Compare", "Draw"), [state(1, "in_progress"), READ], [state(1, "completed"), state(3, "deleted"), state(2, "in_progress"), READ], [state(2, "completed")], ["All done"]]
    first = say("Make the report")
    await until(lambda: any(m["t"] == "excel" for m in got), "the first step")
    late = say("Leave out Internal")
    await asyncio.sleep(.3)
    eq("it waits", kinds("read"), [("read", [first])])
    await answered()
    eq("read in the same answer", (kinds("read", "back", "next", "error"), [m["t"] for m in got].count("done"), "Leave out Internal" in heard[2], "excel_context" in heard[2]), ([("read", [first]), ("read", [late])], 1, True, True))
    items = [[(x["text"], x["state"]) for x in m["items"]] for m in got if m["t"] == "tasks"]
    eq("the list grows", [len(x) for x in items[:3]], [0, 0, 3])
    eq("and is worked through", items[-1], [("Load", "completed"), ("Compare", "completed")])
    eq("the tools for it are no steps", [m["name"] for m in got if m["t"] == "tool"], ["excel_overview", "excel_overview"])
    old = [(m["role"], m["text"].strip()) for m in main.transcript(pane.session_id)]
    eq("both are in the old chat", old, [("user", "Make the report"), ("user", "Leave out Internal"), ("assistant", "All done")])

    # taken back, by the user or because of Stop. And a message too late for this answer starts the next one
    got.clear()
    script[:] = [[READ], ["slowly now the last words of this answer come in"], ["Second answer"]]
    first = say("Next")
    await until(lambda: any(m["t"] == "excel" for m in got), "a step")
    wrong = say("No")
    await pane.take_back([wrong])
    eq("taken back", kinds("back"), [("back", [wrong])])
    await until(lambda: any(m["t"] == "text" for m in got), "the last words")
    late = say("One more thing")
    await answered()
    eq("it gets an answer of its own", kinds("read", "next", "done"), [("read", [first]), ("next", None), ("read", [late]), ("done", None)])
    eq("Claude never saw the other one", ["No\"" in h for h in heard].count(True), 0)

    got.clear()
    slow[0] = 20
    script[:] = [[READ], ["never"]]
    first = say("Long work")
    await until(lambda: any(m["t"] == "excel" for m in got), "a step")
    two = [say("And this"), say("And that")]
    t = time.time()
    await pane.stop()
    await answered()
    eq("Stop gives them back and starts nothing", (kinds("back", "next", "done", "error"), len(script), time.time() - t < 5), ([("back", two), ("done", None)], 1, True))

    # a skill starts when the answer is complete. An older list that is not finished stays away until Claude goes on with it
    got.clear()
    slow[0] = .5
    script[:] = [[READ], ["Fine"], make("A", "B", "C"), ["Hello"]]
    first = say("Again")
    await until(lambda: any(m["t"] == "excel" for m in got), "a step")
    skill = say("Lan", skill="hello")
    await answered()
    eq("the skill", (kinds("read", "next", "error"), "SPECIAL: greet Lan" in "".join(heard)), ([("read", [first]), ("next", None), ("read", [skill])], True))
    got.clear()
    script[:] = [make("D", "E", "F"), [state(4, "completed")], ["Bye"]]
    say("Something else")
    await answered()
    eq("only the new list, then the older one too", [["".join(x["text"] for x in m["items"])] for m in got if m["t"] == "tasks"], [[""], [""], ["DEF"], ["ABCDEF"]])

    # Plan first: nothing is changed before the user says yes. What they write instead comes right after the plan
    got.clear()
    main.prefs.save(edits="plan")
    write, plan = ("mcp__xl__excel_write", {"cell": "A1", "values": [[1]]}), ("mcp__xl__show_plan", {"title": "A report", "steps": ["Write `A1`", "Check it"]})
    script[:] = [[READ, write], [plan], [plan], [write], ["Done"], [write], ["No"]]
    seen, slow[0] = len(heard), .1
    say("Make a report")
    plans = lambda: [m for m in got if m["t"] == "plan"]
    await until(lambda: len(plans()) == 1, "the plan")
    eq("only looked", ([m["op"] for m in got if m["t"] == "excel"], "see a plan" in heard[seen + 1], plans()[0]["steps"]), (["overview"], True, ["Write `A1`", "Check it"]))
    other = say("Use B1")
    pane.waiting[plans()[0]["id"]][0].set_result({"change": other})
    await until(lambda: len(plans()) == 2, "another plan")
    eq("Claude knows what to change", ("wants something else" in heard[seen + 2], "Use B1" in heard[seen + 2], kinds("read")[-1]), (True, True, ("read", [other])))
    pane.waiting[plans()[1]["id"]][0].set_result({"go": True})
    await answered()
    eq("after yes", [m["op"] for m in got if m["t"] == "excel"], ["overview", "write"])
    say("And another one")
    await answered()
    eq("the next request needs its own plan", [m["op"] for m in got if m["t"] == "excel"], ["overview", "write"])
    main.prefs.save(edits="ask")

    got.clear()
    script[:] = [["short"]]
    pane.hear({"text": "/compact", "context": None}, asyncio.create_task)
    await answered()
    eq("/compact ends", got[-1]["t"], "done")

    # The sheets of a file that the user did not attach: the page does nothing before they said yes, although the tools for the workbook are allowed
    file = home / "Budget.xlsx"
    file.write_bytes(b"")
    copy = ("mcp__xl__excel_copy_sheets", {"workbook": str(file), "sheets": ["Plan"]})
    for yes[0] in (False, True):
        got.clear()
        script[:] = [[copy], ["Done"]]
        say("Copy the sheet Plan")
        await answered()
        eq("first the question, then the sheets", [m.get("title") or m["op"] for m in got if m["t"] in ("permit", "excel")], ["Copy sheets from this workbook?"] + ["copy_sheets"] * yes[0])

    # Another effort: with the next message, without a new start. What does need one happens right after the answer
    async def change(**new):
        old = main.prefs.load()
        await pane.apply(old, main.prefs.save(**new))
    got.clear()
    main.prefs.save(effort=None)
    process, script[:] = pane.client._transport._process, [[READ], "busy", ["One"], ["Two"], ["Three"]]
    say("One")
    await until(lambda: any(m["t"] == "excel" for m in got), "a step")
    await change(effort="high")
    await answered()
    eq("Claude is busy for a moment", [m.get("why") for m in got if m["t"] == "waits"], ["busy"])
    await change(effort="low")
    say("Two")
    await answered()
    eq("another effort", (efforts[-1], pane.client._transport._process is process, pane.stale), ("low", True, False))
    got.clear()
    slow[0], script[:] = .5, [[READ], ["Three"], ["Four"]]
    say("Three")
    await until(lambda: any(m["t"] == "excel" for m in got), "a step")
    await change(effort=None)
    eq("back to the standard: after this answer", (pane.client._transport._process is process, pane.stale), (True, True))
    await answered()
    await until(lambda: pane.client and pane.client._transport._process not in (None, process) and not pane.connect_lock.locked(), "the new start")
    got.clear()
    say("Four")
    await answered()
    eq("it is ready before the next message", ([m.get("why") for m in got if m["t"] == "waits"], "".join(m["text"] for m in got if m["t"] == "text").strip(), efforts[-1] != "low", "Three" in str(main.transcript(pane.session_id))), ([], "Four", True, True))

    # A command in the background. When it is done Claude goes on by itself, also after more messages than the SDK keeps
    got.clear()
    work = lambda command, text, **k: ("Bash", {"command": command, "description": text, "run_in_background": True, **k})
    lines = lambda n, wait=1: f"for i in $(seq {n}); do echo Store $i of {n} read; sleep {wait}; done"
    last = lambda t: next((m for m in reversed(got) if m["t"] == t), {})
    script[:] = [make("Read", "Shorten", "Check") + [work(lines(4), "Reading the sales files")], ["It runs."], [state(10, "completed"), READ], ["many words " * 80], ["never"]]
    first = say("Read all stores")
    await answered()
    eq("the answer ends, the work goes on", ([w.text for w in pane.running.values()], got[-1]["t"], pane in {*main.PANES, pane} and not pane.open), (["Reading the sales files"], "done", True))
    main.PANES.add(pane)
    eq("this chat is not idle", main.idle(), [])
    pane.stale = True
    await pane.restart()
    await pane.ensure()
    eq("and is not started again now", bool(pane.running and pane.stale), True)
    pane.stale = False
    await until(lambda: "Store 2 of 4 read" in str(last("background")), "what it says")
    row, step = last("background")["items"][0], next(m for m in got if m["t"] == "tool" and m["name"] == "Bash")
    eq("the row", (row["text"], row["last"], row["tool"], 0 <= row["at"] - row["start"] < 20000), ("Reading the sales files", "Store 2 of 4 read", step["id"], True))
    await until(lambda: any(m["t"] == "goes_on" for m in got), "Claude goes on")
    await answered()
    eq("by itself", (kinds("read", "back", "next", "error"), [m["t"] for m in got].count("goes_on"), [m["t"] for m in got].count("done"), [m["state"] for m in last("background")["ended"]], last("background")["items"]), ([("read", [first])], 1, 2, ["completed"], []))
    eq("with its task list", [x["state"] for x in last("tasks")["items"]], ["completed", "pending", "pending"])
    eq("Claude has the result", "task-notification" in heard[-2], True)

    # A question meanwhile gets its own answer, and one that comes while Claude goes on joins that answer. The auto tables of the user go first
    got.clear()
    script[:] = [[work(lines(3), "Reading")], ["It runs."], ["Here is your answer"], [READ], ["And the rest"], ["never"]]
    say("Again")
    await answered()
    other = say("Something else meanwhile")
    await answered()
    eq("a question meanwhile", (kinds("read")[-1], bool(pane.running), [m["t"] for m in got].count("goes_on"), len(script)), (("read", [other]), True, 0, 3))
    pane.runs = 1
    await until(lambda: not pane.running, "the end of the work")
    await asyncio.sleep(1)
    eq("Claude waits for the auto tables", (pane.open, [m["t"] for m in got].count("goes_on")), (False, 0))
    pane.runs = 0
    await until(lambda: pane.open and any(m["t"] == "excel" for m in got), "Claude goes on")
    late = say("Wait, one thing")
    await answered()
    eq("it joins", (kinds("read")[-1], kinds("next", "back", "error"), "Wait, one thing" in heard[-1], script), (("read", [late]), [], True, [["never"]]))

    # Stop at the row ends the work, and Claude does not start again because of that. Stop for the answer leaves the work alone
    got.clear()
    slow[0] = 20
    script[:] = [[work(lines(60), "Reading"), READ], ["never"]]
    say("And again")
    await until(lambda: pane.running and any(m["t"] == "excel" for m in got), "both run")
    await pane.stop()
    await answered()
    eq("only the answer has ended", len(pane.running), 1)
    await pane.stop_work(next(iter(pane.running)))
    await until(lambda: not pane.running, "the end of the work")
    await asyncio.sleep(1)
    eq("stopped", (last("background")["ended"][0]["state"], kinds("goes_on", "error"), script), ("stopped", [], [["never"]]))

    # Claude Code ends unexpectedly: the row goes, and the next message starts it again
    got.clear()
    slow[0] = .1
    script[:] = [[work(lines(60), "Reading")], ["It runs."], ["Here again"]]
    say("Last one")
    await answered()
    pane.client._transport._process.kill()
    await until(lambda: not pane.client, "it has ended")
    eq("nothing runs any more", (pane.running, last("background")["items"], kinds("error")), ({}, [], []))
    say("Are you there?")
    await answered()
    eq("it is", ("".join(m["text"] for m in got if m["t"] == "text").strip()[-10:], kinds("error")), ("Here again", []))
    main.PANES.discard(pane)
    await pane.disconnect()
    await asyncio.gather(*main.CLOSING)
    await until(lambda: not [t for t in main.BEHIND if "listen" in str(t)], "nobody listens to it any more")
    server.should_exit = True
    await serving
    print("PASS")

with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as folder:
    asyncio.run(check(Path(folder)))
