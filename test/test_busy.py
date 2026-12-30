"""Messages that are sent while Claude works, and its task list, with the real Claude Code on a made-up Claude.   python test/test_busy.py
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

api, script, heard = FastAPI(), [], []


@api.post("/v1/messages")
async def messages(r: Request):
    body = await r.json()
    if body.get("tools"):  # not the question for a title of the chat
        heard.append(json.dumps(body["messages"][-1], ensure_ascii=False))
        blocks = script.pop(0) if script else ["done"]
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
    pane, got, slow = main.Pane(None), [], [1.5]

    async def send(**m):
        got.append(m)
        if m["t"] == "excel":  # the page: every step in Excel takes a moment
            asyncio.get_running_loop().call_later(slow[0], lambda: (f := pane.waiting.get(m["id"])) and not f[0].done() and f[0].set_result({"ok": True, "value": {"sheets": []}}))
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

    def eq(what, is_, want):
        assert is_ == want, f"{what}\n  is   {is_}\n  want {want}"

    # a list of tasks, and a message that Claude reads after the step that runs now
    script[:] = [make("Load", "Compare", "Draw"), [state(1, "in_progress"), READ], [state(1, "completed"), state(3, "deleted"), state(2, "in_progress"), READ], [state(2, "completed")], ["All done"]]
    first = say("Make the report")
    await until(lambda: any(m["t"] == "excel" for m in got), "the first step")
    late = say("Leave out Internal")
    await asyncio.sleep(.3)
    eq("it waits", kinds("read"), [("read", [first])])
    await pane.turn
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
    await pane.turn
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
    await pane.turn
    eq("Stop gives them back and starts nothing", (kinds("back", "next", "done", "error"), len(script), time.time() - t < 5), ([("back", two), ("done", None)], 1, True))

    # a skill starts when the answer is complete. An older list that is not finished stays away until Claude goes on with it
    got.clear()
    slow[0] = .5
    script[:] = [[READ], ["Fine"], make("A", "B", "C"), ["Hello"]]
    first = say("Again")
    await until(lambda: any(m["t"] == "excel" for m in got), "a step")
    skill = say("Lan", skill="hello")
    await pane.turn
    eq("the skill", (kinds("read", "next", "error"), "SPECIAL: greet Lan" in "".join(heard)), ([("read", [first]), ("next", None), ("read", [skill])], True))
    got.clear()
    script[:] = [make("D", "E", "F"), [state(4, "completed")], ["Bye"]]
    say("Something else")
    await pane.turn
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
    await pane.turn
    eq("after yes", [m["op"] for m in got if m["t"] == "excel"], ["overview", "write"])
    say("And another one")
    await pane.turn
    eq("the next request needs its own plan", [m["op"] for m in got if m["t"] == "excel"], ["overview", "write"])
    main.prefs.save(edits="ask")

    got.clear()
    script[:] = [["short"]]
    pane.hear({"text": "/compact", "context": None}, asyncio.create_task)
    await asyncio.wait_for(pane.turn, 15)
    eq("/compact ends", got[-1]["t"], "done")
    await pane.disconnect()
    await asyncio.gather(*main.CLOSING)
    server.should_exit = True
    await serving
    print("PASS")

with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as folder:
    asyncio.run(check(Path(folder)))
