"""python test/test_files.py   (offline)
Claude reads other open workbooks: several Excel windows with a pane of their own, on the real server. Each window here is a stand-in that says what it was asked."""
import asyncio
import json
import sys
import tempfile
import time
from pathlib import Path

import uvicorn
import websockets

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import main

PORT, OWN = 47840, f"localhost:{main.PORT}"
bad = []


def eq(what, got, want):
    if got != want:
        bad.append(f"{what}: {got!r}, expected {want!r}")


class Window:
    """An Excel window with the pane open. mute: it does not answer, as when a cell is being edited there."""
    def __init__(self, name):
        self.name, self.files, self.asked, self.mute, self.prefs, self.many, self.moved = name, None, [], False, None, 0, False

    async def open(self):
        before = set(main.PANES)
        self.ws = await websockets.connect(f"ws://{OWN}/ws?token={main.TOKEN}", host="127.0.0.1", port=PORT, origin=f"http://{OWN}", proxy=None)
        self.pane = (set(main.PANES) - before).pop()
        self.reading = asyncio.create_task(self.read())
        if self.name:
            await self.say(t="file", name=self.name)
        return self

    async def say(self, **m):
        await self.ws.send(json.dumps(m))
        await asyncio.sleep(.05)

    async def read(self):
        async for m in self.ws:
            m = json.loads(m)
            if m["t"] == "files":
                self.files = [(f["name"], f["on"]) for f in m["files"]]
            elif m["t"] == "prefs":
                self.prefs = m["prefs"]
            elif m["t"] == "excel":
                self.asked.append((m["op"], m["args"], bool(m.get("other"))))
                if not self.mute:
                    value = {"to_copy": {"address": "Plan!A1:B2", "values": [["Store", "Net sales"], ["'007", 46327]], "looks": {"numberFormat": [[1, 1, 1, 1, "yyyy-mm-dd"]]}}, "write": {"written": True, "address": "Sheet1!B2:C3"},
                             "overview": {"sheets": [{"name": "of " + self.name}]}}.get(m["op"], {"address": "Plan!A1", "values": [[self.name]]})
                    if m["op"] == "rows":  # a table of `many` rows, three in each part
                        i = m["args"]["from"]
                        value = {"ref": "Plan!A1:B9" if not i or not self.moved else "Plan!A1:B8", "sheet": "Plan", "row": 1, "heads": ["Store", "Plan"], "letters": ["A", "B"], "rows": self.many, "values": [[n, n * 10] for n in range(i, min(self.many, i + 3))]}
                    error = m["args"].get("sheet") == "gone" and "There is no sheet named gone"
                    await self.ws.send(json.dumps({"t": "answer", "id": m["id"], "value": {"ok": False, "error": error} if error else {"ok": True, "value": value}}))

    async def tool(self, name, **args):
        r = await next(t for t in self.pane.tools() if t.name == name).handler(args)
        text = r["content"][0]["text"]
        return ("Error" if r.get("is_error") else "ok", text if r.get("is_error") else json.loads(text))

    async def close(self):
        await self.ws.close()
        await asyncio.sleep(.1)


async def cases():
    sales, budget = await Window("Sales.xlsx").open(), await Window("Budget 2027.xlsx").open()
    eq("both see each other", (sales.files, budget.files), ([("Budget 2027.xlsx", True)], [("Sales.xlsx", True)]))
    twin, late = await Window("Sales.xlsx").open(), await Window(None).open()  # View > New Window; a pane that has only just opened
    eq("a second window of the same workbook is not another file", (sales.files, twin.files, budget.files), ([("Budget 2027.xlsx", True)], [("Budget 2027.xlsx", True)], [("Sales.xlsx", True)]))
    eq("a pane that has not told its name yet reads nothing", (late.files, (await late.tool("excel_read", workbook="Sales.xlsx", range="A1"))[0]), (None, "Error"))

    # reading: the other window is asked, and nothing happens in this one
    for name in ("Budget 2027.xlsx", "budget 2027.XLSX", "Budget 2027", "[Budget 2027.xlsx]"):
        eq(f"read {name}", await sales.tool("excel_read", workbook=name, sheet="Plan", range="A1:B9"), ("ok", {"workbook": "Budget 2027.xlsx", "address": "Plan!A1", "values": [["Budget 2027.xlsx"]]}))
    eq("what it asks", (budget.asked[-1], sales.asked), (("read", {"sheet": "Plan", "range": "A1:B9"}, True), []))
    eq("search", ((await sales.tool("excel_search", workbook="Budget 2027.xlsx", text="rent"))[0], budget.asked[-1][:2]), ("ok", ("search", {"text": "rent"})))
    eq("an error there", await sales.tool("excel_read", workbook="Budget 2027.xlsx", sheet="gone", range="A1"), ("Error", "Error: There is no sheet named gone"))
    eq("overview of the other", await sales.tool("excel_overview", workbook="Budget 2027.xlsx"), ("ok", {"workbook": "Budget 2027.xlsx", "sheets": [{"name": "of Budget 2027.xlsx"}]}))
    eq("overview of this one says which others there are", await sales.tool("excel_overview"), ("ok", {"sheets": [{"name": "of Sales.xlsx"}], "other_workbooks": ["Budget 2027.xlsx"]}))
    eq("without a workbook, or with an empty one", ((await sales.tool("excel_read", range="A1", workbook=""))[1]["values"], sales.asked[-1]), ([["Sales.xlsx"]], ("read", {"range": "A1"}, False)))
    eq("its own name", (await sales.tool("excel_read", range="A1", workbook="sales"))[1]["values"], [["Sales.xlsx"]])
    kind, text = await sales.tool("excel_read", workbook="Budget.xlsx", range="A1")
    eq("a file that is not open", (kind, "These can: Budget 2027.xlsx." in text and "open this pane there too" in text), ("Error", True))
    more = await Window("Budget 2027.csv").open()
    eq("a name that fits two files", (await sales.tool("excel_read", workbook="Budget 2027", range="A1"))[0], "Error")
    eq("the full name fits one", (await sales.tool("excel_read", workbook="Budget 2027.csv", range="A1"))[1]["workbook"], "Budget 2027.csv")
    await more.close()
    eq("a window that closes leaves the list", sales.files, [("Budget 2027.xlsx", True)])

    # only tools that read can go to another workbook
    tools = sales.pane.tools()
    eq("tools with a workbook", sorted(t.name for t in tools if "workbook" in t.input_schema.get("properties", {})), ["excel_calculate", "excel_check", "excel_copy_from", "excel_copy_sheets", "excel_overview", "excel_read", "excel_search", "excel_trace"])
    budget.asked.clear()
    await sales.tool("excel_write", workbook="Budget 2027.xlsx", cell="A1", values=[[1]])
    eq("a write never goes there", budget.asked, [])

    # copying: from window to window, and written here like any other write, so with its question and Undo
    sales.asked.clear()
    eq("copy", await sales.tool("excel_copy_from", workbook="Budget 2027.xlsx", sheet="Plan", range="A1:B2", to_sheet="Sheet1", to_cell="B2"),
       ("ok", {"written": True, "address": "Sheet1!B2:C3", "copied_from": "[Budget 2027.xlsx]Plan!A1:B2"}))
    eq("copy asks", (budget.asked, sales.asked), ([("to_copy", {"sheet": "Plan", "range": "A1:B2"}, True)], [("write", {"sheet": "Sheet1", "cell": "B2", "values": [["Store", "Net sales"], ["'007", 46327]], "looks": {"numberFormat": [[1, 1, 1, 1, "yyyy-mm-dd"]]}}, False)]))

    # whole sheets: the pane of this workbook does it, and nothing goes to the other one
    budget.asked.clear(), sales.asked.clear()
    await sales.tool("excel_copy_sheets", workbook="budget 2027", sheets=["Plan"])
    eq("whole sheets", (budget.asked, sales.asked, sales.pane.source("Budget 2027.xlsx")), ([], [("copy_sheets", {"workbook": "Budget 2027.xlsx", "sheets": ["Plan"]}, False)], ("Budget 2027.xlsx", False)))

    # comparing: the other table comes here in parts, and only with the columns that count
    budget.asked.clear(), sales.asked.clear()
    budget.many, both = 7, {"left": {"workbook": "Sales.xlsx", "table": "tblSales"}, "right": {"workbook": "budget 2027", "sheet": "Plan", "range": "A1:B9"}, "keys": ["Store"], "columns": ["Net"], "match": {"Net": "Plan"}}
    await sales.tool("excel_compare", **json.loads(json.dumps(both)))
    eq("the parts", [(a["from"], a["only"], a["match"], a["range"], other) for _, a, other in budget.asked], [(i, ["Store", "Net"], {"Net": "Plan"}, "A1:B9", True) for i in (0, 3, 6)])
    op, sent, _ = sales.asked[-1]
    eq("go to this pane", (len(sales.asked), op, sent["left"], sent["right"]["workbook"], sent["right"]["values"]), (1, "compare", {"table": "tblSales"}, "Budget 2027.xlsx", [[n, n * 10] for n in range(7)]))
    budget.many = 0
    eq("no rows", ((await sales.tool("excel_compare", **json.loads(json.dumps(both))))[0], sales.asked[-1][1]["right"]["values"]), ("ok", []))
    budget.many, budget.moved = 7, True
    eq("it changed meanwhile", await sales.tool("excel_compare", **json.loads(json.dumps(both))), ("Error", "Error: Budget 2027.xlsx changed while it was read. Try again."))
    budget.many, budget.moved = 200_000, False
    eq("too much", "400,000" not in (text := (await sales.tool("excel_compare", **json.loads(json.dumps(both))))[1]) and "more than 300,000 cells" in text, True)
    eq("both here", ((await sales.tool("excel_compare", left={"range": "A1:B9"}, right={"range": "D1:E9"}))[0], sales.asked[-1][:2]), ("ok", ("compare", {"left": {"range": "A1:B9"}, "right": {"range": "D1:E9"}})))

    # what Claude hears with each message
    async def heard(context):
        said = []

        class Client:
            async def query(self, messages):
                said.extend([m["message"]["content"] async for m in messages])

        sales.pane.client = Client()
        sales.pane.hear({"text": "hi", "context": context}, asyncio.create_task)
        while not said:
            await asyncio.sleep(.01)
        await sales.pane.complete()
        sales.pane.client = None
        return json.loads(said[0].split("<excel_context>\n")[1].split("\n</excel_context>")[0]).get("other_workbooks") if "<excel_context>" in said[0] else said[0]
    eq("the message says which others there are", await heard({"workbook": "Sales.xlsx"}), ["Budget 2027.xlsx"])
    eq("a message without a context, such as /compact", await heard({}), "hi")
    eq("which keeps the name", sales.pane.workbook, "Sales.xlsx")

    # one file off: for every chat, also when it gets a new name or is opened again
    await sales.say(t="file_on", name="Budget 2027.xlsx", on=False)
    eq("off", (sales.files, twin.files), ([("Budget 2027.xlsx", False)],) * 2)
    budget.asked.clear()
    kind, text = await twin.tool("excel_read", workbook="Budget 2027.xlsx", range="A1")
    eq("not read when it is off", (kind, "does not let Claude read" in text, budget.asked), ("Error", True, []))
    eq("nor copied", ((await sales.tool("excel_copy_from", workbook="Budget 2027.xlsx", range="A1", to_cell="A1"))[0], budget.asked), ("Error", []))
    sales.asked.clear()
    eq("nor its sheets, by its name or its path", [(await sales.tool("excel_copy_sheets", workbook=w, sheets=["Plan"]))[0] for w in ("Budget 2027.xlsx", "C:/x/Budget 2027.xlsx")] + sales.asked, ["Error", "Error"])
    eq("nor mentioned", (await heard({"workbook": "Sales.xlsx"}), "other_workbooks" in (await sales.tool("excel_overview"))[1]), (None, False))
    eq("it can still read others", (await budget.tool("excel_read", workbook="Sales.xlsx", range="A1"))[0], "ok")
    await budget.say(t="file", name="Budget 2027 v2.xlsx")
    eq("saved under a new name", sales.files, [("Budget 2027 v2.xlsx", False)])
    await budget.close()
    eq("closed", sales.files, [])
    budget = await Window("Budget 2027 v2.xlsx").open()
    eq("opened again", sales.files, [("Budget 2027 v2.xlsx", False)])
    await sales.say(t="file_on", name="Budget 2027 v2.xlsx", on=True)
    eq("on again", (sales.files, (await sales.tool("excel_read", workbook="Budget 2027 v2.xlsx", range="A1"))[0]), ([("Budget 2027 v2.xlsx", True)], "ok"))

    # the switch in Settings
    await budget.say(t="prefs", set={"files": False})
    eq("all off", (sales.files, budget.files, (await sales.tool("excel_read", workbook="Budget 2027 v2.xlsx", range="A1"))[0], await heard({"workbook": "Sales.xlsx"})), ([], [], "Error", None))
    await budget.say(t="prefs", set={"files": True})
    eq("all on", (sales.files, budget.prefs["files"]), ([("Budget 2027 v2.xlsx", True)], True))

    # a window that does not answer: Stop here ends the wait, Stop there does not, and closing it says so
    budget.mute = True

    def start():
        return asyncio.create_task(sales.tool("excel_read", workbook="Budget 2027 v2.xlsx", range="A1"))
    wait = start()
    await asyncio.sleep(.1)
    await budget.say(t="stop")
    eq("Stop in the other window", wait.done(), False)
    t = time.time()
    await sales.say(t="stop")
    eq("Stop here", (await wait, time.time() - t < .5), (("Error", f"Error: {main.STOPPED}"), True))
    main.OTHER_WAIT, wait = .2, start()
    kind, text = await wait
    eq("no answer", (kind, "does not answer" in text, sales.pane.waiting), ("Error", True, {}))
    main.OTHER_WAIT, wait = 30, start()
    await asyncio.sleep(.1)
    await budget.close()
    eq("closed while it was read", await wait, ("Error", "Error: Budget 2027 v2.xlsx was closed"))
    for w in (sales, twin, late):
        await w.close()
    eq("no window is left", main.PANES, set())


async def go():
    async def idle(self):  # do not start Claude Code
        pass
    main.prefs.FILE = Path(tempfile.mkdtemp()) / "prefs.json"
    main.Pane.warm = main.Pane.ensure = idle
    main.claude_status = lambda: {"installed": False, "loggedIn": False}
    server = uvicorn.Server(uvicorn.Config(main.app, host="127.0.0.1", port=PORT, log_level="error"))
    running = asyncio.create_task(server.serve())
    while not server.started:
        await asyncio.sleep(.05)
    try:
        await asyncio.wait_for(cases(), 40)
    finally:
        server.should_exit = True
        await running
    print("\n".join(["FAIL", *bad]) if bad else "PASS")
    sys.exit(bool(bad))

asyncio.run(go())
