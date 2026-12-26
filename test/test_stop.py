"""python test/test_stop.py   Stop and Cancel end the right queries. Offline: a stand-in for Databricks that never finishes."""
import asyncio
import sys
import threading
import time
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import main


class Never:
    def __init__(self):
        self.ended = []

    def query(self, sql, limit, params=(), off=None):
        off.wait(10)
        self.ended.append(sql)
        raise RuntimeError("Stopped")


async def check():
    main.warehouse = Never()
    pane = main.Pane(None)
    run, form = asyncio.create_task(pane.query("run", 5)), asyncio.create_task(pane.columns("select form", [], "form"))
    await asyncio.sleep(.1)
    t = time.time()
    pane.end_queries("form")
    try:
        await form
    except RuntimeError as e:
        assert str(e) == main.STOPPED
    assert time.time() - t < .2 and not run.done(), "leaving the form must not touch a running table"
    await pane.stop()
    try:
        await run
    except RuntimeError as e:
        assert str(e) == main.STOPPED
    assert time.time() - t < .3
    while len(main.warehouse.ended) < 2 and time.time() - t < 5:  # the user no longer waits for them, and on a busy computer they end a little later
        await asyncio.sleep(.02)
    assert sorted(main.warehouse.ended) == ["DESCRIBE QUERY\nselect form\n", "run"], main.warehouse.ended
    again = asyncio.create_task(pane.query("again", 5))  # a new query after Stop is not stopped too
    await asyncio.sleep(.1)
    assert not again.done()
    pane.end_queries("run", "form")
    await asyncio.wait({again})
    again.exception()
    print("PASS")

asyncio.run(check())
