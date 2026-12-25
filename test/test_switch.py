"""Going from chat to chat while Claude Code is still starting must not hold up anything else.   python test/test_switch.py   (offline)"""
import asyncio
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import main

log, t0 = [], time.time()


async def go():
    pane = main.Pane(None)

    async def send(**m):
        log.append(m)

    async def connect(resume=None):  # stands in for starting Claude Code
        await pane.disconnect()
        pane.client = type("C", (), {"disconnect": staticmethod(lambda: asyncio.sleep(0))})()
        await asyncio.sleep(0.5)
        log.append(("started", resume))
    pane.send, pane.connect = send, connect
    tasks = [asyncio.create_task(pane.switch("a"))]
    await asyncio.sleep(0.1)
    t = time.time()
    tasks += [asyncio.create_task(pane.switch(s)) for s in ("b", "c", None, "d")]
    await asyncio.sleep(0)
    free = time.time() - t
    turn = asyncio.create_task(pane.ensure())  # a message sent now
    await turn
    ready = time.time() - t
    await asyncio.gather(*tasks)
    ok = free < 0.1 and ready < 1.2 and pane.session_id == "d" and log == [("started", "a"), ("started", "d")]
    print("PASS" if ok else "FAIL", f"other requests wait {free * 1000:.0f} ms, message sent after {ready:.1f} s, chat {pane.session_id}, {log}")

asyncio.run(go())
