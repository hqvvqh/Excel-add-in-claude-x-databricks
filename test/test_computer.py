"""How the state of the computer is judged and added up, and closing chats that do nothing. On Windows also the real numbers.   python test/test_computer.py"""
import asyncio
import os
import sys
import tempfile
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import computer
import main


def eq(what, is_, want):
    assert is_ == want, f"{what}\n  is   {is_}\n  want {want}"


def levels(*percents):
    w, out = computer.Watch(), []
    for p in percents:
        if w.judge(p):
            out.append(w.level)
    return out


eq("nothing to say", levels(*[80] * 20), [])
eq("a short peak", levels(80, 99, 99, 99, 80, 99, 99), [])
eq("high, and over", levels(*[88] * 5, *[84] * 9, *[79] * 5), ["high", ""])
eq("around the limit it stays", levels(*[86] * 5, *[84, 86] * 9), ["high"])
eq("full at once", levels(*[97] * 5), ["full"])
eq("high, full, high, over", levels(*[88] * 5, *[96] * 5, *[93] * 9, *[88] * 5, *[60] * 5), ["high", "full", "high", ""])

GB = computer.GB
made_up = {1: (0, r"C:\Windows\explorer.exe", GB // 10), 2: (1, r"C:\x\chrome.exe", 2 * GB), 3: (2, r"C:\x\chrome.exe", 3 * GB), 4: (1, r"C:\x\EXCEL.EXE", GB), 5: (4, r"C:\x\msedgewebview2.exe", GB),
           6: (4, r"C:\x\pythonw.exe", GB // 10), 7: (6, r"C:\x\claude.exe", GB), 8: (7, r"C:\x\bash.exe", GB), 9: (999, r"C:\x\notes.exe", GB // 10), 10: (11, r"C:\x\a.exe", 1), 11: (10, r"C:\x\a.exe", 1)}
eq("what uses most", computer.programs(made_up, 6, 2), [{"name": "chrome", "gb": 5.0}, {"name": "Claude, 2 chats", "gb": 2.1}, {"name": "EXCEL", "gb": 2.0}])

if computer.HERE:
    percent, used, total = computer.memory()
    assert 0 < percent <= 100 and 0 < used < total and total > GB, (percent, used, total)
    watch = computer.Watch()
    watch.look()
    end = time.time() + 1
    while time.time() < end:  # keeps one processor busy
        pass
    watch.look()
    assert 0 < watch.processor <= 100 and abs(watch.most["percent"] - percent) < 20, vars(watch)
    began = time.time()
    found = computer.processes()
    took = time.time() - began
    assert "python" in found[os.getpid()][1].lower(), found[os.getpid()]
    assert 5 * 2**20 < found[os.getpid()][2] < 2 * GB, found[os.getpid()]
    v = watch.view(1, 0)
    assert v["programs"] and all(p["name"] and p["gb"] >= 0 for p in v["programs"]), v
    print(f"{len(found)} processes in {took * 1000:.0f} ms, {v}")


async def close():
    main.prefs.FILE = Path(tempfile.mkdtemp()) / "prefs.json"
    ended = []

    class Client:
        def __init__(self, name):
            self.name = name

        async def disconnect(self):
            ended.append(self.name)
    panes = {n: main.Pane(None) for n in ("idle", "busy", "background", "empty")}
    panes["idle"].client, panes["busy"].client, panes["busy"].open = Client("idle"), Client("busy"), True
    panes["background"].client, panes["background"].running = Client("background"), {"b1": None}  # the answer is complete, a script still runs
    main.PANES.update(panes.values())
    eq("which can be closed", main.idle(), [panes["idle"]])
    main.PANES.clear()

asyncio.run(close())
print("PASS")
