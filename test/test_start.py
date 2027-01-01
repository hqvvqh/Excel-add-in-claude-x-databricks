"""Starting Claude Code: no lower priority for it and its commands, and a slow start holds up nobody else.   python test/test_start.py   (offline)"""
import asyncio
import ctypes
import subprocess
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import anyio
import main

WINDOWS, SLOW = sys.platform == "win32", 1.5
SAY = "import sys; print('hello ' + sys.stdin.readline().strip())"
PRIORITY = "import ctypes; k = ctypes.windll.kernel32; k.GetCurrentProcess.restype = ctypes.c_void_p; k.GetPriorityClass.argtypes = [ctypes.c_void_p]; print(k.GetPriorityClass(k.GetCurrentProcess()))"


async def go():
    usual, gaps = subprocess.Popen.__init__, []

    def slow(self, *args, **kw):  # stands in for security software that reads the program first
        time.sleep(SLOW)
        usual(self, *args, **kw)

    async def others():
        while True:
            t = time.monotonic()
            await asyncio.sleep(.02)
            gaps.append(time.monotonic() - t)

    async def talk():  # as the Agent SDK does it
        p = await anyio.open_process([sys.executable, "-c", SAY], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=None)
        await p.stdin.send(b"Lan\n")
        return (await p.stdout.receive()).strip(), await p.wait()
    assert await talk() == (b"hello Lan", 0)
    if WINDOWS:
        subprocess.Popen.__init__ = slow
        around = asyncio.create_task(others())
        assert await talk() == (b"hello Lan", 0)
        assert max(gaps) < SLOW / 2, f"everything else stood still for {max(gaps):.1f} s"
        left = asyncio.create_task(talk())  # the pane is closed while it starts
        await asyncio.sleep(.2)
        left.cancel()
        await asyncio.gather(left, return_exceptions=True)
        await asyncio.sleep(SLOW)
        around.cancel()
        subprocess.Popen.__init__ = usual
        try:
            await anyio.open_process([str(Path(sys.executable).with_name("nothing.exe"))])
        except FileNotFoundError:
            pass
        else:
            raise AssertionError("a program that is not there must say so")
        k = ctypes.windll.kernel32  # a program never starts with more than the one that starts it has, and a test on GitHub has less
        k.GetCurrentProcess.restype, k.SetPriorityClass.argtypes = ctypes.c_void_p, [ctypes.c_void_p, ctypes.c_ulong]
        assert k.SetPriorityClass(k.GetCurrentProcess(), subprocess.NORMAL_PRIORITY_CLASS)
        said = subprocess.run([sys.executable, "-c", PRIORITY], capture_output=True, text=True).stdout.strip()
        assert said == str(subprocess.NORMAL_PRIORITY_CLASS), said
    print("PASS" if WINDOWS else "PASS (the rest only on Windows)")

asyncio.run(go())
