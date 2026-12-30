r"""Checks the add-in in the real Excel of this computer, in an Excel of its own with an empty workbook:
   .\.venv\Scripts\python.exe test\self_test.py
Other workbooks can stay open, they are not touched. The result is also in self-test.txt in the folder of the add-in."""
import os
import platform
import time
import winreg
from pathlib import Path

import excel

TESTS, REPORT = excel.ROOT / "test", excel.ROOT / "self-test.txt"
LOG = Path(os.environ["LOCALAPPDATA"]) / "Claude x Databricks" / "addin.log"
said = []


def say(text):
    text = text.replace(str(Path.home()), "~")
    print(text, flush=True)
    said.append(text)
    REPORT.write_text("\n".join(said) + "\n", encoding="utf-8")


def values(root, key):
    try:
        with winreg.OpenKey(root, key) as k:
            return {name: value for name, value, _ in (winreg.EnumValue(k, i) for i in range(winreg.QueryInfoKey(k)[1]))}
    except OSError:
        return {}


def news(size):
    """What the add-in wrote in its log since then: errors that nobody expected."""
    now = LOG.read_bytes() if LOG.exists() else b""
    return now[size if len(now) >= size else 0:].decode("utf-8", "replace").strip()


def check(what, code):
    t = time.time()
    print(f"\n{what}: running...", flush=True)
    try:
        r = excel.js(code, pane, 900)
    except Exception as e:
        r = f"CRASH {type(e).__name__}: {e}"
    say(f"\n{what} ({time.time() - t:.0f} s): {r}")


def file(name, result):
    """A test that starts by itself and leaves its result in the window."""
    return f"{(TESTS / name).read_text(encoding='utf-8')}\nwhile (!window.{result}) await new Promise(r => setTimeout(r, 200)); window.{result}"


if not any(name.startswith("OPEN") and "Claude x Databricks.xll" in str(v) for name, v in values(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Office\16.0\Excel\Options").items()):
    raise SystemExit("The add-in is not in Excel yet. Double-click Install.cmd, close Excel, then run this again.")
if excel.targets():
    raise SystemExit("The Excel of an earlier test is still open. Close it, then run this again.")

before = LOG.stat().st_size if LOG.exists() else 0
book = excel.start()
print(f"""
A second Excel opens now, with the empty workbook "{book.stem}".
  In THAT window: Home tab, click the logo with "Claude x Databricks", on the right (group Claude).
  Then leave that Excel alone until this window says that it is your turn. It takes about 3 minutes.""", flush=True)
end = time.time() + 300
while not excel.targets():
    if time.time() > end:
        say("No pane after 5 minutes. What the add-in wrote in its log:\n" + (news(before) or "nothing"))
        raise SystemExit(1)
    time.sleep(1)
pane = excel.pick(book.stem, 60)
excel.js("for (let i = 0; i < 60 && ready === null; i++) await new Promise(r => setTimeout(r, 500))", pane)

office = values(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Office\ClickToRun\Configuration")
look = excel.js("`${navigator.userAgent.match(/Edg\\/\\S+/)}, pane ${innerWidth} x ${innerHeight} at ${Math.round(devicePixelRatio * 100)}%`", pane)
say(f"Claude x Databricks self-test {time.strftime('%d/%m/%Y %H:%M')}. Windows {platform.version()}, Excel {office.get('VersionToReport')} {office.get('Platform')}, {look}")
check("Tables, undo, looks, charts", (TESTS / "fill_cases.js").read_text(encoding="utf-8") + "\nawait fillCases({ where: 'excel' })")
check("Hard cases", file("real_cases.js", "caseResult"))
if excel.js("ready", pane):
    check("Chat pane", file("tour.js", "tourResult"))
else:
    say("\nChat pane: not checked, because Claude Code is not set up yet. The pane shows how. Then run this again.")
say("\nErrors in the log of the add-in: " + (news(before) or "none"))
print(f"""
YOUR TURN, in the same Excel. Note the numbers that go wrong:
  1. Send a message in the pane. Then click a cell and type a number: it must go into the cell, not into the chat.
  2. Double-click a cell, so that you are editing it, then click in the pane: the pane must react.
  3. Select some cells, right-click > Quote to Claude x Databricks: a small box must open at the last cell. Type a request, also with accents, and press Enter: the cells must appear in the message box with your request below them.
  4. Select other cells and press Ctrl+Alt+Q: the same must happen. Press Esc in the box, and do it again with a click on a cell: each time the empty box must go.
  5. Drag the left edge of the pane: it must get wider and narrower.
  6. Save the workbook, close this Excel, open the workbook again (File > Open > Recent) and open the pane: Auto tables must still show "Sales by store".
  7. Home tab, group Claude: below the logo there must be two lines, "Claude x" and "Databricks" with an arrow. In the menu of the arrow, Auto tables and Settings must each have an icon and open that part of the pane.
  8. Choose "Plan first" below the message box, ask for a table with a chart, and press Start under the plan. Go to another program meanwhile: Windows must tell you when Claude is done, and a click on that message must bring Excel back.
  9. Open a presentation in PowerPoint and ask Claude to put that chart on a slide: it must be a chart that you can edit, in the design of the presentation. Undo must take the slide out.
  10. Type 100 in A1 and =A1*0.3 in B1, and ask which number A1 needs for 60 in B1: Claude must find 200.
  11. Close every Excel window and open Excel again: Claude x Databricks must still be on the Home tab.
The report is in {REPORT}""")
