"""Drive the REAL add-in in the REAL Excel from a script. Tests only. The add-in must already be in Excel (Install.cmd).

A second Excel is started, with a debugging port for its panes (WebView2). Only that one has it, and nothing is saved
in Windows or in the add-in. Another Excel can stay open.

  python test/excel.py start [workbook] open that Excel with an empty workbook (or this one) and open the pane
  python test/excel.py panes            list the open panes
  python test/excel.py js "<code>"      run JavaScript in the pane (await allowed, last expression is returned)
  python test/excel.py run <file.js>    run a file in the pane; the file returns a value
"""
import asyncio
import json
import os
import subprocess
import sys
import tempfile
import time
import urllib.request
import zipfile
from pathlib import Path

import websockets

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parents[1]
PORT = 9333


def targets():
    try:
        got = json.loads(urllib.request.urlopen(f"http://127.0.0.1:{PORT}/json", timeout=3).read())
    except OSError:
        return []
    return [t for t in got if t["type"] in ("page", "iframe", "webview") and "localhost:47831" in t["url"]]


async def call(target, *steps):
    """steps: (method, params). Returns the results in order."""
    out = []
    async with websockets.connect(target["webSocketDebuggerUrl"], max_size=None, ping_interval=None) as ws:
        for i, (method, params) in enumerate(steps, 1):
            await ws.send(json.dumps({"id": i, "method": method, "params": params}))
            while True:
                m = json.loads(await ws.recv())
                if m.get("id") == i:
                    break
            if "error" in m:
                raise RuntimeError(f"{method}: {m['error']}")
            out.append(m["result"])
    return out


def pick(title=None, wait=20):
    """The pane to talk to: the newest one, or the one whose workbook has this name."""
    end = time.time() + wait
    while time.time() < end:
        for t in targets():
            if not title:
                return t
            name = js("typeof XL === 'undefined' ? '' : await XL.context().then(c => c.workbook, () => '')", t)
            if title.lower() in str(name).lower():
                return t
        time.sleep(0.5)
    raise SystemExit("No pane found" + (f" for {title}" if title else "") + ". Start Excel with: python test/excel.py start")


def js(code, target=None, timeout=600):
    target = target or pick()
    r = asyncio.run(asyncio.wait_for(call(target, ("Runtime.evaluate", {
        "expression": code, "awaitPromise": True, "returnByValue": True, "replMode": True, "userGesture": True})), timeout))[0]
    if "exceptionDetails" in r:
        e = r["exceptionDetails"]
        raise RuntimeError(e.get("exception", {}).get("description") or json.dumps(e.get("exception") or e["text"], ensure_ascii=False)[:2000])
    return r["result"].get("value")


def shot(path, target=None):
    import base64
    r = asyncio.run(call(target or pick(), ("Page.captureScreenshot", {"format": "png"})))[0]
    Path(path).write_bytes(base64.b64decode(r["data"]))


def blank(path, sheets=("Data", "Report")):
    """An empty workbook, made without Excel."""
    ns = "http://schemas.openxmlformats.org/"
    office, pack, kind = ns + "officeDocument/2006/relationships", ns + "package/2006/", "application/vnd.openxmlformats-officedocument.spreadsheetml."
    files = {f"worksheets/sheet{i}.xml": s for i, s in enumerate(sheets, 1)}

    def links(folder, what, names):
        return "".join(f'<Relationship Id="rId{i}" Type="{office}/{what}" Target="{folder}{n}"/>' for i, n in enumerate(names, 1))
    parts = {
        "[Content_Types].xml": f'<Types xmlns="{pack}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                               f'<Override PartName="/xl/workbook.xml" ContentType="{kind}sheet.main+xml"/>'
                               + "".join(f'<Override PartName="/xl/{f}" ContentType="{kind}worksheet+xml"/>' for f in files) + "</Types>",
        "_rels/.rels": f'<Relationships xmlns="{pack}relationships">{links("xl/", "officeDocument", ["workbook.xml"])}</Relationships>',
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{pack}relationships">{links("", "worksheet", files)}</Relationships>',
        "xl/workbook.xml": f'<workbook xmlns="{ns}spreadsheetml/2006/main" xmlns:r="{office}"><sheets>'
                           + "".join(f'<sheet name="{s}" sheetId="{i}" r:id="rId{i}"/>' for i, s in enumerate(sheets, 1)) + "</sheets></workbook>",
        **{f"xl/{f}": f'<worksheet xmlns="{ns}spreadsheetml/2006/main"><sheetData/></worksheet>' for f in files},
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, xml in parts.items():
            z.writestr(name, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + xml)
    return path


def start(book=None):
    """Open a second Excel. Its panes have their own browser data, so that an open pane in another Excel does not matter."""
    import winreg
    book = Path(book) if book else blank(Path(tempfile.mkdtemp(prefix="claude-excel-")) / "Sales pack Nov-26.xlsx")
    program = winreg.QueryValue(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe")
    subprocess.Popen([program, "/x", str(book)], env={**os.environ, "WEBVIEW2_USER_DATA_FOLDER": tempfile.mkdtemp(prefix="claude-webview-"),
                     "WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS": f"--remote-debugging-port={PORT} --remote-allow-origins=*"})
    return book


def press(book, button="Claude\u00a0x Databricks", wait=40):
    """Press a ribbon button of that workbook's window, or the first one of a group. Returns what happened."""
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(Path(__file__).with_name("press.ps1")), Path(book).stem, button, str(wait)], capture_output=True, text=True)
    return (r.stdout + r.stderr).strip()[-300:]


if __name__ == "__main__":
    what, *rest = sys.argv[1:]
    if what == "start":
        t0 = time.time()
        print(press(start(*rest)))
        while not targets() and time.time() - t0 < 60:
            time.sleep(0.3)
        print(f"panes: {len(targets())} after {time.time() - t0:.1f} s")
    elif what == "panes":
        for t in targets():
            print(t["type"], t["title"], t["url"][:120])
    else:
        code = rest[0] if what == "js" else Path(rest[0]).read_text(encoding="utf-8")
        t = pick(rest[1] if len(rest) > 1 else None)
        v = js(code, t)
        print(v if isinstance(v, str) else json.dumps(v, ensure_ascii=False, indent=1))
