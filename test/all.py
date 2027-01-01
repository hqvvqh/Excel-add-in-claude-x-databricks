"""Every test that needs no Excel, no Databricks and no Claude account:   python test/all.py
The tests through the C# code need the .NET SDK, the tests of the pane need Playwright with its Chromium. Without them they are skipped."""
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
node, env = shutil.which("node"), {**os.environ, "PYTHON": sys.executable, "PYTHONIOENCODING": "utf-8"}
playwright = node and not subprocess.run([node, "-e", "require('playwright')"], cwd=HERE, capture_output=True, env=env).returncode
first = [[sys.executable, f"test_{t}.py"] for t in ("accounts", "background", "busy", "computer", "db", "docs", "explain", "files", "gate", "server", "setup", "sign_in", "start", "stop", "switch", "tools", "update")] + ([[node, "fill_test.js"]] if node else [])
then = [[sys.executable, "test_connect.py"]] + ([[node, "fill_test.js", "addin"]] if node and shutil.which("dotnet") else [])
last = [[node, "pane_test.js"]] if playwright else []  # signs in on the same ports as test_connect.py
failed = 0
sys.stdout.reconfigure(encoding="utf-8")  # what a test says can have letters that a log on Windows does not know
for group in (first + then, last):
    running = [(c, time.time(), subprocess.Popen(c, cwd=HERE, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8", env=env)) for c in group]
    for command, start, p in running:
        said = p.communicate(timeout=600)[0].strip()
        failed += bool(p.returncode)
        print(f"{'FAIL' if p.returncode else 'ok  '} {' '.join(command[1:])} ({time.time() - start:.0f} s)\n" + (said[-4000:] if p.returncode else "\n".join(s for s in said.splitlines() if "PASS" in s)), flush=True)
if not node or not shutil.which("dotnet") or not playwright:
    print("Skipped, because something is not installed:", ", ".join(n for n, ok in (("node", node), ("dotnet", shutil.which("dotnet")), ("playwright", playwright)) if not ok))
print("FAILED" if failed else "ALL PASS")
sys.exit(bool(failed))
