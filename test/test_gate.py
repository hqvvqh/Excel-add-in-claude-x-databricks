"""Offline: what the permission gate allows, asks for and denies, and what the approval card shows. Nothing is read or run."""
import asyncio
import shutil
import sys
import tempfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import connection

TEAM = connection.TEAM = Path(tempfile.mkdtemp())  # a folder that a team shares, with one plugin
(TEAM / "plugins" / "sales" / ".claude-plugin").mkdir(parents=True)
(TEAM / "plugins" / "sales" / ".claude-plugin" / "plugin.json").write_text("{}")
(TEAM / "plugins" / "not-a-plugin").mkdir()
import main

assert main.PLUGINS == [TEAM / "plugins" / "sales"]

pane = main.Pane.__new__(main.Pane)
pane.workbook, pane.planning, pane.looks, pane.outputs = "Sales.xlsx", False, {"excel_read", "memory_save"}, {Path(tempfile.gettempdir()).resolve() / "tasks" / "b1.output"}
W, H = main.ROOT, Path.home()
BOOK, SENT = Path(tempfile.mkdtemp()) / "Budget.xlsx", main.ATTACHED / "test-gate" / "Budget.xlsx"  # a file on the computer, and one that the user attached
SENT.parent.mkdir(parents=True, exist_ok=True)
BOOK.write_bytes(b""), SENT.write_bytes(b"")
CASES = [
    (main.SHEETS, {"workbook": str(BOOK), "sheets": ["Plan"]}, "ask"), (main.SHEETS, {"workbook": str(BOOK)}, "ask"), (main.SHEETS, {"workbook": str(SENT), "sheets": ["Plan"]}, None),
    (main.SHEETS, {"workbook": "Open.xlsx", "sheets": ["Plan"]}, "ask"), (main.SHEETS, {"workbook": str(BOOK.parent / "gone.xlsx")}, None),  # the tool says that it is not there
    ("TaskStop", {"task_id": "b1"}, None), ("Read", {"file_path": str(Path(tempfile.gettempdir()) / "tasks" / "b1.output")}, "allow"), ("Read", {"file_path": str(Path(tempfile.gettempdir()) / "tasks" / "b2.output")}, "ask"),
    ("Skill", {"skill": "x"}, None), ("mcp__xl__excel_read", {}, None),
    ("Read", {"file_path": str(TEAM / "plugins" / "sales" / "skills" / "a" / "SKILL.md")}, "allow"), ("Read", {"file_path": str(TEAM / "claude-databricks" / "_kb" / "tables.md")}, "allow"),
    ("Read", {"file_path": str(main.USER_SKILLS / "synced" / "b" / "SKILL.md")}, "allow"),
    ("Read", {"file_path": str(H / "Desktop" / "a.xlsx")}, "ask"), ("Read", {"file_path": "../server/main.py"}, "ask"),
    ("Glob", {"pattern": "../../**", "path": str(main.USER_SKILLS)}, "ask"),
    ("Bash", {"command": "python --version"}, "ask"), ("PowerShell", {"command": "dir"}, "ask"),
    (main.WEB + "tabs_create_mcp", {}, "allow"), (main.WEB + "navigate", {"url": "https://example.com"}, None), (main.WEB + "file_upload", {"paths": ["C:/x/.env"]}, "deny"),
    ("WebFetch", {"url": "https://example.com"}, "ask"), ("mcp__flow__flow_status", {}, "ask"),
    ("Bash", {"command": "cat ../x/.env"}, "deny"), ("Bash", {"command": "type a\\token_cache.json"}, "deny"),
    ("Read", {"file_path": "C:/x/.env"}, "deny"), ("Read", {"file_path": "C:/x/.credentials.json"}, "deny"), ("Read", {"file_path": "C:/x/.tool/my_session.bin"}, "deny"), ("Read", {"file_path": "C:/x/cookies.sqlite"}, "deny"),
    ("Grep", {"pattern": "a", "path": "C:/u/.ssh"}, "deny"), ("Read", {"file_path": str(W / "home" / "remote-mcp.json")}, "deny"),
    ("Write", {"file_path": str(W / "server" / "main.py"), "content": ""}, "deny"), ("Edit", {"file_path": "prefs.json"}, "deny"),
    ("Write", {"file_path": str(W / "Claude x Databricks.xll"), "content": ""}, "deny"), ("Edit", {"file_path": "../addin/Steps.cs"}, "deny"), ("Write", {"file_path": str(W / "docs" / "new.md"), "content": ""}, "deny"),
    ("Read", {"file_path": str(W / "home" / "databricks.bin")}, "deny"), ("Bash", {"command": "cp databricks.bin a.txt"}, "deny"), ("Bash", {"command": "cat ~/.databrickscfg"}, "deny"),
    ("Write", {"file_path": str(H / ".claude" / "settings.json"), "content": ""}, "deny"),
    ("Write", {"file_path": "note.md", "content": "mentions .env only in the text"}, "ask"),
]


async def go():
    bad = 0
    for mode in ("default", "auto"):
        pane.mode = mode
        for name, args, want in CASES:
            r = await pane.gate({"tool_name": name, "tool_input": args}, None, None)
            got = r.get("hookSpecificOutput", {}).get("permissionDecision")
            if mode == "auto" and want == "ask":
                want = None
            if got != want:
                bad += 1
                print("BAD", mode, name, args, "want", want, "got", got)
    rules = [("python a.py --x 1", "python a.py --y 2", True), ("python a.py", "python b.py", False), ("python -c 1", "python -c 2", False),
             ("python a.py; del x", "python a.py", False), ('python "C:/a b/r.py" 1', 'python "C:/a b/r.py" 2', True)]
    for a, b, same in rules:
        if (pane.rule("Bash", {"command": a}) == pane.rule("Bash", {"command": b})) != same:
            bad += 1
            print("BAD rule", a, "|", b)
    a, b = ({"workbook": str(BOOK), "sheets": [s]} for s in ("Plan", "Calc"))
    if pane.rule(main.SHEETS, a) != pane.rule(main.SHEETS, b) or pane.rule(main.SHEETS, a) == pane.rule(main.SHEETS, {"workbook": "Open.xlsx"}) or pane.describe(main.SHEETS, a)["note"] != str(BOOK):
        bad += 1
        print("BAD: a yes holds for one workbook")
    for wrong in ("Sales.xlsx", str(BOOK.with_suffix(".env")), str(BOOK.parent / "gone.xlsx")):  # this workbook, no workbook, no file
        try:
            pane.source(wrong)
            bad += 1
            print("BAD source", wrong)
        except RuntimeError:
            pass
    long = "echo start\n" + "x" * 5000 + "\ndel /q *.*"  # the end of a long command must not be hidden from who approves it
    shown = pane.describe("Bash", {"command": long})["code"], pane.describe("Write", {"file_path": "a.txt", "content": "y" * 30_000 + "END"})["code"]
    if shown[0] != long or not shown[1].startswith("(Long text: only the first 20,000 of 30,003 characters are shown)"):
        bad += 1
        print("BAD approval card", [len(s) for s in shown])
    pane.planning = True  # Plan first: only look until the user has said yes
    for name, args, want in [("mcp__xl__excel_read", {}, None), ("mcp__xl__memory_save", {}, None), ("mcp__xl__excel_write", {}, "deny"), ("mcp__xl__excel_compare", {"left": {}}, None), ("mcp__xl__excel_compare", {"to_sheet": "Differences"}, "deny"), ("mcp__xl__excel_what_if", {"action": "compare"}, None), ("mcp__xl__excel_what_if", {"action": "show"}, "deny"), ("mcp__xl__excel_clean", {}, "deny"), (main.SHEETS, {"workbook": str(BOOK)}, "deny"), ("Bash", {"command": "dir"}, "deny"), ("Write", {"file_path": "note.md"}, "deny"), ("WebSearch", {"query": "x"}, "ask"), ("Skill", {"skill": "x"}, None), (main.WEB + "read_page", {}, None), (main.WEB + "form_input", {}, "deny"), (main.WEB + "computer", {"action": "screenshot"}, "deny")]:
        got = (await pane.gate({"tool_name": name, "tool_input": args}, None, None)).get("hookSpecificOutput", {}).get("permissionDecision")
        if got != want and (pane.mode, want) != ("auto", "ask"):
            bad += 1
            print("BAD while planning", name, "want", want, "got", got)
    shutil.rmtree(SENT.parent)
    shutil.rmtree(BOOK.parent)
    print("PASS" if not bad else f"{bad} failed")
    sys.exit(bool(bad))

asyncio.run(go())
