"""What the user set for the add-in on this computer: model, permissions, instructions and memory (home/prefs.json)."""
import json
import secrets
import time
from pathlib import Path

FILE = Path(__file__).resolve().parents[1] / "home" / "prefs.json"
DEFAULT = {"model": None, "effort": None, "mode": "default", "edits": "ask", "connectors": False, "files": True, "files_off": [], "instructions": "", "memory": [],
           "code": True, "updates": True, "news_hidden": None, "update_failed": None, "memory_full": True, "notify": True}  # edits: "ask" before cells with data change, "accept" what Undo can bring back, or show a "plan" first; files: may Claude read the other open workbooks, and which ones not; Code Mode in new chats; install new versions without asking; the version whose message was closed; the one that did not work here; say it when the memory of the computer runs full; tell the user in another window that Claude is done


def load():
    try:
        return DEFAULT | json.loads(FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return dict(DEFAULT)


def save(**changes):
    p = load() | {k: v for k, v in changes.items() if k in DEFAULT}
    FILE.parent.mkdir(exist_ok=True)
    fresh = FILE.with_suffix(".new")  # in two steps: a computer that switches off halfway does not lose the instructions and memories
    fresh.write_text(json.dumps(p, ensure_ascii=False, indent=1), encoding="utf-8")
    fresh.replace(FILE)
    return p


def remember(text, workbook=None):
    item = {"id": secrets.token_hex(3), "text": " ".join(text.split())[:500], "workbook": workbook, "at": int(time.time() * 1000)}
    save(memory=load()["memory"] + [item])
    return item


def forget(item_id):
    p = load()
    left = [m for m in p["memory"] if m["id"] != item_id]
    save(memory=left)
    return len(left) < len(p["memory"])


def brief(workbook):
    """The block sent to Claude with the first message, and again when something in it changes."""
    p = load()
    facts = [m for m in p["memory"] if m["workbook"] in (None, workbook)]
    out = []
    if p["instructions"].strip():
        out.append("Instructions from the user, for every chat:\n" + p["instructions"].strip())
    if facts:
        out.append("Memory (facts saved earlier, with their id):\n" + "\n".join(
            f"- [{m['id']}] {m['text']}" + (" (this workbook only)" if m["workbook"] else "") for m in facts))
    return "\n\n".join(out)
