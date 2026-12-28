"""The files of a release: the ZIP file that people download, latest.json, in which an installed add-in reads what is new (server/update.py),
and notes.md, the text on GitHub. release.yml runs it with the TAG."""
import hashlib
import json
import os
import re
import subprocess
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "server"))
import update


def notes(version):
    """What CHANGELOG.md says about a version."""
    found = re.search(rf"^## {re.escape(version)}\n(.+?)(?=^## |\Z)", (ROOT / "docs" / "CHANGELOG.md").read_text(encoding="utf-8"), re.S | re.M)
    if not found or not found[1].strip():
        sys.exit(f"docs/CHANGELOG.md does not say what is new in {version}.")
    return found[1].strip()


def make(out, tag):
    if tag != f"v{update.VERSION}":
        sys.exit(f"The tag of the release is {tag}, but server/update.py says {update.VERSION}. Delete the tag, and push v{update.VERSION}, or change the version first.")
    new = notes(update.VERSION)
    file = Path(out).resolve() / update.ZIP
    subprocess.run(["git", "archive", "--format=zip", "--prefix=Claude x Databricks/", "-o", str(file), "HEAD"], cwd=ROOT, check=True)
    data = file.read_bytes()
    latest = {"tag": tag, "date": time.strftime("%Y-%m-%dT%H:%M:%SZ", time.gmtime()), "notes": new, "size": len(data), "sha256": hashlib.sha256(data).hexdigest()}
    (Path(out) / "latest.json").write_text(json.dumps(latest, ensure_ascii=False, indent=1), encoding="utf-8")
    (Path(out) / "notes.md").write_text(new + "\n", encoding="utf-8")


if __name__ == "__main__":
    make(".", os.environ["TAG"])
