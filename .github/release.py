"""The two files of a release: the ZIP file that people download, and latest.json, in which an installed add-in reads what is new (server/update.py).
release.yml runs it with TAG, DATE and NOTES of the release."""
import hashlib
import json
import os
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "server"))
import update


def make(out, tag, date, notes):
    if tag != f"v{update.VERSION}":
        sys.exit(f"The tag of the release is {tag}, but server/update.py says {update.VERSION}. Delete the release and its tag, and make it again with the tag v{update.VERSION}, or change the version first.")
    file = Path(out).resolve() / update.ZIP
    subprocess.run(["git", "archive", "--format=zip", "--prefix=Claude x Databricks/", "-o", str(file), "HEAD"], cwd=ROOT, check=True)
    data = file.read_bytes()
    latest = {"tag": tag, "date": date, "notes": notes.replace("\r\n", "\n").strip(), "size": len(data), "sha256": hashlib.sha256(data).hexdigest()}
    (Path(out) / "latest.json").write_text(json.dumps(latest, ensure_ascii=False, indent=1), encoding="utf-8")


if __name__ == "__main__":
    make(".", os.environ["TAG"], os.environ["DATE"], os.environ["NOTES"])
