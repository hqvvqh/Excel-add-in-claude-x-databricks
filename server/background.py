"""Work in the background: a command that Claude started and does not wait for. Claude Code keeps what it prints in a file, so the user can see how far it is."""
import re
import time

EVERY = 2   # seconds between two looks
TAIL = 4000
STARTED = re.compile(r"\bID: (\w+)\)?\. Output is being written to: (.+?[\\/]\1\.output)\b")
COLOURS = re.compile(r"\x1b\[[0-9;?]*[A-Za-z]")


class Work:
    def __init__(self, task):
        self.id, self.text = task["task_id"], (task.get("description") or "")[:200]
        self.start = task.get("start_time") or time.time() * 1000
        self.tool = self.path = None  # the step in the chat, and the file. Both are known a moment later
        self.state = "stopped"        # how it ended: completed, failed or stopped
        self.size, self.last, self.at = 0, "", None

    def look(self):
        """Is there something new? The size tells it, not the time of the file: Windows only writes that down when the file is closed."""
        try:
            with open(self.path, "rb") as f:
                size = f.seek(0, 2)
                if size == self.size:
                    return False
                f.seek(max(0, size - TAIL))
                text = f.read().decode("utf-8", "replace")
        except (OSError, TypeError):
            return False
        self.size, self.at = size, time.time() * 1000
        lines = [s for s in map(str.strip, re.split(r"[\r\n]+", COLOURS.sub("", text))) if s]
        self.last = lines[-1][:200] if lines else self.last
        return True

    def view(self):
        return {"id": self.id, "tool": self.tool, "text": self.text, "start": self.start, "last": self.last, "at": self.at}
