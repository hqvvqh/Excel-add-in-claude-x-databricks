"""The task list that Claude keeps for a longer request, as the pane shows it. Claude Code has the tools for it: TaskCreate, TaskUpdate, TaskGet and TaskList."""
import re

TOOLS = ["TaskCreate", "TaskUpdate", "TaskGet", "TaskList"]
SHORT = 2  # so many steps need no list: the user sees them go by


class Tasks:
    def __init__(self):
        self.asked = {}    # what Claude asked for and has no answer to yet: id of the tool call -> (tool, input)
        self.all = {}      # number -> {text, state, plan}. A plan is what Claude lists in one go
        self.plans = set() # those that this answer works on

    def begin(self):
        """A new answer. An older plan comes back when Claude goes on with it."""
        self.asked, self.plans = {}, set()

    def ask(self, call, tool, args):
        self.asked[call] = tool, args

    def answer(self, call, text, failed):
        """What the tool said. True: the list has changed."""
        tool, args = self.asked.pop(call, ("", {}))
        if failed:
            return False
        if tool == "TaskCreate" and (number := re.search(r"#(\w+)", text)):
            plan = max(self.plans, default=max((t["plan"] for t in self.all.values()), default=0) + 1)
            self.all[number[1]] = {"text": args.get("subject") or "", "state": "pending", "plan": plan}
        elif tool == "TaskUpdate" and (task := self.all.get(str(args.get("taskId") or args.get("task_id") or args.get("id")))):
            task.update({k: v for k, v in (("text", args.get("subject")), ("state", args.get("status"))) if v})
            plan = task["plan"]
        else:
            return False
        self.plans.add(plan)
        return True

    def view(self):
        """[{text, state}], with state pending, in_progress or completed. Empty when it is not worth a list."""
        plan = [t for t in self.all.values() if t["plan"] in self.plans]
        return [{"text": t["text"], "state": t["state"]} for t in plan if t["state"] != "deleted"] if len(plan) > SHORT else []
