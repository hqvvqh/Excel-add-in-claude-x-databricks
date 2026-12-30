"""Stands in for the sign-in of Claude Code: `auth login`, `auth status` and `auth logout`, in the folder that CLAUDE_CONFIG_DIR names.
What is typed as the code from the browser says who signs in: team, pro, max or console."""
import json
import os
import sys

file, what = os.path.join(os.environ["CLAUDE_CONFIG_DIR"], ".credentials.json"), sys.argv[1:]
WHO = {"team": ("lan.nguyen@example.com", "o1", "Example Co", "team"), "pro": ("lan.nguyen@example.com", "o2", "lan.nguyen@example.com's Organization", "pro"),
       "max": ("lan@example.net", "o3", "Lan", "max"), "console": ("lan@example.net", "o4", "Example Lab", None)}
if what == ["--version"]:
    print("2.1.358 (Claude Code)")
elif what[:2] == ["auth", "login"]:
    print("If the browser did not open, visit: https://claude.example/oauth/authorize?a=1", flush=True)
    code = sys.stdin.readline().strip()
    if code not in WHO:
        print("Login failed.")
        sys.exit(1)
    with open(file, "w") as f:
        f.write(code)
    print("Login successful.")
elif what == ["auth", "logout"]:
    if os.path.exists(file):
        os.remove(file)
elif what == ["auth", "status"]:
    if not os.path.exists(file):
        print(json.dumps({"loggedIn": False, "authMethod": "none"}))
        sys.exit(1)
    with open(file) as f:
        email, org_id, org, plan = WHO[f.read()]
    print(json.dumps({"loggedIn": True, "authMethod": "claude.ai", "email": email, "orgId": org_id, "orgName": org, "subscriptionType": plan}))
