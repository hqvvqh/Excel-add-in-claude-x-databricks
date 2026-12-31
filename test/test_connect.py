"""Offline: the two ways to connect to Databricks, on the stand-in in fake_databricks.py.   python test/test_connect.py"""
import importlib.util
import shutil
import sys
import tempfile
import threading
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import fake_databricks
from fake_databricks import HOST, connection, shown

import db
from explain import explain

FILE = Path(tempfile.mkdtemp()) / "home" / "databricks.bin"
fake = fake_databricks.start(FILE)
never = threading.Event()


def problem(fn, *args):
    try:
        fn(*args)
    except connection.Problem as e:
        return e.info
    raise SystemExit(f"NO PROBLEM: {fn.__name__} {args}")


# the address, however the user copied it
for text in (HOST, f"https://{HOST}/", f" https://{HOST}/sql/warehouses/abc?o=123#x ", f"jdbc:databricks://{HOST}:443/default;httpPath=/sql/1.0/warehouses/a1", HOST.upper()):
    assert connection.address(text) == HOST, text
for text in ("dbc-a1b2345c-d6e7.cloud.databricks.com", "123456789.9.gcp.databricks.com"):
    assert connection.address(f"https://{text}/?o=1") == text
for text in ("https://acme.databricks.com/?o=123", "acme.databricks.com"):  # shared by all workspaces of a company
    e = problem(connection.address, text)
    assert e["field"] == "host" and "Server hostname" in e["text"], e
for text in ("", "my workspace", "https://example.com", f"https://{HOST}.example.com/", f"https://example.com/{HOST}", "https://accounts.azuredatabricks.net/login", "https://login.databricks.com"):
    assert problem(connection.address, text)["field"] == "host", text
assert connection.http_path("sql/1.0/warehouses/a1b2") == "/sql/1.0/warehouses/a1b2" == connection.http_path(f"HTTP path: /sql/1.0/warehouses/a1b2 ")
assert connection.http_path("/sql/protocolv1/o/123/0101-abc") == "/sql/protocolv1/o/123/0101-abc" and problem(connection.http_path, "/sql/a")["field"] == "path"
print("ok   addresses")

# nothing chosen yet
assert connection.state() == {"way": None, "host": "", "warehouse": "", "team": False}
e = problem(connection.open_sql)
assert e["connect"] and explain(connection.Problem("A", "b", connect=True))["connect"]

# 1. SSO
got = connection.sign_in(HOST, never)
assert "You are signed in" in shown() and got["access"] in fake.access and got["until"] > time.time() + 3000
listed = connection.warehouses(HOST, got["access"])
assert [(w["name"], w["on"]) for w in listed] == [("Finance", True), ("Data science", False), ("Sales reporting", False)], listed  # both pages, the running one first
connection.save({"way": "sso", "host": HOST, "path": listed[0]["path"], "warehouse": "Finance"} | got)
assert connection.state() == {"way": "sso", "host": HOST, "warehouse": "Finance", "team": False}
print("ok   SSO")

# kept on this computer, and on Windows not readable for anyone else
kept = FILE.read_bytes()
connection.saved = None
assert connection.load()["access"] == got["access"] and connection.token() == got["access"]
if sys.platform == "win32":
    assert got["access"].encode() not in kept and b"databricks" not in kept
    print("ok   the file is encrypted")
FILE.write_bytes(b"from another computer")
connection.saved = None
assert connection.load() == {} and connection.state()["way"] is None

# a token near its end is renewed once, also when several queries need it at the same time
connection.save({"way": "sso", "host": HOST, "path": listed[0]["path"], "warehouse": "Finance"} | got | {"until": time.time() + 60})
out = []
lanes = [threading.Thread(target=lambda: out.append(connection.token())) for _ in range(5)]
[t.start() for t in lanes], [t.join() for t in lanes]
assert len(set(out)) == 1 and out[0] != got["access"] and fake.renewed == 1, (out, fake.renewed)
connection.saved = None
assert connection.token() == out[0] and fake.renewed == 1  # the new one was kept
print("ok   renewing")

# the sign-in has ended: say so, and what to do. Not only once
connection.save(connection.load() | {"until": 0})
fake.allow_refresh = False
for _ in 1, 2:
    e = problem(db.Databricks().query, "select 1", 5)
    assert e["title"] == "Your Databricks sign-in has ended" and e["connect"], e
fake.allow_refresh = True

# in the browser: refused, cancelled, nobody there, and answers that are not for us
fake.says = "access_denied"
assert "not in this account" in problem(connection.sign_in, HOST, never)["text"] and "did not sign you in" in shown()
fake.says = "nothing"
connection.SIGN_IN_LIMIT = 2
assert problem(connection.sign_in, HOST, never)["title"] == "Nobody signed in"
connection.SIGN_IN_LIMIT = 30
off = threading.Event()
threading.Timer(.5, off.set).start()
t = time.time()
assert problem(connection.sign_in, HOST, off)["title"] == "Sign-in cancelled" and time.time() - t < 2


refused = []


def stranger(url):
    def go():
        port = connection.urllib.parse.parse_qs(url)["redirect_uri"][0]
        for path in ("/favicon.ico", "/?code=stolen&state=guess"):
            try:
                connection.urllib.request.urlopen(port + path, timeout=5)
            except connection.urllib.error.HTTPError as e:
                refused.append(e.code)
        fake.says = "yes"
        fake_databricks.browse(url)
    threading.Thread(target=go, daemon=True).start()
    return True


connection.webbrowser.open = stranger
assert connection.sign_in(HOST, never)["access"] in fake.access and refused == [404, 404]
connection.webbrowser.open = lambda url: False
assert problem(connection.sign_in, HOST, never)["title"] == "Your browser did not open"
assert "access token" in problem(connection.sign_in, "adb-1.2.databricks.azure.cn", never)["text"]
print("ok   sign-ins that fail")

# 2. an access token
e = problem(connection.warehouses, HOST, "dapi-wrong")
assert e["field"] == "token" and "Invalid access token" in e["detail"], e
connection.save({"way": "token", "host": HOST, "path": listed[1]["path"], "warehouse": "Data science", "access": "dapi-good"})
assert connection.token() == "dapi-good" and len(connection.warehouses(HOST, "dapi-good")) == 3 and "dapi" not in str(connection.state())
fake.no_list = True
assert connection.warehouses(HOST, "dapi-good") is None
fake.no_list_text = "You cannot access this resource"  # whatever it says: the token itself is good
assert connection.warehouses(HOST, "dapi-good") is None
e = RuntimeError("[INSUFFICIENT_PERMISSIONS] Insufficient privileges: x")
assert "function" in explain(e)["text"]
connection.save(connection.load() | {"way": "sso"})
assert "function" not in explain(e)["text"]
print("ok   access token")

# a connection that the team shares: found from any depth, used when the user chose nothing, and signed in again when its sign-in has ended
team = Path(tempfile.mkdtemp()).resolve()  # Windows may give the short form of the path
(team / "claude-databricks" / "_connection").mkdir(parents=True)
cache = team / "token_cache.json"
cache.write_text("old")
(team / "claude-databricks" / "_connection" / "db_connection.py").write_text(f"""
TOKEN_CACHE_PATH = {str(cache)!r}
def get_connection():
    import os
    if os.path.exists(TOKEN_CACHE_PATH): raise KeyError("access_token")
    return "the team's connection"
""")
SCRIPTS = """
TOKEN_CACHE_PATH = %r
ran = []
class Conn:
    def cursor(self): return self
    def __enter__(self): return self
    def __exit__(self, *a): pass
    def execute(self, sql): ran.append(sql)
    def close(self): ran.append("closed")
def get_connection():
    import os
    if os.path.exists(TOKEN_CACHE_PATH): raise KeyError("access_token")
    return Conn()
"""


def copy_in(folder):
    folder.mkdir(parents=True)
    shutil.copy(connection.__file__, folder)
    spec = importlib.util.spec_from_file_location("copied", folder / "connection.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


ours = copy_in(team / "tools" / "excel" / "server")
assert ours.TEAM == team and ours.state() == {"way": "team", "host": "", "warehouse": "", "team": True}
assert ours.open_sql() == "the team's connection" and not cache.exists() and len(list(team.glob("token_cache.expired-*.json"))) == 1
assert copy_in(Path(tempfile.mkdtemp()) / "server").TEAM is None  # and nobody else notices
print("ok   the team's connection")

# the same sign-in, renewed for scripts while the add-in is connected in another way
team = Path(tempfile.mkdtemp()).resolve()
(team / "claude-databricks" / "_connection").mkdir(parents=True)
cache = team / "token_cache.json"
cache.write_text("old")
(team / "claude-databricks" / "_connection" / "db_connection.py").write_text(SCRIPTS % str(cache))
sys.modules.pop("db_connection", None)
ours = copy_in(team / "tools" / "excel" / "server")
ours.renew_team()
import db_connection
assert db_connection.ran == ["SELECT 1", "closed"] and not cache.exists() and len(list(team.glob("token_cache.expired-*.json"))) == 1, db_connection.ran
print("ok   the sign-in of scripts")

connection.forget()
assert not FILE.exists() and connection.state()["way"] is None and not list(FILE.parent.iterdir())
print("PASS")
