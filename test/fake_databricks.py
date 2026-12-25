"""A stand-in for Databricks on this computer: signing in, tokens, the list of SQL warehouses, and simple queries (SQLite, with
the error texts of Databricks). start() also takes the place of the web browser: what Databricks would show there is
answered at once. It does not prove that the real Databricks behaves the same."""
import base64
import hashlib
import http.server
import json
import re
import secrets
import sqlite3
import sys
import threading
import urllib.parse
import urllib.request
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import connection

HOST = "adb-1234567890123456.7.azuredatabricks.net"
WAREHOUSES = [{"id": "aaaa1111bbbb2222", "name": "Sales reporting", "state": "STOPPED"}, {"id": "cccc3333dddd4444", "name": "Finance", "state": "RUNNING"},
              {"id": "eeee5555ffff6666", "name": "Data science", "state": "STOPPED"}]


class Databricks:
    """What it does can be changed during a test."""
    says = "yes"          # or an error of the sign-in, such as "access_denied", or "nothing"
    lives = 3600          # seconds that a token is good for
    allow_refresh = True
    pats = {"dapi-good"}  # access tokens made by hand
    no_list = False       # tokens that may not list the SQL warehouses
    no_list_text = "Provided token does not have required scopes: sql"
    warehouses = WAREHOUSES

    def __init__(self):
        self.codes, self.access, self.refresh, self.renewed, self.opened = {}, set(), None, 0, []


fake = Databricks()


class Handler(http.server.BaseHTTPRequestHandler):
    def log_message(self, *args):
        pass

    def answer(self, status, body, **headers):
        body = body if isinstance(body, bytes) else json.dumps(body).encode()
        self.send_response(status)
        for k, v in {"Content-Length": str(len(body)), **headers}.items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        url = urllib.parse.urlsplit(self.path)
        q = dict(urllib.parse.parse_qsl(url.query))
        if url.path == "/oidc/.well-known/oauth-authorization-server":
            return self.answer(200, {"token_endpoint": f"{fake.base}/oidc/v1/token"})
        if url.path == "/oidc/oauth2/v2.0/authorize":
            assert q["client_id"] == "databricks-sql-python" and q["response_type"] == "code" and q["code_challenge_method"] == "S256"
            assert q["scope"] == "sql offline_access" and q["redirect_uri"] in [f"http://localhost:{p}" for p in range(8020, 8025)]
            if fake.says == "nothing":
                return self.answer(200, b"the sign-in page")
            code = secrets.token_hex(8)
            fake.codes[code] = q
            back = {"code": code, "state": q["state"]} if fake.says == "yes" else {"error": fake.says, "error_description": "The user is not in this account", "state": q["state"]}
            return self.answer(302, b"", Location=f"{q['redirect_uri']}?{urllib.parse.urlencode(back)}")
        if url.path == "/api/2.0/sql/warehouses":
            token = self.headers.get("Authorization", "").removeprefix("Bearer ")
            if token not in fake.access | fake.pats:
                return self.answer(403, b"Invalid Token", **{"WWW-Authenticate": 'Bearer error="invalid_token", error_description="Invalid access token"'})  # as the real one does
            if fake.no_list:
                return self.answer(403, {"error_code": "PERMISSION_DENIED", "message": fake.no_list_text})
            page = int(q.get("page_token", 0))  # two at a time
            return self.answer(200, {"warehouses": fake.warehouses[page:page + 2], "next_page_token": str(page + 2) if fake.warehouses[page + 2:] else ""})
        self.answer(404, {})

    def do_POST(self):
        q = dict(urllib.parse.parse_qsl(self.rfile.read(int(self.headers["Content-Length"])).decode()))
        assert self.path == "/oidc/v1/token" and q["client_id"] == "databricks-sql-python"
        if q["grant_type"] == "authorization_code":
            asked = fake.codes.pop(q["code"], None)  # good for one time
            proof = base64.urlsafe_b64encode(hashlib.sha256(q["code_verifier"].encode()).digest()).decode().rstrip("=")
            if not asked or asked["code_challenge"] != proof or asked["redirect_uri"] != q["redirect_uri"]:
                return self.answer(400, {"error": "invalid_grant", "error_description": "The code is not valid"})
        elif not fake.allow_refresh or q["refresh_token"] != fake.refresh:
            return self.answer(400, {"error": "invalid_grant", "error_description": "Refresh token is invalid"})
        else:
            fake.renewed += 1
        access, fake.refresh = secrets.token_hex(8), secrets.token_hex(8)
        fake.access.add(access)
        self.answer(200, {"access_token": access, "refresh_token": fake.refresh, "token_type": "Bearer", "expires_in": fake.lives})


def browse(url):
    fake.opened.append(url)

    def go():
        with urllib.request.urlopen(url) as r:
            fake.page = r.read().decode()
    fake.tab = threading.Thread(target=go, daemon=True)
    fake.tab.start()
    return True


def shown():
    """What the browser showed last."""
    fake.tab.join(5)
    return fake.page


# ---------- queries ----------

class Cursor:
    """The part of a cursor of the Databricks connector that server/db.py uses."""

    def __init__(self, db):
        self.db, self.cursor, self.endless, self.ended, self.polls = db, db.cursor(), False, threading.Event(), 0

    def __enter__(self):
        return self

    def __exit__(self, *args):
        pass

    def execute(self, sql):
        pass  # SET

    def execute_async(self, sql, params=None):
        ask = sql.removeprefix("DESCRIBE QUERY")
        self.describe, self.endless = ask != sql, "range(4000000000000)" in sql and ask == sql  # a query that never finishes
        ask = re.sub(r"range\((\d+)\)", lambda m: f"(with recursive r(id) as (select 0 union all select id + 1 from r where id < {min(int(m[1]), 1000)} - 1) select id from r)", ask)
        if re.search(r"^\s*select\s+\w+,\s*sum\(", ask) and "group by" not in ask:
            raise RuntimeError("[MISSING_GROUP_BY] The query does not include a GROUP BY clause. Add GROUP BY. SQLSTATE: 42803; line 1 pos 0")
        try:
            self.cursor.execute(ask.replace("main.sales.", "main."), {k: str(v) for k, v in (params or {}).items()})
        except sqlite3.Error as e:
            raise RuntimeError(self.explain(str(e), sql)) from None

    @staticmethod
    def explain(error, sql):
        """What SQLite says, as Databricks says it."""
        def at(word):
            m = re.search(rf"(?<![\w.]){re.escape(word)}" + (r"(?!\w)" if word[-1:].isalnum() else ""), sql)
            line = sql.count("\n", 0, m.start()) + 1
            return line, m.start() - sql.rfind("\n", 0, m.start()) - 1
        if m := re.match(r'near "(.+)": syntax error', error):
            return "[PARSE_SYNTAX_ERROR] Syntax error at or near '%s'. SQLSTATE: 42601 (line %d, pos %d)" % (m[1], *at(m[1]))
        if m := re.match(r"no such column: (?:\w+\.)?(\w+)", error):
            known = sorted(set(re.findall(r" as (\w+)", sql)), key=lambda c: c[:4] != m[1][:4])
            return "[UNRESOLVED_COLUMN.WITH_SUGGESTION] A column, variable, or function parameter with name `%s` cannot be resolved. Did you mean one of the following? [%s]. SQLSTATE: 42703; line %d pos %d" \
                % (m[1], ", ".join(f"`{c}`" for c in known), *at(m[1]))
        if m := re.match(r"(?:no such table: |unknown database )(\S+)", error):
            name = re.search(rf"[\w.]*\b{re.escape(m[1].split('.')[-1])}[\w.]*", sql)[0]
            return f"[TABLE_OR_VIEW_NOT_FOUND] The table or view `{name.replace('.', '`.`')}` cannot be found. Verify the spelling. SQLSTATE: 42P01"
        return f"[INTERNAL_ERROR] {error}"

    def is_query_pending(self):
        self.polls += 1
        return not self.ended.wait(.2) and (self.endless or self.polls < 3)  # nothing is ready at once

    def cancel(self):
        self.ended.set()

    def get_async_execution_result(self):
        pass

    @property
    def description(self):
        return [("col_name",), ("data_type",), ("comment",)] if self.describe else self.cursor.description

    def fetchmany(self, n):
        if not self.describe:
            return self.cursor.fetchmany(n)
        row = self.cursor.fetchone() or [""] * len(self.cursor.description)
        return [(c[0], {int: "bigint", float: "double"}.get(type(v), "string"), "") for c, v in zip(self.cursor.description, row)]


class Connection:
    def __init__(self):
        self.db = sqlite3.connect(":memory:", check_same_thread=False)
        self.db.executescript("""create table orders (order_date text, region text, category text, net_sales real, quantity int);
            with recursive n(i) as (select 0 union all select i + 1 from n where i < 3999)
            insert into orders select date('2026-01-01', (i % 334) || ' days'), trim(substr('North CentreSouth ', 1 + 6 * (i % 3), 6)), trim(substr('Chairs   Desks    Lamps    ', 1 + 9 * (i / 3 % 3), 9)), 120.5 + i * 7919 % 900, 1 + i % 5 from n;""")

    def cursor(self):
        return Cursor(self.db)

    def close(self):
        self.db.close()


def open_sql():
    connection.token()
    return Connection() if connection.load() else real_open()  # not connected: the message of the real one


real_open = connection.open_sql


def start(file):
    """file: where the connection is kept during the test, in place of the user's own."""
    server = http.server.ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    fake.base = f"http://127.0.0.1:{server.server_port}"
    connection.FILE, connection.TEAM = Path(file), None
    connection._url = lambda host, path: fake.base + path
    connection.webbrowser.open = browse
    connection.open_sql = open_sql
    return fake
