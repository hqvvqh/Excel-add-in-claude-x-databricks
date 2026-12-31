"""The connection to Databricks. The user picks one of two ways: sign in with SSO in the browser, or paste an access token.

A team can also share a ready-made connection, see TEAM. What the user chose is kept in home/databricks.bin, encrypted
for this Windows user. Tokens never go to the page or to Claude."""
import base64
import contextlib
import hashlib
import http.server
import json
import re
import secrets
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import webbrowser
from datetime import date
from pathlib import Path

FILE = Path(__file__).resolve().parents[1] / "home" / "databricks.bin"

# A folder above the add-in that holds claude-databricks/_connection/db_connection.py with a function get_connection().
# Then everyone who works in that folder is connected without doing anything
TEAM = next((p for p in Path(__file__).resolve().parents if (p / "claude-databricks" / "_connection" / "db_connection.py").exists()), None)

# SSO uses the sign-in app that every Databricks account has for the Python connector. It allows only these ports
APP, PORTS = "databricks-sql-python", range(8020, 8025)
SIGN_IN_LIMIT = 300  # seconds to finish in the browser
RENEW = 120          # seconds before its end that a token is renewed. More than 60: the connector asks for a new one that late
CLOUDS = (".azuredatabricks.net", ".cloud.databricks.com", ".gcp.databricks.com", ".cloud.databricks.us", ".databricks.azure.us", ".databricks.azure.cn")
WRONG_TOKEN = re.compile(r"invalid.{0,10}token|expired|revoked|unauthori[sz]ed access|\bIP\b", re.I)  # why Databricks refuses a token altogether
TOKEN_ONLY = (".databricks.azure.us", ".databricks.azure.cn")

lock = threading.RLock()
renewing = threading.Lock()  # another one, because renewing takes a while and the page must not wait for it
saved = None                 # what FILE holds, once it was read


class Problem(Exception):
    """An error in words for the user. connect: the way out is the connection screen. field: what to correct there."""

    def __init__(self, title, text="", detail="", connect=False, field=None):
        super().__init__(f"{title}. {text}".strip())
        self.info = {"title": title, "text": text, "detail": detail, "connect": connect, "field": field}


# ---------- what is kept on this computer ----------

def _protect(data, back=False):
    """Encrypted by Windows, so that only this user on this computer can read it. Other systems only run the tests."""
    if sys.platform != "win32":
        return data
    import win32crypt
    return win32crypt.CryptUnprotectData(data, None, None, None, 0)[1] if back else win32crypt.CryptProtectData(data, None, None, None, None, 0)


def load():
    global saved
    with lock:
        if saved is None:
            saved = {}
            with contextlib.suppress(Exception):  # not there, or copied from another computer
                saved = json.loads(_protect(FILE.read_bytes(), back=True))
        return saved


def save(values):
    global saved
    with lock:
        FILE.parent.mkdir(exist_ok=True)
        fresh = FILE.with_suffix(".new")
        fresh.write_bytes(_protect(json.dumps(values).encode()))
        fresh.replace(FILE)
        saved = values


def forget():
    global saved
    with lock:
        FILE.unlink(missing_ok=True)
        saved = {}


def state():
    """For the page. Holds no token."""
    c = load()
    return {"way": c.get("way") or ("team" if TEAM else None), "host": c.get("host", ""), "warehouse": c.get("warehouse", ""), "team": bool(TEAM)}


# ---------- talking to the workspace ----------

def address(text):
    """The workspace in what the user pasted: the address of any page in Databricks, a JDBC address, or only the host name."""
    host = (re.search(r"[\w-]+(?:\.[\w-]+)+", text) or [""])[0].lower()
    if host.startswith(("accounts.", "login.")):
        raise Problem("This is the account page, not a workspace", "Open your workspace in Databricks and copy the address from there.", field="host")
    if host.endswith(".databricks.com") and not host.endswith(CLOUDS):  # a custom URL, such as acme.databricks.com: all workspaces of a company share it
        raise Problem("This address does not belong to one workspace", "In Databricks, open SQL Warehouses, click your warehouse, then Connection details. Copy the Server hostname from there and paste it here.", field="host")
    if not host.endswith(CLOUDS):
        raise Problem("This is not the address of a Databricks workspace", "Open Databricks in your browser and copy the whole address. It holds azuredatabricks.net, cloud.databricks.com or gcp.databricks.com.", field="host")
    return host


def _url(host, path):
    return f"https://{host}{path}"


def _call(url, token=None, form=None):
    head = {"Accept": "application/json", "User-Agent": "Claude-x-Databricks"} | ({"Authorization": f"Bearer {token}"} if token else {})
    try:
        with urllib.request.urlopen(urllib.request.Request(url, urllib.parse.urlencode(form).encode() if form else None, head), timeout=30) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        if why := re.search(r'error_description="([^"]+)"', e.headers.get("WWW-Authenticate") or ""):  # for a wrong token the reason is only here
            e.msg = why[1]
        with contextlib.suppress(ValueError, AttributeError):  # Databricks says why, mostly
            answer = json.loads(e.read())
            e.msg = answer.get("message") or answer.get("error_description") or answer.get("error") or e.msg
        raise
    except ValueError:
        raise Problem("This address does not answer like Databricks", "Check it in your browser, then paste it again.", field="host") from None
    except OSError as e:
        raise Problem("Databricks cannot be reached", "Check the address and your internet or VPN, then try again.", str(e)) from None


def warehouses(host, token, sso=False):
    """The SQL warehouses this user may use, running ones first. None: this token may not ask for the list."""
    found, page = [], ""
    try:
        while page is not None:
            answer = _call(_url(host, "/api/2.0/sql/warehouses" + (f"?page_token={urllib.parse.quote(page)}" if page else "")), token)
            found += answer.get("warehouses") or []
            page = answer.get("next_page_token") or None
    except urllib.error.HTTPError as e:
        if e.code == 403 and not sso and not WRONG_TOKEN.search(f"{e.headers.get('WWW-Authenticate')} {e}"):
            return None  # such as every token with the scope BI Tools: it may only run queries
        if e.code in (401, 403) and sso:
            raise Problem("Your account may not use SQL warehouses here", "You are signed in, but Databricks does not let you go on. Ask your Databricks administrator for access.", str(e)) from None
        if e.code in (401, 403):
            raise Problem("Databricks did not accept this", "Check that you copied the whole token, that it has not expired, and that it belongs to this workspace.", str(e), field="token") from None
        raise Problem("Databricks could not list your SQL warehouses", "Try again in a moment.", str(e)) from None
    return sorted(({"name": w["name"], "path": f"/sql/1.0/warehouses/{w['id']}", "on": w.get("state") == "RUNNING"} for w in found),
                  key=lambda w: (not w["on"], w["name"].lower()))


def http_path(text):
    """The HTTP path that the user copied by hand from "Connection details"."""
    path = (re.search(r"/?(sql/(?:1\.0/(?:warehouses|endpoints)/[\w-]+|protocolv1/o/\d+/[\w-]+))", text) or [None, ""])[1]
    if not path:
        raise Problem("This is not an HTTP path", "It looks like /sql/1.0/warehouses/1234567890abcdef.", field="path")
    return "/" + path


# ---------- way 1: SSO ----------

PAGE = """<!DOCTYPE html><html lang="en"><meta charset="utf-8"><title>Claude x Databricks</title>
<style>body{{font:16px/1.6 "Segoe UI",sans-serif;background:#FAF9F5;color:#141413;display:grid;place-content:center;min-height:90vh;text-align:center}}h1{{font:400 26px Georgia,serif;margin:0 0 6px}}</style>
<h1>{}</h1><p>{}</p></html>"""


def _tokens(answer):
    return {"access": answer["access_token"], "until": time.time() + float(answer.get("expires_in") or 3600)} | (
        {"refresh": answer["refresh_token"]} if answer.get("refresh_token") else {})


def _token_url(host):
    try:
        return _call(_url(host, "/oidc/.well-known/oauth-authorization-server"))["token_endpoint"]
    except (urllib.error.HTTPError, KeyError, TypeError):
        raise Problem("This address does not offer a sign-in", "Check that it is the address of your Databricks workspace.", field="host") from None


class _Server(http.server.ThreadingHTTPServer):
    allow_reuse_address = sys.platform != "win32"  # Windows would let us share a port where another program already listens


def _listen(handler):
    for port in PORTS:
        with contextlib.suppress(OSError):  # in use
            return _Server(("127.0.0.1", port), handler)
    raise Problem("The sign-in could not start", "Another program uses the ports 8020 to 8024. Restart the computer, then try again.")


def sign_in(host, off):
    """Open the browser and wait until the user has signed in there. off: a threading.Event that is set on Cancel.
    Returns the tokens. The proof key (PKCE) makes the answer of the browser worthless for any other program."""
    if host.endswith(TOKEN_ONLY):
        raise Problem("This Databricks cloud has no SSO sign-in for add-ins", "Choose “Connect directly” and use an access token.")
    token_url = _token_url(host)
    mark, key, got = secrets.token_urlsafe(16), secrets.token_urlsafe(48), {}

    class Back(http.server.BaseHTTPRequestHandler):
        timeout = 10

        def do_GET(self):
            answer = dict(urllib.parse.parse_qsl(urllib.parse.urlsplit(self.path).query))
            mine = answer.get("state") == mark  # anything else is not the answer: the icon of the page, or another program
            if mine:
                got.update(answer)
            text = ("Not found", "") if not mine else ("You are signed in", "You can close this page and go back to Excel.") if "code" in answer \
                else ("Databricks did not sign you in", "Go back to Excel to see why.")
            body = PAGE.format(*text).encode()
            self.send_response(200 if mine else 404)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def log_message(self, *args):  # the address holds the code
            pass

    with _listen(Back) as server:
        server.timeout = .5
        back = f"http://localhost:{server.server_port}"
        challenge = base64.urlsafe_b64encode(hashlib.sha256(key.encode()).digest()).decode().rstrip("=")
        page = _url(host, "/oidc/oauth2/v2.0/authorize?") + urllib.parse.urlencode({
            "response_type": "code", "client_id": APP, "redirect_uri": back, "scope": "sql offline_access", "state": mark,
            "code_challenge": challenge, "code_challenge_method": "S256"})
        if not webbrowser.open(page):
            raise Problem("Your browser did not open", "Choose a default browser in the Windows settings, then try again.")
        end = time.monotonic() + SIGN_IN_LIMIT
        while not got and not off.is_set() and time.monotonic() < end:
            server.handle_request()
    if off.is_set():
        raise Problem("Sign-in cancelled")
    if not got:
        raise Problem("Nobody signed in", "The sign-in page waits 5 minutes. Try again when you are ready.")
    if "code" not in got:
        raise Problem("Databricks did not sign you in", got.get("error_description") or got.get("error", ""))
    try:
        return _tokens(_call(token_url, form={"grant_type": "authorization_code", "client_id": APP, "code": got["code"], "redirect_uri": back, "code_verifier": key}))
    except (urllib.error.HTTPError, KeyError) as e:
        raise Problem("Databricks did not sign you in", "Try again. If it goes on, ask your Databricks administrator whether sign-ins from other apps are allowed.", str(e)) from None


def token():
    """The token for the next request, renewed when it is about to end."""
    with renewing:  # several queries at a time: one renews, the others wait for it
        c = load()
        if c.get("way") != "sso" or c["until"] - time.time() > RENEW:
            return c.get("access", "")
        try:
            new = c | _tokens(_call(_token_url(c["host"]), form={"grant_type": "refresh_token", "client_id": APP, "refresh_token": c.get("refresh", "")}))
        except (urllib.error.HTTPError, KeyError) as e:
            raise Problem("Your Databricks sign-in has ended", "Sign in again to go on.", str(e), connect=True) from None
        with lock:
            if saved is c:  # the user may have chosen another connection in the meantime
                save(new)
        return new["access"]


# ---------- a session for queries ----------

def open_sql():
    c = load()
    if not c:
        if TEAM:
            return _open_team()
        raise Problem("Databricks is not connected", "Press “Connect to Databricks” in the Auto tables tab.", connect=True)
    from databricks import sql  # takes a second, so not at the start of the server
    return sql.connect(server_hostname=c["host"], http_path=c["path"], user_agent_entry="Claude-x-Databricks",
                       credentials_provider=lambda: lambda: {"Authorization": f"Bearer {token()}"})


def renew_team():
    """The sign-in of the team's helper, which scripts and skills use too. Opens the browser only when it has ended, also when the add-in itself is connected in another way."""
    conn = _open_team()
    try:
        with conn.cursor() as c:
            c.execute("SELECT 1")
    finally:
        conn.close()


def _open_team():
    folder = str(TEAM / "claude-databricks" / "_connection")
    if folder not in sys.path:
        sys.path.insert(0, folder)
    import db_connection as helper
    try:
        return helper.get_connection()
    except KeyError as e:  # weekly: the kept sign-in has ended. Set it aside, so that the sign-in page opens
        cache = Path(helper.TOKEN_CACHE_PATH)
        if "access_token" not in str(e) or not cache.exists():
            raise
        cache.replace(cache.with_name(f"token_cache.expired-{date.today():%Y%m%d}.json"))
        return helper.get_connection()
