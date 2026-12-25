"""Queries on Databricks for the add-in: read-only SQL, a few at a time, values as Excel wants them."""
import contextlib
import datetime as dt
import decimal
import math
import re
import threading

import connection

TIME_LIMIT = 1800   # seconds. Nobody waits longer, and a forgotten query slows down the warehouse for everyone
MAX_ROWS = 200_000  # rows one import may write to a sheet
SESSIONS = 6        # queries that may run at the same time: two runs of 3, because a stopped query needs up to 5 seconds to end

_FIRST = {"select", "with", "show", "describe", "desc", "explain"}
_BANNED = re.compile(
    r"\b(insert|update|delete|merge|drop|create|alter|truncate|grant|revoke|copy|call|execute|"
    r"optimize|vacuum|refresh|undrop|msck|put|remove)\b", re.I)
# Functions that can send data outside Databricks or read files
_BANNED_FN = re.compile(r"\b(http_request|remote_query|read_files|java_method|reflect|try_reflect|ai_\w+)\s*\(", re.I)
_NOISE = re.compile(r"'(?:[^'\\]|\\.|'')*'|\"(?:[^\"\\]|\\.)*\"|`[^`]*`|--[^\n]*|/\*.*?\*/", re.S)


class SqlRejected(ValueError):
    pass


def _bare(sql):
    """The statement without its comments, and with texts and quoted names blanked out."""
    return _NOISE.sub(lambda m: " " if m[0][:2] in ("--", "/*") else " x ", sql)


def wrap(sql: str, before: str, after="") -> tuple[str, int]:
    """The query with something around it, and how many lines that put before it. Only for SELECT and WITH; SHOW, DESCRIBE and such stay as they are."""
    sql = check_sql(sql)
    word = re.search(r"[a-z]+", _bare(sql), re.I)[0].lower()
    return (f"{before}\n{sql}\n{after}", 1) if word in ("select", "with") else (sql, 0)


def kind_of(sql_type: str) -> str:
    """'decimal(38,6)' -> the kind of column in Excel, the same words as column() uses."""
    t = sql_type.lower()
    return "date" if t == "date" else "datetime" if t.startswith("timestamp") else "number" if re.match(r"(tiny|small|big)?int\b|float|double|decimal|boolean", t) else "text"


def check_sql(sql: str) -> str:
    """Return the statement if it is a single read-only query, else raise SqlRejected."""
    sql = sql.strip().rstrip(";").strip()
    bare = _bare(sql)
    words = re.findall(r"[a-z_]+", bare.lower())
    if not words or words[0] not in _FIRST:
        raise SqlRejected("Only queries that read data can be used here. Start with SELECT or WITH.")
    if ";" in bare:
        raise SqlRejected("Send one statement at a time.")
    hit = _BANNED.search(bare) or _BANNED_FN.search(bare)
    if hit:
        raise SqlRejected(f"'{hit.group(0).strip()}' is not allowed: this add-in only reads data. "
                          "If it is a column name, wrap it in backticks.")
    return sql


def cell(v):
    """Convert a Databricks value to something Excel accepts through JSON."""
    if v is None:
        return ""
    if isinstance(v, bool) or isinstance(v, int):
        return v if abs(v) < 10**15 else str(v)
    if isinstance(v, (float, decimal.Decimal)):
        v = float(v)
        return v if math.isfinite(v) else ""
    if isinstance(v, dt.date):
        day = v.replace(tzinfo=None) if isinstance(v, dt.datetime) else dt.datetime(v.year, v.month, v.day)
        n = (day - dt.datetime(1899, 12, 30)).total_seconds() / 86400
        if n < 2:
            return str(day.date())  # Excel has no dates before 1900
        n -= n < 61  # Excel counts a 29 Feb 1900 that never existed: 1 Jan 1900 is day 1, not 2
        return int(n) if n == int(n) else n
    return str(v)[:32000]  # the pane keeps text such as "=1+1" from becoming a formula


def column(col):
    """One column of a result: its kind and its values for Excel. Whole columns are much faster than cell by cell."""
    v = next((x for x in col if x is not None), "")
    if isinstance(v, dt.date):  # also datetime
        day = {x: cell(x) for x in set(col)}  # a date is repeated on many rows
        timed = isinstance(v, dt.datetime) and any(x and x.time() != dt.time() for x in day)
        return "datetime" if timed else "date", [day[x] for x in col]
    if isinstance(v, str):
        return "text", [x[:32000] if x else "" for x in col]
    return "number" if isinstance(v, (int, float, decimal.Decimal)) else "text", [cell(x) for x in col]


class Databricks:
    """A few connections, opened when they are needed and reused, so several tables can load side by side."""

    def __init__(self):
        self._idle = []                              # connections nobody uses now
        self._slots = threading.Semaphore(SESSIONS)
        self._opening = threading.Lock()             # one at a time: the first may have to open the sign-in page

    def _open(self):
        conn = connection.open_sql()
        with conn.cursor() as c:
            c.execute(f"SET STATEMENT_TIMEOUT = {TIME_LIMIT}")
        return conn

    def close(self):
        """After a change of the connection. A query that still runs goes on to its end."""
        while self._idle:
            with contextlib.suppress(Exception):
                self._idle.pop().close()

    def query(self, sql: str, limit: int, params=(), off=None):
        """Run a read-only query. params: [{name, type, value}] bound to :name markers, never pasted
        into the SQL. off: a threading.Event that is set when nobody waits for the answer any more.
        Returns (columns, kinds, rows, truncated)."""
        sql, off = check_sql(sql), off or threading.Event()
        bound = {p["name"]: dt.date.fromisoformat(p["value"]) if p["type"] == "date" else p["value"] for p in params}
        with self._slots:
            if off.is_set():  # stopped while it waited for its turn
                raise RuntimeError("Stopped")
            connection.token()  # renews the sign-in when it is time, or says that it has ended
            for attempt in (1, 2):
                conn = self._idle.pop() if self._idle else None
                fresh = conn is None
                if fresh:
                    with self._opening:
                        conn = self._open()
                try:
                    with conn.cursor() as cur:
                        cur.execute_async(sql, bound or None)  # a query started with execute() goes on running on Databricks after a cancel
                        while not off.is_set() and cur.is_query_pending():
                            pass  # Databricks answers when the query is done, or after 5 seconds
                        if off.is_set():
                            with contextlib.suppress(Exception):  # it may just have finished
                                cur.cancel()
                            raise RuntimeError("Stopped")
                        cur.get_async_execution_result()
                        cols = [c[0] for c in cur.description]
                        raw = cur.fetchmany(limit + 1)
                    self._idle.append(conn)
                    break
                except Exception as e:
                    # A connection left idle for hours is closed by the server, or its sign-in has ended: drop it and try
                    # once more. An error in the query itself starts with [CODE] and may also contain these words (CLOSEDATE)
                    stale = re.search(r"^\s*\[INVALID_HANDLE|^(?!\s*\[).*(session|connection|closed|expired|access.token|unauthori[sz]ed)", str(e), re.I | re.S)
                    if stale:
                        self._idle.clear()
                    else:
                        self._idle.append(conn)
                    if fresh or not stale or attempt == 2 or off.is_set():
                        raise
        data = [column(c) for c in zip(*raw[:limit])] or [("text", [])] * len(cols)
        return cols, [k for k, _ in data], [list(r) for r in zip(*(v for _, v in data))], len(raw) > limit
