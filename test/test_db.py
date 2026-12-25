"""python test/test_db.py         without Databricks
   python test/test_db.py live    also runs three small queries on the Databricks this computer is connected to"""
import datetime as dt
import decimal
import sys
import time
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
import db

GOOD = ["select 1", " WITH a AS (select 1 x) select * from a;", "show tables in main.sales", "describe main.sales.t",
        "select 'drop table x' as t, `update` from a -- delete\n", "select replace(a,'x','y'), data:insertid from t",
        "select * from t where d between :from_date and :to_date", "-- Net sales; by store\n/* v2 */\nwith a as (select 1 x) select * from a -- end"]
BAD = ["drop table x", "select 1; delete from t", "with a as (select 1) insert into t select * from a", "", "delete from t",
       "select http_request(conn => 'x', method => 'GET')", "select ai_query('m','x')", "/* select */ truncate table t",
       "explain delete from t", "-- select\ndrop table x", "'select' select 1", "select 1 -- x\n; drop table t", "select * from read_files('/x')", "set x=1", "use catalog main"]
for q in GOOD:
    db.check_sql(q)
for q in BAD:
    try:
        db.check_sql(q)
    except db.SqlRejected:
        continue
    raise SystemExit(f"NOT BLOCKED: {q}")
assert db.cell("=1+1") == "=1+1" and db.cell(dt.date(2026, 11, 1)) == 46327 and db.cell(decimal.Decimal("1.50")) == 1.5
# Excel's own numbers: 1 Jan 1900 is day 1, and there is nothing before it
assert [db.cell(dt.datetime(1900, 1, 1)), db.cell(dt.date(1900, 2, 28)), db.cell(dt.date(1900, 3, 1)), db.cell(dt.date(1899, 1, 1))] == [1, 59, 61, "1899-01-01"]
assert db.cell(dt.datetime(2026, 11, 1, 12)) == 46327.5
assert db.wrap(GOOD[-1], "x")[1] == 1 and db.wrap("select 1;", "SELECT * FROM (", ") LIMIT 5") == ("SELECT * FROM (\nselect 1\n) LIMIT 5", 1) and db.wrap("show tables", "x") == ("show tables", 0)
assert [db.kind_of(t) for t in ("date", "timestamp_ntz", "timestamp", "bigint", "int", "decimal(38,6)", "DOUBLE", "boolean", "string", "array<int>", "interval day")] == ["date", "datetime", "datetime", "number", "number", "number", "number", "number", "text", "text", "text"]
D = decimal.Decimal
for col, want in [([None, dt.datetime(2026, 11, 1)], ("date", ["", 46327])), ([dt.datetime(2026, 11, 1), dt.datetime(2026, 11, 1, 12)], ("datetime", [46327, 46327.5])),
                  ([dt.date(2026, 11, 1), None], ("date", [46327, ""])), ([None, "0101", ""], ("text", ["", "0101", ""])), ([None, None], ("text", ["", ""])), ([], ("text", [])),
                  ([D("1.50"), None], ("number", [1.5, ""])), ([1, 10**16], ("number", [1, str(10**16)])), ([True, False], ("number", [True, False])), ([["a", 1]], ("text", ["['a', 1]"]))]:
    assert db.column(col) == want, (col, db.column(col))
assert db.cell(float("nan")) == "" and db.cell(10**16) == str(10**16)


class Conn:
    """A connection that was left idle. error: what it says by now."""
    description = [("x",)]

    def __init__(self, error=None):
        self.error = error

    def cursor(self):
        return self

    def __enter__(self):
        return self

    def __exit__(self, *args):
        pass

    def execute_async(self, *args):
        if self.error:
            raise RuntimeError(self.error)

    is_query_pending = get_async_execution_result = close = lambda self: None

    def fetchmany(self, n):
        return [(1,)]


for error, new in {"Error during request to server: Invalid access token..": 1, "Error during request to server. HTTP 401 Unauthorized": 1,
                   "[INVALID_HANDLE.SESSION_CLOSED] x": 1, "Error during request to server: The token is expired": 1, "[UNRESOLVED_COLUMN] CLOSEDATE": 0}.items():
    w, opened = db.Databricks(), []
    w._open = lambda: opened.append(1) or Conn()
    w._idle = [Conn(error), Conn(error)]
    try:
        assert w.query("select 1", 5) == (["x"], ["number"], [[1]], False)
    except RuntimeError as e:
        assert not new and str(e) == error  # an error in the query is shown, and the connection stays
    assert len(opened) == new and len(w._idle) == 2 - new, (error, opened, w._idle)  # after a dead one: all old ones are gone, one new
print("PASS")
if "live" in sys.argv:
    w = db.Databricks()
    t = time.time()
    p = [{"name": "from_date", "type": "date", "value": "2026-11-01"}, {"name": "to_date", "type": "date", "value": "2026-11-30"},
         {"name": "s", "type": "text", "value": "0123' or 1=1"}, {"name": "n", "type": "number", "value": 2.5}]
    print(w.query("select :from_date as f, :to_date as t, :s as s, :n as n, date_add(:to_date,1) as x, date_format(:from_date,'yyyyMMdd') as k", 5, p), round(time.time() - t, 1), "s")
    t = time.time(); print([len(x) if isinstance(x, list) else x for x in w.query("select id, cast(id as string) s from range(20000)", 200000)], round(time.time() - t, 1), "s")
