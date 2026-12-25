"""python test/test_explain.py  (no connection needed; the texts are what a real Databricks says)"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "server"))
from explain import explain
Q = "\n\nselect month,\n  net_sale\nfrom t"
CASES = [
    ("[PARSE_SYNTAX_ERROR] Syntax error at or near '('. SQLSTATE: 42601 (line 3, pos 4)\n\n== SQL ==\n", Q, 1, "Typing error near “(”", 4),
    ("[PARSE_SYNTAX_ERROR] Syntax error at or near 'from': missing ')'. SQLSTATE: 42601 (line 4, pos 0)", Q, 1, "“)” is missing before “from”", 5),
    ("[PARSE_SYNTAX_ERROR] Syntax error at or near ')'. SQLSTATE: 42601 (line 5, pos 0)", Q, 1, "The query is not finished", 5),
    ("[PARSE_SYNTAX_ERROR] Syntax error at or near end of input. SQLSTATE: 42601 (line 3, pos 6)", Q, 0, "The query is not finished", 5),
    ("[UNRESOLVED_COLUMN.WITH_SUGGESTION] A column, variable, or function parameter with name `a`.`net_sale` cannot be resolved. Did you mean one of the following? [`a`.`net_sales`, `b`.`net_sales`, `month`]. SQLSTATE: 42703; line 3 pos 2", Q, 1, "There is no column “a.net_sale”", 4),
    ("[TABLE_OR_VIEW_NOT_FOUND] The table or view `main`.`sales`.`orderz` cannot be found. Verify", "select *\nfrom main.sales.orderz", 1, "Table “main.sales.orderz” was not found", 2),
    ("[UNRESOLVED_ROUTINE] Cannot resolve routine `summ` on search path [`system`]. SQLSTATE: 42883; line 2 pos 7", "select summ(1)", 1, "There is no function “summ”", 1),
    ("[MISSING_GROUP_BY] The query does not include a GROUP BY clause. SQLSTATE: 42803; line 1 pos 0", Q, 0, "GROUP BY is missing or incomplete", None),
    ("[AMBIGUOUS_REFERENCE] Reference `month` is ambiguous, could be: [`a`.`month`, `b`.`month`]. SQLSTATE: 42704; line 2 pos 7", "select month", 1, "“month” exists in more than one table", 1),
    ("[UNBOUND_SQL_PARAMETER] Found the unbound parameter: mth. Please", Q, 0, "Parameter “mth” has no value", None),
    ("[SOMETHING_NEW] Text of the error. SQLSTATE: 1", Q, 0, "Databricks could not run this query", None),
    ("HTTPSConnectionPool: Max retries exceeded", Q, 0, "Databricks cannot be reached", None),
    ("Send one statement at a time.", Q, 0, "Send one statement at a time.", None),
]
bad = 0
for text, sql, wrapped, title, line in CASES:
    r = explain(RuntimeError(text), sql, wrapped)
    if (r["title"], r.get("line")) != (title, line):
        bad += 1; print("FAIL", r, "want", title, line)
r = explain(RuntimeError(CASES[4][0]), Q, 1)
bad += (r["word"], r["suggest"]) != ("net_sale", ["net_sales", "month"])

# errors that lead to the connection screen
for text, code, title, connect in [("Error during request to server: Invalid access token..", 401, "Databricks did not accept your sign-in", True), ("Error during request to server: x", 403, "Databricks did not accept your sign-in", True),
                                   ("Error during request to server: x", 404, "Your SQL warehouse was not found", True), ("Error during request to server: x", 503, "Error during request to server: x", None)]:
    e = RuntimeError(text)
    e.context = {"http-code": code}
    r = explain(e, Q, 0)
    if (r["title"], r.get("connect")) != (title, connect):
        bad += 1; print("FAIL", r, "want", title)
print("FAIL" if bad else "PASS", len(CASES) + 5, "cases,", bad, "wrong")
sys.exit(bool(bad))
