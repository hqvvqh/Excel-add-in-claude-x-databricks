"""Turn a Databricks error into words a business user can act on."""
import re

import connection

_NAME = r"((?:`[^`]*`\.?)+|\S+)"


def _plain(name):
    return name.replace("`", "")


def _last(name):
    return _plain(name).split(".")[-1]


def explain(e, sql="", wrapped=0):
    """-> {title, text, detail, line?, word?, suggest?, connect?}. line counts from 1 in the query as the user typed it;
    `wrapped` = lines this app put before it. connect: the way out is the connection screen."""
    if hasattr(e, "info"):  # already in plain words, see connection.py
        return dict(e.info)
    raw = str(e).strip()
    code = (re.match(r"\[([A-Z0-9_]+)", raw) or [None, ""])[1]
    out = {"title": raw[:300], "text": "", "detail": ""}
    if not code:
        low, answer = raw.lower(), str((getattr(e, "context", None) or {}).get("http-code"))
        if answer in ("401", "403") or re.search(r"unauthori[sz]ed|\b401\b|oauth|invalid_grant|access.token|token expired", low):
            out.update(title="Databricks did not accept your sign-in", text="It may have ended, or your account may not use this SQL warehouse. Connect again.", detail=raw, connect=True)
        elif answer == "404":
            out.update(title="Your SQL warehouse was not found", text="It may have been deleted. Choose another one.", detail=raw, connect=True)
        elif re.search(r"getaddrinfo|enotfound|max retries|timed? ?out|connection (?:refused|reset|aborted)|network", low):
            out.update(title="Databricks cannot be reached", text="Check your internet or VPN, then try again.", detail=raw)
        elif type(e).__module__.startswith("databricks"):
            out.update(title="Databricks could not run this query", text=raw.split("\n")[0][:240], detail=raw)
        return out

    body = re.sub(r"^\[[^\]]*\]\s*", "", raw)
    find = lambda p: (re.search(p, body) or [None, ""])[1]
    at = re.search(r"\bline (\d+),? pos (\d+)", raw)
    lead = sql[:len(sql) - len(sql.lstrip())].count("\n")
    count = sql.rstrip().rstrip(";").rstrip().count("\n") + 1
    line = int(at[1]) - wrapped + lead if at else None
    ended = line is not None and line > count
    out["detail"] = raw
    if line and 1 <= line <= count:
        out["line"] = line
    say = lambda title, text="", **more: out.update(title=title, text=text, **more)

    if code == "PARSE_SYNTAX_ERROR":
        near, missing = find(r"near '?(.+?)'?(?:: |\. |$)"), find(r"missing '(.+?)'")
        if ended or "end of input" in near.lower():
            say("The query is not finished", "Something is missing at the end, often a closing bracket or the last condition.", line=count)
        elif missing:
            say(f"“{missing}” is missing before “{near}”")
        else:
            say(f"Typing error near “{near}”", "Look just before this word: a comma, a bracket or a misspelled keyword is the usual cause.")
    elif code == "UNRESOLVED_COLUMN":
        name = find(rf"with name {_NAME} cannot")
        names = re.findall(r"`[^`]*`(?:\.`[^`]*`)*", (re.search(r"following\? \[(.*?)\]", body) or [None, ""])[1])
        say(f"There is no column “{_plain(name)}”", "Did you mean one of these?" if names else "Check the spelling. Text values need quotes, like '0101'.",
            word=_last(name), suggest=list(dict.fromkeys(_last(n) for n in names))[:4])
    elif code in ("TABLE_OR_VIEW_NOT_FOUND", "SCHEMA_NOT_FOUND", "NO_SUCH_CATALOG_EXCEPTION", "CATALOG_NOT_FOUND"):
        name = _plain(find(rf"(?:view|schema|catalog) {_NAME}"))
        say(f"Table “{name}” was not found", "Check the spelling. If the name is right, your Databricks account may not have access to it.")
        lines = [i for i, s in enumerate(sql.split("\n"), 1) if name.lower() in s.replace("`", "").lower()]
        if name and lines:
            out["line"] = lines[0]
    elif code == "UNRESOLVED_ROUTINE":
        name = _plain(find(rf"routine {_NAME}"))
        say(f"There is no function “{name}”", "Check the spelling of the function.")
    elif code in ("MISSING_GROUP_BY", "MISSING_AGGREGATION"):
        say("GROUP BY is missing or incomplete", "The query mixes totals with normal columns. Add GROUP BY ALL after the WHERE part.")
        out.pop("line", None)
    elif code == "AMBIGUOUS_REFERENCE":
        name, one = _plain(find(rf"Reference {_NAME} is")), _plain(find(r"could be: \[([^,\]]+)"))
        say(f"“{name}” exists in more than one table", f"Write the table name before it, for example {one}.")
    elif code == "UNBOUND_SQL_PARAMETER":
        name = find(r"parameter: (\w+)")
        say(f"Parameter “{name}” has no value", "Fill it in below the query.")
    elif code in ("CAST_INVALID_INPUT", "DATATYPE_MISMATCH", "CANNOT_PARSE_TIMESTAMP", "INVALID_PARAMETER_VALUE", "DIVIDE_BY_ZERO"):
        say("A value does not fit the calculation", body.split("SQLSTATE")[0].split("\n")[0][:240])
    elif code == "NUM_COLUMNS_MISMATCH":
        say("The parts of the UNION have different numbers of columns", "Every SELECT in a UNION needs the same columns in the same order.")
    elif code in ("INSUFFICIENT_PERMISSIONS", "PERMISSION_DENIED"):
        say("Your Databricks account does not have access to this data", "Ask the data team for access, then try again." + (
            " Does the query use a function that your company made? An access token may not be allowed to run it. Then sign in with SSO." if connection.load().get("way") == "token" else ""))
    else:
        say("Databricks could not run this query", body.split("SQLSTATE")[0].split("\n")[0][:240])
    return out
