# Claude x Databricks

Add-in (.xll) for Excel desktop on Windows. Its task pane shows a page from a local Python server that runs the user's own Claude Code (Claude Agent SDK) and Databricks. UI text is English, short, and in words that business users know.

Parts, build, tests and release: @docs/CONTRIBUTING.md

## Rules
- Only the pane touches Excel. Query rows go server → pane, never through Claude.
- Another workbook is only read, never changed. Its own pane reads it (`Pane.excel_in` in `main.py`), and only the requests that `across` allows go there. That page is mostly hidden, so nothing on this path may wait for a timer in the page. Only whole sheets do not go that way: this pane copies them (`SheetsFrom`), also from a closed file, which it opens to read. `Pane.source` says when the user is asked first. The other pane needs no .xll of its own: `Bridge` only brings a window to the front when a request writes.
- What only looks is in `check.js`, and its tools in `LOOKS`. With `excel_compare`, the rows of another workbook go from that page through the server to this page (`rows_in`), not through Claude.
- An auto range (`ranges.js`) never guesses: a name without a row, a heading that is gone or a name that comes twice stops that range before anything is written. A new month column always asks. The sheet is read again after the answer, because others go on meanwhile.
- The page gets no general access to Excel: something new needs its own step in `Steps.cs` or `Objects.cs`, a method in `bridge.js` and the same step in `test/mock-excel.js`.
- What Undo cannot bring back (a sheet with data, columns that other formulas use, ...) always asks, also with "Accept all edits": `safe` in `app.js`.
- Databricks is read-only (`check_sql` in `db.py`: SELECT / WITH and such). Tokens stay in `connection.py`: they never go to the page, to Claude, or into a log.
- Permission rules are in `Pane.gate`: deny sign-in files and the add-in's own files, read skills freely, ask for the rest.
- Claude Code only loads a skill by itself when the message starts with `/name`; the Excel context goes after it. A `/name` further on is text, and `prompt.md` tells Claude to load it.
- Instructions and memory travel in a `<user_settings>` block in the first message, because a resumed chat keeps its old system prompt.
- Each added Claude account has a config folder of its own in `~/.claude-x-databricks` (`accounts.py`); the main one stays `~/.claude`. Chats, skills, plugins and tasks are links to the main one, so any account can go on with any chat: delete the links before a folder, or what is behind them goes too. `settings.json` is copied before every start: without `cleanupPeriodDays` an account would clear the shared chats after 30 days.
- Switching account only happens when the user presses a button, never by itself, and holds for all panes. How much is used comes with the answers; `get_usage` is asked at most every 5 minutes for each account, because the service soon refuses it (429).
- Claude Code tells only once per process that a limit is reached. Every later message just ends in the error `rate_limit` (`Pane.stopped`).
- Code Mode (Claude writes code that calls the tools) only starts when its variable is in `settings`, not in `env` (`CODE` in `main.py`). Each tool that the code calls still comes by `Pane.gate`, and the code reaches no file and no network by itself. A chat that began without it never gets it; one that began with it can go on without, as Remote Control does. It does not work in a cloud session, so test it on Windows.
- The browser is Claude in Chrome (`--chrome`), only for the chat where the user switched it on (`Pane.browser`), and without Code Mode: Anthropic does not support the two together. Claude Code itself asks for each website; `on_website` only shows that question. Tests open nothing but example.com.
- Plan first is our own (`planning` in `Pane.gate`, the tool `show_plan`), not the plan mode of Claude Code: that one writes a file for programmers. While it is on, only what is in `looks` runs.
- A file in the text of a message (`paths.js`) is an icon and a name only on the screen. The message box holds the name, `m.text` the full path: read the box with `typed()`, and write a message back into it with `Paths.short`.
- A message that is sent while a tool runs is read right after that tool. One with a `/skill`, or one that comes during the last text, gets an answer of its own: `run_turn` goes on until each message has its answer.
- In PowerPoint only slides are added, and only what this chat added is removed (`slidesMade`). Nothing is saved. A chart that cannot be linked becomes a picture, because otherwise the whole workbook travels inside the presentation.
- Never open a real Remote Control session in tests (`test/serve.py` starts a stand-in).
- Never put a real workspace address, warehouse, table name or company figure in the repo. Examples use `adb-1234567890123456.7.azuredatabricks.net` and `main.sales.orders`.
- Updates install by themselves (`server/update.py`, `setup/update.ps1`). The new version runs its own `update.ps1`, with the `home` of the old one: settings and saved setups of older versions must keep working. `.xll` and `addin/` only change with a reason, because then an update has to wait for Excel.
- The name "Claude x Databricks" is in the registry, in `%LOCALAPPDATA%`, in the setup inside workbooks and in table comments: a new name breaks saved workbooks.
- Several people can have the workbook open, and Excel does not tell the pane what a colleague changed in the setup. So change it only through `change` in `excel.js`, which reads it again first, and give `saveJob` only what is new: a run saves its result, never the query.

## What real Excel does (found by testing, keep it this way)
- Automatic calculation recalculates after every write, so loads run with manual calculation (`quiet` in `excel.js`); the user's mode is put back, also at the next start if the pane was closed halfway.
- While the selected cell is inside a table, writing on that sheet is 20 times slower. Requests that write more than 10,000 cells first move the selection out of the table, and back afterwards (`Steps.Park`).
- Change the number of rows with `table.resize()` only: deleting all rows of a table crashes Excel. `insert()` below a table silently unmerges wider merged cells, see `withMerged`.
- Text from a query follows the Excel column: where that holds numbers, '2026' is loaded as a number, otherwise SUMIFS and FILTER miss it (`wantsNumbers`). '007' and numbers of 16 digits or more stay text.
- `activate()` and `select()` only work in the workbook that is in front (InactiveWorkbook). With a chart selected there are no selected cells (InvalidSelection).
- A table cannot grow over merged cells, not even empty ones: `setRows` moves them down first, `addColumns` to the right.
- The place of an auto range is a name in the workbook, `AutoRange_...`: Excel moves it along with inserted rows and renamed sheets. The add-in cannot read which cells a chart uses, so after a new column it only says that the chart may still end at the old month.
- `CustomXMLParts.SelectByNamespace` keeps following the workbook: a part that is added later is in the list too. `WriteSetup` copies the list first, or it deletes what it has just saved.
- `Evaluate` reads a formula in the language of the thread that asks (`Bridge.InEnglish`), takes 255 characters, and says #VALUE! to what it cannot read and to newer errors such as #CALC!. It also runs macros, so only the functions in `Known` (`Formulas.cs`) pass.
- `EntireColumn.Hidden` of more columns only tells about the first: `Hidden` in `Steps.cs` looks at the width. An address of more areas, `A1,C3`, needs the separator of the user (`Range`).
- Grouping a pivot table by date does nothing with the periods unless By is 1. A calculated field only leaves the values by `Visible = false` of its item.
- The decimal comma of Excel is a setting of the user, also when a test sets it: a test that is stopped halfway leaves it there.
- A wrong formula gives 0x800A03EC in one cell, but OutOfMemoryException in a block of cells.
- Text that nobody coloured has a colour of the theme. `Font.Color` gives 0 for it, the same as black, but writing 0 back makes a blue table header black (`Look`).
- When all cells of a table are written at once, Excel turns the table into normal cells: `Fill` writes the first row apart. A block with a text above about 8,200 characters does not give its formulas: `Read` asks for it in halves.
- `FormatConditions`: reading `DupeUnique` on a sheet that is not in front crashes Excel. The formulas of colour rules and checks are relative to the active cell and in the user's own separators, so `Objects.At` selects the first cell meanwhile and `English` / `Own` translate.
- The arrow of a dropdown in a cell is in `Worksheet.Shapes` once its cell was selected, and refuses to say where it is (`IsArrow`).
- A pivot filter that is set while `ManualUpdate` is on stays empty on a sheet that is not in front.
- Excel loads the add-ins in the registry values `OPEN`, `OPEN1`, ... and stops at the first number that is missing. When it closes it can write that list again and drop what was added meanwhile, sometimes up to half a minute after its window is gone. So the setup adds the .xll through `AddIns` of the open Excel, or waits until the program is gone (`setup/excel.ps1`). An update never does this: the user can have taken the tick away.
- Sheets of another workbook go by way of a new one (`SheetsFrom`). Copied straight to where they go, Excel takes a name or a table that is there already for the one that the formulas mean, and says nothing: every figure is wrong. In between, those get another name. Sheets of one call go together, or their formulas point back at the other file. Excel leaves out dropdowns and colour rules that read a sheet that does not come along. Between a workbook that counts dates from 1900 and one from 1904 all dates move 4 years, so that is refused.
- `GoalSeek` stops at a difference of 0.001 (`MaxChange`), which is far too much for a margin or a percentage: `Goal` makes it smaller meanwhile. The old value is put back, and the page writes the new one with the usual card and Undo.
- The box at the cells is a window on a thread of its own, because Excel keeps some keys for itself on its thread. A click in Excel is for another thread, so only `GetAsyncKeyState` knows about it. Windows says that it draws the line around the box on a virtual computer too, but it does not: `Quote.cs` draws its own.
- Excel remembers the shortcuts of Office.js add-ins in `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef\AggregatedCache`, and they win over the .xll, also when that add-in is gone.

## What others found, and the .xll allows for
- Excel refuses everything while a cell is edited or a dialog is open: `Bridge` tries again until it is over.
- After a click in the pane, typing in a cell can end up in the pane, and the pane takes no clicks while a cell is edited (WebView2Feedback issue 951): `Focus` in `Pane.cs`.
- A block of cells with a text above 8,203 characters is refused, so long texts are written one by one. A cell with the format Text gets its text without an apostrophe in front.

## Databricks and chats
- Two ways to connect, both in `connection.py`. SSO: OAuth with PKCE in the browser, through the public app `databricks-sql-python` that every Databricks account has; it allows only the ports 8020 to 8024. Directly: an access token. With the scope BI Tools it may only run queries, so any 403 on the list of warehouses means "paste the HTTP path", except when Databricks calls the token itself wrong: that is in the header `WWW-Authenticate`, not in the text (`WRONG_TOKEN`). What the user chose is in `home/databricks.bin`, encrypted by Windows for this user.
- A third one appears only when a folder above the add-in holds `claude-databricks/_connection/db_connection.py` with `get_connection()`: a team can share a ready-made connection, and with it its plugins and notes. See docs/en/for-it.md. Scripts use its sign-in too: `databricks_script_sign_in` renews it, because Claude may not touch that file.
- `connection.token()` runs before every query: an error inside the connector's own token call would lose its text. Tokens are renewed 2 minutes before their end, because the connector keeps one until 1 minute before.
- A connection whose sign-in has ended fails for ever: `Databricks.query` drops all idle ones and tries once more.
- The form checks a query with `DESCRIBE QUERY` (about 1 s, nothing runs), then loads 5 rows as examples.
- Queries use `execute_async` + `cancel`, so Stop really ends them in the warehouse; limit 30 minutes, 3 at a time. `Pane.stops` keeps runs, form checks and the sign-in apart.
- When a command in the background is done, Claude Code goes on by itself, without a message (`goes_on`). So `Pane.listen` always reads: the SDK keeps 100 messages, and after that it passes on nothing any more, not even a question for permission. That chat then stood still until the user wrote something.
- As long as `Pane.running` holds something, a chat is not idle: whatever starts Claude Code again (settings, account, update, "Close idle chats") waits, because the command ends with it.
- Starting Claude Code takes about 6 s, and up to a minute on a busy computer whose security software reads the program first. Windows then holds the thread that starts it, so `start_aside` does that on another one. `Pane.switch` does it in the background; the message loop in `socket` must never wait for it.
- Claude Code and its commands run at normal priority. Lower, and Git Bash hardly runs on a busy computer: a script of seconds took minutes.
- The effort changes in an open chat (`set_effort`), except back to Standard. What does need a new start gets it right after the answer (`complete`), not at the next message.

## On a developer's computer
- The Claude desktop app keeps changes to `HKCU\Software` in a private copy, also for an Excel that it starts. So run `Install.cmd` from Explorer, and start Excel from the taskbar to test what a user has.
- Real-Excel tests of your own run on a copy of a workbook, never on the original.
