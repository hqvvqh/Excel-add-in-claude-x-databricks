# For developers

How the add-in is built, tested and released. Users find their guides in the [README](../README.md).

## How it fits together

```
Excel  ──  Claude x Databricks.xll  ──  the pane (a web page)  ──  the assistant (Python)  ──  Claude Code  ──  Claude
 addin/ (C#)                        pane/ (JavaScript)         server/                 └─  Databricks SQL warehouse
```

Everything runs on the user's computer. The assistant is a local server on `http://localhost:47831` that only answers its own page. Excel starts it when it is needed.

| Folder | What is in it |
|---|---|
| `addin/` | The .xll, in C# (Excel-DNA, .NET Framework 4.8). `AddIn.cs`: buttons, Ctrl+Alt+Q and one pane per Excel window. `Pane.cs`: the web page in the pane (WebView2) and the keyboard fixes. `Server.cs`: starts the assistant. `Bridge.cs`: carries out what the page asks for, on Excel's own thread, and waits while Excel is busy. `Steps.cs`: every step there is. |
| `pane/` | The page, without a framework. `bridge.js` gives the steps of the .xll the shape of Office.js (`Excel.run`, `load`, `sync`). `excel.js`: everything that touches the workbook. `auto.js`: Auto tables. `connect.js`: the two ways to connect to Databricks. `app.js`: the chat. `more.js`: skills menu, settings, permission cards, Remote Control. `pick.js`: dropdowns and calendars. |
| `server/` | The assistant. `main.py`: FastAPI, one Claude Code session per pane over `/ws`, the tools, and the permission rules in `Pane.gate`. `connection.py`: the sign-in to Databricks. `db.py`: read-only queries. `explain.py`: SQL errors in plain words. `prefs.py`: model, permissions, instructions, memory. `prompt.md`: the system prompt. |
| `setup/` | `Install.cmd` and `Uninstall.cmd` start the scripts in here. `install.ps1` does the work. `window.ps1` is the window around it: it reads the output of `install.ps1 -Window`, so a new step or text there needs a look here too. |
| `docs/` | The guides, in English (`en`) and Vietnamese (`vi`), and their pictures. |
| `test/` | See below. |
| `home/` | Made on each computer, never in git: settings, the encrypted Databricks connection, the working folder of the chats. |

The setup of the Auto tables lives in the workbook (custom XML part `urn:claude-x-databricks`). A mark in the comment of the Excel table finds it again after a rename.

Errors that nobody expected are in `server.log` (the assistant) and in `%LOCALAPPDATA%\Claude x Databricks`: `addin.log` (the .xll) and `setup.log` (the installer).

## Build

```
dotnet build -c Release addin/AddIn.csproj
```

Works on Windows and Linux with the .NET SDK, and also puts the finished files in place: `Claude x Databricks.xll` for 64-bit Excel, the rest in `addin/x64` and `addin/x86`. They are in git, because users have no .NET SDK: commit them with every change in `addin/`. Excel locks an .xll that is loaded, so close Excel before a build or a `git pull`.

Only the C# code needs a build. After a change in `pane/`, close and open the pane. After a change in `server/`, run `setup/stop.ps1` and open the pane again.

## Test

```
python test/all.py
```

runs everything that needs no Excel, no Databricks and no Claude account. It uses the packages of `server/requirements.txt`, Node.js, the .NET SDK and Playwright, and says what it had to skip. The same runs on every push, on Windows and Linux (`.github/workflows/test.yml`).

| | |
|---|---|
| `test_*.py` | The assistant: SQL guard, error texts, permission rules, who may connect, Stop, going from chat to chat, what the tools pass on, installing Claude Code and signing in to Claude, both ways to connect to Databricks. `test_docs.py`: the links and pictures of the guides |
| `fill_test.js` | Loading data into tables, on a stand-in for Excel (`mock-excel.js`). With `addin`: through the C# code, on the made-up Excel in `addin/test` |
| `pane_test.js` | The page in a browser: `chat_test.js`, `connect_test.js`, `form_test.js`, `run_test.js` |

**Look at the page without Excel:** `python test/serve.py --demo`, then open http://localhost:47831/mock. It comes with a made-up workbook and a made-up Databricks (any workspace address, token `dapi-good`). Without `--demo` it uses your own Claude Code and Databricks.

**In the real Excel:** `python test/self_test.py` starts an Excel of its own with an empty workbook, asks you to open the pane, checks tables, undo, charts and the pane, and writes `self-test.txt`. `test/excel.py` talks to the pane of such an Excel, for tests of your own. Do this before every release: the made-up Excel cannot show everything that the real one does.

**With a Claude account:** `test_agent.py` (a real chat with a scripted pane, start `test/serve.py` first) and `test_no_window.py` (run it with `pythonw`: no terminal window may open).

## Guides and pictures

A change that users can see also belongs in `docs/en` and `docs/vi`. The two have the same headings and pictures; `test_docs.py` checks that.

The pictures are not screenshots of a real Excel. `node test/pictures/make.js` draws all of them from the real page of the pane and a made-up workbook (`test/demo.js`), so they never show real data. With a name it draws one: `node test/pictures/make.js approve`. `node test/pictures/gif.js` makes the two films of the README in the same way, and needs ffmpeg. Look at the result before you commit it.

## Release

1. Raise `<Version>` in `addin/AddIn.csproj` and write what changed in [CHANGELOG.md](CHANGELOG.md).
2. Build, run `python test/all.py`, and `python test/self_test.py` on a computer with Excel.
3. Commit and merge into `main`. The download link in the guides gives the ZIP file of that branch, and `.gitattributes` keeps the tests and the C# code out of it.
4. Make a release on GitHub, so that people can still find the older versions.
