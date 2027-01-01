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
| `addin/` | The .xll, in C# (Excel-DNA, .NET Framework 4.8). `AddIn.cs`: buttons, Ctrl+Alt+Q and one pane per Excel window. `Pane.cs`: the web page in the pane (WebView2) and the keyboard fixes. `Server.cs`: starts the assistant. `Bridge.cs`: carries out what the page asks for, on Excel's own thread, and waits while Excel is busy. `Steps.cs`: every step there is, for cells, tables and charts. `Formulas.cs`: calculating without writing, reading formulas, what-if tables and scenarios. `Objects.cs`: the steps for sheets, rows, filters, colour rules, checks, pivot tables, notes, names, shapes, the page setup and Goal Seek. `Slides.cs`: slides in PowerPoint. `Quote.cs`: the small box at the selected cells. `Notice.cs`: the message of Windows when Claude is done. |
| `pane/` | The page, without a framework. `bridge.js` gives the steps of the .xll the shape of Office.js (`Excel.run`, `load`, `sync`). `excel.js`: everything that touches the workbook, and Undo. `edit.js`: the operations for the steps in `Objects.cs` and `Slides.cs`. `check.js`: what only looks: calculating, comparing, following formulas, checking a workbook. `ranges.js`: Auto ranges, from reading the months in the headings to adding a column. `auto.js`: the tabs Auto tables and Auto ranges. `connect.js`: the two ways to connect to Databricks. `files.js`: the other open workbooks that Claude may read. `account.js`: how much of the Claude plan is used, and the accounts of the user. `app.js`: the chat. `shelf.js`: what runs in the background, the task list and the messages that wait, on top of the message box. `computer.js`: the warning when the memory runs full. `attach.js`: pictures and files in a message. `paths.js`: a pasted path as an icon and a name, and the icons of files. `more.js`: the choices below the message box, skills menu, settings, permission cards, Remote Control. `update.js`: new versions. `pick.js`: dropdowns and calendars. |
| `server/` | The assistant. `main.py`: FastAPI, one Claude Code session per pane over `/ws`, the tools, and the permission rules in `Pane.gate`. `edits.py`: the tools for the operations in `edit.js` (`TOOLS`) and `check.js` (`LOOKS`, which change nothing). `tasks.py`: the task list that Claude keeps. `background.py`: the commands that go on in the background, and the newest line that each of them printed. `computer.py`: how full the memory is. `accounts.py`: the Claude accounts of the user, each with a folder of its own for Claude Code. `connection.py`: the sign-in to Databricks. `db.py`: read-only queries. `update.py`: the version, and getting a newer one. `explain.py`: SQL errors in plain words. `prefs.py`: model, permissions, instructions, memory. `prompt.md`: the system prompt. |
| `setup/` | `Install.cmd` and `Uninstall.cmd` start the scripts in here. `install.ps1` does the work. `window.ps1` is the window around it: it reads the output of `install.ps1 -Window`, so a new step or text there needs a look here too. `excel.ps1` puts the add-in in the list of Excel, or takes it out. `update.ps1` puts a new version in place, or the old one back. |
| `docs/` | The guides, in English (`en`) and Vietnamese (`vi`), and their pictures. Also the website, see [Website](#website). |
| `test/` | See below. |
| `home/` | Made on each computer, never in git: settings, the encrypted Databricks connection, the working folder of the chats, and the files attached to them (60 days). |

The setup of the Auto tables and Auto ranges lives in the workbook (custom XML part `urn:claude-x-databricks`), in one list: a range has a `kind`, and an add-in from before 2.6 leaves it alone. A mark in the comment of the Excel table finds it again after a rename, a name in the workbook, `AutoRange_...`, does the same for a range.

Errors that nobody expected are in `server.log` (the assistant) and in `%LOCALAPPDATA%\Claude x Databricks`: `addin.log` (the .xll) and `setup.log` (the installer). `update.log` in the folder of the add-in is about the last update.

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
| `test_*.py` | The assistant: SQL guard, error texts, permission rules and Plan first, who may connect, Stop, starting Claude Code (`test_start.py`), messages while Claude works (`test_busy.py`), work in the background (`test_background.py`), the memory of the computer (`test_computer.py`), going from chat to chat, several Claude accounts (`test_accounts.py`), what the tools pass on, reading the other open workbooks (`test_files.py`), installing Claude Code and signing in to Claude, both ways to connect to Databricks, updating (with `update.ps1`, on Windows), the list of add-ins of Excel (`test_setup.py`, on Windows). `test_docs.py`: the links and pictures of the guides |
| `fill_test.js` | Loading data into tables (`fill_cases.js`) and into auto ranges (`range_cases.js`), what Claude can change (`edit_cases.js`) and what it can look up (`check_cases.js`), on a stand-in for Excel (`mock-excel.js`). With `addin`: loading data through the C# code, on the made-up Excel in `addin/test` |
| `pane_test.js` | The page in a browser: `account_test.js`, `chat_test.js`, `attach_test.js`, `paths_test.js`, `busy_test.js`, `quote_test.js`, `plan_test.js`, `connect_test.js`, `files_test.js`, `form_test.js`, `range_test.js`, `run_test.js`, `skills_test.js`, `team_test.js`, `update_test.js` |

**Look at the page without Excel:** `python test/serve.py --demo`, then open http://localhost:47831/mock. It comes with a made-up workbook and a made-up Databricks (any workspace address, token `dapi-good`), and with made-up Claude accounts: type `team`, `pro`, `max` or `console` as the code from the browser. Without `--demo` it uses your own Claude Code and Databricks.

**On the real Excel, without the pane:** build `addin/test-excel`, then `node test/fill_test.js excel`. It runs all cases through the C# code on a hidden Excel of its own, in about 10 minutes. `node test/fill_test.js excel "sort|filter"` runs only those groups, and `comma` in front sets a decimal comma: let that one finish, because it puts the setting of your Excel back at the end. Do this after every change in `addin/` or `edit.js`: sorting, filters, colour rules, pivot tables and shapes are tested nowhere else through the C# code. The slides only run when you name them, because that opens PowerPoint: `node test/fill_test.js excel PowerPoint`.

**The box at the cells:** `dotnet run -c Release --project addin/test-quote -- pictures`, on Windows. It presses real keys and clicks, so leave the mouse alone for a minute, and puts pictures of the box in the folder `pictures`. It also runs on every push: the pictures are in the file `box` of that run.

**In the real Excel, with the pane:** `python test/self_test.py` starts an Excel of its own with an empty workbook, asks you to open the pane, checks tables, undo, charts and the pane, and writes `self-test.txt`. `test/excel.py` talks to the pane of such an Excel, for tests of your own. Do this before every release: the made-up Excel cannot show everything that the real one does.

**With a Claude account:** `test_agent.py` (a real chat with a scripted pane, start `test/serve.py` first) and `test_no_window.py` (run it with `pythonw`: no terminal window may open).

## Guides and pictures

A change that users can see also belongs in `docs/en` and `docs/vi`. The two have the same headings and pictures; `test_docs.py` checks that.

The pictures are not screenshots of a real Excel. `node test/pictures/make.js` draws all of them from the real page of the pane and a made-up workbook (`test/demo.js`), so they never show real data. With a name it draws one: `node test/pictures/make.js approve`. `node test/pictures/gif.js` makes the films of the README and the website in the same way, and needs ffmpeg. Look at the result before you commit it.

`node test/pictures/logo.js` makes every file of the logo, from three drawings: one for large sizes, one for 32 and one for 16 pixels. The button in Excel gets it from the .xll, so build `addin/` after that.

## Website

GitHub Pages builds `docs/` with Jekyll and publishes it after every push to `main`: https://hqvvqh.github.io/Excel-add-in-claude-x-databricks/. It is for people who do not know GitHub, so nothing on it leads to a page of GitHub, except the source code and the issues.

- `docs/index.html` and `docs/vi/index.html` are the home pages. They have the same parts, which `test_docs.py` checks.
- The guides stay plain Markdown. `docs/_layouts/default.html` puts the header and footer around them and corrects the links that only work on GitHub.
- `docs/site/` holds the style, the fonts, the films (`gif.js`) and the picture that Teams or Zalo shows with a link (`node test/pictures/share.js`).

To see it on your computer: `gem install github-pages`, then `jekyll serve -s docs`. None of this is in the ZIP file of a release (`.gitattributes`).

## Release

1. Raise `VERSION` in `server/update.py` and write what is new in [CHANGELOG.md](CHANGELOG.md): users read this text in the pane. Only when something in `addin/` changed: raise `<Version>` in `addin/AddIn.csproj` too, and build. An update with another .xll has to wait until Excel is closed, so do not build without a reason.
2. Run `python test/all.py`, and `python test/self_test.py` on a computer with Excel.
3. Commit and merge into `main`.
4. Push a tag on `main`, with `v` and the version: `git tag v2.4.0`, then `git push origin v2.4.0`.

Then `.github/workflows/release.yml` tests that version and publishes the release, in about 5 minutes. It has the text from CHANGELOG.md and two files: `Claude-x-Databricks.zip`, which the download link in the guides gives (`.gitattributes` keeps the tests and the C# code out of it), and `latest.json`, in which every add-in reads what is new. When a test fails, nothing is published.

**From then on it reaches every user by itself**, so be careful with who can push a tag: two-factor sign-in for everyone with write access. To try a version yourself first, make the release by hand (**Releases > Draft a new release** on GitHub, with a new tag) and tick **Set as a pre-release**: no add-in looks at those. A version that turns out to be bad cannot be called back. Publish a higher one with the fix.

A folder with a `.git` folder in it is never updated: there the pane says that you use `git pull`.
