# For IT

[Home](../../README.md) · [Install](install.md) · [Connect to Databricks](connect-databricks.md) · [User guide](user-guide.md) · [Questions and problems](faq.md) · **For IT**

What you want to know before people in your company use Claude x Databricks.

## What it is

An Excel add-in (`.xll`, Excel-DNA) that shows a pane in Excel, and a local program in Python (the *assistant*) that the pane talks to. The assistant runs the user's own [Claude Code](https://code.claude.com/docs) and, if the user connects it, sends queries to Databricks. There is no server of ours, and no telemetry of ours.

```
Excel ── .xll ── pane (WebView2) ── assistant (localhost:47831) ─┬─ Claude Code ── Anthropic
                                                                 └─ Databricks SQL warehouse
```

## What is installed

Everything is for the current user only. Nothing needs admin rights.

| What | Where |
|---|---|
| The add-in, its Python packages (`.venv`) and its settings (`home`) | The folder that the user chose |
| Python 3.11 to 3.15, 64-bit. If it is missing, the installer offers Python 3.13 with winget | `%LOCALAPPDATA%\Programs\Python` |
| Claude Code, installed with Anthropic's own script when the user clicks **Install Claude Code** | `%USERPROFILE%\.local\bin` |
| Start menu shortcut. With `Install.cmd -StartWithWindows` also one in Startup | Start menu of the user |
| The path of the folder | `HKCU\Software\Claude x Databricks` |
| The add-in in the list of Excel: a value `OPEN`, `OPEN1`, `OPEN2` or so, with `/R "C:\...\Claude x Databricks.xll"` | `HKCU\Software\Microsoft\Office\16.0\Excel\Options` |
| Browser data and the logs of the pane and the setup | `%LOCALAPPDATA%\Claude x Databricks` |

Also needed: Windows 10 (1809 or later) or 11, Excel for Windows, .NET Framework 4.8 (in Windows since Windows 10 1903), and the Microsoft Edge WebView2 Runtime (in Windows 11).

## What can block it

- **Office policies** on add-ins, such as *Require that application add-ins are signed by Trusted Publisher* or *Disable all application add-ins*. The `.xll` is not signed. You can sign it with a certificate of your own.
- **Files from the internet:** Excel blocks an `.xll` that Windows has marked as downloaded. The installer removes this mark from the files in its own folder.
- **PowerShell:** `Install.cmd` runs `setup\window.ps1`, the window with the progress, and that runs `setup\install.ps1`. Both with `-ExecutionPolicy Bypass`. A policy that you set through Group Policy goes before that.
- **Security software:** the installer adds the `.xll` to the list of Excel in the registry, see above. Some products report it when a program other than Excel does that.
- **AppLocker or App Control:** the assistant is `.venv\Scripts\pythonw.exe` in the folder of the add-in, and Claude Code is `claude.exe` in the user's folder. The installer downloads the packages with `.venv\Scripts\uv.exe`. If that is blocked it uses pip, which takes longer.

## New versions

The add-in updates itself. At most twice a day the assistant reads which version is the latest [release](../../../../releases) on GitHub. It downloads that ZIP file into the folder `.update`, compares its checksum with the one in the release, and installs it when Excel is closed. If the new version does not start, the old one comes back. What happened is in `update.log`.

Once a day it also runs `claude update`, because Claude Code brings the models. That follows your own settings for Claude Code, such as `autoUpdatesChannel`, `minimumVersion` and `DISABLE_UPDATES`.

You want to check each version first? Put a file `home\prefs.json` with the text `{"updates": false}` in the folder that you give to your users. Then the add-in only looks for a new version when a user clicks **Look for a new version**. A user can change this in Settings; to rule that out, block the GitHub addresses below.

## Addresses that must be open

| For | Address |
|---|---|
| Claude Code | `api.anthropic.com`, `claude.ai`, `claude.com`, `platform.claude.com`, `downloads.claude.ai`. The [full list](https://code.claude.com/docs/en/network-config#network-access-requirements) of Anthropic is longer, for example for single sign-on |
| The browser, when a user switches it on | `bridge.claudeusercontent.com` |
| Databricks | Your workspace, for example `adb-1234567890123456.7.azuredatabricks.net`, port 443 |
| New versions of the add-in | `github.com`, `release-assets.githubusercontent.com` |
| While installing and updating | `pypi.org`, `files.pythonhosted.org`. If Python is missing also `www.python.org` and `cdn.winget.microsoft.com` |

The assistant itself listens on `localhost`, port 47831. During a sign-in with SSO it also listens on one of the ports 8020 to 8024, for at most 5 minutes. Neither can be reached from another computer.

## Databricks

**Sign in with SSO** is OAuth with PKCE, as the user (U2M), with the scopes `sql` and `offline_access`. It uses `databricks-sql-python`, the public OAuth app that Databricks publishes for its Python connector. If you have switched this app off in your account, users cannot sign in this way. Nor can they in Azure Government and Azure China: use a token there.

**Connect directly** uses a personal access token. The scope for a token of this kind is **BI Tools** (`sql:restricted-query`): it runs queries that read, and nothing else. So it cannot list the SQL warehouses, and the user pastes the HTTP path of one. It cannot run your own functions in Unity Catalog either. You decide in Databricks who may create tokens and how long they last.

For both, a user needs:

- *Can use* on a SQL warehouse,
- rights on the data in Unity Catalog. The add-in adds no rights of its own.

Every request carries the name `Claude-x-Databricks` in its user agent. Only statements that read are sent (`SELECT`, `WITH`, `SHOW`, `DESCRIBE` and such). At most 3 run at a time for each user, for at most 30 minutes, and at most 200,000 rows are loaded into one table.

## Data and safety

[Security](../SECURITY.md) says what goes where, what protects the user, and the limits. Two of them matter most to you:

- **Not for computers that several people use at the same time** (Remote Desktop Services, Citrix). Port 47831 is shared by everyone on such a computer.
- **What users send to Claude** falls under your agreement with Anthropic, or, with a personal plan, under the user's own. For work with company data, a Team or Enterprise plan is the better choice.

Each user signs in to Claude with an account of their own. Do not share one. A user can add more accounts of their own, for example a personal plan next to the one of your company, and go on with a chat there. The chat then goes to that account too, with the data in it. You want to allow only your own organization? Set `forceLoginOrgUUID` for Claude Code, in a managed settings file or an MDM policy: it then refuses an account of claude.ai from any other one. See [Authentication](https://code.claude.com/docs/en/authentication) in its documentation.

Settings that you enforce for Claude Code ([managed settings](https://code.claude.com/docs/en/managed-settings)) hold here too, because it is the same program.

## Give it to a team

1. Unpack the ZIP file once, check it, and put your version on a share or in your software portal.
2. Each user copies the folder to their own computer and runs `Install.cmd`. In a script, use `Install.cmd -Text < nul`: it opens no window and asks nothing, but Python must be there already. Everyone needs a folder of their own, because their settings and their sign-in are kept in it.
3. The installer also puts the add-in in the list of Excel. If Excel is open and does not let it, `Install.cmd -Text` stops and says so: close Excel and run it again.
4. Tell your users the address of the Databricks workspace and the name of the SQL warehouse. With these two they [connect](connect-databricks.md) in a minute.

### Share a connection and skills

Does your team already have a Python helper that connects to Databricks, or plugins with skills for Claude Code? Then the add-in can use them. Put it somewhere below a folder that looks like this:

```
team-folder
├── claude-databricks
│   ├── _connection
│   │   └── db_connection.py     has a function get_connection()
│   └── _kb                      notes about your data, which Claude may read (optional)
├── plugins                      Claude Code plugins with the skills of your team (optional)
│   └── finance
│       ├── .claude-plugin
│       │   └── plugin.json
│       └── skills
└── claude-x-databricks          this add-in
```

`get_connection()` must return a connection of the [Databricks SQL Connector for Python](https://docs.databricks.com/aws/en/dev-tools/python-sql-connector). It is called for each new connection, so it has to keep the user's sign-in itself. Otherwise the browser opens every time.

Users then see **Use your team's connection** as the first choice, and it is in use from the start.

Scripts and skills that call `get_connection()` use the same sign-in. Has it ended? Then Claude asks the add-in to renew it: the add-in sets the old `token_cache.json` aside, and the browser opens to sign in. For this the helper needs a `TOKEN_CACHE_PATH`, and has to raise `KeyError: 'access_token'` when the sign-in has ended, as the connector does. This also works for a user who connected the add-in in another way. Claude itself never reads or renames that file.

> [!CAUTION]
> Everything in this folder runs with the rights of the user who opens the add-in. Let only people you trust write to it, and never put a token or password in the file.
