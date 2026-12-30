# Security

## You found a weakness?

Please tell us in private. Open the **Security** tab of this repository and click **Report a vulnerability**. Do not write about it in a public issue. Only the latest version gets fixes.

## What goes where

| What | Where it goes |
|---|---|
| Rows that an auto table or auto range loads | From Databricks into Excel. **Not to Claude**, unless you ask about them later |
| Your messages, with the name of the workbook, the address of the selected cells, and the names of your other open workbooks that Claude can read. Cells that you quote, and cells that Claude reads or has written. Pictures of a range or chart that it checks | To Claude, with your own account |
| Cells in another workbook that is open with this pane | To Claude, when it reads them for your question. You can switch off each workbook with the link button in the message box, or all of them in Settings |
| Pictures and files that you attach to a message | To Claude, with your message. A copy stays on your computer for 60 days, in `home\attachments` |
| When you ask for slides: the names of the presentations that are open in PowerPoint, the titles of their slides, and a picture of a slide that Claude adds or looks at | To Claude |
| Results of a query that Claude runs to answer you | To Claude, at most 50 rows each time |
| When Claude sets up an auto range: how many cells are the same as in the sheet, and at most 20 that differ | To Claude |
| Your name in Windows, when you run an auto table or auto range | Into the workbook, so that colleagues who open it see who ran it last |
| Your instructions and memory (Settings) | On your computer, in `home\prefs.json`. To Claude with each new chat |
| Your sign-in to Databricks | On your computer, in `home\databricks.bin`. Windows encrypts it, so that only your Windows account on this computer can read it. Never to Claude, to the page in the pane, or into a log |
| Your sign-in to Claude | On your computer, kept by Claude Code: in `.claude` in your user folder, and for each account that you add in a folder of its own in `.claude-x-databricks`. The add-in never reads it, and signing out deletes it |
| The names of your Claude accounts: email, company and plan | On your computer, in `.claude-x-databricks\accounts.json`, so that the pane can show them |
| How much of your Claude plan is used | From Claude to the pane. Not kept |
| Your chats | On your computer, in the folder of Claude Code: `.claude\projects` in your user folder. When you switch to another Claude account, a chat that you go on with goes to that one |
| How full the memory of your computer is, and which programs use most of it | Shown in the pane. Not kept, and not sent to Claude |
| Error logs | On your computer: `server.log` in the folder of the add-in, and `%LOCALAPPDATA%\Claude x Databricks\addin.log` |
| The question whether there is a new version | To GitHub, at most twice a day. It holds nothing about you or your work. You can switch it off in Settings |
| Anything to the makers of this add-in | Nothing. It has no server of its own and does not track you |

What Anthropic does with the chats depends on your plan: [Data usage](https://code.claude.com/docs/en/data-usage). In short, chats of Team, Enterprise and Console accounts are not used to train models. With a personal plan (Pro, Max) you choose this yourself in the settings of your Claude account.

## How it protects you

- **Databricks is read-only.** Only statements that read, such as SELECT, are sent, and always with your own rights.
- **You approve.** Before cells with data are overwritten you see old and new values. Before a command runs or a file is saved you see what it is. You can choose to accept all edits: then only what cannot be undone is asked. In Settings you can let Claude decide about commands and files.
- **Some doors stay closed, whatever you allow:** files with sign-in data, the files of the add-in itself, and the settings of Claude Code.
- **Only the pane can talk to the assistant.** The assistant listens on your own computer only. It refuses every request that does not come from its own page.
- **Updates come from one place:** the releases of this repository, over a secure connection. A file that did not arrive complete is not installed.
- **Text is not an order.** Claude is told to treat text in cells, files and query results as data. A workbook from someone else can still hold text that tries to mislead it. So read a card before you approve it.

## Limits you should know

- **Do not use it on a computer where several people work at the same time**, such as a terminal server or Citrix. Another person who is signed in there could reach your assistant.
- New versions install by themselves, so you trust the people who can publish a release here. If you want to look first, switch off **Update automatically** in Settings.
- The add-in is not signed with a certificate. Your IT may have to allow it first: [For IT](en/for-it.md).
- Claude can make mistakes. Check important numbers.
