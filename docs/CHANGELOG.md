# What is new

## 2.14.0

- **Files by their name:** select a file in File Explorer, press Ctrl+Shift+C, and then Ctrl+V in the chat. You see its icon and name in your sentence, instead of a long path. Claude still gets the path, so it opens the right file.
- **An icon for each kind of file:** Excel, Word, PowerPoint, PDF, CSV, pictures and folders. Files that you attach have them too.

## 2.13.0

- **Exact answers on large sheets:** Excel now does the counting for Claude, without writing anything in your workbook. Faster, and no more adding up by reading.
- **Compare two lists, sheets or files:** *Compare this with the sheet of last week*. Claude finds the same rows in any order and says what differs, what is missing, and the totals of both.
- **Where does this number come from?** Claude follows it through the formulas, across sheets, down to the cells that somebody typed. Or the other way round: what changes when you change a cell.
- **Check a file before you send it:** numbers typed over a formula, totals that leave out a row, numbers stored as text, links to other files, hidden sheets, and more.
- **Try other assumptions:** ask what happens when the price goes up 5%, or let Claude make the what-if table or the scenarios of Excel.
- **Clean an export in one go:** text to real numbers and dates, spaces, blanks, one column into two. With examples first, and one Undo.
- **Pivot tables can do more:** by month and year, growth against the month before, shares, running totals, margins, and sorted by amount.
- **Repaired:** hidden columns are now all seen, also by auto ranges. Requests for cells that do not touch each other also work where Windows writes a comma in numbers.
- **Close Excel to get it:** this update also changes the part inside Excel, so it installs once Excel is closed.

## 2.12.0

- **Copy whole sheets from another file in seconds:** *Copy the sheet Costs from Budget 2026.xlsx to this file*. Excel does it itself, with the formulas, formats, tables and charts, also from a file that is closed. Undo takes them away again.
- **Scripts of Claude no longer stand still** while your computer is busy. Before, a short script could take minutes.
- **Change the effort in the middle of a chat** without a wait at your next message. When Claude does have to start again, for example after going back to **Standard**, it does so right after the answer.
- **See what you wait for:** the pane says *Starting Claude*, *Claude is busy* or *Preparing the next step*, and no longer *Thinking* for everything.
- **Close Excel to get it:** this update also changes the part inside Excel, so it installs once Excel is closed.

## 2.11.0

- **Code mode:** Claude does several steps in one go, and only reads the result that it needs. That saves a lot of your Claude limit when it goes through many cells or sheets. It is on for new chats. Every approval, Plan first and Undo work as before.
- **Browser:** let Claude work on websites in your own Chrome or Edge, also where you are signed in. Switch it on for one chat in the list of models. Claude asks once for each website. It needs the extension Claude in Chrome, and Code mode is off in that chat.
- **Scripts sign in again by themselves:** when a script or skill of your team finds that its Databricks sign-in has ended, Claude opens your browser to sign in, and runs it again. No more PowerShell.
- **Switch Code mode off** in the same list, below the message box. It is an experimental part of Claude Code, and needs Git for Windows: without it, chats work as they did.

## 2.10.2

- **A new logo:** a sheet in the orange of Claude, with the sign of Databricks in it. You see it on the button in Excel, in the pane and in the Start menu.

## 2.10.1

- **Long work goes on by itself:** when a script runs in the background, Claude goes on as soon as it is done. Before, it could stand still until you wrote something.
- **See that it is still working:** a line above the message box shows what runs, for how long, and the newest line of the script. You can go on asking meanwhile, or stop only that.
- **No news for 3 minutes?** The line says so. Let Claude check it with one click.
- **A clock at every step** that takes longer.

## 2.10.0

- **See how much of your Claude plan is used:** a small ring below the message box shows it, and turns amber when you are close. Click it for each limit, and when it starts again.
- **Limit reached in the middle of a task?** Continue with another account or plan of your own, such as Pro next to Team, also with the same email. Claude goes on where it stopped, in the same chat.
- **Your accounts in Settings:** add one, switch, sign out or remove it.

## 2.9.0

- **Ask right at the cells:** right-click and choose **Quote to Claude x Databricks**, or press **Ctrl+Alt+Q**, and a small box opens at the cells for your request. Quote more ranges, and each one keeps its own request.
- **See how far Claude is:** a list above the message box shows what is done and what is next.
- **Write while Claude works:** your message waits, and Claude reads it after the step it is busy with. Until then you can change or remove it.
- **Plan first:** a new choice below the message box. Claude shows what it wants to do, and nothing changes before you press **Start**.
- **Slides in PowerPoint:** ask for a slide with a chart or cells of your workbook. The chart stays a real chart, and your own slides stay as they are.
- **Goal Seek:** ask which number you need for a certain result, such as the price for a margin of 25%.
- **A message when Claude is done** or needs an answer, while you work in another window.
- **A warning when the memory of your computer is nearly full**, before Excel freezes, with the programs that use most of it.
- **Close Excel to get it:** this update also changes the part inside Excel, so it installs once Excel is closed.

## 2.8.0

- **Installing is one step shorter:** the setup puts the add-in in Excel by itself. No more **Options**, **Browse** and pasting a path: when the setup is ready, the button is on the Home tab. If Excel is open, it appears there at once.
- **Uninstall takes it out of Excel too.**

## 2.7.2

- **Large pictures no longer stop an answer:** Claude looks at a picture of the sheet to check its work. When that was large, the answer ended with "Failed to decode JSON" and you had to click **Retry**.

## 2.7.1

- **Skills anywhere in your message:** type **/** while you write, and the list opens there too. Name more than one skill if you need them.
- **The / button keeps your text:** it used to empty the message box.

## 2.7.0

- **Use another open file:** open the pane in two or more workbooks, and Claude can read the others while you stay in your report. Compare them, look something up, or bring cells over.
- **Only reading there:** all changes go into the file in which you ask, with the same questions and the same **Undo**.
- **You choose the files:** the new button with a link in the message box shows them. Remove a tick, and Claude does not read that file. In **Settings** you can switch this off for all files.

## 2.6.0

- **Auto ranges:** a new tab for reports in your own layout, without an Excel table. Claude sets one up once and compares it with a month that is in the sheet. After that, **Run** fills the right cells, and your formulas stay.
- **A new month gets its own column**, with the same look and formulas. Totals take it along, and you are always asked first.
- **Nothing is written in the wrong place:** when a name has no row or a heading has changed, that range stops and says what to do. The others go on.
- **From a Python script:** attach it in the chat, and Claude moves it to auto ranges.
- **Run all** updates auto tables and auto ranges together.

## 2.5.1

- **More room for the chat:** the line of text below the message box is gone.

## 2.5.0

- **One file for the whole team:** the auto tables are saved in the workbook, so colleagues who open the same file can run them too. What a colleague changes in a query or the data period meanwhile is no longer overwritten, and the pane shows it before it runs.
- **Who ran it last:** below each auto table you see the name and the time.
- **Export setup and Import setup are gone:** you do not need them to work in one file. Tables that you imported before still work.

## 2.4.0

- **Much more of Excel:** Claude can delete, copy, move and rename sheets, insert, delete and hide rows and columns, freeze panes, sort and filter, and it can make dropdowns, colour rules, pivot tables, slicers, notes, names, text boxes and the page setup.
- **Pictures and files:** paste a screenshot, drop a file on the pane, or click the paper clip.
- **Fewer questions:** choose **Accept all edits** below the message box. Only what Undo cannot bring back is still asked.
- **Effort** is now next to the model, below the message box.
- **Fixed:** when Claude wrote all cells of a table at once, Excel turned the table back into normal cells. And a sheet with a very long text next to formulas could not be read.

## 2.3.0

- **Updates by itself:** a new version is downloaded in the background and installs when you close Excel. If it does not work, the old one comes back. Claude Code is kept up to date too, so you always have the newest models.
- **Copy** a query or other code from an answer with one click.
- **Install Claude Code and sign in** without leaving the pane.
- **The setup** shows how far it is.

## 2.2.0

The first public version.

- **Chat** about the workbook that is open: explain it, find errors, build tables and charts. You see old and new values before anything is overwritten, and you can undo each change.
- **Auto tables:** an Excel table gets its data from a Databricks query, for the period that you choose.
- **Two ways to connect to Databricks:** sign in with SSO, or connect directly with an access token.
- **One button** on the Home tab. Its arrow goes straight to Auto tables or Settings.
- **Quote:** attach cells to your question with a right-click or Ctrl+Alt+Q.
- **Your way of working:** skills, instructions, memory, the choice of model, and Remote Control from your phone.
