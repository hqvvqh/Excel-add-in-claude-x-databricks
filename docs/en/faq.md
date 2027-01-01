# Questions and problems

[Home](../../README.md) · [Install](install.md) · [Connect to Databricks](connect-databricks.md) · [User guide](user-guide.md) · **Questions and problems** · [Tiếng Việt](../vi/faq.md)

## Questions

**What does it cost?**<br>
The add-in is free. You need a Claude plan that you pay for, and what you ask counts towards the limits of that plan. With an Anthropic Console account you pay for what you use. For Databricks, each query costs your company what it costs there.

**Can Claude see all my data?**<br>
No. With each question it gets the name of the workbook, the address of the selected cells, and the names of your [other open files](user-guide.md#use-another-open-file) with this pane. It then reads the cells that it needs to answer. Rows that an auto table or auto range loads go straight into Excel. The full list is in [what goes where](../SECURITY.md#what-goes-where).

**Can it break my workbook?**<br>
It asks before it overwrites cells with data, unless you chose [Accept all edits](user-guide.md#fewer-questions). Most changes can be undone in the chat, and what cannot is always asked. It never saves your workbook. So the version on your disk stays as it was until you press **Ctrl+S**.

**What can Claude do in Excel, and what not?**<br>
It works with cells and formulas, sheets, rows and columns, formats, colour rules (conditional formatting), dropdowns (data validation), sorting and filters, tables, pivot tables and slicers, charts, pictures and text boxes, notes, names and the page setup. It can also [check, compare and clean](user-guide.md#check-compare-and-clean) your data, try other assumptions, and [make slides in PowerPoint](user-guide.md#make-slides-in-powerpoint). It cannot run or write macros, and it cannot open, save or close workbooks.

**Can it change something in Databricks?**<br>
No. It only reads, and only what your own account may see.

**Do I need to know SQL?**<br>
No. Claude writes the query for you. Ask it in plain words what a query includes before you use the figures.

**Which languages does it speak?**<br>
The buttons are in English. You can ask in your own language, and Claude answers in it.

**Does it work in Excel on the web, on a Mac or on a tablet?**<br>
No, only in Excel that is installed on Windows. You can go on with a chat [from your phone](user-guide.md#from-your-phone), while Excel stays open on your computer.

**Can a colleague without the add-in open my workbook?**<br>
Yes. It is a normal Excel file. Only running the auto tables and auto ranges again needs the add-in.

**Which version do I have?**<br>
Open the file `CHANGELOG.md` in the folder `docs` of the add-in, for example with Notepad. The first number is your version. [What is new](../CHANGELOG.md) shows the newest one.

**Is it made by Anthropic, Microsoft or Databricks?**<br>
No. It is an independent, open-source project. Databricks has an [add-in of its own](https://docs.databricks.com/aws/en/integrations/excel) too.

## Installing

**Windows warns me about the file Install**<br>
Windows does this for programs from the internet that are not signed. You avoid it with **Unblock**, see [step 1](install.md#1-download-and-unpack). Only go on if you downloaded the file from this page.

**The window of the setup does not open, or something says that scripts are not allowed**<br>
Your company does not allow scripts on this computer. Ask your IT to install the add-in, and send them [For IT](for-it.md).

**"The packages could not be installed"**<br>
The installer cannot reach the internet. Check your connection. In a company, a firewall may block it: IT finds the addresses in [For IT](for-it.md#addresses-that-must-be-open).

**The installer cannot find or install Python**<br>
Install Python 3.13 (64-bit) from [python.org](https://www.python.org/downloads/windows/) or from the app store of your company. Then double-click **Install** again.

## The buttons and the pane

**The buttons are not on the Home tab**<br>
Close Excel and double-click **Install** in the folder of the add-in again. Still no buttons? Then look in the list of Excel:

1. Go to **File > Options > Add-ins**. At the bottom, next to **Excel Add-ins**, click **Go...**

   <img src="../images/options.png" width="692" alt="The options of Excel. 1: Add-ins. 2: the button Go.">

2. **Claude x Databricks** is not in the list: click **Browse...** and choose the file **Claude x Databricks** in the folder of the add-in. For a 32-bit Excel, take the one in `addin\x86`. Does Excel ask to copy the file to its own folder? Click **No**.
3. It is in the list without a tick: tick it and click **OK**.

   <img src="../images/addins.png" width="424" alt="The list of add-ins. 1: Browse. 2: Claude x Databricks has a tick. 3: OK.">

4. It has a tick, but there are no buttons: remove the tick, click **OK**, open the list again and set the tick.
5. Still nothing? In **File > Options > Add-ins**, choose **Disabled Items** next to **Manage** and click **Go...**. If the add-in is there, enable it.

**"The file format and extension don't match", or Excel cannot open the add-in**<br>
Close Excel and double-click **Install** again. It unblocks the files and gives your Excel the right one: a 32-bit Excel needs another file than a 64-bit one.

**The pane says that the assistant is not installed or was not found**<br>
The folder of the add-in was moved or deleted. Put it back, or download it again, and double-click **Install**.

**The pane stays on "Starting the assistant…"**<br>
After you start your computer this can take up to a minute. If it takes longer, close the pane, open **Claude x Databricks** from the Start menu, and try again.

**"Microsoft Edge WebView2 is not on this computer"**<br>
Windows 11 has it. On Windows 10, install the **Evergreen Bootstrapper** from [Microsoft](https://developer.microsoft.com/microsoft-edge/webview2), or ask your IT.

**The pane does nothing, and says that Excel is waiting for you**<br>
You are still typing in a cell, or a window of Excel is open. Press **Enter** or **Esc**, or close the window. While Claude makes slides, that window can also be in PowerPoint.

**Excel is slow or freezes**<br>
Most often the memory of the computer is full. The pane warns you above the message box, from 85%, and shows what uses the most when it is nearly full. Save your workbook, then close what you do not need, such as tabs in the browser. **Close idle chats** frees memory too: those chats open again when you write in them. In **Settings**, under **This computer**, you can always look.

<img src="../images/memory.png" width="406" alt="A red box above the message box: memory is 96% full. It lists the programs that use most, with the buttons Close 2 idle chats and Hide.">

**Windows does not tell me that Claude is done**<br>
It only does that while you work in another window, and for a finished task only when that took more than 10 seconds. Look in **Settings** whether **Tell me when Claude is done or needs an answer** is on. In Windows, *Do not disturb* and *Focus* hide these messages.

**Ctrl+Alt+Q does nothing**<br>
Another program uses this key. Right-click the cells and choose **Quote to Claude x Databricks**.

## Claude

**The browser opens, but I am not signed in to Claude**<br>
Click **Cancel** in the pane, then **Sign in** once more. If it fails, the pane says why. Does the browser show a code? Open **The browser did not open?** in the pane and paste it there. Use an account that has a paid plan. If your company blocks claude.ai, only your IT can help.

**"You have used … of your Claude limit"**<br>
Every Claude plan has a limit for 5 hours and one for a week. The message says when it starts again. The ring below the message box shows [how much is used](user-guide.md#usage-and-accounts), and there you can switch to another plan of your own. What Claude does in other programs counts too. [Claude plans](https://claude.com/pricing)

**I add an account, but the pane says that it is in my list already**<br>
Your browser was still signed in to that account. Sign out on [claude.ai](https://claude.ai), then click **Add an account** again. With two plans on one email you choose the plan on the page that asks for your permission.

**A long task seems to stand still**<br>
Look above the message box. A line there says [what runs in the background](user-guide.md#long-work-in-the-background), for how long, and what it wrote last. Is there no news? Click **Ask Claude to check**. No line at all? Then the clock at the last step in the chat shows that Claude is still busy.

**The answer is wrong**<br>
Say what is wrong, and what you expected. Give the definition that you use: *net sales is after returns*. If it matters every time, put it in **Settings > Instructions**.

**Claude does not see my other file**<br>
Click **Claude x Databricks** in that file too, so that the pane is open there. Then look at the button with the link in the message box: is the file in the list, and does it have a tick? There is no such button when **Let Claude read my other open workbooks** is off in **Settings**.

**Claude says that Excel is busy in the other file**<br>
You are still typing in a cell there, a window of Excel is open, or an auto table is loading. Finish that first, for example with **Enter** or **Esc**, and ask again.

**The chat is slow or forgets things**<br>
Start a new chat with **+** for each new subject. A long chat takes more time and uses more of your limit.

## Databricks, auto tables and auto ranges

**It does not connect**<br>
See [It does not work](connect-databricks.md#it-does-not-work).

**The query has an error**<br>
The add-in shows the line and says in plain words what is wrong. Click **Ask Claude to fix it**, or correct it yourself.

**"Your Databricks account does not have access to this data"**<br>
The query is fine, but you may not read this table. Ask the data team of your company.

**It takes long**<br>
The first query of the day starts the SQL warehouse, which can take half a minute or more. After that it is faster. A query stops after 30 minutes.

**"The query returns more than 200,000 rows"**<br>
That is the most for one table. Ask Claude to sum up in the query, for example per day or per shop.

**Rows are there twice**<br>
The table is set to **Add new rows only** and ran twice for the same period. Click **Undo**. Then click **Edit** and choose **Replace the same period**.

**An auto range stopped, and nothing was written**<br>
It found something that it could not place, such as a name without a row. The red box says what, and how to go on. See [When a run stops](user-guide.md#when-a-run-stops).

**The chart does not show the new month**<br>
The add-in cannot see where a chart ends. Click **Ask Claude to add** the new month after the run, or ask it in the chat.

**My auto tables or auto ranges are gone**<br>
Their setup is part of the workbook. Did you save after you made them? A **.csv** file cannot hold them: use **.xlsx**. They also go when someone removes *Custom XML Data* with **Inspect Document**, or when a Python script saves the workbook with *openpyxl*.

## Not here?

[Open an issue](../../../../issues) and say what you did, what you expected and what happened. The file `server.log` in the folder of the add-in can help. Look through it first, and leave out company data, tokens and passwords.
