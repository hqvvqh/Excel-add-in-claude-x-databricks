# User guide

[Home](../../README.md) · [Install](install.md) · [Connect to Databricks](connect-databricks.md) · **User guide** · [Questions and problems](faq.md) · [Tiếng Việt](../vi/user-guide.md)

- [Ask a question or give a task](#ask-a-question-or-give-a-task)
- [You stay in control](#you-stay-in-control)
- [Quote cells](#quote-cells)
- [Use another open file](#use-another-open-file)
- [Check, compare and clean](#check-compare-and-clean)
- [Make slides in PowerPoint](#make-slides-in-powerpoint)
- [Auto tables: reports that fill themselves](#auto-tables-reports-that-fill-themselves)
- [Auto ranges: a report in your own layout](#auto-ranges-a-report-in-your-own-layout)
- [Skills](#skills)
- [Settings](#settings)
- [Shortcuts](#shortcuts)

## Ask a question or give a task

Click **Claude x Databricks** on the Home tab, type what you want and press **Enter**. Write as you would to a colleague, in your own language. The small arrow on that button goes straight to **Auto tables** or **Settings**.

Claude knows which workbook is open and which cells you have selected. So *this table* or *this column* is enough. An answer can hold addresses such as `Sheet1!B5`. Click one, and Excel goes there. A query or other code has an icon in its corner that copies it.

| You want to | Say for example |
|---|---|
| Understand a file | *Explain what this sheet calculates* |
| Find errors | *Find and fix the formula errors in this workbook* |
| Build something | *Build an actual vs budget table for November from these two sheets* |
| Draw a chart | *Draw a chart of net sales by region next to this table* |
| Make it look better | *Give this table the same style as the sheet Summary* |
| Mark what matters | *Colour every amount below budget red, also when the figures change* |
| Sum up | *Make a pivot table of net sales by store and month* |
| Find the right number | *Which price gives us a margin of 25%?* |
| Try other assumptions | *What is the margin when the price goes up 5% and the cost 3%?* |
| Check before you send | *Check this file before I send it* |
| Keep input clean | *Put a dropdown with the stores in column B* |
| Bring a sheet over | *Copy the sheet Costs from Budget 2026.xlsx to this file* |
| Tidy up | *Delete the sheets that nothing refers to, and freeze the header row* |
| Get data from Databricks | *Which tables have our sales? Put last month's net sales by region in a new sheet* |

**Tips for a good answer**

- Say what you mean by a figure: *net sales, after returns, without VAT*.
- Give the period and the unit: *November 2026, in thousands*.
- Not what you wanted? Say what should be different. You don't have to start again.
- Start a new chat (**+**) for a new subject. Old chats are behind the clock.

### Show a picture or a file

Press **Ctrl+V** in the message box to add a picture, for example a screenshot. You can also drop files on the pane, or click the paper clip. Claude sees pictures at once, and opens other files such as PDF, Excel, Word or CSV when it needs them.

- *Build this table in a new sheet* (with a screenshot of it)
- *Put this logo at the top of the sheet Summary*
- *Compare this price list with column C*

A message can hold 10 files of up to 30 MB each.

<img src="../images/file-names.png" width="406" alt="A message that compares two files: each is an icon and a name in the sentence. In the message box below, an Excel file and a PDF file.">

To use a file without attaching a copy, select it in File Explorer, press **Ctrl+Shift+C**, and then **Ctrl+V** in the message box. You see its icon and name in your sentence, and Claude opens the file itself. Put more files in one sentence, for example to compare them. Rest the mouse on a name to see where the file is. If the path stays as it is, there is no file at that place.

### While Claude works

<img src="../images/tasks.png" width="406" alt="A list of four tasks above the message box: one is done, one is busy. Below it a message waits until Claude has finished this step.">

- **You see how far it is.** For a request with several steps, a list above the message box shows what is done and what is next. Click it to make it smaller. When everything is done, it moves to the chat.
- **You can write on.** Forgot something? Type it and press **Enter**. The message waits, and Claude reads it after the step it is busy with. Until then you can change it with the pencil or remove it with **×**. A skill starts after the answer.
- **You can do something else.** When you work in another window, Windows tells you when a longer task is done or when Claude needs an answer. Click the message to go back to Excel. You can switch this off in **Settings**.

### Long work in the background

<img src="../images/background.png" width="406" alt="A line above the message box: Reading the sales files, 4:12, with the newest line Store 12 of 31 read, 5 seconds ago, and a Stop link. Below it is the list of tasks.">

A script that needs minutes runs in the background. A line above the message box shows what it does, for how long, and the newest line that it wrote. When it is done, Claude goes on by itself.

- **You can go on asking.** Claude answers, and the script keeps running. Keep Excel and the pane open: closing the pane stops it.
- **No news for 3 minutes?** The line says so. Click **Ask Claude to check**. A script that writes nothing on its way can also be quiet for long, although it works.
- **Stop** in this line ends only the script. The stop button in the message box ends only the answer.

## You stay in control

<img src="../images/approve.png" width="406" alt="The question Overwrite 9 cells with data, with the old and new values and the buttons Overwrite, No, and Yes to all for this request.">

- **Before cells with data are overwritten**, you see the old and the new values. Click **Overwrite** or **No**. Empty cells are filled without a question.
- **Before something is gone for good**, for example when a sheet is deleted, you are always asked. You see what it holds and which formulas use it.
- **Undo:** each change is a line in the chat with an **Undo** link. For changes by Claude, use this link and not Ctrl+Z.
- **Stop:** while Claude works, the send button is a stop button. **Esc** does the same.
- **Commands and files:** some tasks need a script or a file. You see what it is first, and you decide.

### Fewer questions

<img src="../images/edits.png" width="406" alt="The list below the message box with Ask before edits, Accept all edits and Plan first. Next to it are the model and the effort.">

Do you trust the task, or do you want to look at the result only at the end? Choose **Accept all edits** below the message box. Claude then changes the workbook without asking, and each change still has its **Undo**. Only what Undo cannot bring back is asked. **Ask before edits** brings the questions back.

> [!TIP]
> Undo works for changes of up to 500,000 cells. Save your workbook before a really big change.

### See the plan first

<img src="../images/plan.png" width="406" alt="A plan with four steps, what will be overwritten, and the buttons Start and No. Below them: Start, but ask before each edit.">

For a bigger task, choose **Plan first** below the message box. Claude then only looks at your workbook and your data, and shows what it wants to do: each step, where it writes, and what you should know first. Nothing changes until you decide:

- **Start:** Claude does what the plan says, without asking at each edit. Each change has its **Undo**, and what Undo cannot bring back is still asked.
- **Start, but ask before each edit:** you see the old and the new values each time.
- **Something else?** Type it in the message box. You get a new plan.
- **No:** nothing happens.

## Quote cells

Do you want to ask about certain cells? Say it right there.

![1: select the cells. 2: a small box opens below them, in which you type what you want. 3: the pane shows each range with its own request.](../images/quote.png)

1. Select the cells. Right-click and choose **Quote to Claude x Databricks**, or press **Ctrl+Alt+Q**.
2. Type what you want in the small box at the cells, and press **Enter**. The range is now in the message box, with your request below it.
3. Do the same for other cells if you like, also on another sheet. Each range keeps its own request, so Claude knows which one belongs to which cells.
4. Send the message. What you type in the message box itself is for all the ranges.

**Only one range?** Press **Ctrl+Enter** in the small box, or click **Send now**. It is sent at once.

You can leave the small box empty: then only the cells are added. **Esc** closes it without adding anything. In the message box you can still change each request, or remove a range with **×**.

## Use another open file

The budget is in one file and your report in another? Claude can read both, while you stay in your report.

![Two workbooks are open. In Sales report.xlsx, Claude compares the budgets with those in Budget 2026.xlsx and finds one that differs. A button with a link in the message box shows that it can read one other file.](../images/other-files.png)

1. Open the other file in Excel too, and click **Claude x Databricks** there once. The pane has to be open in each file.
2. Go back to your report. The message box now has a button with a link and the number of other files that Claude can read.
3. Ask for what you need, and name the file:
   - *Compare the budgets with Budget 2026.xlsx*
   - *Get the headcount per store from the HR file and put it in column F*
   - *Which stores are in the file of last month, but not here?*

**What happens to the other file?** Nothing. Claude only reads it. All changes go into the file in which you ask, with the same questions and the same **Undo** as always. Do you want a change in the other file? Ask in the pane of that file.

**Copied cells are values.** They do not change when the other file changes. If you want them to follow that file, ask for formulas with a link. Excel then warns about links when you open your report, and they break when the other file is moved or gets another name. One copy can hold 50,000 cells.

### Copy whole sheets

*Copy the sheets Costs and Rates from Budget 2026.xlsx to this file.* Excel does the copying itself, so it takes seconds, and formulas, formats, tables and charts come along. The other file is not changed.

- **The file does not have to be open.** Drop it on the pane, or tell Claude where it is. For a file that Claude may not read yet, it asks you first.
- **Sheets that belong together:** name them in one request. Their formulas then point at each other here too.
- **A formula that reads a sheet you did not copy** keeps reading the other file, and so does a pivot table. Claude tells you which ones.
- **Is a name or a table with the same name here already?** Then the new one gets a number behind it, such as `Rates_2`, so that no figure changes.
- **Undo** takes the copied sheets away again.

### Choose what Claude may read

- **Not this file:** click the button with the link and remove its tick. Claude does not read it from any other file until you tick it again. Closing the pane in that file is not enough.
- **No other files at all:** switch off **Let Claude read my other open workbooks** in **Settings**.

## Check, compare and clean

Excel does the counting, so this is exact and fast, also with 100,000 rows.

| You want to | Say for example |
|---|---|
| Know where a number comes from | *Where does `Summary!D20` come from, and why is it so low?* |
| Know what depends on a cell | *What changes when I change this rate?* |
| Check a file before you send it | *Check this file before I send it* |
| See what changed | *Compare this sheet with the one of last week. The store code tells which row it is* |
| Match two lists | *Which invoices are in our list, but not in theirs?* |
| See many assumptions at once | *Make a table of the margin for prices from 100 to 130 and a cost of 60, 70 and 80* |
| Keep assumptions for later | *Save these inputs as the scenario Budget, and make one for a price that is 5% lower* |
| Make a pivot table that says more | *Sales by month, with the growth against last month and the share of each region* |
| Clean an export | *Column C and D are numbers stored as text, and the dates are text too. Repair them* |

- **Check a file** looks for errors, numbers typed over a formula, formulas that differ from their neighbours, totals that leave out a row, numbers stored as text and links to other files. It also says what others would see: hidden sheets and columns, notes and filters. Nothing changes until you ask for it.
- **Compare** finds the same rows in any order, also [in another open file](#use-another-open-file). You hear what differs, what is missing on one side, and the totals of both. Ask for the full list, and it comes on a new sheet.
- **A what-if table and scenarios** are those of Excel itself, under **Data > What-If Analysis**. So colleagues without this add-in can use them too.
- **Clean** shows a few examples first, and one **Undo** brings everything back. When `01/02/2026` can mean January or February, Claude asks you.

## Make slides in PowerPoint

Is the analysis ready, and does it have to go into a presentation? Ask for it in the chat.

![In the chat Claude has added slide 4 to Board pack.pptx. PowerPoint shows it: the title says that South missed its budget, with the chart from Excel and three short reasons.](../images/powerpoint.png)

1. Open the presentation in PowerPoint. Without one, Claude starts a new presentation.
2. Ask for the slide:
   - *Put this chart on a slide of the board pack, with the reason beside it*
   - *Make three slides of this sheet: result, reason, what we do next*
3. Look at the slides, and save the presentation yourself.

- **Your slides stay as they are.** New ones come at the end, in the design of that presentation. **Undo** in the chat takes them out again.
- **A chart stays a chart.** You can change it in PowerPoint, and it is linked to your workbook: choose **Chart Design > Refresh Data** for new figures. The link breaks when the workbook is moved or gets another name.
- **Cells become a table**, up to 15 rows and 8 columns. Larger ones become a picture.

## Auto tables: reports that fill themselves

An auto table is an Excel table with a Databricks query behind it. You set it up once. After that you choose the period, press **Run**, and the new figures are in.

For this you need a [connection to Databricks](connect-databricks.md).

### Set one up

The easy way is to ask in the chat: *Put net sales by region and month from Databricks in a new sheet. I want to update it every month.* Claude finds the tables, writes the query and makes the auto table.

Do you have a table and a query already?

![1: choose the Excel table, give it a name and paste the query. 2: say which column goes where, and what happens when it runs again.](../images/auto-form.png)

1. In the tab **Auto tables**, click **Add table**. Choose the Excel table, give it a name and paste the query.
   - There is no Excel table yet? Select your data and press **Ctrl+T** first.
   - You have no query? Click **Ask Claude to write it**.
   - The query holds fixed dates? The add-in offers to replace them with the **data period**, so you never have to edit them again.
2. Click **Check query**. Say which column of the query goes into which column of your table. Columns with formulas are kept, and copied down for new rows.
3. Choose what happens **when it runs again**:

   | Choice | What it does | Good for |
   |---|---|---|
   | **Replace the same period** | Rows with the same value in the **key column**, for example the same month, are replaced. All others stay | Reports that grow each month. You can run it twice without harm |
   | **Replace everything** | All old rows go, only the new ones are there | A list as it is today |
   | **Add new rows only** | New rows come below the old ones | A log. If you run it twice, you have the rows twice |

   The dates in the key column have to be written in the same way every time: 31/10 and 01/10 are two different values, although both mean October. The add-in tells you when old rows of the period stayed for that reason.

4. Click **Save and run**, then save the workbook with **Ctrl+S**. The setup is kept inside the workbook.

### Every month

<img src="../images/auto-tables.png" width="406" alt="The tab Auto tables with the data period Last month and the button Run all 3 tables.">

1. Open the tab **Auto tables** and choose the **Data period**, for example **Last month**. It holds for all tables in the workbook.
2. Click **Run all tables**, or **Run** at one of them.
3. Check the figures and save the workbook.

You can stop a run at any time. A table is then either completely new or exactly as it was.

### In one file with your team

The queries and settings of the auto tables are saved in the workbook, not on your computer. So colleagues who open the same file, for example on SharePoint, find them there and can run them too. Each of them needs this add-in and their own [connection to Databricks](connect-databricks.md), with access to the data. They do not need a Claude plan for this.

- Below each table you see who ran it last, and when. The new data is in the file, so one person has to run it. With AutoSave on, the others see it at once. Otherwise, save the file.
- The **data period** holds for everyone who has the file open.
- A colleague changed a query or the period? The pane shows it when you click in the workbook, and it does not run before you have seen it.
- Do not run the same table at the same moment.

### More

- **Ask about it** lets Claude explain where the figures come from.
- **Ask Claude to fix it** appears when a query has an error.
- **Unlink** takes the query away. The data stays in the table.

Your report is not an Excel table, and it should not become one? Use an [auto range](#auto-ranges-a-report-in-your-own-layout).

## Auto ranges: a report in your own layout

Not every report is an Excel table. Many are normal cells that people laid out by hand: a column for each month, a name on each row, subtotals in between. An auto range fills such cells from Databricks and leaves the rest alone. Nobody has to run a script for it: the query and the place where the numbers go are saved in the workbook, like those of an [auto table](#auto-tables-reports-that-fill-themselves).

There are two kinds:

| Kind | What it looks like | What a run does |
|---|---|---|
| **Month table** | A column for each month, a name on each row | Fills the month that you choose. Other months, formulas and totals stay |
| **List** | Rows below a heading | Old rows make way for the new ones. The list grows and shrinks with the data |

### Let Claude set it up

![1: the report is attached to the question to Claude. 2: a card says which cells are filled, and compares a month that is in the sheet with Databricks.](../images/range-setup.png)

1. Select the cells of the report, from the row with the months to the last row. In the tab **Auto ranges**, click **Set up with Claude**, or **Add range** when there is one already.
2. Say what the numbers are, in which unit, and send it. Claude writes the query.
3. Before anything is saved, a card compares a month that is in the sheet already with what Databricks returns. Are there differences? Click **No** and ask Claude where they come from.
4. Click **Save**, then save the workbook with **Ctrl+S**.

Want to change something later? Ask Claude, or click **Edit**.

### Run it

<img src="../images/auto-ranges.png" width="406" alt="The tab Auto ranges after a run: a line says that the month was added and 6 cells are filled, with Undo.">

Choose the **Data period** and click **Run**. **Run all** updates the auto tables and the auto ranges of the workbook together, whichever tab you are in. All of them use the same period. What is said about [working in one file with your team](#in-one-file-with-your-team) holds for auto ranges too.

### When a new month starts

![A card asks whether to add a column for 2026-11, before the column Total. It shows which formulas are copied and which totals will include the new month.](../images/range-month.png)

There is no column for the month yet? Then the add-in offers to add one, with the same look and the same formulas as the month before. Totals that added up all months take the new one along. You see the formulas first, and this is always asked, also with **Accept all edits**.

The add-in cannot see where a chart ends. When one may still stop at the old month, it says so, and **Ask Claude to add** the new month puts it right.

A report that always shows the last 12 months, for example? Tell Claude: then the headings move on, and no column is added.

### When a run stops

A run writes nothing when it cannot be sure of the right cell. The other tables and ranges go on.

- **A name has no row**, such as a new sales channel. Without a row the total would be too low. Click **Ask Claude to add the row**.
- **A heading has another name now.** Click **It is the same column** if only the name changed.
- **A name comes more than once.** Rows with the same name need the group above them or beside them, such as *Furniture, Stores* and *Lighting, Stores*.

### You use a Python script now

[Attach the script](#show-a-picture-or-a-file) in the chat and ask Claude to move it to auto ranges. Claude reads which queries it runs, what it calculates and where it writes, moves the calculations into the queries, and compares a month that the script has filled. Look at the differences before you save, and keep the script until a month has gone well.

- It runs when you click **Run**, with Excel open. For a report that must be ready every morning without you, keep the script.
- Mails, copies of the file and other work around the numbers stay in the script.
- Do not let a script save the same workbook with *openpyxl*: that removes the setup of all auto tables and auto ranges.

## Skills

A skill is a set of instructions for a task that comes back, for example how your team builds the monthly report. Skills on your computer and in your Claude account work here too. Type **/** or click the **/** button, and choose one. This also works in the middle of a message, and you can name more than one skill.

<img src="../images/skills.png" width="406" alt="The list of skills after typing a slash.">

You want to make your own? [What are skills](https://support.claude.com/en/articles/12512176-what-are-skills)

## Usage and accounts

Every Claude plan has a limit for 5 hours and one for a week. The small ring below the message box shows how much of the fullest one is used: grey, amber from 80%, and red when it is full. Click it to see each limit and when it starts again.

<img src="../images/usage.png" width="1118" alt="1: the ring opens a list with the limits of the Team plan and the button Switch at the Pro plan. 2: a card says that the Team plan has reached its 5-hour limit, and offers to continue with the Pro plan. 3: the chat is on the Pro plan, and Claude works on the third of five tasks.">

**Is a limit reached while Claude works?** What is in your workbook stays. Wait until the limit starts again, or click **Continue with …** if you have another plan or account of your own. Claude goes on where it stopped, in the same chat.

You can also change before that: click the ring, then **Switch**. The account that you choose answers in every workbook from then on. An answer that Claude is working on is finished first.

### Add an account

1. Click the ring, then **Add an account**. It is also in **Settings > Claude accounts**.
2. Your browser opens. Sign in on the website of Claude. Do you have two plans with one email, such as Pro and Team? Choose the plan there. The website keeps you signed in to the account that you used last: sign out there first if you want another one.
3. Go back to Excel. The account is in the list, and you decide when to switch.

Your chats, skills, instructions and memory are the same for each account. Connectors are not: they belong to the account. The account that goes on with a chat gets what is in that chat, so ask yourself whether data of your company may go to a personal plan.

### Sign out or remove an account

Go to **Settings > Claude accounts**.

- **Sign out:** the account stays in the list, and you can sign in again there.
- **Remove:** it is signed out and leaves the list.

Your chats stay, and go on with the next account that is signed in. The first account is the one of Claude Code itself: signing it out also signs you out of Claude Code in your terminal and in VS Code.

## Settings

<img src="../images/settings.png" width="762" alt="The settings. 1: Version and Claude accounts. 2: Databricks, Instructions, Memory, and Commands and files.">

| Setting | What it is for |
|---|---|
| **Version** | Which version you have. New ones [install by themselves](install.md#update-to-a-new-version) |
| **Claude accounts** | Which account answers, how much of it is used, [adding one, signing out](#usage-and-accounts) |
| **Databricks** | Your [connection](connect-databricks.md) |
| **Instructions** | What Claude should always keep in mind: units, definitions, style, language |
| **Memory** | Single facts. In the chat you can also say *remember that our budget year starts in April* |
| **Commands and files** | **Ask me every time**, or **Let Claude decide** for long tasks |
| **Notifications** | Whether Windows tells you that Claude is done or needs an answer, while you work in another window |
| **Other open workbooks** | Whether Claude may read your [other open files](#use-another-open-file) |
| **Connectors** | Lets Claude use what you have connected in your Claude account, such as mail or calendar |
| **Remote Control** | Go on with the chat [from your phone](#from-your-phone) |
| **This chat** | How full this chat is. Long chats can be summarised |
| **This computer** | How full the memory is, and which programs use most of it. See [Excel is slow or freezes](faq.md#the-buttons-and-the-pane) |

You choose the **model** and the **effort** below the message box. **Default** and **Standard** are right for most work. More effort gives better answers to hard questions, but takes longer and uses more of your limit. A new model is missing? Start a new chat: the list comes from Claude Code, which is updated once a day.

### Code mode

With **Code mode** Claude does several steps in one go, and only reads the result that it needs. That helps when it goes through many cells or sheets: it uses less of your limit. For a short question you notice no difference. You approve changes, scripts and files as always.

It is on at first. The switch is at the bottom of the list of models, below the message box. A chat that began without Code mode stays that way, so switch it on before you start a new chat. When it says **Needs Git for Windows**, install [Git for Windows](https://git-scm.com/downloads/win), or go on without: everything else works. Code mode is an experimental part of Claude Code, so switch it off if a chat behaves strangely.

### Browser

Claude can work on websites in your own browser: look something up, copy figures to your sheet, or fill in a form. It uses the websites where you are signed in, so you see everything happen in a tab of its own.

1. Once: install the extension [Claude in Chrome](https://chromewebstore.google.com/detail/claude/fcoeoabgfenejglbffodgkkbkcdhcgfn) in Chrome or Edge. Sign in there with the same Claude account and organisation as here.
2. Open the list of models below the message box and switch on **Browser**. It is for this chat only: a new chat starts without it.
3. Ask for what you need. Claude asks before it uses a website. **Always allow** holds for that website, in this chat.

Read what Claude wants to do before you allow a website where it can send, pay or change something. [Code mode](#code-mode) is off while the browser is on, and this chat goes on without it. The browser needs a Claude plan: it does not work with an Anthropic Console account.

### From your phone

Click **Continue on my phone**, then open the Claude app and choose **Claude x Databricks**. Leave Excel and the pane open on your computer: the work happens there. Click **Bring it back here** when you are done. That chat then goes on without [Code mode](#code-mode); new chats have it.

Sign in to the Claude app with the account that is in use here. This needs a Claude plan. With an Anthropic Console account it does not work, and in a company an owner of the Claude account may have to switch it on.

## Shortcuts

| Key | What it does |
|---|---|
| **Ctrl+Alt+Q** | Quote the selected cells |
| **Ctrl+Enter** | In the small box at the cells: send at once |
| **Enter** | Send |
| **Ctrl+V** | Add the picture or file that you copied |
| **Shift+Enter** | New line |
| **/** | Choose a skill, anywhere in your message |
| **Esc** | Stop, or close a screen of the pane |
