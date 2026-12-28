# User guide

[Home](../../README.md) · [Install](install.md) · [Connect to Databricks](connect-databricks.md) · **User guide** · [Questions and problems](faq.md) · [Tiếng Việt](../vi/user-guide.md)

- [Ask a question or give a task](#ask-a-question-or-give-a-task)
- [You stay in control](#you-stay-in-control)
- [Quote cells](#quote-cells)
- [Auto tables: reports that fill themselves](#auto-tables-reports-that-fill-themselves)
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
| Keep input clean | *Put a dropdown with the stores in column B* |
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

## You stay in control

<img src="../images/approve.png" width="406" alt="The question Overwrite 9 cells with data, with the old and new values and the buttons Overwrite, No, and Yes to all for this request.">

- **Before cells with data are overwritten**, you see the old and the new values. Click **Overwrite** or **No**. Empty cells are filled without a question.
- **Before something is gone for good**, for example when a sheet is deleted, you are always asked. You see what it holds and which formulas use it.
- **Undo:** each change is a line in the chat with an **Undo** link. For changes by Claude, use this link and not Ctrl+Z.
- **Stop:** while Claude works, the send button is a stop button. **Esc** does the same.
- **Commands and files:** some tasks need a script or a file. You see what it is first, and you decide.

### Fewer questions

<img src="../images/edits.png" width="406" alt="The list below the message box with Ask before edits and Accept all edits. Next to it are the model and the effort.">

Do you trust the task, or do you want to look at the result only at the end? Choose **Accept all edits** below the message box. Claude then changes the workbook without asking, and each change still has its **Undo**. Only what Undo cannot bring back is asked. **Ask before edits** brings the questions back.

> [!TIP]
> Undo works for changes of up to 500,000 cells. Save your workbook before a really big change.

## Quote cells

Do you want to ask about certain cells? Attach them to your question.

![1: select the cells. 2: right-click and choose Quote to Claude x Databricks. 3: the cells are now part of your question.](../images/quote.png)

1. Select the cells.
2. Right-click and choose **Quote to Claude x Databricks**, or press **Ctrl+Alt+Q**.
3. Type your question. You can quote more than one range, also from different sheets.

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

## Skills

A skill is a set of instructions for a task that comes back, for example how your team builds the monthly report. Skills on your computer and in your Claude account work here too. Type **/** or click the **/** button, and choose one.

<img src="../images/skills.png" width="406" alt="The list of skills after typing a slash.">

You want to make your own? [What are skills](https://support.claude.com/en/articles/12512176-what-are-skills)

## Settings

<img src="../images/settings.png" width="406" alt="The settings: Version, Databricks, Instructions and Memory.">

| Setting | What it is for |
|---|---|
| **Version** | Which version you have. New ones [install by themselves](install.md#update-to-a-new-version) |
| **Databricks** | Your [connection](connect-databricks.md) |
| **Instructions** | What Claude should always keep in mind: units, definitions, style, language |
| **Memory** | Single facts. In the chat you can also say *remember that our budget year starts in April* |
| **Commands and files** | **Ask me every time**, or **Let Claude decide** for long tasks |
| **Connectors** | Lets Claude use what you have connected in your Claude account, such as mail or calendar |
| **Remote Control** | Go on with the chat [from your phone](#from-your-phone) |
| **This chat** | How full this chat is. Long chats can be summarised |

You choose the **model** and the **effort** below the message box. **Default** and **Standard** are right for most work. More effort gives better answers to hard questions, but takes longer and uses more of your limit. A new model is missing? Start a new chat: the list comes from Claude Code, which is updated once a day.

### From your phone

Click **Continue on my phone**, then open the Claude app and choose **Claude x Databricks**. Leave Excel and the pane open on your computer: the work happens there. Click **Bring it back here** when you are done.

This needs a Claude plan. With an Anthropic Console account it does not work, and in a company an owner of the Claude account may have to switch it on.

## Shortcuts

| Key | What it does |
|---|---|
| **Ctrl+Alt+Q** | Quote the selected cells, and open the pane |
| **Enter** | Send |
| **Ctrl+V** | Add the picture or file that you copied |
| **Shift+Enter** | New line |
| **/** | Choose a skill |
| **Esc** | Stop, or close a screen of the pane |
