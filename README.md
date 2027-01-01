<div align="center">

<img src="pane/icons/icon-80.png" width="64" alt="">

# Claude x Databricks

**Spend your time on the analysis, not on copying data.**<br>
Update your Excel reports from Databricks in one click, then ask Claude about them in the same pane.

[Website](https://hqvvqh.github.io/Excel-add-in-claude-x-databricks/) · [Download](../../releases/latest/download/Claude-x-Databricks.zip) · [Install](docs/en/install.md) · [User guide](docs/en/user-guide.md) · [Questions and problems](docs/en/faq.md) · [Tiếng Việt](docs/vi/README.md)

</div>

![A short film of the add-in. 1: one click brings the rows of the new month from Databricks into the table, and the chart follows. 2: a report with a column for each month gets a new column, and the totals take it along. 3: a question typed right at three rows goes to the chat, and Claude says which region missed its budget. 4: it finds a newer budget in another workbook that is open. 5: a card shows old and new values before cells change, and Undo brings them back.](docs/images/demo.en.gif)

<div align="center"><sub>All names and figures in the pictures are made up.</sub></div>

<br>

Every week or month it is the same: run the queries in Databricks, copy the results into sheet after sheet, and only then start to look at the numbers.

Claude x Databricks takes that first part away. Link each table or report to its query once. From then on, open the file and press **Run**: the new numbers go straight into the right cells, and your formulas stay. Claude sits next to them, ready to explain a number, build a chart or find a formula error.

It is a free, open-source add-in for Excel on Windows, and it uses your own Claude account. You don't need SQL, macros or admin rights.

## What it does for you

<table>
<tr>
<th width="33%">Ask in plain words</th>
<th width="33%">Update tables in one click</th>
<th width="33%">Fill a report in your own layout</th>
</tr>
<tr>
<td><img src="docs/images/approve.png" alt="A card that asks to overwrite 9 cells, with the old and the new values side by side"></td>
<td><img src="docs/images/auto-tables.png" alt="A list of tables with a data period and the button Run all 3 tables"></td>
<td><img src="docs/images/auto-ranges.png" alt="The tab Auto ranges after a run: a new month was added and 6 cells are filled"></td>
</tr>
<tr>
<td valign="top">Explain a sheet, find an error, build a table or a chart. You see old and new values <b>before</b> anything is overwritten, and you can undo it.</td>
<td valign="top">Link an Excel table to a Databricks query once. Next month, choose the period and press <b>Run</b>. Your formulas stay.</td>
<td valign="top">No Excel table, but a column for each month and subtotals in between? Claude sets it up once. Then <b>Run</b> fills the right cells, and a new month gets its own column.</td>
</tr>
</table>

Everyone on the team can press **Run**: the setup is saved in the workbook, so colleagues who open the same file have it too.

![A card asks whether to add a column for 2026-11, before the column Total. It shows which formulas are copied and which totals will include the new month.](docs/images/range-month.png)

**Are the numbers in another file?** Open that file too, and open the pane in it. Claude can then read it while you stay in your report, and bring over what you need. It only changes the file you ask in, and you can switch off any file that it should not read.

![Two workbooks are open. In Sales report.xlsx, Claude compares the budgets with those in Budget 2026.xlsx and finds one that differs. A button with a link in the message box shows that it can read one other file.](docs/images/other-files.png)

**Is it for a presentation?** Ask for a slide. Claude puts the chart in the PowerPoint file that you have open, with the conclusion as its title. Your own slides stay as they are.

![In the chat Claude has added slide 4 to Board pack.pptx. PowerPoint shows it: the title says that South missed its budget, with the chart from Excel and three short reasons.](docs/images/powerpoint.png)

**Is it a bigger task?** Claude shows its [plan first](docs/en/user-guide.md#see-the-plan-first) if you want, and then a list of what is done and what is next. You can write on while it works, or do something else: Windows tells you when it is done.

**Do you reach a limit of your Claude plan?** A small ring below the message box shows how much is used. If you have another plan or account of your own, Claude goes on there, [in the same chat](docs/en/user-guide.md#usage-and-accounts).

![1: the ring below the message box opens a list with the limits of the Team plan, 37% and 28% used, and the button Switch at the Pro plan. 2: the Team plan has reached its 5-hour limit, and a card offers to continue with the Pro plan. 3: the chat is on the Pro plan, and Claude works on the third of five tasks.](docs/images/usage.png)

Some things to ask:

- *Which region missed its budget, and why?*
- *Find and fix the formula errors in this sheet*
- *Build an actual vs budget table from these two sheets, with a chart*
- *Compare the budgets with Budget 2026.xlsx* (when that file is open too)
- *Make a pivot table of sales by store and month, and colour what is below budget*
- *Which price gives us a margin of 25%?*
- *Check this file before I send it*
- *What changed since the version of last week?* (when both are in one file, or both are open)
- *Put this chart on a slide, with the reason beside it*
- *Build this table in a new sheet* (with a screenshot of it)
- *Get last month's sales by region from Databricks and put them in a new sheet*
- *Set up these cells as an auto range, so that I can update them every month*
- *Move this Python script to auto ranges* (with the script)

## What you need

- **Excel for Windows**, installed on your computer (Windows 10 or 11). Not Excel on the web, and not a Mac.
- **A Claude account with a paid plan**, such as Pro, Max or Team, or an Anthropic Console account. The free plan does not include Claude Code, on which the assistant runs.
- **Databricks**, only if you want data from it. Everything else works without.

## Install

Two steps, about 10 minutes. [The guide with pictures](docs/en/install.md) shows each click.

1. **Unpack.** [Download the ZIP file](../../releases/latest/download/Claude-x-Databricks.zip). Right-click it, choose **Properties**, tick **Unblock**, click **OK**. Then right-click it again, choose **Extract All...** and pick a folder where it can stay.
2. **Install.** Open the new folder and double-click **Install**. When it is ready, the **Claude x Databricks** button is on the Home tab of Excel.

## Two ways to connect to Databricks

| | Sign in with SSO | Connect directly |
|---|---|---|
| **What you do** | Your browser opens and you sign in with your work account, as on the Databricks website | You paste an access token, a key that you create in Databricks |
| **Choose it when** | You can. It is the easiest and safest way | SSO does not work for you, or your IT gave you a token |
| **How long it lasts** | It renews itself. After a long break you sign in again | Until the token expires. Then you create a new one |

<img src="docs/images/two-ways.png" width="406" alt="The choice between Sign in with SSO and Connect directly">

You choose on the first screen, and you can change it at any time. [How to connect, with pictures](docs/en/connect-databricks.md)

## Is my data safe?

![Databricks sends rows straight into Excel on your computer. Claude gets your question and the cells it needs, and sends answers back.](docs/images/data-flow.en.png)

- **Loading a table or range does not involve Claude.** The rows go from Databricks straight into Excel. Claude sees them only when you ask about them.
- **Claude sees what it needs to answer:** your question, the cells it reads for that, also in your other files with this pane, and small previews of a query. Use it only with data that you may share with your Claude account. Not sure? Ask your IT.
- **Databricks is read-only.** The add-in cannot change or delete anything there, and it sees only what your own account may see.
- **We get nothing.** The add-in has no server of its own and does not track you.

More about this: [what goes where](docs/SECURITY.md).

## Good to know

- Claude can make mistakes. Check important numbers before you share them.
- It cannot run macros, and it cannot open, save or close workbooks. You save, with Ctrl+S.
- Claude Code has limits on how much you can use it. They depend on your plan, and the pane shows [how much is used](docs/en/user-guide.md#usage-and-accounts).

## Help

- [Questions and problems](docs/en/faq.md) has an answer to most of them.
- Something else? [Open an issue](../../issues). Leave out company data, tokens and passwords, also in screenshots.

**More:** [For IT](docs/en/for-it.md) · [What is new](docs/CHANGELOG.md) · [For developers](docs/CONTRIBUTING.md) · [Security](docs/SECURITY.md)

## Licence

[MIT](LICENSE). It uses the [work of others](docs/THIRD-PARTY-NOTICES.md), each under its own licence.

Claude x Databricks is an independent project. It is not made, checked or supported by Anthropic, Microsoft or Databricks. Claude, Excel and Databricks are trademarks of their owners, and so are the logos of Excel and Databricks that the icon is drawn after.
