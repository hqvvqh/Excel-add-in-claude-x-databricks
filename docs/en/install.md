# Install Claude x Databricks

[Home](../../README.md) · **Install** · [Connect to Databricks](connect-databricks.md) · [User guide](user-guide.md) · [Questions and problems](faq.md) · [Tiếng Việt](../vi/install.md)

It takes about 10 minutes, and you do it once. You don't need admin rights.

**Before you start**, check that you have:

- Windows 10 or 11, with Excel installed on the computer. Excel in the browser does not work with this add-in.
- A Claude account with a paid plan (such as Pro, Max or Team), or an Anthropic Console account.
- An internet connection.

> [!NOTE]
> On a computer of your company, ask your IT first whether you may install add-ins. They find what they want to know in [For IT](for-it.md).

## 1. Download and unpack

1. [Download the ZIP file](../../../../archive/refs/heads/main.zip). Do you use Git? Then clone this repository instead, and go on with step 2, **Install**.
2. Find it in your **Downloads** folder. Right-click it and choose **Properties**. Tick **Unblock** at the bottom, then click **OK**.<br>
   Windows blocks files from the internet until you do this. There is no **Unblock**? Then just go on.

   <img src="../images/unblock.png" width="424" alt="The properties of the ZIP file. 1: tick Unblock. 2: click OK.">

3. Right-click the ZIP file again and choose **Extract All...**. Pick a folder where it can stay, such as your own user folder, `C:\Users\` and your name.

> [!IMPORTANT]
> Excel opens the add-in from this folder every day. So don't leave it in **Downloads**, don't put it in OneDrive, and don't move or delete it later.

## 2. Install

1. Open the new folder and double-click **Install**. A window opens and shows how far it is.

   ![Left: the folder with the file Install. Right: the window of the setup, with four steps and a bar that shows the progress.](../images/install.png)

2. The assistant runs on Python, a free program. If your computer does not have it, the window offers to install it for you only: click **Install Python**.
3. Wait until you read **Almost ready**. The first time this takes 1 to 3 minutes, or longer when the internet is slow. Leave the window open: it also shows the next step.

## 3. Add it to Excel

You do this only once.

1. Open Excel and go to **File > Options > Add-ins**. At the bottom, next to **Excel Add-ins**, click **Go...**

   <img src="../images/options.png" width="692" alt="The options of Excel. 1: Add-ins. 2: the button Go.">

2. Click **Browse...**. Press **Ctrl+V**: the installer has already copied the right path. Press **Enter**.<br>
   Does Excel ask to copy the file to its own folder? Click **No**.
3. **Claude x Databricks** is now in the list, with a tick. Click **OK**.

   <img src="../images/addins.png" width="424" alt="The list of add-ins. 1: Browse. 2: Claude x Databricks has a tick. 3: OK.">

A new button is on the right of the **Home** tab. It stays there, also when you open Excel tomorrow.

![The Home tab of Excel. The new group Claude holds one button, Claude x Databricks, with a small arrow.](../images/ribbon.png)

## 4. The first start

1. Open a workbook and click **Claude x Databricks**. The pane opens on the right. The very first time this can take half a minute.
2. The pane helps you with two things: it installs **Claude Code**, the program from Anthropic that the assistant runs on, and it lets you sign in to Claude in your browser. If you use Claude Code already, you skip this.

   <img src="../images/setup.png" width="406" alt="The screen Get set up, with the button Install Claude Code and below it the step Sign in to Claude.">

3. When you read **What are we doing with this workbook today?**, you are ready. Ask your first question.

**Next:** [connect to Databricks](connect-databricks.md) if you want data from there, or go on to the [user guide](user-guide.md).

## Update to a new version

1. Close Excel.
2. Download the new ZIP file and **Unblock** it, as above. Extract it **to the same place** as before and let Windows replace the files. Your settings stay. With Git: `git pull`.
3. Double-click **Install**.

## Remove it

1. Double-click **Uninstall** in the folder.
2. In Excel, go to **File > Options > Add-ins > Go...** and untick **Claude x Databricks**.
3. Close Excel and delete the folder. Your settings and your sign-in to Databricks go with it. Your workbooks stay as they are.

Claude Code stays on your computer, because other programs may use it. [How to remove Claude Code](https://code.claude.com/docs/en/setup#uninstall-claude-code)
