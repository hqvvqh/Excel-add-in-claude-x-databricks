# Connect to Databricks

[Home](../../README.md) · [Install](install.md) · **Connect to Databricks** · [User guide](user-guide.md) · [Questions and problems](faq.md) · [Tiếng Việt](../vi/connect-databricks.md)

Databricks is where many companies keep their data. Connect once, and you can load that data into your tables and ask Claude about it. You don't work with Databricks? Then skip this page.

## Which way is yours?

There are two ways to connect. Both give you the same data and the same speed.

| | Sign in with SSO | Connect directly |
|---|---|---|
| **What you do** | Your browser opens and you sign in with your work account, as on the Databricks website | You paste an access token, a key that you create in Databricks |
| **Choose it when** | You can. It is the easiest and safest way | SSO does not work for you, or your IT gave you a token |
| **How long it lasts** | It renews itself. After a long break you sign in again | Until the token expires. Then you create a new one |

**Not sure? Take SSO.** You can change it later.

## Before you start: the address

For both ways you need the address of your Databricks workspace. Open Databricks in your browser and copy the address from the address bar. Any page will do. It looks like one of these:

```
https://adb-1234567890123456.7.azuredatabricks.net/...
https://my-company.cloud.databricks.com/...
```

Is yours shorter, such as `https://my-company.databricks.com`? All workspaces of your company share that one, so the add-in cannot use it. In Databricks, open **SQL Warehouses**, click your warehouse, then **Connection details**, and copy the **Server hostname**.

Then open the connection screen: in the pane, choose the tab **Auto tables** or **Auto ranges** and click one of the two ways. Or go to **Settings > Connect to Databricks**.

## Way 1: Sign in with SSO

![Three steps. 1: choose Sign in with SSO and paste the workspace address. 2: the pane waits while you sign in. 3: choose a SQL warehouse.](../images/connect-sso.png)

1. Choose **Sign in with SSO**, paste the address and click **Sign in**.
2. Your browser opens. Sign in as you always do. When the page says **You are signed in**, close it and go back to Excel.
3. Choose a [SQL warehouse](#which-sql-warehouse) and click **Connect**.

## Way 2: Connect directly

![Two steps. 1: choose Connect directly, paste the workspace address and the access token. 2: paste the HTTP path of your SQL warehouse.](../images/connect-token.png)

**First create an access token** in Databricks:

1. Open Databricks in your browser. Click your name at the top right, then **Settings**.
2. Choose **Developer**. Next to **Access tokens**, click **Manage**.
3. Click **Generate new token**. Give it a name that you will recognise, such as *Excel*, and choose how long it lasts: one year at most, and only 14 days if you choose nothing. If you are asked for a scope, choose **BI Tools**. Then click **Generate**.
4. Copy the token. Databricks shows it only once.
5. Copy the HTTP path of your [SQL warehouse](#which-sql-warehouse) too. Open **SQL Warehouses**, click your warehouse, then **Connection details**.

**Then connect** in the pane:

1. Choose **Connect directly**. Paste the address and the token, and click **Connect**.
2. Paste the **HTTP path** and click **Connect**. Do you see a list of SQL warehouses instead? Then your token may read that list: choose one.

Databricks removes a token that nobody has used for 90 days. Then you create a new one.

> [!WARNING]
> An access token is like a password. Paste it only on this screen: never in the chat, in a cell or in an e-mail. Windows encrypts it on your computer, and Claude never sees it. If someone else may have seen it, delete it in Databricks, on the page where you created it.

There is no button to create a token? Then your company does not allow tokens. Use SSO.

## Which SQL warehouse?

A SQL warehouse is the engine in Databricks that runs your queries. If there is only one, the add-in takes it. If you see more, ask a colleague which one your team uses.

It is not in the list? Click **My warehouse is not in the list** and paste its **HTTP path**. You find it in Databricks: open **SQL Warehouses**, click your warehouse, then **Connection details**.

## Your team has set it up already

On some computers you see a third choice, **Use your team's connection**. Your team has prepared it, so choose that one. There is nothing to fill in.

## Change it or disconnect

Go to **Settings > Change connection**. There you can choose another SQL warehouse, connect another way, or disconnect. When you disconnect, your sign-in is removed from this computer. Your tables keep the data they have.

## It does not work

| The pane says | What you can do |
|---|---|
| **This is not the address of a Databricks workspace** | Copy the whole address from the browser, while you are signed in to Databricks. It holds `azuredatabricks.net`, `cloud.databricks.com` or `gcp.databricks.com` |
| **This address does not belong to one workspace** | All workspaces of your company share this address. In Databricks, open **SQL Warehouses**, click your warehouse, then **Connection details**, and copy the **Server hostname** |
| **Databricks cannot be reached** | Check your internet. Many companies let you in only from the office or with VPN. Does Databricks open in your browser now? |
| **Nobody signed in** | The page in the browser waits for 5 minutes. Click **Sign in** again |
| **Databricks did not sign you in** | Try once more. If it goes on, ask your Databricks administrator whether other apps may sign in. Or connect directly with a token |
| **Databricks did not accept this** | Copy the token again, all of it. It may also have expired, or belong to another workspace |
| **You are signed in, but there is no SQL warehouse that you may use** | Ask your Databricks administrator for access to one (the permission is called *Can use*) |
| **Your Databricks account does not have access to this data** | Ask the data team for access. Do you use an access token, and does the query use a function that your company made? A token with the scope BI Tools may not run those. Then sign in with SSO |
| **Your Databricks sign-in has ended** | Click **Connect to Databricks** and sign in again. Your tables and their setup stay as they are |

Your Databricks administrator needs more details? Send them the page [For IT](for-it.md).
