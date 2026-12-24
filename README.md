# Azure SQL Column Datatype Optimizer

A Windows GUI (PowerShell) that profiles `nvarchar(max)`, `varchar(max)`, `text` and `ntext` columns in an Azure SQL database, suggests tighter types, and applies the changes you pick. It is for database developers and DBAs cleaning up tables that were loaded with oversized text columns.

![Eleven columns of a sample table with their current type, suggested type and new type](docs/screenshots/window.png)

*Sample data.*

## WARNING: test on a copy first

**This tool alters live tables. Run it against a copy of your database before you run it on anything you care about.** It has safety checks, but it has been tested on SQL Server 2022 only, not on Azure SQL. Take your own backup or note the point-in-time restore time before you start.

To make a copy in the Azure portal:

1. Open https://portal.azure.com and sign in.
2. In the top search box type `SQL databases` and click **SQL databases**.
3. Click your database.
4. On the **Overview** page click **Copy** in the toolbar.
5. Type a new database name, choose a server, click **Review + create**, then **Create**.
6. Wait for the deployment to finish. Point this tool at the copy.

The copy is billed until you delete it.

## Requirements

- Windows with Windows PowerShell 5.1. PowerShell 7 on Windows has not been tested.
- PowerShell modules `Az.Accounts` and `Az.Sql`.
- An Azure SQL database that accepts Microsoft Entra ID (Azure AD) sign-in, and your IP address allowed in the server firewall.

## Permissions

- Azure: at least Reader on the subscription or SQL server, to list servers and databases.
- Database: permission to alter the table, create tables, read and write data, and view definitions. The `db_owner` role covers this. `db_ddladmin` plus `db_datareader`, `db_datawriter` and `GRANT VIEW DEFINITION` should also work (not tested).

## Install

1. Press the Windows key, type `Windows PowerShell`, press Enter.
2. Run `Install-Module Az.Accounts, Az.Sql -Scope CurrentUser`. Answer `Y` if asked to trust the repository.
3. On this repository's page click **Code**, then **Download ZIP**.
4. In File Explorer right-click the ZIP, click **Properties**, tick **Unblock** if shown, click **OK**.
5. Right-click the ZIP, click **Extract All**, click **Extract**.

## Use

1. In Windows PowerShell, change to the extracted folder, for example `cd $HOME\Downloads\column-type-optimizer-main`.
2. Run `powershell -ExecutionPolicy Bypass -File .\ColumnTypeOptimizer.ps1`. To sign in to a specific tenant add `-TenantId contoso.onmicrosoft.com`.
3. In the window, under **Step 1 - Login**, click **Sign in to Azure** and finish signing in.
4. Under **Step 2**, open the list and pick the subscription.
5. Under **Step 3**, pick the SQL server.
6. Under **Step 4**, pick the database.
7. Under **Step 5**, pick the table and click **Load Columns**.
8. Under **Step 6**, click **Analyze Types**. Every candidate column is read in full. Read the **Analysis Notes** column.
9. To override a suggestion, click the cell in **New Type** and pick a type. Types that need a length or precision open a prompt. **CUSTOM...** lets you type one. Choose **-- keep current --** to leave a column alone.
10. Click **View Script** to preview the ALTER statements (preview only).
11. Click **Apply Changes**, check the server, database, table and column list, and click **Yes**.
12. If dependent objects are listed, click **Drop and Recreate** (normal), **Drop Only** (removes them permanently; asks again) or **Cancel**.
13. When it reports success, check the table and your application. The dialog names the backup table.
14. When you are satisfied, drop the backup table yourself, for example `DROP TABLE [dbo].[MyTable_bkp_20260101120000];`.

## What Apply Changes does

In a single transaction, holding an exclusive lock on the table:

1. Refuses unsupported cases (below).
2. Re-reads the column definitions, so a stale grid cannot be applied.
3. Reads **every row** and counts values that would not survive the new type. One such value refuses the whole change.
4. Copies the table to `<Table>_bkp_<timestamp>` with `SELECT INTO`.
5. Drops dependent objects, alters the columns (keeping NULL/NOT NULL and collation), and recreates the objects.
6. Commits. Any error before that rolls everything back, including the backup table.

### What "without change" means

Text is converted to the new type and back to text, and must match the original byte for byte. So `007`, `+5`, `  5`, an empty string (for a number or date), text too long for the new length, and characters that `varchar` cannot hold all cause a refusal. Dates and times must be ISO 8601 text (`2026-01-31`, `2026-01-31 14:05:00`, `2026-01-31T14:05:00+01:00`); formats such as `01/02/2026` are refused because they are ambiguous.

Three representation differences are accepted, and values will read back differently afterwards:

- `decimal`, `numeric` and `money` add or remove trailing zeros (`1.5` reads back as `1.50`).
- Date and time types read back with the precision of the new type, and `T` separators and `Z` are stored as values, not text.
- GUID text that was all lower case reads back upper case.

Code that compares these values as text may be affected.

### Refused cases

- Temporal, memory-optimized, external, replicated, CDC-tracked or partitioned tables.
- Computed, sparse, masked, encrypted, FILESTREAM, generated or XML-typed columns, or columns with old-style bound rules or defaults.
- Columns used by a computed column, a schema-bound view or function, a full-text index, or a foreign key **in another (or the same) table that references them**.
- Columns in columnstore, XML, spatial, hash or disabled indexes.
- Indexes or constraints on the columns that have extended properties.
- A DEFAULT constraint whose value does not convert cleanly to the new type.

### Recreated objects

Primary keys, unique constraints, rowstore indexes (key order, included columns, filter, fill factor, padding, compression and lock options), foreign keys (with ON DELETE/UPDATE actions), check constraints, default constraints, user statistics. Disabled and untrusted constraints are recreated in the same state. Automatically created statistics are dropped and left for SQL Server to create again.

## Options

| Parameter | Default | Meaning |
|---|---|---|
| `-TenantId` | empty | Tenant ID or domain to sign in to. Empty uses your default tenant. |

## What it changes and writes

- In the database: the selected columns, the dependent objects listed above, and one backup table per successful Apply.
- On your computer: nothing is written by the script. The log is shown in the window and console only. The Az modules keep their own sign-in cache in your user profile.

## Known limitations

- Tested on SQL Server 2022. Signing in to Azure and running against Azure SQL have not been tested.
- A filtered index that compares the column with a constant of another type, such as `N'open'` on a new `varchar` column, cannot be recreated. The change is rolled back and nothing is altered.
- The table is locked and unavailable for the whole operation. On large tables this can take a long time and use a lot of log space. Each statement times out after 1 hour; a timeout rolls back.
- The window does not respond while changes are applied. Do not close it.
- The backup table holds data only: no indexes, keys or permissions.
- Views that are not schema-bound may keep old column metadata; run `EXEC sp_refreshview` on them.
- Check constraints and filtered indexes are recreated with the same text, which can behave differently on a new type (for example numeric instead of text comparison).
- Analysis stops trying a column if a query takes more than 3 minutes.

## Restoring

A failed Apply needs no restore: it is rolled back. To get old values back after a successful Apply, copy them from the backup table with your own `UPDATE`, joined on the key, or use Azure point-in-time restore. Do not delete all rows from the live table to reload it; that can fire triggers and cascade deletes.

## Troubleshooting

| Symptom | What to do |
|---|---|
| "Required module ... not found" | Run the `Install-Module` command above. |
| "Cannot open server ... requested by the login" | Add your IP in the portal: SQL server, **Networking**, **Add your client IPv4 address**, **Save**. |
| "Login failed for user" | Your account needs a database user. An administrator can run `CREATE USER [you@contoso.com] FROM EXTERNAL PROVIDER;` and add it to a role. |
| "N row(s) ... would be changed or lost" | Clean the data or pick a wider type. Nothing was changed. |
| "This change is not supported" | See Refused cases. Make that change by hand. |
| Sign-in fails after the browser closes | Run with `-TenantId`. |

## Tests

`pwsh -NoProfile -File .\tests\Test-ColumnTypeOptimizer.ps1` runs offline tests of the SQL builders and the transaction flow with a stubbed database.

`tests/Test-WithSqlServer.ps1` creates a table on a real SQL Server, applies changes and checks that every value stays the same. It creates and drops a database named `TypeTest`, so only use a throwaway server. Both run on GitHub after every push.

## License

MIT. See `LICENSE`.
