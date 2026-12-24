# Runs the analysis and Apply Changes against a real table and checks that no value changes.
# It creates and drops the database TypeTest, so use a throwaway SQL Server 2019 or later.
# Needs PowerShell 7. Put the password in the environment variable MSSQL_SA_PASSWORD.
# Run:  pwsh -NoProfile -File ./tests/Test-WithSqlServer.ps1 -Server localhost -User sa
param([string]$Server = 'localhost', [string]$User = 'sa')
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$path = Join-Path (Split-Path $PSScriptRoot -Parent) 'ColumnTypeOptimizer.ps1'
$ast  = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
# The tool signs in with an Azure token. Here the connection string holds a password, and the two cannot be combined.
$ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
    ForEach-Object { . ([scriptblock]::Create(($_.Extent.Text -replace '\$\w+\.AccessToken\s*=\s*\$Token', ''))) }
$script:fail = 0; $script:count = 0
function Assert($Condition, $What) { $script:count++; if ($Condition) { "PASS $What" } else { $script:fail++; "FAIL $What" } }
$script:log = [System.Collections.Generic.List[string]]::new()
function Write-Log { param($Message, $Level) $script:log.Add("$Level $Message") }

$base = "Server=$Server;User ID=$User;Password=$($env:MSSQL_SA_PASSWORD);TrustServerCertificate=True;Pooling=False;Initial Catalog="
$cs   = $base + 'TypeTest'
function Sql($q) { Invoke-SqlQuery -ConnStr $cs -Token '' -Query $q -NonQuery }
function Rows($q) { @((Invoke-SqlQuery -ConnStr $cs -Token '' -Query $q).Rows) }
function Value($q) { (Invoke-SqlQuery -ConnStr $cs -Token '' -Query $q).Rows[0][0] }
$drop = { Invoke-SqlQuery -ConnStr ($base + 'master') -Token '' -NonQuery -Query "IF DB_ID('TypeTest') IS NOT NULL BEGIN ALTER DATABASE TypeTest SET SINGLE_USER WITH ROLLBACK IMMEDIATE; DROP DATABASE TypeTest; END" }

$S = 'dbo'; $T = 'Order ]Items'; $Q = '[dbo].[Order ]]Items]'
function Types { $h = @{}; foreach ($r in Rows "SELECT * FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = N'Order ]Items'") { $h[[string]$r['COLUMN_NAME']] = Get-FullTypeName -Row $r }; $h }
function Print { [string](Value "SELECT CONVERT(varchar(64), HASHBYTES('SHA2_256', (SELECT * FROM $Q ORDER BY Id FOR XML RAW, BINARY BASE64)), 2)") }
function Schema {
    (Rows "SELECT CONCAT(name, ' ', type_desc COLLATE DATABASE_DEFAULT, ' ', is_unique, ' ', filter_definition) AS x FROM sys.indexes WHERE object_id = OBJECT_ID(N'$Q') AND name IS NOT NULL
           UNION ALL SELECT CONCAT(name, ' ', type_desc COLLATE DATABASE_DEFAULT) FROM sys.objects WHERE parent_object_id = OBJECT_ID(N'$Q') ORDER BY 1" | ForEach-Object { [string]$_['x'] }) -join "`n"
}
function Apply($changes) {
    $list = @($changes | ForEach-Object { @{ ColumnName = $_[0]; OldType = $_[1]; NewType = $_[2]; Suggestion = $_[2]; MaxLen = $null } })
    $run  = { param($x) Write-Output -NoEnumerate (Invoke-SqlQuery -ConnStr $cs -Token '' -Query $x) }
    $deps = @(Get-ColumnDependencies -Run $run -SchemaName $S -TableName $T -ColumnNames @($list | ForEach-Object { $_.ColumnName }))
    Invoke-ApplyChanges -ConnStr $cs -Token '' -SchemaName $S -TableName $T -Changes $list -ExpectedDependencies @($deps | ForEach-Object { $_.Name })
}
function Refused($changes, $pattern, $what) {
    $before = "$(Print)|$(Schema)|$((Types).GetEnumerator() | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" })"; $tables = Value 'SELECT COUNT(*) FROM sys.tables'
    $msg = ''; try { Apply $changes | Out-Null } catch { $msg = $_.Exception.Message }
    $after = "$(Print)|$(Schema)|$((Types).GetEnumerator() | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" })"
    Assert ($msg -match $pattern) "$what is refused ($msg)"
    Assert ($before -ceq $after -and $tables -eq (Value 'SELECT COUNT(*) FROM sys.tables')) '  and the table is exactly as it was'
}
try {
    & $drop
    Invoke-SqlQuery -ConnStr ($base + 'master') -Token '' -NonQuery -Query 'CREATE DATABASE TypeTest'
    Sql @"
CREATE TABLE $Q (Id int IDENTITY PRIMARY KEY,
  Qty nvarchar(max) NULL, Price nvarchar(max) NOT NULL CONSTRAINT DF_Price DEFAULT N'1.00', Code varchar(max) NOT NULL,
  City nvarchar(max) NULL, Shipped nvarchar(max) NULL, Note ntext NULL, Memo text NULL, Doc nvarchar(max) NULL,
  Status nvarchar(20) COLLATE Latin1_General_CS_AS NOT NULL CONSTRAINT CK_Status CHECK (Status IN (N'open', N'closed')))
"@
    Sql "CREATE UNIQUE INDEX IX_Status ON $Q (Status, Id) INCLUDE (Price) WHERE Status = N'open'"
    Sql "CREATE STATISTICS ST_Status ON $Q (Status)"
    Sql @"
INSERT $Q (Qty, Price, Code, City, Shipped, Note, Memo, Doc, Status) VALUES
 (N'1', N'10.50', '007', N'Columbus', N'2026-01-02', N'plain', 'twelve chars', REPLICATE(CONVERT(nvarchar(max), N'x'), 9000), N'open'),
 (N'25', N'3.25', '012', N'S' + NCHAR(227) + N'o Paulo', N'2025-12-31', N'text', 'x', NULL, N'closed'),
 (NULL, N'1200.00', '999', NCHAR(26481) + NCHAR(20140), NULL, NULL, NULL, N'short', N'open')
"@
    $was = Types
    $want = [ordered]@{ Qty = '^(tiny|small)?int$'; Price = '^decimal\(\d+,2\)$'; Code = 'char\('; City = '^nvarchar\(20\)$'; Shipped = '^date$'; Note = '^varchar\(10\)$'; Memo = '^varchar\(20\)$'; Doc = '^varchar\(max\)$' }
    $pick = @()
    foreach ($c in $want.Keys) {
        $r = Get-SuggestedType -ConnStr $cs -Token '' -SchemaName $S -TableName $T -ColName $c -CurrentType $was[$c]
        Assert ($r.Suggestion -match $want[$c]) "suggestion for ${c}: $($was[$c]) -> $($r.Suggestion)"
        if ($r.Suggestion -notmatch $want[$c]) { "  $($r.Notes)" }
        if ($r.Suggestion -ne $was[$c]) { $pick += , @($c, $was[$c], $r.Suggestion) }
    }

    Refused (, @('Code', 'varchar(max)', 'int')) 'would be changed or lost' 'a type that drops leading zeros'
    Refused (, @('City', 'nvarchar(max)', 'varchar(50)')) 'would be changed or lost' 'a type that loses non-English letters'
    Refused (, @('Doc', 'nvarchar(max)', 'nvarchar(4000)')) 'would be changed or lost' 'a type that is too short'
    Refused (, @('Qty', 'varchar(max)', 'int')) 'Reload the columns' 'a change based on outdated information'
    Sql "EXEC(N'CREATE VIEW dbo.Bound WITH SCHEMABINDING AS SELECT Id, Qty FROM $Q')"
    Refused (, @('Qty', 'nvarchar(max)', 'int')) 'not supported' 'a column used by a schema-bound view'
    Sql 'DROP VIEW dbo.Bound'

    Refused (, @('Status', 'nvarchar(20)', 'varchar(10)')) 'Filtered index' 'a type that the filtered index cannot use'

    # Fail half way: after the drops and ALTERs, while the index is being rebuilt.
    $real = ${function:Invoke-SessionSql}
    function Invoke-SessionSql { param([hashtable]$Session, [string]$Query, [string]$As = 'NonQuery') if ($Query -match '^CREATE UNIQUE') { throw 'power cut' }; & $real @PSBoundParameters }
    Refused @(@('Status', 'nvarchar(20)', 'varchar(20)'), @('Qty', 'nvarchar(max)', 'int')) 'power cut' 'a change that fails half way'
    ${function:Invoke-SessionSql} = $real

    $schema = Schema
    $pick += , @('Status', 'nvarchar(20)', 'nvarchar(10)')
    $bkp = @(Apply $pick)[-1]
    $now = Types
    Assert (@($pick | Where-Object { $now[$_[0]] -ne $_[2] }).Count -eq 0) "all $($pick.Count) columns have the new type"
    foreach ($c in $pick) {
        $n = ConvertTo-SqlName $c[0]
        $bad = Value "SELECT COUNT(*) FROM $Q n FULL JOIN dbo.$(ConvertTo-SqlName $bkp) b ON b.Id = n.Id WHERE ISNULL(CONVERT(nvarchar(max), n.$n), N'<null>') COLLATE Latin1_General_BIN <> ISNULL(CONVERT(nvarchar(max), b.$n), N'<null>') COLLATE Latin1_General_BIN"
        Assert ($bad -eq 0) "every value of $($c[0]) reads the same as before"
    }
    Assert ((Schema) -ceq $schema) 'indexes, constraints and statistics are back'
    Assert ((Value "SELECT CONCAT(is_nullable, ' ', collation_name COLLATE DATABASE_DEFAULT) FROM sys.columns WHERE object_id = OBJECT_ID(N'$Q') AND name = 'Status'") -eq '0 Latin1_General_CS_AS') 'NOT NULL and collation are kept'
    Sql "INSERT $Q (Code, Status) VALUES ('1', 'open')"
    Assert ((Value "SELECT CONVERT(varchar(20), Price) FROM $Q WHERE Code = '1'") -eq '1.00') 'the default still works'
    $msg = ''; try { Sql "INSERT $Q (Code, Status) VALUES ('1', 'other')" } catch { $msg = "$_" }
    Assert ($msg -match 'CK_Status') 'the check constraint still works'
}
finally { & $drop; if ($script:fail) { $script:log } }
"$($script:count - $script:fail) passed, $script:fail failed"
exit [int]($script:fail -gt 0)
