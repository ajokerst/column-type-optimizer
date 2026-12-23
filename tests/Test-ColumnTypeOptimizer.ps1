# Offline tests for the pure functions and the apply transaction flow.
# No Azure or SQL Server needed: functions are lifted out of the script and SQL is stubbed.
# Run:  pwsh -NoProfile -File .\tests\Test-ColumnTypeOptimizer.ps1
Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'
$path = Join-Path (Split-Path $PSScriptRoot -Parent) 'ColumnTypeOptimizer.ps1'
$ast  = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$null, [ref]$null)
$ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) |
    ForEach-Object { Invoke-Expression $_.Extent.Text }

$script:fail = 0; $script:count = 0
function Assert($cond, $what) { $script:count++; if (-not $cond) { $script:fail++; Write-Host "FAIL: $what" } }

# --- names and types
Assert ((ConvertTo-SqlName 'a]b') -eq '[a]]b]') 'bracket escaping'
Assert ((ConvertTo-SqlLiteral "o'x") -eq "N'o''x'") 'literal escaping'
foreach ($ok in 'int','decimal(18,2)','nvarchar(max)','datetime2(7)','char(3)','date') { Assert (Test-SqlTypeName $ok) "accept $ok" }
foreach ($bad in 'int; DROP TABLE x','int NULL',"int`n",'nvarchar(10))--','sql_variant','') { Assert (-not (Test-SqlTypeName $bad)) "reject '$bad'" }

# --- ALTER keeps nullability and collation
$a = Get-AlterColumnSql -SchemaName dbo -TableName t -ColumnName c -NewType 'varchar(10)' -IsNullable $false -Collation 'Latin1_General_CS_AS'
Assert ($a -eq 'ALTER TABLE [dbo].[t] ALTER COLUMN [c] varchar(10) COLLATE Latin1_General_CS_AS NOT NULL') "alter: $a"
$a = Get-AlterColumnSql -SchemaName dbo -TableName t -ColumnName c -NewType int -IsNullable $true -Collation 'Latin1_General_CS_AS'
Assert ($a -eq 'ALTER TABLE [dbo].[t] ALTER COLUMN [c] int NULL') 'no COLLATE on int'
$threw = $false; try { Get-AlterColumnSql -SchemaName d -TableName t -ColumnName c -NewType 'int;--' -IsNullable $true } catch { $threw = $true }
Assert $threw 'bad type refused'

# --- loss check
Assert ($null -eq (Get-LossCountSql -FromClause t -ColumnName c -SourceType 'nvarchar(max)' -TargetType xml)) 'xml target refused'
Assert ($null -eq (Get-LossCountSql -FromClause t -ColumnName c -SourceType 'xml' -TargetType 'nvarchar(max)')) 'xml source refused'
Assert ($null -eq (Get-LossCountSql -FromClause t -ColumnName c -SourceType 'sql_variant' -TargetType int)) 'sql_variant refused'
Assert ((Get-LossCountSql -FromClause t -ColumnName c -SourceType 'int' -TargetType 'tinyint') -match 'TRY_CONVERT\(int, y\.w\) = x\.v') 'non-text round trip'
Assert ((Get-LossCountSql -FromClause t -ColumnName c -SourceType 'ntext' -TargetType 'nvarchar(50)') -match 'CAST\(\[c\] AS nvarchar\(max\)\)') 'ntext cast'
Assert ((Get-LossCountSql -FromClause t -ColumnName c -SourceType 'nvarchar(max)' -TargetType 'datetime2(3)') -notmatch 'datetime2\(4\)') 'precision capped'

# --- index scripting keeps options
$i = @{ Name='ix'; IsPK=$false; IsUniqueConstraint=$true; IsUnique=$true; TypeDesc='NONCLUSTERED'; Filter=''
        FillFactor=80; IsPadded=$true; IgnoreDupKey=$false; RowLocks=$true; PageLocks=$false; SequentialKey=$false
        NoRecompute=$false; Compression='PAGE'; KeyCols='[c] DESC'; IncludeCols='' }
$s = New-IndexSql -SchemaName dbo -TableName t -I $i
Assert ($s.DropSQL -eq 'ALTER TABLE [dbo].[t] DROP CONSTRAINT [ix]') 'unique constraint drop'
Assert ($s.CreateSQL -match 'ADD CONSTRAINT \[ix\] UNIQUE NONCLUSTERED \(\[c\] DESC\) WITH .*PAGE_LOCKS = OFF.*DATA_COMPRESSION = PAGE, FILLFACTOR = 80') 'unique constraint create'
$i.IsUniqueConstraint=$false; $i.Filter='([c] IS NOT NULL)'; $i.IncludeCols='[d]'
$s = New-IndexSql -SchemaName dbo -TableName t -I $i
Assert ($s.CreateSQL -match '^CREATE UNIQUE NONCLUSTERED INDEX \[ix\] ON \[dbo\]\.\[t\] \(\[c\] DESC\) INCLUDE \(\[d\]\) WHERE \(\[c\] IS NOT NULL\) WITH ') 'filtered index'

Assert ((Get-BackupTableName ('x' * 128)).Length -eq 128) 'backup name fits sysname'

# --- apply flow with a stubbed SQL session
function Write-Log { param($Message, $Level) }
$script:log = New-Object System.Collections.Generic.List[string]
$script:lossRows = 0; $script:failOn = ''; $script:blocker = ''; $script:closed = ''
function New-SqlSession { param($ConnStr, $Token) @{} }
function Close-SqlSession { param($Session, [switch]$Commit) $script:closed = if ($Commit) { 'commit' } else { 'rollback' } }
function New-Table([string[]]$cols, $rows) {
    $d = New-Object System.Data.DataTable
    foreach ($c in $cols) { [void]$d.Columns.Add($c) }
    foreach ($r in $rows) { [void]$d.Rows.Add([object[]]$r) }
    Write-Output -NoEnumerate $d
}
function Invoke-SessionSql {
    param($Session, $Query, $As = 'NonQuery')
    $script:log.Add($Query)
    if ($script:failOn -and $Query -like $script:failOn) { throw 'boom' }
    if ($As -eq 'Scalar') { return $script:lossRows }
    if ($As -eq 'Table') {
        if ($Query -match 'INFORMATION_SCHEMA') {
            Write-Output -NoEnumerate (New-Table 'COLUMN_NAME','DATA_TYPE','CHARACTER_MAXIMUM_LENGTH','NUMERIC_PRECISION','NUMERIC_SCALE','DATETIME_PRECISION','IS_NULLABLE','COLLATION_NAME' @(,@('c','nvarchar','-1',$null,$null,$null,'NO','Latin1_General_CI_AS')))
        } elseif ($Query -match 'DECLARE @o') {
            Write-Output -NoEnumerate (New-Table 'Reason' @(if ($script:blocker) { ,@($script:blocker) }))
        } elseif ($Query -match 'FROM sys\.default_constraints dc') {
            Write-Output -NoEnumerate (New-Table 'QName','Name','Definition','QCol','ColName' @(,@('[df]','df','((0))','[c]','c')))
        } else { Write-Output -NoEnumerate (New-Table 'x' @()) }
    }
}
function Invoke-Case {
    $script:log.Clear(); $script:closed = ''
    try {
        Invoke-ApplyChanges -ConnStr x -Token x -SchemaName dbo -TableName t `
            -Changes @(@{ ColumnName='c'; OldType='nvarchar(max)'; NewType='int' }) -ExpectedDependencies @('df')
    } catch { "ERR: $($_.Exception.Message)" }
}
$r = Invoke-Case
Assert ($script:closed -eq 'commit') "commit on success ($r)"
Assert ($r -match '^t_bkp_\d{14}$') "backup name has no stray characters: '$r'"
$order = @($script:log | ForEach-Object {
    if ($_ -match '^SELECT COUNT_BIG') {'check'} elseif ($_ -match '^SELECT \* INTO') {'backup'} elseif ($_ -match 'DROP CONSTRAINT') {'drop'}
    elseif ($_ -match 'ALTER COLUMN') {'alter'} elseif ($_ -match 'ADD CONSTRAINT') {'create'} }) -join ','
Assert ($order -eq 'check,check,backup,drop,alter,create') "order: $order"
Assert (@($script:log | Where-Object { $_ -match 'ALTER COLUMN \[c\] int NOT NULL$' }).Count -eq 1) 'NOT NULL kept'

$script:lossRows = 3
$r = Invoke-Case
Assert ($r -match '3 row\(s\)' -and $script:closed -eq 'rollback') 'lossy change refused'
Assert (-not ($script:log -match 'INTO|DROP|ALTER COLUMN')) 'nothing modified when lossy'
$script:lossRows = 0

$script:failOn = '*ALTER COLUMN*'
$r = Invoke-Case
Assert ($r -eq 'ERR: boom' -and $script:closed -eq 'rollback') 'ALTER failure rolls back'
$script:failOn = '*ADD CONSTRAINT*'
$r = Invoke-Case
Assert ($r -eq 'ERR: boom' -and $script:closed -eq 'rollback') 'rebuild failure rolls back'
$script:failOn = ''

$script:blocker = 'computed column [x] uses [c]'
$r = Invoke-Case
Assert ($r -match 'not supported' -and $script:closed -eq 'rollback') 'blocker refused'
$script:blocker = ''

Write-Host "$($script:count - $script:fail)/$($script:count) passed"
exit [int]($script:fail -gt 0)
