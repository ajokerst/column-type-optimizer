<#
.SYNOPSIS
  Azure SQL Column Datatype Optimizer - GUI Edition

.DESCRIPTION
  Workflow:
    1. Login to Azure AD
    2. Choose subscription, SQL server, database, table
    3. Load column grid (current datatype shown for every column)
    4. Click "Analyze" - nvarchar(max)/text columns are profiled against live
       data and a recommended replacement type is suggested automatically
    5. User reviews and may override any New Type via the dropdown; types that
       need a precision parameter open a mini-prompt (nvarchar(x), decimal(x,y))
    6. Click "Apply Changes" - in one transaction: every row is checked for
       lossless conversion, the table is backed up (SELECT INTO), dependent
       objects are dropped, columns are altered and the objects are rebuilt.
       Any failure rolls everything back.

  TEST ON A COPY OF YOUR DATABASE FIRST. This tool alters live tables.

.PARAMETER TenantId
  Optional Azure AD tenant ID or domain. Empty = your default tenant.

.REQUIREMENTS
  Install-Module Az -Scope CurrentUser   (Az.Accounts + Az.Sql)
#>
[CmdletBinding()]
param([string]$TenantId = '')

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2.0

# -------------------------------------------------------------
# MODULE LOAD
# -------------------------------------------------------------
foreach ($mod in @('Az.Accounts','Az.Sql')) {
    try { Import-Module $mod -ErrorAction Stop }
    catch {
        $msg = "Required module '$mod' not found.`nRun: Install-Module Az -Scope CurrentUser"
        try { [void][System.Reflection.Assembly]::LoadWithPartialName('System.Windows.Forms')
              [System.Windows.Forms.MessageBox]::Show($msg,'Startup Error') | Out-Null }
        catch { Write-Host $msg -ForegroundColor Red }
        exit 1
    }
}

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Runtime.InteropServices
[System.Windows.Forms.Application]::EnableVisualStyles()

# -------------------------------------------------------------
# CONSTANTS
# -------------------------------------------------------------
$script:TITLE = 'Azure SQL Column Datatype Optimizer'

# Optional tenant (-TenantId). Empty = the default tenant of the signed-in account.
$script:TENANT_ID = $TenantId

# How long (minutes) a cached Az context is considered still valid before we
# force a fresh browser login.
$script:TOKEN_MAX_AGE_MIN = 60

# Ordered list shown in the New Type dropdown.
# Entries starting with '---' are non-selectable separators.
$script:TYPE_LIST = @(
    '-- keep current --',
    '--- Integer ---',
    'tinyint','smallint','int','bigint',
    '--- Exact Numeric ---',
    'bit',
    'decimal(5,0)','decimal(9,0)','decimal(10,2)','decimal(18,2)',
    'decimal(18,4)','decimal(28,4)','decimal(38,4)',
    'numeric(18,2)','money','smallmoney',
    '--- Approximate ---',
    'real','float',
    '--- Fixed Character ---',
    'char(1)','char(2)','char(3)','char(5)','char(10)',
    'char(20)','char(36)','char(50)',
    'nchar(1)','nchar(2)','nchar(3)','nchar(5)','nchar(10)',
    'nchar(20)','nchar(36)','nchar(50)',
    '--- Variable Character ---',
    'varchar(10)','varchar(20)','varchar(50)','varchar(100)',
    'varchar(200)','varchar(255)','varchar(500)','varchar(1000)',
    'varchar(2000)','varchar(4000)','varchar(max)',
    'nvarchar(10)','nvarchar(20)','nvarchar(50)','nvarchar(100)',
    'nvarchar(200)','nvarchar(255)','nvarchar(500)','nvarchar(1000)',
    'nvarchar(2000)','nvarchar(4000)','nvarchar(max)',
    '--- Date / Time ---',
    'date','smalldatetime','datetime','datetime2(0)','datetime2(3)',
    'datetime2(7)','time(0)','time(3)','time(7)','datetimeoffset(7)',
    '--- Binary ---',
    'binary(16)','varbinary(max)',
    '--- Other ---',
    'uniqueidentifier','xml','text','ntext','image','rowversion',
    '--- Custom (type manually) ---',
    'CUSTOM...'
)

# -------------------------------------------------------------
# SHARED STATE
# -------------------------------------------------------------
$script:State = @{
    Token          = $null
    Subscription   = $null
    Server         = $null
    Database       = $null
    TableRef       = $null     # @{ Schema; Table }
    Subscriptions  = @()
    Servers        = @()
    Databases      = @()
    Tables         = @()
    ColumnInfo     = @()       # array of hashtables, one per column
    BackupTable    = $null
    SuppressEvents = $false
    Loading        = $false
    LastLoginTime  = $null     # [datetime] UTC; used for cached-token check
}

# WinForms control references (populated by New-MainForm)
$script:Form        = $null
$script:rtbLog      = $null
$script:cbSub       = $null
$script:cbServer    = $null
$script:cbDB        = $null
$script:cbTable     = $null
$script:dgvCols     = $null
$script:lblStatus   = $null
$script:btnLogin    = $null
$script:btnLoad     = $null
$script:btnAnalyze  = $null
$script:btnScript   = $null
$script:btnConfirm  = $null
$script:LoginTimer  = $null   # script-level so it can be stopped/restarted
$script:ttTable     = $null   # ToolTip for the table ComboBox

# -------------------------------------------------------------
# LOGGING
# -------------------------------------------------------------
function Write-Log {
    param(
        [string]$Message,
        [ValidateSet('INFO','SUCCESS','WARN','ERROR','DEBUG')]
        [string]$Level = 'INFO'
    )
    $ts   = Get-Date -Format 'HH:mm:ss'
    $line = "[$ts][$Level] $Message"
    Write-Host $line

    if (-not $script:rtbLog) { return }
    $color = switch ($Level) {
        'SUCCESS' { [System.Drawing.Color]::FromArgb(50,200,100)   }
        'WARN'    { [System.Drawing.Color]::FromArgb(220,180,50)   }
        'ERROR'   { [System.Drawing.Color]::FromArgb(220,80,80)    }
        'DEBUG'   { [System.Drawing.Color]::FromArgb(100,160,220)  }
        default   { [System.Drawing.Color]::FromArgb(200,200,200)  }
    }
    try {
        $script:rtbLog.SelectionStart  = $script:rtbLog.TextLength
        $script:rtbLog.SelectionLength = 0
        $script:rtbLog.SelectionColor  = $color
        $script:rtbLog.AppendText("$line`r`n")
        $script:rtbLog.ScrollToCaret()
        [System.Windows.Forms.Application]::DoEvents()
    } catch {}
}

function Set-Status {
    param([string]$Text)
    if ($script:lblStatus) { $script:lblStatus.Text = $Text }
    [System.Windows.Forms.Application]::DoEvents()
}

function Show-ErrorMsg { param([string]$m)
    Write-Log $m 'ERROR'
    [System.Windows.Forms.MessageBox]::Show($m,$script:TITLE,
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Error) | Out-Null
}
function Show-InfoMsg { param([string]$m)
    [System.Windows.Forms.MessageBox]::Show($m,$script:TITLE,
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information) | Out-Null
}
function Ask-YesNo { param([string]$Msg)
    $r = [System.Windows.Forms.MessageBox]::Show($Msg,$script:TITLE,
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question)
    return ($r -eq [System.Windows.Forms.DialogResult]::Yes)
}

# -------------------------------------------------------------
# AZURE / SQL HELPERS
# -------------------------------------------------------------
function Get-SqlAccessToken {
    $raw = (Get-AzAccessToken -ResourceUrl 'https://database.windows.net/' -ErrorAction Stop).Token
    if ($raw -is [System.Security.SecureString]) {
        $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($raw)
        try   { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) }
        finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
    }
    return [string]$raw
}

function Get-ConnStr {
    param($Server, $Database)
    "Server=tcp:$($Server.FullyQualifiedDomainName),1433;Initial Catalog=$($Database.DatabaseName);Encrypt=True;TrustServerCertificate=False;Connection Timeout=30;"
}

function Invoke-SqlQuery {
    param(
        [string]$ConnStr,
        [string]$Token,
        [string]$Query,
        [int]$Timeout = 180,
        [switch]$NonQuery
    )
    $conn = New-Object System.Data.SqlClient.SqlConnection $ConnStr
    $conn.AccessToken = $Token
    try {
        $conn.Open()
        $cmd = $conn.CreateCommand()
        $cmd.CommandText    = $Query
        $cmd.CommandTimeout = $Timeout
        if ($NonQuery) { [void]$cmd.ExecuteNonQuery(); return $null }
        # Use ExecuteReader + DataTable.Load instead of SqlDataAdapter.Fill.
        # Fill() has an overload-resolution quirk in PS5.1/.NET4.8 that can
        # return null or an array-wrapped result instead of the DataTable,
        # causing downstream .Rows access to throw under Set-StrictMode -Version 2.0.
        $dt     = New-Object System.Data.DataTable
        $reader = $cmd.ExecuteReader()
        try   { $dt.Load($reader) }
        finally { try { $reader.Close() } catch {} }
        # Write-Output -NoEnumerate prevents PowerShell from enumerating the
        # DataTable's rows through the pipeline.  Without this, callers receive
        # individual DataRow objects instead of the DataTable, and .Rows fails.
        Write-Output -NoEnumerate $dt
    } finally { $conn.Close(); $conn.Dispose() }
}

function Invoke-SqlScalar {
    param([string]$ConnStr,[string]$Token,[string]$Query)
    $conn = New-Object System.Data.SqlClient.SqlConnection $ConnStr
    $conn.AccessToken = $Token
    try {
        $conn.Open()
        $cmd = $conn.CreateCommand()
        $cmd.CommandText    = $Query
        $cmd.CommandTimeout = 180
        return $cmd.ExecuteScalar()
    } finally { $conn.Close(); $conn.Dispose() }
}

# -------------------------------------------------------------
# TYPE FORMATTING
# -------------------------------------------------------------
function Get-FullTypeName {
    param($Row)   # DataRow from INFORMATION_SCHEMA.COLUMNS
    $t = $Row['DATA_TYPE'].ToString().ToLower()

    $safeInt = {
        param($colName, $default)
        if ($Row.IsNull($colName) -or $Row[$colName] -eq [System.DBNull]::Value) { return $default }
        return [int]$Row[$colName]
    }

    switch ($t) {
        'nvarchar' {
            $len = & $safeInt 'CHARACTER_MAXIMUM_LENGTH' -1
            if ($len -eq -1) { return 'nvarchar(max)' } else { return "nvarchar($len)" }
        }
        'varchar' {
            $len = & $safeInt 'CHARACTER_MAXIMUM_LENGTH' -1
            if ($len -eq -1) { return 'varchar(max)' } else { return "varchar($len)" }
        }
        'char'  { return "char($( & $safeInt 'CHARACTER_MAXIMUM_LENGTH' 1 ))" }
        'nchar' { return "nchar($( & $safeInt 'CHARACTER_MAXIMUM_LENGTH' 1 ))" }
        'varbinary' {
            $len = & $safeInt 'CHARACTER_MAXIMUM_LENGTH' -1
            if ($len -eq -1) { return 'varbinary(max)' } else { return "varbinary($len)" }
        }
        'binary' { return "binary($( & $safeInt 'CHARACTER_MAXIMUM_LENGTH' 1 ))" }
        'decimal' { return "decimal($( & $safeInt 'NUMERIC_PRECISION' 18 ),$( & $safeInt 'NUMERIC_SCALE' 0 ))" }
        'numeric' { return "numeric($( & $safeInt 'NUMERIC_PRECISION' 18 ),$( & $safeInt 'NUMERIC_SCALE' 0 ))" }
        'datetime2'     { return "datetime2($( & $safeInt 'DATETIME_PRECISION' 7 ))" }
        'time'          { return "time($( & $safeInt 'DATETIME_PRECISION' 7 ))" }
        'datetimeoffset'{ return "datetimeoffset($( & $safeInt 'DATETIME_PRECISION' 7 ))" }
        default { return $t }
    }
}

# -------------------------------------------------------------
# COLUMN ANALYSIS / TYPE SUGGESTION
# -------------------------------------------------------------
function Get-ProfiledType {
    <#
    .SYNOPSIS
        Profiles a nvarchar(max)/varchar(max)/text/ntext column against live data
        and recommends a tighter SQL Server datatype.

    .NOTES
        Decision priority (the G-numbers appear in the grid's notes):
          G2  - smallest safe type that covers current + expected growth
          G3  - exact numeric for financial/contractual values
          G6  - prefer varchar over nvarchar when unicode is not present
          G7  - avoid MAX unless values genuinely exceed in-row limits
          G8  - prefer DATETIME2; G9 - DATETIMEOFFSET only when offset stored
          G12 - flag deprecated TEXT/NTEXT in notes

        Check order (most restrictive first, per G2):
          BIT -> TINYINT -> SMALLINT -> INT -> BIGINT ->
          DECIMAL(p,s) [scale profiled] ->
          DATE -> TIME -> DATETIME2 -> DATETIMEOFFSET ->
          UNIQUEIDENTIFIER ->
          JSON note ->
          CHAR/NCHAR (fixed-length) -> VARCHAR/NVARCHAR (variable, sized with 20% headroom)
    #>
    param(
        [string]$ConnStr,
        [string]$Token,
        [string]$SchemaName,
        [string]$TableName,
        [string]$ColName,
        [string]$CurrentType
    )

    $blank = @{ Suggestion=$CurrentType; Notes=''; MaxLen=$null }
    $targetTypes = @('nvarchar(max)','varchar(max)','text','ntext')
    if ($CurrentType -notin $targetTypes) { return $blank }

    $q_tbl = Get-QualifiedName $SchemaName $TableName
    $q_col = ConvertTo-SqlName $ColName
    # text/ntext must be cast first so LEN(), TRY_CAST(), LIKE all work cleanly
    $castExpr = switch ($CurrentType) {
        'text'  { "CAST($q_col AS varchar(max))" }
        'ntext' { "CAST($q_col AS nvarchar(max))" }
        default { $q_col }
    }

    $bytesPerChar = if ($CurrentType -in @('nvarchar(max)','ntext')) { 2 } else { 1 }
    # TRY_CAST raises an error, instead of returning NULL, for some very long values.
    # No number, date or GUID is that long, so those values count as "does not fit".
    $shortExpr = "CASE WHEN DATALENGTH($castExpr) <= $(4000 * $bytesPerChar) THEN CAST($castExpr AS nvarchar(4000)) END"

    # Deprecated-type note (G12)
    $deprecatedNote = if ($CurrentType -in @('text','ntext')) {
        ' | [!] DEPRECATED TYPE (see G12)'
    } else { '' }

    try {
        Write-Log "  Profiling [$ColName] ($CurrentType)..." 'DEBUG'

        # -- Single-pass profiling query
        # All TRY_CASTs count NULL as "fits" because NULL is valid in any type.
        # BIT is evaluated before TINYINT (G2: most restrictive integer first).
        # MaxDecimalScale is used to compute actual decimal(p,s) instead of
        # hardcoding decimal(18,4).
        # TrueOffsetFit uses PATINDEX to detect genuine timezone-offset strings
        # so we don't confuse plain timestamps with DATETIMEOFFSET candidates.
        $q = @"
SELECT
  -- DATALENGTH, not LEN: LEN ignores trailing spaces
  MAX(DATALENGTH($castExpr) / $bytesPerChar)   AS MaxLen,
  MIN(DATALENGTH($castExpr) / $bytesPerChar)   AS MinLen,
  COUNT($castExpr)      AS NonNullRows,
  COUNT(*)              AS TotalRows,

  -- Boolean (G2: check before TINYINT)
  -- BitFit: explicit value check only -- TRY_CAST nvarchar->'7'->bit=1 via intermediate
  -- integer conversion, so every numeric string passes incorrectly.
  SUM(CASE WHEN $q_col IS NULL
            OR $castExpr IN ('0','1')   THEN 1 ELSE 0 END) AS BitFit,

  -- Integer range fits
  SUM(CASE WHEN $q_col IS NULL OR TRY_CAST($shortExpr AS tinyint)  IS NOT NULL THEN 1 ELSE 0 END) AS TinyIntFit,
  SUM(CASE WHEN $q_col IS NULL OR TRY_CAST($shortExpr AS smallint) IS NOT NULL THEN 1 ELSE 0 END) AS SmallIntFit,
  SUM(CASE WHEN $q_col IS NULL OR TRY_CAST($shortExpr AS int)      IS NOT NULL THEN 1 ELSE 0 END) AS IntFit,
  SUM(CASE WHEN $q_col IS NULL OR TRY_CAST($shortExpr AS bigint)   IS NOT NULL THEN 1 ELSE 0 END) AS BigIntFit,

  -- Exact numeric (G3)
  SUM(CASE WHEN $q_col IS NULL OR TRY_CAST($shortExpr AS decimal(38,10)) IS NOT NULL THEN 1 ELSE 0 END) AS DecimalFit,
  -- Actual max scale in the data (drives decimal(p,s) precision)
  MAX(CASE
        WHEN CHARINDEX('.', CAST($castExpr AS varchar(50))) > 0
        THEN LEN(CAST($castExpr AS varchar(50))) - CHARINDEX('.', CAST($castExpr AS varchar(50)))
        ELSE 0
      END) AS MaxDecimalScale,

  -- Date / time fits
  SUM(CASE WHEN $q_col IS NULL OR TRY_CAST($shortExpr AS date)          IS NOT NULL THEN 1 ELSE 0 END) AS DateFit,
  -- TIME: passes time cast AND does NOT pass date cast (pure time strings)
  SUM(CASE WHEN $q_col IS NULL
            OR (TRY_CAST($shortExpr AS time(7)) IS NOT NULL
                AND TRY_CAST($shortExpr AS date) IS NULL)             THEN 1 ELSE 0 END) AS TimeFit,
  SUM(CASE WHEN $q_col IS NULL OR TRY_CAST($shortExpr AS datetime2(7)) IS NOT NULL THEN 1 ELSE 0 END) AS DateTimeFit,
  -- DATETIMEOFFSET: cast succeeds AND string contains an explicit offset or trailing Z
  SUM(CASE WHEN $q_col IS NULL
            OR (TRY_CAST($shortExpr AS datetimeoffset(7)) IS NOT NULL
                AND (PATINDEX('%[+-][0-9][0-9]:[0-9][0-9]', $castExpr) > 0
                     OR $castExpr LIKE '%Z' OR $castExpr LIKE '%z')) THEN 1 ELSE 0 END) AS TrueOffsetFit,

  -- GUID 
  SUM(CASE WHEN $q_col IS NULL OR TRY_CAST($shortExpr AS uniqueidentifier) IS NOT NULL THEN 1 ELSE 0 END) AS GuidFit,

  -- JSON heuristic : value starts with { or [
  SUM(CASE WHEN $q_col IS NOT NULL AND LEFT(LTRIM($castExpr),1) IN ('{','[') THEN 1 ELSE 0 END) AS JsonCount
FROM $q_tbl
"@
        # Use ExecuteReader + DataTable.Load instead of SqlDataAdapter.Fill.
        # SqlDataAdapter.Fill(DataTable) has an overload-resolution quirk in
        # PowerShell 5.1 / .NET 4.8 that can return a null or array-wrapped
        # result rather than the DataTable itself, causing $dt.Rows to throw
        # "property not found" under Set-StrictMode -Version 2.0.
        # DataTable.Load(IDataReader) is unambiguous and always fills in-place.
        $dt = New-Object System.Data.DataTable
        $profConn = New-Object System.Data.SqlClient.SqlConnection $ConnStr
        $profConn.AccessToken = $Token
        $profConn.Open()
        try {
            $profCmd = $profConn.CreateCommand()
            $profCmd.CommandText    = $q
            $profCmd.CommandTimeout = 180
            $profReader = $profCmd.ExecuteReader()
            try   { $dt.Load($profReader) }
            finally { try { $profReader.Close() } catch {} }
        } finally {
            try { $profConn.Close()   } catch {}
            try { $profConn.Dispose() } catch {}
        }

        if ($dt.Rows.Count -eq 0) {
            return @{ Suggestion=$CurrentType; Notes='Profile query returned no rows'; MaxLen=0 }
        }
        $r = $dt.Rows[0]

        $def = { param($n) if ($r.IsNull($n)) { 0 } else { [long]$r[$n] } }
        $maxLen    = [int]   (& $def 'MaxLen')
        $minLen    = [int]   (& $def 'MinLen')
        $total     = [long]  (& $def 'TotalRows')
        $nonNull   = [long]  (& $def 'NonNullRows')
        $bitFit    = [long]  (& $def 'BitFit')
        $tinyFit   = [long]  (& $def 'TinyIntFit')
        $smallFit  = [long]  (& $def 'SmallIntFit')
        $intFit    = [long]  (& $def 'IntFit')
        $bigFit    = [long]  (& $def 'BigIntFit')
        $decFit    = [long]  (& $def 'DecimalFit')
        $decScale  = [int]   (& $def 'MaxDecimalScale')
        $dateFit   = [long]  (& $def 'DateFit')
        $timeFit   = [long]  (& $def 'TimeFit')
        $dtFit     = [long]  (& $def 'DateTimeFit')
        $offsetFit = [long]  (& $def 'TrueOffsetFit')
        $guidFit   = [long]  (& $def 'GuidFit')
        $jsonCount = [long]  (& $def 'JsonCount')

        $notes = "MaxLen=$maxLen | Rows=$total | NonNull=$nonNull$deprecatedNote"

        # -- All-null column -- no type change possible
        if ($nonNull -eq 0) {
            return @{ Suggestion=$CurrentType; Notes="$notes | All-NULL -- cannot infer type"; MaxLen=0 }
        }

        # -------------------------------------------------------------
        # STEP 1 - NUMERIC  (G2: most restrictive first)
        # -------------------------------------------------------------

        # BIT -- must come before TINYINT (0/1 passes both; BIT is more specific)
        if ($bitFit -eq $total -and $maxLen -le 5) {
            return @{ Suggestion='bit'; Notes="$notes | boolean-fit (G2)"; MaxLen=$maxLen }
        }
        if ($tinyFit  -eq $total) { return @{ Suggestion='tinyint';  Notes="$notes | 0-255 fit"; MaxLen=$maxLen } }
        if ($smallFit -eq $total) { return @{ Suggestion='smallint'; Notes="$notes | -32k..32k fit"; MaxLen=$maxLen } }
        if ($intFit   -eq $total) { return @{ Suggestion='int';      Notes="$notes | int-range fit"; MaxLen=$maxLen } }
        if ($bigFit   -eq $total) { return @{ Suggestion='bigint';   Notes="$notes | bigint-range fit"; MaxLen=$maxLen } }

        # DECIMAL -- profile actual scale instead of hardcoding (18,4)  (G3)
        if ($decFit -eq $total) {
            # Round scale up to nearest standard tier; precision set conservatively
            $scale = switch ($true) {
                ($decScale -le 0)  { 0;  break }
                ($decScale -le 2)  { 2;  break }
                ($decScale -le 4)  { 4;  break }
                ($decScale -le 6)  { 6;  break }
                ($decScale -le 10) { 10; break }
                default            { 12        }
            }
            $prec = if ($scale -ge 8) { 38 } elseif ($scale -ge 4) { 28 } else { 18 }
            return @{ Suggestion="decimal($prec,$scale)"; Notes="$notes | MaxScale=$decScale (G3)"; MaxLen=$maxLen }
        }

        # -------------------------------------------------------------
        # STEP 2 - DATE / TIME  (G8: DATETIME2 preferred; G9: offset only if stored)
        # -------------------------------------------------------------

        if ($dateFit -eq $total -and $maxLen -le 10) {
            return @{ Suggestion='date'; Notes="$notes | date-only fit"; MaxLen=$maxLen }
        }
        if ($timeFit -eq $total -and $maxLen -le 16) {
            # Pick fractional-second precision from actual max length
            $timeFrac = if ($maxLen -le 8) { 0 } elseif ($maxLen -le 10) { 3 } else { 7 }
            return @{ Suggestion="time($timeFrac)"; Notes="$notes | time-only fit"; MaxLen=$maxLen }
        }
        # DATETIMEOFFSET only when offset markers are actually present (G9)
        if ($offsetFit -eq $total -and $nonNull -gt 0) {
            return @{ Suggestion='datetimeoffset(7)'; Notes="$notes | offset markers detected (G9)"; MaxLen=$maxLen }
        }
        if ($dtFit -eq $total -and $maxLen -le 35) {
            return @{ Suggestion='datetime2(7)'; Notes="$notes | timestamp fit (G8)"; MaxLen=$maxLen }
        }

        # -------------------------------------------------------------
        # STEP 3 - GUID  
        # -------------------------------------------------------------

        if ($guidFit -eq $total -and $maxLen -le 38) {
            return @{ Suggestion='uniqueidentifier'; Notes="$notes | GUID fit"; MaxLen=$maxLen }
        }

        # -------------------------------------------------------------
        # STEP 4 - JSON note  (keep as nvarchar but annotate)
        # -------------------------------------------------------------
        $jsonNote = ''
        if ($nonNull -gt 0 -and ($jsonCount / $nonNull) -ge 0.80) {
            $jsonNote = ' | [!] JSON-like content -- consider CHECK (ISJSON) constraint'
        }

        # -------------------------------------------------------------
        # STEP 5 - UNICODE CHECK  (G5/G6)
        # -------------------------------------------------------------
        $needsUnicode = $CurrentType -in @('nvarchar(max)','ntext')
        if ($needsUnicode) {
            # Check if any row has characters that don't survive a varchar round-trip
            $uQ = @"
SELECT TOP 1 1
FROM $q_tbl
WHERE $q_col IS NOT NULL
  AND CAST($castExpr AS varchar(max)) COLLATE Latin1_General_BIN
      <> $castExpr COLLATE Latin1_General_BIN
"@
            try {
                $uRes = Invoke-SqlScalar -ConnStr $ConnStr -Token $Token -Query $uQ
                if ($null -eq $uRes) { $needsUnicode = $false }
            } catch { <# err on side of keeping unicode #> }
        }
        $unicodeNote = if (-not $needsUnicode -and $CurrentType -in @('nvarchar(max)','ntext')) {
            ' | unicode not required (G6 -> varchar)' } else { '' }

        # -------------------------------------------------------------
        # STEP 6 - FIXED vs VARIABLE length  (G5)
        # If MIN(LEN) = MAX(LEN) every non-null value has identical length
        # -> CHAR / NCHAR is appropriate (e.g. country codes, state codes)
        # -------------------------------------------------------------
        $prefix = if ($needsUnicode) { 'nvarchar' } else { 'varchar' }

        if ($minLen -eq $maxLen -and $maxLen -gt 0 -and $maxLen -le 50) {
            $fixedType = if ($needsUnicode) { "nchar($maxLen)" } else { "char($maxLen)" }
            return @{
                Suggestion = $fixedType
                Notes      = "$notes | fixed-length=$maxLen (G5 -> char)$unicodeNote$jsonNote"
                MaxLen     = $maxLen
            }
        }

        # -------------------------------------------------------------
        # STEP 7 - VARIABLE CHARACTER  (G7: avoid MAX unless genuinely needed)
        # 20% headroom, bucketed to standard sizes
        # -------------------------------------------------------------
        $headroom = [int]([Math]::Ceiling($maxLen * 1.2))
        $maxNote  = if ($headroom -gt 4000) { ' | G7: MAX chosen -- real limit unknown or >4000' } else { '' }

        $suggestion = switch ($true) {
            ($headroom -le 10)   { "$prefix(10)";   break }
            ($headroom -le 20)   { "$prefix(20)";   break }
            ($headroom -le 50)   { "$prefix(50)";   break }
            ($headroom -le 100)  { "$prefix(100)";  break }
            ($headroom -le 200)  { "$prefix(200)";  break }
            ($headroom -le 255)  { "$prefix(255)";  break }
            ($headroom -le 500)  { "$prefix(500)";  break }
            ($headroom -le 1000) { "$prefix(1000)"; break }
            ($headroom -le 2000) { "$prefix(2000)"; break }
            ($headroom -le 4000) { "$prefix(4000)"; break }
            default              { "$prefix(max)"         }
        }

        return @{
            Suggestion = $suggestion
            Notes      = "$notes | +20%=$headroom$unicodeNote$jsonNote$maxNote"
            MaxLen     = $maxLen
        }
    }
    catch {
        Write-Log "  Profile failed for [$ColName]: $($_.Exception.Message)" 'WARN'
        return @{ Suggestion=$CurrentType; Notes="Analysis error: $($_.Exception.Message)"; MaxLen=$null }
    }
}

function Get-SuggestedType {
    <# Profiles the column, then keeps only a suggestion that passes the lossless check on every row. #>
    param([string]$ConnStr,[string]$Token,[string]$SchemaName,[string]$TableName,[string]$ColName,[string]$CurrentType)

    $res = Get-ProfiledType @PSBoundParameters
    if ($res.Suggestion -eq $CurrentType) { return $res }

    $max = [Math]::Max(1, [int]$res.MaxLen)
    $candidates = @($res.Suggestion)
    foreach ($prefix in @('varchar','nvarchar')) {
        if ($prefix -eq 'varchar' -and $CurrentType -in @('nvarchar(max)','ntext') -and
            $res.Suggestion -match '^n(var)?char') { continue }
        if ($prefix -eq 'nvarchar' -and $CurrentType -in @('varchar(max)','text')) { continue }
        $limit = if ($prefix -eq 'nvarchar') { 4000 } else { 8000 }
        $size  = @(10,20,50,100,200,255,500,1000,2000,4000,8000 |
                   Where-Object { $_ -ge [Math]::Ceiling($max * 1.2) -and $_ -le $limit }) | Select-Object -First 1
        $candidates += if ($size) { "$prefix($size)" } else { "$prefix(max)" }
    }

    $rejected = @()
    $table = Get-QualifiedName $SchemaName $TableName
    foreach ($type in @($candidates | Select-Object -Unique)) {
        if ($type -eq $CurrentType) { break }
        try {
            $q    = Get-LossCountSql -FromClause $table -ColumnName $ColName -SourceType $CurrentType -TargetType $type
            $lost = [long](Invoke-SqlScalar -ConnStr $ConnStr -Token $Token -Query $q)
        } catch {
            Write-Log "  Could not verify $type for [$ColName]: $($_.Exception.Message)" 'WARN'
            break
        }
        if ($lost -eq 0) {
            $note = if ($rejected.Count) { " | rejected: $($rejected -join ', ')" } else { '' }
            return @{ Suggestion=$type; Notes="$($res.Notes) | verified lossless on all rows$note"; MaxLen=$res.MaxLen }
        }
        $rejected += "$type (would change $lost row(s))"
    }
    return @{ Suggestion=$CurrentType; Notes="$($res.Notes) | no lossless type found: $($rejected -join ', ')"; MaxLen=$res.MaxLen }
}

# -------------------------------------------------------------
# SQL NAME / TYPE SAFETY HELPERS
# -------------------------------------------------------------
function ConvertTo-SqlName {
    param([string]$Name)
    '[' + $Name.Replace(']', ']]') + ']'
}

function ConvertTo-SqlLiteral {
    param([string]$Value)
    "N'" + $Value.Replace("'", "''") + "'"
}

function Get-QualifiedName {
    param([string]$SchemaName, [string]$TableName)
    "$(ConvertTo-SqlName $SchemaName).$(ConvertTo-SqlName $TableName)"
}

# A type name is concatenated into ALTER TABLE, and the "Custom" box is free text,
# so only complete, recognised type names are accepted.
function Test-SqlTypeName {
    param([string]$TypeName)
    $p = '(?i)\A(tinyint|smallint|int|bigint|bit|money|smallmoney|real|float(\(\d{1,2}\))?|' +
         'date|smalldatetime|datetime|(datetime2|time|datetimeoffset)(\([0-7]\))?|' +
         '(decimal|numeric)(\(\d{1,2}(, ?\d{1,2})?\))?|(n?varchar|varbinary)\((\d{1,4}|max)\)|' +
         '(n?char|binary)\(\d{1,4}\)|uniqueidentifier|xml|text|ntext|image|rowversion)\z'
    return [bool]($TypeName -match $p)
}

function Get-TypeFamily {
    param([string]$TypeName)
    return ($TypeName -replace '\(.*$', '').ToLower()
}

# -------------------------------------------------------------
# LOSSLESS CONVERSION CHECK
# -------------------------------------------------------------
function Get-LossCountSql {
    <#
    Builds a query that counts the rows whose value would NOT survive the change
    from $SourceType to $TargetType. It reads every row (no sampling).

    Text sources: the converted value, written back as text, must be identical to
    the original (compared byte for byte). Accepted differences:
      decimal/numeric/money  trailing zeros after the decimal point (1.5 -> 1.50)
      date/time types        ISO 8601 text only, at any precision that holds the value
      uniqueidentifier       all-lower-case or all-upper-case (reads back upper-case)
      char/nchar source      trailing padding spaces
    Other sources: converting to the new type and back must give an equal value.

    Returns $null when the combination cannot be verified, which means "refuse".
    #>
    param(
        [string]$FromClause,     # "[schema].[table]" or a derived table that exposes $ColumnName
        [string]$ColumnName,
        [string]$SourceType,
        [string]$TargetType
    )
    if (-not (Test-SqlTypeName $TargetType)) { return $null }

    $col       = ConvertTo-SqlName $ColumnName
    $srcFamily = Get-TypeFamily $SourceType
    $dstFamily = Get-TypeFamily $TargetType
    $isText    = $srcFamily -in @('char','nchar','varchar','nvarchar','text','ntext')

    $expr = switch ($srcFamily) {
        'text'  { "CAST($col AS varchar(max))" }
        'ntext' { "CAST($col AS nvarchar(max))" }
        default { $col }
    }
    $from = "FROM (SELECT $expr AS v FROM $FromClause) AS x CROSS APPLY (SELECT TRY_CONVERT($TargetType, x.v) AS w) AS y"

    if (-not $isText) {
        # xml cannot be compared, rowversion cannot be written; the rest must be a known type.
        if (-not (Test-SqlTypeName $SourceType) -or $srcFamily -in @('xml','image','rowversion')) { return $null }
        return "SELECT COUNT_BIG(*) $from WHERE x.v IS NOT NULL AND " +
               "CASE WHEN TRY_CONVERT($SourceType, y.w) = x.v THEN 0 ELSE 1 END = 1"
    }

    $orig = 'CONVERT(nvarchar(max), x.v)'
    if ($srcFamily -in @('char','nchar')) { $orig = "RTRIM($orig)" }

    # byte-for-byte equality; "=" on text would ignore trailing spaces and case
    $same = {
        param($a, $b)
        "(DATALENGTH($a) = DATALENGTH($b) AND CONVERT(varbinary(max), $a) = CONVERT(varbinary(max), $b))"
    }
    # remove trailing zeros after a decimal point, then a bare trailing point
    $trim = {
        param($a)
        $z = "CASE WHEN CHARINDEX(N'.', $a) > 0 THEN LEFT($a, DATALENGTH($a) / 2 - PATINDEX(N'%[^0]%', REVERSE($a)) + 1) ELSE $a END"
        "CASE WHEN RIGHT($z, 1) = N'.' THEN LEFT($z, DATALENGTH($z) / 2 - 1) ELSE $z END"
    }
    $short = "CONVERT(nvarchar(100), x.v)"

    $matches_ = New-Object System.Collections.Generic.List[string]
    $maxChars = 0
    switch ($dstFamily) {
        { $_ -in @('char','nchar','varchar','nvarchar') } {
            $back = 'CONVERT(nvarchar(max), y.w)'
            if ($srcFamily -in @('char','nchar')) { $back = "RTRIM($back)" }
            $matches_.Add((& $same $orig $back))
            break
        }
        { $_ -in @('tinyint','smallint','int','bigint','bit','real','float') } {
            $maxChars = 100
            $matches_.Add((& $same $short 'CONVERT(nvarchar(100), y.w)'))
            break
        }
        { $_ -in @('decimal','numeric','money','smallmoney') } {
            $maxChars = 100
            $style = if ($_ -like '*money') { ', 2' } else { '' }
            $matches_.Add((& $same (& $trim $short) (& $trim "CONVERT(nvarchar(100), y.w$style)")))
            break
        }
        'uniqueidentifier' {
            $maxChars = 36
            $matches_.Add((& $same $short 'CONVERT(nvarchar(36), y.w)'))
            $matches_.Add((& $same $short 'LOWER(CONVERT(nvarchar(36), y.w))'))
            break
        }
        'date' {
            $maxChars = 10
            $matches_.Add((& $same $short 'CONVERT(nvarchar(100), y.w, 23)'))
            break
        }
        { $_ -in @('datetime','smalldatetime') } {
            $maxChars = 30
            foreach ($st in 120, 121, 126) { $matches_.Add((& $same $short "CONVERT(nvarchar(100), y.w, $st)")) }
            break
        }
        { $_ -in @('datetime2','time','datetimeoffset') } {
            $maxChars = 40
            $max = if ($TargetType -match '\((\d)\)') { [int]$Matches[1] } else { 7 }
            $styles = switch ($_) { 'time' { @(108, 121) } 'datetime2' { @(120, 121, 126) } default { @(120, 121, 126, 127) } }
            for ($p = 0; $p -le $max; $p++) {
                $v = "TRY_CONVERT($_($p), y.w)"
                foreach ($st in $styles) {
                    $matches_.Add("($v = y.w AND $(& $same $short "CONVERT(nvarchar(100), $v, $st)"))")
                }
            }
            break
        }
        default { return $null }
    }

    $tooLong = if ($maxChars) { "WHEN DATALENGTH($orig) > $($maxChars * 2) THEN 1 " } else { '' }
    return "SELECT COUNT_BIG(*) $from WHERE x.v IS NOT NULL AND CASE WHEN y.w IS NULL THEN 1 $tooLong" +
           "WHEN $($matches_ -join ' OR ') THEN 0 ELSE 1 END = 1"
}

# -------------------------------------------------------------
# DEPENDENCY SCRIPTING
# -------------------------------------------------------------
function Get-AlterColumnSql {
    param([string]$SchemaName, [string]$TableName, [string]$ColumnName,
          [string]$NewType, [bool]$IsNullable, [string]$Collation = '')
    if (-not (Test-SqlTypeName $NewType)) { throw "Refusing unrecognised type name '$NewType'." }
    $coll = ''
    # Without COLLATE, ALTER COLUMN silently resets the column to the database default collation.
    if ($Collation -and (Get-TypeFamily $NewType) -in @('char','nchar','varchar','nvarchar','text','ntext')) {
        if ($Collation -notmatch '\A\w+\z') { throw "Unexpected collation name '$Collation'." }
        $coll = " COLLATE $Collation"
    }
    $null_ = if ($IsNullable) { 'NULL' } else { 'NOT NULL' }
    "ALTER TABLE $(Get-QualifiedName $SchemaName $TableName) ALTER COLUMN $(ConvertTo-SqlName $ColumnName) $NewType$coll $null_"
}

function New-IndexSql {
    # $I: hashtable of catalog values for one rowstore index
    param([string]$SchemaName, [string]$TableName, [hashtable]$I)
    $tbl  = Get-QualifiedName $SchemaName $TableName
    $name = ConvertTo-SqlName $I.Name
    $opts = @(
        "PAD_INDEX = $(if ($I.IsPadded) {'ON'} else {'OFF'})",
        "IGNORE_DUP_KEY = $(if ($I.IgnoreDupKey) {'ON'} else {'OFF'})",
        "ALLOW_ROW_LOCKS = $(if ($I.RowLocks) {'ON'} else {'OFF'})",
        "ALLOW_PAGE_LOCKS = $(if ($I.PageLocks) {'ON'} else {'OFF'})",
        "STATISTICS_NORECOMPUTE = $(if ($I.NoRecompute) {'ON'} else {'OFF'})",
        "DATA_COMPRESSION = $($I.Compression)"
    )
    if ($I.FillFactor -gt 0)  { $opts += "FILLFACTOR = $($I.FillFactor)" }
    if ($I.SequentialKey)     { $opts += 'OPTIMIZE_FOR_SEQUENTIAL_KEY = ON' }
    $with = " WITH ($($opts -join ', '))"

    if ($I.IsPK -or $I.IsUniqueConstraint) {
        $kind = if ($I.IsPK) { 'PRIMARY KEY' } else { 'UNIQUE' }
        $drop = "ALTER TABLE $tbl DROP CONSTRAINT $name"
        $make = "ALTER TABLE $tbl ADD CONSTRAINT $name $kind $($I.TypeDesc) ($($I.KeyCols))$with"
    } else {
        $uniq = if ($I.IsUnique) { 'UNIQUE ' } else { '' }
        $inc  = if ($I.IncludeCols) { " INCLUDE ($($I.IncludeCols))" } else { '' }
        $flt  = if ($I.Filter) { " WHERE $($I.Filter)" } else { '' }
        $drop = "DROP INDEX $name ON $tbl"
        $make = "CREATE $uniq$($I.TypeDesc) INDEX $name ON $tbl ($($I.KeyCols))$inc$flt$with"
    }
    return @{ DropSQL = $drop; CreateSQL = $make }
}

function Get-ColumnDependencies {
    <#
    Returns every object on the altered columns that this tool drops and recreates.
    $Run is a scriptblock: & $Run <sql> returns a DataTable.
    #>
    param([scriptblock]$Run, [string]$SchemaName, [string]$TableName, [array]$ColumnNames)

    $tbl   = Get-QualifiedName $SchemaName $TableName
    $obj   = "OBJECT_ID($(ConvertTo-SqlLiteral $tbl))"
    $cols  = (@($ColumnNames) | ForEach-Object { ConvertTo-SqlLiteral $_ }) -join ','
    $deps  = New-Object System.Collections.Generic.List[hashtable]
    $str   = { param($r, $n) if ($r.IsNull($n)) { '' } else { [string]$r[$n] } }
    $flag  = { param($r, $n) (-not $r.IsNull($n)) -and [bool][int]$r[$n] }

    # --- foreign keys where an altered column is on the referencing side ---
    $t = & $Run @"
SELECT QUOTENAME(fk.name) AS QName, fk.name AS Name,
  QUOTENAME(OBJECT_SCHEMA_NAME(fk.referenced_object_id))+N'.'+QUOTENAME(OBJECT_NAME(fk.referenced_object_id)) AS RefTable,
  STUFF((SELECT N', '+QUOTENAME(pc.name) FROM sys.foreign_key_columns k
         JOIN sys.columns pc ON pc.object_id=k.parent_object_id AND pc.column_id=k.parent_column_id
         WHERE k.constraint_object_id=fk.object_id ORDER BY k.constraint_column_id FOR XML PATH(''), TYPE).value('.','nvarchar(max)'),1,2,N'') AS ParentCols,
  STUFF((SELECT N', '+QUOTENAME(rc.name) FROM sys.foreign_key_columns k
         JOIN sys.columns rc ON rc.object_id=k.referenced_object_id AND rc.column_id=k.referenced_column_id
         WHERE k.constraint_object_id=fk.object_id ORDER BY k.constraint_column_id FOR XML PATH(''), TYPE).value('.','nvarchar(max)'),1,2,N'') AS RefCols,
  REPLACE(fk.delete_referential_action_desc,'_',' ') AS OnDelete,
  REPLACE(fk.update_referential_action_desc,'_',' ') AS OnUpdate,
  CAST(fk.is_disabled AS int) AS IsDisabled, CAST(fk.is_not_trusted AS int) AS IsNotTrusted,
  CAST(fk.is_not_for_replication AS int) AS NotForRepl
FROM sys.foreign_keys fk
WHERE fk.parent_object_id=$obj AND EXISTS(
  SELECT 1 FROM sys.foreign_key_columns k JOIN sys.columns c ON c.object_id=k.parent_object_id AND c.column_id=k.parent_column_id
  WHERE k.constraint_object_id=fk.object_id AND c.name IN ($cols))
"@
    foreach ($r in $t.Rows) {
        $qn    = & $str $r 'QName'
        $check = if ((& $flag $r 'IsDisabled') -or (& $flag $r 'IsNotTrusted')) { 'NOCHECK' } else { 'CHECK' }
        $nfr   = if (& $flag $r 'NotForRepl') { ' NOT FOR REPLICATION' } else { '' }
        $post  = if (& $flag $r 'IsDisabled') { "ALTER TABLE $tbl NOCHECK CONSTRAINT $qn" } else { '' }
        $deps.Add(@{
            Type='Foreign Key'; SubType='Foreign Key'; Name=(& $str $r 'Name'); Order=40; CanRec=$true; PostSQL=$post
            DropSQL="ALTER TABLE $tbl DROP CONSTRAINT $qn"
            CreateSQL="ALTER TABLE $tbl WITH $check ADD CONSTRAINT $qn FOREIGN KEY ($(& $str $r 'ParentCols')) REFERENCES $(& $str $r 'RefTable') ($(& $str $r 'RefCols')) ON DELETE $(& $str $r 'OnDelete') ON UPDATE $(& $str $r 'OnUpdate')$nfr"
        })
    }

    # --- check constraints (column level and table level) ---
    $t = & $Run @"
SELECT QUOTENAME(cc.name) AS QName, cc.name AS Name, cc.definition AS Definition,
  CAST(cc.is_disabled AS int) AS IsDisabled, CAST(cc.is_not_trusted AS int) AS IsNotTrusted,
  CAST(cc.is_not_for_replication AS int) AS NotForRepl
FROM sys.check_constraints cc
WHERE cc.parent_object_id=$obj AND (
  cc.parent_column_id IN (SELECT column_id FROM sys.columns WHERE object_id=$obj AND name IN ($cols))
  OR EXISTS(SELECT 1 FROM sys.sql_expression_dependencies d JOIN sys.columns c ON c.object_id=d.referenced_id AND c.column_id=d.referenced_minor_id
            WHERE d.referencing_id=cc.object_id AND d.referenced_id=$obj AND c.name IN ($cols)))
"@
    foreach ($r in $t.Rows) {
        $qn    = & $str $r 'QName'
        $defn  = & $str $r 'Definition'
        $check = if ((& $flag $r 'IsDisabled') -or (& $flag $r 'IsNotTrusted')) { 'NOCHECK' } else { 'CHECK' }
        $nfr   = if (& $flag $r 'NotForRepl') { ' NOT FOR REPLICATION' } else { '' }
        $post  = if (& $flag $r 'IsDisabled') { "ALTER TABLE $tbl NOCHECK CONSTRAINT $qn" } else { '' }
        $deps.Add(@{
            Type='Check Constraint'; SubType='CHECK'; Name=(& $str $r 'Name'); Order=30; CanRec=[bool]$defn; PostSQL=$post
            DropSQL="ALTER TABLE $tbl DROP CONSTRAINT $qn"
            CreateSQL="ALTER TABLE $tbl WITH $check ADD CONSTRAINT $qn CHECK$nfr $defn"
        })
    }

    # --- default constraints (they block a type change) ---
    $t = & $Run @"
SELECT QUOTENAME(dc.name) AS QName, dc.name AS Name, dc.definition AS Definition, QUOTENAME(c.name) AS QCol, c.name AS ColName
FROM sys.default_constraints dc JOIN sys.columns c ON c.object_id=dc.parent_object_id AND c.column_id=dc.parent_column_id
WHERE dc.parent_object_id=$obj AND c.name IN ($cols)
"@
    foreach ($r in $t.Rows) {
        $qn   = & $str $r 'QName'
        $defn = & $str $r 'Definition'
        $deps.Add(@{
            Type='Default'; SubType='Default'; Name=(& $str $r 'Name'); Order=20; CanRec=[bool]$defn; PostSQL=''
            Column=(& $str $r 'ColName'); Definition=$defn
            DropSQL="ALTER TABLE $tbl DROP CONSTRAINT $qn"
            CreateSQL="ALTER TABLE $tbl ADD CONSTRAINT $qn DEFAULT $defn FOR $(& $str $r 'QCol')"
        })
    }

    # --- statistics that do not belong to an index ---
    $t = & $Run @"
SELECT QUOTENAME(s.name) AS QName, s.name AS Name, CAST(s.auto_created AS int) AS IsAuto,
  CAST(s.no_recompute AS int) AS NoRecompute, s.filter_definition AS Filter,
  STUFF((SELECT N', '+QUOTENAME(c2.name) FROM sys.stats_columns k JOIN sys.columns c2 ON c2.object_id=k.object_id AND c2.column_id=k.column_id
         WHERE k.object_id=s.object_id AND k.stats_id=s.stats_id ORDER BY k.stats_column_id FOR XML PATH(''), TYPE).value('.','nvarchar(max)'),1,2,N'') AS Cols
FROM sys.stats s
WHERE s.object_id=$obj
  AND NOT EXISTS(SELECT 1 FROM sys.indexes i WHERE i.object_id=s.object_id AND i.index_id=s.stats_id)
  AND EXISTS(SELECT 1 FROM sys.columns c WHERE c.object_id=s.object_id AND c.name IN ($cols) AND (
        EXISTS(SELECT 1 FROM sys.stats_columns sc WHERE sc.object_id=s.object_id AND sc.stats_id=s.stats_id AND sc.column_id=c.column_id)
        OR CHARINDEX(QUOTENAME(c.name), s.filter_definition) > 0))
"@
    foreach ($r in $t.Rows) {
        $qn   = & $str $r 'QName'
        $auto = & $flag $r 'IsAuto'
        $make = ''
        if (-not $auto) {
            $flt  = & $str $r 'Filter'
            $make = "CREATE STATISTICS $qn ON $tbl ($(& $str $r 'Cols'))"
            if ($flt) { $make += " WHERE $flt" }
            if (& $flag $r 'NoRecompute') { $make += ' WITH NORECOMPUTE' }
        }
        $deps.Add(@{
            Type='Statistic'; SubType=$(if ($auto) {'Auto Statistic'} else {'User Statistic'}); Name=(& $str $r 'Name')
            Order=10; CanRec=(-not $auto); PostSQL=''
            DropSQL="DROP STATISTICS $tbl.$qn"; CreateSQL=$make
        })
    }

    # --- rowstore indexes, primary keys and unique constraints ---
    $t = & $Run @"
SELECT i.name AS Name, CAST(i.is_primary_key AS int) AS IsPK, CAST(i.is_unique_constraint AS int) AS IsUC,
  CAST(i.is_unique AS int) AS IsUnique, i.type_desc AS TypeDesc, i.filter_definition AS Filter,
  CAST(i.fill_factor AS int) AS Fill, CAST(i.is_padded AS int) AS IsPadded, CAST(i.ignore_dup_key AS int) AS IgnoreDup,
  CAST(i.allow_row_locks AS int) AS RowLocks, CAST(i.allow_page_locks AS int) AS PageLocks,
  CAST(i.optimize_for_sequential_key AS int) AS SeqKey,
  (SELECT CAST(s.no_recompute AS int) FROM sys.stats s WHERE s.object_id=i.object_id AND s.stats_id=i.index_id) AS NoRecompute,
  (SELECT TOP 1 p.data_compression_desc FROM sys.partitions p WHERE p.object_id=i.object_id AND p.index_id=i.index_id) AS Compression,
  STUFF((SELECT N', '+QUOTENAME(c.name)+CASE k.is_descending_key WHEN 1 THEN N' DESC' ELSE N' ASC' END
         FROM sys.index_columns k JOIN sys.columns c ON c.object_id=k.object_id AND c.column_id=k.column_id
         WHERE k.object_id=i.object_id AND k.index_id=i.index_id AND k.is_included_column=0 AND k.key_ordinal>0
         ORDER BY k.key_ordinal FOR XML PATH(''), TYPE).value('.','nvarchar(max)'),1,2,N'') AS KeyCols,
  STUFF((SELECT N', '+QUOTENAME(c.name) FROM sys.index_columns k JOIN sys.columns c ON c.object_id=k.object_id AND c.column_id=k.column_id
         WHERE k.object_id=i.object_id AND k.index_id=i.index_id AND k.is_included_column=1
         ORDER BY k.index_column_id FOR XML PATH(''), TYPE).value('.','nvarchar(max)'),1,2,N'') AS IncludeCols
FROM sys.indexes i
WHERE i.object_id=$obj AND i.type IN (1,2) AND i.is_hypothetical=0 AND EXISTS(
  SELECT 1 FROM sys.columns c WHERE c.object_id=i.object_id AND c.name IN ($cols) AND (
    EXISTS(SELECT 1 FROM sys.index_columns ic WHERE ic.object_id=i.object_id AND ic.index_id=i.index_id AND ic.column_id=c.column_id)
    OR CHARINDEX(QUOTENAME(c.name), i.filter_definition) > 0))
"@
    foreach ($r in $t.Rows) {
        $info = @{
            Name=(& $str $r 'Name'); IsPK=(& $flag $r 'IsPK'); IsUniqueConstraint=(& $flag $r 'IsUC')
            IsUnique=(& $flag $r 'IsUnique'); TypeDesc=(& $str $r 'TypeDesc'); Filter=(& $str $r 'Filter')
            FillFactor=[int](& $str $r 'Fill'); IsPadded=(& $flag $r 'IsPadded'); IgnoreDupKey=(& $flag $r 'IgnoreDup')
            RowLocks=(& $flag $r 'RowLocks'); PageLocks=(& $flag $r 'PageLocks'); SequentialKey=(& $flag $r 'SeqKey')
            NoRecompute=(& $flag $r 'NoRecompute'); Compression=(& $str $r 'Compression')
            KeyCols=(& $str $r 'KeyCols'); IncludeCols=(& $str $r 'IncludeCols')
        }
        $sql     = New-IndexSql -SchemaName $SchemaName -TableName $TableName -I $info
        $cluster = $info.TypeDesc -eq 'CLUSTERED'
        $sub     = if ($info.IsPK) { 'Primary Key' } elseif ($info.IsUniqueConstraint) { 'Unique Constraint' }
                   elseif ($info.IsUnique) { 'Unique Index' } else { 'Index' }
        # drop nonclustered before clustered; recreate in the reverse order
        $deps.Add(@{
            Type='Index'; SubType=$sub; Name=$info.Name; Order=$(if ($cluster) {60} else {50}); CanRec=$true; PostSQL=''
            DropSQL=$sql.DropSQL; CreateSQL=$sql.CreateSQL
        })
    }
    return $deps.ToArray()
}

function Get-ColumnBlockers {
    <# Reasons this tool will not alter the columns. Empty result = allowed. #>
    param([scriptblock]$Run, [string]$SchemaName, [string]$TableName, [array]$ColumnNames)

    $obj  = "OBJECT_ID($(ConvertTo-SqlLiteral (Get-QualifiedName $SchemaName $TableName)))"
    $cols = (@($ColumnNames) | ForEach-Object { ConvertTo-SqlLiteral $_ }) -join ','
    $t = & $Run @"
DECLARE @o int = $obj;
SELECT N'the table is temporal, memory-optimized, external, replicated, tracked by CDC or partitioned' AS Reason
FROM sys.tables t WHERE t.object_id=@o AND (t.temporal_type<>0 OR t.is_memory_optimized=1 OR t.is_external=1
  OR t.is_replicated=1 OR t.is_tracked_by_cdc=1
  OR EXISTS(SELECT 1 FROM sys.partitions p WHERE p.object_id=@o AND p.partition_number>1)
  OR EXISTS(SELECT 1 FROM sys.indexes i JOIN sys.data_spaces ds ON ds.data_space_id=i.data_space_id WHERE i.object_id=@o AND ds.type='PS'))
UNION ALL
SELECT N'column '+QUOTENAME(c.name)+N' is computed, sparse, masked, encrypted, FILESTREAM, generated, XML-typed or has a bound rule'
FROM sys.columns c WHERE c.object_id=@o AND c.name IN ($cols) AND (c.is_computed=1 OR c.is_sparse=1 OR c.is_masked=1
  OR c.encryption_type IS NOT NULL OR c.is_filestream=1 OR c.generated_always_type<>0 OR c.is_column_set=1
  OR c.xml_collection_id<>0 OR c.rule_object_id<>0
  OR (c.default_object_id<>0 AND NOT EXISTS(SELECT 1 FROM sys.default_constraints d WHERE d.object_id=c.default_object_id)))
UNION ALL
SELECT N'computed column '+QUOTENAME(cc.name)+N' uses '+QUOTENAME(c.name)
FROM sys.sql_expression_dependencies d
JOIN sys.computed_columns cc ON cc.object_id=d.referencing_id AND cc.column_id=d.referencing_minor_id
JOIN sys.columns c ON c.object_id=d.referenced_id AND c.column_id=d.referenced_minor_id
WHERE d.referenced_id=@o AND c.name IN ($cols)
UNION ALL
SELECT N'schema-bound object '+QUOTENAME(OBJECT_NAME(d.referencing_id))+N' uses '+QUOTENAME(c.name)
FROM sys.sql_expression_dependencies d
JOIN sys.objects o ON o.object_id=d.referencing_id AND o.type IN ('V','FN','IF','TF','P')
JOIN sys.columns c ON c.object_id=d.referenced_id AND c.column_id=d.referenced_minor_id
WHERE d.referenced_id=@o AND d.is_schema_bound_reference=1 AND c.name IN ($cols)
UNION ALL
SELECT N'foreign key '+QUOTENAME(fk.name)+N' on '+QUOTENAME(OBJECT_NAME(fk.parent_object_id))+N' references '+QUOTENAME(c.name)
FROM sys.foreign_keys fk JOIN sys.foreign_key_columns k ON k.constraint_object_id=fk.object_id
JOIN sys.columns c ON c.object_id=k.referenced_object_id AND c.column_id=k.referenced_column_id
WHERE fk.referenced_object_id=@o AND c.name IN ($cols)
UNION ALL
SELECT N'index '+QUOTENAME(i.name)+N' is columnstore, XML, spatial, hash or disabled'
FROM sys.indexes i WHERE i.object_id=@o AND (i.type NOT IN (0,1,2) OR i.is_disabled=1) AND EXISTS(
  SELECT 1 FROM sys.index_columns ic JOIN sys.columns c ON c.object_id=ic.object_id AND c.column_id=ic.column_id
  WHERE ic.object_id=i.object_id AND ic.index_id=i.index_id AND c.name IN ($cols))
UNION ALL
SELECT N'column '+QUOTENAME(c.name)+N' is in a full-text index'
FROM sys.fulltext_index_columns f JOIN sys.columns c ON c.object_id=f.object_id AND c.column_id=f.column_id
WHERE f.object_id=@o AND c.name IN ($cols)
UNION ALL
SELECT N'an index or constraint on these columns has extended properties, which would be lost'
WHERE EXISTS(SELECT 1 FROM sys.extended_properties e
    JOIN sys.index_columns ic ON e.class=7 AND e.major_id=ic.object_id AND e.minor_id=ic.index_id
    JOIN sys.columns c ON c.object_id=ic.object_id AND c.column_id=ic.column_id
    WHERE ic.object_id=@o AND c.name IN ($cols))
  OR EXISTS(SELECT 1 FROM sys.extended_properties e JOIN sys.objects k ON e.class=1 AND e.major_id=k.object_id
    WHERE k.parent_object_id=@o AND k.type IN ('C','D','F','PK','UQ'))
"@
    return @($t.Rows | ForEach-Object { [string]$_['Reason'] })
}

# -------------------------------------------------------------
# BACKUP
# -------------------------------------------------------------
function Get-BackupTableName {
    param([string]$TableName)
    $suffix = "_bkp_$(Get-Date -Format 'yyyyMMddHHmmss')"
    if ($TableName.Length + $suffix.Length -gt 128) { $TableName = $TableName.Substring(0, 128 - $suffix.Length) }
    return "$TableName$suffix"
}

# -------------------------------------------------------------
# CHANGE RISK CHECK
# -------------------------------------------------------------
function Get-ChangeRisks {
    param([array]$Changes)
    $risks = [System.Collections.Generic.List[string]]::new()
    foreach ($c in $Changes) {
        $newType = $c.NewType
        $maxLen  = $c.MaxLen

        # String narrowing risk
        if ($newType -match '^[nv]?(?:var)?char\((\d+)\)$') {
            $targetLen = [int]$Matches[1]
            if ($null -ne $maxLen -and $maxLen -gt $targetLen) {
                $risks.Add("[$($c.ColumnName)]: actual max length $maxLen exceeds target $newType -- the change will be refused")
            }
        }
        # Numeric conversion risk (not suggested by the analyzer)
        if ($newType -in @('int','bigint','smallint','tinyint','bit') -and
            $c.OldType -in @('nvarchar(max)','varchar(max)','text','ntext') -and
            $c.Suggestion -ne $newType) {
            $risks.Add("[$($c.ColumnName)]: converting free-text to $newType -- refused if any value would change")
        }
    }
    return $risks
}

# -------------------------------------------------------------
# APPLY CHANGES  (one transaction: check -> back up -> drop -> ALTER -> rebuild)
# -------------------------------------------------------------
function New-SqlSession {
    param([string]$ConnStr, [string]$Token)
    $conn = New-Object System.Data.SqlClient.SqlConnection $ConnStr
    $conn.AccessToken = $Token
    $conn.Open()
    $s = @{ Conn = $conn; Tx = $null }
    $s.Tx = $conn.BeginTransaction()
    return $s
}

function Invoke-SessionSql {
    param([hashtable]$Session, [string]$Query, [ValidateSet('Table','Scalar','NonQuery')][string]$As = 'NonQuery')
    $cmd = $Session.Conn.CreateCommand()
    $cmd.Transaction    = $Session.Tx
    $cmd.CommandText    = $Query
    $cmd.CommandTimeout = 3600
    try {
        if ($As -eq 'NonQuery') { [void]$cmd.ExecuteNonQuery(); return }
        if ($As -eq 'Scalar')   { return $cmd.ExecuteScalar() }
        $dt     = New-Object System.Data.DataTable
        $reader = $cmd.ExecuteReader()
        try   { $dt.Load($reader) }
        finally { $reader.Close() }
        Write-Output -NoEnumerate $dt
    } finally { $cmd.Dispose() }
}

function Close-SqlSession {
    param([hashtable]$Session, [switch]$Commit)
    try {
        if ($Commit) { $Session.Tx.Commit() }
        else {
            # the server may already have rolled back (XACT_ABORT); that is not an error
            try { $Session.Tx.Rollback() } catch { Write-Log "  Rollback note: $($_.Exception.Message)" 'DEBUG' }
        }
    } finally { $Session.Conn.Dispose() }
}

function Invoke-ApplyChanges {
    <#
    Everything runs in one transaction with an exclusive table lock. Any failure
    rolls the whole thing back, so the table is left exactly as it was.
    Returns the backup table name.
    #>
    param(
        [string]$ConnStr,
        [string]$Token,
        [string]$SchemaName,
        [string]$TableName,
        [array]$Changes,
        [bool]$Recreate = $true,          # $false = drop the dependencies and do not rebuild them
        [string[]]$ExpectedDependencies = @()
    )
    $tbl      = Get-QualifiedName $SchemaName $TableName
    $colNames = @($Changes | ForEach-Object { $_.ColumnName })
    $session  = New-SqlSession -ConnStr $ConnStr -Token $Token
    $commit   = $false
    $run      = { param($q) Write-Output -NoEnumerate (Invoke-SessionSql -Session $session -Query $q -As Table) }
    try {
        Invoke-SessionSql -Session $session -Query 'SET XACT_ABORT ON'
        Write-Log 'Locking the table...' 'INFO'
        Invoke-SessionSql -Session $session -Query "SELECT TOP (1) 1 FROM $tbl WITH (TABLOCKX, HOLDLOCK)"

        $blockers = @(Get-ColumnBlockers -Run $run -SchemaName $SchemaName -TableName $TableName -ColumnNames $colNames)
        if ($blockers.Count) { throw "This change is not supported: $($blockers -join '; ')." }

        # Re-read the columns under the lock; the grid may be out of date.
        $meta = & $run @"
SELECT COLUMN_NAME,DATA_TYPE,CHARACTER_MAXIMUM_LENGTH,NUMERIC_PRECISION,NUMERIC_SCALE,DATETIME_PRECISION,IS_NULLABLE,COLLATION_NAME
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_SCHEMA=$(ConvertTo-SqlLiteral $SchemaName) AND TABLE_NAME=$(ConvertTo-SqlLiteral $TableName)
"@
        $plan = @()
        foreach ($c in $Changes) {
            $row = @($meta.Rows | Where-Object { $_['COLUMN_NAME'] -ceq $c.ColumnName })
            if ($row.Count -ne 1) { throw "Column '$($c.ColumnName)' no longer exists. Reload the columns." }
            $type = Get-FullTypeName -Row $row[0]
            if ($type -ne $c.OldType) { throw "Column '$($c.ColumnName)' is now $type, not $($c.OldType). Reload the columns." }
            $coll = if ($row[0].IsNull('COLLATION_NAME')) { '' } else { [string]$row[0]['COLLATION_NAME'] }
            $plan += @{ Column = $c.ColumnName; Old = $type; New = $c.NewType
                        Nullable = ([string]$row[0]['IS_NULLABLE'] -eq 'YES'); Collation = $coll }
        }

        $deps = @(Get-ColumnDependencies -Run $run -SchemaName $SchemaName -TableName $TableName -ColumnNames $colNames)
        $now  = @($deps | ForEach-Object { $_.Name } | Sort-Object) -join '|'
        $seen = @($ExpectedDependencies | Sort-Object) -join '|'
        if ($now -cne $seen) { throw 'The dependent objects changed since they were listed. Run Apply Changes again.' }
        if ($Recreate) {
            $bad = @($deps | Where-Object { -not $_.CanRec -and $_.Type -ne 'Statistic' })
            if ($bad.Count) { throw "Cannot recreate (no definition visible to your account): $(($bad | ForEach-Object { $_.Name }) -join ', ')." }
        }

        foreach ($p in $plan) {
            Write-Log "Checking every row of $($p.Column) converts to $($p.New) without change..." 'INFO'
            $q = Get-LossCountSql -FromClause $tbl -ColumnName $p.Column -SourceType $p.Old -TargetType $p.New
            if (-not $q) { throw "Cannot verify that $($p.Old) -> $($p.New) is lossless, so it is refused." }
            $lost = [long](Invoke-SessionSql -Session $session -Query $q -As Scalar)
            if ($lost -gt 0) { throw "$lost row(s) in '$($p.Column)' would be changed or lost by converting to $($p.New)." }
            if ($Recreate) {
                # an existing DEFAULT must still mean the same thing in the new type
                foreach ($d in @($deps | Where-Object { $_.Type -eq 'Default' -and $_.Column -ceq $p.Column })) {
                    $from = "(SELECT CONVERT($($p.Old), $($d.Definition)) AS $(ConvertTo-SqlName $p.Column)) AS d"
                    $q = Get-LossCountSql -FromClause $from -ColumnName $p.Column -SourceType $p.Old -TargetType $p.New
                    if ([long](Invoke-SessionSql -Session $session -Query $q -As Scalar) -gt 0) {
                        throw "Default constraint '$($d.Name)' $($d.Definition) does not convert cleanly to $($p.New)."
                    }
                }
            }
        }

        $bkp = Get-BackupTableName $TableName
        Write-Log "Creating backup $(Get-QualifiedName $SchemaName $bkp)..." 'INFO'
        Invoke-SessionSql -Session $session -Query "SELECT * INTO $(Get-QualifiedName $SchemaName $bkp) FROM $tbl"

        Write-Log "Dropping $($deps.Count) dependent object(s)..." 'INFO'
        foreach ($d in @($deps | Sort-Object { $_.Order })) {
            Write-Log "  DROP: $($d.SubType) $($d.Name)" 'INFO'
            Invoke-SessionSql -Session $session -Query $d.DropSQL
        }

        foreach ($p in $plan) {
            # text/ntext can only be altered to (n)varchar(max) or xml, so go through (max) first
            $steps = @($p.New)
            $old   = Get-TypeFamily $p.Old
            $mid   = if ($old -eq 'text') { 'varchar(max)' } else { 'nvarchar(max)' }
            if ($old -in @('text','ntext') -and $p.New -ne $mid) { $steps = @($mid, $p.New) }
            foreach ($type in $steps) {
                $sql = Get-AlterColumnSql -SchemaName $SchemaName -TableName $TableName -ColumnName $p.Column `
                        -NewType $type -IsNullable $p.Nullable -Collation $p.Collation
                Write-Log "  $sql" 'INFO'
                Invoke-SessionSql -Session $session -Query $sql
            }
        }

        if ($Recreate) {
            $rec = @($deps | Where-Object { $_.CanRec -and $_.CreateSQL } | Sort-Object { $_.Order } -Descending)
            Write-Log "Recreating $($rec.Count) object(s)..." 'INFO'
            foreach ($d in $rec) {
                Write-Log "  CREATE: $($d.SubType) $($d.Name)" 'INFO'
                Invoke-SessionSql -Session $session -Query $d.CreateSQL
                if ($d.PostSQL) { Invoke-SessionSql -Session $session -Query $d.PostSQL }
            }
        } else {
            Write-Log 'Drop-only mode -- no objects recreated.' 'WARN'
        }
        $commit = $true
    } finally {
        Close-SqlSession -Session $session -Commit:$commit
    }
    return $bkp
}

function Show-DependencyDialog {
    param([array]$Deps)

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text            = 'Column Dependencies Detected'
    $dlg.Size            = New-Object System.Drawing.Size(720, 480)
    $dlg.StartPosition   = 'CenterParent'
    $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox     = $false
    $dlg.Font            = New-Object System.Drawing.Font('Segoe UI', 9)
    $dlg.BackColor       = [System.Drawing.Color]::FromArgb(245, 245, 245)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text     = "The following objects depend on columns being altered.`r`nChoose how to handle them before the ALTER TABLE is executed:"
    $lbl.Location = New-Object System.Drawing.Point(14, 12)
    $lbl.Size     = New-Object System.Drawing.Size(686, 38)
    $dlg.Controls.Add($lbl)

    $lst = New-Object System.Windows.Forms.ListView
    $lst.Location    = New-Object System.Drawing.Point(14, 56)
    $lst.Size        = New-Object System.Drawing.Size(686, 310)
    $lst.View        = 'Details'
    $lst.FullRowSelect = $true
    $lst.GridLines   = $true
    $lst.Font        = New-Object System.Drawing.Font('Consolas', 9)
    [void]$lst.Columns.Add('Type',       120)
    [void]$lst.Columns.Add('Name',       220)
    [void]$lst.Columns.Add('Recreatable?', 110)
    [void]$lst.Columns.Add('Notes',      210)
    foreach ($d in $Deps) {
        $note = if ($d.CanRec) { 'Will be scripted + recreated' }
                elseif ($d.Type -eq 'Statistic') { 'Auto statistic; SQL Server recreates it' }
                else { 'Definition not visible; recreate refused' }
        $item = New-Object System.Windows.Forms.ListViewItem($d.SubType)
        [void]$item.SubItems.Add($d.Name)
        [void]$item.SubItems.Add($(if ($d.CanRec) { 'Yes' } else { 'Drop only' }))
        [void]$item.SubItems.Add($note)
        $item.ForeColor = if ($d.Type -eq 'Statistic') {
            [System.Drawing.Color]::FromArgb(100,100,100)
        } elseif ($d.CanRec) {
            [System.Drawing.Color]::FromArgb(0,100,0)
        } else {
            [System.Drawing.Color]::FromArgb(180,60,0)
        }
        [void]$lst.Items.Add($item)
    }
    $dlg.Controls.Add($lst)

    # Store result in $dlg.Tag -- button Add_Click scriptblocks run in their
    # own scope so a plain $result variable doesn't write back to the outer
    # function.  $dlg.Tag is a property on the object reference itself and IS
    # visible to all scriptblocks that captured $dlg as a closure variable.
    $dlg.Tag = 'Cancel'

    $btnRec = New-Object System.Windows.Forms.Button
    $btnRec.Text      = 'Drop and Recreate'
    $btnRec.Location  = New-Object System.Drawing.Point(14, 378)
    $btnRec.Size      = New-Object System.Drawing.Size(150, 34)
    $btnRec.FlatStyle = 'Flat'
    $btnRec.BackColor = [System.Drawing.Color]::FromArgb(0, 120, 50)
    $btnRec.ForeColor = [System.Drawing.Color]::White
    $btnRec.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 9)
    $btnRec.Add_Click({ $dlg.Tag = 'DropRecreate'; $dlg.Close() })
    $dlg.Controls.Add($btnRec)

    $btnDrp = New-Object System.Windows.Forms.Button
    $btnDrp.Text      = 'Drop Only'
    $btnDrp.Location  = New-Object System.Drawing.Point(174, 378)
    $btnDrp.Size      = New-Object System.Drawing.Size(110, 34)
    $btnDrp.FlatStyle = 'Flat'
    $btnDrp.BackColor = [System.Drawing.Color]::FromArgb(200, 100, 0)
    $btnDrp.ForeColor = [System.Drawing.Color]::White
    $btnDrp.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 9)
    $btnDrp.Add_Click({ $dlg.Tag = 'DropOnly'; $dlg.Close() })
    $dlg.Controls.Add($btnDrp)

    $btnCan = New-Object System.Windows.Forms.Button
    $btnCan.Text      = 'Cancel'
    $btnCan.Location  = New-Object System.Drawing.Point(294, 378)
    $btnCan.Size      = New-Object System.Drawing.Size(90, 34)
    $btnCan.FlatStyle = 'Flat'
    $btnCan.BackColor = [System.Drawing.Color]::FromArgb(90, 90, 90)
    $btnCan.ForeColor = [System.Drawing.Color]::White
    $btnCan.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 9)
    $btnCan.Add_Click({ $dlg.Tag = 'Cancel'; $dlg.Close() })
    $dlg.CancelButton = $btnCan
    $dlg.Controls.Add($btnCan)

    [void]$dlg.ShowDialog()
    return $dlg.Tag
}

# -------------------------------------------------------------
# PRECISION / CUSTOM TYPE DIALOGS
# -------------------------------------------------------------
function Show-PrecisionDialog {
    param(
        [string]$BaseType,
        [string]$CurrentValue = ''
    )

    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text            = "Set Precision for $BaseType"
    $dlg.Size            = New-Object System.Drawing.Size(400,230)
    $dlg.StartPosition   = 'CenterParent'
    $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox     = $false
    $dlg.MinimizeBox     = $false
    $dlg.Font            = New-Object System.Drawing.Font('Segoe UI',9)

    $pnl = New-Object System.Windows.Forms.Panel
    $pnl.Dock = 'Fill'; $pnl.Padding = New-Object System.Windows.Forms.Padding(14)
    $dlg.Controls.Add($pnl)

    $y = 10

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text     = "Type: $BaseType"
    $lbl.Font     = New-Object System.Drawing.Font('Segoe UI',9,[System.Drawing.FontStyle]::Bold)
    $lbl.Location = New-Object System.Drawing.Point(0,$y); $lbl.AutoSize = $true
    $pnl.Controls.Add($lbl); $y += 28

    $controls = @{}

    switch -Wildcard ($BaseType) {
        'nvarchar' { $prmLabels = @('Length (1-4000 or -1 for max):'); $names = @('len') }
        'varchar'  { $prmLabels = @('Length (1-8000 or -1 for max):'); $names = @('len') }
        'char'     { $prmLabels = @('Length (1-8000):');                $names = @('len') }
        'nchar'    { $prmLabels = @('Length (1-4000):');                $names = @('len') }
        'varbinary'{ $prmLabels = @('Length (1-8000 or -1 for max):'); $names = @('len') }
        'binary'   { $prmLabels = @('Length (1-8000):');                $names = @('len') }
        'decimal'  { $prmLabels = @('Precision (1-38):','Scale (0-38):'); $names = @('prec','scale') }
        'numeric'  { $prmLabels = @('Precision (1-38):','Scale (0-38):'); $names = @('prec','scale') }
        'datetime2'     { $prmLabels = @('Fractional seconds (0-7):'); $names = @('frac') }
        'time'          { $prmLabels = @('Fractional seconds (0-7):'); $names = @('frac') }
        'datetimeoffset'{ $prmLabels = @('Fractional seconds (0-7):'); $names = @('frac') }
        default { $prmLabels = @(); $names = @() }
    }

    for ($i = 0; $i -lt $prmLabels.Count; $i++) {
        $lp = New-Object System.Windows.Forms.Label
        $lp.Text     = $prmLabels[$i]
        $lp.Location = New-Object System.Drawing.Point(0,$y); $lp.AutoSize = $true
        $pnl.Controls.Add($lp); $y += 20

        $tb = New-Object System.Windows.Forms.TextBox
        $tb.Location = New-Object System.Drawing.Point(0,$y); $tb.Width = 340
        $pnl.Controls.Add($tb)
        $controls[$names[$i]] = $tb
        $y += 28
    }

    # Pre-fill from CurrentValue (e.g. "nvarchar(255)" -> 255)
    if ($CurrentValue -match '\((\d+),(\d+)\)') {
        if ($controls['prec'])  { $controls['prec'].Text  = $Matches[1] }
        if ($controls['scale']) { $controls['scale'].Text = $Matches[2] }
    } elseif ($CurrentValue -match '\((\d+)\)') {
        foreach ($k in $controls.Keys) { $controls[$k].Text = $Matches[1] }
    } elseif ($CurrentValue -match 'max') {
        if ($controls['len']) { $controls['len'].Text = '-1' }
    }

    $y += 8
    $btnOK = New-Object System.Windows.Forms.Button
    $btnOK.Text = 'OK'; $btnOK.Location = New-Object System.Drawing.Point(180,$y)
    $btnOK.Size = New-Object System.Drawing.Size(75,28)
    $btnOK.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dlg.AcceptButton = $btnOK; $pnl.Controls.Add($btnOK)

    $btnC = New-Object System.Windows.Forms.Button
    $btnC.Text = 'Cancel'; $btnC.Location = New-Object System.Drawing.Point(262,$y)
    $btnC.Size = New-Object System.Drawing.Size(75,28)
    $btnC.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.CancelButton = $btnC; $pnl.Controls.Add($btnC)

    $res = $dlg.ShowDialog()
    if ($res -ne [System.Windows.Forms.DialogResult]::OK) { return $null }

    switch -Wildcard ($BaseType) {
        { $_ -in @('nvarchar','varchar','char','nchar','varbinary','binary') } {
            $len = $controls['len'].Text.Trim()
            if ($len -eq '-1' -or $len -eq 'max') { return "$BaseType(max)" }
            if ($len -match '^\d+$') { return "$BaseType($len)" }
            return $null
        }
        { $_ -in @('decimal','numeric') } {
            $p = $controls['prec'].Text.Trim()
            $s = $controls['scale'].Text.Trim()
            if ($p -match '^\d+$' -and $s -match '^\d+$') { return "$BaseType($p,$s)" }
            return $null
        }
        { $_ -in @('datetime2','time','datetimeoffset') } {
            $f = $controls['frac'].Text.Trim()
            if ($f -match '^[0-7]$') { return "$BaseType($f)" }
            return $null
        }
        default { return $BaseType }
    }
}

function Show-CustomTypeDialog {
    param([string]$Seed = '')
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = 'Custom Datatype'; $dlg.Size = New-Object System.Drawing.Size(400,150)
    $dlg.StartPosition = 'CenterParent'; $dlg.FormBorderStyle = 'FixedDialog'
    $dlg.MaximizeBox = $false; $dlg.MinimizeBox = $false
    $dlg.Font = New-Object System.Drawing.Font('Segoe UI',9)

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = 'Enter full type (e.g. nvarchar(255), decimal(10,4), date):'
    $lbl.Location = New-Object System.Drawing.Point(12,14); $lbl.AutoSize = $true
    $txt = New-Object System.Windows.Forms.TextBox
    $txt.Location = New-Object System.Drawing.Point(12,36); $txt.Width = 360; $txt.Text = $Seed

    $btnOK = New-Object System.Windows.Forms.Button
    $btnOK.Text = 'OK'; $btnOK.Location = New-Object System.Drawing.Point(210,72)
    $btnOK.Size = New-Object System.Drawing.Size(75,27)
    $btnOK.DialogResult = [System.Windows.Forms.DialogResult]::OK
    $dlg.AcceptButton = $btnOK

    $btnC = New-Object System.Windows.Forms.Button
    $btnC.Text = 'Cancel'; $btnC.Location = New-Object System.Drawing.Point(294,72)
    $btnC.Size = New-Object System.Drawing.Size(75,27)
    $btnC.DialogResult = [System.Windows.Forms.DialogResult]::Cancel
    $dlg.CancelButton = $btnC

    $dlg.Controls.AddRange(@($lbl,$txt,$btnOK,$btnC))
    if ($dlg.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK -and $txt.Text.Trim()) {
        return $txt.Text.Trim()
    }
    return $null
}

# -------------------------------------------------------------
# GRID HELPERS
# -------------------------------------------------------------

# Ensure a value exists in the shared combo column items
function Ensure-ComboItem {
    param([string]$Value)
    if ($Value -and -not $script:dgvCols.Columns['NewType'].Items.Contains($Value)) {
        $script:dgvCols.Columns['NewType'].Items.Add($Value) | Out-Null
    }
}

function Rebuild-Grid {
    param([array]$Cols)
    $script:State.SuppressEvents = $true

    # Ensure all current and suggested types are in the combo list
    foreach ($col in $Cols) {
        Ensure-ComboItem -Value $col.CurrentType
        Ensure-ComboItem -Value $col.SuggestedType
        Ensure-ComboItem -Value $col.NewType
    }

    $script:dgvCols.Rows.Clear()
    foreach ($col in $Cols) {
        $rowIdx = $script:dgvCols.Rows.Add(
            $col.ColumnName,
            $col.CurrentType,
            $(if ($col.IsNullable) { 'YES' } else { 'NO' }),
            $(if ($null -ne $col.MaxLen) { $col.MaxLen.ToString() } else { '' }),
            $col.SuggestedType,
            $col.NewType,
            $col.Notes
        )
        $row = $script:dgvCols.Rows[$rowIdx]
        $row.Tag = $col

        # Highlight rows with a pending change
        if ($col.NewType -ne '-- keep current --' -and $col.NewType -ne $col.CurrentType) {
            $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255,255,210)
        }
        # Grey: a suggestion that differs from the current type
        elseif ($col.SuggestedType -ne '' -and $col.SuggestedType -ne $col.CurrentType) {
            $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(236, 236, 236)
        }
    }
    $script:State.SuppressEvents = $false
}

function Clear-ColumnGrid {
    $script:State.ColumnInfo = @()
    $script:State.TableRef   = $null
    $script:dgvCols.Rows.Clear()
    foreach ($b in @($script:btnAnalyze, $script:btnScript, $script:btnConfirm)) { $b.Enabled = $false }
}

function Get-PendingChanges {
    $out = [System.Collections.Generic.List[hashtable]]::new()
    foreach ($col in $script:State.ColumnInfo) {
        $n = $col.NewType
        if ([string]::IsNullOrWhiteSpace($n))   { continue }
        if ($n -eq '-- keep current --')         { continue }
        if ($n.StartsWith('---'))                { continue }
        if ($n -eq $col.CurrentType)             { continue }
        $out.Add(@{
            ColumnName  = $col.ColumnName
            OldType     = $col.CurrentType
            NewType     = $n
            IsNullable  = $col.IsNullable
            MaxLen      = $col.MaxLen
            Suggestion  = $col.SuggestedType
        }) | Out-Null
    }
    return $out.ToArray()
}

# -------------------------------------------------------------
# MAIN FORM
# -------------------------------------------------------------
function Add-DisabledLook {
    # A flat button keeps its fill when disabled, which leaves dark text on a dark fill.
    param([System.Windows.Forms.Button]$Button)
    $state = @{ Back = $Button.BackColor }
    $apply = {
        if ($Button.Enabled) { $Button.BackColor = $state.Back }
        else { $state.Back = $Button.BackColor; $Button.BackColor = [System.Drawing.Color]::FromArgb(214, 214, 214) }
    }.GetNewClosure()
    $Button.Add_EnabledChanged($apply)
    if (-not $Button.Enabled) { & $apply }
}

function New-MainForm {
    # ============================================================
    # Form shell
    # ============================================================
    $form = New-Object System.Windows.Forms.Form
    $form.Text          = $script:TITLE
    $form.Size          = New-Object System.Drawing.Size(1400, 900)
    $form.StartPosition = 'CenterScreen'
    $form.MinimumSize   = New-Object System.Drawing.Size(1060, 660)
    $form.BackColor     = [System.Drawing.Color]::FromArgb(245, 245, 245)
    $form.Font          = New-Object System.Drawing.Font('Segoe UI', 10)

    # ============================================================
    # Header bar
    # ============================================================
    $hdr = New-Object System.Windows.Forms.Panel
    $hdr.Dock      = 'Top'
    $hdr.Height    = 66
    $hdr.BackColor = [System.Drawing.Color]::FromArgb(48, 48, 48)

    $lblTitleHdr = New-Object System.Windows.Forms.Label
    $lblTitleHdr.Text      = 'Azure SQL Column Datatype Optimizer'
    $lblTitleHdr.ForeColor = [System.Drawing.Color]::White
    $lblTitleHdr.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 15, [System.Drawing.FontStyle]::Bold)
    $lblTitleHdr.AutoSize  = $true
    $lblTitleHdr.Location  = New-Object System.Drawing.Point(16, 7)

    $lblSubHdr = New-Object System.Windows.Forms.Label
    $lblSubHdr.Text      = 'Profile nvarchar(max)/text columns and apply optimized replacement types'
    $lblSubHdr.ForeColor = [System.Drawing.Color]::FromArgb(200, 200, 200)
    $lblSubHdr.Font      = New-Object System.Drawing.Font('Segoe UI', 9)
    $lblSubHdr.AutoSize  = $true
    $lblSubHdr.Location  = New-Object System.Drawing.Point(18, 38)

    $hdr.Controls.AddRange(@($lblTitleHdr, $lblSubHdr))
    $form.Controls.Add($hdr)

    # ============================================================
    # Status bar
    # ============================================================
    $statusStrip = New-Object System.Windows.Forms.StatusStrip
    $statusStrip.BackColor = [System.Drawing.Color]::FromArgb(236, 236, 236)
    $lblStat = New-Object System.Windows.Forms.ToolStripStatusLabel
    $lblStat.Text      = 'Ready -- click Sign in to Azure to begin.'
    $lblStat.Spring    = $true
    $lblStat.TextAlign = 'MiddleLeft'
    $lblStat.Font      = New-Object System.Drawing.Font('Segoe UI', 9)
    [void]$statusStrip.Items.Add($lblStat)
    $script:lblStatus = $lblStat
    $form.Controls.Add($statusStrip)

    # ============================================================
    # Main content area
    # ============================================================
    $mainPnl = New-Object System.Windows.Forms.Panel
    $mainPnl.Dock    = 'Fill'
    $mainPnl.Padding = New-Object System.Windows.Forms.Padding(8)
    $mainPnl.BackColor = [System.Drawing.Color]::FromArgb(245, 245, 245)
    $form.Controls.Add($mainPnl)

    # Outer SplitContainer: left (step controls) | right (grid + log)
    # Do NOT set Panel1MinSize/Panel2MinSize or SplitterDistance here --
    # the control has Width=0 at construction and WinForms throws if any
    # min size > 0 violates the constraint.  All three are applied in the
    # form's Load event (see bottom of this function) once the form is sized.
    $outerSplit = New-Object System.Windows.Forms.SplitContainer
    $outerSplit.Dock        = 'Fill'
    $outerSplit.Orientation = 'Vertical'
    $outerSplit.BackColor   = [System.Drawing.Color]::FromArgb(214, 214, 214)
    $mainPnl.Controls.Add($outerSplit)

    # ============================================================
    # LEFT PANEL: step groups in a scrolling FlowLayoutPanel
    # ============================================================
    $leftFlow = New-Object System.Windows.Forms.FlowLayoutPanel
    $leftFlow.Dock          = 'Fill'
    $leftFlow.FlowDirection = 'TopDown'
    $leftFlow.WrapContents  = $false
    $leftFlow.AutoScroll    = $true
    $leftFlow.BackColor     = [System.Drawing.Color]::FromArgb(245, 245, 245)
    $leftFlow.Padding       = New-Object System.Windows.Forms.Padding(10, 12, 10, 10)
    $outerSplit.Panel1.Controls.Add($leftFlow)

    # Helpers
    $grpW   = 296
    $comboW = 274

    $mkStepGroup = {
        param([string]$Title, [int]$H)
        $g = New-Object System.Windows.Forms.GroupBox
        $g.Text      = $Title
        $g.Size      = New-Object System.Drawing.Size($grpW, $H)
        $g.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 9)
        $g.BackColor = [System.Drawing.Color]::White
        $g.ForeColor = [System.Drawing.Color]::FromArgb(48, 48, 48)
        return $g
    }

    $mkCombo = {
        $c = New-Object System.Windows.Forms.ComboBox
        $c.Location      = New-Object System.Drawing.Point(10, 26)
        $c.Size          = New-Object System.Drawing.Size($comboW, 26)
        $c.DropDownStyle = 'DropDownList'
        $c.Enabled       = $false
        $c.Font          = New-Object System.Drawing.Font('Segoe UI', 9)
        $c.FlatStyle     = 'Flat'
        return $c
    }

    # NOTE: param names $R/$G/$Bl avoid collision with the $b (button) variable.
    # PowerShell is case-insensitive -- $B and $b are the same variable, so
    # using $B as both an [int] param and a Button object throws a cast error.
    $mkPrimaryBtn = {
        param([string]$Text, [int]$Top, [int]$BtnW = 274,
              [int]$CR = 82, [int]$CG = 82, [int]$Bl = 82)
        $btn = New-Object System.Windows.Forms.Button
        $btn.Text      = $Text
        $btn.Location  = New-Object System.Drawing.Point(10, $Top)
        $btn.Size      = New-Object System.Drawing.Size($BtnW, 32)
        $btn.FlatStyle = 'Flat'
        $btn.Font      = New-Object System.Drawing.Font('Segoe UI Semibold', 9)
        $btn.BackColor = [System.Drawing.Color]::FromArgb($CR, $CG, $Bl)
        $btn.ForeColor = [System.Drawing.Color]::White
        $btn.FlatAppearance.BorderSize = 0
        $btn.Enabled   = $true
        Add-DisabledLook $btn
        return $btn
    }

    # -- Step 1: Login ---------------------------------------------------
    $g1      = & $mkStepGroup 'Step 1  -  Login' 74
    $btnLogin = & $mkPrimaryBtn 'Sign in to Azure' 26 156 82 82 82
    $g1.Controls.Add($btnLogin)
    $leftFlow.Controls.Add($g1)
    $script:btnLogin = $btnLogin

    # -- Step 2: Subscription --------------------------------------------
    $g2    = & $mkStepGroup 'Step 2  -  Subscription' 70
    $cbSub = & $mkCombo
    $cbSub.DropDownWidth = 480
    $g2.Controls.Add($cbSub)
    $leftFlow.Controls.Add($g2)
    $script:cbSub = $cbSub

    # -- Step 3: SQL Server ----------------------------------------------
    $g3      = & $mkStepGroup 'Step 3  -  SQL Server' 70
    $cbServer = & $mkCombo
    $cbServer.DropDownWidth = 480
    $g3.Controls.Add($cbServer)
    $leftFlow.Controls.Add($g3)
    $script:cbServer = $cbServer

    # -- Step 4: Database ------------------------------------------------
    $g4   = & $mkStepGroup 'Step 4  -  Database' 70
    $cbDB = & $mkCombo
    $cbDB.DropDownWidth = 480
    $g4.Controls.Add($cbDB)
    $leftFlow.Controls.Add($g4)
    $script:cbDB = $cbDB

    # -- Step 5: Table + Load Columns ------------------------------------
    $g5      = & $mkStepGroup 'Step 5  -  Table' 106
    $cbTable = & $mkCombo
    $cbTable.DropDownWidth = 520
    # Tooltip -- stored at script scope so the event handler can reach it
    $script:ttTable = New-Object System.Windows.Forms.ToolTip
    $script:ttTable.AutoPopDelay = 8000
    $script:ttTable.InitialDelay = 400
    $script:ttTable.ReshowDelay  = 200
    $cbTable.Add_SelectedIndexChanged({
        $sel = $script:cbTable.SelectedItem
        if ($sel) { $script:ttTable.SetToolTip($script:cbTable, $sel.ToString()) }
    })
    $btnLoad = & $mkPrimaryBtn 'Load Columns' 60 274 82 82 82
    $btnLoad.Enabled = $false
    $g5.Controls.AddRange(@($cbTable, $btnLoad))
    $leftFlow.Controls.Add($g5)
    $script:cbTable = $cbTable
    $script:btnLoad = $btnLoad

    # -- Step 6: Actions ------------------------------------------------
    $g6      = & $mkStepGroup 'Step 6  -  Actions' 162
    $btnAnal = & $mkPrimaryBtn 'Analyze Types'  24 274 82 82 82
    $btnScr  = & $mkPrimaryBtn 'View Script'    64 274 90  90  90
    $btnConf = & $mkPrimaryBtn 'Apply Changes' 104 274  0 128  64
    $btnAnal.Enabled = $false
    $btnScr.Enabled  = $false
    $btnConf.Enabled = $false
    $g6.Controls.AddRange(@($btnAnal, $btnScr, $btnConf))
    $leftFlow.Controls.Add($g6)
    $script:btnAnalyze = $btnAnal
    $script:btnScript  = $btnScr
    $script:btnConfirm = $btnConf

    # ============================================================
    # RIGHT PANEL: inner split (grid top, log bottom)
    # ============================================================
    $innerSplit = New-Object System.Windows.Forms.SplitContainer
    $innerSplit.Dock          = 'Fill'
    $innerSplit.Orientation   = 'Horizontal'
    $innerSplit.BackColor = [System.Drawing.Color]::FromArgb(214, 214, 214)
    $outerSplit.Panel2.Controls.Add($innerSplit)

    # ============================================================
    # DataGridView
    # ============================================================
    $dgv = New-Object System.Windows.Forms.DataGridView
    $dgv.Dock                    = 'Fill'
    $dgv.AllowUserToAddRows      = $false
    $dgv.AllowUserToDeleteRows   = $false
    $dgv.ReadOnly                = $false
    $dgv.SelectionMode           = 'FullRowSelect'
    $dgv.MultiSelect             = $false
    $dgv.RowHeadersVisible       = $false
    $dgv.AutoSizeRowsMode        = 'DisplayedCells'
    $dgv.ColumnHeadersHeightSizeMode = 'AutoSize'
    $dgv.BackgroundColor         = [System.Drawing.Color]::White
    $dgv.BorderStyle             = 'None'
    $dgv.GridColor               = [System.Drawing.Color]::FromArgb(220, 220, 220)
    $dgv.EnableHeadersVisualStyles = $false
    $dgv.ColumnHeadersDefaultCellStyle.BackColor        = [System.Drawing.Color]::FromArgb(48, 48, 48)
    $dgv.ColumnHeadersDefaultCellStyle.ForeColor        = [System.Drawing.Color]::White
    $dgv.ColumnHeadersDefaultCellStyle.Font             = New-Object System.Drawing.Font('Segoe UI Semibold', 9)
    $dgv.ColumnHeadersDefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(48, 48, 48)
    $dgv.DefaultCellStyle.Font   = New-Object System.Drawing.Font('Consolas', 9)
    $dgv.AlternatingRowsDefaultCellStyle.BackColor      = [System.Drawing.Color]::FromArgb(250, 250, 250)
    $script:dgvCols = $dgv

    $roStyle = New-Object System.Windows.Forms.DataGridViewCellStyle
    $roStyle.BackColor = [System.Drawing.Color]::FromArgb(242, 242, 242)
    $roStyle.ForeColor = [System.Drawing.Color]::FromArgb(72, 72, 72)

    $colDefs = @(
        @{ N='ColumnName';    H='Column Name';     W=175; RO=$true  }
        @{ N='CurrentType';   H='Current Type';    W=150; RO=$true  }
        @{ N='Nullable';      H='Null?';           W=48;  RO=$true  }
        @{ N='ActualMaxLen';  H='Max Len';         W=72;  RO=$true  }
        @{ N='SuggestedType'; H='Suggested Type';  W=160; RO=$true  }
    )
    foreach ($cd in $colDefs) {
        $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $col.Name = $cd.N; $col.HeaderText = $cd.H; $col.Width = $cd.W
        $col.ReadOnly = $cd.RO; $col.SortMode = 'NotSortable'
        if ($cd.RO) { $col.DefaultCellStyle = $roStyle }
        [void]$dgv.Columns.Add($col)
    }

    # ComboBox column for New Type
    $cbCol = New-Object System.Windows.Forms.DataGridViewComboBoxColumn
    $cbCol.Name         = 'NewType'
    $cbCol.HeaderText   = 'New Type'
    $cbCol.Width        = 195
    $cbCol.SortMode     = 'NotSortable'
    $cbCol.DisplayStyle = 'DropDownButton'
    foreach ($t in $script:TYPE_LIST) { [void]$cbCol.Items.Add($t) }
    [void]$dgv.Columns.Add($cbCol)

    $notesCol = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $notesCol.Name       = 'Notes'
    $notesCol.HeaderText = 'Analysis Notes'
    $notesCol.Width      = 310
    $notesCol.ReadOnly   = $true
    $notesCol.SortMode   = 'NotSortable'
    $notesCol.DefaultCellStyle = $roStyle
    [void]$dgv.Columns.Add($notesCol)

    $innerSplit.Panel1.Controls.Add($dgv)

    # ============================================================
    # Log (RichTextBox)
    # ============================================================
    $rtb = New-Object System.Windows.Forms.RichTextBox
    $rtb.Dock        = 'Fill'
    $rtb.ReadOnly    = $true
    $rtb.BackColor   = [System.Drawing.Color]::FromArgb(24, 24, 24)
    $rtb.ForeColor   = [System.Drawing.Color]::FromArgb(204, 204, 204)
    $rtb.Font        = New-Object System.Drawing.Font('Consolas', 8.5)
    $rtb.BorderStyle = 'None'
    $script:rtbLog = $rtb
    $innerSplit.Panel2.Controls.Add($rtb)

    # Docking Z-order: status (index 0 = drawn last/on top of fill)
    $form.Controls.SetChildIndex($statusStrip, 0)
    $form.Controls.SetChildIndex($mainPnl,     1)
    $form.Controls.SetChildIndex($hdr,         2)

    # Apply splitter positions + min sizes in the Load event, after the form
    # has real pixel dimensions.  Setting these at construction time throws
    # because Width/Height are 0 and WinForms rejects any MinSize > 0.
    $form.Add_Load({
        try { $outerSplit.Panel1MinSize    = 200 } catch {}
        try { $outerSplit.Panel2MinSize    = 200 } catch {}
        try { $outerSplit.SplitterDistance = 330 } catch {}
        try { $innerSplit.Panel1MinSize    = 80  } catch {}
        try { $innerSplit.Panel2MinSize    = 60  } catch {}
        try { $innerSplit.SplitterDistance = 500 } catch {}
    })

    return $form
}

# =============================================================
# ASYNC TASK INFRASTRUCTURE
# =============================================================

function Set-LoadingState {
    param([bool]$IsLoading, [string]$Status = '')
    $script:Form.Cursor = if ($IsLoading) {
        [System.Windows.Forms.Cursors]::WaitCursor
    } else { [System.Windows.Forms.Cursors]::Default }
    $script:btnLogin.Enabled   = -not $IsLoading
    $script:btnLoad.Enabled    = -not $IsLoading -and $null -ne $script:State.Database
    $script:btnAnalyze.Enabled = -not $IsLoading -and @($script:State.ColumnInfo).Count -gt 0
    $script:btnScript.Enabled  = -not $IsLoading -and @($script:State.ColumnInfo).Count -gt 0
    $script:btnConfirm.Enabled = -not $IsLoading -and @($script:State.ColumnInfo).Count -gt 0
    if ($Status) { Set-Status $Status }
    [System.Windows.Forms.Application]::DoEvents()
}

function Start-AsyncTask {
    param(
        [string]$StatusText,
        [hashtable]$Params = @{},
        [scriptblock]$Background,
        [scriptblock]$OnSuccess,
        [scriptblock]$OnError
    )
    if ($script:State.Loading) {
        Write-Log 'Another operation is already in progress -- please wait.' 'WARN'
        return
    }
    $script:State.Loading = $true
    Set-LoadingState $true $StatusText

    $syncHash = [hashtable]::Synchronized(@{
        Done    = $false
        Success = $false
        Error   = $null
        Data    = $null
        Token   = $null
    })
    foreach ($kv in $Params.GetEnumerator()) { $syncHash[$kv.Key] = $kv.Value }

    $rs = [RunspaceFactory]::CreateRunspace()
    $rs.ApartmentState = 'STA'
    $rs.ThreadOptions  = 'ReuseThread'
    $rs.Open()
    $ps = [PowerShell]::Create()
    $ps.Runspace = $rs
    [void]$ps.AddScript($Background)
    [void]$ps.AddParameter('SyncHash', $syncHash)
    $asyncResult = $ps.BeginInvoke()

    $timer = New-Object System.Windows.Forms.Timer
    $timer.Interval = 300
    $timer.Tag = @{
        SH        = $syncHash
        AR        = $asyncResult
        PS        = $ps
        RS        = $rs
        OnSuccess = $OnSuccess
        OnError   = $OnError
    }
    $timer.Add_Tick({
        param($timerSender, $e)
        $td = $timerSender.Tag
        if (-not $td.SH.Done) { return }
        $timerSender.Stop()
        $timerSender.Dispose()
        try { $td.PS.EndInvoke($td.AR) } catch {}
        try { $td.RS.Close()   } catch {}
        try { $td.RS.Dispose() } catch {}
        $script:State.Loading = $false
        Set-LoadingState $false
        if ($td.SH.Success) {
            try { & $td.OnSuccess $td.SH }
            catch { Write-Log "OnSuccess error: $($_.Exception.Message)" 'ERROR' }
        } else {
            try { & $td.OnError $td.SH.Error }
            catch { Write-Log "OnError error: $($_.Exception.Message)" 'ERROR' }
        }
    })
    $timer.Start()
}

# =============================================================
# NAMED LOAD FUNCTIONS
# =============================================================

function Invoke-AzureLogin {
    $tokenMaxAgeMinutes = $script:TOKEN_MAX_AGE_MIN
    Write-Log 'Starting Azure login...' 'INFO'
    try {
        $context         = Get-AzContext -ErrorAction SilentlyContinue
        $lastLogin       = $script:State.LastLoginTime
        $tokenAgeMinutes = if ($lastLogin) { ([datetime]::UtcNow - $lastLogin).TotalMinutes } else { $null }
        $needsFreshLogin = (-not $context -or -not $context.Account -or
                            $null -eq $tokenAgeMinutes -or
                            $tokenAgeMinutes -ge $tokenMaxAgeMinutes)

        if (-not $needsFreshLogin) {
            $ageStr = '{0:N0} min old' -f $tokenAgeMinutes
            Write-Log "Using cached token ($ageStr)." 'INFO'
            $script:State.Context = $context
            Write-Log "Connected as $($context.Account.Id)" 'SUCCESS'
            [void](Invoke-LoadSubscriptions)
            return
        }

        $ageDesc = if ($null -eq $tokenAgeMinutes) { 'no cached token' } else { '{0:N0} min old' -f $tokenAgeMinutes }
        Write-Log "Token is $ageDesc -- launching browser login..." 'INFO'
        Write-Log 'After signing in your browser may show a brief localhost error -- that is normal.' 'INFO'

        $syncHash = [hashtable]::Synchronized(@{ Done=$false; Success=$false; Error=$null; Account=$null })
        $tenantId = $script:TENANT_ID

        $runspace = [RunspaceFactory]::CreateRunspace($Host)
        $runspace.Open()
        $loginPS = [PowerShell]::Create()
        $loginPS.Runspace = $runspace
        [void]$loginPS.AddScript({
            param($SyncHash, $TenantId)
            try {
                Import-Module Az.Accounts -ErrorAction Stop
                $cp = @{ ErrorAction = 'Stop' }
                if ($TenantId) { $cp['TenantId'] = $TenantId }
                Connect-AzAccount @cp | Out-Null
                $ctx = Get-AzContext -ErrorAction Stop
                $SyncHash.Account  = $ctx.Account.Id
                $SyncHash.Success  = $true
            } catch {
                $SyncHash.Error    = $_.Exception.Message
                $SyncHash.Success  = $false
            } finally { $SyncHash.Done = $true }
        })
        [void]$loginPS.AddParameter('SyncHash', $syncHash)
        [void]$loginPS.AddParameter('TenantId', $tenantId)
        $asyncResult = $loginPS.BeginInvoke()

        if ($null -ne $script:LoginTimer) { try { $script:LoginTimer.Stop() } catch {} }
        $script:LoginTimer          = New-Object System.Windows.Forms.Timer
        $script:LoginTimer.Interval = 500
        $script:LoginTimer.Tag      = @{ SH=$syncHash; AR=$asyncResult; PS=$loginPS; RS=$runspace }
        $script:LoginTimer.Add_Tick({
            $td = $script:LoginTimer.Tag
            $sh = $td.SH
            if (-not $sh.Done) { return }
            $script:LoginTimer.Stop()
            try { $td.PS.EndInvoke($td.AR) } catch {}
            try { $td.RS.Close(); $td.RS.Dispose() } catch {}
            $script:btnLogin.Enabled = $true
            if ($sh.Success) {
                $script:State.LastLoginTime = [datetime]::UtcNow
                $script:State.Context       = Get-AzContext -ErrorAction SilentlyContinue
                Write-Log "Connected as $($sh.Account)" 'SUCCESS'
                [void](Invoke-LoadSubscriptions)
            } else {
                Write-Log "Login failed: $($sh.Error)" 'ERROR'
                Show-ErrorMsg "Azure login failed:`n$($sh.Error)"
                Set-Status 'Login failed.'
            }
        })
        $script:btnLogin.Enabled = $false
        Set-Status 'Waiting for Azure login in browser...'
        $script:LoginTimer.Start()
    } catch {
        $script:btnLogin.Enabled = $true
        Write-Log "Login error: $($_.Exception.Message)" 'ERROR'
        Show-ErrorMsg "Azure login failed:`n$($_.Exception.Message)"
        Set-Status 'Login failed.'
    }
}

function Invoke-LoadSubscriptions {
    Write-Log 'Loading Azure subscriptions...' 'INFO'
    Set-Status 'Loading subscriptions...'
    $script:Form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    [System.Windows.Forms.Application]::DoEvents()
    try {
        $sp = @{ ErrorAction = 'Stop' }
        if ($script:TENANT_ID) { $sp['TenantId'] = $script:TENANT_ID }
        $script:State.Subscriptions = @(Get-AzSubscription @sp | Sort-Object Name)
        $script:State.SuppressEvents = $true
        try {
            $script:cbSub.Items.Clear()
            foreach ($s in $script:State.Subscriptions) { [void]$script:cbSub.Items.Add($s.Name) }
            if ($script:cbSub.Items.Count -gt 0) {
                $script:cbSub.Enabled = $true
                Set-Status 'Subscriptions loaded. Select one to continue.'
                return $true
            }
            Set-Status 'No subscriptions found.'
            return $false
        } finally { $script:State.SuppressEvents = $false }
    } catch {
        Write-Log "Failed to load subscriptions: $($_.Exception.Message)" 'ERROR'
        Show-ErrorMsg "Failed to load subscriptions:`n$($_.Exception.Message)"
        return $false
    } finally { $script:Form.Cursor = [System.Windows.Forms.Cursors]::Default }
}

function Invoke-LoadServers {
    param([string]$SubId, [string]$SubName)
    Clear-ColumnGrid
    $script:State.SuppressEvents = $true
    $script:cbServer.Items.Clear(); $script:cbDB.Items.Clear(); $script:cbTable.Items.Clear()
    $script:State.Server = $null; $script:State.Database = $null; $script:State.TableRef = $null
    $script:State.SuppressEvents = $false
    $script:btnLoad.Enabled = $false

    Start-AsyncTask `
        -StatusText "Loading SQL servers for '$SubName'..." `
        -Params @{ SubId = $SubId; TenantId = $script:TENANT_ID } `
        -Background {
            param($SyncHash)
            try {
                Import-Module Az.Accounts -ErrorAction Stop
                Import-Module Az.Sql -ErrorAction Stop
                $cp = @{ SubscriptionId = $SyncHash.SubId; ErrorAction = 'Stop' }
                if ($SyncHash.TenantId) { $cp['TenantId'] = $SyncHash.TenantId }
                Set-AzContext @cp | Out-Null
                $SyncHash.Data    = @(Get-AzSqlServer -ErrorAction Stop | Sort-Object ServerName)
                $SyncHash.Success = $true
            } catch {
                $SyncHash.Error   = $_.Exception.Message; $SyncHash.Success = $false
            } finally { $SyncHash.Done = $true }
        } `
        -OnSuccess {
            param($SH)
            $script:State.Servers = $SH.Data
            $script:State.SuppressEvents = $true
            $script:cbServer.Items.Clear()
            foreach ($srv in $script:State.Servers) { [void]$script:cbServer.Items.Add($srv.ServerName) }
            $script:State.SuppressEvents = $false
            $script:cbServer.Enabled = $true
            Write-Log "Loaded $($script:State.Servers.Count) server(s)." 'SUCCESS'
            Set-Status 'Select a SQL Server to continue.'
        } `
        -OnError { param($err); Write-Log "Failed to load servers: $err" 'ERROR'; Set-Status 'Error loading servers.' }
}

function Invoke-LoadDatabases {
    param($Server)
    Clear-ColumnGrid
    $script:State.SuppressEvents = $true
    $script:cbDB.Items.Clear(); $script:cbTable.Items.Clear()
    $script:State.Database = $null; $script:State.TableRef = $null
    $script:State.SuppressEvents = $false
    $script:btnLoad.Enabled = $false

    Start-AsyncTask `
        -StatusText "Loading databases on '$($Server.ServerName)'..." `
        -Params @{ RG = $Server.ResourceGroupName; SrvName = $Server.ServerName } `
        -Background {
            param($SyncHash)
            try {
                Import-Module Az.Accounts -ErrorAction Stop
                Import-Module Az.Sql -ErrorAction Stop
                $SyncHash.Data = @(Get-AzSqlDatabase -ResourceGroupName $SyncHash.RG -ServerName $SyncHash.SrvName -ErrorAction Stop |
                    Where-Object { $_.DatabaseName -ne 'master' } | Sort-Object DatabaseName)
                $SyncHash.Success = $true
            } catch {
                $SyncHash.Error   = $_.Exception.Message; $SyncHash.Success = $false
            } finally { $SyncHash.Done = $true }
        } `
        -OnSuccess {
            param($SH)
            $script:State.Databases = $SH.Data
            $script:State.SuppressEvents = $true
            $script:cbDB.Items.Clear()
            foreach ($db in $script:State.Databases) { [void]$script:cbDB.Items.Add($db.DatabaseName) }
            $script:State.SuppressEvents = $false
            $script:cbDB.Enabled = $true
            Write-Log "Loaded $($script:State.Databases.Count) database(s)." 'SUCCESS'
            Set-Status 'Select a database to continue.'
        } `
        -OnError { param($err); Write-Log "Failed to load databases: $err" 'ERROR'; Set-Status 'Error loading databases.' }
}

function Invoke-LoadTables {
    param($Server, $Database)
    Clear-ColumnGrid
    $script:State.SuppressEvents = $true
    $script:cbTable.Items.Clear()
    $script:State.TableRef = $null
    $script:State.SuppressEvents = $false
    $script:btnLoad.Enabled = $false
    $connStr = Get-ConnStr -Server $Server -Database $Database

    Start-AsyncTask `
        -StatusText "Loading tables in '$($Database.DatabaseName)'..." `
        -Params @{ ConnStr = $connStr; SqlQ = "SELECT TABLE_SCHEMA,TABLE_NAME FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_TYPE='BASE TABLE' ORDER BY TABLE_SCHEMA,TABLE_NAME" } `
        -Background {
            param($SyncHash)
            try {
                Import-Module Az.Accounts -ErrorAction Stop
                Add-Type -AssemblyName System.Data
                $raw = (Get-AzAccessToken -ResourceUrl 'https://database.windows.net/' -ErrorAction Stop).Token
                if ($raw -is [System.Security.SecureString]) {
                    $bstr=[Runtime.InteropServices.Marshal]::SecureStringToBSTR($raw)
                    $tok=[Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
                    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
                } else { $tok=[string]$raw }
                $conn=New-Object System.Data.SqlClient.SqlConnection $SyncHash.ConnStr
                $conn.AccessToken=$tok; $conn.Open()
                $cmd=$conn.CreateCommand(); $cmd.CommandText=$SyncHash.SqlQ; $cmd.CommandTimeout=60
                $dt=New-Object System.Data.DataTable
                $dt.Load($cmd.ExecuteReader([System.Data.CommandBehavior]::CloseConnection))
                $SyncHash.Data=$dt; $SyncHash.Token=$tok; $SyncHash.Success=$true
            } catch { $SyncHash.Error=$_.Exception.Message; $SyncHash.Success=$false
            } finally { $SyncHash.Done=$true }
        } `
        -OnSuccess {
            param($SH)
            $script:State.Token=$SH.Token; $script:State.Tables=@()
            $script:State.SuppressEvents=$true; $script:cbTable.Items.Clear()
            foreach ($row in $SH.Data.Rows) {
                $disp="$($row['TABLE_SCHEMA']).$($row['TABLE_NAME'])"
                [void]$script:cbTable.Items.Add($disp)
                $script:State.Tables+=@{Schema=$row['TABLE_SCHEMA'];Table=$row['TABLE_NAME'];Display=$disp}
            }
            if ($script:cbTable.Items.Count -gt 0) { $script:cbTable.SelectedIndex=0 }
            $script:State.SuppressEvents=$false
            $script:btnLoad.Enabled=($script:cbTable.Items.Count -gt 0)
            $script:btnLoad.Refresh()
            $script:cbTable.Enabled = $true
            Write-Log "Loaded $($script:State.Tables.Count) table(s)." 'SUCCESS'
            Set-Status 'Select a table and click Load Columns.'
        } `
        -OnError { param($err); Write-Log "Failed to load tables: $err" 'ERROR'; Set-Status 'Error loading tables.' }
}

function Invoke-LoadColumns {
    $disp=$script:cbTable.SelectedItem
    if (-not $disp) { Show-ErrorMsg 'Select a table first.'; return }
    $tbl=$script:State.Tables | Where-Object Display -eq $disp | Select-Object -First 1
    if (-not $tbl) { return }
    $script:State.TableRef=$tbl
    $connStr=Get-ConnStr -Server $script:State.Server -Database $script:State.Database
    $colQ=@"
SELECT c.COLUMN_NAME,c.DATA_TYPE,c.CHARACTER_MAXIMUM_LENGTH,c.NUMERIC_PRECISION,c.NUMERIC_SCALE,c.DATETIME_PRECISION,c.IS_NULLABLE
FROM INFORMATION_SCHEMA.COLUMNS c
WHERE c.TABLE_SCHEMA=$(ConvertTo-SqlLiteral $tbl.Schema) AND c.TABLE_NAME=$(ConvertTo-SqlLiteral $tbl.Table)
ORDER BY c.ORDINAL_POSITION
"@
    Start-AsyncTask `
        -StatusText "Loading columns for $disp..." `
        -Params @{ ConnStr=$connStr; SqlQ=$colQ } `
        -Background {
            param($SyncHash)
            try {
                Import-Module Az.Accounts -ErrorAction Stop
                Add-Type -AssemblyName System.Data
                $raw=(Get-AzAccessToken -ResourceUrl 'https://database.windows.net/' -ErrorAction Stop).Token
                if ($raw -is [System.Security.SecureString]) {
                    $bstr=[Runtime.InteropServices.Marshal]::SecureStringToBSTR($raw)
                    $tok=[Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr)
                    [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr)
                } else { $tok=[string]$raw }
                $conn=New-Object System.Data.SqlClient.SqlConnection $SyncHash.ConnStr
                $conn.AccessToken=$tok; $conn.Open()
                $cmd=$conn.CreateCommand(); $cmd.CommandText=$SyncHash.SqlQ; $cmd.CommandTimeout=60
                $dt=New-Object System.Data.DataTable
                $dt.Load($cmd.ExecuteReader([System.Data.CommandBehavior]::CloseConnection))
                $SyncHash.Data=$dt; $SyncHash.Token=$tok; $SyncHash.Success=$true
            } catch { $SyncHash.Error=$_.Exception.Message; $SyncHash.Success=$false
            } finally { $SyncHash.Done=$true }
        } `
        -OnSuccess {
            param($SH)
            $script:State.Token=$SH.Token; $script:State.ColumnInfo=@()
            foreach ($r in $SH.Data.Rows) {
                $ft=Get-FullTypeName -Row $r
                $script:State.ColumnInfo+=@{
                    ColumnName=$r['COLUMN_NAME'].ToString(); CurrentType=$ft
                    IsNullable=($r['IS_NULLABLE'].ToString() -eq 'YES')
                    SuggestedType=''; NewType='-- keep current --'; Notes=''; MaxLen=$null
                }
            }
            Rebuild-Grid -Cols $script:State.ColumnInfo
            $cnt=$script:State.ColumnInfo.Count
            $script:btnAnalyze.Enabled=($cnt -gt 0)
            $script:btnScript.Enabled=($cnt -gt 0)
            $script:btnConfirm.Enabled=($cnt -gt 0)
            Write-Log "Loaded $cnt column(s)." 'SUCCESS'
            Set-Status "Loaded $cnt columns. Click 'Analyze Types' to get suggestions."
        } `
        -OnError { param($err); Write-Log "Failed to load columns: $err" 'ERROR'; Show-ErrorMsg "Failed to load columns: $err" }
}

function Wire-Events {

    # --- LOGIN ---
    # Invoke-AzureLogin is a named function at script scope (defined above
    # Wire-Events).  The button just delegates to it.
    # $Host inside a named function always resolves correctly; inside an
    # inline Add_Click scriptblock it can bind to the wrong host reference
    # and break CreateRunspace($Host).
    $script:btnLogin.Add_Click({ Invoke-AzureLogin })

    # --- SUBSCRIPTION CHANGED ---
    $script:cbSub.Add_SelectedIndexChanged({
        if ($script:State.SuppressEvents -or $script:State.Loading) { return }
        $name = $script:cbSub.SelectedItem; if (-not $name) { return }
        $sub  = $script:State.Subscriptions | Where-Object Name -eq $name | Select-Object -First 1
        if (-not $sub) { return }
        $script:State.Subscription = $sub
        Invoke-LoadServers -SubId $sub.Id -SubName $sub.Name
    })

    # --- SERVER CHANGED ---
    $script:cbServer.Add_SelectedIndexChanged({
        if ($script:State.SuppressEvents -or $script:State.Loading) { return }
        $name = $script:cbServer.SelectedItem; if (-not $name) { return }
        $srv  = $script:State.Servers | Where-Object ServerName -eq $name | Select-Object -First 1
        if (-not $srv) { return }
        $script:State.Server = $srv
        Write-Log "Server: $($srv.FullyQualifiedDomainName)" 'INFO'
        Invoke-LoadDatabases -Server $srv
    })

    # --- DATABASE CHANGED ---
    $script:cbDB.Add_SelectedIndexChanged({
        if ($script:State.SuppressEvents -or $script:State.Loading) { return }
        $name = $script:cbDB.SelectedItem; if (-not $name) { return }
        $db   = $script:State.Databases | Where-Object DatabaseName -eq $name | Select-Object -First 1
        if (-not $db) { return }
        $script:State.Database = $db
        Write-Log "Database: $($db.DatabaseName)" 'INFO'
        Invoke-LoadTables -Server $script:State.Server -Database $db
    })

    # --- LOAD COLUMNS (button) ---
    $script:btnLoad.Add_Click({ Invoke-LoadColumns })

    # --- ANALYZE (synchronous -- pumps DoEvents between columns so UI stays live) ---
    $script:btnAnalyze.Add_Click({
        if ($script:State.ColumnInfo.Count -eq 0) { return }
        if ($script:State.Loading) { return }

        $conn  = Get-ConnStr -Server $script:State.Server -Database $script:State.Database
        $token = Get-SqlAccessToken
        $script:State.Token = $token
        $tbl   = $script:State.TableRef

        # @() matters: a single hashtable's .Count is its number of keys
        $targets = @($script:State.ColumnInfo | Where-Object {
            $_.CurrentType -in @('nvarchar(max)','varchar(max)','text','ntext')
        })

        if ($targets.Count -eq 0) {
            Show-InfoMsg 'No nvarchar(max), varchar(max), text, or ntext columns found to analyze.'
            return
        }

        Set-LoadingState $true "Analyzing $($targets.Count) column(s)..."
        Write-Log "Analyzing $($targets.Count) candidate column(s)..." 'INFO'

        $done = 0
        foreach ($col in $targets) {
            $done++
            Set-Status "Analyzing column $done of $($targets.Count): [$($col.ColumnName)]..."
            [System.Windows.Forms.Application]::DoEvents()

            $res = Get-SuggestedType `
                -ConnStr $conn -Token $token `
                -SchemaName $tbl.Schema -TableName $tbl.Table `
                -ColName $col.ColumnName -CurrentType $col.CurrentType

            $col.SuggestedType = $res.Suggestion
            $col.Notes         = $res.Notes
            $col.MaxLen        = $res.MaxLen
            if ($res.Suggestion -ne $col.CurrentType) { $col.NewType = $res.Suggestion }
        }

        Rebuild-Grid -Cols $script:State.ColumnInfo
        Set-LoadingState $false
        Write-Log 'Analysis complete. Yellow = pending change | Grey = suggestion available.' 'SUCCESS'
        Set-Status "Analysis complete -- review 'New Type', then click Apply Changes."
    })

    # --- GRID: commit edits immediately so CellValueChanged fires ---
    $script:dgvCols.Add_CurrentCellDirtyStateChanged({
        if ($script:dgvCols.IsCurrentCellDirty) {
            $script:dgvCols.CommitEdit([System.Windows.Forms.DataGridViewDataErrorContexts]::Commit)
        }
    })

    # --- NEW TYPE SELECTED ---
    $script:dgvCols.Add_CellValueChanged({
        param($sender,$e)
        if ($script:State.SuppressEvents) { return }
        if ($e.RowIndex -lt 0) { return }
        if ($e.ColumnIndex -ne $script:dgvCols.Columns['NewType'].Index) { return }

        $row     = $script:dgvCols.Rows[$e.RowIndex]
        $selType = $row.Cells['NewType'].Value

        if ($selType -eq 'CUSTOM...') {
            $seed   = $row.Cells['CurrentType'].Value
            $custom = Show-CustomTypeDialog -Seed $seed
            $script:State.SuppressEvents = $true
            if ($custom) {
                Ensure-ComboItem -Value $custom
                $row.Cells['NewType'].Value = $custom; $selType = $custom
            } else {
                $row.Cells['NewType'].Value = '-- keep current --'; $selType = '-- keep current --'
            }
            $script:State.SuppressEvents = $false
        }

        $baseTypes = @('nvarchar','varchar','char','nchar','varbinary','binary',
                       'decimal','numeric','datetime2','time','datetimeoffset')
        if ($selType -and $selType -in $baseTypes) {
            $resolved = Show-PrecisionDialog -BaseType $selType -CurrentValue $row.Cells['CurrentType'].Value
            $script:State.SuppressEvents = $true
            if ($resolved) {
                Ensure-ComboItem -Value $resolved
                $row.Cells['NewType'].Value = $resolved; $selType = $resolved
            } else {
                $row.Cells['NewType'].Value = '-- keep current --'; $selType = '-- keep current --'
            }
            $script:State.SuppressEvents = $false
        }

        $curType = $row.Cells['CurrentType'].Value
        if ($selType -and $selType -ne '-- keep current --' -and
            -not $selType.StartsWith('---') -and $selType -ne $curType) {
            $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(255,255,210)
        } else {
            $row.DefaultCellStyle.BackColor = [System.Drawing.Color]::White
        }

        if ($e.RowIndex -lt $script:State.ColumnInfo.Count) {
            $script:State.ColumnInfo[$e.RowIndex].NewType = $selType
        }
    })

    $script:dgvCols.Add_DataError({ param($s,$e) $e.Cancel = $true })

    # --- VIEW SCRIPT ---
    $script:btnScript.Add_Click({
        $changes = @(Get-PendingChanges)
        if ($changes.Count -eq 0) { Show-InfoMsg 'No pending changes to script.'; return }

        $sn = $script:State.TableRef.Schema
        $tn = $script:State.TableRef.Table
        $lines = @(
            "-- $($script:TITLE)",
            "-- Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')",
            "-- Table: $(Get-QualifiedName $sn $tn)",
            '-- PREVIEW ONLY. Apply Changes also checks every row, keeps collation, drops and',
            '-- recreates dependent objects, and runs in one transaction. Do not run this by hand',
            '-- expecting the same safety.',
            ''
        )
        foreach ($c in $changes) {
            $nullStr = if ($c.IsNullable) { 'NULL' } else { 'NOT NULL' }
            $lines += "-- $($c.ColumnName): $($c.OldType) -> $($c.NewType)"
            if (Test-SqlTypeName $c.NewType) {
                $lines += "ALTER TABLE $(Get-QualifiedName $sn $tn) ALTER COLUMN $(ConvertTo-SqlName $c.ColumnName) $($c.NewType) $nullStr;"
            } else { $lines += '-- unrecognised type name; Apply Changes will refuse it' }
            $lines += ''
        }

        $dlg = New-Object System.Windows.Forms.Form
        $dlg.Text = 'Generated ALTER TABLE Script'
        $dlg.Size = New-Object System.Drawing.Size(760,520)
        $dlg.StartPosition = 'CenterParent'
        $rtbs = New-Object System.Windows.Forms.RichTextBox
        $rtbs.Dock = 'Fill'; $rtbs.ReadOnly = $true
        $rtbs.BackColor = [System.Drawing.Color]::FromArgb(22,22,22)
        $rtbs.ForeColor = [System.Drawing.Color]::FromArgb(200,230,200)
        $rtbs.Font      = New-Object System.Drawing.Font('Consolas',9)
        $rtbs.Text = $lines -join "`r`n"
        $dlg.Controls.Add($rtbs)
        [void]$dlg.ShowDialog()
    })

    # --- APPLY CHANGES ---
    $script:btnConfirm.Add_Click({
        if ($script:State.Loading -or -not $script:State.TableRef) { return }
        # Force array -- PowerShell unrolls single-element returns to scalars;
        # $scalar.Count throws under Set-StrictMode -Version 2.0.
        [array]$changes = @(Get-PendingChanges)
        if ($changes.Count -eq 0) {
            Show-InfoMsg "No changes to apply.`r`nSet a 'New Type' that differs from the current type."
            return
        }
        $invalid = @($changes | Where-Object { -not (Test-SqlTypeName $_.NewType) })
        if ($invalid.Count) {
            Show-ErrorMsg "Not a recognised SQL type: $(($invalid | ForEach-Object { $_.NewType }) -join ', ')"
            return
        }

        $sn = $script:State.TableRef.Schema
        $tn = $script:State.TableRef.Table
        try {
            $conn = Get-ConnStr -Server $script:State.Server -Database $script:State.Database
            $tok  = Get-SqlAccessToken

            [array]$risks = @(Get-ChangeRisks -Changes $changes)

            $msg = "Server: $($script:State.Server.ServerName)`r`nDatabase: $($script:State.Database.DatabaseName)`r`n`r`n"
            $msg += "You are about to alter $($changes.Count) column(s) on [$sn].[$tn]:`r`n`r`n"
            foreach ($c in $changes) { $msg += "  * $($c.ColumnName)   $($c.OldType)  ->  $($c.NewType)`r`n" }
            if ($risks.Count -gt 0) {
                $msg += "`r`nRISK WARNINGS:`r`n"
                foreach ($rk in $risks) { $msg += "  [!] $rk`r`n" }
            }
            $msg += "`r`nThe table is locked while every row is checked, backed up and altered."
            $msg += "`r`nDecimals may gain trailing zeros and GUIDs read back upper-case. Continue?"
            if (-not (Ask-YesNo -Msg $msg)) { return }

            # -- Dependency scan --------------------------------------------
            Set-Status 'Scanning for dependent objects...'
            [System.Windows.Forms.Application]::DoEvents()
            $names = @($changes | ForEach-Object { $_.ColumnName })
            $run   = { param($q) Write-Output -NoEnumerate (Invoke-SqlQuery -ConnStr $conn -Token $tok -Query $q) }
            [array]$blockers = @(Get-ColumnBlockers -Run $run -SchemaName $sn -TableName $tn -ColumnNames $names)
            if ($blockers.Count) {
                Show-ErrorMsg "This change is not supported. Nothing was changed.`r`n`r`n$($blockers -join "`r`n")"
                return
            }
            [array]$deps = @(Get-ColumnDependencies -Run $run -SchemaName $sn -TableName $tn -ColumnNames $names)

            $depAction = 'DropRecreate'
            if ($deps.Count -gt 0) {
                Write-Log "Found $($deps.Count) dependent object(s) -- showing dialog." 'WARN'
                $depAction = Show-DependencyDialog -Deps $deps
                if ($depAction -eq 'DropOnly' -and -not (Ask-YesNo -Msg "Drop Only permanently removes $($deps.Count) object(s), including any keys and constraints listed. Continue?")) {
                    $depAction = 'Cancel'
                }
                if ($depAction -notin @('DropRecreate','DropOnly')) {
                    Set-Status 'Apply Changes cancelled.'
                    return
                }
            }

            Set-LoadingState $true "Applying $($changes.Count) change(s)..."
            $bkp = Invoke-ApplyChanges -ConnStr $conn -Token $tok -SchemaName $sn -TableName $tn `
                -Changes $changes -Recreate ($depAction -eq 'DropRecreate') `
                -ExpectedDependencies @($deps | ForEach-Object { $_.Name })
            $script:State.BackupTable = $bkp
            Write-Log 'All changes applied successfully.' 'SUCCESS'
            Set-Status "Done! Backup preserved as [$sn].[$bkp]"
            Set-LoadingState $false
            Show-InfoMsg "Changes applied!`r`n`r`nBackup: [$sn].[$bkp]`r`nDrop it once you have verified the results."
            Invoke-LoadColumns
        } catch {
            Set-LoadingState $false
            Show-ErrorMsg ("Apply failed: $($_.Exception.Message)`r`n`r`nThe transaction was rolled back. " +
                "If the connection dropped during the final commit, reload the columns to see which state the table is in.")
        }
    })
}

# -------------------------------------------------------------
# ENTRY POINT
# -------------------------------------------------------------
$script:Form = New-MainForm
Wire-Events

Write-Log "$($script:TITLE) loaded." 'SUCCESS'
Write-Log 'Step 1: Click "Login to Azure" to authenticate.' 'INFO'
Write-Log 'Step 2: Pick Subscription -> Server -> Database from the dropdowns.' 'INFO'
Write-Log 'Step 3: Select a table and click Load Columns.' 'INFO'
Write-Log 'Step 4: Click Analyze Types for suggestions on nvarchar(max)/text columns.' 'INFO'
Write-Log 'Step 5: Click Apply Changes -- a backup is created automatically.' 'INFO'

[System.Windows.Forms.Application]::Run($script:Form)
