# Purpose: build 'CMS Demo.xlsx' from 'PQ - CMS Demo.txt': add every query, load the report queries to tables, refresh, save
# Version: v02
# Usage:   .\New-DemoWorkbook.ps1 [-server "(localdb)\MSSQLLocalDB"] [-database CmsDemo] [-noRefresh]
# Needs Excel. Refreshing through COM cannot show Excel's credential dialog, so for a server that needs a
# user name and password (Azure), refresh once in Excel itself first; Excel keeps the credentials for this
# Windows user, and later builds run without prompts.
param(
    [string]$queryFile = (Join-Path $PSScriptRoot 'PQ - CMS Demo.txt'),
    [string]$outFile = (Join-Path $PSScriptRoot 'CMS Demo.xlsx'),
    [string]$server,
    [string]$database,
    [switch]$noRefresh
)
$ErrorActionPreference = 'Stop'

# Report queries loaded to sheets (query -> sheet name); every other query is connection only
$loaded = [ordered]@{
    'qryIntervalPerformance' = 'Interval Performance'
    'qryAgentDaily'          = 'Agent Daily'
    'qryLoginSkills'         = 'Login Skills'
}
$aboutLines = @(
    'CMS simulator - Power Query demo',
    '',
    'Fictional data from the CMS simulator (https://github.com/kbryant414/cms-simulator). No real CMS data is involved.',
    'Each sheet is a Power Query query against the simulated warehouse: native T-SQL for the totals, then merges,',
    'unpivots and calculated columns in Power Query. Open Data > Queries & Connections to see the steps.',
    '',
    'To refresh:',
    '1. Data > Get Data > Launch Power Query Editor. Set the parameters qryServerName and qryDatabaseName',
    '   to the server and database you were given.',
    '2. Close & Load, then Data > Refresh All.',
    '3. When asked for credentials, choose Database and enter the user name and password you were given.',
    '   If the login is refused, set "Select which level to apply these settings to" to the entry ending in the',
    '   database name (server;database): the demo login exists only inside that database.',
    '4. Approve each native database query (Run) the first time.',
    '',
    'Sheets:',
    'Interval Performance - offered, handled, AR %, SVL %, ASA, AHT and occupancy by interval, CMS and LOB (latest completed day).',
    'Agent Daily - per-agent results merged with the employee roster (latest completed day).',
    'Login Skills - the skills each agent held at login, from haglog skill/level column pairs (latest day).'
)

if (-not (Test-Path -LiteralPath $queryFile)) { throw "Query file not found: $queryFile" }
$text = [System.IO.File]::ReadAllText($queryFile)
$queries = [ordered]@{}
$parts = [regex]::Split($text, "(?m)^' === (\w+) ===\r?$")
for ($i = 1; $i -lt $parts.Count; $i += 2) { $queries[$parts[$i]] = $parts[$i + 1].Trim() }

# Optional parameter overrides; the value replaces the text literal in front of 'meta'
function Set-ParameterValue([string]$formula, [string]$value) {
    $escaped = $value.Replace('"', '""')
    $evaluator = [System.Text.RegularExpressions.MatchEvaluator] { param($m) '"' + $escaped + '"' }
    return [regex]::Replace($formula, '(?m)^"[^"\r\n]*"(?= meta )', $evaluator)
}
if ($server) { $queries['qryServerName'] = Set-ParameterValue $queries['qryServerName'] $server }
if ($database) { $queries['qryDatabaseName'] = Set-ParameterValue $queries['qryDatabaseName'] $database }
foreach ($name in $loaded.Keys) { if (-not $queries.Contains($name)) { throw "Query $name is missing from $queryFile" } }

$excel = New-Object -ComObject Excel.Application
$workbook = $null
try {
    $excel.DisplayAlerts = $false
    $excel.Visible = -not $noRefresh  # credential and native query prompts need a visible window
    $workbook = $excel.Workbooks.Add()
    foreach ($name in $queries.Keys) { [void]$workbook.Queries.Add($name, $queries[$name]) }
    Write-Host "Added $($queries.Count) queries"

    $about = $workbook.Worksheets.Item(1)
    $about.Name = 'About'
    for ($i = 0; $i -lt $aboutLines.Count; $i++) { $about.Cells.Item($i + 1, 1).Value2 = $aboutLines[$i] }
    $about.Cells.Item(1, 1).Font.Bold = $true
    $about.Cells.Item(1, 1).Font.Size = 14

    foreach ($name in $loaded.Keys) {
        $sheet = $workbook.Worksheets.Add([Type]::Missing, $workbook.Worksheets.Item($workbook.Worksheets.Count))
        $sheet.Name = $loaded[$name]
        $source = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=$name;Extended Properties=`"`""
        $table = $sheet.ListObjects.Add(0, $source, [Type]::Missing, 1, $sheet.Range('A1'))  # 0 = external source, 1 = has headers
        $table.Name = 'tbl' + $name.Substring(3)
        $queryTable = $table.QueryTable
        $queryTable.CommandType = 2  # SQL against the query
        $queryTable.CommandText = "SELECT * FROM [$name]"
        $queryTable.BackgroundQuery = $false
        $queryTable.WorkbookConnection.Name = "Query - $name"
        if (-not $noRefresh) {
            try { [void]$queryTable.Refresh($false) }
            catch {
                # Refreshing through COM never shows Excel's credential dialog; it fails instead
                throw ("Refreshing $name failed: $($_.Exception.Message)`n" +
                    'If Excel has no credentials for this server yet, open the workbook in Excel once, refresh, ' +
                    'and enter them there (they are saved in your Excel settings); then run this script again. ' +
                    'Or build with -noRefresh.')
            }
            # Power Query types do not carry number formats into Excel, so format ratio columns here
            foreach ($column in $table.ListColumns) {
                if ($column.Name.EndsWith('%')) { $column.DataBodyRange.NumberFormat = '0.0%' }
            }
            $sheet.Columns.AutoFit() | Out-Null
            Write-Host "Loaded $name ($($table.ListRows.Count) rows)"
        }
    }
    $about.Activate()
    if (Test-Path -LiteralPath $outFile) { Remove-Item -LiteralPath $outFile }
    $workbook.SaveAs($outFile, 51)  # 51 = .xlsx
    Write-Host "Saved $outFile"
}
finally {
    if ($workbook) { $workbook.Close($false) }
    $excel.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel)
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
