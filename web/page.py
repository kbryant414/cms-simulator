"""Browser adapter for rtr.py, reports.py and cmssqlite.py: keeps one simulation for index.html.

The page calls these functions through Pyodide. They return plain JSON text or
bytes so the JavaScript side never has to manage Python objects. Nothing here
uses browser APIs, so it can be tested in native Python as well.
"""
# Version: v04

import json
from pathlib import Path

import reports
import rtr

simulation = rtr.Simulation(42)
dataFolder = Path(__file__).parent / "data"  # the page copies the .sqlite files here in Pyodide
sqlConnection = None  # opened on the first query, after the page has loaded sqlite3

# Example queries for the SQL panel: SQLite dialect with the two-part names LocalDB's CmsSimulator also accepts
sqlExamples = [
    {"title": "Calls by server and day",
     "sql": "SELECT qryCMS.CommonName AS CMS, qryHsplit.row_date,\n"
            "    SUM(qryHsplit.acdcalls) AS Handled, SUM(qryHsplit.abncalls) AS Abandoned,\n"
            "    ROUND(100.0 * SUM(qryHsplit.acceptable) / SUM(qryHsplit.acdcalls + qryHsplit.abncalls), 1) AS [SVL %]\n"
            "FROM [CallData].[vwHsplit] qryHsplit\n"
            "    INNER JOIN [Mapping].[tblCMS] qryCMS ON qryHsplit.serverid = qryCMS.ID\n"
            "WHERE qryHsplit.row_date BETWEEN '2026-05-26' AND '2026-06-01'\n"
            "GROUP BY qryCMS.CommonName, qryHsplit.row_date\n"
            "ORDER BY qryHsplit.row_date, qryCMS.CommonName"},
    {"title": "Interval performance by LOB (vwCallData)",
     "sql": "SELECT [starttime], [LOB],\n"
            "    SUM([acdcalls]) AS Handled,\n"
            "    ROUND(100.0 * SUM([abncalls]) / SUM([acdcalls] + [abncalls]), 1) AS [AR %],\n"
            "    SUM([anstime]) / SUM([acdcalls]) AS ASA,\n"
            "    SUM([acdtime] + [acwtime] + [holdtime]) / SUM([acdcalls]) AS AHT\n"
            "FROM [Reporting].[vwCallData]\n"
            "WHERE row_date = '2026-06-01' AND [Skill VDN Type] = 'Skill' AND ServerID = 1\n"
            "GROUP BY [starttime], [LOB]\n"
            "ORDER BY [starttime], [LOB]"},
    {"title": "Post Mortem join (hsplit + library + tblCMS)",
     "sql": "SELECT [row_date], [starttime], [split], [LOB], [Sub LOB], [Division], [Eng-Spn], [VendorName],\n"
            "    [i_stafftime], [i_auxtime], [i_availtime]\n"
            "FROM [CallData].[vwHsplit] qryHsplit\n"
            "    INNER JOIN [Mapping].[tblSkillVdnLibrary] qryVDNLib\n"
            "        ON qryHsplit.split = qryVDNLib.[Skill VDN]\n"
            "            AND qryHsplit.row_date BETWEEN qryVDNLib.StartDate AND qryVDNLib.EndDate\n"
            "    INNER JOIN [Mapping].[tblCMS] qryCMS\n"
            "        ON qryVDNLib.CMS = qryCMS.CommonName\n"
            "            AND qryVDNLib.ACD = qryCMS.ACD\n"
            "            AND qryHsplit.serverid = qryCMS.ID\n"
            "WHERE row_date = '2026-06-01' AND qryCMS.CommonName = 'OS' AND [starttime] = 1000\n"
            "ORDER BY [split]"},
    {"title": "Agent day by staff group (dagent + vwEmployee)",
     "sql": "SELECT qryEmp.[Staff Group], qryEmp.[Agent Name], qryDagent.logid,\n"
            "    SUM(qryDagent.acdcalls) AS Handled,\n"
            "    SUM(qryDagent.acdtime + qryDagent.acwtime + qryDagent.holdtime) / SUM(qryDagent.acdcalls) AS AHT,\n"
            "    ROUND(100.0 * SUM(qryDagent.i_auxtime) / SUM(qryDagent.i_stafftime), 1) AS [AUX %]\n"
            "FROM [CallData].[vwDagent] qryDagent\n"
            "    INNER JOIN [Employee].[vwEmployee] qryEmp\n"
            "        ON qryDagent.logid = qryEmp.[CMSID]\n"
            "            AND qryDagent.row_date BETWEEN qryEmp.StartDate AND qryEmp.EndDate\n"
            "WHERE qryDagent.row_date = '2026-06-01' AND qryDagent.serverid = 1\n"
            "GROUP BY qryEmp.[Staff Group], qryEmp.[Agent Name], qryDagent.logid\n"
            "HAVING SUM(qryDagent.acdcalls) > 0\n"
            "ORDER BY qryEmp.[Staff Group], qryEmp.[Agent Name]"},
    {"title": "Skills held at login (haglog)",
     "sql": "SELECT qryHaglog.row_date, qryHaglog.login_est, qryHaglog.logid, qryEmp.[Agent Name],\n"
            "    qryHaglog.logonskill1, qryHaglog.sklevel1, qryHaglog.logonskill2, qryHaglog.sklevel2,\n"
            "    qryHaglog.logonskill3, qryHaglog.sklevel3, qryHaglog.logonskill4, qryHaglog.sklevel4\n"
            "FROM [CallData].[vwHaglog] qryHaglog\n"
            "    LEFT JOIN [Employee].[vwEmployee] qryEmp\n"
            "        ON qryHaglog.logid = qryEmp.[CMSID]\n"
            "            AND qryHaglog.row_date BETWEEN qryEmp.StartDate AND qryEmp.EndDate\n"
            "WHERE qryHaglog.row_date = '2026-06-01' AND qryHaglog.serverid = 1\n"
            "ORDER BY qryHaglog.login_est, qryHaglog.logid"},
    {"title": "Skill library (mapping)",
     "sql": "SELECT * FROM [Mapping].[tblSkillVdnLibrary] ORDER BY [CMS], [Skill VDN]"},
]


def clockText(seconds):
    """Seconds after midnight -> 'HH:MM:SS'."""
    return f"{seconds // 3600:02d}:{seconds % 3600 // 60:02d}:{seconds % 60:02d}"


def view():
    """Everything the page needs to draw the real-time table, as JSON text."""
    return json.dumps({
        "clock": simulation.clock,
        "clockText": clockText(simulation.clock),
        "endOfDay": simulation.clock >= rtr.dayEnd,
        "headers": list(reports.rtrHeaders),
        "rows": reports.rtrRows(simulation),
    })


def reset(seed):
    """Start a new simulation at 08:00:00."""
    global simulation
    if isinstance(seed, float) and seed.is_integer():
        seed = int(seed)  # JavaScript numbers can arrive as floats
    simulation = rtr.Simulation(seed)
    return view()


def targetSeconds(clockText):
    """Check a 'HH:MM:SS' time from the page and return seconds after midnight."""
    seconds = rtr.parseClock(clockText)
    if not rtr.dayStart <= seconds <= rtr.dayEnd:
        raise ValueError("Choose a time from 08:00:00 to 20:00:00.")
    return seconds


def advance(seconds):
    """Move the clock forward, stopping at 20:00:00 instead of failing."""
    seconds = max(0, min(int(seconds), rtr.dayEnd - simulation.clock))
    simulation.advance(seconds)
    return view()


def rtrCsvBytes():
    """RTR export for the current clock, encoded like the native export."""
    return reports.exportRtrCsv(reports.rtrRows(simulation)).encode("cp1252")


def intervalCsvBytes(isoDate):
    """Interval export for the current clock and the given YYYY-MM-DD date."""
    return reports.exportIntervalCsv(reports.intervalRows(simulation, isoDate)).encode("cp1252")


def sqlExamplesJson():
    return json.dumps(sqlExamples)


def sqlRun(sql):
    """Run one read-only query against the SQLite warehouse copy. JSON with columns and rows, or error."""
    global sqlConnection
    import cmssqlite  # imported here: in Pyodide the sqlite3 package is loaded only when the panel is used
    try:
        if sqlConnection is None:
            sqlConnection = cmssqlite.openDatabases(dataFolder)
        columns, rows, truncated = cmssqlite.runQuery(sqlConnection, str(sql))
    except (ValueError, FileNotFoundError) as error:
        return json.dumps({"error": str(error)})
    return json.dumps({"columns": columns, "rows": rows, "truncated": truncated, "limit": cmssqlite.maxRows})
