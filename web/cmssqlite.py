"""SQLite copy of the simulated CMS warehouse, for the browser demo and quick local queries.

    python web/cmssqlite.py --build [--days 14] [--agent-days 7] [--end-date 2026-06-01] [--folder web/data]

Writes one file per warehouse database, so queries use the same two-part
names as LocalDB's CmsSimulator database:

    CallData.sqlite    hsplit, hagent, dagent, haglog (tables) and their vw views
    Mapping.sqlite     tblCMS, tblSkillVdnLibrary
    Reporting.sqlite   vwCallData
    Employee.sqlite    vwEmployee

The agent tables can cover fewer (most recent) days than hsplit, to keep the
browser download small. Dates are YYYY-MM-DD text, login_est is
YYYY-MM-DD HH:MM:SS text.

SQLite does not let a view read another database, so vwCallData is a table
filled from the same join when the files are built. The SQL dialect is
SQLite's: bracketed names work, but T-SQL functions such as CONVERT,
DATEADD, FORMAT, GETDATE and TOP do not.
"""
# Version: v02

import argparse
import datetime
import sqlite3
from pathlib import Path

import cmsdata

defaultFolder = Path(__file__).resolve().parent / "data"
defaultDays = 14
defaultAgentDays = 7  # hagent is about 10 times the size of hsplit, so the browser copy keeps one week
databaseNames = ("CallData", "Mapping", "Reporting", "Employee")

# CallData tables: name -> (columns, primary key), as in windows/cmssql.py
callDataTables = {
    "hsplit": (cmsdata.hsplitColumns, ("row_date", "starttime", "acd", "split", "serverid")),
    "hagent": (cmsdata.hagentColumns, ("row_date", "starttime", "acd", "split", "logid", "serverid")),
    "dagent": (cmsdata.dagentColumns, ("row_date", "acd", "split", "logid", "serverid")),
    "haglog": (cmsdata.haglogColumns, ("row_date", "acd", "serverid", "logid", "seq_num")),
}
maxRows = 500

# Actions a demo query may perform; everything else (writes, ATTACH, PRAGMA) is refused
allowedActions = {sqlite3.SQLITE_SELECT, sqlite3.SQLITE_READ, sqlite3.SQLITE_FUNCTION}
if hasattr(sqlite3, "SQLITE_RECURSIVE"):
    allowedActions.add(sqlite3.SQLITE_RECURSIVE)

# Dates and IDs are text; everything else is INTEGER
callDataTypes = {"row_date": "TEXT", "logid": "TEXT", "login_est": "TEXT"}


def quote(name):
    return '"' + name.replace('"', '""') + '"'


def columnSql(columns, types):
    return ", ".join(f"{quote(c)} {types.get(c, 'INTEGER')}" for c in columns)


def toCell(value):
    if isinstance(value, datetime.datetime):
        return value.isoformat(sep=" ")
    return value.isoformat() if isinstance(value, datetime.date) else value


def build(folder=defaultFolder, seed=42, endDate=cmsdata.referenceDate, days=defaultDays, agentDays=defaultAgentDays,
          progress=None):
    """Write the .sqlite files. Existing files in the folder are replaced."""
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    mapping = cmsdata.loadMapping()
    endDate = cmsdata.toDate(endDate)
    tables = cmsdata.buildTables(seed, endDate, days, None, mapping, progress)
    firstAgentDay = endDate - datetime.timedelta(days=min(agentDays, days) - 1)
    paths = {name: folder / f"{name}.sqlite" for name in databaseNames}
    for path in paths.values():
        if path.exists():
            path.unlink()
    connection = sqlite3.connect(":memory:")
    for name, path in paths.items():
        connection.execute(f"ATTACH DATABASE ? AS {name}", (str(path),))

    for table, (columns, key) in callDataTables.items():
        rows = tables[table]
        if table != "hsplit":
            dateIndex = columns.index("row_date")
            rows = [r for r in rows if r[dateIndex] >= firstAgentDay]
        connection.execute(f"CREATE TABLE CallData.{table} ({columnSql(columns, callDataTypes)}, "
                           f"PRIMARY KEY ({', '.join(key)})) WITHOUT ROWID")  # rows stored once, in key order
        viewName = "vw" + table[0].upper() + table[1:]  # hsplit -> vwHsplit
        connection.execute(f"CREATE VIEW CallData.{viewName} AS SELECT * FROM {table}")
        connection.executemany(f"INSERT INTO CallData.{table} VALUES ({', '.join('?' for _ in columns)})",
                               [tuple(toCell(v) for v in row) for row in rows])

    employeeTypes = {c: "TEXT" for c in cmsdata.employeeColumns}
    connection.execute(f"CREATE TABLE Employee.vwEmployee ({columnSql(cmsdata.employeeColumns, employeeTypes)}, "
                       "PRIMARY KEY (CMSID, StartDate))")
    connection.executemany(f"INSERT INTO Employee.vwEmployee VALUES ({', '.join('?' for _ in cmsdata.employeeColumns)})",
                           [tuple(toCell(v) for v in row) for row in cmsdata.employeeRows(seed, mapping)])

    textColumns = {c: "TEXT" for c in cmsdata.libraryColumns if c not in ("Skill VDN", "ACD", "ServerID")}
    connection.execute(f"CREATE TABLE Mapping.tblCMS ({columnSql(cmsdata.cmsColumns, {'CommonName': 'TEXT', 'ServerName': 'TEXT'})})")
    connection.execute(f"CREATE TABLE Mapping.tblSkillVdnLibrary ({columnSql(cmsdata.libraryColumns, textColumns)})")
    connection.executemany("INSERT INTO Mapping.tblCMS VALUES (?, ?, ?, ?)", cmsdata.cmsRows(mapping))
    connection.executemany(f"INSERT INTO Mapping.tblSkillVdnLibrary VALUES ({', '.join('?' for _ in cmsdata.libraryColumns)})",
                           [tuple(toCell(v) for v in row) for row in cmsdata.libraryRows(mapping)])

    # vwCallData as a table: the same join and columns as the LocalDB view
    connection.execute("""CREATE TABLE Reporting.vwCallData AS
SELECT h.row_date, h.starttime, h.intrvl, h.acd AS ACD, h.serverid AS ServerID,
    lib."Skill VDN", lib."Skill VDN Type", lib.LOB, lib."Sub LOB", lib.Division, lib."Eng-Spn",
    lib.Market, lib.Company, lib.Biller, lib.Landing, lib.VendorName, lib."CMS Item Name",
    h.callsoffered, h.acdcalls, h.abncalls, h.acceptable, h.anstime, h.acdtime, h.acwtime, h.holdtime,
    h.maxocwtime, h.i_acdtime, h.i_acwtime, h.i_auxtime, h.i_availtime, h.i_stafftime
FROM CallData.hsplit h
    INNER JOIN Mapping.tblSkillVdnLibrary lib
        ON h.split = lib."Skill VDN" AND h.row_date BETWEEN lib.StartDate AND lib.EndDate
    INNER JOIN Mapping.tblCMS c
        ON lib.CMS = c.CommonName AND lib.ACD = c.ACD AND h.serverid = c.ID
ORDER BY h.row_date, h.starttime, h.serverid, h.split""")
    connection.commit()
    for name in databaseNames:
        connection.execute(f"VACUUM {name}")  # compact each file
    connection.close()
    return paths


def denyChanges(action, *args):
    return sqlite3.SQLITE_OK if action in allowedActions else sqlite3.SQLITE_DENY


def openDatabases(folder=defaultFolder):
    """Connection with the warehouse files attached read-only under their database names."""
    folder = Path(folder)
    connection = sqlite3.connect("file::memory:", uri=True)
    for name in databaseNames:
        path = (folder / f"{name}.sqlite").resolve()
        if not path.exists():
            raise FileNotFoundError(f"{path} is missing. Run: python web/cmssqlite.py --build")
        connection.execute(f"ATTACH DATABASE ? AS {name}", (path.as_uri() + "?mode=ro",))
    connection.set_authorizer(denyChanges)  # after ATTACH, so later queries cannot attach or write
    return connection


def runQuery(connection, sql, limit=maxRows):
    """Run one read-only statement. Returns (columns, rows, truncated)."""
    if not sql or not sql.strip():
        raise ValueError("Enter a query.")
    try:
        cursor = connection.execute(sql)
    except sqlite3.Warning as error:  # more than one statement
        raise ValueError(str(error)) from None
    except sqlite3.DatabaseError as error:
        message = str(error)
        if "not authorized" in message:
            message = "Only SELECT queries are allowed here (the warehouse copy is read-only)."
        raise ValueError(message) from None
    if cursor.description is None:
        raise ValueError("The statement returned no result set.")
    columns = [d[0] for d in cursor.description]
    rows = cursor.fetchmany(limit + 1)
    truncated = len(rows) > limit
    return columns, [list(r) for r in rows[:limit]], truncated


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build the SQLite copy of the simulated CMS warehouse.")
    parser.add_argument("--build", action="store_true", required=True)
    parser.add_argument("--folder", default=str(defaultFolder))
    parser.add_argument("--seed", type=int, default=42)
    parser.add_argument("--end-date", default=cmsdata.referenceDate.isoformat())
    parser.add_argument("--days", type=int, default=defaultDays)
    parser.add_argument("--agent-days", type=int, default=defaultAgentDays,
                        help="most recent days kept in hagent, dagent and haglog (default %(default)s)")
    args = parser.parse_args()
    paths = build(args.folder, args.seed, cmsdata.toDate(args.end_date), args.days, args.agent_days,
                  progress=lambda text: print(f"  {text}", flush=True))
    for path in paths.values():
        print(f"Wrote {path} ({path.stat().st_size / 1024:.0f} KB)")
