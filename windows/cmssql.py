"""Build the simulated CMS warehouse in SQL Server LocalDB (Windows, needs pyodbc and ODBC Driver 18).

    python windows/cmssql.py --build [--days 45] [--end-date 2026-06-01] [--through 10:15:00] [--seed 42]
    python windows/cmssql.py --status
    python windows/cmssql.py --drop

Creates the databases, schemas and objects the project's queries use, so they
run with only the server name changed to (localdb)\\MSSQLLocalDB:

    [CallData].[CMS].[hsplit]                 CMS hsplit rows (table)
    [CallData].[CMS].[vwHsplit]               view over hsplit
    [CallData].[CMS].[hagent], [vwHagent]     interval rows per agent and skill
    [CallData].[CMS].[dagent], [vwDagent]     daily rows per agent and skill (completed days)
    [CallData].[CMS].[haglog], [vwHaglog]     one row per agent login, with the skills held at login
    [Mapping].[MAP].[tblCMS]                  CMS servers (ID, ACD, CommonName)
    [Mapping].[MAP].[tblSkillVdnLibrary]      split -> LOB, Sub LOB, ... with StartDate/EndDate
    [Reporting].[RPT].[vwCallData]            hsplit joined to the mapping, as the warehouse view
    [Employee].[EMP].[vwEmployee]             fictional roster (CMSID = logid, StartDate/EndDate)

Another database, CmsSimulator, holds synonyms so two-part names also work
when connected to it: [CallData].[vwHsplit], [Mapping].[tblSkillVdnLibrary],
[Reporting].[vwCallData], [Employee].[vwEmployee] and so on (the form a SQLite
copy can use too).

Database files go in %LOCALAPPDATA%\\CmsSimulator\\db by default (--data-folder
changes it); dropping a database deletes its files. Every database gets a
marker property, and --build and --drop only ever drop databases that carry it.
"""
# Version: v02

import sys

sys.dont_write_bytecode = True

import argparse  # noqa: E402
import datetime  # noqa: E402
import os  # noqa: E402
import time  # noqa: E402
from pathlib import Path  # noqa: E402

windowsFolder = Path(__file__).resolve().parent
simulatorFolder = windowsFolder.parent
sys.path.insert(0, str(simulatorFolder / "web"))

import cmsdata  # noqa: E402

# SQL Server cannot keep database files on a volume whose physical sector size is
# above 4096 bytes (some NVMe drives report 32768), so the files live under the
# user's local app data by default instead of in the project folder
defaultDatabaseFolder = Path(os.environ.get("LOCALAPPDATA", str(Path.home()))) / "CmsSimulator" / "db"
defaultServer = r"(localdb)\MSSQLLocalDB"
driverName = "ODBC Driver 18 for SQL Server"
markerName = "FakeCmsSimulator"
databaseRoles = ("CallData", "Mapping", "Reporting", "Employee", "CmsSimulator")

# Column types; anything not listed is int (items are whole numbers of calls or seconds)
columnTypes = {"row_date": "date", "starttime": "smallint", "intrvl": "smallint", "acd": "smallint",
               "split": "int", "serverid": "smallint", "logid": "varchar(16)", "seq_num": "smallint",
               "login": "int", "login_utc": "int", "login_est": "datetime"}
columnTypes.update({f"sklevel{n}": "smallint" for n in range(1, cmsdata.maxLogonSkills + 1)})
employeeDateColumns = ("HireDate", "StartDate", "EndDate")

# CallData tables: name -> (columns, primary key)
callDataTables = {
    "hsplit": (cmsdata.hsplitColumns, ("row_date", "starttime", "acd", "split", "serverid")),
    "hagent": (cmsdata.hagentColumns, ("row_date", "starttime", "acd", "split", "logid", "serverid")),
    "dagent": (cmsdata.dagentColumns, ("row_date", "acd", "split", "logid", "serverid")),
    "haglog": (cmsdata.haglogColumns, ("row_date", "acd", "serverid", "logid", "seq_num")),
}


def connect(server, database="master"):
    import pyodbc
    if driverName not in pyodbc.drivers():
        raise SystemExit(f"{driverName} is not installed.")
    text = (f"Driver={{{driverName}}};Server={server};Database={database};"
            "Trusted_Connection=yes;TrustServerCertificate=yes;Connection Timeout=60")
    return pyodbc.connect(text, autocommit=True)


def quote(name):
    return "[" + name.replace("]", "]]") + "]"


def names(prefix):
    return {role: prefix + role for role in databaseRoles}


def isOurs(cursor, database):
    cursor.execute("SELECT DB_ID(?)", database)
    if cursor.fetchone()[0] is None:
        return None  # does not exist
    cursor.execute(f"SELECT CAST(value AS nvarchar(200)) FROM {quote(database)}.sys.extended_properties "
                   "WHERE class = 0 AND name = ?", markerName)
    return cursor.fetchone() is not None


def dropDatabases(cursor, prefix):
    for database in names(prefix).values():
        state = isOurs(cursor, database)
        if state is None:
            continue
        if not state:
            raise SystemExit(f"Database {database} exists but was not created by this script. Not dropping it.")
        cursor.execute(f"ALTER DATABASE {quote(database)} SET SINGLE_USER WITH ROLLBACK IMMEDIATE")
        cursor.execute(f"DROP DATABASE {quote(database)}")
        print(f"Dropped {database}")


def createDatabase(cursor, database, databaseFolder):
    databaseFolder.mkdir(parents=True, exist_ok=True)
    data = databaseFolder / f"{database}.mdf"
    log = databaseFolder / f"{database}_log.ldf"
    for leftover in (data, log):
        if leftover.exists():
            leftover.unlink()  # files from a database that no longer exists
    cursor.execute(f"CREATE DATABASE {quote(database)} ON (NAME = N'{database}', FILENAME = N'{data}') "
                   f"LOG ON (NAME = N'{database}_log', FILENAME = N'{log}')")
    cursor.execute(f"EXEC {quote(database)}.sys.sp_addextendedproperty @name = N'{markerName}', "
                   f"@value = N'Simulated CMS warehouse; safe to drop with windows/cmssql.py --drop'")


def run(cursor, database, sql):
    cursor.execute(f"USE {quote(database)}")
    cursor.execute(sql)


def createObjects(cursor, db):
    run(cursor, db["CallData"], "CREATE SCHEMA CMS")
    for table, (columns, key) in callDataTables.items():
        columnSql = ",\n    ".join(f"{quote(c)} {columnTypes.get(c, 'int')} NOT NULL" for c in columns)
        run(cursor, db["CallData"], f"""CREATE TABLE CMS.{table} (
    {columnSql},
    CONSTRAINT PK_{table} PRIMARY KEY ({', '.join(key)}))""")
        viewName = "vw" + table[0].upper() + table[1:]  # hsplit -> vwHsplit
        run(cursor, db["CallData"], f"CREATE VIEW CMS.{viewName} AS SELECT " + ", ".join(quote(c) for c in columns)
            + f" FROM CMS.{table}")

    # Roster: a table behind the view, as the warehouse exposes only the view
    employeeSql = ",\n    ".join(
        f"{quote(c)} {'date' if c in employeeDateColumns else 'varchar(100)'} NOT NULL" for c in cmsdata.employeeColumns)
    run(cursor, db["Employee"], "CREATE SCHEMA EMP")
    run(cursor, db["Employee"], f"""CREATE TABLE EMP.tblEmployee (
    {employeeSql},
    CONSTRAINT PK_tblEmployee PRIMARY KEY (CMSID, StartDate))""")
    run(cursor, db["Employee"], "CREATE VIEW EMP.vwEmployee AS SELECT "
        + ", ".join(quote(c) for c in cmsdata.employeeColumns) + " FROM EMP.tblEmployee")

    run(cursor, db["Mapping"], "CREATE SCHEMA MAP")
    run(cursor, db["Mapping"], """CREATE TABLE MAP.tblCMS (
    ID smallint NOT NULL PRIMARY KEY, ACD smallint NOT NULL, CommonName varchar(20) NOT NULL, ServerName varchar(100) NOT NULL)""")
    run(cursor, db["Mapping"], """CREATE TABLE MAP.tblSkillVdnLibrary (
    [Skill VDN] int NOT NULL, [Skill VDN Type] varchar(10) NOT NULL, [LOB] varchar(50) NOT NULL,
    [Sub LOB] varchar(50) NOT NULL, [Division] varchar(50) NOT NULL, [Eng-Spn] varchar(20) NOT NULL,
    [Market] varchar(50) NOT NULL, [Company] varchar(50) NOT NULL, [Biller] varchar(50) NOT NULL,
    [Landing] varchar(20) NOT NULL, [VendorName] varchar(50) NOT NULL, [CMS Item Name] varchar(50) NOT NULL,
    [CMS] varchar(20) NOT NULL, [ACD] smallint NOT NULL, [ServerID] smallint NOT NULL,
    [StartDate] date NOT NULL, [EndDate] date NOT NULL)""")

    # The warehouse view: hsplit rows with the mapping columns, joined the way the
    # project's queries join them (split + date range, then CMS name + ACD + server ID)
    run(cursor, db["Reporting"], "CREATE SCHEMA RPT")
    run(cursor, db["Reporting"], f"""CREATE VIEW RPT.vwCallData AS
SELECT h.row_date, h.starttime, h.intrvl, h.acd AS ACD, h.serverid AS ServerID,
    lib.[Skill VDN], lib.[Skill VDN Type], lib.[LOB], lib.[Sub LOB], lib.[Division], lib.[Eng-Spn],
    lib.[Market], lib.[Company], lib.[Biller], lib.[Landing], lib.[VendorName], lib.[CMS Item Name],
    h.callsoffered, h.acdcalls, h.abncalls, h.acceptable, h.anstime, h.acdtime, h.acwtime, h.holdtime,
    h.maxocwtime, h.i_acdtime, h.i_acwtime, h.i_auxtime, h.i_availtime, h.i_stafftime
FROM {quote(db['CallData'])}.CMS.hsplit h
    INNER JOIN {quote(db['Mapping'])}.MAP.tblSkillVdnLibrary lib
        ON h.split = lib.[Skill VDN] AND h.row_date BETWEEN lib.StartDate AND lib.EndDate
    INNER JOIN {quote(db['Mapping'])}.MAP.tblCMS c
        ON lib.CMS = c.CommonName AND lib.ACD = c.ACD AND h.serverid = c.ID""")

    # Two-part names through synonyms in CmsSimulator: [CallData].[vwHsplit] and so on
    synonyms = {"CallData": tuple((name, "CMS") for table in callDataTables
                                  for name in (table, "vw" + table[0].upper() + table[1:])),
                "Mapping": (("tblCMS", "MAP"), ("tblSkillVdnLibrary", "MAP")),
                "Reporting": (("vwCallData", "RPT"),),
                "Employee": (("vwEmployee", "EMP"),)}
    for role, objects in synonyms.items():
        run(cursor, db["CmsSimulator"], f"CREATE SCHEMA {quote(role)}")
        for objectName, schema in objects:
            run(cursor, db["CmsSimulator"],
                f"CREATE SYNONYM {quote(role)}.{quote(objectName)} FOR {quote(db[role])}.{schema}.{quote(objectName)}")


def insertRows(connection, database, table, columns, rows, chunk=5000):
    cursor = connection.cursor()
    cursor.execute(f"USE {quote(database)}")
    cursor.fast_executemany = True
    sql = f"INSERT INTO {table} ({', '.join(quote(c) for c in columns)}) VALUES ({', '.join('?' for _ in columns)})"
    for start in range(0, len(rows), chunk):
        cursor.executemany(sql, rows[start:start + chunk])
    cursor.close()


def build(server, prefix, seed, endDate, days, throughClock, databaseFolder=defaultDatabaseFolder):
    started = time.perf_counter()
    db = names(prefix)
    mapping = cmsdata.loadMapping()
    print(f"Simulating {days} day(s) ending {endDate}{f' (last day through {throughClock})' if throughClock else ''}, "
          f"seed {seed}, {len(mapping['servers'])} servers")
    tables = cmsdata.buildTables(seed, endDate, days, throughClock, mapping,
                                 progress=lambda text: print(f"  {text}", flush=True))
    connection = connect(server)
    cursor = connection.cursor()
    dropDatabases(cursor, prefix)
    for database in db.values():
        createDatabase(cursor, database, Path(databaseFolder))
    createObjects(cursor, db)
    insertRows(connection, db["Mapping"], "MAP.tblCMS", cmsdata.cmsColumns, cmsdata.cmsRows(mapping))
    insertRows(connection, db["Mapping"], "MAP.tblSkillVdnLibrary", cmsdata.libraryColumns, cmsdata.libraryRows(mapping))
    insertRows(connection, db["Employee"], "EMP.tblEmployee", cmsdata.employeeColumns,
               cmsdata.employeeRows(seed, mapping))
    for table, (columns, _) in callDataTables.items():
        insertRows(connection, db["CallData"], f"CMS.{table}", columns, tables[table])
    cursor.execute(f"SELECT COUNT(*), MIN(row_date), MAX(row_date) FROM {quote(db['Reporting'])}.RPT.vwCallData")
    count, first, last = cursor.fetchone()
    connection.close()
    counts = ", ".join(f"{len(tables[t])} {t}" for t in callDataTables)
    print(f"Loaded {counts} rows; vwCallData returns {count} rows from {first} to {last} "
          f"({time.perf_counter() - started:.0f} s).")
    print(f"Connect with Server={server} (three-part names), or Database={db['CmsSimulator']} for two-part names.")


def status(server, prefix):
    connection = connect(server)
    cursor = connection.cursor()
    for role, database in names(prefix).items():
        state = isOurs(cursor, database)
        text = {None: "missing", True: "simulated", False: "EXISTS but not created by this script"}[state]
        print(f"{database}: {text}")
    db = names(prefix)
    if isOurs(cursor, db["CallData"]):
        for table in callDataTables:
            cursor.execute(f"SELECT COUNT(*), MIN(row_date), MAX(row_date) FROM {quote(db['CallData'])}.CMS.{table}")
            count, first, last = cursor.fetchone()
            print(f"{table} rows: {count} ({first} to {last})")
    connection.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build the simulated CMS warehouse in SQL Server LocalDB.")
    action = parser.add_mutually_exclusive_group(required=True)
    action.add_argument("--build", action="store_true")
    action.add_argument("--status", action="store_true")
    action.add_argument("--drop", action="store_true")
    parser.add_argument("--server", default=defaultServer)
    parser.add_argument("--prefix", default="", help="database name prefix, for example Test_ (queries must use it too)")
    parser.add_argument("--data-folder", default=str(defaultDatabaseFolder),
                        help="where the database files go (default %(default)s); must be on a volume SQL Server supports")
    parser.add_argument("--seed", type=int, default=42)
    parser.add_argument("--end-date", default=None, help="last day, YYYY-MM-DD (default today)")
    parser.add_argument("--days", type=int, default=45)
    parser.add_argument("--through", default=None,
                        help="last day runs to this HH:MM:SS (default: the current time when the last day is today)")
    args = parser.parse_args()
    if args.build:
        today = datetime.date.today()
        endDate = cmsdata.toDate(args.end_date) if args.end_date else today
        through = args.through
        if through is None and endDate == today:
            now = datetime.datetime.now()
            seconds = min(max(now.hour * 3600 + now.minute * 60 + now.second, 8 * 3600), 20 * 3600)
            through = f"{seconds // 3600:02d}:{seconds % 3600 // 60:02d}:{seconds % 60:02d}"
        build(args.server, args.prefix, args.seed, endDate, args.days, through, args.data_folder)
    elif args.status:
        status(args.server, args.prefix)
    else:
        connection = connect(args.server)
        dropDatabases(connection.cursor(), args.prefix)
        connection.close()
