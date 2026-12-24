"""Build the simulated CMS warehouse in SQL Server (Windows, needs pyodbc and ODBC Driver 18).

    python windows/cmssql.py --build [--days 45] [--end-date 2026-06-01] [--through 10:15:00] [--seed 42]
    python windows/cmssql.py --status
    python windows/cmssql.py --drop

Two layouts:

Several databases (default, LocalDB). Creates the databases, schemas and objects
the project's queries use, so they run with only the server name changed to
(localdb)\\MSSQLLocalDB:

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

One database (--database NAME, for Azure SQL Database, which cannot query
across databases). The same objects go into schemas named after the
warehouse databases, so the same two-part names work directly:
[CallData].[vwHsplit], [Mapping].[tblCMS], [Reporting].[vwCallData],
[Employee].[vwEmployee]. On LocalDB the database is created if missing; on any
other server it must already exist (the script never creates a database there,
because on Azure that could create a paid one).

    python windows/cmssql.py --build --database CmsDemo
    python windows/cmssql.py --build --server tcp:NAME.database.windows.net,1433 --database DB --auth entra --user you@example.com
    python windows/cmssql.py --add-user employerA ...      (prompts for the password)
    python windows/cmssql.py --remove-user employerA ...
    python windows/cmssql.py --list-users ...

Demo users are contained database users (no server login) in the role
demoReader, which may only SELECT from the four schemas. Passwords are typed
at a prompt and never written to a file.

Safety: multi-database files go in %LOCALAPPDATA%\\CmsSimulator\\db by default
(--data-folder changes it); dropping a database deletes its files. Every
database this script builds carries a marker property, and the script only
drops or rebuilds databases (or, in one-database mode, schemas) that carry it.
An existing database without the marker is used only if it is empty.
"""
# Version: v03

import sys

sys.dont_write_bytecode = True

import argparse  # noqa: E402
import datetime  # noqa: E402
import getpass  # noqa: E402
import os  # noqa: E402
import re  # noqa: E402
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
warehouseRoles = ("CallData", "Mapping", "Reporting", "Employee")  # one schema each in one-database mode
multiSchemas = {"CallData": "CMS", "Mapping": "MAP", "Reporting": "RPT", "Employee": "EMP"}
readerRole = "demoReader"
firewallPrefix = "demo-"
userNamePattern = re.compile(r"^[A-Za-z][A-Za-z0-9_]{2,63}$")
# Worth retrying: Azure database resuming or busy (40613, 40197, 40501), or a login that timed out (HYT00, 258)
unavailableCodes = ("40613", "40197", "40501", "HYT00", "(258)")
loginTimeoutSeconds = 60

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


def isLocalDb(server):
    return server.lower().startswith("(localdb)")


def connectionText(server, database, auth, user=None, password=None):
    # No timeout keyword here: ODBC has none ("Connection Timeout" is ADO.NET); connect() sets the login timeout
    parts = [f"Driver={{{driverName}}}", f"Server={server}", f"Database={database}"]
    if auth == "windows":
        parts.append("Trusted_Connection=yes")
    elif auth == "entra":
        parts.append("Authentication=ActiveDirectoryInteractive")  # browser sign-in; nothing stored
        if user:
            parts.append(f"UID={user}")
    elif auth == "sql":
        parts += [f"UID={user}", "PWD={" + password.replace("}", "}}") + "}"]
    else:
        raise ValueError(f"Unknown sign-in type {auth}.")
    # LocalDB has a self-signed certificate; other servers (Azure) must present a trusted one
    parts.append("TrustServerCertificate=yes" if isLocalDb(server) else "Encrypt=yes;TrustServerCertificate=no")
    return ";".join(parts)


def connect(server, database="master", auth="windows", user=None, password=None, attempts=4):
    import pyodbc
    if driverName not in pyodbc.drivers():
        raise SystemExit(f"{driverName} is not installed.")
    if auth == "sql" and (not user or password is None):
        raise SystemExit("SQL sign-in needs --user; the password is asked for at a prompt.")
    text = connectionText(server, database, auth, user, password)
    for attempt in range(1, attempts + 1):
        try:
            return pyodbc.connect(text, autocommit=True, timeout=loginTimeoutSeconds)
        except pyodbc.Error as error:
            # A paused serverless database refuses or delays the first connections while it resumes
            if attempt == attempts or not any(code in str(error) for code in unavailableCodes):
                raise
            print(f"Database not available yet (resuming?); retrying in 20 s ({attempt}/{attempts - 1})", flush=True)
            time.sleep(20)


def quote(name):
    return "[" + name.replace("]", "]]") + "]"


def names(prefix):
    return {role: prefix + role for role in databaseRoles}


class Layout:
    """Where each warehouse object lives.

    Multi-database: database per role (CallData, Mapping, ...), schemas CMS, MAP,
    RPT, EMP, objects referenced with three-part names. One database: schema per
    role in the connected database, objects referenced with two-part names.
    """

    def __init__(self, prefix="", database=None):
        self.single = database is not None
        self.database = database
        self.db = names(prefix)

    def schema(self, role):
        return role if self.single else multiSchemas[role]

    def databaseFor(self, role):
        return None if self.single else self.db[role]  # None: the connected database

    def name(self, role, objectName):
        twoPart = f"{quote(self.schema(role))}.{quote(objectName)}"
        return twoPart if self.single else f"{quote(self.db[role])}.{twoPart}"


def isOurs(cursor, database):
    cursor.execute("SELECT DB_ID(?)", database)
    if cursor.fetchone()[0] is None:
        return None  # does not exist
    cursor.execute(f"SELECT CAST(value AS nvarchar(200)) FROM {quote(database)}.sys.extended_properties "
                   "WHERE class = 0 AND name = ?", markerName)
    return cursor.fetchone() is not None


def markerValue(cursor):
    """The connected database's marker text, or None."""
    cursor.execute("SELECT CAST(value AS nvarchar(200)) FROM sys.extended_properties WHERE class = 0 AND name = ?",
                   markerName)
    row = cursor.fetchone()
    return row[0] if row else None


def hasUserObjects(cursor):
    cursor.execute("SELECT COUNT(*) FROM sys.objects WHERE is_ms_shipped = 0 AND type IN "
                   "('U', 'V', 'SN', 'P', 'FN', 'IF', 'TF', 'TR')")
    return cursor.fetchone()[0] > 0


def addMarker(cursor, text, database=None):
    target = f"{quote(database)}.sys.sp_addextendedproperty" if database else "sys.sp_addextendedproperty"
    cursor.execute(f"EXEC {target} @name = ?, @value = ?", markerName, text)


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


def createDatabase(cursor, database, databaseFolder, markerText):
    databaseFolder.mkdir(parents=True, exist_ok=True)
    data = databaseFolder / f"{database}.mdf"
    log = databaseFolder / f"{database}_log.ldf"
    for leftover in (data, log):
        if leftover.exists():
            leftover.unlink()  # files from a database that no longer exists
    cursor.execute(f"CREATE DATABASE {quote(database)} ON (NAME = N'{database}', FILENAME = N'{data}') "
                   f"LOG ON (NAME = N'{database}_log', FILENAME = N'{log}')")
    addMarker(cursor, markerText, database)


def run(cursor, database, sql):
    if database:
        cursor.execute(f"USE {quote(database)}")
    cursor.execute(sql)


def dropSchemas(cursor):
    """One-database mode: remove the warehouse schemas and everything in them (views first)."""
    for role in warehouseRoles:
        cursor.execute("SELECT o.name, o.type FROM sys.objects o WHERE o.schema_id = SCHEMA_ID(?) "
                       "AND o.parent_object_id = 0", role)
        objects = cursor.fetchall()
        for kind, statement in (("V", "VIEW"), ("SN", "SYNONYM"), ("U", "TABLE")):
            for objectName, objectType in objects:
                if objectType.strip() == kind:
                    cursor.execute(f"DROP {statement} {quote(role)}.{quote(objectName)}")
        cursor.execute("SELECT SCHEMA_ID(?)", role)
        if cursor.fetchone()[0] is not None:
            cursor.execute(f"DROP SCHEMA {quote(role)}")


def createObjects(cursor, layout):
    callData = layout.databaseFor("CallData")
    for role in warehouseRoles:
        run(cursor, layout.databaseFor(role), f"CREATE SCHEMA {quote(layout.schema(role))}")
    cmsSchema = quote(layout.schema("CallData"))
    for table, (columns, key) in callDataTables.items():
        columnSql = ",\n    ".join(f"{quote(c)} {columnTypes.get(c, 'int')} NOT NULL" for c in columns)
        run(cursor, callData, f"""CREATE TABLE {cmsSchema}.{table} (
    {columnSql},
    CONSTRAINT PK_{table} PRIMARY KEY ({', '.join(key)}))""")
        viewName = "vw" + table[0].upper() + table[1:]  # hsplit -> vwHsplit
        run(cursor, callData, f"CREATE VIEW {cmsSchema}.{viewName} AS SELECT " + ", ".join(quote(c) for c in columns)
            + f" FROM {cmsSchema}.{table}")

    # Roster: a table behind the view, as the warehouse exposes only the view
    empSchema = quote(layout.schema("Employee"))
    employeeSql = ",\n    ".join(
        f"{quote(c)} {'date' if c in employeeDateColumns else 'varchar(100)'} NOT NULL" for c in cmsdata.employeeColumns)
    run(cursor, layout.databaseFor("Employee"), f"""CREATE TABLE {empSchema}.tblEmployee (
    {employeeSql},
    CONSTRAINT PK_tblEmployee PRIMARY KEY (CMSID, StartDate))""")
    run(cursor, layout.databaseFor("Employee"), f"CREATE VIEW {empSchema}.vwEmployee AS SELECT "
        + ", ".join(quote(c) for c in cmsdata.employeeColumns) + f" FROM {empSchema}.tblEmployee")

    mapSchema = quote(layout.schema("Mapping"))
    run(cursor, layout.databaseFor("Mapping"), f"""CREATE TABLE {mapSchema}.tblCMS (
    ID smallint NOT NULL PRIMARY KEY, ACD smallint NOT NULL, CommonName varchar(20) NOT NULL, ServerName varchar(100) NOT NULL)""")
    run(cursor, layout.databaseFor("Mapping"), f"""CREATE TABLE {mapSchema}.tblSkillVdnLibrary (
    [Skill VDN] int NOT NULL, [Skill VDN Type] varchar(10) NOT NULL, [LOB] varchar(50) NOT NULL,
    [Sub LOB] varchar(50) NOT NULL, [Division] varchar(50) NOT NULL, [Eng-Spn] varchar(20) NOT NULL,
    [Market] varchar(50) NOT NULL, [Company] varchar(50) NOT NULL, [Biller] varchar(50) NOT NULL,
    [Landing] varchar(20) NOT NULL, [VendorName] varchar(50) NOT NULL, [CMS Item Name] varchar(50) NOT NULL,
    [CMS] varchar(20) NOT NULL, [ACD] smallint NOT NULL, [ServerID] smallint NOT NULL,
    [StartDate] date NOT NULL, [EndDate] date NOT NULL)""")

    # The warehouse view: hsplit rows with the mapping columns, joined the way the
    # project's queries join them (split + date range, then CMS name + ACD + server ID)
    run(cursor, layout.databaseFor("Reporting"), f"""CREATE VIEW {quote(layout.schema('Reporting'))}.vwCallData AS
SELECT srcHsplit.row_date, srcHsplit.starttime, srcHsplit.intrvl, srcHsplit.acd AS ACD, srcHsplit.serverid AS ServerID,
    srcLib.[Skill VDN], srcLib.[Skill VDN Type], srcLib.[LOB], srcLib.[Sub LOB], srcLib.[Division], srcLib.[Eng-Spn],
    srcLib.[Market], srcLib.[Company], srcLib.[Biller], srcLib.[Landing], srcLib.[VendorName], srcLib.[CMS Item Name],
    srcHsplit.callsoffered, srcHsplit.acdcalls, srcHsplit.abncalls, srcHsplit.acceptable, srcHsplit.anstime,
    srcHsplit.acdtime, srcHsplit.acwtime, srcHsplit.holdtime, srcHsplit.maxocwtime, srcHsplit.i_acdtime,
    srcHsplit.i_acwtime, srcHsplit.i_auxtime, srcHsplit.i_availtime, srcHsplit.i_stafftime
FROM {layout.name('CallData', 'hsplit')} srcHsplit
    INNER JOIN {layout.name('Mapping', 'tblSkillVdnLibrary')} srcLib
        ON srcHsplit.split = srcLib.[Skill VDN] AND srcHsplit.row_date BETWEEN srcLib.StartDate AND srcLib.EndDate
    INNER JOIN {layout.name('Mapping', 'tblCMS')} srcCms
        ON srcLib.CMS = srcCms.CommonName AND srcLib.ACD = srcCms.ACD AND srcHsplit.serverid = srcCms.ID""")

    if layout.single:
        # Read-only role for demo users; schema permissions go when a schema is dropped, so grant each build
        cursor.execute("SELECT DATABASE_PRINCIPAL_ID(?)", readerRole)
        if cursor.fetchone()[0] is None:
            cursor.execute(f"CREATE ROLE {quote(readerRole)}")
        for role in warehouseRoles:
            cursor.execute(f"GRANT SELECT ON SCHEMA::{quote(role)} TO {quote(readerRole)}")
        return

    # Two-part names through synonyms in CmsSimulator: [CallData].[vwHsplit] and so on
    synonyms = {"CallData": tuple((name, "CMS") for table in callDataTables
                                  for name in (table, "vw" + table[0].upper() + table[1:])),
                "Mapping": (("tblCMS", "MAP"), ("tblSkillVdnLibrary", "MAP")),
                "Reporting": (("vwCallData", "RPT"),),
                "Employee": (("vwEmployee", "EMP"),)}
    for role, objects in synonyms.items():
        run(cursor, layout.db["CmsSimulator"], f"CREATE SCHEMA {quote(role)}")
        for objectName, schema in objects:
            run(cursor, layout.db["CmsSimulator"],
                f"CREATE SYNONYM {quote(role)}.{quote(objectName)} FOR {quote(layout.db[role])}.{schema}.{quote(objectName)}")


def insertRows(connection, database, table, columns, rows, chunk=5000):
    cursor = connection.cursor()
    if database:
        cursor.execute(f"USE {quote(database)}")
    cursor.fast_executemany = True
    sql = f"INSERT INTO {table} ({', '.join(quote(c) for c in columns)}) VALUES ({', '.join('?' for _ in columns)})"
    for start in range(0, len(rows), chunk):
        cursor.executemany(sql, rows[start:start + chunk])
    cursor.close()


def prepareSingleDatabase(server, database, auth, user, password, databaseFolder):
    """Connection to the one-database target, ready for objects: created on LocalDB if
    missing, otherwise used only if it carries the marker or is empty."""
    if isLocalDb(server):
        master = connect(server, "master", auth, user, password)
        cursor = master.cursor()
        cursor.execute("SELECT DB_ID(?)", database)
        if cursor.fetchone()[0] is None:
            createDatabase(cursor, database, Path(databaseFolder), "created: one-database warehouse")
            print(f"Created {database}")
        master.close()
    connection = connect(server, database, auth, user, password)
    cursor = connection.cursor()
    if markerValue(cursor) is None:
        if hasUserObjects(cursor):
            connection.close()
            raise SystemExit(f"Database {database} already has objects and was not built by this script. "
                             "Not touching it; use an empty database.")
        addMarker(cursor, "adopted: one-database warehouse")
    dropSchemas(cursor)
    return connection


def build(server, prefix, seed, endDate, days, throughClock, databaseFolder=defaultDatabaseFolder,
          database=None, auth="windows", user=None, password=None):
    started = time.perf_counter()
    layout = Layout(prefix, database)
    mapping = cmsdata.loadMapping()
    # Connect and check the target first: it fails fast on sign-in or safety problems, and a paused
    # Azure database starts resuming before the simulation instead of after it
    print(f"Connecting to {server}", flush=True)
    if layout.single:
        connection = prepareSingleDatabase(server, database, auth, user, password, databaseFolder)
    else:
        connection = connect(server, "master", auth, user, password)
        for name in layout.db.values():
            if isOurs(connection.cursor(), name) is False:
                raise SystemExit(f"Database {name} exists but was not created by this script. Not dropping it.")
    print(f"Simulating {days} day(s) ending {endDate}{f' (last day through {throughClock})' if throughClock else ''}, "
          f"seed {seed}, {len(mapping['servers'])} servers")
    tables = cmsdata.buildTables(seed, endDate, days, throughClock, mapping,
                                 progress=lambda text: print(f"  {text}", flush=True))
    # Reconnect in case the server dropped the idle connection during the simulation
    connection.close()
    connection = connect(server, database if layout.single else "master", auth, user, password)
    cursor = connection.cursor()
    if not layout.single:
        dropDatabases(cursor, prefix)
        for name in layout.db.values():
            createDatabase(cursor, name, Path(databaseFolder),
                           "Simulated CMS warehouse; safe to drop with windows/cmssql.py --drop")
    createObjects(cursor, layout)
    print("Loading rows", flush=True)
    insertRows(connection, layout.databaseFor("Mapping"), f"{quote(layout.schema('Mapping'))}.tblCMS",
               cmsdata.cmsColumns, cmsdata.cmsRows(mapping))
    insertRows(connection, layout.databaseFor("Mapping"), f"{quote(layout.schema('Mapping'))}.tblSkillVdnLibrary",
               cmsdata.libraryColumns, cmsdata.libraryRows(mapping))
    insertRows(connection, layout.databaseFor("Employee"), f"{quote(layout.schema('Employee'))}.tblEmployee",
               cmsdata.employeeColumns, cmsdata.employeeRows(seed, mapping))
    for table, (columns, _) in callDataTables.items():
        insertRows(connection, layout.databaseFor("CallData"), f"{quote(layout.schema('CallData'))}.{table}",
                   columns, tables[table])
    cursor = connection.cursor()
    cursor.execute(f"SELECT COUNT(*), MIN(row_date), MAX(row_date) FROM {layout.name('Reporting', 'vwCallData')}")
    count, first, last = cursor.fetchone()
    connection.close()
    counts = ", ".join(f"{len(tables[t])} {t}" for t in callDataTables)
    print(f"Loaded {counts} rows; vwCallData returns {count} rows from {first} to {last} "
          f"({time.perf_counter() - started:.0f} s).")
    if layout.single:
        print(f"Connect with Server={server}, Database={database}; objects use two-part names such as [CallData].[vwHsplit].")
    else:
        print(f"Connect with Server={server} (three-part names), or Database={layout.db['CmsSimulator']} for two-part names.")


def dropSingle(server, database, auth, user, password):
    """One-database mode: remove the warehouse schemas; on LocalDB also drop a database this script created."""
    connection = connect(server, database, auth, user, password)
    cursor = connection.cursor()
    marker = markerValue(cursor)
    if marker is None:
        connection.close()
        raise SystemExit(f"Database {database} was not built by this script. Not touching it.")
    dropSchemas(cursor)
    for userName in listUsers(cursor):
        removeUser(cursor, userName)
    connection.close()
    if isLocalDb(server) and marker.startswith("created"):
        master = connect(server, "master", auth, user, password)
        master.cursor().execute(f"ALTER DATABASE {quote(database)} SET SINGLE_USER WITH ROLLBACK IMMEDIATE")
        master.cursor().execute(f"DROP DATABASE {quote(database)}")
        master.close()
        print(f"Dropped {database}")
    else:
        print(f"Removed the warehouse schemas and demo users from {database} (the database itself is left).")


def checkUserName(name):
    if not userNamePattern.match(name):
        raise SystemExit("User names start with a letter and use 3 to 64 letters, digits or underscores.")


def listUsers(cursor):
    """Demo users this script created (they carry the marker property)."""
    cursor.execute("SELECT p.name FROM sys.database_principals p INNER JOIN sys.extended_properties e "
                   "ON e.class = 4 AND e.major_id = p.principal_id AND e.name = ? ORDER BY p.name", markerName)
    return [row[0] for row in cursor.fetchall()]


def addUser(cursor, name, password):
    """Contained read-only user. password None creates a user without a login (tests on LocalDB,
    which does not allow contained users with passwords by default)."""
    checkUserName(name)
    cursor.execute("SELECT DATABASE_PRINCIPAL_ID(?)", readerRole)
    if cursor.fetchone()[0] is None:
        raise SystemExit("Build the warehouse first (the demoReader role is missing).")
    cursor.execute("SELECT DATABASE_PRINCIPAL_ID(?)", name)
    if cursor.fetchone()[0] is not None:
        raise SystemExit(f"User {name} already exists.")
    # The password goes in as a parameter and is quoted by the server, never pasted into the SQL text
    if password is None:
        cursor.execute("DECLARE @sql nvarchar(max) = N'CREATE USER ' + QUOTENAME(?) + N' WITHOUT LOGIN'; "
                       "EXEC sys.sp_executesql @sql", name)
    else:
        cursor.execute("DECLARE @sql nvarchar(max) = N'CREATE USER ' + QUOTENAME(?) + N' WITH PASSWORD = ' "
                       "+ QUOTENAME(?, ''''); EXEC sys.sp_executesql @sql", name, password)
    cursor.execute(f"ALTER ROLE {quote(readerRole)} ADD MEMBER {quote(name)}")
    cursor.execute("EXEC sys.sp_addextendedproperty @name = ?, @value = N'demo user', "
                   "@level0type = N'USER', @level0name = ?", markerName, name)


def removeUser(cursor, name):
    checkUserName(name)
    if name not in listUsers(cursor):
        raise SystemExit(f"{name} is not a demo user created by this script. Not removing it.")
    cursor.execute(f"DROP USER {quote(name)}")


def firewallRuleName(name):
    """Server firewall rules this script manages are named demo-NAME, so other rules are never touched."""
    checkUserName(name)
    return firewallPrefix + name


def checkIpv4(address):
    import ipaddress
    try:
        ip = ipaddress.ip_address(address.strip())
    except ValueError:
        raise SystemExit(f"{address} is not an IP address.") from None
    if ip.version != 4 or not ip.is_global:
        raise SystemExit(f"{address} must be a public IPv4 address (Azure SQL firewall rules are IPv4).")
    return str(ip)


def listFirewallRules(cursor):
    cursor.execute("SELECT name, start_ip_address, end_ip_address FROM sys.firewall_rules ORDER BY name")
    return [tuple(row) for row in cursor.fetchall()]


def allowIp(cursor, name, address):
    """Server-level rule for one address. These are checked at Azure's gateway, before the database."""
    ip = checkIpv4(address)
    cursor.execute("EXEC sp_set_firewall_rule @name = ?, @start_ip_address = ?, @end_ip_address = ?",
                   firewallRuleName(name), ip, ip)


def removeIp(cursor, name):
    ruleName = firewallRuleName(name)
    if ruleName not in [rule[0] for rule in listFirewallRules(cursor)]:
        raise SystemExit(f"No firewall rule named {ruleName}.")
    cursor.execute("EXEC sp_delete_firewall_rule @name = ?", ruleName)


def askPassword(name):
    first = getpass.getpass(f"Password for {name}: ")
    if first != getpass.getpass("Again: "):
        raise SystemExit("The passwords do not match.")
    if len(first) < 12:
        raise SystemExit("Use at least 12 characters.")
    return first


def status(server, prefix, database=None, auth="windows", user=None, password=None):
    if database:
        connection = connect(server, database, auth, user, password)
        cursor = connection.cursor()
        print(f"{database}: {markerValue(cursor) or 'not built by this script'}")
        for table in callDataTables:
            cursor.execute("SELECT OBJECT_ID(?)", f"CallData.{table}")
            if cursor.fetchone()[0] is None:
                continue
            cursor.execute(f"SELECT COUNT(*), MIN(row_date), MAX(row_date) FROM [CallData].{quote(table)}")
            count, first, last = cursor.fetchone()
            print(f"{table} rows: {count} ({first} to {last})")
        users = listUsers(cursor)
        print(f"Demo users: {', '.join(users) if users else 'none'}")
        connection.close()
        return
    connection = connect(server, "master", auth, user, password)
    cursor = connection.cursor()
    for role, name in names(prefix).items():
        state = isOurs(cursor, name)
        text = {None: "missing", True: "simulated", False: "EXISTS but not created by this script"}[state]
        print(f"{name}: {text}")
    db = names(prefix)
    if isOurs(cursor, db["CallData"]):
        for table in callDataTables:
            cursor.execute(f"SELECT COUNT(*), MIN(row_date), MAX(row_date) FROM {quote(db['CallData'])}.CMS.{table}")
            count, first, last = cursor.fetchone()
            print(f"{table} rows: {count} ({first} to {last})")
    connection.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build the simulated CMS warehouse in SQL Server.")
    action = parser.add_mutually_exclusive_group(required=True)
    action.add_argument("--build", action="store_true")
    action.add_argument("--status", action="store_true")
    action.add_argument("--drop", action="store_true")
    action.add_argument("--add-user", metavar="NAME", help="one-database mode: add a read-only demo user")
    action.add_argument("--remove-user", metavar="NAME", help="one-database mode: remove a demo user")
    action.add_argument("--list-users", action="store_true", help="one-database mode: list demo users")
    action.add_argument("--allow-ip", metavar="NAME", help="Azure: allow --ip through the server firewall as rule demo-NAME")
    action.add_argument("--remove-ip", metavar="NAME", help="Azure: remove firewall rule demo-NAME")
    action.add_argument("--list-ips", action="store_true", help="Azure: list the server firewall rules")
    parser.add_argument("--ip", default=None, help="public IPv4 address for --allow-ip")
    parser.add_argument("--server", default=defaultServer)
    parser.add_argument("--database", default=None,
                        help="build everything into this one database (schemas CallData, Mapping, Reporting, Employee)")
    parser.add_argument("--auth", choices=("windows", "entra", "sql"), default="windows",
                        help="windows (default, LocalDB), entra (browser sign-in, for Azure) or sql (asks for a password)")
    parser.add_argument("--user", default=None, help="sign-in name for --auth entra (optional) or sql")
    parser.add_argument("--prefix", default="", help="database name prefix, for example Test_ (queries must use it too)")
    parser.add_argument("--data-folder", default=str(defaultDatabaseFolder),
                        help="where LocalDB database files go (default %(default)s); must be on a volume SQL Server supports")
    parser.add_argument("--seed", type=int, default=42)
    parser.add_argument("--end-date", default=None, help="last day, YYYY-MM-DD (default today)")
    parser.add_argument("--days", type=int, default=45)
    parser.add_argument("--through", default=None,
                        help="last day runs to this HH:MM:SS (default: the current time when the last day is today)")
    args = parser.parse_args()
    if args.database and args.prefix:
        parser.error("--prefix applies to the multi-database layout only.")
    if (args.add_user or args.remove_user or args.list_users) and not args.database:
        parser.error("Demo users need --database (one-database mode).")
    firewallAction = args.allow_ip or args.remove_ip or args.list_ips
    if firewallAction and isLocalDb(args.server):
        parser.error("Firewall rules apply to Azure servers only.")
    if args.allow_ip and not args.ip:
        parser.error("--allow-ip needs --ip ADDRESS.")
    adminPassword = getpass.getpass(f"Password for {args.user}: ") if args.auth == "sql" else None
    signIn = {"auth": args.auth, "user": args.user, "password": adminPassword}
    if args.build:
        today = datetime.date.today()
        endDate = cmsdata.toDate(args.end_date) if args.end_date else today
        through = args.through
        if through is None and endDate == today:
            now = datetime.datetime.now()
            seconds = min(max(now.hour * 3600 + now.minute * 60 + now.second, 8 * 3600), 20 * 3600)
            through = f"{seconds // 3600:02d}:{seconds % 3600 // 60:02d}:{seconds % 60:02d}"
        build(args.server, args.prefix, args.seed, endDate, args.days, through, args.data_folder,
              database=args.database, **signIn)
    elif args.status:
        status(args.server, args.prefix, args.database, **signIn)
    elif args.drop:
        if args.database:
            dropSingle(args.server, args.database, **signIn)
        else:
            connection = connect(args.server, "master", **signIn)
            dropDatabases(connection.cursor(), args.prefix)
            connection.close()
    elif firewallAction:
        # Server-level rules live in the logical server's master database
        connection = connect(args.server, "master", **signIn)
        cursor = connection.cursor()
        if args.allow_ip:
            allowIp(cursor, args.allow_ip, args.ip)
            print(f"Allowed {checkIpv4(args.ip)} as {firewallRuleName(args.allow_ip)}.")
        elif args.remove_ip:
            removeIp(cursor, args.remove_ip)
            print(f"Removed {firewallRuleName(args.remove_ip)}.")
        else:
            for ruleName, start, end in listFirewallRules(cursor):
                print(f"{ruleName}: {start}" + (f" to {end}" if end != start else ""))
        connection.close()
    else:
        connection = connect(args.server, args.database, **signIn)
        cursor = connection.cursor()
        if markerValue(cursor) is None:
            raise SystemExit(f"Database {args.database} was not built by this script.")
        if args.add_user:
            addUser(cursor, args.add_user, askPassword(args.add_user))
            print(f"Added read-only demo user {args.add_user}.")
        elif args.remove_user:
            removeUser(cursor, args.remove_user)
            print(f"Removed demo user {args.remove_user}.")
        else:
            users = listUsers(cursor)
            print("\n".join(users) if users else "No demo users.")
        connection.close()
