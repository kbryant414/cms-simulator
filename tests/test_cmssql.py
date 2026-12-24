# Purpose: tests for the LocalDB warehouse (windows/cmssql.py) using queries shaped like the project's
# Version: v03
# Skipped unless Windows, pyodbc, ODBC Driver 18 and LocalDB are available. Builds a throwaway
# copy with the database prefix Test_ (its files go to the default data folder) and drops it afterwards.
import datetime
import sys
import unittest
from pathlib import Path

simulatorFolder = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(simulatorFolder / "windows"))
sys.path.insert(0, str(simulatorFolder / "web"))
import cmsdata  # noqa: E402

prefix = "Test_"
day = datetime.date(2026, 6, 1)


def localDbReady():
    try:
        import pyodbc
        import cmssql
        if cmssql.driverName not in pyodbc.drivers():
            return False
        cmssql.connect(cmssql.defaultServer).close()
        return True
    except Exception:
        return False


@unittest.skipUnless(sys.platform == "win32" and localDbReady(), "needs LocalDB, pyodbc and ODBC Driver 18")
class WarehouseTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        import cmssql
        cls.cmssql = cmssql
        cmssql.build(cmssql.defaultServer, prefix, 42, day, 2, "10:15:00")
        cls.connection = cmssql.connect(cmssql.defaultServer)
        cls.tables = cmsdata.buildTables(42, day, 2, "10:15:00")
        cls.expected = cls.tables["hsplit"]

    @classmethod
    def tearDownClass(cls):
        cls.connection.close()
        connection = cls.cmssql.connect(cls.cmssql.defaultServer)
        cls.cmssql.dropDatabases(connection.cursor(), prefix)
        connection.close()

    def query(self, sql, *params, database="master"):
        cursor = self.connection.cursor()
        cursor.execute(f"USE [{database}]")
        cursor.execute(sql, *params)
        return cursor.fetchall()

    def testRowCounts(self):
        hsplit = self.query("SELECT COUNT(*) FROM [Test_CallData].[CMS].[vwHsplit]")[0][0]
        callData = self.query("SELECT COUNT(*) FROM [Test_Reporting].[RPT].[vwCallData]")[0][0]
        self.assertEqual(hsplit, len(self.expected))
        self.assertEqual(callData, len(self.expected))  # every hsplit row maps to exactly one library row

    def testPostMortemStyleJoin(self):
        # Same join shape as the project's Post Mortem query: split + date range, then CMS + ACD + server ID
        rows = self.query("""
            SELECT [row_date], FORMAT([starttime], '0000') AS 'Interval', [split], [LOB], [Sub LOB], [Division],
                [Eng-Spn], [Landing], [VendorName], [Company], [i_stafftime], [i_auxtime]
            FROM [Test_CallData].[CMS].[vwHsplit] qryHsplit
                INNER JOIN Test_Mapping.MAP.tblSkillVDNLibrary qryVDNLib
                    ON qryHSplit.split = qryVDNLib.[Skill VDN]
                        AND qryHSplit.row_date BETWEEN qryVDNLib.StartDate AND qryVDNLib.EndDate
                INNER JOIN Test_Mapping.MAP.tblCMS qryCMS
                    ON qryVDNLib.CMS = qryCMS.CommonName
                        AND qryVDNLib.ACD = qryCMS.ACD
                        AND qryHSplit.ServerID = qryCMS.ID
            WHERE row_date = ? AND qryCMS.CommonName = 'RES'""", day)
        self.assertEqual(len(rows), 40)
        self.assertEqual(sorted({r.Interval for r in rows}), ["0800", "0830", "0900", "0930"])
        staff = sum(r.i_stafftime for r in rows)
        index = cmsdata.hsplitColumns.index
        expectedStaff = sum(r[index("i_stafftime")] for r in self.expected
                            if r[index("row_date")] == day and r[index("serverid")] == 1)
        self.assertEqual(staff, expectedStaff)

    def testDashboardStyleAggregate(self):
        # Same shape as the dashboard's vwCallData query, including its interval expression
        rows = self.query("""
            SELECT CONVERT(CHAR(5), DATEADD(MINUTE, ([starttime]/100)*60 + ([starttime]%100), '00:00'), 108) AS Interval,
                [LOB] AS SectionLob, SUM([acdcalls]) AS AcdCalls, SUM([abncalls]) AS AbnCalls,
                SUM([acdtime] + [acwtime] + [holdtime]) AS HandleTime, SUM([anstime]) AS AnsTime,
                SUM([acceptable]) AS Acceptable
            FROM [Test_Reporting].[RPT].[vwCallData]
            WHERE row_date = ? AND [Skill VDN Type] = 'Skill' AND ServerID = 1 AND Company = 'Contoso'
            GROUP BY [starttime], [LOB]
            ORDER BY [starttime], [LOB]""", day)
        self.assertEqual([r.Interval for r in rows[::2]], ["08:00", "08:30", "09:00", "09:30"])
        index = cmsdata.hsplitColumns.index
        expectedAcd = sum(r[index("acdcalls")] for r in self.expected if r[index("row_date")] == day and r[index("serverid")] == 1)
        self.assertEqual(sum(r.AcdCalls for r in rows), expectedAcd)
        self.assertTrue(all(r.Acceptable <= r.AcdCalls for r in rows))

    def testTwoPartNames(self):
        three = self.query("SELECT COUNT(*), SUM(acdcalls) FROM [Test_Reporting].[RPT].[vwCallData]")[0]
        two = self.query("SELECT COUNT(*), SUM(acdcalls) FROM [Reporting].[vwCallData]", database="Test_CmsSimulator")[0]
        self.assertEqual(tuple(two), tuple(three))
        lib = self.query("SELECT COUNT(*) FROM [Mapping].[tblSkillVdnLibrary]", database="Test_CmsSimulator")[0][0]
        self.assertEqual(lib, 30)

    def testAgentRowCounts(self):
        for table in ("hagent", "dagent", "haglog"):
            view = "vw" + table[0].upper() + table[1:]
            count = self.query(f"SELECT COUNT(*) FROM [Test_CallData].[CMS].[{view}]")[0][0]
            self.assertEqual(count, len(self.tables[table]), table)
            two = self.query(f"SELECT COUNT(*) FROM [CallData].[{view}]", database="Test_CmsSimulator")[0][0]
            self.assertEqual(two, count, table)

    def testDagentMatchesHsplit(self):
        # Per split and server, agent totals for the completed day equal the split totals
        rows = self.query("""
            SELECT srcHsplit.serverid, srcHsplit.split, srcHsplit.acdcalls, srcHsplit.i_stafftime,
                srcDagent.acdcalls AS agentCalls, srcDagent.i_stafftime AS agentStaff
            FROM (SELECT serverid, split, SUM(acdcalls) AS acdcalls, SUM(i_stafftime) AS i_stafftime
                    FROM [Test_CallData].[CMS].[vwHsplit] WHERE row_date = ? GROUP BY serverid, split) srcHsplit
                LEFT JOIN (SELECT serverid, split, SUM(acdcalls) AS acdcalls, SUM(i_stafftime) AS i_stafftime
                    FROM [Test_CallData].[CMS].[vwDagent] WHERE row_date = ? GROUP BY serverid, split) srcDagent
                    ON srcHsplit.serverid = srcDagent.serverid AND srcHsplit.split = srcDagent.split""",
                          day - datetime.timedelta(days=1), day - datetime.timedelta(days=1))
        self.assertEqual(len(rows), 30)
        for row in rows:
            self.assertEqual((row.agentCalls, row.agentStaff), (row.acdcalls, row.i_stafftime))

    def testAgentEmployeeJoin(self):
        # Same join shape as the project's agent queries: logid = CMSID within the roster's date range
        rows = self.query("""
            SELECT srcDagent.logid, srcEmployee.[Agent Name], srcEmployee.[Staff Group], SUM(srcDagent.acdcalls) AS acdcalls
            FROM [Test_CallData].[CMS].[vwDagent] srcDagent
                LEFT JOIN [Test_Employee].[EMP].[vwEmployee] srcEmployee
                    ON srcDagent.logid = srcEmployee.[CMSID]
                        AND srcDagent.row_date BETWEEN srcEmployee.StartDate AND srcEmployee.EndDate
            GROUP BY srcDagent.logid, srcEmployee.[Agent Name], srcEmployee.[Staff Group]""")
        logids = {r[cmsdata.dagentColumns.index("logid")] for r in self.tables["dagent"]}
        self.assertEqual(len(rows), len(logids))  # one roster row per agent
        self.assertTrue(all(r[1] for r in rows))  # every agent is on the roster

    def testHaglogSkills(self):
        rows = self.query("""
            SELECT logid, login_est, logonskill1, sklevel1
            FROM [CallData].[vwHaglog]
            WHERE row_date = ?""", day, database="Test_CmsSimulator")
        self.assertTrue(rows)
        self.assertTrue(all(r.sklevel1 == 1 and r.logonskill1 in set(cmsdata.rtr.apsSkills.values()) for r in rows))
        self.assertTrue(all(r.login_est.date() == day for r in rows))

    def testMarkerAndSafety(self):
        cursor = self.connection.cursor()
        self.assertTrue(self.cmssql.isOurs(cursor, "Test_CallData"))
        self.assertIsNone(self.cmssql.isOurs(cursor, "Test_DoesNotExist"))
        self.assertFalse(self.cmssql.isOurs(cursor, "master"))  # never treated as ours


singleDatabase = "Test_CmsDemo"
foreignDatabase = "Test_NotOurs"


@unittest.skipUnless(sys.platform == "win32" and localDbReady(), "needs LocalDB, pyodbc and ODBC Driver 18")
class SingleDatabaseTests(unittest.TestCase):
    """One-database layout (for Azure SQL Database), built in LocalDB."""

    @classmethod
    def setUpClass(cls):
        import cmssql
        cls.cmssql = cmssql
        cmssql.build(cmssql.defaultServer, "", 42, day, 2, "10:15:00", database=singleDatabase)
        cls.connection = cmssql.connect(cmssql.defaultServer, singleDatabase)
        cls.tables = cmsdata.buildTables(42, day, 2, "10:15:00")

    @classmethod
    def tearDownClass(cls):
        cls.connection.close()
        cls.cmssql.dropSingle(cls.cmssql.defaultServer, singleDatabase, "windows", None, None)
        master = cls.cmssql.connect(cls.cmssql.defaultServer)
        cursor = master.cursor()
        cursor.execute("SELECT DB_ID(?)", foreignDatabase)
        if cursor.fetchone()[0] is not None:
            cursor.execute(f"ALTER DATABASE [{foreignDatabase}] SET SINGLE_USER WITH ROLLBACK IMMEDIATE")  # pooled connections
            cursor.execute(f"DROP DATABASE [{foreignDatabase}]")
        master.close()

    def query(self, sql, *params):
        cursor = self.connection.cursor()
        cursor.execute(sql, *params)
        return cursor.fetchall()

    def testTwoPartNamesWithoutSynonyms(self):
        for name, rows in (("[CallData].[vwHsplit]", self.tables["hsplit"]), ("[CallData].[vwHagent]", self.tables["hagent"]),
                           ("[CallData].[vwDagent]", self.tables["dagent"]), ("[CallData].[vwHaglog]", self.tables["haglog"]),
                           ("[Reporting].[vwCallData]", self.tables["hsplit"])):
            self.assertEqual(self.query(f"SELECT COUNT(*) FROM {name}")[0][0], len(rows), name)
        self.assertEqual(self.query("SELECT COUNT(*) FROM [Employee].[vwEmployee]")[0][0], 600)
        self.assertEqual(self.query("SELECT COUNT(*) FROM [Mapping].[tblSkillVdnLibrary]")[0][0], 30)
        synonyms = self.query("SELECT COUNT(*) FROM sys.synonyms")[0][0]
        self.assertEqual(synonyms, 0)  # real schemas, so Azure SQL Database can run the same names

    def testRebuildKeepsUsersAndGrants(self):
        cursor = self.connection.cursor()
        self.cmssql.addUser(cursor, "Test_viewer", None)
        try:
            self.cmssql.build(self.cmssql.defaultServer, "", 42, day, 1, "09:00:00", database=singleDatabase)
            self.assertIn("Test_viewer", self.cmssql.listUsers(cursor))
            cursor.execute("EXECUTE AS USER = 'Test_viewer'")
            try:
                cursor.execute("SELECT COUNT(*) FROM [Reporting].[vwCallData]")
                self.assertEqual(cursor.fetchone()[0], 3 * 10 * 2)  # the rebuilt day: 08:00 and 08:30
            finally:
                cursor.execute("REVERT")
        finally:
            self.cmssql.removeUser(cursor, "Test_viewer")
            self.cmssql.build(self.cmssql.defaultServer, "", 42, day, 2, "10:15:00", database=singleDatabase)

    def testDemoUserIsReadOnly(self):
        import pyodbc
        cursor = self.connection.cursor()
        self.cmssql.addUser(cursor, "Test_employer", None)
        try:
            self.assertEqual(self.cmssql.listUsers(cursor), ["Test_employer"])
            cursor.execute("EXECUTE AS USER = 'Test_employer'")
            try:
                cursor.execute("SELECT COUNT(*) FROM [CallData].[vwDagent] srcDagent "
                               "INNER JOIN [Employee].[vwEmployee] srcEmployee ON srcDagent.logid = srcEmployee.CMSID")
                self.assertEqual(cursor.fetchone()[0], len(self.tables["dagent"]))
                for sql in ("DELETE FROM [Mapping].[tblCMS]", "UPDATE [CallData].[hsplit] SET acdcalls = 0",
                            "CREATE TABLE [CallData].[x] (a int)", "DROP VIEW [Reporting].[vwCallData]"):
                    with self.assertRaises(pyodbc.Error, msg=sql):
                        cursor.execute(sql)
            finally:
                cursor.execute("REVERT")
            with self.assertRaises(SystemExit):
                self.cmssql.addUser(cursor, "Test_employer", None)  # already exists
            with self.assertRaises(SystemExit):
                self.cmssql.addUser(cursor, "bad name;", None)
        finally:
            self.cmssql.removeUser(cursor, "Test_employer")
        self.assertEqual(self.cmssql.listUsers(cursor), [])
        with self.assertRaises(SystemExit):
            self.cmssql.removeUser(cursor, "dbo")  # only users this script created

    def testRefusesForeignDatabase(self):
        master = self.cmssql.connect(self.cmssql.defaultServer)
        cursor = master.cursor()
        cursor.execute("SELECT DB_ID(?)", foreignDatabase)
        if cursor.fetchone()[0] is None:
            self.cmssql.createDatabase(cursor, foreignDatabase, self.cmssql.defaultDatabaseFolder, "placeholder")
            cursor.execute(f"EXEC [{foreignDatabase}].sys.sp_dropextendedproperty @name = ?", self.cmssql.markerName)
        cursor.execute(f"USE [{foreignDatabase}]")
        cursor.execute("CREATE TABLE dbo.keepMe (a int)")
        master.close()
        with self.assertRaises(SystemExit):
            self.cmssql.build(self.cmssql.defaultServer, "", 42, day, 1, "09:00:00", database=foreignDatabase)
        with self.assertRaises(SystemExit):
            self.cmssql.dropSingle(self.cmssql.defaultServer, foreignDatabase, "windows", None, None)
        check = self.cmssql.connect(self.cmssql.defaultServer, foreignDatabase)
        self.assertEqual(check.cursor().execute("SELECT COUNT(*) FROM dbo.keepMe").fetchone()[0], 0)  # untouched
        check.close()

    def testDemoWorkbookQueriesRun(self):
        # The native SQL inside excel/PQ - CMS Demo.txt must run against the one-database layout
        import re
        text = (simulatorFolder / "excel" / "PQ - CMS Demo.txt").read_text(encoding="ascii")
        queries = dict(re.findall(r"^' === (\w+) ===\n(.*?)(?=^' === |\Z)", text, re.S | re.M))
        native = {name: re.search(r'\[Query = "(.*?)"\]', body, re.S) for name, body in queries.items()}
        native = {name: match.group(1) for name, match in native.items() if match}
        self.assertEqual(sorted(native), ["qryAgentDaily", "qryIntervalPerformance", "qryLoginSkills"])
        for name, sql in native.items():
            rows = self.query(sql)
            self.assertTrue(rows, name)
            self.assertTrue(all(r[0] == day - datetime.timedelta(days=1) for r in rows if name != "qryLoginSkills"),
                            name)  # latest completed day
        # Navigation queries name objects that must exist
        for schema, item in re.findall(r'Schema = "(\w+)", Item = "(\w+)"', text):
            self.assertIsNotNone(self.query("SELECT OBJECT_ID(?)", f"{schema}.{item}")[0][0], f"{schema}.{item}")

    def testAzureConnectionText(self):
        text = self.cmssql.connectionText("tcp:demo.database.windows.net,1433", "db", "entra", "a@b.com")
        self.assertIn("Authentication=ActiveDirectoryInteractive", text)
        self.assertIn("Encrypt=yes;TrustServerCertificate=no", text)
        self.assertNotIn("Trusted_Connection", text)
        text = self.cmssql.connectionText("tcp:demo.database.windows.net,1433", "db", "sql", "u", "p}w")
        self.assertIn("PWD={p}}w}", text)
        self.assertNotIn("Connection Timeout", text)  # not an ODBC keyword; connect() sets the login timeout


class FirewallRuleTests(unittest.TestCase):
    """Checks before any Azure firewall change (the T-SQL itself only runs against Azure)."""

    def setUp(self):
        import cmssql
        self.cmssql = cmssql

    def testAddresses(self):
        self.assertEqual(self.cmssql.checkIpv4(" 8.8.8.8 "), "8.8.8.8")
        for bad in ("10.0.0.5", "192.168.1.20", "127.0.0.1", "0.0.0.0", "255.255.255.255", "2001:4860::8888",
                    "8.8.8", "8.8.8.8; DROP", ""):
            with self.assertRaises(SystemExit, msg=bad):
                self.cmssql.checkIpv4(bad)

    def testRuleNames(self):
        self.assertEqual(self.cmssql.firewallRuleName("employerA"), "demo-employerA")
        for bad in ("a", "bad name", "x'; --"):
            with self.assertRaises(SystemExit, msg=bad):
                self.cmssql.firewallRuleName(bad)


if __name__ == "__main__":
    unittest.main()
