# Purpose: tests for the LocalDB warehouse (windows/cmssql.py) using queries shaped like the project's
# Version: v02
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


if __name__ == "__main__":
    unittest.main()
