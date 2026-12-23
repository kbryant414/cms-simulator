# Purpose: unit tests for the SQLite warehouse copy (web/cmssqlite.py) and the page's SQL panel functions
# Version: v03
import datetime
import json
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / "web"))
import cmsdata  # noqa: E402
import cmssqlite  # noqa: E402
import page  # noqa: E402

day = datetime.date(2026, 6, 1)
workspaceTemp = Path(__file__).resolve().parents[1] / ".temp"  # the repo's scratch folder
scratchRoot = str(workspaceTemp) if workspaceTemp.is_dir() else None


class BuildTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.folder = tempfile.TemporaryDirectory(dir=scratchRoot)
        cmssqlite.build(cls.folder.name, 42, day, 2, agentDays=1)
        cls.connection = cmssqlite.openDatabases(cls.folder.name)
        cls.tables = cmsdata.buildTables(42, day, 2)
        cls.expected = cls.tables["hsplit"]

    @classmethod
    def tearDownClass(cls):
        cls.connection.close()
        cls.folder.cleanup()

    def scalar(self, sql):
        return cmssqlite.runQuery(self.connection, sql)[1][0][0]

    def testCounts(self):
        self.assertEqual(self.scalar("SELECT COUNT(*) FROM [CallData].[vwHsplit]"), len(self.expected))
        self.assertEqual(self.scalar("SELECT COUNT(*) FROM [Reporting].[vwCallData]"), len(self.expected))
        self.assertEqual(self.scalar("SELECT COUNT(*) FROM [Mapping].[tblSkillVdnLibrary]"), 30)
        self.assertEqual(self.scalar("SELECT COUNT(*) FROM [Mapping].[tblCMS]"), 3)
        self.assertEqual(self.scalar("SELECT COUNT(*) FROM [Employee].[vwEmployee]"), 600)

    def testAgentTablesKeepLastDays(self):
        # agentDays=1: only the last day's agent rows, while hsplit keeps both days
        for table in ("hagent", "dagent", "haglog"):
            columns = cmssqlite.callDataTables[table][0]
            expected = [r for r in self.tables[table] if r[columns.index("row_date")] == day]
            view = "vw" + table[0].upper() + table[1:]
            self.assertEqual(self.scalar(f"SELECT COUNT(*) FROM [CallData].[{view}]"), len(expected), table)
            self.assertEqual(self.scalar(f"SELECT MIN(row_date) FROM [CallData].[{table}]"), day.isoformat(), table)
        index = cmsdata.dagentColumns.index
        expectedCalls = sum(r[index("acdcalls")] for r in self.tables["dagent"] if r[index("row_date")] == day)
        self.assertEqual(self.scalar("SELECT SUM(acdcalls) FROM [CallData].[vwDagent]"), expectedCalls)
        self.assertEqual(self.scalar("SELECT MIN(login_est) FROM [CallData].[vwHaglog]"), "2026-06-01 08:00:00")

    def testRosterJoin(self):
        unmatched = self.scalar("SELECT COUNT(*) FROM [CallData].[vwDagent] qryDagent "
                                "LEFT JOIN [Employee].[vwEmployee] qryEmp ON qryDagent.logid = qryEmp.[CMSID] "
                                "AND qryDagent.row_date BETWEEN qryEmp.StartDate AND qryEmp.EndDate "
                                "WHERE qryEmp.[CMSID] IS NULL")
        self.assertEqual(unmatched, 0)

    def testTotalsMatchRows(self):
        index = cmsdata.hsplitColumns.index
        for item in ("acdcalls", "abncalls", "acceptable", "holdtime", "i_stafftime"):
            expected = sum(r[index(item)] for r in self.expected)
            self.assertEqual(self.scalar(f"SELECT SUM([{item}]) FROM [CallData].[vwHsplit]"), expected, item)
            self.assertEqual(self.scalar(f"SELECT SUM([{item}]) FROM [Reporting].[vwCallData]"), expected, item)

    def testMappingColumnsInCallData(self):
        columns, rows, _ = cmssqlite.runQuery(self.connection, "SELECT DISTINCT ServerID, [CMS Item Name] FROM [Reporting].[vwCallData] "
                                                               "WHERE [Skill VDN] = 1053 ORDER BY ServerID")
        self.assertEqual(rows, [[1, "RES_SlsAcqEn"], [2, "OS_SlsAcqEn"], [3, "SMB_SlsAcqEn"]])

    def testReadOnly(self):
        for sql in ("DELETE FROM [CallData].[hsplit]", "INSERT INTO [Mapping].[tblCMS] VALUES (9, 1, 'X', 'x')",
                    "DROP TABLE [Mapping].[tblCMS]", "ATTACH DATABASE 'other.db' AS other", "PRAGMA writable_schema = 1",
                    "CREATE TABLE t (a)"):
            with self.assertRaises(ValueError, msg=sql):
                cmssqlite.runQuery(self.connection, sql)
        self.assertEqual(self.scalar("SELECT COUNT(*) FROM [Mapping].[tblCMS]"), 3)

    def testOneStatementAndLimits(self):
        with self.assertRaises(ValueError):
            cmssqlite.runQuery(self.connection, "SELECT 1; SELECT 2")
        with self.assertRaises(ValueError):
            cmssqlite.runQuery(self.connection, "   ")
        columns, rows, truncated = cmssqlite.runQuery(self.connection, "SELECT * FROM [CallData].[hsplit]", limit=25)
        self.assertEqual((len(rows), truncated, columns), (25, True, list(cmsdata.hsplitColumns)))

    def testMissingFiles(self):
        with tempfile.TemporaryDirectory(dir=scratchRoot) as empty:
            with self.assertRaises(FileNotFoundError):
                cmssqlite.openDatabases(empty)


class ShippedCopyTests(unittest.TestCase):
    """The files in web/data that the browser page loads."""

    def setUp(self):
        self.connection = cmssqlite.openDatabases()

    def tearDown(self):
        self.connection.close()

    def testCoverage(self):
        _, rows, _ = cmssqlite.runQuery(self.connection, "SELECT COUNT(*), MIN(row_date), MAX(row_date), "
                                                         "COUNT(DISTINCT row_date) FROM [CallData].[hsplit]")
        self.assertEqual(rows[0], [14 * 3 * 240, "2026-05-19", "2026-06-01", 14])
        for table in ("hagent", "dagent", "haglog"):
            _, rows, _ = cmssqlite.runQuery(self.connection, f"SELECT MIN(row_date), MAX(row_date), "
                                                             f"COUNT(DISTINCT row_date) FROM [CallData].[{table}]")
            self.assertEqual(rows[0], ["2026-05-26", "2026-06-01", 7], table)

    def testReferenceDayMatchesSimulation(self):
        expected = cmsdata.buildHsplit(42, day, 1)
        index = cmsdata.hsplitColumns.index
        _, rows, _ = cmssqlite.runQuery(self.connection, "SELECT serverid, SUM(acdcalls), SUM(i_stafftime) FROM [CallData].[hsplit] "
                                                         "WHERE row_date = '2026-06-01' GROUP BY serverid ORDER BY serverid")
        for serverId, acd, staff in rows:
            serverRows = [r for r in expected if r[index("serverid")] == serverId]
            self.assertEqual(acd, sum(r[index("acdcalls")] for r in serverRows))
            self.assertEqual(staff, sum(r[index("i_stafftime")] for r in serverRows))

    def testPageExamplesRun(self):
        for example in json.loads(page.sqlExamplesJson()):
            result = json.loads(page.sqlRun(example["sql"]))
            self.assertNotIn("error", result, example["title"])
            self.assertGreater(len(result["rows"]), 0, example["title"])
        self.assertIn("error", json.loads(page.sqlRun("DELETE FROM [CallData].[hsplit]")))


if __name__ == "__main__":
    unittest.main()
