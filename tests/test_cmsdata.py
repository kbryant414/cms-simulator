# Purpose: unit tests for the warehouse rows (web/cmsdata.py, web/cmsmapping.json)
# Version: v02
import csv
import datetime
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / "web"))
import cmsdata  # noqa: E402
import rtr  # noqa: E402
from supervisor import CvsApplication  # noqa: E402

testsFolder = Path(__file__).parent
day = datetime.date(2026, 6, 1)


def column(row, name):
    return row[cmsdata.hsplitColumns.index(name)]


class SeedTests(unittest.TestCase):
    def testReferenceDayKeepsBaseSeed(self):
        self.assertEqual(cmsdata.daySeed(42, 0, "2026-06-01"), 42)
        self.assertEqual(cmsdata.daySeed(42, 1, day), 42 + cmsdata.serverSeedStep)

    def testDaysAndServersDiffer(self):
        seeds = {cmsdata.daySeed(42, s, day + datetime.timedelta(days=d)) for s in range(3) for d in range(-40, 5)}
        self.assertEqual(len(seeds), 3 * 45)
        self.assertTrue(all(0 <= seed < 2 ** 31 for seed in seeds))

    def testSupervisorUsesSameSeeds(self):
        app = CvsApplication(42, "08:00:00", "2026-05-20")
        for position, server in enumerate(app.Servers, start=0):
            self.assertEqual(server.simulation.seed, cmsdata.daySeed(42, position, "2026-05-20"))


class MappingTests(unittest.TestCase):
    def setUp(self):
        self.mapping = cmsdata.loadMapping()

    def testServers(self):
        rows = cmsdata.cmsRows(self.mapping)
        self.assertEqual({(r[0], r[2]) for r in rows}, {(1, "RES"), (2, "OS"), (3, "SMB")})
        self.assertEqual([r[3] for r in rows],
                         ["sales.cms.contoso.net", "commercial.cms.contoso.net", "os.cms.contoso.net"])

    def testLibraryCoversEverySplitOnEveryServer(self):
        rows = cmsdata.libraryRows(self.mapping)
        self.assertEqual(len(rows), 30)
        index = {name: i for i, name in enumerate(cmsdata.libraryColumns)}
        keys = {(r[index["Skill VDN"]], r[index["CMS"]]) for r in rows}
        self.assertEqual(len(keys), 30)
        for row in rows:
            self.assertEqual(row[index["Skill VDN Type"]], "Skill")
            self.assertTrue(row[index["CMS Item Name"]].startswith(row[index["CMS"]] + "_"))
            self.assertEqual(row[index["Landing"]], "Internal" if row[index["VendorName"]] == "Internal" else "Vendor")

    def testAscii(self):
        cmsdata.mappingFile.read_bytes().decode("ascii")


class HsplitTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.partial = cmsdata.hsplitRows(cmsdata.simulateDay(42, 0, day, "10:15:00"), day, 1)

    def testOnlyFinishedIntervals(self):
        # At 10:15 the 10:00 interval is still running, so CMS has written 08:00 to 09:30
        self.assertEqual(sorted({column(r, "starttime") for r in self.partial}), [800, 830, 900, 930])
        self.assertEqual(len(self.partial), 40)
        full = cmsdata.hsplitRows(cmsdata.simulateDay(42, 0, day), day, 1)
        self.assertEqual(len(full), 24 * 10)

    def testRowShape(self):
        for row in self.partial:
            self.assertEqual(len(row), len(cmsdata.hsplitColumns))
            self.assertEqual((column(row, "row_date"), column(row, "intrvl"), column(row, "acd"),
                              column(row, "serverid")), (day, 30, 1, 1))
            self.assertLessEqual(column(row, "acceptable"), column(row, "acdcalls"))
            self.assertEqual(column(row, "callsoffered"), column(row, "acdcalls") + column(row, "abncalls"))

    def testMatchesSavedIntervalExport(self):
        # The saved interval export (seed 42, 10:15, sales server) was made independently by reports.py
        with open(testsFolder / "Expected Interval Export.csv", newline="", encoding="cp1252") as handle:
            saved = {(int(r["STARTTIME"]), int(r["SPLIT"])): r for r in csv.DictReader(handle)}
        for row in self.partial:
            exported = saved[(column(row, "starttime"), column(row, "split"))]
            self.assertEqual(column(row, "callsoffered"), int(exported["OFF"]))
            self.assertEqual(column(row, "abncalls"), int(exported["ABN"]))
            self.assertEqual(column(row, "i_stafftime"), int(exported["Staffed Time"]))
            self.assertEqual(column(row, "i_auxtime"), int(exported["AUX Time"]))
            self.assertEqual(column(row, "i_availtime"), int(exported["Avail Time"]))

    def testBuildHsplit(self):
        messages = []
        rows = cmsdata.buildHsplit(42, day, 2, "09:00:00", progress=messages.append)
        self.assertEqual(len(messages), 6)
        self.assertEqual(len(rows), 3 * 240 + 3 * 20)  # a full day, then 08:00 and 08:30 on the last day
        keys = {(column(r, "row_date"), column(r, "starttime"), column(r, "split"), column(r, "serverid")) for r in rows}
        self.assertEqual(len(keys), len(rows))  # matches the table's primary key
        with self.assertRaises(ValueError):
            cmsdata.buildHsplit(42, day, 0)


class AgentTableTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # 2026-05-31 is a completed day; 2026-06-01 runs to 10:15
        cls.tables = cmsdata.buildTables(42, day, 2, "10:15:00")
        cls.employees = cmsdata.employeeRows(42)

    def testShapesAndKeys(self):
        for table, columns, key in (
                ("hagent", cmsdata.hagentColumns, ("row_date", "starttime", "split", "logid", "serverid")),
                ("dagent", cmsdata.dagentColumns, ("row_date", "split", "logid", "serverid")),
                ("haglog", cmsdata.haglogColumns, ("row_date", "serverid", "logid", "seq_num"))):
            rows = self.tables[table]
            self.assertTrue(rows, table)
            self.assertTrue(all(len(r) == len(columns) for r in rows), table)
            keys = {tuple(r[columns.index(k)] for k in key) for r in rows}
            self.assertEqual(len(keys), len(rows), table)  # matches the table's primary key

    def testDagentOnlyForCompletedDays(self):
        dates = {r[cmsdata.dagentColumns.index("row_date")] for r in self.tables["dagent"]}
        self.assertEqual(dates, {day - datetime.timedelta(days=1)})

    def testAgentTotalsMatchHsplit(self):
        # Summed over agents, every item equals the split's own total for the completed day
        completed = day - datetime.timedelta(days=1)
        hsplitTotals, dagentTotals = {}, {}
        for row in self.tables["hsplit"]:
            if column(row, "row_date") == completed:
                key = (column(row, "serverid"), column(row, "split"))
                values = hsplitTotals.setdefault(key, [0] * len(cmsdata.agentItemColumns))
                for position, item in enumerate(cmsdata.agentItemColumns):
                    values[position] += column(row, item)
        index = cmsdata.dagentColumns.index
        for row in self.tables["dagent"]:
            key = (row[index("serverid")], row[index("split")])
            values = dagentTotals.setdefault(key, [0] * len(cmsdata.agentItemColumns))
            for position, item in enumerate(cmsdata.agentItemColumns):
                values[position] += row[index(item)]
        self.assertEqual(dagentTotals, hsplitTotals)

    def testHaglogSkills(self):
        index = cmsdata.haglogColumns.index
        for row in self.tables["haglog"]:
            self.assertIn(row[index("logonskill1")], rtr.apsSkills.values())
            self.assertEqual(row[index("sklevel1")], 1)
            levels = [row[index(f"sklevel{n}")] for n in range(1, cmsdata.maxLogonSkills + 1)]
            held = [level for level in levels if level]
            self.assertEqual(held, sorted(held))  # ordered by level
            self.assertEqual(held[-1], 16)  # the site skill
            self.assertEqual(row[index("login_est")].date(), row[index("row_date")])

    def testEmployeesCoverEveryLogin(self):
        cmsIds = [r[cmsdata.employeeColumns.index("CMSID")] for r in self.employees]
        self.assertEqual(len(cmsIds), len(set(cmsIds)))
        self.assertEqual(len(cmsIds), 3 * 10 * 20)
        for table, columns in (("hagent", cmsdata.hagentColumns), ("haglog", cmsdata.haglogColumns)):
            logids = {r[columns.index("logid")] for r in self.tables[table]}
            self.assertLessEqual(logids, set(cmsIds), table)
        self.assertEqual(cmsdata.employeeRows(42), self.employees)  # repeatable
        for row in self.employees:
            self.assertTrue(all(isinstance(v, datetime.date) or str(v).isascii() for v in row))


if __name__ == "__main__":
    unittest.main()
