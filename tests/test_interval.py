# Purpose: unit tests for the interval export (web/reports.py)
# Version: v02
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / "web"))
from reports import (exportIntervalCsv, intervalHeaders, intervalRows, rowDateText, rtrHeaders,  # noqa: E402
                     rtrRows, runIntervalSnapshot, startTimeNumber, statusHeaders)
from rtr import Simulation, cumulativeItems, maximumItems, splitNumbers  # noqa: E402

expectedFile = Path(__file__).parent / "Expected Interval Export.csv"


def column(row, header):
    return row[intervalHeaders.index(header)]


class IntervalTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.simulation = Simulation(42)
        cls.simulation.advanceTo("10:15:00")
        cls.rows = intervalRows(cls.simulation, "2026-06-01")

    def testHeaders(self):
        self.assertEqual(intervalHeaders[:2], ("ROW_DATE", "STARTTIME"))
        self.assertEqual(intervalHeaders[2:], rtrHeaders)

    def testStartTimeNumber(self):
        self.assertEqual(startTimeNumber(0), 0)
        self.assertEqual(startTimeNumber(6 * 3600), 600)
        self.assertEqual(startTimeNumber(14 * 3600 + 30 * 60), 1430)

    def testRowDate(self):
        self.assertEqual(rowDateText("2026-06-01"), "06/01/2026")
        for bad in ("06/01/2026", "2026-13-01", ""):
            with self.assertRaises(ValueError):
                rowDateText(bad)

    def testIntervalsSoFarInOrder(self):
        # 10:15:00 -> intervals 08:00 to 10:00, each with every split, ordered by time then split
        expected = [(start, split) for start in (800, 830, 900, 930, 1000) for split in sorted(splitNumbers)]
        self.assertEqual([(column(r, "STARTTIME"), column(r, "SPLIT")) for r in self.rows], expected)
        self.assertTrue(all(column(r, "ROW_DATE") == "06/01/2026" for r in self.rows))

    def testStatusOnlyInCurrentInterval(self):
        rtrBySplit = {row[0]: row for row in rtrRows(self.simulation)}
        for row in self.rows:
            current = column(row, "STARTTIME") == 1000
            for header in statusHeaders:
                value = column(row, header)
                if current:
                    # Current interval shows the same live status as the RTR export
                    self.assertEqual(value, rtrBySplit[column(row, "SPLIT")][rtrHeaders.index(header)])
                else:
                    self.assertEqual(value, "")

    def testIntervalsAddUpToDay(self):
        for splitState in self.simulation.splits:
            for item in cumulativeItems:
                values = [interval[item] for interval in splitState.intervals.values()]
                # Maximum items (MAXOCWTIME): the day is the largest interval, not the sum
                expected = max(values) if item in maximumItems else sum(values)
                self.assertEqual(expected, splitState.items[item], item)

    def testAcceptableAndMaximumWait(self):
        for splitState in self.simulation.splits:
            for items in list(splitState.intervals.values()) + [splitState.items]:
                self.assertLessEqual(items["ACCEPTABLE"], items["ACDCALLS"])
                if items["CALLSOFFERED"] == 0:
                    self.assertEqual(items["MAXOCWTIME"], 0)
            # Over a morning every split answers some calls within the service level
            self.assertGreater(splitState.items["ACCEPTABLE"], 0)
            self.assertGreater(splitState.items["MAXOCWTIME"], 0)

    def testIntervalStaffedTimeFitsInterval(self):
        for splitState in self.simulation.splits:
            agents = len(splitState.agents)
            for start, items in splitState.intervals.items():
                self.assertLessEqual(items["I_STAFFTIME"], agents * 1800)

    def testCalculatedColumnsUseIntervalItems(self):
        byKey = {(column(r, "STARTTIME"), column(r, "SPLIT")): r for r in self.rows}
        for splitState in self.simulation.splits:
            for start, items in splitState.intervals.items():
                row = byKey[(startTimeNumber(start), splitState.config.split)]
                acd, abn = items["ACDCALLS"], items["ABNCALLS"]
                self.assertEqual(column(row, "OFF"), items["CALLSOFFERED"])
                self.assertEqual(column(row, "ABN"), abn)
                self.assertEqual(column(row, "Staffed Time"), items["I_STAFFTIME"])
                if acd + abn:
                    # One-decimal rounding is off by at most 0.05; the extra 0.001 absorbs float error
                    self.assertAlmostEqual(float(column(row, "AR %")), 100 * abn / (acd + abn), delta=0.051)
                if acd:
                    aht = (items["ACDTIME"] + items["ACWTIME"] + items["HOLDTIME"]) / acd
                    self.assertAlmostEqual(column(row, "AHT"), aht, delta=0.5)

    def testIntervalBoundary(self):
        # At exactly 10:30:00 the 10:30 interval is current and has no counts yet
        rows = runIntervalSnapshot(42, "10:30:00")
        last = [r for r in rows if column(r, "STARTTIME") == 1030]
        self.assertEqual(len(last), len(splitNumbers))
        for row in last:
            self.assertEqual(column(row, "OFF"), 0)
            self.assertEqual(column(row, "Staffed Time"), 0)
            self.assertNotEqual(column(row, "STF"), "")

    def testEndOfDay(self):
        rows = runIntervalSnapshot(42, "20:00:00")
        starts = sorted({column(r, "STARTTIME") for r in rows})
        self.assertEqual(starts[0], 800)
        self.assertEqual(starts[-1], 1930)
        self.assertEqual(len(starts), 24)

    def testStartOfDay(self):
        rows = runIntervalSnapshot(42, "08:00:00")
        self.assertEqual(len(rows), len(splitNumbers))
        self.assertTrue(all(column(r, "STARTTIME") == 800 for r in rows))

    def testCsvFormat(self):
        text = exportIntervalCsv(self.rows)
        lines = text.split("\r\n")[:-1]
        self.assertEqual(lines[0], ",".join(intervalHeaders))
        self.assertEqual(len(lines), len(self.rows) + 1)
        self.assertNotIn('"', text)
        self.assertNotIn("--", text)
        for line in lines:
            self.assertEqual(len(line.split(",")), len(intervalHeaders))
        text.encode("cp1252")

    def testMatchesSavedExport(self):
        # Regression check: the saved file was produced by this module (seed 42, 10:15:00, 2026-06-01)
        self.assertEqual(exportIntervalCsv(self.rows).encode("cp1252"), expectedFile.read_bytes())


if __name__ == "__main__":
    unittest.main()
