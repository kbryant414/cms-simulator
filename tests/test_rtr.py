# Purpose: unit tests for the simulation engine (web/rtr.py) and the RTR export
# Version: v03
import sys
import unittest
from pathlib import Path

# The web modules import each other as top-level modules (as in Pyodide), so put web/ on the path
sys.path.insert(0, str(Path(__file__).parent.parent / "web"))
from reports import exportRtrCsv, percentText, rtrHeaders, rtrRows, runSnapshot  # noqa: E402
from rtr import Simulation, splitNumbers, wholeSeconds  # noqa: E402

expectedFile = Path(__file__).parent / "Expected RTR Export.csv"


def column(row, header):
    return row[rtrHeaders.index(header)]


class RtrTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # One shared run at the default snapshot (seed 42, 10:15:00)
        cls.simulation = Simulation(42)
        cls.simulation.advanceTo("10:15:00")
        cls.rows = rtrRows(cls.simulation)

    def testHeaders(self):
        self.assertEqual(rtrHeaders, ("SPLIT", "STF", "AVL", "CIQ", "ON CLL", "AUX", "AR %", "OFF", "ABN",
                                      "LCW", "EWT", "ASA", "AHT", "Occ %", "AUX Time", "Avail Time",
                                      "Staffed Time"))

    def testOneRowPerSplitNoTotals(self):
        self.assertEqual([row[0] for row in self.rows], sorted(splitNumbers))
        for row in self.rows:
            self.assertEqual(len(row), len(rtrHeaders))

    def testStatusAddsUp(self):
        for splitState in self.simulation.splits:
            s = splitState.status(self.simulation.clock)
            self.assertEqual(s["STAFFED"], s["AVAILABLE"] + s["AGINRING"] + s["ONACD"] + s["INACW"]
                             + s["INAUX"] + s["OTHER"])
            self.assertEqual(s["INRING"], s["AGINRING"])

    def testOfferedAddsUp(self):
        for splitState in self.simulation.splits:
            items = splitState.items
            self.assertEqual(items["CALLSOFFERED"], items["ACDCALLS"] + items["ABNCALLS"])

    def testCalculatedColumns(self):
        # Recalculate each derived column from the raw items with plain floats
        byNumber = {row[0]: row for row in self.rows}
        for splitState in self.simulation.splits:
            items = splitState.items
            row = byNumber[splitState.config.split]
            acd, abn = items["ACDCALLS"], items["ABNCALLS"]
            self.assertGreater(acd, 0)
            # One-decimal rounding is off by at most 0.05; the extra 0.001 absorbs float error
            self.assertAlmostEqual(float(column(row, "AR %")), 100 * abn / (acd + abn), delta=0.051)
            self.assertAlmostEqual(column(row, "ASA"), items["ANSTIME"] / acd, delta=0.5)
            aht = (items["ACDTIME"] + items["ACWTIME"] + items["HOLDTIME"]) / acd
            self.assertAlmostEqual(column(row, "AHT"), aht, delta=0.5)
            occ = 100 * (items["I_ACDTIME"] + items["I_ACWTIME"]) / (items["I_STAFFTIME"] - items["I_AUXTIME"])
            self.assertAlmostEqual(float(column(row, "Occ %")), occ, delta=0.051)

    def testAhtIncludesHold(self):
        held = sum(s.items["HOLDTIME"] for s in self.simulation.splits)
        self.assertGreater(held, 0)
        split = next(s for s in self.simulation.splits if s.items["HOLDTIME"] > 0)
        items = split.items
        row = next(r for r in self.rows if r[0] == split.config.split)
        withoutHold = wholeSeconds(items["ACDTIME"] + items["ACWTIME"], items["ACDCALLS"])
        self.assertGreaterEqual(column(row, "AHT"), withoutHold)

    def testEwtIsZeroWhenAgentsAvailable(self):
        for splitState in self.simulation.splits:
            s = splitState.status(self.simulation.clock)
            if s["AVAILABLE"] > 0:
                self.assertEqual(s["EWTMEDIUM"], 0)

    def testTimeItemsFitStaffedTime(self):
        for splitState in self.simulation.splits:
            items = splitState.items
            parts = items["I_AVAILTIME"] + items["I_AUXTIME"] + items["I_ACDTIME"] + items["I_ACWTIME"]
            self.assertLessEqual(parts, items["I_STAFFTIME"])

    def testRepeatable(self):
        self.assertEqual(exportRtrCsv(runSnapshot(42, "10:15:00")), exportRtrCsv(self.rows))
        self.assertNotEqual(exportRtrCsv(runSnapshot(7, "10:15:00")), exportRtrCsv(self.rows))

    def testAdvanceInSteps(self):
        # The real-time page will advance a little at a time; that must match one long run
        stepped = Simulation(42)
        while stepped.clock < self.simulation.clock:
            stepped.advance(min(250, self.simulation.clock - stepped.clock))
        self.assertEqual(rtrRows(stepped), self.rows)

    def testStartOfDay(self):
        rows = runSnapshot(42, "08:00:00")
        for row in rows:
            self.assertEqual(row[1:], [0, 0, 0, 0, 0, "0", 0, 0, 0, 0, 0, 0, "0", 0, 0, 0])

    def testCsvFormat(self):
        text = exportRtrCsv(self.rows)
        self.assertTrue(text.endswith("\r\n"))
        lines = text.split("\r\n")[:-1]
        self.assertEqual(len(lines), len(splitNumbers) + 1)
        self.assertEqual(lines[0], ",".join(rtrHeaders))
        self.assertNotIn('"', text)
        self.assertNotIn("\n", text.replace("\r\n", ""))
        for line in lines:
            self.assertEqual(len(line.split(",")), len(rtrHeaders))
        text.encode("cp1252")  # raises if a character does not fit Windows-1252

    def testMatchesSavedExport(self):
        # Regression check: the saved file was produced by this module (seed 42, 10:15:00)
        self.assertEqual(exportRtrCsv(self.rows).encode("cp1252"), expectedFile.read_bytes())

    def testRounding(self):
        self.assertEqual(wholeSeconds(5, 2), 3)
        self.assertEqual(wholeSeconds(7, 0), 0)
        self.assertEqual(percentText(1, 8), "12.5")
        self.assertEqual(percentText(2, 3), "66.7")
        self.assertEqual(percentText(3, 0), "0")

    def testInvalidInput(self):
        for clockText in ("07:59:59", "20:00:01", "10:15", "10:75:00"):
            with self.assertRaises(ValueError):
                runSnapshot(42, clockText)
        with self.assertRaises(ValueError):
            Simulation(-1)


if __name__ == "__main__":
    unittest.main()
