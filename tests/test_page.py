# Purpose: unit tests for web/page.py (the browser adapter), run in native Python
# Version: v02
import json
import sys
import unittest
from pathlib import Path

# page.py imports rtr the way Pyodide does (as a top-level module), so put web/ on the path
sys.path.insert(0, str(Path(__file__).parent.parent / "web"))
import page  # noqa: E402
import reports  # noqa: E402
import rtr  # noqa: E402


class PageTests(unittest.TestCase):
    def testResetStartsAtEight(self):
        view = json.loads(page.reset(42))
        self.assertEqual(view["clockText"], "08:00:00")
        self.assertEqual(view["headers"], list(reports.rtrHeaders))
        self.assertEqual(len(view["rows"]), len(rtr.splitNumbers))
        self.assertFalse(view["endOfDay"])

    def testChunkedAdvanceMatchesNativeExport(self):
        # The page simulates in 900-second chunks; the result must match one native run
        page.reset(42)
        target = page.targetSeconds("10:15:00")
        view = json.loads(page.view())
        while view["clock"] < target:
            view = json.loads(page.advance(min(900, target - view["clock"])))
        self.assertEqual(view["clockText"], "10:15:00")
        self.assertEqual(page.rtrCsvBytes(), reports.exportRtrCsv(reports.runSnapshot(42, "10:15:00")).encode("cp1252"))
        expected = reports.exportIntervalCsv(reports.runIntervalSnapshot(42, "10:15:00", "2026-06-01")).encode("cp1252")
        self.assertEqual(page.intervalCsvBytes("2026-06-01"), expected)

    def testSavedExportsMatch(self):
        page.reset(42)
        page.advance(page.targetSeconds("10:15:00") - rtr.dayStart)
        tests = Path(__file__).parent
        self.assertEqual(page.rtrCsvBytes(), (tests / "Expected RTR Export.csv").read_bytes())
        self.assertEqual(page.intervalCsvBytes("2026-06-01"), (tests / "Expected Interval Export.csv").read_bytes())

    def testAdvanceStopsAtEndOfDay(self):
        page.reset(1)
        view = json.loads(page.advance(13 * 3600))
        self.assertEqual(view["clockText"], "20:00:00")
        self.assertTrue(view["endOfDay"])
        self.assertEqual(json.loads(page.advance(60))["clockText"], "20:00:00")

    def testSeedFromJavaScriptFloat(self):
        self.assertEqual(json.loads(page.reset(7.0))["clockText"], "08:00:00")
        self.assertEqual(page.simulation.seed, 7)

    def testInvalidInput(self):
        for bad in ("07:00:00", "20:00:01", "1015", "10:15"):
            with self.assertRaises(ValueError):
                page.targetSeconds(bad)
        with self.assertRaises(ValueError):
            page.reset(-1)
        with self.assertRaises(ValueError):
            page.reset(1.5)
        with self.assertRaises(ValueError):
            page.intervalCsvBytes("06/01/2026")

    def testClockText(self):
        self.assertEqual(page.clockText(8 * 3600 + 5 * 60 + 9), "08:05:09")


if __name__ == "__main__":
    unittest.main()
