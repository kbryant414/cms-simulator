# Purpose: unit tests for report definitions (web/reports.py, web/reports.json) and agent login IDs
# Version: v01
import copy
import json
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / "web"))
import reports  # noqa: E402
import rtr  # noqa: E402

# A small valid definition used as the starting point for error tests
miniReport = {
    "name": "Test\\Mini",
    "rows": "split",
    "properties": [{"name": "SPLIT(S)", "type": "splitList"}],
    "columns": [
        {"heading": "SPLIT", "value": "SPLIT"},
        {"heading": "ACD", "value": "ACDCALLS"},
        {"heading": "Waiting", "value": "INQUEUE + INRING"},
        {"heading": "Not AUX", "value": "I_STAFFTIME - I_AUXTIME"},
        {"heading": "AHT", "value": "ACDTIME + ACWTIME + HOLDTIME", "per": "ACDCALLS", "format": "whole"},
    ],
}


def withChange(change):
    """Copy of miniReport with one change applied, wrapped as definition data."""
    report = copy.deepcopy(miniReport)
    change(report)
    return {"reports": [report]}


class DefinitionFileTests(unittest.TestCase):
    def testFileLoads(self):
        definitions = reports.loadDefinitions()
        self.assertEqual(set(definitions), {reports.rtrReportName, reports.intervalReportName})
        data = json.loads(reports.definitionsFile.read_text(encoding="utf-8"))
        self.assertEqual(len(data["reports"]), 2)

    def testHeadersMatchExportLayout(self):
        self.assertEqual(reports.rtrHeaders, ("SPLIT", "STF", "AVL", "CIQ", "ON CLL", "AUX", "AR %", "OFF", "ABN",
                                              "LCW", "EWT", "ASA", "AHT", "Occ %", "AUX Time", "Avail Time",
                                              "Staffed Time"))
        self.assertEqual(reports.intervalHeaders, ("ROW_DATE", "STARTTIME") + reports.rtrHeaders)
        self.assertEqual(reports.statusHeaders, ("STF", "AVL", "CIQ", "ON CLL", "AUX", "LCW", "EWT"))

    def testFindReport(self):
        self.assertIs(reports.findReport(reports.rtrReportName), reports.rtrDefinition)
        self.assertIsNone(reports.findReport("Real-Time\\Designer\\SACT Active Skills"))

    def testFileIsAscii(self):
        reports.definitionsFile.read_bytes().decode("ascii")


class DefinitionRuleTests(unittest.TestCase):
    def assertRejected(self, change, message):
        with self.assertRaises(ValueError) as caught:
            reports.parseDefinitions(withChange(change))
        self.assertIn(message, str(caught.exception))

    def testValidMiniDefinition(self):
        definition = reports.parseDefinitions({"reports": [miniReport]})["Test\\Mini"]
        kinds = [c.kind for c in definition.columns]
        self.assertEqual(kinds, ["row", "cumulative", "status", "cumulative", "cumulative"])
        self.assertEqual(definition.columns[3].terms, [(1, "I_STAFFTIME"), (-1, "I_AUXTIME")])

    def testUnknownItem(self):
        self.assertRejected(lambda r: r["columns"][1].update(value="ACDCALS"), "unknown CMS item 'ACDCALS'")

    def testBadExpression(self):
        self.assertRejected(lambda r: r["columns"][2].update(value="INQUEUE +"), "ends with an operator")
        self.assertRejected(lambda r: r["columns"][2].update(value="INQUEUE * INRING"), "expected + or -")

    def testMixedKinds(self):
        self.assertRejected(lambda r: r["columns"][2].update(value="INQUEUE + ACDCALLS"), "cannot mix")

    def testFormatRules(self):
        self.assertRejected(lambda r: r["columns"][4].update(format="seconds"), "ratio format")
        self.assertRejected(lambda r: r["columns"][1].update(format="whole"), "only to ratio columns")

    def testHeadingRules(self):
        self.assertRejected(lambda r: r["columns"][1].update(heading="A,B"), "without commas")
        self.assertRejected(lambda r: r["columns"][1].update(heading="SPLIT"), "unique")
        self.assertRejected(lambda r: r["columns"][1].update(heading="Caf\u00e9"), "plain ASCII")

    def testRowItemsInSplitReport(self):
        self.assertRejected(lambda r: r["columns"].append({"heading": "D", "value": "ROW_DATE"}),
                            "only available in interval reports")
        self.assertRejected(lambda r: r["columns"][0].update(value="SPLIT + SPLIT"), "stand alone")

    def testReportRules(self):
        self.assertRejected(lambda r: r.update(rows="agent"), "rows must be one of")
        self.assertRejected(lambda r: r["columns"][1].update(colour="red"), "unknown setting")
        with self.assertRaises(ValueError):
            reports.parseDefinitions({"reports": [miniReport, miniReport]})


class ReportRowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.simulation = rtr.Simulation(42)
        cls.simulation.advanceTo("10:15:00")
        cls.mini = reports.parseDefinitions({"reports": [miniReport]})["Test\\Mini"]

    def testNewDefinitionUsesEngineItems(self):
        # A report that exists only as a definition gets correct values from the engine
        rows = reports.reportRows(self.simulation, self.mini)
        for splitState, row in zip(sorted(self.simulation.splits, key=lambda s: s.config.split), rows):
            items, status = splitState.items, splitState.status(self.simulation.clock)
            self.assertEqual(row[0], splitState.config.split)
            self.assertEqual(row[1], items["ACDCALLS"])
            self.assertEqual(row[2], status["INQUEUE"] + status["INRING"])
            self.assertEqual(row[3], items["I_STAFFTIME"] - items["I_AUXTIME"])
            aht = rtr.wholeSeconds(items["ACDTIME"] + items["ACWTIME"] + items["HOLDTIME"], items["ACDCALLS"])
            self.assertEqual(row[4], aht)

    def testSplitProperty(self):
        rows = reports.rtrRows(self.simulation, {"SPLIT(S)": " 8364;1053;1053 "})
        self.assertEqual([r[0] for r in rows], [1053, 8364])
        allRows = {r[0]: r for r in reports.rtrRows(self.simulation)}
        self.assertEqual(rows, [allRows[1053], allRows[8364]])

    def testSplitPropertyOnIntervalReport(self):
        rows = reports.intervalRows(self.simulation, "2026-06-01", {"SPLIT(S)": "4629"})
        self.assertEqual({r[2] for r in rows}, {4629})
        self.assertEqual(len(rows), 5)

    def testSplitPropertyErrors(self):
        for value, message in (("", "at least one split"), ("1053;9999", "does not exist"), ("abc", "does not exist")):
            with self.assertRaises(ValueError) as caught:
                reports.rtrRows(self.simulation, {"SPLIT(S)": value})
            self.assertIn(message, str(caught.exception))
        with self.assertRaises(ValueError):
            reports.rtrRows(self.simulation, {"SKILL": "1053"})


class AgentIdTests(unittest.TestCase):
    def testSevenDigitUniqueIds(self):
        agents = rtr.Simulation(42).agents()
        ids = [loginId for _, loginId in agents]
        self.assertTrue(all(1000000 <= i <= 9999999 for i in ids))
        self.assertEqual(len(set(ids)), len(ids))
        self.assertEqual(len(agents), sum(len(s.agents) for s in rtr.Simulation(42).splits))

    def testRepeatableBySeed(self):
        self.assertEqual(rtr.Simulation(42).agents(), rtr.Simulation(42).agents())
        self.assertNotEqual(rtr.Simulation(42).agents(), rtr.Simulation(7).agents())


if __name__ == "__main__":
    unittest.main()
