# Purpose: unit tests for the fake CMS Supervisor object model (web/supervisor.py)
# Version: v02
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / "web"))
import reports  # noqa: E402
import rtr  # noqa: E402
from supervisor import CmsError, CvsApplication, CvsLog, NotModelledError, defaultServerNames  # noqa: E402

testsFolder = Path(__file__).parent
splitText = ";".join(str(s) for s in rtr.splitNumbers)
# Scratch files go to the workspace .temp folder when it exists, otherwise the system temp folder
workspaceTemp = Path(__file__).resolve().parents[1] / ".temp"  # the repo's scratch folder
scratchRoot = str(workspaceTemp) if workspaceTemp.is_dir() else None


def runExportScript(server, reportName, outputPath, splits=splitText):
    """Python copy of the .acsauto export block, step by step."""
    server.Reports.ACD = 1
    info = server.Reports.Reports(reportName)
    if info is None:
        log = CvsLog()
        log.AutoLogWrite(f"The report {reportName} was not found on ACD 1.")
        return None
    ok, rep = server.Reports.CreateReport(info)
    if not ok:
        return None
    rep.Window.Top = 2340
    rep.Window.Left = 16395
    rep.Window.Width = 13200
    rep.Window.Height = 11250
    rep.TimeZone = "default"
    rep.SetProperty("SPLIT(S)", splits)
    exported = rep.ExportData(str(outputPath), 44, 0, True, True, True)
    rep.Quit()
    if not server.Interactive:
        server.ActiveTasks.Remove(rep.TaskID)
    return exported


class SupervisorTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.app = CvsApplication(42, "10:15:00", "2026-06-01")

    def setUp(self):
        self.folder = tempfile.TemporaryDirectory(dir=scratchRoot)
        self.out = Path(self.folder.name)
        CvsLog.autoLog.clear()
        CvsLog.logFile = None

    def tearDown(self):
        CvsLog.logFile = None
        self.folder.cleanup()

    def server(self, position=1):
        return self.app.Servers.Item(position)

    def testScriptFlowMatchesSavedExports(self):
        # The first server uses the base seed, so the scripts' output matches the saved files
        server = self.server(1)
        self.assertTrue(runExportScript(server, reports.rtrReportName, self.out / "SR RES Export.csv"))
        self.assertTrue(runExportScript(server, reports.intervalReportName, self.out / "SR RES Interval Export.csv"))
        self.assertEqual((self.out / "SR RES Export.csv").read_bytes(),
                         (testsFolder / "Expected RTR Export.csv").read_bytes())
        self.assertEqual((self.out / "SR RES Interval Export.csv").read_bytes(),
                         (testsFolder / "Expected Interval Export.csv").read_bytes())
        self.assertEqual(server.ActiveTasks.Count, 0)

    def testServersHaveTheirOwnData(self):
        texts = []
        for position in (1, 2, 3):
            path = self.out / f"server{position}.csv"
            self.assertTrue(runExportScript(self.server(position), reports.rtrReportName, path))
            texts.append(path.read_bytes())
        self.assertEqual(len(set(texts)), 3)
        for text in texts:
            lines = text.decode("cp1252").split("\r\n")
            self.assertEqual(lines[0], ",".join(reports.rtrHeaders))
            self.assertEqual([int(line.split(",")[0]) for line in lines[1:-1]], list(rtr.splitNumbers))

    def testServersCollection(self):
        servers = self.app.Servers
        self.assertEqual(servers.Count, 3)
        self.assertEqual([servers.Item(i).Name for i in (1, 2, 3)], list(defaultServerNames))
        self.assertEqual([s.Name for s in servers], list(defaultServerNames))  # For Each
        for bad in (0, 4, "sales.cms.contoso.net", True):
            with self.assertRaises(CmsError):
                servers.Item(bad)
        self.assertIs(self.app.serverNamed("SALES.cms.contoso.net "), servers.Item(1))
        self.assertIsNone(self.app.serverNamed("other.cms.contoso.net"))
        self.assertEqual(self.server(2).ServerKey, "commercial.cms.contoso.net")

    def testReportNotFound(self):
        server = self.server(1)
        self.assertIsNone(server.Reports.Reports("Real-Time\\Designer\\SACT Active Skills"))
        self.assertIsNone(runExportScript(server, "Integrated\\Designer\\Missing", self.out / "x.csv"))
        self.assertEqual(CvsLog.autoLog, ["The report Integrated\\Designer\\Missing was not found on ACD 1."])
        self.assertEqual(server.Reports.CreateReport(None), (False, None))
        server.Reports.ACD = 2
        try:
            self.assertIsNone(server.Reports.Reports(reports.rtrReportName))
        finally:
            server.Reports.ACD = 1

    def testTasksAndQuit(self):
        server = self.server(1)
        ok, rep = server.Reports.CreateReport(server.Reports.Reports(reports.rtrReportName))
        self.assertTrue(ok)
        self.assertEqual(server.ActiveTasks.Count, 1)
        rep.Quit()
        self.assertEqual(server.ActiveTasks.Count, 1)  # Quit leaves the task; the script removes it
        with self.assertRaises(CmsError):
            rep.ExportData(str(self.out / "late.csv"), 44, 0, True, True, True)
        with self.assertRaises(CmsError):
            rep.SetProperty("SPLIT(S)", "1053")
        server.ActiveTasks.Remove(rep.TaskID)
        self.assertEqual(server.ActiveTasks.Count, 0)
        with self.assertRaises(CmsError):
            server.ActiveTasks.Remove(rep.TaskID)
        _, second = server.Reports.CreateReport(server.Reports.Reports(reports.rtrReportName))
        self.assertGreater(second.TaskID, rep.TaskID)
        server.ActiveTasks.Remove(second.TaskID)

    def testSetPropertyChecks(self):
        server = self.server(1)
        _, rep = server.Reports.CreateReport(server.Reports.Reports(reports.rtrReportName))
        try:
            for name, value in (("SPLIT(S)", "1053;9999"), ("SPLIT(S)", ""), ("Split/Skill", "1053")):
                with self.assertRaises(CmsError):
                    rep.SetProperty(name, value)
            rep.SetProperty("SPLIT(S)", "8364;1053")
            self.assertTrue(rep.ExportData(str(self.out / "two.csv"), 44, 0, True, True, True))
            lines = (self.out / "two.csv").read_text(encoding="cp1252").splitlines()
            self.assertEqual([line.split(",")[0] for line in lines[1:]], ["1053", "8364"])
        finally:
            server.ActiveTasks.Remove(rep.TaskID)

    def testExportOptions(self):
        app = CvsApplication(42, "08:00:30")  # no answered calls yet, so ASA and AHT are null
        server = app.Servers.Item(1)
        _, rep = server.Reports.CreateReport(server.Reports.Reports(reports.rtrReportName))
        rep.ExportData(str(self.out / "zero.csv"), 44, 0, True, True, True)
        rep.ExportData(str(self.out / "null.csv"), 44, 0, False, True, True)
        rep.ExportData(str(self.out / "nolabels.csv"), 44, 0, True, False, True)
        rep.ExportData(str(self.out / "tab.csv"), 9, 0, True, True, True)
        zero = (self.out / "zero.csv").read_text(encoding="cp1252").splitlines()
        null = (self.out / "null.csv").read_text(encoding="cp1252").splitlines()
        asa = reports.rtrHeaders.index("ASA")
        self.assertEqual(zero[1].split(",")[asa], "0")
        self.assertEqual(null[1].split(",")[asa], "")
        self.assertEqual((self.out / "nolabels.csv").read_text(encoding="cp1252").splitlines(), zero[1:])
        tab = (self.out / "tab.csv").read_text(encoding="cp1252").splitlines()
        self.assertEqual([line.split("\t") for line in tab], [line.split(",") for line in zero])

    def testExportFailuresAndLimits(self):
        server = self.server(1)
        _, rep = server.Reports.CreateReport(server.Reports.Reports(reports.rtrReportName))
        try:
            self.assertFalse(rep.ExportData(str(self.out / "missing" / "x.csv"), 44, 0, True, True, True))
            self.assertTrue(rep.lastError)
            with self.assertRaises(NotModelledError):
                rep.ExportData(str(self.out / "q.csv"), 44, 34, True, True, True)
            with self.assertRaises(NotModelledError):
                rep.ExportData(str(self.out / "d.csv"), 44, 0, True, True, False)
            with self.assertRaises(CmsError):
                rep.ExportData(str(self.out / "s.csv"), 32, 0, True, True, True)  # space is inside "ON CLL"
            with self.assertRaises(NotModelledError):
                rep.ReportView
        finally:
            server.ActiveTasks.Remove(rep.TaskID)

    def testSharedClock(self):
        app = CvsApplication(42, "10:00:00")
        app.advance(15 * 60)
        self.assertEqual({s.simulation.clock for s in app.Servers}, {rtr.parseClock("10:15:00")})
        self.assertTrue(runExportScript(app.Servers.Item(1), reports.rtrReportName, self.out / "a.csv"))
        self.assertEqual((self.out / "a.csv").read_bytes(), (testsFolder / "Expected RTR Export.csv").read_bytes())

    def testLogFile(self):
        CvsLog.logFile = self.out / "cvs.log"
        CvsLog().AutoLogWrite("first")
        CvsLog().AutoLogWrite("second")  # a new object each time, like the scripts
        self.assertEqual(CvsLog.autoLog, ["first", "second"])
        lines = CvsLog.logFile.read_text(encoding="cp1252").splitlines()
        self.assertEqual([line.split(" ", 2)[2] for line in lines], ["first", "second"])

    def testApplicationChecks(self):
        with self.assertRaises(ValueError):
            CvsApplication(serverNames=())
        with self.assertRaises(ValueError):
            CvsApplication(serverNames=("a", "A"))
        with self.assertRaises(ValueError):
            CvsApplication(rowDate="06/01/2026")
        self.assertFalse(self.app.Interactive)
        self.assertFalse(self.server(1).Interactive)


if __name__ == "__main__":
    unittest.main()
