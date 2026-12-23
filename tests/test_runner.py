# Purpose: end-to-end tests: unchanged .acsauto scripts run by windows/Invoke-AcsAuto.ps1 against the COM server
# Version: v03
# Skipped unless on Windows with pywin32 and the simulated Supervisor registered
# (python windows/comserver.py --register).
import os
import subprocess
import sys
import tempfile
import time
import unittest
from pathlib import Path

testsFolder = Path(__file__).resolve().parent
simulatorFolder = testsFolder.parent
runnerScript = simulatorFolder / "windows" / "Invoke-AcsAuto.ps1"
template = (testsFolder / "Sample Export.acsauto.txt").read_text(encoding="ascii")
workspaceTemp = simulatorFolder / ".temp"  # the repo's scratch folder
scratchRoot = str(workspaceTemp) if workspaceTemp.is_dir() else None
rtrName = "Integrated\\Designer\\S&R RTR - For Export"
intervalName = "Integrated\\Designer\\S&R RTR Interval - For Export"


def isRegistered():
    if sys.platform != "win32":
        return False
    try:
        import winreg
        import win32com  # noqa: F401  (pywin32 present)
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, "Software\\Classes\\ACSUP.cvsApplication\\CLSID"):
            return True
    except (ImportError, OSError):
        return False


@unittest.skipUnless(isRegistered(), "simulated Supervisor not registered for this user")
class RunnerTests(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory(dir=scratchRoot)
        self.out = Path(self.folder.name)

    def tearDown(self):
        self.folder.cleanup()

    def writeScript(self, reportName, fileName, server="sales.cms.contoso.net"):
        text = (template.replace("__REPORT__", reportName).replace("__SERVER__", server)
                .replace("__OUTPUT__", str(self.out)).replace("__FILE__", fileName))
        path = self.out / (Path(fileName).stem + ".acsauto")
        # Saved with a UTF-8 BOM, like Set-Content -Encoding UTF8 in the generator
        path.write_text(text, encoding="utf-8-sig")
        return path

    def runScript(self, scriptPath, *extra):
        command = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(runnerScript),
                   "-path", str(scriptPath), "-clock", "10:15:00", "-seed", "42", "-sleepSeconds", "0", *extra]
        result = subprocess.run(command, capture_output=True, text=True, timeout=180)
        return result.returncode, result.stdout + result.stderr

    def assertMatchesSaved(self, outputName, savedName):
        self.assertEqual((self.out / outputName).read_bytes(), (testsFolder / savedName).read_bytes())

    def testRtrScript(self):
        code, output = self.runScript(self.writeScript(rtrName, "SR RES Export.csv"))
        self.assertEqual(code, 0, output)
        self.assertMatchesSaved("SR RES Export.csv", "Expected RTR Export.csv")
        self.assertIn("Created sleep stub", output)
        self.assertEqual(output.count("ExportData at 10:15:00"), 1, output)

    def testIntervalScript32Bit(self):
        code, output = self.runScript(self.writeScript(intervalName, "SR RES Interval Export.csv"), "-bit32")
        self.assertEqual(code, 0, output)
        self.assertMatchesSaved("SR RES Interval Export.csv", "Expected Interval Export.csv")

    def testPasses(self):
        code, output = self.runScript(self.writeScript(rtrName, "SR RES Export.csv"), "-passes", "3")
        self.assertEqual(code, 0, output)
        self.assertEqual(output.count("ExportData at 10:15:00"), 3, output)

    def testMissingReportAsWritten(self):
        # The scripts assign an undeclared variable named Log, which is also a VBScript built-in
        # function. "Set Log = ..." fails with error 501 (Illegal assignment), and On Error Resume
        # Next hides it, so the "not found" line is never logged. The simulator reproduces this.
        code, output = self.runScript(self.writeScript("Real-Time\\Designer\\SACT Active Skills", "SACT Active.csv"))
        self.assertEqual(code, 0, output)
        self.assertIn("report not found: Real-Time\\Designer\\SACT Active Skills", output)
        self.assertNotIn("cvs.log:", output)
        self.assertFalse((self.out / "SACT Active.csv").exists())

    def testMissingReportWithDimLog(self):
        path = self.writeScript("Real-Time\\Designer\\SACT Active Skills", "SACT Active.csv")
        text = path.read_text(encoding="utf-8-sig").replace("Public Sub Main()", "Public Sub Main()\n        Dim Log", 1)
        path.write_text(text, encoding="utf-8-sig")
        code, output = self.runScript(path)
        self.assertEqual(code, 0, output)
        self.assertIn("cvs.log:", output)
        self.assertIn("The report Real-Time\\Designer\\SACT Active Skills was not found on ACD 1.", output)

    def testOtherServer(self):
        code, output = self.runScript(self.writeScript(rtrName, "SR SMB Export.csv", "commercial.cms.contoso.net"))
        self.assertEqual(code, 0, output)
        self.assertIn("Running against commercial.cms.contoso.net", output)
        self.assertNotEqual((self.out / "SR SMB Export.csv").read_bytes(),
                            (testsFolder / "Expected RTR Export.csv").read_bytes())

    def testUnknownServer(self):
        code, output = self.runScript(self.writeScript(rtrName, "x.csv", "other.cms.contoso.net"))
        self.assertEqual(code, 3, output)
        self.assertIn("not one of the simulated servers", output)


skillTemplate = (testsFolder / "Sample Skilling.acsauto.txt").read_text(encoding="ascii")
runFolder = simulatorFolder / "run"
skillChangesFile = runFolder / "agentskills.json"
skillChangesBackup = runFolder / "agentskills.json.testbackup"


def setUpModule():
    # Keep any skill changes the user has saved; tests start from the starting template
    if skillChangesFile.exists():
        skillChangesFile.replace(skillChangesBackup)


def tearDownModule():
    if skillChangesFile.exists():
        skillChangesFile.unlink()
    if skillChangesBackup.exists():
        skillChangesBackup.replace(skillChangesFile)


@unittest.skipUnless(isRegistered(), "simulated Supervisor not registered for this user")
class SkillingTests(unittest.TestCase):
    """The skilling VBA's generated script, run unchanged against AgentMgmt."""

    def setUp(self):
        import win32com.client
        self.folder = tempfile.TemporaryDirectory(dir=scratchRoot)
        self.out = Path(self.folder.name)
        # A client of our own keeps one server process alive so we can read the results
        self.app = win32com.client.Dispatch("ACSUP.cvsApplication")
        self.ids = self.app.SimLoginIds(1, 1053).split(";")[:3]
        self.cvsLog = runFolder / "cvs.log"
        self.logStart = self.cvsLog.read_bytes() if self.cvsLog.exists() else b""

    def tearDown(self):
        self.app.SimClearSkillChanges()
        self.app = None
        self.folder.cleanup()

    def writeSkillScript(self, agents, server="sales.cms.contoso.net"):
        flag = self.out / "Template Test.flg"
        text = (skillTemplate.replace("__SERVER__", server).replace("__GROUP__", "Test Group")
                .replace("__AGENTS__", agents).replace("__FLAG__", str(flag)))
        path = self.out / "Template Test 20260601101500_001.acsauto"
        path.write_text(text, encoding="ascii")  # the VBA writes with Print #, so ANSI text
        return path, flag

    def newLogLines(self):
        data = self.cvsLog.read_bytes() if self.cvsLog.exists() else b""
        if data.startswith(self.logStart):
            data = data[len(self.logStart):]
        return data.decode("cp1252").splitlines()

    def runScript(self, path):
        command = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(runnerScript),
                   "-path", str(path), "-clock", "09:00:00", "-seed", "42", "-sleepSeconds", "0"]
        result = subprocess.run(command, capture_output=True, text=True, timeout=180)
        return result.returncode, result.stdout + result.stderr

    def testScriptChangesSkills(self):
        path, flag = self.writeSkillScript(";".join(self.ids))
        code, output = self.runScript(path)
        self.assertEqual(code, 0, output)
        self.assertTrue(flag.exists(), output)  # the script ran to the end
        for loginId in self.ids:
            self.assertEqual(self.app.SimAgentSkills(1, loginId), "101:1;1053:2;1324:5;901:16")
        lines = self.newLogLines()
        self.assertEqual(len([l for l in lines if "successful" in l]), 3, lines)
        # Other agents keep the starting template
        other = self.app.SimLoginIds(1, 1324).split(";")[0]
        self.assertEqual(self.app.SimAgentSkills(1, other), "102:1;1324:2;901:16")  # APS, home split, site

    def testFailuresGoToCvsLog(self):
        path, flag = self.writeSkillScript(f"{self.ids[0]};9999999")
        code, output = self.runScript(path)
        self.assertEqual(code, 0, output)  # On Error Resume Next: the script itself carries on
        self.assertTrue(flag.exists())
        lines = self.newLogLines()
        self.assertTrue(any(self.ids[0] in l and "successful" in l for l in lines), lines)
        self.assertTrue(any("9999999" in l and "failed" in l and "not administered" in l for l in lines), lines)

    def testChangesOutlastTheServerProcess(self):
        import win32com.client
        path, flag = self.writeSkillScript(self.ids[0])
        self.assertEqual(self.runScript(path)[0], 0)
        self.app = None  # release our client; the server process exits
        time.sleep(4)
        self.app = win32com.client.Dispatch("ACSUP.cvsApplication")
        self.app.SimReset(42, "2026-06-02")  # another day: saved changes apply before login
        self.assertEqual(self.app.SimAgentSkills(1, self.ids[0]), "101:1;1053:2;1324:5;901:16")

    def testOpensThroughFileAssociation(self):
        # The skilling VBA runs each script with WScript.Shell.Run "<file>.acsauto" and waits for the flag
        path, flag = self.writeSkillScript(self.ids[1])
        os.startfile(str(path))
        deadline = time.time() + 120
        while not flag.exists() and time.time() < deadline:
            time.sleep(1)
        self.assertTrue(flag.exists(), "the associated runner did not finish the script")
        time.sleep(2)
        self.assertEqual(self.app.SimAgentSkills(1, self.ids[1]), "101:1;1053:2;1324:5;901:16")


def hasPywin32():
    try:
        import win32com  # noqa: F401
        return sys.platform == "win32"
    except ImportError:
        return False


@unittest.skipUnless(hasPywin32(), "needs Windows with pywin32")
class RegistrationLayoutTests(unittest.TestCase):
    """Checks the keys --register would write, without touching the registry."""

    def setUp(self):
        sys.path.insert(0, str(simulatorFolder / "windows"))
        import comserver
        self.comserver = comserver

    def testKeysForApplication(self):
        c = self.comserver
        keys = c.classKeys(c.appClsid, c.appProgId, "ComApplication", "desc")
        clsidKey = f"Software\\Classes\\CLSID\\{c.appClsid}"
        self.assertEqual(keys[f"Software\\Classes\\{c.appProgId}\\CLSID"], c.appClsid)
        self.assertEqual(keys[clsidKey + "\\PythonCOM"], "comserver.ComApplication")
        self.assertEqual(Path(keys[clsidKey + "\\PythonCOMPath"]), simulatorFolder / "windows")
        command = keys[clsidKey + "\\LocalServer32"]
        self.assertIn(str(Path(sys.executable).with_name("pythonw.exe")), command)
        self.assertTrue(command.endswith(c.appClsid))
        self.assertTrue(all(k.startswith("Software\\Classes\\") for k in keys))  # per-user Classes only

    def testProgIds(self):
        c = self.comserver
        self.assertEqual([p for _, p, _, _ in c.registeredClasses], ["ACSUP.cvsApplication", "ACSERR.cvsLog"])


if __name__ == "__main__":
    unittest.main()
