"""COM wrapper for the fake CMS Supervisor (Windows only, needs pywin32).

Exposes web/supervisor.py as the COM classes ACSUP.cvsApplication and
ACSERR.cvsLog, so unchanged .acsauto scripts and VBA can call it. It runs as
an out-of-process server (pythonw.exe), registered for the current user only.

    python windows/comserver.py --register      add the per-user registration
    python windows/comserver.py --unregister    remove it again
    python windows/comserver.py --status        show what is registered and running
    python windows/comserver.py --stop          stop running servers (after code changes)

Registration writes only under HKEY_CURRENT_USER\\Software\\Classes, so it
needs no admin rights. It refuses to run if real Supervisor classes are
registered for the machine.
"""
# Version: v02

# Naming: COM member names copy the CMS interface (PascalCase); members that are
# not part of CMS start with "Sim" so they cannot be mistaken for real ones.

import sys

# COM starts this module with pythonw.exe and no -B, so stop it writing __pycache__ folders
# (only the modules imported below are covered; .gitignore covers this file's own cache)
sys.dont_write_bytecode = True

import argparse  # noqa: E402
import datetime  # noqa: E402
import json  # noqa: E402
import os  # noqa: E402
import weakref  # noqa: E402
import winreg  # noqa: E402
from pathlib import Path  # noqa: E402

windowsFolder = Path(__file__).resolve().parent
simulatorFolder = windowsFolder.parent
webFolder = simulatorFolder / "web"
runFolder = simulatorFolder / "run"  # logs and runner files; ignored by Git
if str(webFolder) not in sys.path:
    sys.path.insert(0, str(webFolder))

import pythoncom  # noqa: E402
import winerror  # noqa: E402
from win32com.client import VARIANT  # noqa: E402
from win32com.server.exception import COMException  # noqa: E402
from win32com.server.util import NewEnum, unwrap, wrap  # noqa: E402

import reports  # noqa: E402
import rtr  # noqa: E402
import supervisor  # noqa: E402

appClsid = "{302B6177-30A7-42D9-804B-519ECED1CAA4}"
logClsid = "{7554674E-A534-4241-93CE-EAB5B903B534}"
appProgId = "ACSUP.cvsApplication"
logProgId = "ACSERR.cvsLog"
activityLog = runFolder / "fakecms.log"  # what the fake did, for the runner to show
cvsLogFile = runFolder / "cvs.log"  # cvsLog.AutoLogWrite lines and skill change results (rolling, 10 KB)
skillChangesFile = runFolder / "agentskills.json"  # skill changes kept between server processes
runFolder.mkdir(exist_ok=True)
supervisor.CvsLog.logFile = cvsLogFile


def note(text):
    """Append a line to the activity log. Logging problems never break a script."""
    try:
        runFolder.mkdir(exist_ok=True)
        stamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(activityLog, "a", encoding="cp1252", errors="replace", newline="") as log:
            log.write(f"{stamp} {text}\r\n")
    except OSError:
        pass


def nothing():
    """VBScript Nothing: an object variant holding no object.

    Returning Python None would give Empty, and `Set x = <Empty>` fails with
    "Object required", so `If Info Is Nothing` checks would break.
    """
    return VARIANT(pythoncom.VT_DISPATCH, None)


def comErrors(function):
    """Turn errors from the model into COM errors, so VBScript sees Err.Description."""
    def wrapper(*args, **kwargs):
        try:
            return function(*args, **kwargs)
        except COMException:
            raise
        except (supervisor.CmsError, supervisor.NotModelledError, ValueError, TypeError) as error:
            note(f"error in {function.__name__}: {error}")
            raise COMException(description=str(error), scode=winerror.E_FAIL) from None
    wrapper.__name__ = function.__name__
    return wrapper


class ApplicationLink:
    """Child objects hold the application weakly.

    The application holds its servers, so a strong link back would form a cycle
    through COM objects that Python cannot free. The server process only exits
    when every COM object it handed out has been freed, so a cycle would keep
    it running (with old state) after the script ends.
    """

    @property
    def application(self):
        application = self.applicationRef()
        if application is None:
            raise COMException(description="The cvsApplication object has been released.", scode=winerror.E_FAIL)
        return application


class ComWindow:
    _public_methods_ = []  # pywin32 needs the list even when a class has no methods
    _public_attrs_ = ["Top", "Left", "Width", "Height"]

    def __init__(self, window):
        self.window = window

    Top = property(lambda self: self.window.Top, lambda self, v: setattr(self.window, "Top", int(v)))
    Left = property(lambda self: self.window.Left, lambda self, v: setattr(self.window, "Left", int(v)))
    Width = property(lambda self: self.window.Width, lambda self, v: setattr(self.window, "Width", int(v)))
    Height = property(lambda self: self.window.Height, lambda self, v: setattr(self.window, "Height", int(v)))


class ComReport(ApplicationLink):
    _public_methods_ = ["SetProperty", "ExportData", "Quit"]
    _public_attrs_ = ["TimeZone", "TaskID", "Window", "ReportView"]
    _readonly_attrs_ = ["TaskID", "Window", "ReportView"]

    def __init__(self, application, report):
        self.applicationRef = weakref.ref(application)
        self.report = report
        self.Window = wrap(ComWindow(report.Window))

    TaskID = property(lambda self: self.report.TaskID)
    TimeZone = property(lambda self: self.report.TimeZone,
                        lambda self, v: setattr(self.report, "TimeZone", str(v)))

    @property
    def ReportView(self):
        raise COMException(description="ReportView is not modelled by the simulator.", scode=winerror.E_NOTIMPL)

    @comErrors
    def SetProperty(self, name, value):
        self.report.SetProperty(str(name), str(value))
        note(f"[{self.report.server.Name}] task {self.report.TaskID} SetProperty {name} = {value}")

    @comErrors
    def ExportData(self, fileName, fieldSeparator, textDelimiter, nullToZero, labels, durSecs):
        self.application.syncClock()
        ok = self.report.ExportData(str(fileName), fieldSeparator, textDelimiter, nullToZero, labels, durSecs)
        detail = "written" if ok else f"FAILED ({self.report.lastError})"
        note(f"[{self.report.server.Name}] task {self.report.TaskID} ExportData at "
             f"{self.application.clockText()} -> {fileName}: {detail}")
        return bool(ok)

    @comErrors
    def Quit(self):
        self.report.Quit()


class ComReportInfo:
    # The report methods exist only to explain a known limitation (see CreateReport)
    _public_methods_ = ["SetProperty", "ExportData", "Quit"]
    _public_attrs_ = ["Name"]
    _readonly_attrs_ = ["Name"]

    def __init__(self, info):
        self.info = info

    Name = property(lambda self: self.info.Name)

    def notAReport(self, *args):
        raise COMException(
            description="This is report info, not a report: CreateReport put the info into Rep because only Rep "
                        "was passed ByRef. Pass Info as a variable, as in CreateReport(Info, Rep) (simulator limitation).",
            scode=winerror.E_FAIL)

    SetProperty = ExportData = Quit = notAReport


class ComReports(ApplicationLink):
    _public_methods_ = ["Reports", "CreateReport"]
    _public_attrs_ = ["ACD"]

    def __init__(self, application, reportsModel):
        self.applicationRef = weakref.ref(application)
        self.model = reportsModel

    ACD = property(lambda self: self.model.ACD, lambda self, v: setattr(self.model, "ACD", int(v)))

    @comErrors
    def Reports(self, name):
        info = self.model.Reports(str(name))
        if info is None:
            note(f"[{self.model.server.Name}] report not found: {name}")
            return nothing()
        return wrap(ComReportInfo(info))

    @comErrors
    def CreateReport(self, info, rep=None):
        """Returns (ok, info, rep). VBScript passes both variables ByRef, and pywin32
        assigns the extra tuple items to the ByRef arguments in order, so the
        script's Rep variable receives the new report and Info is left as it was.

        Limitation: pywin32 fills ByRef arguments by order, not position. If the
        first argument is an expression (passed by value), Rep receives the info
        object; its report methods then raise an explanatory error.
        """
        try:
            infoObject = unwrap(info).info
        except (ValueError, AttributeError, TypeError):
            return False, info, None
        ok, report = self.model.CreateReport(infoObject)
        if not ok:
            return False, info, None
        note(f"[{self.model.server.Name}] task {report.TaskID} CreateReport {infoObject.Name}")
        return True, info, wrap(ComReport(self.application, report))


class ComActiveTasks:
    _public_methods_ = ["Remove"]
    _public_attrs_ = ["Count"]
    _readonly_attrs_ = ["Count"]

    def __init__(self, tasks):
        self.tasks = tasks

    Count = property(lambda self: self.tasks.Count)

    @comErrors
    def Remove(self, taskId):
        self.tasks.Remove(int(taskId))


class ComAgentMgmt(ApplicationLink):
    """cvsSrv.AgentMgmt for "Change Agent Skills" scripts. Results go to run/cvs.log."""

    _public_methods_ = ["AcdStartUp", "OleAgentSetSkill_R16_1"]

    def __init__(self, application, manager):
        self.applicationRef = weakref.ref(application)
        self.manager = manager

    @comErrors
    def AcdStartUp(self, first, second, serverKey, fourth):
        return bool(self.manager.AcdStartUp(first, second, str(serverKey), fourth))

    @comErrors
    def OleAgentSetSkill_R16_1(self, acd, agentIds, callHandPref, directSkill, directFirst, serviceObjective,
                               numSkills, skillArray, warning=""):
        # VBScript passes SetArr as a two-dimensional array; pywin32 hands it over as rows
        # (a tuple per first index). Returning a single value leaves the script's ByRef
        # SetArr untouched.
        ok = self.manager.OleAgentSetSkill_R16_1(acd, str(agentIds), callHandPref, directSkill, directFirst,
                                                 serviceObjective, numSkills, skillArray, warning)
        self.application.saveSkillChanges()
        note(f"[{self.manager.server.Name}] Change Agent Skills for {agentIds}: {'all successful' if ok else 'see cvs.log'}")
        return bool(ok)


class ComServer:
    _public_methods_ = []
    _public_attrs_ = ["Name", "ServerKey", "Interactive", "Reports", "ActiveTasks", "AgentMgmt"]
    _readonly_attrs_ = _public_attrs_

    def __init__(self, application, server):
        self.server = server
        self.Reports = wrap(ComReports(application, server.Reports))
        self.ActiveTasks = wrap(ComActiveTasks(server.ActiveTasks))
        self.AgentMgmt = wrap(ComAgentMgmt(application, server.AgentMgmt))

    Name = property(lambda self: self.server.Name)
    ServerKey = property(lambda self: self.server.ServerKey)
    Interactive = property(lambda self: self.server.Interactive)


class ComServers(ApplicationLink):
    _public_methods_ = ["Item"]
    _public_attrs_ = ["Count"]
    _readonly_attrs_ = ["Count"]

    def __init__(self, application):
        self.applicationRef = weakref.ref(application)

    Count = property(lambda self: self.application.model.Servers.Count)

    @comErrors
    def Item(self, index):
        if isinstance(index, float) and index.is_integer():
            index = int(index)  # VBScript may pass whole numbers as doubles
        self.application.model.Servers.Item(index)  # checks the position like the real collection
        return self.application.wrappedServers[index - 1]

    def _NewEnum(self):
        return NewEnum(self.application.wrappedServers)  # For Each


class ComApplication:
    """ACSUP.cvsApplication. Starts at seed 42 following the real time of day.

    Sim* members are simulator controls, not CMS members:
      SimReset(seed, rowDate)  new simulation at 08:00:00 with a fixed clock
      SimSetClock("HH:MM:SS")  fixed clock (moves forward, or replays from 08:00 to go back)
      SimFollowRealTime(seed)  clock follows the PC clock (08:00 to 20:00), ROW_DATE = today
      SimClock                 current simulated time as text
      SimLoginIds(server)      login IDs working today on server position 1..Count, "id;id;..."
      SimAgentSkills(server, loginId)  an agent's skills as "skill:level;..."
      SimClearSkillChanges()   forget saved skill changes (back to the starting template)

    Successful skill changes are saved in run/agentskills.json and applied whenever a
    simulation is (re)built, so they outlast the server process like real CMS skills.
    """

    _reg_clsid_ = appClsid
    _reg_progid_ = appProgId
    _reg_desc_ = "CMS Supervisor (simulated)"
    _public_methods_ = ["SimReset", "SimSetClock", "SimFollowRealTime", "SimLoginIds", "SimAgentSkills",
                        "SimClearSkillChanges"]
    _public_attrs_ = ["Servers", "Interactive", "Name", "Version", "SimClock"]
    _readonly_attrs_ = ["Servers", "Name", "Version", "SimClock"]

    def __init__(self):
        self.followRealTime = False
        self.SimFollowRealTime(42)

    Name = property(lambda self: self.model.Name)
    Version = property(lambda self: self.model.Version)
    Interactive = property(lambda self: self.model.Interactive,
                           lambda self, v: setattr(self.model, "Interactive", bool(v)))
    SimClock = property(lambda self: self.clockText())

    @staticmethod
    def loadSkillChanges():
        try:
            return json.loads(skillChangesFile.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return {}

    def saveSkillChanges(self):
        runFolder.mkdir(exist_ok=True)
        data = {server: {str(loginId): {str(skill): level for skill, level in skills.items()}
                         for loginId, skills in agents.items()}
                for server, agents in self.model.skillChanges.items()}
        skillChangesFile.write_text(json.dumps(data, indent=2, sort_keys=True), encoding="utf-8")

    def refreshSkillChanges(self):
        """Apply changes saved by other cvsApplication objects (each CreateObject gets its own)."""
        for server in self.model.Servers:
            known = self.model.skillChanges.get(server.Name, {})
            for loginId, skills in self.loadSkillChanges().get(server.Name, {}).items():
                skills = {int(k): int(v) for k, v in skills.items()}
                if known.get(int(loginId)) != skills:
                    try:
                        server.simulation.setAgentSkills(int(loginId), skills)
                        self.model.recordSkillChange(server, int(loginId), skills)
                    except ValueError:
                        pass

    def serverAt(self, position):
        if isinstance(position, float) and position.is_integer():
            position = int(position)
        return self.model.Servers.Item(position)

    @comErrors
    def SimLoginIds(self, position, split=0):
        server = self.serverAt(position)
        ids = [loginId for home, loginId in server.simulation.agents() if not int(split) or home == int(split)]
        return ";".join(str(i) for i in ids)

    @comErrors
    def SimAgentSkills(self, position, loginId):
        self.refreshSkillChanges()
        skills = self.serverAt(position).simulation.agentSkills(int(loginId))
        if skills is None:
            raise ValueError(f"Agent {loginId} is not administered on this server.")
        return ";".join(f"{skill}:{level}" for skill, level in sorted(skills.items(), key=lambda p: (p[1], p[0])))

    @comErrors
    def SimClearSkillChanges(self):
        if skillChangesFile.exists():
            skillChangesFile.unlink()
        self.build(self.seed, self.model.rowDate, self.clockText())
        note("saved skill changes cleared")

    def build(self, seed, rowDate, clockText):
        self.model = supervisor.CvsApplication(int(seed), clockText, rowDate, skillChanges=self.loadSkillChanges())
        self.wrappedServers = [wrap(ComServer(self, s)) for s in self.model.Servers]
        self.Servers = wrap(ComServers(self))
        note(f"simulation reset: seed {seed}, ROW_DATE {rowDate}, clock {clockText}, "
             f"{'following real time' if self.followRealTime else 'fixed clock'}")

    def clockText(self):
        seconds = self.model.clock
        return f"{seconds // 3600:02d}:{seconds % 3600 // 60:02d}:{seconds % 60:02d}"

    @staticmethod
    def realClockSeconds():
        now = datetime.datetime.now()
        seconds = now.hour * 3600 + now.minute * 60 + now.second
        return min(max(seconds, rtr.dayStart), rtr.dayEnd)

    def syncClock(self):
        """Before data is read: pick up skill changes saved elsewhere, and in real-time mode
        catch the simulation up to the PC clock."""
        self.refreshSkillChanges()
        if not self.followRealTime:
            return
        today = datetime.date.today().isoformat()
        target = self.realClockSeconds()
        if today != self.model.rowDate or target < self.model.clock:
            self.build(self.seed, today, "08:00:00")  # new day: start again
        self.model.advance(target - self.model.clock)

    @comErrors
    def SimReset(self, seed=42, rowDate=reports.defaultDate):
        self.followRealTime = False
        self.seed = int(seed)
        self.build(self.seed, str(rowDate), "08:00:00")

    @comErrors
    def SimSetClock(self, clockText):
        target = rtr.parseClock(str(clockText))
        if not rtr.dayStart <= target <= rtr.dayEnd:
            raise ValueError("Choose a time from 08:00:00 to 20:00:00.")
        self.followRealTime = False
        if target < self.model.clock:
            self.build(self.seed, self.model.rowDate, "08:00:00")  # the simulation only runs forward
        self.model.advance(target - self.model.clock)
        note(f"clock set to {self.clockText()}")

    @comErrors
    def SimFollowRealTime(self, seed=42):
        self.followRealTime = True
        self.seed = int(seed)
        self.build(self.seed, datetime.date.today().isoformat(), "08:00:00")
        self.syncClock()


class ComLog:
    """ACSERR.cvsLog. Lines go to run/cvs.log (the real object writes Supervisor's cvs.log)."""

    _reg_clsid_ = logClsid
    _reg_progid_ = logProgId
    _reg_desc_ = "CMS Supervisor log (simulated)"
    _public_methods_ = ["AutoLogWrite"]

    @comErrors
    def AutoLogWrite(self, text):
        supervisor.CvsLog().AutoLogWrite(str(text))


# --- Per-user registration -------------------------------------------------

registeredClasses = ((appClsid, appProgId, "ComApplication", ComApplication._reg_desc_),
                     (logClsid, logProgId, "ComLog", ComLog._reg_desc_))
registryViews = (("64-bit", winreg.KEY_WOW64_64KEY), ("32-bit", winreg.KEY_WOW64_32KEY))
markerName = "FakeCmsSimulator"  # value that marks keys this script created


def localServerCommand(clsid):
    import win32com.server.localserver as localserver
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    return f'"{pythonw}" "{Path(localserver.__file__)}" {clsid}'


def classKeys(clsid, progId, className, description):
    """Registry subkey (under HKCU) -> default value, for one class."""
    clsidKey = f"Software\\Classes\\CLSID\\{clsid}"
    return {
        clsidKey: description,
        clsidKey + "\\LocalServer32": localServerCommand(clsid),
        clsidKey + "\\ProgID": progId,
        clsidKey + "\\PythonCOM": f"comserver.{className}",  # read by pywin32's class factory
        clsidKey + "\\PythonCOMPath": str(windowsFolder),
        f"Software\\Classes\\{progId}": description,
        f"Software\\Classes\\{progId}\\CLSID": clsid,
    }


fileProgId = "CmsSimulator.AcsAuto"  # .acsauto files open with the runner (Supervisor's script host does this for real)


def fileKeys():
    """Registry subkey (under HKCU) -> default value for the .acsauto file association."""
    systemRoot = Path(os.environ.get("SystemRoot", r"C:\Windows"))
    shell = systemRoot / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
    runner = windowsFolder / "Invoke-AcsAuto.ps1"
    command = f'"{shell}" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "{runner}" -path "%1"'
    return {
        "Software\\Classes\\.acsauto": fileProgId,
        f"Software\\Classes\\{fileProgId}": "CMS Supervisor script (simulated)",
        f"Software\\Classes\\{fileProgId}\\shell\\open\\command": command,
    }


def readDefault(root, path, view):
    try:
        with winreg.OpenKey(root, path, 0, winreg.KEY_READ | view) as key:
            return winreg.QueryValueEx(key, "")[0]
    except OSError:
        return None


def deleteTree(path, view):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_ALL_ACCESS | view) as key:
            while True:
                try:
                    child = winreg.EnumKey(key, 0)
                except OSError:
                    break
                deleteTree(f"{path}\\{child}", view)
        winreg.DeleteKeyEx(winreg.HKEY_CURRENT_USER, path, view, 0)
    except FileNotFoundError:
        pass


def checkMachineClasses():
    """Real Supervisor registers for the machine; never shadow it."""
    for _, progId, _, _ in registeredClasses:
        for _, view in registryViews:
            if readDefault(winreg.HKEY_LOCAL_MACHINE, f"Software\\Classes\\{progId}\\CLSID", view):
                raise SystemExit(f"{progId} is registered for this machine (real Supervisor?). Not registering.")


def register(force=False):
    checkMachineClasses()
    for clsid, progId, className, description in registeredClasses:
        existing = readDefault(winreg.HKEY_CURRENT_USER, f"Software\\Classes\\{progId}\\CLSID", 0)
        if existing and existing.upper() != clsid and not force:
            raise SystemExit(f"{progId} already points to {existing} for this user. Use --force to replace it.")
        for viewName, view in registryViews:
            for path, value in classKeys(clsid, progId, className, description).items():
                with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_WRITE | view) as key:
                    winreg.SetValueEx(key, "", 0, winreg.REG_SZ, value)
            with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, f"Software\\Classes\\CLSID\\{clsid}", 0,
                                    winreg.KEY_WRITE | view) as key:
                winreg.SetValueEx(key, markerName, 0, winreg.REG_SZ, str(simulatorFolder))
        print(f"Registered {progId} {clsid} for the current user (64-bit and 32-bit views).")
    # .acsauto association: only take it over if it is unset or already ours
    current = readDefault(winreg.HKEY_CURRENT_USER, "Software\\Classes\\.acsauto", 0)
    if current and current != fileProgId and not force:
        print(f".acsauto already opens with {current}; left unchanged (use --force to replace).")
    else:
        for path, value in fileKeys().items():
            with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_WRITE) as key:
                winreg.SetValueEx(key, "", 0, winreg.REG_SZ, value)
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, f"Software\\Classes\\{fileProgId}", 0, winreg.KEY_WRITE) as key:
            winreg.SetValueEx(key, markerName, 0, winreg.REG_SZ, str(simulatorFolder))
        print("Registered .acsauto files to open with windows\\Invoke-AcsAuto.ps1 (following the PC clock).")
    print(f"Server: {localServerCommand(appClsid).split(' {')[0]}")


def unregister():
    for clsid, progId, _, _ in registeredClasses:
        for viewName, view in registryViews:
            clsidPath = f"Software\\Classes\\CLSID\\{clsid}"
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, clsidPath, 0, winreg.KEY_READ | view) as key:
                    winreg.QueryValueEx(key, markerName)  # only remove keys this script created
                deleteTree(clsidPath, view)
            except FileNotFoundError:
                pass
            pointer = readDefault(winreg.HKEY_CURRENT_USER, f"Software\\Classes\\{progId}\\CLSID", view)
            if pointer and pointer.upper() == clsid:
                deleteTree(f"Software\\Classes\\{progId}", view)
        print(f"Unregistered {progId} for the current user.")
    if readDefault(winreg.HKEY_CURRENT_USER, "Software\\Classes\\.acsauto", 0) == fileProgId:
        deleteTree("Software\\Classes\\.acsauto", 0)
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, f"Software\\Classes\\{fileProgId}", 0, winreg.KEY_READ) as key:
            winreg.QueryValueEx(key, markerName)
        deleteTree(f"Software\\Classes\\{fileProgId}", 0)
        print("Removed the .acsauto file association.")
    except FileNotFoundError:
        pass


def runningServers():
    """Process IDs of fake server processes (pythonw.exe started for one of our class IDs)."""
    import win32com.client
    wmi = win32com.client.GetObject("winmgmts:")
    found = []
    for process in wmi.ExecQuery("SELECT ProcessId, CommandLine FROM Win32_Process WHERE Name = 'pythonw.exe'"):
        command = process.CommandLine or ""
        if appClsid in command or logClsid in command:
            found.append(int(process.ProcessId))
    return found


def stopServers():
    """Stop running fake servers, for example so code changes take effect. Scripts using them will fail."""
    import os
    import signal
    pids = runningServers()
    for pid in pids:
        os.kill(pid, signal.SIGTERM)  # TerminateProcess on Windows
    print(f"Stopped {len(pids)} simulated Supervisor server process(es).")


def status():
    print(f"Running server processes: {len(runningServers())}")
    for clsid, progId, _, _ in registeredClasses:
        pointer = readDefault(winreg.HKEY_CURRENT_USER, f"Software\\Classes\\{progId}\\CLSID", 0)
        print(f"{progId}: {'registered' if pointer and pointer.upper() == clsid else 'not registered'}")
        for viewName, view in registryViews:
            command = readDefault(winreg.HKEY_CURRENT_USER, f"Software\\Classes\\CLSID\\{clsid}\\LocalServer32", view)
            print(f"  {viewName}: {command or '-'}")
    association = readDefault(winreg.HKEY_CURRENT_USER, "Software\\Classes\\.acsauto", 0)
    print(f".acsauto files: {'open with the runner' if association == fileProgId else association or 'no per-user association'}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Register the simulated CMS Supervisor COM classes for this user.")
    action = parser.add_mutually_exclusive_group(required=True)
    action.add_argument("--register", action="store_true")
    action.add_argument("--unregister", action="store_true")
    action.add_argument("--status", action="store_true")
    action.add_argument("--stop", action="store_true", help="stop running server processes (after code changes)")
    parser.add_argument("--force", action="store_true", help="replace another per-user registration of the ProgIDs")
    args = parser.parse_args()
    if args.register:
        register(args.force)
    elif args.unregister:
        stopServers()
        unregister()
    elif args.stop:
        stopServers()
    else:
        status()
