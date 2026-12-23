"""Fake Avaya CMS Supervisor object model, backed by the simulation.

Mirrors the objects and members the .acsauto scripts and VBA in this project
use, so a later COM wrapper can expose them unchanged:

    cvsApplication.Servers.Count / .Item(i)        (1-based; no lookup by name)
    cvsSrv.Name, .ServerKey, .Interactive, .Reports, .ActiveTasks
    cvsSrv.Reports.ACD, .Reports(name), .CreateReport(info, rep)
    rep.Window.Top/Left/Width/Height, .TimeZone, .SetProperty, .ExportData,
        .Quit, .TaskID
    cvsSrv.ActiveTasks.Count, .Remove(taskId)
    cvsSrv.AgentMgmt.AcdStartUp, .OleAgentSetSkill_R16_1  (Change Agent Skills)
    ACSERR.cvsLog: .AutoLogWrite(text)         (rolling cvs.log, 10 KB)

Each server has its own simulation (same split numbers, different seed). Seeds come
from cmsdata.daySeed (base seed, server position and ROW_DATE), the same rule the
warehouse tables use, so a day's exports match that day's hsplit rows. On
2026-06-01 the first server uses the base seed, matching the saved expected files.
Behaviour comes from the scripts, the Avaya CMS documentation and the author's
experience. It is not verified against a real CMS installation.
"""
# Version: v03

# Naming: member names copy the CMS COM interface (PascalCase, for example
# ExportData) because scripts call them by those names. Like library names, they
# are an exception to the camelCase rule. Our own helpers use camelCase.
# Keep this module free of Windows APIs; the COM wrapper adds those separately.

import datetime
from pathlib import Path

import cmsdata
import reports
import rtr

defaultServerNames = ("sales.cms.contoso.net", "commercial.cms.contoso.net", "os.cms.contoso.net")
modelledAcd = 1


class CmsError(Exception):
    """An error the real Supervisor would raise to the script (a COM error)."""


class NotModelledError(NotImplementedError):
    """A real CMS feature this fake does not simulate. Raised so tests notice."""


class CvsLog:
    """ACSERR.cvsLog. AutoLogWrite adds a line to the shared automation log.

    The real object writes to Supervisor's cvs.log. Here every instance shares
    autoLog (and logFile, when set), because scripts create a new object each time.
    """

    autoLog = []  # text of each line written, oldest first
    logFile = None  # optional Path; lines are appended with a wall-clock timestamp

    maxBytes = 10 * 1024  # the file rolls: oldest lines are dropped to stay under this size

    def AutoLogWrite(self, text):
        CvsLog.write(text)

    @staticmethod
    def write(text):
        """Add one line (also used for skill change results, as Supervisor does)."""
        text = str(text)
        CvsLog.autoLog.append(text)
        if CvsLog.logFile is None:
            return
        stamp = datetime.datetime.now().strftime("%m/%d/%Y %H:%M:%S")
        path = Path(CvsLog.logFile)
        with open(path, "a", encoding="cp1252", errors="replace", newline="") as log:
            log.write(f"{stamp} {text}\r\n")
        if path.stat().st_size > CvsLog.maxBytes:
            data = path.read_bytes()
            lines = data.split(b"\r\n")[:-1]
            while lines and sum(len(line) + 2 for line in lines) > CvsLog.maxBytes:
                lines.pop(0)  # drop the oldest line
            path.write_bytes(b"".join(line + b"\r\n" for line in lines))


class CvsWindow:
    """Report window position and size. Stored only; nothing is drawn."""

    def __init__(self):
        self.Top = 0
        self.Left = 0
        self.Width = 0
        self.Height = 0


class CvsReportInfo:
    """What Reports(name) returns: the report found in the catalog."""

    def __init__(self, definition):
        self.definition = definition
        self.Name = definition.name


class CvsReport:
    """A running report task created by CreateReport."""

    def __init__(self, server, definition, taskId):
        self.server = server
        self.definition = definition
        self.TaskID = taskId
        self.Window = CvsWindow()
        self.TimeZone = "default"  # stored; the simulation has one time zone
        self.properties = {}
        self.closed = False
        self.lastError = ""

    @property
    def ReportView(self):
        raise NotModelledError("ReportView is not modelled (only the dropped SACT report used it).")

    def checkOpen(self):
        if self.closed:
            raise CmsError(f"The report {self.definition.name} has been closed (Quit).")

    def SetProperty(self, name, value):
        """Set an input property, for example SPLIT(S) = "1053;1324". Checked straight away."""
        self.checkOpen()
        trial = dict(self.properties)
        trial[name] = value
        try:
            reports.selectSplits(self.server.simulation, self.definition, trial)
        except ValueError as error:
            raise CmsError(str(error)) from None
        self.properties = trial

    def ExportData(self, fileName, fieldSeparator, textDelimiter, nullToZero, labels, durSecs):
        """Write the report to fileName like CMS ExportData. Returns True on success.

        fieldSeparator is a character code (44 = comma, 9 = tab). Only the
        options the scripts use are modelled: no text qualifier (textDelimiter
        0) and durations in seconds (durSecs True). Writing fails (returns
        False) if the folder does not exist or the file cannot be written.
        """
        self.checkOpen()
        if int(textDelimiter) != 0:
            raise NotModelledError("Only textDelimiter 0 (no text qualifier) is modelled.")
        if not bool(durSecs):
            raise NotModelledError("Only durSecs True (durations in seconds) is modelled.")
        code = int(fieldSeparator)
        if not 1 <= code <= 126:
            raise CmsError(f"Field separator {code} is not a character code.")
        separator = chr(code)
        rows = reports.reportRows(self.server.simulation, self.definition, self.properties,
                                  self.server.rowDate, bool(nullToZero))
        # With no text qualifier, a separator that appears in the data would corrupt the file
        cells = list(self.definition.headers) + [str(v) for row in rows for v in row]
        if any(separator in cell for cell in cells):
            raise CmsError(f"Field separator {separator!r} appears in the report data.")
        text = reports.exportCsv(self.definition, rows, separator, bool(labels))
        try:
            Path(fileName).write_bytes(text.encode("cp1252"))
        except OSError as error:
            self.lastError = str(error)
            return False
        self.lastError = ""
        return True

    def Quit(self):
        """Close the report. The task stays in ActiveTasks until the script removes it."""
        self.closed = True


class CvsActiveTasks:
    def __init__(self):
        self.tasks = {}  # task ID -> CvsReport

    @property
    def Count(self):
        return len(self.tasks)

    def Remove(self, taskId):
        if taskId not in self.tasks:
            raise CmsError(f"There is no active task {taskId}.")
        del self.tasks[taskId]


class CvsReports:
    """cvsSrv.Reports: the report catalog for the selected ACD."""

    def __init__(self, server):
        self.server = server
        self.ACD = modelledAcd

    def Reports(self, name):
        """The report's info, or None (Nothing in VBScript) when it is not found."""
        if int(self.ACD) != modelledAcd:
            return None  # only ACD 1 has reports in the simulation
        definition = reports.findReport(name)
        return CvsReportInfo(definition) if definition else None

    def CreateReport(self, info):
        """Start a report task. Returns (ok, report), the way COM returns the ByRef Rep argument."""
        if not isinstance(info, CvsReportInfo):
            return False, None
        report = self.server.application.newReport(self.server, info.definition)
        self.server.ActiveTasks.tasks[report.TaskID] = report
        return True, report


class CvsAgentMgmt:
    """cvsSrv.AgentMgmt: ACD administration, as recorded "Change Agent Skills" scripts use it.

        AgMngObj.AcdStartUp -1, "", cvsSrv.ServerKey, -1
        AgMngObj.OleAgentSetSkill_R16_1 acd, "id1;id2", 1, 0, 0, 0, count, SetArr, ""

    SetArr is a two-dimensional array filled from row 1: column 1 is the skill and
    column 2 its level (columns 3 and 4 are 0 in recorded scripts). Each agent's
    result goes to cvs.log, like Supervisor does.
    """

    def __init__(self, server):
        self.server = server
        self.started = False

    def AcdStartUp(self, first, second, serverKey, fourth):
        if str(serverKey) != self.server.ServerKey:
            raise CmsError(f"AcdStartUp: server key {serverKey} does not match {self.server.ServerKey}.")
        self.started = True
        return True

    def OleAgentSetSkill_R16_1(self, acd, agentIds, callHandPref, directSkill, directFirst, serviceObjective,
                               numSkills, skillArray, warning=""):
        """Change the skills of each agent in agentIds (separated by ";"). True if all succeed."""
        if not self.started:
            raise CmsError("Call AcdStartUp before changing agent skills.")
        if int(acd) != modelledAcd:
            raise CmsError(f"ACD {acd} is not available; only ACD {modelledAcd} is simulated.")
        if int(callHandPref) != 1:
            raise NotModelledError("Only call handling preference 1 (skill level) is modelled.")
        if int(directSkill) or int(directFirst) or int(serviceObjective):
            raise NotModelledError("Direct agent skills and service objectives are not modelled.")
        skills = self.readSkills(skillArray, int(numSkills))
        ids = [part.strip() for part in str(agentIds).split(";") if part.strip()]
        if not ids:
            raise CmsError("No agent IDs given.")
        allOk = True
        skillText = ", ".join(f"{skill} (level {level})" for skill, level in skills.items())
        for loginId in ids:
            try:
                if not loginId.isdigit():
                    raise ValueError(f"Agent ID {loginId} is not a number.")
                self.server.simulation.setAgentSkills(int(loginId), skills)
                self.server.application.recordSkillChange(self.server, int(loginId), skills)
                CvsLog.write(f"Change Agent Skills: ACD {acd} agent {loginId} on {self.server.Name}: "
                             f"successful. Skills: {skillText}")
            except ValueError as error:
                allOk = False
                CvsLog.write(f"Change Agent Skills: ACD {acd} agent {loginId} on {self.server.Name}: "
                             f"failed. {error}")
        return allOk

    @staticmethod
    def readSkills(skillArray, numSkills):
        """Rows 1..numSkills of the array as {skill: level}."""
        rows = [list(row) for row in skillArray]
        if numSkills < 1 or len(rows) <= numSkills:
            raise CmsError(f"The skill array has {max(len(rows) - 1, 0)} skill row(s), not {numSkills}.")
        skills = {}
        for row in rows[1:numSkills + 1]:
            try:
                skill, level = int(row[1]), int(row[2])
            except (TypeError, ValueError, IndexError):
                raise CmsError(f"Skill array row {row} needs a skill number and a level.") from None
            if skill in skills:
                raise CmsError(f"Skill {skill} appears more than once.")
            skills[skill] = level
        return skills


class CvsServer:
    """One CMS server (cvsSrv) with its own simulated contact centre."""

    def __init__(self, application, name, seed, roster=None):
        self.application = application
        self.Name = name
        self.ServerKey = name  # what the skilling scripts pass to AcdStartUp; real format unknown
        self.simulation = rtr.Simulation(seed, roster)
        self.Reports = CvsReports(self)
        self.ActiveTasks = CvsActiveTasks()
        self.AgentMgmt = CvsAgentMgmt(self)

    @property
    def Interactive(self):
        return self.application.Interactive

    @property
    def rowDate(self):
        return self.application.rowDate


class CvsServers:
    """cvsApp.Servers: the servers Supervisor is signed in to. 1-based, like the real collection."""

    def __init__(self, servers):
        self.servers = list(servers)

    @property
    def Count(self):
        return len(self.servers)

    def Item(self, index):
        # Lookup by name is not supported by the real collection, so only whole numbers work here
        if isinstance(index, bool) or not isinstance(index, int):
            raise CmsError("Servers.Item takes a position (1 to Count), not a name.")
        if not 1 <= index <= len(self.servers):
            raise CmsError(f"Servers.Item({index}) is out of range (1 to {len(self.servers)}).")
        return self.servers[index - 1]

    def __iter__(self):
        return iter(self.servers)  # supports For Each

    def __len__(self):
        return len(self.servers)


class CvsApplication:
    """ACSUP.cvsApplication: Supervisor, signed in to each fake server.

    All servers share one simulated clock, starting at clockText. rowDate
    (YYYY-MM-DD) is the ROW_DATE written in interval reports.
    """

    Name = "CMS Supervisor (simulated)"
    Version = "simulated-1"

    def __init__(self, seed=42, clockText="10:15:00", rowDate=reports.defaultDate,
                 serverNames=defaultServerNames, interactive=False, skillChanges=None):
        """skillChanges ({server name: {login ID: {skill: level}}}) are earlier skill changes
        to keep: they apply before agents log in, as CMS keeps administered skills."""
        reports.rowDateText(rowDate)  # check the date up front
        if not serverNames:
            raise ValueError("At least one server is needed.")
        if len({n.lower() for n in serverNames}) != len(serverNames):
            raise ValueError("Server names must be unique.")
        self.rowDate = rowDate
        self.Interactive = bool(interactive)
        self.nextTaskId = 1
        rosters = cmsdata.serverRosters(seed, len(serverNames))  # the same agents every day
        self.Servers = CvsServers(CvsServer(self, name, cmsdata.daySeed(seed, index, rowDate), rosters[index])
                                  for index, name in enumerate(serverNames))
        self.skillChanges = {}  # server name -> {login ID: skills}, every change kept so far
        for server in self.Servers:
            for loginId, skills in (skillChanges or {}).get(server.Name, {}).items():
                try:
                    server.simulation.setAgentSkills(int(loginId), {int(k): int(v) for k, v in skills.items()})
                    self.skillChanges.setdefault(server.Name, {})[int(loginId)] = dict(skills)
                except ValueError:
                    pass  # a saved change that no longer fits this roster
        self.advanceTo(clockText)

    def recordSkillChange(self, server, loginId, skills):
        self.skillChanges.setdefault(server.Name, {})[loginId] = dict(skills)

    @property
    def clock(self):
        return self.Servers.Item(1).simulation.clock

    def advance(self, seconds):
        """Move every server's clock forward together."""
        for server in self.Servers:
            server.simulation.advance(seconds)

    def advanceTo(self, clockText):
        self.advance(rtr.parseClock(clockText) - self.clock)

    def serverNamed(self, name):
        """The server a script's 'SERVERNAME= header names (any case), or None.

        This is how the script host picks cvsSrv; it is not part of the Servers collection.
        """
        for server in self.Servers:
            if server.Name.lower() == str(name).strip().lower():
                return server
        return None

    def newReport(self, server, definition):
        report = CvsReport(server, definition, self.nextTaskId)
        self.nextTaskId += 1
        return report
