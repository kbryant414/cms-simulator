# Purpose: tests for multi-skill agents (web/rtr.py), AgentMgmt skill changes and the rolling cvs.log (web/supervisor.py)
# Version: v02
import sys
import tempfile
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent / "web"))
import cmsdata  # noqa: E402
import rtr  # noqa: E402
from supervisor import CmsError, CvsApplication, CvsLog, NotModelledError  # noqa: E402

workspaceTemp = Path(__file__).resolve().parents[1] / ".temp"  # the repo's scratch folder
scratchRoot = str(workspaceTemp) if workspaceTemp.is_dir() else None


def skillArray(*pairs):
    """A VBScript-style SetArr: row 0 and column 0 unused, then (skill, level, 0, 0) rows."""
    return [[None] * 5] + [[None, skill, level, 0, 0] for skill, level in pairs]


class StartingSkillTests(unittest.TestCase):
    def testTemplate(self):
        simulation = rtr.Simulation(42)
        for split, loginId in simulation.agents():
            skills = simulation.agentSkills(loginId)
            self.assertEqual(skills[rtr.apsSkills[split]], 1)
            self.assertEqual(skills[split], rtr.homeSkillLevel)
            self.assertEqual(sorted(skills.values()), [1, rtr.homeSkillLevel, 16])
            self.assertTrue(set(skills) - {split} <= rtr.nonRoutingSkills)

    def testRosterIsStableAcrossDays(self):
        rosters = cmsdata.serverRosters(42, 3)
        allIds = [i for roster in rosters for ids in roster.values() for i in ids]
        self.assertEqual(len(allIds), len(set(allIds)))  # unique across servers
        monday = cmsdata.simulateDay(42, 0, "2026-06-01", "09:00:00", rosters[0])
        tuesday = cmsdata.simulateDay(42, 0, "2026-06-02", "09:00:00", rosters[0])
        for simulation in (monday, tuesday):
            for split, loginId in simulation.agents():
                self.assertIn(loginId, rosters[0][split])
        # Day-to-day the first agents of each split are the same people
        self.assertEqual(monday.agents()[0], tuesday.agents()[0])

    def testLoginSkillsSnapshot(self):
        simulation = rtr.Simulation(42)
        simulation.advanceTo("09:00:00")
        agent = simulation.splits[0].agents[0]
        before = dict(agent.loginSkills)
        simulation.setAgentSkills(agent.loginId, {101: 1, 1053: 2, 1324: 4, 901: 16})
        self.assertEqual(agent.loginSkills, before)  # haglog keeps the skills held at login
        self.assertEqual(agent.skills[1324], 4)


class MultiSkillTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # Every 1053 agent also takes 1324 at level 3 before the day starts
        cls.helped = rtr.Simulation(42)
        for split, loginId in cls.helped.agents():
            if split == 1053:
                skills = cls.helped.agentSkills(loginId)
                skills[1324] = 3
                cls.helped.setAgentSkills(loginId, skills)
        cls.helped.advanceTo("12:00:00")
        cls.base = rtr.Simulation(42)
        cls.base.advanceTo("12:00:00")

    def testHelpersTakeCalls(self):
        helped, base = self.helped.splitByNumber[1324], self.base.splitByNumber[1324]
        self.assertGreater(helped.items["ACDCALLS"], base.items["ACDCALLS"])
        self.assertLess(helped.items["ABNCALLS"], base.items["ABNCALLS"])

    def testStatusCountsOther(self):
        for splitState in self.helped.splits:
            s = splitState.status(self.helped.clock)
            self.assertEqual(s["STAFFED"], s["AVAILABLE"] + s["AGINRING"] + s["ONACD"] + s["INACW"] + s["INAUX"] + s["OTHER"])
        status1324 = self.helped.splitByNumber[1324].status(self.helped.clock)
        self.assertEqual(status1324["STAFFED"], len([a for a in self.helped.splitByNumber[1324].skilled if a.state != "off"]))

    def testStaffedTimeCountsInEverySkill(self):
        # Helpers are staffed in both splits, so 1324's staffed time grows by the 1053 agents' time
        helped = self.helped.splitByNumber[1324].items["I_STAFFTIME"]
        base = self.base.splitByNumber[1324].items["I_STAFFTIME"]
        own1053 = self.helped.splitByNumber[1053].items["I_STAFFTIME"]
        self.assertEqual(helped, base + own1053)

    def testCallsFinishInTheirOwnSplit(self):
        for splitState in self.helped.splits:
            parts = splitState.items
            self.assertEqual(parts["CALLSOFFERED"], parts["ACDCALLS"] + parts["ABNCALLS"])

    def testAgentItemsAddUpToSplitItems(self):
        for splitState in self.helped.splits:
            split = splitState.config.split
            for item in ("ACDCALLS", "ACDTIME", "HOLDTIME", "I_STAFFTIME", "I_AVAILTIME", "I_AUXTIME", "I_ACDTIME"):
                total = sum(items[item] for s in self.helped.splits for agent in s.agents
                            for byInterval in agent.intervals.values() for skill, items in byInterval.items() if skill == split)
                self.assertEqual(total, splitState.items[item], f"{split} {item}")

    def testValidation(self):
        simulation = rtr.Simulation(42)
        loginId = simulation.agents()[0][1]
        for skills, message in (({}, "at least one"), ({1053: 17}, "outside"), ({1053: 0}, "outside"), ({5555: 2}, "not administered")):
            with self.assertRaises(ValueError) as caught:
                simulation.setAgentSkills(loginId, skills)
            self.assertIn(message, str(caught.exception))
        with self.assertRaises(ValueError):
            simulation.setAgentSkills(1234, {1053: 2})
        # An administered agent who is not working today keeps the change for later
        spare = simulation.roster[1053][-1]
        self.assertNotIn(spare, simulation.agentById)
        simulation.setAgentSkills(spare, {1053: 3})
        self.assertEqual(simulation.agentSkills(spare), {1053: 3})


class AgentMgmtTests(unittest.TestCase):
    def setUp(self):
        self.folder = tempfile.TemporaryDirectory(dir=scratchRoot)
        CvsLog.autoLog.clear()
        CvsLog.logFile = Path(self.folder.name) / "cvs.log"
        self.app = CvsApplication(42, "09:00:00")
        self.server = self.app.Servers.Item(1)
        self.ids = [loginId for _, loginId in self.server.simulation.agents()][:3]

    def tearDown(self):
        CvsLog.logFile = None
        CvsLog.maxBytes = 10 * 1024
        self.folder.cleanup()

    def testRecordedScriptPattern(self):
        manager = self.server.AgentMgmt
        manager.AcdStartUp(-1, "", self.server.ServerKey, -1)
        ok = manager.OleAgentSetSkill_R16_1(1, ";".join(str(i) for i in self.ids), 1, 0, 0, 0, 4,
                                           skillArray((101, 1), (1053, 2), (1324, 5), (901, 16)), "")
        self.assertTrue(ok)
        for loginId in self.ids:
            self.assertEqual(self.server.simulation.agentSkills(loginId), {101: 1, 1053: 2, 1324: 5, 901: 16})
        self.assertEqual(len(CvsLog.autoLog), 3)
        self.assertTrue(all("successful" in line for line in CvsLog.autoLog))
        self.assertEqual(len(CvsLog.logFile.read_text(encoding="cp1252").splitlines()), 3)

    def testFailuresAreLoggedPerAgent(self):
        manager = self.server.AgentMgmt
        manager.AcdStartUp(-1, "", self.server.ServerKey, -1)
        ok = manager.OleAgentSetSkill_R16_1(1, f"{self.ids[0]};1234567x;9999999", 1, 0, 0, 0, 1,
                                           skillArray((1053, 2)), "")
        self.assertFalse(ok)
        self.assertEqual([("successful" in line) for line in CvsLog.autoLog], [True, False, False])
        self.assertIn("not a number", CvsLog.autoLog[1])
        self.assertIn("not administered", CvsLog.autoLog[2])
        ok = manager.OleAgentSetSkill_R16_1(1, str(self.ids[1]), 1, 0, 0, 0, 1, skillArray((5555, 2)), "")
        self.assertFalse(ok)
        self.assertIn("Skill 5555 is not administered", CvsLog.autoLog[-1])

    def testScriptErrors(self):
        manager = self.server.AgentMgmt
        with self.assertRaises(CmsError):
            manager.OleAgentSetSkill_R16_1(1, str(self.ids[0]), 1, 0, 0, 0, 1, skillArray((1053, 2)), "")
        with self.assertRaises(CmsError):
            manager.AcdStartUp(-1, "", "other.cms.contoso.net", -1)
        manager.AcdStartUp(-1, "", self.server.ServerKey, -1)
        with self.assertRaises(CmsError):
            manager.OleAgentSetSkill_R16_1(2, str(self.ids[0]), 1, 0, 0, 0, 1, skillArray((1053, 2)), "")
        with self.assertRaises(CmsError):
            manager.OleAgentSetSkill_R16_1(1, str(self.ids[0]), 1, 0, 0, 0, 2, skillArray((1053, 2)), "")
        with self.assertRaises(CmsError):
            manager.OleAgentSetSkill_R16_1(1, str(self.ids[0]), 1, 0, 0, 0, 2, skillArray((1053, 2), (1053, 3)), "")
        with self.assertRaises(NotModelledError):
            manager.OleAgentSetSkill_R16_1(1, str(self.ids[0]), 2, 0, 0, 0, 1, skillArray((1053, 2)), "")

    def testRollingLog(self):
        CvsLog.maxBytes = 1024
        for number in range(60):
            CvsLog().AutoLogWrite(f"line {number:03d} " + "x" * 30)
        data = CvsLog.logFile.read_bytes()
        self.assertLessEqual(len(data), 1024)
        lines = data.decode("cp1252").splitlines()
        self.assertTrue(lines[-1].endswith("line 059 " + "x" * 30))
        self.assertNotIn("line 000", data.decode("cp1252"))  # oldest lines dropped
        self.assertTrue(data.endswith(b"\r\n"))


if __name__ == "__main__":
    unittest.main()
