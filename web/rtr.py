"""Fictional Avaya CMS split/skill simulation engine.

Simulates agents and calls one second at a time and keeps the CMS database
items that reports read. reports.py turns these items into report rows using
the definitions in reports.json, and cmsdata.py into table rows. All data is
generated. Nothing here talks to a real CMS server.

Agents can hold several skills, each with a level from 1 (highest priority)
to 16, like Expert Agent Selection. Skills that match a simulated split route
calls; other administered skills (APS and site skills) only label the agent.
"""
# Version: v05

# VBA comparison: SplitConfig, Agent, Call, SplitState and Simulation work like
# class modules. Lists work like Collections and dicts like Scripting.Dictionary.
# Keep this module free of Windows and browser APIs so it runs in both native
# Python and Pyodide (Python 3.12).

import random

dayStart = 8 * 3600  # 08:00:00 in seconds after midnight
intervalSeconds = 30 * 60  # CMS intrahour interval (INTRVL) of 30 minutes
splitNumbers = (1053, 1324, 1586, 3592, 4089, 4629, 4980, 7722, 8364, 8967)

# Non-routing skills, following the usual template: an APS skill at level 1 names the
# agent's skill group, a site skill at level 16 names the site. They route no calls.
apsSkills = {split: 101 + position for position, split in enumerate(splitNumbers)}
siteSkills = (901, 902)
nonRoutingSkills = frozenset(apsSkills.values()) | frozenset(siteSkills)
homeSkillLevel = 2  # level of the agent's own split in the starting template
lowestLevel, highestLevel = 1, 16  # level 1 is the highest priority
rosterSize = 20  # login IDs administered per split; each day uses as many as it needs

# CMS items the engine can supply to report definitions, grouped by kind:
# row identifiers, real-time status (the moment of the snapshot), and
# cumulative/interval items (counted over the day or an interval)
rowItems = ("SPLIT", "ROW_DATE", "STARTTIME")
statusItems = ("STAFFED", "AVAILABLE", "AGINRING", "ONACD", "INACW", "INAUX", "OTHER",
               "INQUEUE", "INRING", "OLDESTCALL", "EWTMEDIUM")

# Share of each split's base hourly call rate, one entry per hour from 08:00
hourFactors = (0.6, 1.0, 1.2, 1.3, 1.1, 1.0, 1.1, 1.2, 1.0, 0.8, 0.6, 0.4)
dayEnd = dayStart + len(hourFactors) * 3600  # 20:00:00
ringSeconds = 3
holdChance = 0.3  # share of answered calls that include some hold time

serviceLevelSeconds = 30  # SERVICELEVEL: answered within this many seconds counts as ACCEPTABLE

# CMS items counted for each split, both for the day so far and per interval.
# maximumItems keep the largest value seen instead of a running total.
cumulativeItems = ("CALLSOFFERED", "ACDCALLS", "ABNCALLS", "ANSTIME", "ACDTIME", "HOLDTIME",
                   "ACWTIME", "I_ACDTIME", "I_ACWTIME", "I_AUXTIME", "I_AVAILTIME", "I_STAFFTIME",
                   "ACCEPTABLE", "MAXOCWTIME")
maximumItems = ("MAXOCWTIME",)

# Items kept per agent, routing skill and interval (the hagent table)
agentItems = ("ACDCALLS", "ACDTIME", "ACWTIME", "HOLDTIME", "I_ACDTIME", "I_ACWTIME",
              "I_AUXTIME", "I_AVAILTIME", "I_STAFFTIME")


class Dice:
    """Repeatable random numbers built only on random.Random.random().

    Python only promises the same random() sequence across versions, so helpers
    such as randint() and expovariate() are not used. There is no log() or exp()
    either: those can differ in the last digit between native Python and Pyodide,
    which would break the byte-for-byte comparison of the two exports.
    """

    def __init__(self, seed):
        self.rng = random.Random(seed)

    def chance(self, probability):
        return self.rng.random() < probability

    def between(self, low, high):
        """Whole number from low to high, inclusive."""
        return low + int(self.rng.random() * (high - low + 1))

    def around(self, low, high):
        """Whole number from low to high, landing near the middle more often."""
        return (self.between(low, high) + self.between(low, high)) // 2


class SplitConfig:
    """Fixed settings for one split, drawn once from the split's own dice."""

    def __init__(self, split, dice):
        self.split = split
        self.callsPerHour = dice.between(30, 90)
        self.talkRange = (dice.between(150, 220), dice.between(380, 520))
        self.holdRange = (10, dice.between(30, 90))
        self.acwRange = (dice.between(10, 30), dice.between(60, 120))
        self.patienceRange = (dice.between(20, 60), dice.between(240, 480))
        self.auxChance = dice.between(4, 12) / 100
        self.auxRange = (120, 900)
        # Staff for the busiest hour (factor 1.3) plus a small, random buffer.
        # Integer maths keeps the agent count identical on every platform.
        handleSeconds = (sum(self.talkRange) + sum(self.acwRange)) // 2 + sum(self.holdRange) * 3 // 20
        busyAgents = self.callsPerHour * 13 * handleSeconds // 36000
        agentCount = busyAgents + dice.between(1, 3)
        # The first two agents log in at 08:00, the rest in 5-minute steps up to 09:30
        offsets = [0, 0] + [dice.between(0, 18) * 300 for _ in range(agentCount - 2)]
        self.loginTimes = sorted(dayStart + offset for offset in offsets)
        self.handleSeconds = handleSeconds


class Call:
    def __init__(self, splitState, arrivedAt, patience):
        self.splitState = splitState  # the split (skill) the call queued to
        self.arrivedAt = arrivedAt
        self.patience = patience  # seconds the caller waits in queue before hanging up
        self.answerWait = 0
        self.talk = 0
        self.hold = 0
        self.acw = 0


class Agent:
    def __init__(self, homeSplit, loginAt):
        self.homeSplit = homeSplit  # SplitState whose dice and AUX settings the agent uses
        self.loginId = 0  # 7-digit login ID, from the roster
        self.loginAt = loginAt
        self.state = "off"  # off, avail, ring, acd, acw or aux
        self.secondsLeft = 0  # countdown for timed states (ring, acd, acw, aux)
        self.idleSince = 0
        self.call = None
        self.skills = {}  # skill number -> level (1 = highest priority)
        self.routing = []  # (skill, SplitState) for skills that are simulated splits
        self.loginSkills = None  # skills held when the agent logged in (haglog), set at login
        self.intervals = {}  # interval start -> {routing skill: agent items}

    def count(self, start, split, item, amount=1):
        bySplit = self.intervals.setdefault(start, {})
        items = bySplit.get(split)
        if items is None:
            items = bySplit[split] = dict.fromkeys(agentItems, 0)
        items[item] += amount


class SplitState:
    """One split: its queue, its home agents, and day-so-far and per-interval items."""

    def __init__(self, config, dice):
        self.config = config
        self.dice = dice
        self.agents = [Agent(self, loginAt) for loginAt in config.loginTimes]  # home agents
        self.queue = []  # waiting calls, oldest first
        self.items = dict.fromkeys(cumulativeItems, 0)  # day so far
        self.intervals = {}  # interval start (seconds after midnight) -> items for that interval
        self.intervalItems = None  # items for the interval the current second falls in
        self.intervalStart = None
        self.skilled = []  # every agent on the server with this split as a skill (set each second)

    def count(self, item, amount=1):
        """Add to the day-so-far total and to the current interval.

        Events land in the interval in which they happen, like CMS recording a
        call in the interval it completes. Maximum items (MAXOCWTIME) keep the
        largest amount instead of adding.
        """
        if item in maximumItems:
            self.items[item] = max(self.items[item], amount)
            self.intervalItems[item] = max(self.intervalItems[item], amount)
            return
        self.items[item] += amount
        self.intervalItems[item] += amount

    def beginSecond(self, now):
        start = now - now % intervalSeconds
        if start not in self.intervals:
            self.intervals[start] = dict.fromkeys(cumulativeItems, 0)
        self.intervalItems = self.intervals[start]
        self.intervalStart = start

    def arrivals(self, now):
        config, dice = self.config, self.dice
        # A new call arrives with probability (calls per hour / 3600) each second
        hourFactor = hourFactors[(now - dayStart) // 3600]
        if dice.chance(config.callsPerHour * hourFactor / 3600):
            self.queue.append(Call(self, now, dice.between(*config.patienceRange)))
        # Callers whose patience has run out hang up. CMS counts an abandoned
        # call in both ABNCALLS and CALLSOFFERED.
        stillWaiting = []
        for call in self.queue:
            if now - call.arrivedAt >= call.patience:
                self.count("ABNCALLS")
                self.count("CALLSOFFERED")
                self.count("MAXOCWTIME", now - call.arrivedAt)  # waited in queue until abandoning
            else:
                stillWaiting.append(call)
        self.queue = stillWaiting

    def stepAgent(self, agent, now):
        """Count down one of this split's home agents. Call items go to the call's split."""
        dice = self.dice
        if agent.state == "off":
            if now >= agent.loginAt:
                agent.state = "avail"
                agent.idleSince = now
                agent.loginSkills = dict(agent.skills)  # haglog records skills at login only
            return
        if agent.state == "avail":
            return
        agent.secondsLeft -= 1
        if agent.secondsLeft > 0:
            return
        call = agent.call
        if agent.state == "ring":
            # Answered. ANSTIME covers time in queue plus ringing. Talk and hold follow the
            # call's split; the draws use the agent's own dice.
            callConfig = call.splitState.config
            call.answerWait = now - call.arrivedAt
            call.talk = dice.around(*callConfig.talkRange)
            call.hold = dice.between(*callConfig.holdRange) if dice.chance(holdChance) else 0
            agent.state = "acd"
            agent.secondsLeft = call.talk + call.hold
        elif agent.state == "acd":
            # Call ends. CMS records call items when the call completes, so ACDCALLS
            # and ANSTIME are added together. ACDTIME excludes hold time.
            target = call.splitState
            target.count("ACDCALLS")
            target.count("CALLSOFFERED")
            target.count("ANSTIME", call.answerWait)
            target.count("ACDTIME", call.talk)
            # HOLDTIME: split/skill callers' time on hold (HOLDACDTIME is the agent-table item)
            target.count("HOLDTIME", call.hold)
            if call.answerWait <= serviceLevelSeconds:
                target.count("ACCEPTABLE")
            target.count("MAXOCWTIME", call.answerWait)  # waited in queue and ringing before answer
            split, start = target.config.split, target.intervalStart
            agent.count(start, split, "ACDCALLS")
            agent.count(start, split, "ACDTIME", call.talk)
            agent.count(start, split, "HOLDTIME", call.hold)
            call.acw = dice.around(*target.config.acwRange)
            agent.state = "acw"
            agent.secondsLeft = call.acw
        elif agent.state == "acw":
            target = call.splitState
            target.count("ACWTIME", call.acw)
            agent.count(target.intervalStart, target.config.split, "ACWTIME", call.acw)
            agent.call = None
            if dice.chance(self.config.auxChance):
                agent.state = "aux"
                agent.secondsLeft = dice.between(*self.config.auxRange)
            else:
                agent.state = "avail"
                agent.idleSince = now
        elif agent.state == "aux":
            agent.state = "avail"
            agent.idleSince = now

    def route(self, splitLevels):
        """Waiting calls ring at the agent who has been available longest.

        An available agent is passed over while one of their better-level skills
        (lower number) has calls waiting; that split takes them instead.
        """
        if not self.queue:
            return
        split = self.config.split
        available = []
        for agent in self.skilled:
            if agent.state != "avail":
                continue
            level = agent.skills[split]
            if any(otherLevel < level and splitLevels[other].queue
                   for other, otherLevel in agent.skills.items() if other in splitLevels):
                continue
            available.append(agent)
        available.sort(key=lambda a: a.idleSince)
        while self.queue and available:
            agent = available.pop(0)
            agent.call = self.queue.pop(0)
            agent.state = "ring"
            agent.secondsLeft = ringSeconds

    def status(self, clock):
        """Real-time status items at `clock`, counting every agent skilled for this split."""
        counts = dict.fromkeys(("avail", "ring", "acd", "acw", "aux", "other"), 0)
        ringing = []
        for agent in self.skilled:
            state = agent.state
            if state == "off":
                continue
            if state in ("ring", "acd", "acw") and agent.call.splitState is not self:
                counts["other"] += 1  # busy on another skill's call
                continue
            counts[state] += 1
            if state == "ring":
                ringing.append(agent.call)
        result = {
            "AVAILABLE": counts["avail"],
            "AGINRING": counts["ring"],
            "ONACD": counts["acd"],
            "INACW": counts["acw"],
            "INAUX": counts["aux"],
            "OTHER": counts["other"],
            "INQUEUE": len(self.queue),
            "INRING": len(ringing),
            # OLDESTCALL covers calls in queue or ringing
            "OLDESTCALL": max((clock - c.arrivedAt for c in self.queue + ringing), default=0),
        }
        result["STAFFED"] = sum(result[k] for k in ("AVAILABLE", "AGINRING", "ONACD", "INACW", "INAUX", "OTHER"))
        result["EWTMEDIUM"] = self.expectedWait(result)
        return result

    def expectedWait(self, status):
        """Rough stand-in for the switch-calculated EWT. All calls queue at medium priority.

        A new caller waits behind everyone in queue, served by the agents not in AUX.
        """
        working = status["STAFFED"] - status["INAUX"]
        if status["AVAILABLE"] > 0 or working == 0:
            return 0
        items = self.items
        if items["ACDCALLS"]:
            handleTotal = items["ACDTIME"] + items["HOLDTIME"] + items["ACWTIME"]
            handleCalls = items["ACDCALLS"]
        else:
            handleTotal, handleCalls = self.config.handleSeconds, 1
        return wholeSeconds((status["INQUEUE"] + 1) * handleTotal, handleCalls * working)


def buildRoster(seed, usedIds=None):
    """Login IDs administered for each split: rosterSize unique 7-digit IDs per split.

    Pass the same usedIds set when building rosters for several servers to keep
    IDs unique across them. The offset 99999 never matches a split's dice seed.
    """
    usedIds = set() if usedIds is None else usedIds
    dice = Dice(seed * 100000 + 99999)
    roster = {}
    for split in splitNumbers:
        ids = []
        while len(ids) < rosterSize:
            loginId = dice.between(1000000, 9999999)
            if loginId not in usedIds:
                usedIds.add(loginId)
                ids.append(loginId)
        roster[split] = ids
    return roster


def startingSkills(split, position):
    """The usual template: APS skill at level 1, the home split at level 2, a site skill at 16."""
    return {apsSkills[split]: lowestLevel, split: homeSkillLevel, siteSkills[position % len(siteSkills)]: highestLevel}


class Simulation:
    """All splits of one CMS server on a shared clock, starting at 08:00:00.

    roster (split -> login IDs) keeps the same agents across days; by default it
    comes from the seed.
    """

    def __init__(self, seed=42, roster=None):
        if not isinstance(seed, int) or seed < 0:
            raise ValueError("Seed must be a whole number of 0 or more.")
        self.seed = seed
        self.clock = dayStart
        self.splits = []
        for split in splitNumbers:
            # Each split has its own dice, so one split's calls never shift another's
            dice = Dice(seed * 100000 + split)
            self.splits.append(SplitState(SplitConfig(split, dice), dice))
        self.splitByNumber = {s.config.split: s for s in self.splits}
        self.roster = roster if roster is not None else buildRoster(seed)
        # Skills for administered agents who are not working today (set by skill changes)
        self.offRosterSkills = {}
        self.agentById = {}
        for splitState in self.splits:
            ids = self.roster[splitState.config.split]
            if len(ids) < len(splitState.agents):
                raise ValueError(f"The roster for split {splitState.config.split} is too short.")
            for position, agent in enumerate(splitState.agents):
                agent.loginId = ids[position]
                agent.skills = startingSkills(splitState.config.split, position)
                self.agentById[agent.loginId] = agent
        self.refreshSkilled()

    def refreshSkilled(self):
        """Rebuild each split's list of agents holding it as a skill, and each agent's
        routing skills (after skill changes)."""
        for splitState in self.splits:
            splitState.skilled = []
        for splitState in self.splits:
            for agent in splitState.agents:
                agent.routing = [(skill, self.splitByNumber[skill]) for skill in agent.skills
                                 if skill in self.splitByNumber]
                for _, target in agent.routing:
                    target.skilled.append(agent)

    def agents(self):
        """(home split, login ID) for every agent working today, in split order then login order."""
        return [(s.config.split, a.loginId) for s in self.splits for a in s.agents]

    def administeredIds(self):
        return {loginId for ids in self.roster.values() for loginId in ids}

    def agentSkills(self, loginId):
        """Current skills (skill -> level) of an administered agent, or None if unknown."""
        if loginId in self.agentById:
            return dict(self.agentById[loginId].skills)
        if loginId in self.administeredIds():
            if loginId in self.offRosterSkills:
                return dict(self.offRosterSkills[loginId])
            for split, ids in self.roster.items():
                if loginId in ids:
                    return startingSkills(split, ids.index(loginId))
        return None

    def setAgentSkills(self, loginId, skills):
        """Replace an agent's skills (skill -> level). The next call selection uses them;
        a call in progress finishes under its own skill. haglog keeps the login skills."""
        if loginId not in self.administeredIds():
            raise ValueError(f"Agent {loginId} is not administered on this ACD.")
        if not skills:
            raise ValueError("An agent needs at least one skill.")
        for skill, level in skills.items():
            if skill not in self.splitByNumber and skill not in nonRoutingSkills:
                raise ValueError(f"Skill {skill} is not administered on this ACD.")
            if not lowestLevel <= level <= highestLevel:
                raise ValueError(f"Skill level {level} for skill {skill} is outside {lowestLevel} to {highestLevel}.")
        if loginId in self.agentById:
            self.agentById[loginId].skills = dict(skills)
            self.refreshSkilled()
        else:
            self.offRosterSkills[loginId] = dict(skills)

    def tick(self, now):
        """Run one second. Phases run across all splits; each split keeps its own dice."""
        for splitState in self.splits:
            splitState.beginSecond(now)
            splitState.arrivals(now)
        for splitState in self.splits:
            for agent in splitState.agents:
                splitState.stepAgent(agent, now)
        for splitState in self.splits:
            splitState.route(self.splitByNumber)
        # Time items: staffed, available and AUX time count in every routing skill the
        # agent holds (APS and site skills are not simulated splits); ACD and ACW time
        # count in the skill of the call being handled. Written out in full because this
        # loop runs for every agent every second.
        for splitState in self.splits:
            start = splitState.intervalStart
            for agent in splitState.agents:
                state = agent.state
                if state == "off":
                    continue
                stateItem = "I_AVAILTIME" if state == "avail" else "I_AUXTIME" if state == "aux" else None
                bySplit = agent.intervals.get(start)
                if bySplit is None:
                    bySplit = agent.intervals[start] = {}
                for skill, target in agent.routing:
                    items = bySplit.get(skill)
                    if items is None:
                        items = bySplit[skill] = dict.fromkeys(agentItems, 0)
                    target.items["I_STAFFTIME"] += 1
                    target.intervalItems["I_STAFFTIME"] += 1
                    items["I_STAFFTIME"] += 1
                    if stateItem:
                        target.items[stateItem] += 1
                        target.intervalItems[stateItem] += 1
                        items[stateItem] += 1
                if state == "acd" or state == "acw":
                    target = agent.call.splitState
                    item = "I_ACDTIME" if state == "acd" else "I_ACWTIME"
                    target.count(item)
                    agent.count(start, target.config.split, item)

    def advance(self, seconds):
        if seconds < 0 or self.clock + seconds > dayEnd:
            raise ValueError("The simulation runs from 08:00:00 to 20:00:00.")
        for _ in range(seconds):
            self.tick(self.clock)
            self.clock += 1

    def advanceTo(self, clockText):
        self.advance(parseClock(clockText) - self.clock)


def parseClock(clockText):
    """'HH:MM:SS' -> seconds after midnight."""
    parts = clockText.split(":")
    if len(parts) != 3 or not all(p.isdigit() and len(p) == 2 for p in parts):
        raise ValueError("Use HH:MM:SS, for example 10:15:00.")
    hours, minutes, seconds = (int(p) for p in parts)
    if minutes > 59 or seconds > 59:
        raise ValueError("Use HH:MM:SS, for example 10:15:00.")
    return hours * 3600 + minutes * 60 + seconds


def wholeSeconds(numerator, denominator):
    """Divide and round half up. Zero denominator gives 0 (the export uses NullToZero)."""
    if denominator == 0:
        return 0
    return (numerator * 2 + denominator) // (denominator * 2)


def currentIntervalStart(simulation):
    """Start of the interval the clock is in. At 20:00:00 the last interval (19:30) stays current."""
    start = simulation.clock - simulation.clock % intervalSeconds
    return min(start, dayEnd - intervalSeconds)
