"""Rows for the simulated CMS warehouse tables (hsplit, hagent, dagent, haglog, mapping, roster).

Pure Python, no database driver: windows/cmssql.py loads these rows into
SQL Server LocalDB, and a later SQLite loader can use the same rows for the
browser. Each server and day is its own simulation; the seed depends on the
base seed, the server and the date, so any day can be rebuilt on its own.
"""
# Version: v02

# VBA comparison: hsplitRows is like looping over a finished day's intervals
# and splits and writing one worksheet row per pair.

import datetime
import json
from pathlib import Path

import rtr

mappingFile = Path(__file__).with_name("cmsmapping.json")
referenceDate = datetime.date(2026, 6, 1)  # day offset 0: the first server keeps the base seed
serverSeedStep = 100003  # same step as supervisor.py
daySeedStep = 7919

# hsplit columns: CMS item names in lower case (as the warehouse view exposes them),
# plus serverid, which the warehouse adds to tell the CMS servers apart
hsplitIndexColumns = ("row_date", "starttime", "intrvl", "acd", "split", "serverid")
hsplitItemColumns = ("callsoffered", "acdcalls", "abncalls", "acceptable", "anstime", "acdtime", "acwtime",
                     "holdtime", "maxocwtime", "i_acdtime", "i_acwtime", "i_auxtime", "i_availtime", "i_stafftime")
hsplitColumns = hsplitIndexColumns + hsplitItemColumns

libraryColumns = ("Skill VDN", "Skill VDN Type", "LOB", "Sub LOB", "Division", "Eng-Spn", "Market", "Company",
                  "Biller", "Landing", "VendorName", "CMS Item Name", "CMS", "ACD", "ServerID", "StartDate", "EndDate")
cmsColumns = ("ID", "ACD", "CommonName", "ServerName")

# Agent tables. logid is text, as in CMS (LOGID char(16)) and the roster's CMSID
hagentIndexColumns = ("row_date", "starttime", "intrvl", "acd", "split", "logid", "serverid")
agentItemColumns = ("acdcalls", "acdtime", "acwtime", "holdtime", "i_acdtime", "i_acwtime", "i_auxtime",
                    "i_availtime", "i_stafftime")
hagentColumns = hagentIndexColumns + agentItemColumns
dagentColumns = ("row_date", "acd", "split", "logid", "serverid") + agentItemColumns
maxLogonSkills = 60
haglogColumns = (("row_date", "acd", "serverid", "logid", "seq_num", "login", "login_utc", "login_est")
                 + tuple(name for n in range(1, maxLogonSkills + 1) for name in (f"logonskill{n}", f"sklevel{n}")))
employeeColumns = ("CMSID", "PSID", "PID", "Agent Name", "Staff Group", "Location Name", "Role Long Desc", "AgentType",
                   "Company", "Division", "LOB", "WFM LOB", "WFM Skilling", "Eng-Spn", "Biller", "PEER_GROUP",
                   "HireDate", "StartDate", "EndDate")

# Fictional names for the roster (common given and family names)
firstNames = ("Avery", "Blake", "Casey", "Dana", "Elliot", "Frankie", "Gale", "Harper", "Indy", "Jordan", "Kendall",
              "Logan", "Morgan", "Noel", "Oakley", "Parker", "Quinn", "Reese", "Sawyer", "Taylor", "Usha", "Val",
              "Wren", "Yael", "Zion")
lastNames = ("Abbott", "Bishop", "Carver", "Dalton", "Ellis", "Fleming", "Garner", "Hayes", "Irwin", "Jensen",
             "Keller", "Lowell", "Mercer", "Nolan", "Osborne", "Pruitt", "Quigley", "Ramsey", "Sutton", "Tate",
             "Underwood", "Vance", "Whitaker", "Yates", "Zeller")
siteNames = {901: "Site A", 902: "Site B"}


def toDate(value):
    if isinstance(value, datetime.date):
        return value
    try:
        return datetime.date.fromisoformat(value)
    except (TypeError, ValueError):
        raise ValueError("Use YYYY-MM-DD for dates, for example 2026-06-01.") from None


def daySeed(seed, serverIndex, day):
    """Seed for one server and day. 2026-06-01 on the first server is the base seed itself."""
    offset = (toDate(day) - referenceDate).days
    return (seed + serverIndex * serverSeedStep + offset * daySeedStep) % 2 ** 31


def loadMapping(path=mappingFile):
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    ids = [s["serverId"] for s in data["servers"]]
    if len(set(ids)) != len(ids):
        raise ValueError("Server IDs in the mapping must be unique.")
    if sorted(s["split"] for s in data["splits"]) != sorted(rtr.splitNumbers):
        raise ValueError("The mapping must describe exactly the simulated split numbers.")
    return data


def cmsRows(mapping):
    """Mapping.MAP.tblCMS: one row per CMS server."""
    return [(s["serverId"], s["acd"], s["commonName"], s["supervisorName"]) for s in mapping["servers"]]


def libraryRows(mapping):
    """Mapping.MAP.tblSkillVdnLibrary: one row per server and split."""
    start, end = toDate(mapping["startDate"]), toDate(mapping["endDate"])
    rows = []
    for server in mapping["servers"]:
        for position, split in enumerate(mapping["splits"]):
            vendor = server["vendors"][position % len(server["vendors"])]
            rows.append((
                split["split"], "Skill", split["lob"], split["subLob"], server["division"], split["engSpn"],
                server["market"], "Contoso", server["biller"], "Internal" if vendor == "Internal" else "Vendor",
                vendor, f"{server['commonName']}_{split['itemName']}", server["commonName"], server["acd"],
                server["serverId"], start, end,
            ))
    return rows


def serverRosters(seed, serverCount):
    """Login ID rosters (split -> IDs) for each server. They depend on the base seed and
    server only, so the same agents work every day; IDs are unique across servers."""
    used = set()
    return [rtr.buildRoster((seed + index * serverSeedStep) % 2 ** 31, used) for index in range(serverCount)]


def simulateDay(seed, serverIndex, day, clockText="20:00:00", roster=None):
    """Run one server's day from 08:00:00 to clockText."""
    if roster is None:
        roster = serverRosters(seed, serverIndex + 1)[serverIndex]
    simulation = rtr.Simulation(daySeed(seed, serverIndex, day), roster)
    simulation.advanceTo(clockText)
    return simulation


def hsplitRows(simulation, day, serverId, acd=1):
    """hsplit rows for the intervals that have finished by the simulation's clock.

    CMS writes an interval row when the interval ends, so the interval in
    progress is left out. Rows are ordered by starttime, then split.
    """
    day = toDate(day)
    rows = []
    for start in finishedIntervals(simulation):
        starttime = start // 3600 * 100 + start % 3600 // 60
        for splitState in sorted(simulation.splits, key=lambda s: s.config.split):
            items = splitState.intervals[start]
            rows.append((day, starttime, rtr.intervalSeconds // 60, acd, splitState.config.split, serverId)
                        + tuple(items[column.upper()] for column in hsplitItemColumns))
    return rows


def finishedIntervals(simulation):
    return [start for start in sorted(simulation.splits[0].intervals) if start + rtr.intervalSeconds <= simulation.clock]


def hagentRows(simulation, day, serverId, acd=1):
    """hagent rows: one per finished interval, routing skill and agent logged in to it.
    Ordered by starttime, split, then login ID."""
    day = toDate(day)
    rows = []
    agents = [a for s in simulation.splits for a in s.agents]
    for start in finishedIntervals(simulation):
        starttime = start // 3600 * 100 + start % 3600 // 60
        perSplit = {}
        for agent in agents:
            for split, items in agent.intervals.get(start, {}).items():
                if items["I_STAFFTIME"] or items["ACDCALLS"] or items["ACWTIME"]:
                    perSplit.setdefault(split, []).append((str(agent.loginId), items))
        for split in sorted(perSplit):
            for logid, items in sorted(perSplit[split]):
                rows.append((day, starttime, rtr.intervalSeconds // 60, acd, split, logid, serverId)
                            + tuple(items[c.upper()] for c in agentItemColumns))
    return rows


def dagentRows(hagent):
    """dagent rows (one per day, split and agent) summed from hagent rows. CMS writes
    daily rows once the day is over, so pass only completed days."""
    totals = {}
    index = hagentColumns.index
    for row in hagent:
        key = (row[index("row_date")], row[index("acd")], row[index("split")], row[index("logid")], row[index("serverid")])
        values = totals.setdefault(key, [0] * len(agentItemColumns))
        for position, column in enumerate(agentItemColumns):
            values[position] += row[index(column)]
    return [key + tuple(values) for key, values in sorted(totals.items())]


def haglogRows(simulation, day, serverId, acd=1):
    """haglog rows: one per agent who logged in, with the skills held at login.

    LOGIN is UNIX seconds; the simulation has no time zone, so login, login_utc
    and login_est (the warehouse's local datetime) all use the simulated local time.
    """
    day = toDate(day)
    midnight = datetime.datetime(day.year, day.month, day.day)
    epochDay = int((midnight - datetime.datetime(1970, 1, 1)).total_seconds())
    rows = []
    for splitState in simulation.splits:
        for agent in splitState.agents:
            if agent.loginSkills is None:
                continue  # not logged in yet
            ordered = sorted(agent.loginSkills.items(), key=lambda pair: (pair[1], pair[0]))[:maxLogonSkills]
            skillColumns = []
            for position in range(maxLogonSkills):
                skillColumns += list(ordered[position]) if position < len(ordered) else [0, 0]
            loginAt = agent.loginAt
            rows.append((day, acd, serverId, str(agent.loginId), 1, epochDay + loginAt, epochDay + loginAt,
                         midnight + datetime.timedelta(seconds=loginAt)) + tuple(skillColumns))
    return sorted(rows, key=lambda r: (r[5], r[3]))


def employeeRows(seed, mapping=None):
    """Fictional roster for [Employee].[EMP].[vwEmployee]: every administered login ID."""
    mapping = mapping or loadMapping()
    rosters = serverRosters(seed, len(mapping["servers"]))
    splitInfo = {s["split"]: s for s in mapping["splits"]}
    start, end = toDate(mapping["startDate"]), toDate(mapping["endDate"])
    dice = rtr.Dice(seed * 100000 + 99998)  # its own stream; offset 99998 matches no split seed
    rows = []
    for serverIndex, server in enumerate(mapping["servers"]):
        for splitPosition, split in enumerate(rtr.splitNumbers):
            info = splitInfo[split]
            vendor = server["vendors"][splitPosition % len(server["vendors"])]
            for position, loginId in enumerate(rosters[serverIndex][split]):
                site = rtr.siteSkills[position % len(rtr.siteSkills)]
                hire = datetime.date(2015, 1, 1) + datetime.timedelta(days=dice.between(0, 3650))
                tenure = (referenceDate - hire).days // 365
                name = f"{lastNames[dice.between(0, len(lastNames) - 1)]}, {firstNames[dice.between(0, len(firstNames) - 1)]}"
                rows.append((
                    str(loginId), str(dice.between(10000000, 99999999)), f"P{dice.between(100000, 999999)}", name,
                    f"{server['commonName']} {info['subLob']} {info['engSpn']} - Team {position // 5 + 1}",
                    siteNames[site], "Customer Service Representative", "Internal" if vendor == "Internal" else "Vendor",
                    "Contoso", server["division"], info["lob"], info["lob"], info["subLob"], info["engSpn"],
                    server["biller"], f"Tenure {min(tenure, 5)}+" if tenure >= 5 else f"Tenure {tenure}",
                    hire, start, end,
                ))
    return rows


def buildTables(seed, endDate, days, throughClock=None, mapping=None, progress=None):
    """Rows for hsplit, hagent, dagent and haglog for `days` days ending on endDate, every server.

    Earlier days run to 20:00:00. The last day runs to throughClock when given
    (for example the current time), otherwise to 20:00:00; a partial day has no
    dagent rows, because CMS writes daily rows when the day is over. progress,
    if given, is called with a short text after each server-day.
    """
    if days < 1:
        raise ValueError("days must be 1 or more.")
    mapping = mapping or loadMapping()
    endDate = toDate(endDate)
    rosters = serverRosters(seed, len(mapping["servers"]))
    tables = {"hsplit": [], "hagent": [], "dagent": [], "haglog": []}
    for back in range(days - 1, -1, -1):
        day = endDate - datetime.timedelta(days=back)
        clockText = throughClock if (back == 0 and throughClock) else "20:00:00"
        for serverIndex, server in enumerate(mapping["servers"]):
            simulation = simulateDay(seed, serverIndex, day, clockText, rosters[serverIndex])
            splitRows = hsplitRows(simulation, day, server["serverId"], server["acd"])
            agentRows = hagentRows(simulation, day, server["serverId"], server["acd"])
            tables["hsplit"].extend(splitRows)
            tables["hagent"].extend(agentRows)
            if simulation.clock >= rtr.dayEnd:
                tables["dagent"].extend(dagentRows(agentRows))
            tables["haglog"].extend(haglogRows(simulation, day, server["serverId"], server["acd"]))
            if progress:
                progress(f"{day.isoformat()} {server['commonName']}: {len(splitRows)} hsplit, {len(agentRows)} hagent rows")
    return tables


def buildHsplit(seed, endDate, days, throughClock=None, mapping=None, progress=None):
    """hsplit rows only (see buildTables)."""
    return buildTables(seed, endDate, days, throughClock, mapping, progress)["hsplit"]
