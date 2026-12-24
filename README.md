# CMS simulator

**Live demo: https://kbryant414.github.io/cms-simulator/** (runs in the browser; no install)

A fictional Avaya CMS split/skill simulation for testing and demonstrating CMS reporting automation. It simulates the CMS data, builds Designer reports from definition files, and exports them in the CMS export layout. All agents, login IDs, calls and split numbers are generated. No CMS installation, credentials or real data are involved.

I built it to test my own contact centre automation without a live CMS: `.acsauto` scripts, VBA, PowerShell, Power Query and SQL against a reporting warehouse. Those scripts are not part of this repository; where this README mentions "the project's" scripts or queries, it means them.

It has two parts:

- **Browser demo** (`web/`): real-time and interval reports with CSV exports, a running simulated clock, and read-only SQL against a copy of the warehouse tables. It runs the same Python as the tests, in the browser through Pyodide.
- **Windows test framework** (`windows/`): a fake CMS Supervisor COM object, so unchanged `.acsauto` scripts (report exports and agent skill changes) and VBA run against the simulation, and a simulated warehouse in SQL Server LocalDB, so the SQL queries run with only the server name changed.

## Files

| File | Role |
|---|---|
| `web/rtr.py` | Simulation engine: agents, calls and the CMS items they produce |
| `web/reports.json` | Designer report definitions (data, not code) |
| `web/reports.py` | Loads and checks the definitions, builds report rows and CSV exports |
| `web/supervisor.py` | Fake CMS Supervisor object model (cvsApplication, cvsSrv, reports, AgentMgmt, cvsLog) |
| `windows/comserver.py` | COM wrapper and per-user registration (Windows, pywin32) |
| `windows/Invoke-AcsAuto.ps1` | Runs an unchanged `.acsauto` script against the fake |
| `web/cmsdata.py`, `web/cmsmapping.json` | Rows for the warehouse tables (hsplit, hagent, dagent, haglog, the mapping tables and the employee roster) |
| `windows/cmssql.py` | Builds the warehouse in SQL Server: LocalDB, or one database such as Azure SQL Database, with read-only demo users (pyodbc, ODBC Driver 18) |
| `excel/PQ - CMS Demo.txt`, `excel/New-DemoWorkbook.ps1`, `excel/CMS Demo.xlsx` | Power Query demo: the queries, the script that builds the workbook, and the workbook |
| `web/cmssqlite.py`, `web/data/*.sqlite` | SQLite copy of the warehouse for the browser page (14 days; agent tables 7) |
| `run/` | Logs, saved skill changes and runner files at run time (ignored by Git) |
| `web/export.py` | Command-line export |
| `web/page.py`, `web/index.html` | Browser adapter and page |
| `tests/` | Unit tests, saved expected exports and the browser check |

## Report definitions

Each report in `web/reports.json` has:

- `name`: the report as a script names it, for example `Integrated\Designer\S&R RTR - For Export` (JSON doubles the backslashes).
- `rows`: `split` (one row per split, day so far) or `splitInterval` (one row per 30-minute interval and split).
- `properties`: inputs a script can set. `SPLIT(S)` (type `splitList`) takes splits separated by semicolons, such as `1053;1324`. Leaving it out covers every split.
- `columns`: each has a `heading` and a `value`. A value is one CMS item or a sum or difference of items, such as `INQUEUE + INRING` or `I_STAFFTIME - I_AUXTIME`. A ratio adds `per` (the denominator) and `format`: `whole` (rounded half up) or `percent` (one decimal). `note` is optional.

Items come from the engine: row items (`SPLIT`, plus `ROW_DATE` and `STARTTIME` in interval reports), real-time status items (such as `STAFFED`, `INQUEUE`, `OLDESTCALL`, `EWTMEDIUM`) and cumulative items (such as `ACDCALLS`, `ANSTIME`, `I_STAFFTIME`). The full lists are `rowItems`, `statusItems` and `cumulativeItems` in `rtr.py`. Definitions are checked when loaded: unknown items, mixed item kinds, headings with commas or quotes, and similar mistakes stop with a message naming the report and column.

To add a report, add a definition. No code changes are needed unless it uses an item the engine does not simulate yet.

## Fake CMS Supervisor

`web/supervisor.py` copies the Supervisor objects and members the project's `.acsauto` scripts and VBA use, with the same names, so a COM wrapper can expose them unchanged later. It is pure Python and needs no installs.

| Object | Members |
|---|---|
| `CvsApplication` (ACSUP.cvsApplication) | `Servers`, `Interactive`, `Name`, `Version` |
| `Servers` | `Count`, `Item(i)` (1-based; lookup by name is not supported, as in the real collection), For Each |
| server (`cvsSrv`) | `Name`, `ServerKey`, `Interactive`, `Reports`, `ActiveTasks`, `AgentMgmt` |
| `Reports` | `ACD`, `Reports(name)` (returns None, Nothing in VBScript, when not found), `CreateReport(info)` |
| report (`Rep`) | `Window.Top/Left/Width/Height`, `TimeZone`, `SetProperty`, `ExportData`, `Quit`, `TaskID` |
| `ActiveTasks` | `Count`, `Remove(taskId)` |
| `AgentMgmt` (`AgMngObj`) | `AcdStartUp`, `OleAgentSetSkill_R16_1` (see Skill assignment) |
| `CvsLog` (ACSERR.cvsLog) | `AutoLogWrite(text)`; writes a rolling `cvs.log` kept under 10 KB (oldest lines dropped) |

Each server (by default sales, commercial and os `.cms.contoso.net`) has its own simulation with the same split numbers. The first server uses the base seed, so its exports match the saved expected files; the others use derived seeds. All servers share one clock (`advance`, `advanceTo`). `serverNamed` picks the server a script's `'SERVERNAME=` header names, the way the script host chooses `cvsSrv`.

`CreateReport` returns `(ok, report)`, the Python form of the COM ByRef `Rep` argument. `SetProperty` checks its value straight away. `Quit` closes the report but leaves the task until the script removes it, matching the scripts' `Rep.Quit` then `ActiveTasks.Remove Rep.TaskID`.

`ExportData(fileName, fieldSeparator, textDelimiter, nullToZero, labels, durSecs)`:

- `fieldSeparator` is a character code (44 = comma, 9 = tab). A separator that appears in the data is refused, because there is no text qualifier.
- `nullToZero` True writes null calculations (such as ASA with no answered calls) as 0; False leaves them empty. Status columns in ended intervals are always empty.
- `labels` False leaves out the header row.
- It returns False, with the reason in `lastError`, when the file cannot be written (for example a missing folder).

Errors the real Supervisor would raise to a script are `CmsError`. Real features the fake does not simulate raise `NotModelledError`, so a test notices instead of getting made-up output: text qualifiers, durations not in seconds, `ReportView`, and skill changes other than call handling preference 1 (skill level) without direct agent skills or service objectives.

### Skill assignment

Recorded "Change Agent Skills" scripts run unchanged:

    Set AgMngObj = cvsSrv.AgentMgmt
    AgMngObj.AcdStartUp -1, "", cvsSrv.ServerKey, -1
    AgMngObj.OleAgentSetSkill_R16_1 1, "1234567;2345678", 1, 0, 0, 0, 3, SetArr, ""

`SetArr` is filled from row 1: column 1 is the skill, column 2 its level (columns 3 and 4 are 0 in recorded scripts). `AcdStartUp` checks the server key; `OleAgentSetSkill_R16_1` replaces each listed agent's skills and returns True when every agent succeeds. Each agent's result (successful with the skills set, or failed with the reason) goes to `cvs.log`, as Supervisor records it. An agent fails when the ID is not administered on that server, a skill is not administered, or a level is outside 1 to 16. Malformed calls (no `AcdStartUp`, ACD other than 1, a short or duplicated skill array) raise `CmsError`.

Every server administers a fixed roster of 20 login IDs per split, the same every day; each day staffs as many of them as its call volume needs. Agents not working today can still be skilled, and the change applies when they next work. Each agent starts with the template: an APS skill (101 to 110, one per home split) at level 1, the home split at level 2, and a site skill (901 or 902) at level 16. APS and site skills are administered but non-routing; routing skills use levels 2 to 15. Levels are 1 (best) to 16.

A change takes effect at the agent's next call selection; a call in progress finishes under its original skill. haglog keeps the skills the agent held at login, as CMS does.

`tests/test_skills.py` checks the templates, multi-skill routing, OTHER, per-skill agent items adding up to the split items, the AgentMgmt pattern and the rolling log. `SkillingTests` in `tests/test_runner.py` runs `tests/Sample Skilling.acsauto.txt` through the COM server: skills change, failures reach `cvs.log`, changes survive a new server process, and the script opens through the file association.

Checked against the project's generated export scripts: all six RTR and interval scripts name a known server and a defined report and use only modelled `ExportData` options. The dropped SACT script takes its "report not found" path.

Only ACD 1 has reports. CMS numbers ACDs with a single digit (1, 2 or 3) and in this setup everything ran on ACD 1. `ServerKey` returns the server name because the VBA access check reads `cvsSrv.ServerKey` to mean the server name when confirming access to the sales and commercial servers. Whether real Supervisor has a member by that name is unconfirmed. Report names match exactly, including case (also unconfirmed).

## Browser page

    python -m http.server 8000 --bind 127.0.0.1 --directory web

Open http://127.0.0.1:8000/ in Edge. The page loads Pyodide 0.27.7 (Python 3.12) from jsDelivr, so it needs internet access, then runs the same `rtr.py`, `reports.py` and `reports.json` in the browser. Choose a seed and time and select **Go to time**, run the clock at real time up to 300x, and download either export. Press Ctrl+C in PowerShell to stop the server.

Only the `web` folder needs static hosting. `.github/workflows/pages.yml` publishes it to GitHub Pages on every push to `main` (the repository's Pages source must be set to GitHub Actions).

`web/page.py` is a small adapter between the page and the Python modules. It keeps the current simulation and hands the page JSON text or CSV bytes, so the JavaScript never manages Python objects. The page simulates in 15-minute chunks so it stays responsive while jumping ahead.

## Command-line export

    python -B web/export.py rtr.csv --seed 42 --time 10:15:00
    python -B web/export.py interval.csv --report interval --seed 42 --time 10:15:00 --date 2026-06-01
    python -B web/export.py two.csv --splits "1053;8364"

`--splits` sets the SPLIT(S) property. The simulation starts at 08:00:00 and runs one second at a time to the chosen time (up to 20:00:00). The same seed and time always give the same file. The output file is overwritten if it exists.

## Verification

    python -m unittest discover -s tests
    npm install
    node tests/browser.cjs

`tests/Expected RTR Export.csv` and `tests/Expected Interval Export.csv` are saved outputs for seed 42 at 10:15:00 (date 2026-06-01). They guard against unintended changes; the other tests check the CMS relationships independently.

The browser check needs Node, Edge and `python` on PATH (or the PYTHON environment variable set). It serves `web` on loopback, opens the page in Edge, and compares both downloads to native Python byte for byte: at 10:15:00 for seed 42, at 12:30:00 for seed 7, and after running the live clock at 60x.

## Export layout

Comma separated, no text qualifier, one header row, Windows-1252 encoding, CRLF line endings, durations in whole seconds, no totals row (totals are calculated downstream). Empty calculations (for example ASA with no answered calls) are written as 0, matching the `.acsauto` NullToZero setting. Percentages have one decimal for the demo; the real CMS export used whole numbers, and Power Query added decimals in its own calculations.

| Column | CMS source |
|---|---|
| SPLIT | split/skill number |
| STF | STAFFED = AVAILABLE + AGINRING + ONACD + INACW + INAUX + OTHER |
| AVL | AVAILABLE |
| CIQ | INQUEUE + INRING |
| ON CLL | ONACD |
| AUX | INAUX |
| AR % | 100 * ABNCALLS / (ACDCALLS + ABNCALLS) |
| OFF | CALLSOFFERED |
| ABN | ABNCALLS |
| LCW | OLDESTCALL (queue or ringing) |
| EWT | EWTMEDIUM |
| ASA | ANSTIME / ACDCALLS |
| AHT | (ACDTIME + ACWTIME + HOLDTIME) / ACDCALLS |
| Occ % | 100 * (I_ACDTIME + I_ACWTIME) / (I_STAFFTIME - I_AUXTIME) |
| AUX Time | I_AUXTIME |
| Avail Time | I_AVAILTIME |
| Staffed Time | I_STAFFTIME |

Status columns (STF, AVL, CIQ, ON CLL, AUX, LCW, EWT) describe the moment of the snapshot. The others are totals for the day so far.

### Interval export

The same columns, preceded by ROW_DATE (MM/DD/YYYY for the demo; the real CMS export used YYYY-MM-DD) and STARTTIME (the interval start as a plain HHMM number: 0 = 12:00 AM, 600 = 6:00 AM, 1430 = 2:30 PM). It covers the day so far in 30-minute intervals, one row per interval and split, ordered by STARTTIME then SPLIT. Each row's counts and calculations use only that interval's items. The status columns have values only in the current interval and are empty (null) in earlier intervals. Like the RTR export, there is no totals row.

## How the simulation works

Think of `web/rtr.py` as a standard module with a few class modules. `Simulation` holds ten `SplitState` objects, each with its own agents and queue. Each second, `SplitState.tick` does the following:

1. A call may arrive (a per-second chance based on the split's hourly rate and the time of day).
2. Callers who have waited longer than their patience abandon.
3. Each agent counts down: ringing, then talking (with hold on some calls), then ACW, then available or occasionally AUX.
4. Waiting calls ring at the agent who has been available longest.
5. Each logged-in agent adds one second to staffed time and to the time item for their state.

Like the CMS rule that calls are recorded when they complete, a call adds to ACDCALLS, ANSTIME, ACDTIME and HOLDTIME when it ends, and ACWTIME when its ACW ends. Every count goes to both the day-so-far total and the 30-minute interval it happens in (`SplitState.count`), so the intervals always add up to the day.

Each agent has a random 7-digit login ID, unique across splits and servers and repeatable for a seed (`Simulation.agents()` lists those working today). The IDs come from their own random stream, so adding them did not change any call data.

Agents can hold several routing skills. A waiting call rings at the available agent skilled for its split who has been available longest, but an agent is passed over while one of their better-level skills (lower number) has calls waiting. Staffed, available and AUX time count in every routing skill the agent holds; ACD and ACW time count in the skill of the call. An agent busy on another skill's call shows as OTHER. Each agent also keeps interval items per skill, which become the hagent rows.

The random numbers use only `random.Random.random()` and whole-number maths, so native Python (3.15 tested) and the browser (Pyodide, Python 3.12) produce byte-identical files.

## Simplifications

- Starting templates give each agent one routing skill; multi-skilling comes from skill changes. No AUXIN/AUXOUT calls, transfers or outflow.
- Non-routing skills (APS, site) have no hsplit or hagent rows; they appear only in haglog and in `SimAgentSkills`.
- Callers abandon only while queued, not while ringing.
- EWT is an estimate (calls in queue plus one, times average handle time, divided by agents not in AUX). The real value comes from the switch.
- Agents log in between 08:00 and 09:30 and stay logged in.

## Running scripts and VBA against the fake (Windows)

Needs Windows, Python with pywin32 (`python -m pip install pywin32`) and VBScript (`cscript`).

    python windows/comserver.py --register      # once; per-user, no admin
    python windows/comserver.py --status        # registration and running server processes
    python windows/comserver.py --stop          # stop running servers, for example after code changes
    python windows/comserver.py --unregister    # remove everything --register added

`--register` adds `ACSUP.cvsApplication` and `ACSERR.cvsLog` under `HKEY_CURRENT_USER\Software\Classes` (64-bit and 32-bit views), pointing to this folder and the current Python's `pythonw.exe`. It refuses to run if real Supervisor classes are registered for the machine. `--unregister` removes only keys it created. The server runs out of process, so 64-bit Excel and both 64-bit and 32-bit `cscript` can use it, and it exits when the last script or workbook releases it.

### Running an .acsauto script

    .\windows\Invoke-AcsAuto.ps1 -path "RTR Export.acsauto" -clock 10:15:00 -seed 42

The Supervisor script host normally supplies `cvsSrv`. The runner writes a small VBScript wrapper that creates `ACSUP.cvsApplication`, picks the server named in the script's `'SERVERNAME=` line, adds the script unchanged and calls `Main`. Afterwards it shows the script's output, what the fake did (from `run/fakecms.log`) and any `cvs.log` lines.

| Option | Meaning |
|---|---|
| `-clock HH:MM:SS` | Fixed simulated time. Without it, the simulation follows the PC clock (08:00 to 20:00) and ROW_DATE is today. |
| `-seed`, `-rowDate` | Simulation seed (default 42) and ROW_DATE for a fixed clock (default 2026-06-01). |
| `-passes N` | Stops a "loop until the hour changes" script after N passes (default 1; 0 runs it as written). A wrapper-level `Hour` function replaces the built-in: the first two calls return the real hour, and after N more it returns the next hour. |
| `-sleepSeconds` | Length of sleep-timer stubs the runner creates when a script calls a missing `.vbs` (only if its folder exists). |
| `-timeoutSeconds`, `-bit32` | Stop after this long (exit code 124); use 32-bit `cscript`. |

### VBA

With the classes registered, `CreateObject("ACSUP.cvsApplication")` in VBA returns the fake. It starts at seed 42 following the PC clock. `Sim*` members, which are not part of CMS, control it: `SimReset seed, rowDate`, `SimSetClock "HH:MM:SS"`, `SimFollowRealTime seed` and `SimClock`. For skilling tests: `SimLoginIds(server, split)` returns the login IDs working today on server position 1 to Count ("id;id;...", split 0 for all), `SimAgentSkills(server, loginId)` returns an agent's skills as "skill:level;..." ordered by level (for example `101:1;1053:2;901:16`), and `SimClearSkillChanges` returns every agent to the starting template.

Successful skill changes are saved in `run/agentskills.json` and applied whenever a simulation is built, so they outlast the server process (each script run usually starts a new one), like skills administered in CMS.

`--register` also associates `.acsauto` files with the runner for the current user (`CmsSimulator.AcsAuto`, opening `Invoke-AcsAuto.ps1 -path "%1"` following the PC clock), so a VBA macro that starts scripts with `WScript.Shell.Run` and waits for a flag file works unchanged. It leaves an existing association alone unless `--force` is given, and `--unregister` removes only its own. VBA declared with Supervisor types needs `As Object` instead, since the fake has no type library.

### Limitations and findings

- `CreateReport(Info, Rep)` fills `Rep` through ByRef as the scripts expect. pywin32 fills ByRef arguments in order rather than by position, so if the first argument is an expression rather than a variable, `Rep` receives the report info instead; its report methods then raise an error that says so.
- Each script run normally starts a fresh server, so the runner always sets the seed and clock. Scripts running at the same time share one server.
- Finding from running the original scripts: they `Set Log = CreateObject("ACSERR.cvsLog")` without `Dim Log`. `Log` is also a VBScript built-in function, so the assignment fails with error 501 (Illegal assignment), `On Error Resume Next` hides it, and the "report not found" line is never written. Adding `Dim Log` fixes it. The simulator reproduces this because it runs the scripts in the real VBScript engine.

Checked: the six generated RTR and interval scripts run unchanged and each exports once; the sales server's files are byte-identical to `tests/Expected RTR Export.csv` and `tests/Expected Interval Export.csv`. `tests/test_runner.py` repeats this with `tests/Sample Export.acsauto.txt` (64-bit and 32-bit `cscript`, several passes, a missing report, another server and an unknown server). It is skipped when the classes are not registered.

## CMS warehouse tables for SQL queries (Windows, LocalDB)

The project's SQL reads a reporting warehouse that copies CMS tables, not CMS itself. `windows/cmssql.py` builds a simulated copy in SQL Server Express LocalDB with the same database, schema and object names, so those queries run with only the server name changed to `(localdb)\MSSQLLocalDB`.

    python -m pip install pyodbc
    python windows/cmssql.py --build                 # 45 days ending today; today through the current time
    python windows/cmssql.py --build --days 10 --end-date 2026-06-01 --through 10:15:00
    python windows/cmssql.py --status
    python windows/cmssql.py --drop

| Object | Contents |
|---|---|
| `[CallData].[CMS].[hsplit]`, `[CallData].[CMS].[vwHsplit]` | One row per finished 30-minute interval, split and server: `row_date`, `starttime` (HHMM), `intrvl`, `acd`, `split`, `serverid`, then the CMS items `callsoffered`, `acdcalls`, `abncalls`, `acceptable`, `anstime`, `acdtime`, `acwtime`, `holdtime`, `maxocwtime`, `i_acdtime`, `i_acwtime`, `i_auxtime`, `i_availtime`, `i_stafftime` |
| `[Mapping].[MAP].[tblCMS]` | `ID`, `ACD`, `CommonName`, `ServerName`: RES = 1, OS = 2, SMB = 3 |
| `[Mapping].[MAP].[tblSkillVdnLibrary]` | Per server and split: `[Skill VDN]`, `[Skill VDN Type]`, `LOB`, `[Sub LOB]`, `Division`, `[Eng-Spn]`, `Market`, `Company`, `Biller`, `Landing`, `VendorName`, `[CMS Item Name]`, `CMS`, `ACD`, `ServerID`, `StartDate`, `EndDate` (fictional values from `web/cmsmapping.json`) |
| `[Reporting].[RPT].[vwCallData]` | hsplit joined to the mapping the way the queries join them: `split = [Skill VDN]` with `row_date BETWEEN StartDate AND EndDate`, then `CMS = CommonName`, `ACD` and `serverid = ID` |
| `[CallData].[CMS].[hagent]`, `[vwHagent]` | One row per finished interval, routing skill and agent staffed in it: `row_date`, `starttime`, `intrvl`, `acd`, `split`, `logid` (text), `serverid`, then `acdcalls`, `acdtime`, `acwtime`, `holdtime`, `i_acdtime`, `i_acwtime`, `i_auxtime`, `i_availtime`, `i_stafftime` |
| `[CallData].[CMS].[dagent]`, `[vwDagent]` | hagent summed per day, split and agent; completed days only, as CMS writes daily rows when the day ends |
| `[CallData].[CMS].[haglog]`, `[vwHaglog]` | One row per agent login: `row_date`, `acd`, `serverid`, `logid`, `seq_num`, `login`, `login_utc` (UNIX seconds), `login_est` (datetime), then `logonskill1`/`sklevel1` to `logonskill60`/`sklevel60`, the skills held at login ordered by level (unused pairs are 0) |
| `[Employee].[EMP].[vwEmployee]` | Fictional roster, one row per administered login ID: `CMSID` (= `logid`), `PSID`, `PID`, `[Agent Name]`, `[Staff Group]`, `[Location Name]`, `[Role Long Desc]`, `AgentType`, `Company`, `Division`, `LOB`, `[WFM LOB]`, `[WFM Skilling]`, `[Eng-Spn]`, `Biller`, `PEER_GROUP`, `HireDate`, `StartDate`, `EndDate` |

Connected to the `CmsSimulator` database, two-part names also work through synonyms: `[CallData].[vwHsplit]`, `[CallData].[vwHagent]`, `[CallData].[vwDagent]`, `[CallData].[vwHaglog]` (and the tables), `[Mapping].[tblSkillVdnLibrary]`, `[Mapping].[tblCMS]`, `[Reporting].[vwCallData]`, `[Employee].[vwEmployee]`.

Agent queries join the roster the way the project's queries do: `logid = [CMSID] AND row_date BETWEEN StartDate AND EndDate`. Summed over agents, every dagent item equals the split's hsplit total for the day.

- Each server and day is its own simulation. Seeds come from the base seed, server and date (`cmsdata.daySeed`); the fake Supervisor uses the same rule, so a day's exports match that day's hsplit rows. 2026-06-01 on the sales server keeps the base seed.
- CMS writes an interval row when the interval ends, so a partial day stops at the last finished interval.
- `ACCEPTABLE` uses a 30-second service level for every split. `holdtime` is the split-table item HOLDTIME (callers on hold); HOLDACDTIME is the agent-table item.
- Database files go to `%LOCALAPPDATA%\CmsSimulator\db` (`--data-folder` changes it). SQL Server cannot store files on volumes whose physical sector size is above 4096 bytes, which some NVMe drives report. Each database carries a marker property, and the script only drops databases that have it.
- haglog has no time zones: `login`, `login_utc` and `login_est` all use the simulated local time. Each agent logs in once a day (`seq_num` 1).
- The warehouse tables hold the starting skills; skill changes made through the fake Supervisor affect only its live simulation.
- A full 45-day build took about 5 minutes before the agent tables were added; expect it to take longer now.
- Not simulated: VDN rows (`hvdn`, `[Skill VDN Type] = 'VDN'`), AUX reason codes (`i_auxtime0` to `i_auxtime9`), other warehouse databases the queries join (Workforce, Reference), the "Skilling - Agent Audit" process and its Oracle admin log. Queries that use those fail with "Invalid object name".

`tests/test_cmsdata.py` checks the rows (including against the saved interval export, agent totals against hsplit, haglog skill order and roster coverage). `tests/test_cmssql.py` builds a throwaway `Test_` copy and runs query shapes taken from the project: the Post Mortem join, the dashboard's `vwCallData` aggregate with its interval expression, two-part names, dagent against hsplit, and dagent joined to vwEmployee. It also builds a one-database copy and checks the demo users and the workbook's SQL (below). It is skipped without LocalDB.

### One database (Azure SQL Database)

Azure SQL Database cannot query across databases, so `--database NAME` builds everything into one database instead, with schemas named after the warehouse databases. The same two-part names then work without synonyms: `[CallData].[vwHsplit]`, `[Mapping].[tblCMS]`, `[Reporting].[vwCallData]`, `[Employee].[vwEmployee]`.

    python windows/cmssql.py --build --database CmsDemo --days 14 --end-date 2026-06-01          # LocalDB
    python windows/cmssql.py --build --server tcp:NAME.database.windows.net,1433 --database DB --auth entra --user you@example.com
    python windows/cmssql.py --status --database DB ...
    python windows/cmssql.py --drop --database DB ...

- `--auth entra` signs in through the browser (Microsoft Entra), so no admin password is stored. `--auth sql --user NAME` asks for a password instead. LocalDB uses Windows sign-in.
- On LocalDB the database is created if it is missing. On any other server it must already exist; the script never creates one there, because on Azure that could create a paid database.
- An existing database is used only if it carries the script's marker or is empty. A rebuild replaces the four schemas and their contents and keeps demo users. `--drop` removes the schemas and demo users, and drops the database only if it is on LocalDB and the script created it.
- A paused serverless database refuses or delays connections while it resumes. The script waits up to 60 seconds per attempt and retries, and it connects before simulating so the database is awake by the time rows load.
- `--auth entra` fails with error 0x534 when the Entra admin is a personal Microsoft account (for example one based on Gmail): Azure adds it to the directory as a guest, and the ODBC driver's interactive sign-in does not accept it. Use `--auth sql` with the server's SQL admin login instead.

Server firewall rules (Azure only) let one address in at a time; the rules are checked at Azure's gateway, so blocked addresses never reach the database:

    python windows/cmssql.py --allow-ip employerA --ip 203.0.113.7 --server ... --auth sql --user ADMIN   # rule demo-employerA
    python windows/cmssql.py --list-ips ...
    python windows/cmssql.py --remove-ip employerA ...

The script only creates and removes rules named `demo-NAME` and accepts only public IPv4 addresses. It needs a connection itself, so if your own address changes, update your rule in the Azure portal (server, **Security > Networking**).

Demo users are contained database users (no server login) in the role `demoReader`, which may only read the four schemas:

    python windows/cmssql.py --add-user employerA --server ... --database DB --auth entra     # asks for the password twice
    python windows/cmssql.py --list-users ...
    python windows/cmssql.py --remove-user employerA ...

Passwords are typed at a prompt (at least 12 characters) and sent as a query parameter, never written to a file or pasted into SQL text. The script lists and removes only users it created. LocalDB does not allow contained users with passwords by default, so the tests create users without a login and check their permissions with `EXECUTE AS USER`; password sign-in is for Azure.

## Excel demo workbook

`excel/CMS Demo.xlsx` shows Power Query against the warehouse. The queries live in `excel/PQ - CMS Demo.txt`, and `excel/New-DemoWorkbook.ps1` builds the workbook from them through Excel: it adds every query, loads the three report queries to sheets, refreshes and saves.

    .\excel\New-DemoWorkbook.ps1                                                    # LocalDB, database CmsDemo
    .\excel\New-DemoWorkbook.ps1 -server tcp:NAME.database.windows.net,1433 -database DB -noRefresh

| Query | What it shows |
|---|---|
| `qryServerName`, `qryDatabaseName` | Parameters for the server and database |
| `fnxStartTime`, `fnxDivide` | Functions: HHMM `starttime` to a time; a ratio that is null instead of an error on zero |
| `qryEmployee`, `qrySkillLibrary` | Navigation queries (no native SQL), so their filters and column choices fold to SQL; connection only |
| `qryIntervalPerformance` | Native T-SQL totals from `vwCallData` by interval, CMS and LOB, then AR %, SVL %, ASA, AHT and occupancy in Power Query |
| `qryAgentDaily` | Native T-SQL agent totals from `vwDagent`, merged in Power Query with the roster over its date range |
| `qryLoginSkills` | haglog's 60 skill/level column pairs unpivoted into rows, paired again and merged with the skill library to tell routing from non-routing skills |

The native queries pick the latest completed day themselves (the latest `row_date` in `dagent`, which CMS writes only when a day has ended), so the workbook works with any build. A viewer refreshing against Azure chooses **Database** credentials, enters the demo user's name and password (Excel stores them in its own settings, not in the workbook) and approves each native query once. If the login is refused, the credential level should be the database (`server;database`), not the server: a contained demo user exists only inside its database. Refreshing through COM cannot show Excel's credential dialog, so before the script can build against Azure, refresh once in Excel itself to store the credentials. The workbook's **About** sheet says the same. `tests/test_cmssql.py` runs the workbook's native SQL against a one-database build.

## SQLite copy and the browser SQL panel

    python web/cmssqlite.py --build      # writes web/data/CallData.sqlite, Mapping.sqlite, Reporting.sqlite, Employee.sqlite

The page's **Query the simulated warehouse** panel runs read-only SQL against a SQLite copy: 14 days of hsplit (2026-05-19 to 2026-06-01, seed 42) and the last 7 days of hagent, dagent and haglog (from 2026-05-26), about 5.5 MB in four files, one per warehouse database. hagent is about ten times the size of hsplit, so `--agent-days` (default 7) limits it. The files are attached under their database names, so queries use the same two-part names as LocalDB's `CmsSimulator` database: `[CallData].[vwHsplit]`, `[CallData].[vwHagent]`, `[CallData].[vwDagent]`, `[CallData].[vwHaglog]` (and the tables), `[Mapping].[tblCMS]`, `[Mapping].[tblSkillVdnLibrary]`, `[Reporting].[vwCallData]`, `[Employee].[vwEmployee]`.

- SQLite does not allow a view to read another database, so `[Reporting].[vwCallData]` is a table filled from the same join when the files are built, and `[Employee].[vwEmployee]` is a table. The CallData `vw` objects are real views.
- The dialect is SQLite: bracketed names, joins, `BETWEEN`, `SUM`, `ROUND` and `CAST` work; T-SQL functions (`CONVERT`, `DATEADD`, `FORMAT`, `GETDATE`, `TOP`) do not. Dates are `YYYY-MM-DD` text and `login_est` is `YYYY-MM-DD HH:MM:SS` text.
- Queries are read-only: the files are attached read-only and an authorizer refuses anything but reads (no writes, `ATTACH` or `PRAGMA`). One statement at a time; results stop at 500 rows.
- The page loads Python's `sqlite3` package and the four files only when the panel is first used, so start-up is unchanged.
- The example queries live in `web/page.py` (`sqlExamples`), so the page and the tests use the same list.

`tests/test_cmssqlite.py` builds a two-day copy and checks counts, totals against the simulation, the agent-day limit, the roster join, the read-only rules and the row limit, then checks the shipped files (coverage and the reference day). The browser check runs three examples in the page (including dagent joined to vwEmployee) and compares the tables with native Python, and checks that a write is refused.
