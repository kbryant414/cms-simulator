"""Fictional CMS Designer reports: load definitions and build rows and CSV exports.

Report layouts live in reports.json, not in code. Each definition names the
report (as a script would pass it to Reports.Reports), how rows are grouped,
its input properties and its columns. A column is a CMS item, a sum or
difference of items, or a ratio of two such sums. Adding a report means adding
a definition; the engine (rtr.py) supplies the item values.
"""
# Version: v02

# VBA comparison: loadDefinitions is like reading a settings sheet into a
# Dictionary of report objects; reportRows loops over splits (and intervals)
# like nested For Each loops and fills each column from the definition.

import datetime
import json
from pathlib import Path

import rtr

definitionsFile = Path(__file__).with_name("reports.json")
defaultDate = "2026-06-01"
rowKinds = ("split", "splitInterval")
propertyTypes = ("splitList",)
ratioFormats = ("whole", "percent")
columnKeys = {"heading", "value", "per", "format", "note"}

# Every item a definition may use, and its kind
itemKinds = {}
itemKinds.update(dict.fromkeys(rtr.rowItems, "row"))
itemKinds.update(dict.fromkeys(rtr.statusItems, "status"))
itemKinds.update(dict.fromkeys(rtr.cumulativeItems, "cumulative"))


class Column:
    def __init__(self, heading, terms, perTerms, valueFormat, kind):
        self.heading = heading
        self.terms = terms  # list of (sign, item), sign is +1 or -1
        self.perTerms = perTerms  # same, or None when the column is not a ratio
        self.format = valueFormat  # "count", "whole" or "percent"
        self.kind = kind  # "row", "status" or "cumulative"


class ReportDefinition:
    def __init__(self, name, rows, properties, columns):
        self.name = name
        self.rows = rows
        self.properties = properties  # property name -> type
        self.columns = columns
        self.headers = tuple(c.heading for c in columns)


def parseExpression(text, where):
    """'A + B - C' -> [(1, 'A'), (1, 'B'), (-1, 'C')]. Items and signs are separated by spaces."""
    if not isinstance(text, str) or not text.strip():
        raise ValueError(f"{where}: expected item names such as 'ACDCALLS + ABNCALLS'.")
    tokens = text.split()
    terms = []
    sign = 1
    for position, token in enumerate(tokens):
        if position % 2:  # odd positions must be operators
            if token not in "+-" or len(token) != 1:
                raise ValueError(f"{where}: expected + or - but found '{token}'.")
            sign = 1 if token == "+" else -1
        else:
            if token not in itemKinds:
                raise ValueError(f"{where}: unknown CMS item '{token}'.")
            terms.append((sign, token))
    if len(tokens) % 2 == 0:
        raise ValueError(f"{where}: expression ends with an operator.")
    return terms


def parseColumn(raw, reportName, rows):
    where = f"{reportName}, column {raw.get('heading', '?') if isinstance(raw, dict) else '?'}"
    if not isinstance(raw, dict):
        raise ValueError(f"{where}: each column must be an object.")
    unknownKeys = set(raw) - columnKeys
    if unknownKeys:
        raise ValueError(f"{where}: unknown setting(s) {', '.join(sorted(unknownKeys))}.")
    heading = raw.get("heading")
    # No text qualifier in the export, so headings cannot hold commas, quotes or line breaks
    if not isinstance(heading, str) or not heading or any(ch in heading for ch in ',"\r\n'):
        raise ValueError(f"{where}: heading must be text without commas, quotes or line breaks.")
    if not all(32 <= ord(ch) < 127 for ch in heading):
        raise ValueError(f"{where}: heading must be plain ASCII.")
    terms = parseExpression(raw.get("value"), where + " value")
    perTerms = parseExpression(raw["per"], where + " per") if "per" in raw else None
    kinds = {itemKinds[item] for _, item in terms + (perTerms or [])}
    if len(kinds) > 1:
        raise ValueError(f"{where}: cannot mix status, cumulative and row items.")
    kind = kinds.pop()
    if kind == "row":
        if len(terms) > 1 or perTerms:
            raise ValueError(f"{where}: row items (SPLIT, ROW_DATE, STARTTIME) stand alone.")
        if terms[0][1] in ("ROW_DATE", "STARTTIME") and rows != "splitInterval":
            raise ValueError(f"{where}: {terms[0][1]} is only available in interval reports.")
    if perTerms is None:
        if "format" in raw:
            raise ValueError(f"{where}: format applies only to ratio columns (with per).")
        valueFormat = "count"
    else:
        valueFormat = raw.get("format")
        if valueFormat not in ratioFormats:
            raise ValueError(f"{where}: ratio format must be one of {', '.join(ratioFormats)}.")
    return Column(heading, terms, perTerms, valueFormat, kind)


def parseDefinitions(data):
    """Check definition data (already loaded from JSON) and return name -> ReportDefinition."""
    if not isinstance(data, dict) or not isinstance(data.get("reports"), list):
        raise ValueError("Report definitions need a 'reports' list.")
    definitions = {}
    for raw in data["reports"]:
        name = raw.get("name") if isinstance(raw, dict) else None
        if not isinstance(name, str) or not name.strip():
            raise ValueError("Every report needs a name.")
        if name in definitions:
            raise ValueError(f"{name}: defined more than once.")
        rows = raw.get("rows")
        if rows not in rowKinds:
            raise ValueError(f"{name}: rows must be one of {', '.join(rowKinds)}.")
        properties = {}
        for prop in raw.get("properties", []):
            if not isinstance(prop, dict) or prop.get("type") not in propertyTypes or not prop.get("name"):
                raise ValueError(f"{name}: each property needs a name and a type ({', '.join(propertyTypes)}).")
            properties[prop["name"]] = prop["type"]
        rawColumns = raw.get("columns")
        if not isinstance(rawColumns, list) or not rawColumns:
            raise ValueError(f"{name}: needs at least one column.")
        columns = [parseColumn(c, name, rows) for c in rawColumns]
        headings = [c.heading for c in columns]
        if len(set(headings)) != len(headings):
            raise ValueError(f"{name}: column headings must be unique.")
        definitions[name] = ReportDefinition(name, rows, properties, columns)
    return definitions


def loadDefinitions(path=definitionsFile):
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
    except json.JSONDecodeError as error:
        raise ValueError(f"{Path(path).name} is not valid JSON: {error}") from None
    return parseDefinitions(data)


def percentText(numerator, denominator):
    """100 * numerator / denominator with one decimal, rounded half up. Zero denominator gives '0'."""
    if denominator == 0:
        return "0"
    tenths = rtr.wholeSeconds(numerator * 1000, denominator)  # integer maths avoids float rounding
    return f"{tenths // 10}.{tenths % 10}"


def startTimeNumber(seconds):
    """Seconds after midnight -> CMS STARTTIME as a plain HHMM number (0, 600, 1430)."""
    return seconds // 3600 * 100 + seconds % 3600 // 60


def rowDateText(isoDate):
    """'YYYY-MM-DD' -> ROW_DATE as MM/DD/YYYY. The simulation itself has no date."""
    try:
        day = datetime.date.fromisoformat(isoDate)
    except (TypeError, ValueError):
        raise ValueError("Use YYYY-MM-DD for the date, for example 2026-06-01.") from None
    return f"{day.month:02d}/{day.day:02d}/{day.year:04d}"


def selectSplits(simulation, definition, properties):
    """Splits the report covers, sorted by number. No SPLIT(S) property means every split."""
    properties = properties or {}
    for name in properties:
        if name not in definition.properties:
            raise ValueError(f"{definition.name} has no property '{name}'.")
    byNumber = {s.config.split: s for s in simulation.splits}
    chosen = set(byNumber)
    for name, value in properties.items():
        if definition.properties[name] == "splitList":
            # Scripts pass splits as text separated by semicolons, for example "1053;1324"
            parts = [p.strip() for p in str(value).split(";") if p.strip()]
            if not parts:
                raise ValueError(f"{name} needs at least one split.")
            for part in parts:
                if not part.isdigit() or int(part) not in byNumber:
                    raise ValueError(f"{name}: split {part} does not exist.")
            chosen = {int(p) for p in parts}
    return [byNumber[number] for number in sorted(chosen)]


def cellValue(column, values, hasStatus, nullToZero=True):
    """One cell. Status columns are empty (null) in intervals that have ended.

    A ratio with a zero denominator is null: written as 0 when nullToZero is
    True (the .acsauto setting), otherwise left empty.
    """
    if column.kind == "status" and not hasStatus:
        return ""
    if column.kind == "row":
        return values[column.terms[0][1]]
    total = sum(sign * values[item] for sign, item in column.terms)
    if column.perTerms is None:
        return total
    denominator = sum(sign * values[item] for sign, item in column.perTerms)
    if denominator == 0 and not nullToZero:
        return ""
    if column.format == "percent":
        return percentText(total, denominator)
    return rtr.wholeSeconds(total, denominator)


def reportRows(simulation, definition, properties=None, isoDate=defaultDate, nullToZero=True):
    """Rows for one report at the simulation's current clock. No totals row.

    split rows: one per split, day so far. splitInterval rows: one per
    30-minute interval and split for the day so far, ordered by STARTTIME then
    split; status columns are filled only in the current interval.
    """
    splitStates = selectSplits(simulation, definition, properties)
    rows = []
    if definition.rows == "split":
        for splitState in splitStates:
            values = {"SPLIT": splitState.config.split}
            values.update(splitState.items)
            values.update(splitState.status(simulation.clock))
            rows.append([cellValue(c, values, True, nullToZero) for c in definition.columns])
        return rows
    dateText = rowDateText(isoDate)
    current = rtr.currentIntervalStart(simulation)
    emptyItems = dict.fromkeys(rtr.cumulativeItems, 0)
    for start in range(rtr.dayStart, current + 1, rtr.intervalSeconds):
        for splitState in splitStates:
            values = {"SPLIT": splitState.config.split, "ROW_DATE": dateText, "STARTTIME": startTimeNumber(start)}
            values.update(splitState.intervals.get(start, emptyItems))
            isCurrent = start == current
            if isCurrent:
                values.update(splitState.status(simulation.clock))
            rows.append([cellValue(c, values, isCurrent, nullToZero) for c in definition.columns])
    return rows


def exportCsv(definition, rows, separator=",", labels=True):
    """Text in the layout the .acsauto ExportData call produced.

    Defaults match the scripts: comma separated, no text qualifier, header row
    (labels), durations in whole seconds, CRLF line endings. Callers encode as
    Windows-1252 when saving.
    """
    lines = [separator.join(definition.headers)] if labels else []
    lines += [separator.join(str(value) for value in row) for row in rows]
    return "\r\n".join(lines) + "\r\n" if lines else ""


definitions = loadDefinitions()


def findReport(name):
    """Definition for a report name as a script passes it, or None (the script's 'not found' path)."""
    return definitions.get(name)


# The two reports the demo uses, under their own names for convenience
rtrReportName = "Integrated\\Designer\\S&R RTR - For Export"
intervalReportName = "Integrated\\Designer\\S&R RTR Interval - For Export"
rtrDefinition = definitions[rtrReportName]
intervalDefinition = definitions[intervalReportName]
rtrHeaders = rtrDefinition.headers
intervalHeaders = intervalDefinition.headers
statusHeaders = tuple(c.heading for c in rtrDefinition.columns if c.kind == "status")


def rtrRows(simulation, properties=None):
    return reportRows(simulation, rtrDefinition, properties)


def intervalRows(simulation, isoDate=defaultDate, properties=None):
    return reportRows(simulation, intervalDefinition, properties, isoDate)


def exportRtrCsv(rows):
    return exportCsv(rtrDefinition, rows)


def exportIntervalCsv(rows):
    return exportCsv(intervalDefinition, rows)


def runSnapshot(seed=42, clockText="10:15:00", properties=None):
    """Convenience: simulate from 08:00:00 to clockText and return the RTR export rows."""
    simulation = rtr.Simulation(seed)
    simulation.advanceTo(clockText)
    return rtrRows(simulation, properties)


def runIntervalSnapshot(seed=42, clockText="10:15:00", isoDate=defaultDate, properties=None):
    """Convenience: simulate from 08:00:00 to clockText and return the interval export rows."""
    rowDateText(isoDate)  # check the date before spending time on the simulation
    simulation = rtr.Simulation(seed)
    simulation.advanceTo(clockText)
    return intervalRows(simulation, isoDate, properties)
