"""Read project plans (.xlsx exports) into weekly work for each team member."""
import csv
import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook

WEEK = timedelta(days=7)


@dataclass
class Assignment:
    project: str
    task: str
    person: str
    weeks: dict = field(default_factory=dict)  # Monday -> hours


def monday(day):
    return day - timedelta(days=day.weekday())


def parse_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    return datetime.strptime(str(value).split()[-1], "%y-%m-%d").date()


def workdays(start, finish):
    days = [start + timedelta(days=i) for i in range((finish - start).days + 1)]
    return [d for d in days if d.weekday() < 5] or [start]


def by_week(days, hours):
    weeks = defaultdict(float)
    for d in days:
        weeks[monday(d)] += hours / len(days)
    return dict(weeks)


def parse_people(text, names, default_hours=None, applications=None):
    """Turn 'Nina - 1 hr per day over 2 wks, Omar - 4 hrs' into {name: hours}.

    A name with no hours gets `default_hours` (the task's own Work value).
    """
    found = defaultdict(float)
    for part in re.split(r",(?![^(]*\))", str(text or "")):
        part = part.strip()
        name = next((n for n in names if re.match(rf"{re.escape(n)}\b", part)), None)
        if not name:
            continue  # other teams, vendors and customers are not ours to allocate
        m = re.search(r"([\d.]+)\s*(?:hrs?|hours?)\b", part)
        if not m:
            if default_hours is None or part != name:
                raise ValueError(f"cannot read hours from {part!r}")
            found[name] += default_hours
            continue
        hours = float(m[1])
        if "per application" in part:
            if applications is None:
                raise ValueError(f"{part!r} needs an application count")
            hours *= applications
        elif "per day" in part:
            span = re.search(r"(?:over|for)\s+([\d.]+)\s*(wks?|weeks?|days?)", part)
            if not span:
                raise ValueError(f"cannot read the number of days from {part!r}")
            hours *= float(span[1]) * (5 if span[2].startswith("w") else 1)
        found[name] += hours
    return dict(found)


def applications_for(task, info):
    bank = "bank" in task.lower() or "ach" in task.lower()
    return int(info["bank_applications" if bank else "card_applications"])


def read_plan(path, project, info, team, sheet=None):
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet else wb.active
    rows = list(ws.iter_rows(values_only=True))
    col = {h: i for i, h in enumerate(rows[0]) if h}
    names = [p["name"] for p in team["people"]]
    out, first, last = [], None, None
    for number, row in enumerate(rows[1:], start=2):
        get = lambda h: row[col[h]]
        if not get("Task Name") or not get("Start"):
            continue
        owners, support = get(team["columns"]["owners"]), get(team["columns"]["support"])
        if not owners and not support:
            continue  # summary row
        task = str(get("Task Name")).strip()
        start, finish = parse_date(get("Start")), parse_date(get("Finish"))
        if finish < start:
            raise ValueError(f"{path} row {number}: finish is before start")
        first, last = min(first or start, start), max(last or finish, finish)
        work = float(str(get("Work")).split()[0].replace(",", ""))
        try:
            apps = applications_for(task, info) if "per application" in str(support) else None
            hours = defaultdict(float)
            for source in (parse_people(owners, names, default_hours=work),
                           parse_people(support, names, applications=apps)):
                for n, h in source.items():
                    hours[n] += h
        except ValueError as e:
            raise ValueError(f"{path} row {number}: {e}") from None
        for n, h in hours.items():
            out.append(Assignment(project, task, n, by_week(workdays(start, finish), h)))
    return out, first, last


def read_portfolio(folder, team):
    """Return (assignments, projects). Every plan must be listed in projects.csv."""
    folder = Path(folder)
    with open(folder / "projects.csv", newline="") as f:
        projects = {r["project"]: r for r in csv.DictReader(f)}
    files = {p.stem: p for p in (folder / "plans").glob("*.xlsx") if not p.name.startswith("~$")}
    if files.keys() != projects.keys():
        raise ValueError(f"plans and projects.csv do not match: {sorted(files.keys() ^ projects.keys())}")
    work = []
    for name, info in projects.items():
        items, info["start"], info["finish"] = read_plan(files[name], name, info, team)
        work += items
    return work, projects
