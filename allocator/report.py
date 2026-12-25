"""Write the allocation workbook, and read the PM's decisions back from it."""
from collections import defaultdict
from datetime import date, datetime

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .moves import Delay, Move, capacity, load, overload
from .plans import WEEK, monday

HEAD, HEAD_FONT = PatternFill("solid", fgColor="1F2A44"), Font(bold=True, color="FFFFFF")
WRAP = Alignment(wrap_text=True, vertical="top")
# (at least this share of capacity, fill, font colour)
BANDS = [(1.5, "B3261E", "FFFFFF"), (1.0001, "F4B6B0", "000000"), (0.8, "FBE8B0", "000000"),
         (0.0001, "D5EBD8", "000000"), (0, "FFFFFF", "9AA0A6")]
MOVES_SHEET = "Suggested moves"
MOVE_HEADERS = ["Decision", "Type", "Project", "Task", "From", "To", "From week", "Delay (weeks)",
                "Hours moved", "Overload removed (hrs)", "Receiver's peak load", "Reason", "Tradeoff"]


def header(ws, row, values):
    for i, v in enumerate(values, 1):
        c = ws.cell(row, i, v)
        c.fill, c.font, c.alignment = HEAD, HEAD_FONT, Alignment(wrap_text=True, vertical="center")


def widths(ws, sizes):
    for i, s in enumerate(sizes, 1):
        ws.column_dimensions[get_column_letter(i)].width = s


def heat(cell, share):
    cell.value, cell.number_format = share, "0%"
    cell.alignment = Alignment(horizontal="center")
    _, fill, font = next(b for b in BANDS if share >= b[0])
    cell.fill, cell.font = PatternFill("solid", fgColor=fill), Font(color=font)


def load_table(ws, row, title, work, team, weeks):
    ws.cell(row, 1, title).font = Font(bold=True, size=12)
    header(ws, row + 1, ["Person", "Role"] + [w.strftime("%d %b") for w in weeks])
    cap, table = capacity(team), load(work)
    for i, p in enumerate(team["people"], row + 2):
        ws.cell(i, 1, p["name"])
        ws.cell(i, 2, p["role"] + (f", backup, {p['cover_hours']} hrs/week" if "cover_hours" in p else ""))
        for j, w in enumerate(weeks, 3):
            heat(ws.cell(i, j), table[p["name"]][w] / cap[p["name"]])
    return row + 3 + len(team["people"])


def write(path, before, after, team, projects, picks, note, chosen_by, as_of, weeks):
    wb = Workbook()
    near = weeks[:team["planning"]["weeks_to_rebalance"]]
    active = [sum(monday(p["start"]) <= w <= p["finish"] for p in projects.values()) for w in weeks]
    old, new, cap = overload(before, team, near), overload(after, team, near), capacity(team)

    ws = wb.active
    ws.title = "Allocation"
    ws["A1"] = f"Team allocation, week of {weeks[0]:%d %B %Y}"
    ws["A1"].font = Font(bold=True, size=16)
    ws["A2"] = (f"{active[0]} projects are running. Over the next {len(near)} weeks the team is "
                f"{sum(old.values()):.0f} hours over capacity. The suggestions remove "
                f"{sum(old.values()) - sum(new.values()):.0f}; {sum(new.values()):.0f} remain.")
    row = load_table(ws, 4, "Current plan (share of weekly capacity)", before, team, weeks)
    ws.cell(row - 1, 1, "Active projects")
    for j, n in enumerate(active, 3):
        ws.cell(row - 1, j, n).alignment = Alignment(horizontal="center")
    load_table(ws, row + 1, "If every suggestion is approved", after, team, weeks)
    widths(ws, [16, 42] + [9] * len(weeks))
    ws.freeze_panes = "C4"

    ws = wb.create_sheet(MOVES_SHEET)
    ws["A1"] = "Set Decision to Approve or Reject, save, then run: python -m allocator approve"
    ws["A1"].font = Font(bold=True)
    ws["A2"] = f"Chosen by: {chosen_by}. Every option was checked by code against capacity and cover rules."
    header(ws, 4, MOVE_HEADERS)
    for i, p in enumerate(picks, 5):
        if p.kind == "move":
            values = [None, "Move", p.project, p.task, p.giver, p.receiver, p.from_week, None,
                      round(p.hours, 1), round(p.relief, 1), p.receiver_peak, p.reason, p.tradeoff]
        else:
            values = [None, "Delay", p.project, "Whole project", None, None, None, p.weeks,
                      None, round(p.relief, 1), None, p.reason, p.tradeoff]
        for j, v in enumerate(values, 1):
            c = ws.cell(i, j, v)
            c.alignment = WRAP
        ws.cell(i, 7).number_format, ws.cell(i, 11).number_format = "dd mmm yyyy", "0%"
        ws.cell(i, 1).fill = PatternFill("solid", fgColor="FFF7D6")
    if picks:
        dv = DataValidation(type="list", formula1='"Approve,Reject"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"A5:A{4 + len(picks)}")
    widths(ws, [12, 9, 24, 38, 9, 9, 13, 9, 9, 12, 12, 48, 48])
    ws.freeze_panes = "A5"

    ws = wb.create_sheet("What has to give")
    ws["A1"] = "Work that cannot be covered, even if every suggestion is approved"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"], ws["A2"].alignment = note, WRAP
    ws.merge_cells("A2:E2")
    ws.row_dimensions[2].height = 64
    header(ws, 4, ["Person", "Role", f"Hours over capacity, next {len(near)} weeks",
                   "Extra full-time people needed", "Largest projects in those weeks (hours)"])
    r = 5
    for p in team["people"]:
        n = p["name"]
        if new[n] < 0.5:
            continue
        by_project = defaultdict(float)
        for a in after:
            if a.person == n:
                by_project[a.project] += sum(a.weeks.get(w, 0) for w in near)
        top = sorted(by_project.items(), key=lambda x: -x[1])[:3]
        for j, v in enumerate([n, p["role"], round(new[n]), round(new[n] / (team["hours_per_week"] * len(near)), 1),
                               ", ".join(f"{k} ({v:.0f})" for k, v in top)], 1):
            ws.cell(r, j, v).alignment = WRAP
        r += 1
    widths(ws, [14, 26, 22, 22, 70])

    ws = wb.create_sheet("Detail")
    header(ws, 1, ["Person", "Project", "Task"] + [w.strftime("%d %b") for w in weeks])
    r = 2
    for a in sorted(before, key=lambda a: (a.person, a.project, min(a.weeks))):
        if any(a.weeks.get(w) for w in weeks):
            for j, v in enumerate([a.person, a.project, a.task] + [round(a.weeks[w], 1) if a.weeks.get(w) else None for w in weeks], 1):
                ws.cell(r, j, v)
            r += 1
    ws.auto_filter.ref = f"A1:{get_column_letter(3 + len(weeks))}{r - 1}"
    ws.freeze_panes = "D2"
    widths(ws, [10, 24, 44] + [8] * len(weeks))
    wb.save(path)


def read_decisions(path):
    """Return the approved picks, plus how many were rejected or left blank."""
    ws = load_workbook(path, data_only=True)[MOVES_SHEET]
    approved, rejected, blank = [], 0, 0
    for row in ws.iter_rows(min_row=5, values_only=True):
        r = dict(zip(MOVE_HEADERS, row))
        if not r["Project"]:
            continue
        decision = str(r["Decision"] or "").strip().lower()
        if decision == "approve":
            if r["Type"] == "Move":
                week = r["From week"]
                week = week.date() if isinstance(week, datetime) else week
                approved.append(Move(r["Project"], r["Task"], r["From"], r["To"], week))
            else:
                approved.append(Delay(r["Project"], int(r["Delay (weeks)"]), None))
        elif decision == "reject":
            rejected += 1
        elif not decision:
            blank += 1
        else:
            raise ValueError(f"Decision must be Approve or Reject, not {r['Decision']!r}")
    return approved, rejected, blank
