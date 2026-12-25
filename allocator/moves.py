"""Weekly load, and the moves that would genuinely reduce overload.

All arithmetic and every rule lives here. Nothing in this file calls an AI model.
"""
from collections import defaultdict
from copy import deepcopy
from dataclasses import dataclass, field
from datetime import timedelta

from .plans import Assignment, WEEK, monday

EPS = 1e-6


def capacity(team):
    return {p["name"]: p.get("cover_hours", team["hours_per_week"]) for p in team["people"]}


def load(work):
    table = defaultdict(lambda: defaultdict(float))
    for a in work:
        for week, hours in a.weeks.items():
            table[a.person][week] += hours
    return table


def window(as_of, count):
    return [monday(as_of) + WEEK * i for i in range(count)]


def overload(work, team, weeks):
    """Hours above capacity, per person, across the given weeks."""
    cap, table = capacity(team), load(work)
    return {n: sum(max(0.0, table[n][w] - cap[n]) for w in weeks) for n in cap}


@dataclass
class Move:
    project: str
    task: str
    giver: str
    receiver: str
    from_week: object
    hours: float = 0
    relief: float = 0            # overloaded hours removed inside the planning window
    receiver_peak: float = 0     # receiver's busiest week afterwards, as a share of capacity
    kind: str = "move"
    reason: str = ""
    tradeoff: str = ""


@dataclass
class Delay:
    project: str
    weeks: int
    new_start: object
    relief: float = 0
    by_person: dict = field(default_factory=dict)
    kind: str = "delay"
    reason: str = ""
    tradeoff: str = ""


def can_cover(team, giver, receiver, task):
    for rule in team["cover"].get(giver, []):
        if rule["by"] == receiver:
            return "only" not in rule or any(w.lower() in task.lower() for w in rule["only"])
    return False


def apply_move(work, m):
    """Hand the part of a task from `from_week` onward to the receiver."""
    out, moved = [], defaultdict(float)
    for a in work:
        if (a.project, a.task, a.person) == (m.project, m.task, m.giver):
            keep = {w: h for w, h in a.weeks.items() if w < m.from_week}
            for w, h in a.weeks.items():
                if w >= m.from_week:
                    moved[w] += h
            if keep:
                out.append(Assignment(a.project, a.task, a.person, keep))
        else:
            out.append(a)
    if not moved:
        raise ValueError(f"{m.giver} has no work left on '{m.task}' for {m.project}")
    out.append(Assignment(m.project, m.task, m.receiver, dict(moved)))
    return out


def apply_delay(work, d):
    out = deepcopy(work)
    for a in out:
        if a.project == d.project:
            a.weeks = {w + WEEK * d.weeks: h for w, h in a.weeks.items()}
    return out


def check_move(work, team, m, weeks, table=None):
    """Fill in the numbers for a move, or return None if it breaks a rule."""
    if not can_cover(team, m.giver, m.receiver, m.task):
        return None
    moved = defaultdict(float)
    for a in work:
        if (a.project, a.task, a.person) == (m.project, m.task, m.giver):
            for w, h in a.weeks.items():
                if w >= m.from_week:
                    moved[w] += h
    if not moved:
        return None
    cap, table = capacity(team), table or load(work)
    giver, receiver = table[m.giver], table[m.receiver]
    if any(receiver[w] + h > cap[m.receiver] + EPS for w, h in moved.items()):
        return None  # never fix one person's overload by creating another
    over = lambda hours, name: max(0.0, hours - cap[name])
    m.hours = sum(moved.values())
    m.relief = sum(over(giver[w], m.giver) - over(giver[w] - moved[w], m.giver) for w in weeks if w in moved)
    m.receiver_peak = max(receiver[w] + h for w, h in moved.items()) / cap[m.receiver]
    if m.relief <= EPS or m.hours + EPS < team["planning"]["min_move_hours"]:
        return None
    return m


def candidate_moves(work, team, weeks):
    cap, table, out = capacity(team), load(work), []
    seen = set()
    for a in work:
        hot = [w for w in a.weeks if w in weeks and table[a.person][w] > cap[a.person] + EPS]
        if not hot or (a.project, a.task, a.person) in seen:
            continue
        seen.add((a.project, a.task, a.person))
        for rule in team["cover"].get(a.person, []):
            m = check_move(work, team, Move(a.project, a.task, a.person, rule["by"], weeks[0]), weeks, table)
            if m:
                out.append(m)
                break  # cover order is a preference: take the first person who fits
    return sorted(out, key=lambda m: (-m.relief, m.project, m.task))


def check_delay(work, team, projects, d, weeks):
    info = projects.get(d.project)
    if not info or info["date_fixed"] == "yes" or monday(info["start"]) < weeks[0]:
        return None  # fixed or already started
    if d.weeks not in team["planning"]["delay_options_weeks"]:
        return None
    before = overload(work, team, weeks)
    after = overload(apply_delay(work, d), team, weeks)
    d.by_person = {n: before[n] - after[n] for n in before if abs(before[n] - after[n]) > 0.05}
    d.relief = sum(before.values()) - sum(after.values())
    d.new_start = info["start"] + timedelta(weeks=d.weeks)
    return d if d.relief > EPS else None


def candidate_delays(work, team, projects, weeks):
    out = []
    for name in projects:
        for n in team["planning"]["delay_options_weeks"]:
            d = check_delay(work, team, projects, Delay(name, n, None), weeks)
            if d:
                out.append(d)
    return sorted(out, key=lambda d: (-d.relief, d.project))


def accept(work, team, projects, picks, weeks):
    """Apply picks in order, re-checking each one against the work as it then stands."""
    done, dropped, delayed = [], [], set()
    limits = {"move": team["planning"]["max_moves"], "delay": team["planning"]["max_delays"]}
    for p in picks:
        if limits[p.kind] <= 0 or (p.kind == "delay" and p.project in delayed):
            dropped.append(p)
            continue
        if p.kind == "move":
            ok = check_move(work, team, p, weeks)
            work = apply_move(work, p) if ok else work
        else:
            ok = check_delay(work, team, projects, p, weeks)
            if ok:
                work = apply_delay(work, p)
                delayed.add(p.project)
        (done if ok else dropped).append(p)
        limits[p.kind] -= bool(ok)
    return work, done, dropped


def choose_by_rule(work, team, projects, weeks):
    """No-AI choice: best relief first, recalculating after every pick."""
    done = []
    for finder, limit in ((lambda w: candidate_moves(w, team, weeks), team["planning"]["max_moves"]),
                          (lambda w: candidate_delays(w, team, projects, weeks), team["planning"]["max_delays"])):
        for _ in range(limit):
            taken = {d.project for d in done if d.kind == "delay"}
            options = [c for c in finder(work) if c.kind == "move" or c.project not in taken]
            if not options:
                break
            best = options[0]
            best.reason = f"Removes {best.relief:.1f} overloaded hours, the most of any option left."
            best.tradeoff = ("Someone new picks up the task and needs a handover." if best.kind == "move"
                             else f"Customer starts {best.weeks} weeks later and the work moves to later weeks.")
            work = apply_move(work, best) if best.kind == "move" else apply_delay(work, best)
            done.append(best)
    return work, done
