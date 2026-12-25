"""Commands:  python -m allocator report | approve"""
import argparse
import json
import sys
from datetime import date
from pathlib import Path

import yaml

from . import advisor, report
from .moves import (Delay, Move, accept, apply_delay, apply_move, candidate_delays, candidate_moves,
                    choose_by_rule, overload, window)
from .plans import read_portfolio

RULE_NOTE = ("Moving work around cannot close this gap. Leadership needs to choose which projects wait, "
             "or add people to the roles below.")


def load_approved(path):
    if not path.exists():
        return []
    items = json.loads(path.read_text())
    return [Move(i["project"], i["task"], i["giver"], i["receiver"], date.fromisoformat(i["from_week"]))
            if i["kind"] == "move" else Delay(i["project"], i["weeks"], None) for i in items]


def save_approved(path, picks):
    path.write_text(json.dumps([
        {"kind": "move", "project": p.project, "task": p.task, "giver": p.giver, "receiver": p.receiver,
         "from_week": p.from_week.isoformat()} if p.kind == "move"
        else {"kind": "delay", "project": p.project, "weeks": p.weeks} for p in picks], indent=1))


def current_work(data, team, approved):
    """The plans, with every change a PM has already approved applied on top."""
    work, projects = read_portfolio(data, team)
    for p in approved:
        if p.kind == "move":
            work = apply_move(work, p)
        else:
            work = apply_delay(work, p)
            for key in ("start", "finish"):
                projects[p.project][key] += report.WEEK * p.weeks
    return work, projects


def main(argv=None):
    ap = argparse.ArgumentParser(prog="allocator", description="Weekly team allocation across project plans.")
    ap.add_argument("command", choices=["report", "approve"])
    ap.add_argument("--data", type=Path, default=Path("sample_data"), help="folder with plans/ and projects.csv")
    ap.add_argument("--team", type=Path, default=Path("team.yaml"))
    ap.add_argument("--as-of", type=date.fromisoformat, default=None, help="YYYY-MM-DD (default: today)")
    ap.add_argument("--out", type=Path, default=Path("allocation.xlsx"))
    ap.add_argument("--no-ai", action="store_true", help="choose moves by hours removed, without calling Claude")
    args = ap.parse_args(argv)

    team = yaml.safe_load(args.team.read_text())
    weeks = window(args.as_of or date.today(), team["planning"]["weeks_shown"])
    near = weeks[:team["planning"]["weeks_to_rebalance"]]
    store = args.data / "approved.json"
    approved = load_approved(store)
    work, projects = current_work(args.data, team, approved)

    if args.command == "approve":
        picks, rejected, blank = report.read_decisions(args.out)
        _, done, dropped = accept(work, team, projects, picks, near)
        save_approved(store, approved + done)
        print(f"Approved {len(done)}, rejected {rejected}, undecided {blank}.")
        for p in dropped:
            print(f"Not applied, no longer valid: {p.project}, {getattr(p, 'task', 'delay')}")
        print("Run the report again to see the updated allocation.")
        return 0

    if args.no_ai:
        after, picks = choose_by_rule(work, team, projects, near)
        note, chosen_by = RULE_NOTE, "rule (most overloaded hours removed)"
    else:
        moves, delays = candidate_moves(work, team, near), candidate_delays(work, team, projects, near)
        options, prompt = advisor.build_request(work, team, projects, moves, delays, near)
        if options:
            wanted, note = advisor.picks_from(advisor.ask_claude(prompt), options)
            after, picks, dropped = accept(work, team, projects, wanted, near)
            if dropped:
                print(f"{len(dropped)} of Claude's picks were dropped: they no longer fit after earlier picks.")
        else:
            after, picks, note = work, [], RULE_NOTE
        chosen_by = f"Claude ({advisor.MODEL})" if moves or delays else "no valid options"

    report.write(args.out, work, after, team, projects, picks, note, chosen_by, args.as_of, weeks)
    old, new = sum(overload(work, team, near).values()), sum(overload(after, team, near).values())
    print(f"{args.out}: {len(picks)} suggestions. Overload over {len(near)} weeks: {old:.0f} hrs now, {new:.0f} hrs if all are approved.")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except (advisor.AdvisorError, ValueError, FileNotFoundError) as e:
        sys.exit(f"Error: {e}")
