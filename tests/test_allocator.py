import json
import shutil
from datetime import date
from pathlib import Path
from types import SimpleNamespace

import pytest
import yaml
from openpyxl import load_workbook

from allocator import advisor, report
from allocator.__main__ import main
from allocator.moves import (Move, accept, apply_move, can_cover, candidate_delays, candidate_moves,
                             capacity, choose_by_rule, load, overload, window)
from allocator.plans import Assignment, by_week, parse_people, read_portfolio, workdays

ROOT = Path(__file__).parent.parent
AS_OF = date(2027, 1, 4)
W = window(AS_OF, 6)


@pytest.fixture(scope="module")
def team():
    return yaml.safe_load((ROOT / "team.yaml").read_text())


@pytest.fixture(scope="module")
def portfolio(team):
    return read_portfolio(ROOT / "sample_data", team)


NAMES = ["Nina", "Omar", "Lena", "Tara"]


@pytest.mark.parametrize("text, expected", [
    ("Nina - 4 hrs over 5 days", {"Nina": 4}),
    ("Tara - 1 hr per day over 2 wks", {"Tara": 10}),
    ("Lena - 2 hrs per day over 3 days, Omar - 0.5 hrs", {"Lena": 6, "Omar": 0.5}),
    ("Tara - 1 hr per day for 2 wks, Omar - 2 hrs over 2 wks", {"Tara": 10, "Omar": 2}),
    ("Nina - 1 hrs per application, Lena - 0.5 hrs per application (some have 9, or more)", {"Nina": 3, "Lena": 1.5}),
    ("Customer, ERP Team", {}),
    (None, {}),
])
def test_reads_hours_from_plan_text(text, expected):
    assert parse_people(text, NAMES, applications=3) == expected


def test_owner_without_hours_uses_task_work():
    assert parse_people("Lena", NAMES, default_hours=24) == {"Lena": 24}


def test_unreadable_hours_raise_instead_of_counting_zero():
    with pytest.raises(ValueError):
        parse_people("Nina - lots of time", NAMES)
    with pytest.raises(ValueError):
        parse_people("Nina - 1 hr per application", NAMES)


def test_hours_split_across_weeks_by_working_day():
    weeks = by_week(workdays(date(2027, 1, 7), date(2027, 1, 12)), 8)  # Thu, Fri, Mon, Tue
    assert weeks == {date(2027, 1, 4): 4, date(2027, 1, 11): 4}


def test_portfolio_never_has_fewer_than_30_active_projects(portfolio):
    _, projects = portfolio
    for w in window(AS_OF, 12):
        assert sum(p["start"] <= w and p["finish"] >= w for p in projects.values()) >= 30


def test_cover_rules(team):
    assert can_cover(team, "Lena", "Sam", "Import tokens to new gateway")
    assert not can_cover(team, "Lena", "Sam", "Card underwriting")
    assert not can_cover(team, "Nina", "Tara", "Send applications to customer")


def test_moving_work_keeps_total_hours_and_past_weeks():
    work = [Assignment("P", "T", "Nina", {W[0]: 5, W[1]: 7})]
    after = apply_move(work, Move("P", "T", "Nina", "Omar", W[1]))
    table = load(after)
    assert table["Nina"] == {W[0]: 5} and table["Omar"] == {W[1]: 7}


def test_move_that_overloads_the_receiver_is_rejected(team):
    work = [Assignment("P", "T", "Nina", {W[0]: 50}), Assignment("Q", "U", "Omar", {W[0]: 1})]
    _, done, dropped = accept(work, team, {}, [Move("P", "T", "Nina", "Omar", W[0])], W)
    assert not done and len(dropped) == 1


def test_suggestions_never_add_overload_for_a_receiver(team, portfolio):
    work, projects = portfolio
    after, picks = choose_by_rule(work, team, projects, W)
    assert picks
    moves = [p for p in picks if p.kind == "move"]
    moved = work
    for m in moves:
        moved = apply_move(moved, m)
    before_load, moved_load, cap = load(work), load(moved), capacity(team)
    for n in {m.receiver for m in moves}:
        for w in moved_load[n]:
            assert moved_load[n][w] <= max(cap[n], before_load[n][w]) + 1e-6
    assert sum(overload(after, team, W).values()) < sum(overload(work, team, W).values())
    assert sum(sum(a.weeks.values()) for a in after) == pytest.approx(sum(sum(a.weeks.values()) for a in work))


def test_fixed_and_started_projects_are_never_delayed(team, portfolio):
    work, projects = portfolio
    delays = candidate_delays(work, team, projects, W)
    assert delays
    for d in delays:
        assert projects[d.project]["date_fixed"] == "no" and projects[d.project]["start"] >= AS_OF


# --- Claude's answer is treated as untrusted input ---------------------------

def fake_client(answer, stop_reason="end_turn"):
    calls = []

    def create(**kwargs):
        calls.append(kwargs)
        return SimpleNamespace(stop_reason=stop_reason, content=[
            SimpleNamespace(type="thinking"), SimpleNamespace(type="text", text=json.dumps(answer))])
    return SimpleNamespace(beta=SimpleNamespace(messages=SimpleNamespace(create=create))), calls


def test_unknown_and_repeated_ids_are_ignored(team, portfolio):
    work, projects = portfolio
    options, prompt = advisor.build_request(work, team, projects, candidate_moves(work, team, W), [], W)
    pick = {"id": "M1", "reason": "r", "tradeoff": "t"}
    client, calls = fake_client({"picks": [pick, pick, {**pick, "id": "M999"}], "leadership_note": "n"})
    picks, note = advisor.picks_from(advisor.ask_claude(prompt, client), options)
    assert len(picks) == 1 and picks[0].reason == "r" and note == "n"
    assert calls[0]["model"] == advisor.MODEL


def test_option_ids_in_explanations_become_names():
    options = {"M1": Move("P", "Task one", "Nina", "Omar", W[0]), "M2": Move("Q", "Task two", "Nina", "Omar", W[0])}
    answer = {"picks": [{"id": "M1", "reason": "Better than M2.", "tradeoff": "t"}], "leadership_note": "n"}
    picks, _ = advisor.picks_from(answer, options)
    assert picks[0].reason == "Better than 'Task two' for Q."


def test_incomplete_answer_is_an_error():
    client, _ = fake_client({}, stop_reason="refusal")
    with pytest.raises(advisor.AdvisorError):
        advisor.ask_claude("x", client)


# --- Report, approval, and the next run --------------------------------------

def test_only_approved_moves_change_the_next_report(tmp_path, team):
    data, out = tmp_path / "data", tmp_path / "a.xlsx"
    shutil.copytree(ROOT / "sample_data", data)
    common = ["--data", str(data), "--team", str(ROOT / "team.yaml"), "--out", str(out), "--as-of", "2027-01-04"]
    main(["report", "--no-ai", *common])
    wb = load_workbook(out)
    ws = wb[report.MOVES_SHEET]
    ws["A5"], ws["A6"] = "Approve", "Reject"
    moved = {h: ws.cell(5, i).value for i, h in enumerate(report.MOVE_HEADERS, 1)}
    wb.save(out)
    main(["approve", *common])
    saved = json.loads((data / "approved.json").read_text())
    assert [(s["project"], s["task"], s["receiver"]) for s in saved] == [(moved["Project"], moved["Task"], moved["To"])]
    main(["report", "--no-ai", *common])
    detail = load_workbook(out)["Detail"]
    owners = {r[0] for r in detail.iter_rows(min_row=2, values_only=True) if r[1:3] == (moved["Project"], moved["Task"])}
    assert owners == {moved["To"]}
