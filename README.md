# Resource allocation agent

Reads the project plans for a whole portfolio, shows how loaded each person is every week, suggests who could take what, and says plainly what cannot be fixed by moving work around.

I ran delivery for a small implementation team with 30+ projects running at any time and another 70 at different stages of the pipeline. The team was always overloaded, and most of my job was protecting it: moving what could move, and showing leadership what had to wait. At work I built an agent that gave us a daily allocation view. This is a new version written from scratch, and the suggested moves and the approval step are new.

**All data here is invented**, including people, products, customers, hours and dates.

## What you get

`allocation.xlsx`, with four sheets:

| Sheet | What it answers |
|---|---|
| Allocation | How loaded is each person, week by week, now and if every suggestion is approved? |
| Suggested moves | Who could take which task, or which project could start later, and what does it cost? |
| What has to give | What is still over capacity after that, and how many extra people would it take? |
| Detail | Which tasks make up each person's week? |

On the sample data, 34 projects are running and the team is 211 hours over capacity across six weeks. The rule-based mode finds 13 suggestions, which bring that down to 149. The rest needs a leadership decision, so the report says so instead of hiding it.

### What Claude adds

I ran the same data with Claude on 25 December 2026. The run cost $0.17.

| | Rule-based | Claude |
|---|---|---|
| Suggestions | 12 moves, 1 delay | 7 moves |
| Overload left | 149 hours | 158 hours |

Claude left 9 more hours of overload in exchange for five fewer handovers and no customer delay. It skipped moves that saved very little, such as handing over 13 hours of work to remove 0.3 hours of overload. This is one run, not a benchmark, and its picks can vary.

## How it works

1. **Code reads the plans** and spreads each task's hours over its working days.
2. **Code lists the valid options.** A move must follow the cover rules, reduce overload, and never push the receiver over capacity. Projects that have started or have a fixed date cannot be delayed.
3. **Claude chooses among those options** and explains the reason and tradeoff of each. It returns option ids, so it cannot invent a move, and code re-checks every pick. The hours and percentages in the report's columns come from code.
4. **A project manager approves or rejects each one** in the workbook. Nothing changes until then.

## Setup

```bash
pip install -r requirements.txt
ant auth login   # or set ANTHROPIC_API_KEY, ant CLI: https://platform.claude.com/docs/en/cli-sdks-libraries/cli/quickstart
```

## Run it

```bash
python -m allocator report --as-of 2027-01-04            # Claude chooses
python -m allocator report --as-of 2027-01-04 --no-ai    # choose by hours removed, no API call
```

Set the Decision column on **Suggested moves** to Approve or Reject, save, then:

```bash
python -m allocator approve --as-of 2027-01-04
```

The next report includes the approved changes. They are kept in `approved.json` in the data folder; delete it to start over.

With Claude, the names of people, projects and tasks and the load figures are sent to the Claude API. Use `--no-ai` if your plans cannot leave your machine.

## Use your own plans

Put one `.xlsx` per project in `<folder>/plans/`, list them in `<folder>/projects.csv`, edit `team.yaml`, and pass `--data <folder>`. Plans need the columns in the samples. Hours are read from text such as `Nina - 4 hrs over 5 days`, `Tara - 1 hr per day over 2 wks` or `Nina - 1 hr per application`. Hours it cannot read stop the run with the file and row, so nothing is silently counted as zero.

## Limits

- Holidays and time off are not included.
- Moving a task is treated as free. The handover cost appears only in the written tradeoff.
- A delay moves work into later weeks. It does not remove it.
- Plan hours are estimates, so read 200% as "far too much", not as a measurement.

## Tests

```bash
python -m pytest
```
