"""Generate a fictional portfolio of implementation plans (one .xlsx per project).

Everything here is invented: people, products, customers, hours and dates.
Run:  python sample_data/generate.py
"""
import csv
import random
import shutil
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font

HERE = Path(__file__).parent
AS_OF = date(2027, 1, 4)
HEADERS = ["Task Name", "Work", "Duration", "Start", "Finish", "Resource Names", "Team Support"]

# (milestone, task, start day, length in days, owner, {person: support hours})
# Days are working days from contract signature, before the project's pace is applied.
ONBOARDING = [
    ("Discovery", "Contract signed", 0, 1, "Sales", {}),
    ("Discovery", "Kick-off and scoping", 2, 1, "Tara:5", {}),
    ("Onboarding", "Send applications to customer", 3, 1, "Nina:5", {}),
    ("Onboarding", "Customer completes card applications", 3, 6, "Customer", {"Nina": 4}),
    ("Onboarding", "Customer completes bank transfer applications", 3, 6, "Customer", {"Nina": 3}),
    ("Onboarding", "Customer completes user access forms", 3, 5, "Customer", {"Nina": 2}),
    ("Onboarding", "Customer completes terminal applications", 3, 6, "Customer", {"Omar": 4}),
    ("Underwriting", "Card underwriting", 9, 18, "Processor", "per_application"),
    ("Underwriting", "Bank transfer underwriting", 9, 18, "Processor", "per_application"),
    ("Underwriting", "Set up processor portal access", 27, 1, "Nina:7", {}),
    ("Underwriting", "Processor portal training", 28, 1, "Customer", {"Tara": 2}),
    ("Underwriting", "Order terminals", 27, 1, "Omar:7", {}),
    ("Configuration", "Configure payments product", 27, 2, "Omar:9", {}),
]

TEMPLATES = {
    "Atlas": ONBOARDING + [
        ("Configuration", "Configure payment methods in ERP", 29, 6, "ERP Team", {"Omar": 5}),
        ("Tokens", "Extract token files from previous vendor", 42, 18, "ERP Team, Customer", {"Tara": 18}),
        ("Tokens", "Deliver token files to payments team", 60, 5, "ERP Team, Customer", {"Tara": 9}),
        ("Tokens", "Import tokens to new gateway", 65, 3, "Lena:22", {}),
        ("Tokens", "Send new tokens to ERP team", 68, 1, "Lena:8", {}),
        ("Tokens", "Import tokens to ERP", 69, 9, "ERP Team", {}),
        ("Terminals", "Ship terminals", 28, 48, "Vendor", {"Omar": 9}),
        ("Terminals", "Set up terminals", 76, 5, "ERP Team", {"Omar": 11}),
        ("Validation", "Add test accounts", 78, 1, "Customer", {"Tara": 2}),
        ("Validation", "User acceptance testing", 81, 10, "Customer, ERP Team", {"Tara": 11}),
        ("Validation", "Acceptance sign-off", 91, 2, "Customer", {"Tara": 2}),
        ("Go-live", "Go-live", 93, 2, "ERP Team, Customer", {"Tara": 2, "Omar": 2, "Lena": 1, "Nina": 1}),
    ],
    "Beacon": ONBOARDING + [
        ("Configuration", "Raise setup request", 1, 1, "Tara:2", {}),
        ("Configuration", "Upgrade ERP (test)", 1, 19, "ERP Team", {"Tara": 4}),
        ("Configuration", "Test ERP upgrade", 20, 14, "Customer", {"Tara": 5}),
        ("Configuration", "Set up ERP modules (test)", 34, 4, "ERP Team", {"Tara": 4}),
        ("Tokens", "List accounts needing tokens", 55, 5, "ERP Team", {"Lena": 6}),
        ("Tokens", "Extract token files from old gateway", 60, 14, "Vendor", {"Lena": 13}),
        ("Tokens", "Deliver token files to payments team", 74, 1, "Vendor", {"Lena": 1}),
        ("Tokens", "Import tokens to new gateway", 75, 3, "Lena:25", {}),
        ("Tokens", "Send new tokens to ERP team", 78, 1, "Lena:7", {}),
        ("Tokens", "Import tokens to ERP", 79, 4, "ERP Team", {"Lena": 7}),
        ("Terminals", "Ship terminals", 28, 48, "Vendor", {"Omar": 11}),
        ("Terminals", "Set up terminals", 76, 4, "Payments Ops", {"Omar": 10}),
        ("Validation", "Add test accounts", 80, 1, "Customer", {"Tara": 2}),
        ("Validation", "User acceptance testing", 83, 11, "Customer, ERP Team", {"Tara": 19, "Omar": 4, "Nina": 4}),
        ("Validation", "Acceptance sign-off", 94, 2, "Customer", {"Tara": 4}),
        ("Go-live", "Upgrade ERP (production)", 96, 9, "ERP Team", {"Tara": 4}),
        ("Go-live", "Go-live", 105, 1, "ERP Team, Customer", {"Tara": 2, "Omar": 2, "Lena": 1, "Nina": 1}),
        ("Sustainment", "Two-week sustainment", 106, 10, "", {"Tara": 9, "Omar": 2, "Lena": 2, "Nina": 2}),
        ("Sustainment", "Hand over to support", 116, 1, "Tara:7", {}),
    ],
    "Cedar": ONBOARDING + [
        ("Configuration", "Raise setup request", 1, 1, "Tara:2", {}),
        ("Configuration", "Upgrade ERP", 1, 19, "ERP Team", {"Tara": 5}),
        ("Tokens", "Customer grants server access", 24, 5, "Customer", {"Tara": 1}),
        ("Tokens", "Identify existing tokens", 29, 9, "ERP Team", {"Tara": 1}),
        ("Tokens", "Repair incomplete token records", 38, 14, "ERP Team", {"Tara": 1}),
        ("Terminals", "Ship terminals", 28, 48, "Vendor", {"Omar": 10}),
        ("Terminals", "Set up terminals", 76, 4, "Payments Ops", {"Omar": 9}),
        ("Validation", "User acceptance testing", 80, 10, "Customer, ERP Team", {"Tara": 18, "Omar": 4, "Nina": 4}),
        ("Validation", "Acceptance sign-off", 90, 2, "Customer", {"Tara": 4}),
        ("Go-live", "Production setup", 84, 5, "ERP Team", {"Tara": 4}),
        ("Go-live", "Run token utility", 89, 5, "ERP Team", {"Tara": 2}),
        ("Go-live", "Go-live", 94, 1, "ERP Team, Customer", {"Tara": 2, "Omar": 2, "Lena": 1, "Nina": 1}),
        ("Sustainment", "Two-week sustainment", 95, 10, "", {"Tara": 10, "Omar": 2, "Lena": 2, "Nina": 2}),
        ("Sustainment", "Hand over to support", 105, 1, "Tara:7", {}),
    ],
}

def add_workdays(day, n):
    while n > 0:
        day += timedelta(days=1)
        if day.weekday() < 5:
            n -= 1
    return day


def write_plan(path, erp, start, pace):
    wb = Workbook()
    ws = wb.active
    ws.title = "Plan"
    ws.append(HEADERS)
    for c in ws[1]:
        c.font = Font(bold=True)
    milestone, finish = None, start
    for ms, task, offset, length, owner, support in sorted(TEMPLATES[erp], key=lambda t: t[2]):
        if ms != milestone:
            ws.append([ms])
            milestone = ms
        days = max(1, round(length * pace))
        s = add_workdays(start, round(offset * pace))
        f = add_workdays(s, days - 1)
        finish = max(finish, f)
        name, _, hrs = owner.partition(":")
        if support == "per_application":
            text = "Nina - 1 hr per application, Lena - 0.5 hrs per application"
        else:
            text = ", ".join(f"{p} - {h} hrs over {days} days" for p, h in support.items())
        ws.append(["   " + task, f"{hrs or days * 8} hrs", f"{days} days",
                   s.strftime("%a %y-%m-%d"), f.strftime("%a %y-%m-%d"), name, text])
    for col, width in zip("ABCDEFG", (48, 10, 10, 14, 14, 24, 60)):
        ws.column_dimensions[col].width = width
    return wb, finish


def main(seed=19):  # keeps at least 30 projects running in every week shown
    rng = random.Random(seed)
    plans = HERE / "plans"
    shutil.rmtree(plans, ignore_errors=True)
    plans.mkdir()
    rows, day, last = [], AS_OF - timedelta(weeks=64), AS_OF + timedelta(weeks=14)
    big_one_used = False
    while day < last:
        # Most starts are staggered; about one in six could not be, and two or three land together.
        together = rng.choice([2, 3]) if rng.random() < 1 / 6 else 1
        for _ in range(together):
            erp = rng.choice(list(TEMPLATES))
            pace = rng.uniform(1.2, 2.1)  # customers and ERP teams rarely move at plan speed
            wb, finish = write_plan(None, erp, day, pace)
            size = rng.random()
            card, bank = (rng.randint(1, 3), rng.randint(1, 3)) if size < 0.8 else (rng.randint(4, 10), rng.randint(4, 10))
            if not big_one_used and AS_OF - timedelta(weeks=5) <= day <= AS_OF + timedelta(weeks=1):
                card = bank = 35
                big_one_used = True
            if finish < AS_OF:
                continue
            name = f"Customer {len(rows) + 1:02d}"
            wb.save(plans / f"{name}.xlsx")
            rows.append([name, erp, card, bank, "yes" if together > 1 or rng.random() < 0.3 else "no"])
        day = add_workdays(day, rng.randint(4, 10))
    with open(HERE / "projects.csv", "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["project", "erp", "card_applications", "bank_applications", "date_fixed"])
        w.writerows(sorted(rows))
    print(f"{len(rows)} plans written to {plans}")


if __name__ == "__main__":
    main()
