"""Write the 10 trial briefs, their data, and the facts each deck must state.

Facts are worked out here in plain Python, so they don't depend on Documer.

uv run python bench/trials/make.py OUTPUT_FOLDER
"""

# ruff: noqa: E501  (brief data reads better on one line)
import csv
import json
import random
import sys
from pathlib import Path

import openpyxl

RNG = random.Random(20261228)
MONTHS = [f"2026-{m:02d}" for m in range(1, 13)]
SAVE = "Save it as deck.pptx."


def write_csv(path: Path, rows: list[dict]) -> None:
    with path.open("w", encoding="utf-8", newline="") as file:
        out = csv.DictWriter(file, rows[0])
        out.writeheader()
        out.writerows(rows)


def write_xlsx(path: Path, sheets: dict[str, list[list]]) -> None:
    book = openpyxl.Workbook()
    book.remove(book.active)
    for name, rows in sheets.items():
        sheet = book.create_sheet(name)
        for row in rows:
            sheet.append(row)
    book.save(path)


def subscriptions(at: Path) -> tuple[str, dict]:
    rows, customers = [], 1840
    for month in MONTHS:
        new, lost = RNG.randint(95, 190), RNG.randint(40, 85)
        customers += new - lost
        rows.append({"month": month, "customers": customers, "new": new, "churned": lost,
                     "mrr_usd": customers * RNG.randint(142, 158)})  # fmt: skip
    write_csv(at / "subscriptions.csv", rows)
    facts = {
        "december MRR": rows[-1]["mrr_usd"],
        "MRR growth": rows[-1]["mrr_usd"] / rows[0]["mrr_usd"] - 1,
        "churned": sum(r["churned"] for r in rows),
    }
    return (
        "I need a short investor update, 5 or 6 slides, from subscriptions.csv. Show December "
        "MRR, how much MRR grew from January to December in percent, and how many customers "
        "churned over the year in total. Include the monthly MRR trend.", facts)  # fmt: skip


def clinic(at: Path) -> tuple[str, dict]:
    sites = ["Northgate", "Riverside", "Old Town", "Harbour", "Hillcrest"]
    rows = [[s, RNG.randint(4000, 11000), RNG.randint(18, 55), RNG.randint(12, 48)] for s in sites]
    head = [["Clinic waiting times 2025-2026"], ["Prepared by operations"], []]
    names = ["Clinic", "Visits", "Wait 2025 (min)", "Wait 2026 (min)"]
    write_xlsx(at / "clinics.xlsx", {"Summary": [*head, names, *rows], "Notes": [["Draft"]]})
    change = {r[0]: r[3] / r[2] - 1 for r in rows}
    best = min(change, key=change.get)
    return (
        "Make a deck for the hospital board from clinics.xlsx, about 4 slides. I want the total "
        "number of visits, a comparison of waiting times in 2025 and 2026 per clinic as a chart, "
        "a table with all clinics, and the clinic whose wait fell the most in percent, with "
        "that percentage.",
        {"total visits": sum(r[1] for r in rows), f"{best} change": change[best]},
    )


def stores(at: Path) -> tuple[str, dict]:
    towns = [a + b for a in ("North", "South", "East", "West", "New", "Lower", "Upper", "Great")
             for b in ("field", "bury", "ham", "ton", "ford")]  # fmt: skip
    rows = [{"store": t, "country": RNG.choice(["UK", "Ireland", "France"]),
             "sales_eur": RNG.randint(310_000, 2_900_000), "staff": RNG.randint(6, 40)}
            for t in towns]  # fmt: skip
    write_csv(at / "stores.csv", rows)
    ranked = sorted(rows, key=lambda r: -r["sales_eur"])
    total = sum(r["sales_eur"] for r in rows)
    uk = sum(r["sales_eur"] for r in rows if r["country"] == "UK")
    return (
        "stores.csv has the yearly sales of our 40 stores in euros. Build a deck for the regional "
        "managers: total sales, a ranking of the top 10 stores, what share of total sales those "
        "10 stores bring in, and sales by country, including the UK total. Dark look please.",
        {"total": total, "best store": ranked[0]["sales_eur"], "UK": uk,
         "top 10 share": sum(r["sales_eur"] for r in ranked[:10]) / total},
    )  # fmt: skip


def survey(at: Path) -> tuple[str, dict]:
    teams = ["Engineering", "Sales", "Support", "Finance", "Marketing", "People"]
    rows = []
    for team in teams:
        sent = RNG.randint(20, 160)
        answered = round(sent * RNG.uniform(0.55, 0.95))
        rows.append({"Team": team, "Invited": sent, "Answered": answered,
                     "Satisfied": f"{RNG.randint(48, 91)}%", "Last year": f"{RNG.randint(45, 88)}%"})  # fmt: skip
    write_csv(at / "survey.csv", rows)
    low = min(rows, key=lambda r: int(r["Satisfied"][:-1]))
    answered, sent = (sum(r[k] for r in rows) for k in ("Answered", "Invited"))
    return (
        "Turn survey.csv, our employee survey, into slides for the all-hands. Give the overall "
        "response rate, satisfaction by team this year against last year, and name the team with "
        "the lowest satisfaction and its score. End with three suggested next steps. Add speaker "
        "notes to every slide.",
        {"response rate": answered / sent, "lowest score": int(low["Satisfied"][:-1]) / 100},
    )


def budget(at: Path) -> tuple[str, dict]:
    items = ["Design", "Construction", "Equipment", "Permits", "IT", "Contingency"]
    rows = [[i, p := RNG.randint(80, 1900) * 1000, round(p * RNG.uniform(0.82, 1.24), -2)]
            for i in items]  # fmt: skip
    write_xlsx(at / "project.xlsx", {
        "Budget": [["Item", "Planned", "Actual"], *rows],
        "Milestones": [["Milestone", "Due", "Status"], ["Permits granted", "2026-03-15", "Done"],
                       ["Shell complete", "2026-08-30", "Done"], ["Handover", "2027-02-26", "At risk"]],
    })  # fmt: skip
    planned, actual = sum(r[1] for r in rows), sum(r[2] for r in rows)
    worst = max(rows, key=lambda r: r[2] - r[1])
    return (
        "Status deck for the steering committee from project.xlsx (two sheets, US dollars). Show "
        "planned against actual spend in total and by item, how far over or under budget we are "
        "in percent, which item is over by the most dollars and by how much, and the milestones. "
        "Keep it to 5 slides.",
        {"planned": planned, "actual": actual, "variance": actual / planned - 1,
         f"{worst[0]} over by": worst[2] - worst[1]},
    )  # fmt: skip


def energy(at: Path) -> tuple[str, dict]:
    rows = [{"month": m, "plant": p, "kwh": RNG.randint(*span)} for m in MONTHS for p, span in
            {"Leeds": (210_000, 290_000), "Porto": (150_000, 230_000), "Gdansk": (90_000, 200_000)}.items()]  # fmt: skip
    write_csv(at / "energy.csv", rows)
    total = sum(r["kwh"] for r in rows)
    leeds = sum(r["kwh"] for r in rows if r["plant"] == "Leeds")
    months = {m: sum(r["kwh"] for r in rows if r["month"] == m) for m in MONTHS}
    return (
        "One-page dashboard slide plus a cover from energy.csv. On the dashboard put total kWh "
        "for the year, Leeds' share of the total, the kWh of the month with the highest use "
        "across all plants, and a line chart with one line per plant.",
        {"total": total, "Leeds share": leeds / total, "peak month": max(months.values())},
    )


def tickets(at: Path) -> tuple[str, dict]:
    rows = []
    for number in range(1, 181):
        hours = "n/a" if number % 23 == 0 else ("" if number % 31 == 0 else RNG.randint(1, 96))
        rows.append({"ticket": 7000 + number, "category": RNG.choice(["Billing", "Login", "Bug", "Other"]),
                     "hours_to_close": hours})  # fmt: skip
    write_csv(at / "tickets.csv", rows)
    closed = [r["hours_to_close"] for r in rows if isinstance(r["hours_to_close"], int)]
    late = sum(h > 48 for h in closed)
    return (
        "Summarise tickets.csv for our support leads in 4 slides: how many tickets we got, the "
        "average hours to close (some tickets have no value, leave those out), how many took "
        "more than 48 hours, and tickets by category.",
        {"tickets": len(rows), "average hours": sum(closed) / len(closed), "late": late},
    )


def pipeline(at: Path) -> tuple[str, dict]:
    stages = ["Received", "Screened", "Interviewed", "Offered", "Hired"]
    count, rows = RNG.randint(1900, 2600), []
    for stage in stages:
        rows.append({"stage": stage, "people": count})
        count = round(count * RNG.uniform(0.28, 0.6))
    write_csv(at / "hiring.csv", rows)
    facts = {r["stage"]: r["people"] for r in rows}
    facts["overall"] = rows[-1]["people"] / rows[0]["people"]
    return (
        "Using hiring.csv, draw a proper funnel diagram of our hiring process on one slide: "
        "shapes that get narrower, each with its stage name and number of people, and between "
        "the stages the percentage that moved on. Not a bar chart. Put the overall "
        "received-to-hired percentage somewhere prominent.", facts)  # fmt: skip


def matrix(at: Path) -> tuple[str, dict]:
    ideas = [
        "Self-service portal",
        "New pricing",
        "Mobile app",
        "Partner API",
        "Loyalty plan",
        "Chat support",
    ]
    rows = [{"idea": i, "impact": RNG.randint(1, 10), "effort": RNG.randint(1, 10),
             "cost_usd": RNG.randint(20, 400) * 1000} for i in ideas]  # fmt: skip
    write_csv(at / "ideas.csv", rows)
    return (
        "From ideas.csv make a 3-slide deck. Slide 2 must be a drawn 2x2 matrix, effort across "
        "and impact up, with every idea placed as a labelled dot by its scores (both 1 to 10). "
        "Slide 3 is a table of the ideas with cost, most expensive first, and the total cost.",
        {"total cost": sum(r["cost_usd"] for r in rows), "top cost": max(r["cost_usd"] for r in rows)},
    )  # fmt: skip


def workshop(at: Path) -> tuple[str, dict]:
    return (
        "Make a deck of about 6 slides to open a 90-minute workshop for 24 new managers on "
        "giving feedback. Agenda: 15 minutes welcome, 30 minutes the feedback model (situation, "
        "behaviour, impact), 35 minutes practice in pairs, 10 minutes wrap-up. Include one slide "
        "comparing good and poor feedback. There is no data file.",
        {"length": 90, "managers": 24, "practice": 35},
    )


BRIEFS = (subscriptions, clinic, stores, survey, budget, energy, tickets, pipeline, matrix, workshop)  # fmt: skip


def main() -> None:
    folder = Path(sys.argv[1])
    facts = {}
    for number, make in enumerate(BRIEFS, 1):
        name = f"{number:02d}-{make.__name__}"
        at = folder / name
        at.mkdir(parents=True)
        brief, facts[name] = make(at)
        (at / "brief.md").write_text(f"{brief} {SAVE}\n", encoding="utf-8")
    (folder / "facts.json").write_text(json.dumps(facts, indent=1), encoding="utf-8")


if __name__ == "__main__":
    main()
