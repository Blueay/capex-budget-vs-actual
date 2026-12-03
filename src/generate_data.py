"""
Synthetic data generator for the CapEx Budget-vs-Actual project.

Creates (all data is fictitious):
  data/raw/projects.csv             master data: 50 investment projects
  data/raw/budget_2026.csv          monthly budget per project (Jan-Dec 2026)
  data/raw/actuals/actuals_2026_MM.csv   one export per closed month (Jan-Oct)

The monthly actuals deliberately contain typical "ERP export" problems
(extra spaces, German decimal commas, duplicates, missing project IDs),
so that cleaning them in Power Query is a realistic exercise.

Run:  python3 src/generate_data.py
Only the Python standard library is needed.
"""

import csv
import random
from pathlib import Path

SEED = 42                      # same seed -> same data every time
YEAR = 2026
CLOSED_MONTHS = 10             # actuals available for Jan-Oct
N_PROJECTS = 50

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "data" / "raw"
ACT = RAW / "actuals"

PROGRAMS = {
    # program: (cost center, typical CapEx types, budget range in EUR)
    "Network Rollout":   ("CC-4100", ["Hardware", "Construction", "Services"], (400_000, 2_500_000)),
    "IT Infrastructure": ("CC-4200", ["Hardware", "Software", "Services"],     (100_000,   900_000)),
    "Data Center":       ("CC-4300", ["Hardware", "Construction"],             (300_000, 1_800_000)),
    "Engineering Tools": ("CC-4400", ["Software", "Services"],                 ( 50_000,   400_000)),
    "Facilities":        ("CC-4500", ["Construction", "Services"],             ( 80_000,   700_000)),
}
VENDORS = {
    "Hardware":     ["NordTech Systems", "Alpina Hardware", "Kraft Components"],
    "Software":     ["CloudSoft GmbH", "Datawise AG", "Lizenzwerk"],
    "Services":     ["Consult Partners", "Field Services Nord", "Integra IT"],
    "Construction": ["Bau & Netz GmbH", "Tiefbau Weber", "Rheinbau AG"],
}
OWNERS = ["A. Becker", "M. Yilmaz", "S. Wagner", "J. Novak", "L. Hoffmann", "K. Schulz"]
STATUSES = ["In progress"] * 6 + ["Planned"] * 2 + ["On hold"]


def make_projects(rng):
    projects = []
    for i in range(1, N_PROJECTS + 1):
        program = rng.choice(list(PROGRAMS))
        cc, types, (lo, hi) = PROGRAMS[program]
        start = rng.randint(1, 6)
        end = rng.randint(max(start + 2, 6), 12)
        projects.append({
            "project_id": f"P-{YEAR}-{i:03d}",
            "project_name": f"{program} #{i:02d}",
            "program": program,
            "cost_center": cc,
            "capex_type": rng.choice(types),
            "owner": rng.choice(OWNERS),
            "status": rng.choice(STATUSES),
            "start_month": start,
            "end_month": end,
            "budget_total_eur": round(rng.uniform(lo, hi), -3),
        })
    return projects


def make_budget(projects):
    """Spread each project's budget evenly over its active months."""
    rows = []
    for p in projects:
        months = range(p["start_month"], p["end_month"] + 1)
        per_month = round(p["budget_total_eur"] / len(months), 2)
        for m in range(1, 13):
            rows.append({
                "project_id": p["project_id"],
                "month": f"{YEAR}-{m:02d}",
                "budget_eur": per_month if m in months else 0.0,
            })
    return rows


def make_actuals(projects, rng):
    """Return {month: [booking rows]} with realistic spend patterns."""
    # each project gets a "behaviour": on plan, overrun, underrun or delayed
    behaviour = {p["project_id"]: rng.choices(
        ["on_plan", "overrun", "underrun", "delayed"], weights=[5, 2, 2, 1])[0]
        for p in projects}
    factor = {"on_plan": (0.85, 1.10), "overrun": (1.15, 1.45),
              "underrun": (0.45, 0.80), "delayed": (0.0, 0.3)}

    by_month = {m: [] for m in range(1, CLOSED_MONTHS + 1)}
    doc_no = 5_100_000
    for p in projects:
        if p["status"] == "Planned":
            continue                                    # nothing spent yet
        months = range(p["start_month"], p["end_month"] + 1)
        monthly_budget = p["budget_total_eur"] / len(months)
        for m in months:
            if m > CLOSED_MONTHS:
                break
            lo, hi = factor[behaviour[p["project_id"]]]
            if p["status"] == "On hold" and m > p["start_month"] + 1:
                lo, hi = 0.0, 0.05
            target = monthly_budget * rng.uniform(lo, hi)
            n_bookings = rng.randint(1, 4)
            for share in split(target, n_bookings, rng):
                if share < 1:
                    continue
                doc_no += 1
                by_month[m].append({
                    "posting_date": f"{YEAR}-{m:02d}-{rng.randint(1, 28):02d}",
                    "document_no": doc_no,
                    "project_id": p["project_id"],
                    "vendor": rng.choice(VENDORS[p["capex_type"]]),
                    "cost_type": p["capex_type"],
                    "amount_eur": round(share, 2),
                })
    return by_month


def split(total, n, rng):
    weights = [rng.random() + 0.2 for _ in range(n)]
    s = sum(weights)
    return [total * w / s for w in weights]


def add_data_quality_issues(rows, rng):
    """Make the export look like a real ERP download."""
    out = []
    for r in rows:
        r = dict(r)
        r["amount_eur"] = f"{r['amount_eur']:.2f}".replace(".", ",")   # German decimals
        if rng.random() < 0.08:
            r["project_id"] = f"  {r['project_id'].lower()} "          # spaces + lower case
        if rng.random() < 0.03:
            r["project_id"] = ""                                       # missing assignment
        out.append(r)
        if rng.random() < 0.02:
            out.append(dict(r))                                        # duplicate booking
    rng.shuffle(out)
    return out


def write_csv(path, rows, delimiter=","):
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0]), delimiter=delimiter)
        w.writeheader()
        w.writerows(rows)


def main():
    rng = random.Random(SEED)
    projects = make_projects(rng)
    write_csv(RAW / "projects.csv", projects)
    write_csv(RAW / "budget_2026.csv", make_budget(projects))

    total_rows = 0
    for m, rows in make_actuals(projects, rng).items():
        dirty = add_data_quality_issues(rows, rng)
        # semicolon-separated, like many German ERP exports
        write_csv(ACT / f"actuals_{YEAR}_{m:02d}.csv", dirty, delimiter=";")
        total_rows += len(dirty)

    print(f"projects: {len(projects)}  |  budget rows: {len(projects) * 12}  |  "
          f"actual bookings: {total_rows} in {CLOSED_MONTHS} files")


if __name__ == "__main__":
    main()
