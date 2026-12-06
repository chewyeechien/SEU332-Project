"""Public Goods Game for the real human respondents (same rules as the AI agents).

Input : SEU332_Real_Data.csv  (download of the Google Sheet, same folder as this file)
Output: human_pgg.xlsx         (one Excel file with 3 sheets, same layout as ai_agents_pgg.xlsx)
            population   - the human respondents
            pgg_results  - every respondent's decision in every round
            pgg_summary  - one row per respondent (average contribution, total payoff)
            results_tables - the result tables printed on screen (by round, overall, by greed, by fear)

Rules (identical to the AI agents): groups of 5, 10 rounds, same group for all rounds,
10 tokens each round, shared fund doubled and split equally among the 5 members.

How a human "plays": the survey used the strategy method.
  Round 1        -> the answer to "unknown others"
  Rounds 2 to 10 -> the answer G0..G10 that matches the average contribution of the
                    other 4 members in the previous round (rounded to the nearest whole number)

Needs openpyxl once:  pip install openpyxl
"""
import csv
import random
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

INPUT = "SEU332_Real_Data.csv"
SEED, ENDOWMENT, ROUNDS, SIZE = 42, 10, 10, 5      # same settings as the AI script

# ----- Read the real data -----
with open(INPUT, newline="", encoding="utf-8-sig") as f:
    raw = list(csv.DictReader(f))

def col(prefix):
    """Find a column by the start of its title."""
    return next(c for c in raw[0].keys() if c.startswith(prefix))

C_RID, C_AGE, C_GENDER = col("Respondent ID"), col("Age group"), col("Gender")
C_FIELD, C_INCOME = col("Field of study"), col("Monthly income range")
C_GREED, C_FEAR, C_UNKNOWN = col("Greed scale"), col("Fear scale"), col("Unknown")
C_G = [col(f"G{n} |") for n in range(11)]          # G0 ... G10

humans = []
for k, r in enumerate(raw, 1):
    moves = [int(r[C_UNKNOWN])] + [int(r[c]) for c in C_G]
    assert all(0 <= m <= ENDOWMENT for m in moves), f"Bad game answer in row {k}"
    humans.append({
        # same columns, same order as the AI population sheet
        "id": k, "name": r[C_RID], "age_group": r[C_AGE], "gender": r[C_GENDER],
        "field_of_study": r[C_FIELD], "income_range": r[C_INCOME],
        "greed_scale": int(r[C_GREED]), "fear_scale": int(r[C_FEAR]),
        "_unknown": moves[0], "_reply": moves[1:],  # hidden: used for playing, not exported
    })
print(f"Read {len(humans)} human respondents from {INPUT}")


def decide(h, others):
    """Tokens (0-10) a human contributes; others is None in round 1."""
    if others is None:                                   # round 1: unknown others
        return h["_unknown"]
    average = sum(others) / len(others)
    k = max(0, min(10, int(average + 0.5 + 1e-9)))       # same rounding as the AI script
    return h["_reply"][k]


# ----- Make groups of 5 (same shuffle method and seed as the AI script) -----
order = humans[:]
random.Random(SEED).shuffle(order)
if len(order) % SIZE:                                    # only if the number is not a multiple of 5
    need = SIZE - len(order) % SIZE
    pool = random.Random(SEED + 1).sample(order[:len(order) - (SIZE - need)], need)
    print(f"WARNING: {len(order)} respondents is not a multiple of {SIZE}; "
          f"{need} respondent(s) also fill the last group (their extra role is not recorded).")
    order += [dict(p, _filler=True) for p in pool]
groups = [order[i:i + SIZE] for i in range(0, len(order), SIZE)]

results = []
for gid, members in enumerate(groups, 1):                # same group for all rounds
    previous, cumulative = None, [0.0] * SIZE
    for rnd in range(1, ROUNDS + 1):
        c = [decide(p, None if previous is None else previous[:i] + previous[i + 1:])
             for i, p in enumerate(members)]
        total = sum(c)
        for i, p in enumerate(members):
            payoff = (ENDOWMENT - c[i]) + total * 2 / 5
            cumulative[i] += payoff
            if p.get("_filler"):
                continue
            person = {k: v for k, v in p.items() if not k.startswith("_")}
            results.append({"round": rnd, "group": gid, **person, "endowment": ENDOWMENT,
                            "contribution": c[i], "kept": ENDOWMENT - c[i],
                            "group_total_contribution": total, "payoff": round(payoff, 1),
                            "cumulative_payoff": round(cumulative[i], 1)})
        previous = c

population = [{k: v for k, v in h.items() if not k.startswith("_")} for h in humans]
summary = []
for p in population:
    r = [x for x in results if x["id"] == p["id"]]
    summary.append({**p, "group": r[0]["group"],
                    "avg_contribution": round(sum(x["contribution"] for x in r) / ROUNDS, 2),
                    "total_payoff": r[-1]["cumulative_payoff"]})


# ----- Print the same tables as the AI script -----
report = []          # the same tables, kept for the extra Excel sheet
def mean(v): return sum(v) / len(v)
def table(title, label, keys, rows_for, value_key, payoff_title, payoff_key):
    report.append(("title", [title]))
    report.append(("header", [label, "Avg Contribution", payoff_title]))
    print(f"\n{title}")
    print("-" * 58)
    print(f"{label:<12}{'Avg Contribution':>20}{payoff_title:>26}")
    print("-" * 58)
    for k in keys:
        r = rows_for(k)
        if r:
            print(f"{k:<12}{mean([x[value_key] for x in r]):>20.2f}{mean([x[payoff_key] for x in r]):>26.2f}")
            report.append(("row", [k, round(mean([x[value_key] for x in r]), 2), round(mean([x[payoff_key] for x in r]), 2)]))
        else:
            print(f"{k:<12}{'(no one)':>20}{'':>26}")
            report.append(("row", [k, "(no one)", ""]))
    print("-" * 58)
    report.append(("blank", []))

n_groups = len(groups)
table(f"RESULTS BY ROUND (all {n_groups} groups)", "Round", range(1, ROUNDS + 1),
      lambda n: [x for x in results if x["round"] == n],
      "contribution", "Avg Payoff per Round", "payoff")

report.append(("title", ["OVERALL RESULTS (all groups, all rounds)"]))
report.append(("row", ["Average contribution (tokens)", round(mean([x["contribution"] for x in results]), 2)]))
report.append(("row", ["Average payoff per round (tokens)", round(mean([x["payoff"] for x in results]), 2)]))
report.append(("blank", []))
print("\nOVERALL RESULTS (all groups, all rounds)")
print("-" * 58)
print(f"Average contribution     : {mean([x['contribution'] for x in results]):.2f} tokens")
print(f"Average payoff per round : {mean([x['payoff'] for x in results]):.2f} tokens")
print("-" * 58)

for title, key in (("RESULTS BY GREED SCALE", "greed_scale"), ("RESULTS BY FEAR SCALE", "fear_scale")):
    table(title, "Scale", range(6),
          lambda s: [x for x in summary if x[key] == s],
          "avg_contribution", "Avg Total Payoff (10 rds)", "total_payoff")

# checks
for x in results:
    assert abs(x["payoff"] - (10 - x["contribution"] + x["group_total_contribution"] * 2 / 5)) < 0.05
    assert 0 <= x["contribution"] <= 10


# ----- Save: one Excel file with 3 sheets -----
def write_report(wb, report, title="results_tables"):
    """Put the printed result tables into one extra sheet."""
    ws = wb.create_sheet(title)
    for kind, values in report:
        ws.append(values)
        if kind in ("title", "header"):
            for cell in ws[ws.max_row]:
                cell.font = Font(bold=True)
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 28


def save_workbook(filename, sheets):
    wb = Workbook()
    wb.remove(wb.active)
    for title, rows in sheets.items():
        ws = wb.create_sheet(title)
        headers = list(rows[0].keys())
        ws.append(headers)
        for row in rows:
            ws.append([row[h] for h in headers])
        for cell in ws[1]:
            cell.font = Font(bold=True)
        ws.freeze_panes = "A2"
        for i, h in enumerate(headers, 1):
            width = max(len(str(h)), *(len(str(r[h])) for r in rows)) + 2
            ws.column_dimensions[get_column_letter(i)].width = min(width, 40)
    write_report(wb, report)
    wb.save(filename)

save_workbook("human_pgg.xlsx", {
    "population": population,
    "pgg_results": results,
    "pgg_summary": summary,
})

print("\nSaved human_pgg.xlsx (sheets: population, pgg_results, pgg_summary, results_tables)")
