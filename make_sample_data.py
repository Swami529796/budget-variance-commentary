"""Create the sample data for the Budget Variance Commentary tool (fixed seed, so it is repeatable).

The made-up company is Kaveri Snacks & Foods Pvt Ltd, a packaged-food maker with four product
lines (Biscuits, Namkeen, Noodles, Beverages) sold in cases. The financial year runs April 2026
to March 2027. Two files are written to data/:

    budget.csv    the approved budget for all 12 months (April 2026 to March 2027)
    actuals.csv   actuals for April to November 2026 (the November month-end close), with the
                  same month of the previous year in a prior_year column

Both files have one row per month, cost centre and account. Revenue and material cost rows also
carry a volume (cases) and a rate (price or cost per case). There are 10 cost centres: the four
product lines, which carry sales revenue and material cost, and six overhead cost centres.

Stories planted on purpose (the tests check that each one is found and worded correctly)
    price vs volume  Namkeen raised its price by 3% from September; volume fell about 8%, so
                     revenue is below budget for three months running. In November the volume is
                     exactly 8% below budget and the price exactly 3% above.
    timing           Marketing spent Rs 18 lakh of the November Diwali campaign in October, so
                     October is Rs 18.0 lakh over budget and November Rs 17.5 lakh under.
    recurring        a power tariff increase from June that was not in the budget: Plant
                     Operations' power & fuel bill runs 15% to 18% over budget every month.
    immaterial       in November Biscuits revenue is 2.2% over budget (large in rupees, small in
                     %), and Finance & IT software licences are 18% over budget (large in %,
                     only Rs 1.1 lakh). Neither passes both materiality tests, so neither may get
                     a sentence of commentary.

Input problems planted on purpose (the tool must report them, not hide them)
    actuals.csv   one row with "n/a" as the amount, and one bank-charges row whose account is
                  not mapped to a P&L line

Everything else gets small random noise (about 2% on volumes and overheads), so a few other
lines may pass the materiality test by chance, as they would in a real month.

Usage:
    python make_sample_data.py

Author : Swaminathan Narayanan
Repo   : https://github.com/Swami529796/budget-variance-commentary
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

SEED = 2026
HERE = Path(__file__).parent
DATA = HERE / "data"
FY_MONTHS = [str(p) for p in pd.period_range("2026-04", "2027-03", freq="M")]
LAST_ACTUAL = "2026-11"

# product line: (budget cases per month, budget price per case, budget material cost per case)
PRODUCTS = {
    "Biscuits": (50_000, 600, 345),
    "Namkeen": (30_000, 800, 470),
    "Noodles": (25_000, 720, 410),
    "Beverages": (20_000, 900, 500),
}

# cost centre: {account: budget Rs per month}
OVERHEADS = {
    "Marketing": {"Advertising & promotion": 50_00_000, "Salaries & wages": 8_00_000, "Market research": 3_00_000},
    "Sales & Distribution": {"Salaries & wages": 30_00_000, "Travel & conveyance": 6_00_000,
                             "Freight outward": 35_00_000},
    "Plant Operations": {"Power & fuel": 40_00_000, "Repairs & maintenance": 10_00_000,
                         "Salaries & wages": 40_00_000},
    "Supply Chain": {"Warehousing": 12_00_000, "Salaries & wages": 6_00_000},
    "HR & Admin": {"Salaries & wages": 8_00_000, "Rent": 8_00_000, "Office expenses": 3_00_000},
    "Finance & IT": {"Salaries & wages": 10_00_000, "Software licences": 6_00_000, "Professional fees": 4_00_000},
}


def seasonality(product: str, month: str) -> float:
    """Volume pattern by month: festive peak in October-November, summer peak for beverages."""
    m = int(month[5:])
    factor = {10: 1.10, 11: 1.10, 7: 0.95, 8: 0.95, 3: 1.03}.get(m, 1.0)
    if product == "Beverages":
        factor *= {4: 1.35, 5: 1.45, 6: 1.25, 12: 0.80, 1: 0.80, 2: 0.90}.get(m, 1.0)
    return factor


def overhead_phasing(account: str, month: str) -> float:
    m = int(month[5:])
    if account == "Advertising & promotion":
        return {10: 1.40, 11: 1.10, 4: 0.90, 7: 0.80, 8: 0.80}.get(m, 1.0)
    if account == "Power & fuel":
        return {4: 1.10, 5: 1.15, 6: 1.05}.get(m, 1.0)
    return 1.0


def build() -> tuple[pd.DataFrame, pd.DataFrame]:
    rng = np.random.default_rng(SEED)
    budget, actual = [], []

    for month in FY_MONTHS:
        closed = month <= LAST_ACTUAL
        for product, (cases, price, unit_cost) in PRODUCTS.items():
            b_vol = round(cases * seasonality(product, month))
            budget.append((month, product, "Sales revenue", "revenue", b_vol * price, b_vol, price))
            budget.append((month, product, "Material cost", "cost_of_sales", b_vol * unit_cost, b_vol, unit_cost))
            if not closed:
                continue
            vol_f = 1 + rng.normal(0, 0.02)
            price_f = 1 + rng.normal(0, 0.006)
            cost_f = 1 + rng.normal(0, 0.008)
            if product == "Namkeen" and month >= "2026-09":           # story: price up 3%, volume down
                vol_f = {"2026-09": 0.93, "2026-10": 0.915, "2026-11": 0.92}[month]
                price_f = 1.03
                cost_f = 1.01 if month != "2026-11" else 1.011
            if product == "Biscuits" and month == "2026-11":         # story: big in rupees, small in %
                vol_f, price_f, cost_f = 1.022, 1.0, 1.0
            a_vol = round(b_vol * vol_f)
            a_price = round(price * price_f, 2)
            a_cost = round(unit_cost * cost_f, 2)
            py = b_vol * price * rng.uniform(0.90, 0.95)
            actual.append((month, product, "Sales revenue", "revenue", round(a_vol * a_price), a_vol, a_price,
                           round(py)))
            actual.append((month, product, "Material cost", "cost_of_sales", round(a_vol * a_cost), a_vol, a_cost,
                           round(py * unit_cost / price * rng.uniform(0.99, 1.03))))

        for centre, accounts in OVERHEADS.items():
            for account, monthly in accounts.items():
                b_amt = int(round(monthly * overhead_phasing(account, month), -3))
                budget.append((month, centre, account, "operating_expense", b_amt, None, None))
                if not closed:
                    continue
                sd = 0.01 if account == "Salaries & wages" else 0.025
                a_amt = b_amt * (1 + rng.normal(0, sd))
                if account == "Power & fuel" and month >= "2026-06":   # story: tariff increase from June
                    a_amt = b_amt * rng.uniform(1.15, 1.18)
                if account == "Advertising & promotion" and month == "2026-10":   # story: timing
                    a_amt = b_amt + 18_00_000
                if account == "Advertising & promotion" and month == "2026-11":
                    a_amt = b_amt - 17_50_000
                if account == "Software licences" and month == "2026-11":       # story: immaterial
                    a_amt = b_amt * 1.18
                py = b_amt * rng.uniform(0.90, 0.97)
                actual.append((month, centre, account, "operating_expense", round(a_amt), None, None, round(py)))

    # input problems the tool must report
    actual.append(("2026-11", "HR & Admin", "Travel & conveyance", "operating_expense", "n/a", None, None, None))
    actual.append(("2026-11", "Finance & IT", "Bank charges", "operating_expense", 18_500, None, None, None))

    cols = ["month", "cost_centre", "account", "account_type", "amount", "volume", "rate"]
    budget_df = pd.DataFrame(budget, columns=cols)
    actual_df = pd.DataFrame(actual, columns=cols + ["prior_year"])
    for df in (budget_df, actual_df):
        df["volume"] = df["volume"].astype("Int64")
    actual_df["prior_year"] = actual_df["prior_year"].astype("Int64")
    return budget_df, actual_df


def main() -> None:
    DATA.mkdir(exist_ok=True)
    budget, actual = build()
    budget.to_csv(DATA / "budget.csv", index=False)
    actual.to_csv(DATA / "actuals.csv", index=False)
    print(f"budget.csv : {len(budget)} rows, {budget['month'].min()} to {budget['month'].max()}")
    print(f"actuals.csv: {len(actual)} rows, {actual['month'].min()} to {actual['month'].max()}")


if __name__ == "__main__":
    main()
