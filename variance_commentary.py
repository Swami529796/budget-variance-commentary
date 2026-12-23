"""Budget variance analysis with drafted, rule-based commentary for the month-end pack.

Reads actuals and budget by month, cost centre and account, and produces what an FP&A analyst
would otherwise build by hand:

    Variances   month, quarter-to-date and year-to-date, labelled favourable or unfavourable by
                account type (more revenue is favourable, more cost is unfavourable)
    Materiality a line is material only if it passes BOTH a rupee and a % of budget threshold
    PVM         price-volume-mix split of revenue and gross margin by product, with a check that
                the parts add up exactly to the total variance
    Outlook     full year = year-to-date actual + remaining budget, and a run-rate view
    Flags       timing differences (over one month, under the next by a similar amount) and
                recurring variances (same direction three months running)
    Commentary  one sentence per material line from a wording template (templates/commentary.yaml),
                largest first, amounts in Rs lakh / crore, drivers named, each ending in "[reason]"
                for the analyst; plus an executive summary paragraph

Output (in output/): variance_report.xlsx (Summary P&L, Variance detail, Monthly detail, PVM bridge,
Commentary with an empty "Analyst comment" column, Outlook, Data issues), commentary.md, and two
charts: an EBITDA bridge and a cost-centre heatmap.

The sentences are produced by fixed rules from the numbers; nothing is guessed. The "why" is left
to the analyst.

Usage:
    python variance_commentary.py                          # sample data, latest month in the actuals
    python variance_commentary.py --month 2026-10          # report an earlier month
    python variance_commentary.py --actuals my_actuals.csv --budget my_budget.csv --config my_config.yaml

Author : Swaminathan Narayanan
Repo   : https://github.com/Swami529796/budget-variance-commentary
"""
from __future__ import annotations

import argparse
import copy
import logging
import math
import sys
import textwrap
from dataclasses import dataclass, field
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402
import yaml  # noqa: E402
from jinja2 import Environment, StrictUndefined  # noqa: E402
from matplotlib.colors import LinearSegmentedColormap  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.formatting.rule import CellIsRule  # noqa: E402
from openpyxl.styles import Alignment, Font, PatternFill  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

HERE = Path(__file__).parent
log = logging.getLogger("variance")

NAVY, LIGHT_BLUE, AMBER, GREY = "#1F4E78", "#9DB7D5", "#E08A00", "#595959"
TYPES = ("revenue", "cost_of_sales", "operating_expense")
TYPE_NAMES = {"revenue": "revenue", "cost_of_sales": "cost of sales", "operating_expense": "operating expenses"}
KEY = ["month", "entity", "account"]
PERIODS = ("month", "qtd", "ytd")

DEFAULTS: dict = {
    "report_title": "Budget variance report",
    "files": {"actuals": "data/actuals.csv", "budget": "data/budget.csv",
              "template": "templates/commentary.yaml", "output": "output"},
    "columns": {"month": "month", "entity": "cost_centre", "account": "account", "account_type": "account_type",
                "amount": "amount", "volume": "volume", "rate": "rate", "prior_year": "prior_year"},
    "account_types": {"revenue": ["revenue", "sales", "income"],
                      "cost_of_sales": ["cost_of_sales", "cost of sales", "cogs"],
                      "operating_expense": ["operating_expense", "opex", "expense", "overhead"]},
    "fiscal_year_start_month": 4,
    "volume_unit": "units",
    "volume_unit_singular": "unit",
    "materiality": {"month": {"abs": 500000, "pct": 5}, "qtd": {"abs": 1000000, "pct": 5},
                    "ytd": {"abs": 1500000, "pct": 5}},
    "flags": {"timing_tolerance_pct": 25, "timing_min_abs": 500000,
              "recurring_months": 3, "recurring_min_abs": 200000},
    "drivers": {"min_share": 0.10},
    "pvm": {"product_column": "entity"},
    "outlook": {"run_rate": True},
    "pl_lines": {},
}


# ------------------------------------------------------------------ number formatting
def indian_number(value: float, decimals: int = 0) -> str:
    """Indian digit grouping: 1234567 -> '12,34,567' (last three digits, then pairs)."""
    text = f"{abs(value):.{decimals}f}"
    whole, _, frac = text.partition(".")
    if len(whole) > 3:
        head, groups = whole[:-3], [whole[-3:]]
        while len(head) > 2:
            groups.insert(0, head[-2:])
            head = head[:-2]
        if head:
            groups.insert(0, head)
        whole = ",".join(groups)
    negative = value < 0 and float(text) != 0
    return ("-" if negative else "") + whole + (f".{frac}" if frac else "")


def format_rs(value: float) -> str:
    """Rupees the way an Indian finance team writes them: Rs 1.23 crore, Rs 12.4 lakh, Rs 85,000."""
    sign = "-" if value < 0 else ""
    amount = abs(value)
    if round(amount / 1e5, 1) >= 100:                      # 1 crore = 100 lakh = 1,00,00,000
        return f"{sign}Rs {amount / 1e7:.2f} crore"
    if round(amount) >= 1e5:                               # 1 lakh = 1,00,000
        return f"{sign}Rs {amount / 1e5:.1f} lakh"
    return f"{sign}Rs {indian_number(amount)}"


def format_pct(value: float) -> str:
    return f"{value:.1f}%"


# ------------------------------------------------------------------ configuration
def _merge(base: dict, extra: dict) -> dict:
    out = copy.deepcopy(base)
    for key, value in (extra or {}).items():
        out[key] = _merge(out[key], value) if isinstance(value, dict) and isinstance(out.get(key), dict) else value
    return out


def load_config(path: Path | None) -> dict:
    """Defaults, overlaid with the YAML file if there is one. Relative paths resolve against the file."""
    raw = {}
    base = HERE
    if path is not None:
        raw = yaml.safe_load(Path(path).read_text(encoding="utf-8")) or {}
        base = Path(path).resolve().parent
    cfg = _merge(DEFAULTS, raw)
    cfg["_base"] = base
    return cfg


def resolve(cfg: dict, value: str | Path) -> Path:
    path = Path(value)
    return path if path.is_absolute() else cfg["_base"] / path


# ------------------------------------------------------------------ load and validate
@dataclass
class Issues:
    rows: list = field(default_factory=list)

    def add(self, file: str, row, problem: str, action: str) -> None:
        self.rows.append({"file": file, "row": row, "problem": problem, "action": action})
        log.warning("%s: %s (%s)", f"{file} row {row}" if row != "" else file, problem, action)

    def frame(self) -> pd.DataFrame:
        return pd.DataFrame(self.rows, columns=["file", "row", "problem", "action"])


def load_ledger(path: Path, cfg: dict, issues: Issues) -> pd.DataFrame:
    """Read one actuals or budget file into standard columns; report every row that cannot be used."""
    columns = cfg["columns"]
    df = pd.read_csv(path, dtype=str, keep_default_na=False)
    needed = ["month", "entity", "account", "account_type", "amount"]
    missing = [columns[k] for k in needed if columns.get(k) not in df.columns]
    if missing:
        raise SystemExit(f"{path.name}: missing column(s) {', '.join(missing)}. "
                         "Set your column names under 'columns' in the config.")
    rename = {columns[k]: k for k in columns if columns.get(k) in df.columns}
    df = df.rename(columns=rename)
    name = path.name
    df["row"] = df.index + 2                                  # line number in the file (header is line 1)

    aliases = {}
    for std in TYPES:
        for alias in list(cfg["account_types"].get(std, [])) + [std]:
            aliases[str(alias).strip().lower()] = std

    def number(series: pd.Series) -> pd.Series:
        return pd.to_numeric(series.astype(str).str.replace(",", "").str.strip(), errors="coerce")

    month = pd.to_datetime(df["month"].str.strip(), errors="coerce", format="mixed")
    amount = number(df["amount"])
    kind = df["account_type"].str.strip().str.lower().map(aliases)
    for col in ("entity", "account"):
        df[col] = df[col].str.strip()

    keep = []
    for i in range(len(df)):
        problems = []
        if pd.isna(month.iat[i]):
            problems.append(f"month '{df['month'].iat[i]}' is not a date")
        if pd.isna(amount.iat[i]):
            problems.append(f"amount '{df['amount'].iat[i]}' is not a number")
        if pd.isna(kind.iat[i]):
            problems.append(f"account type '{df['account_type'].iat[i]}' is not one of {', '.join(TYPES)}")
        if not df["entity"].iat[i] or not df["account"].iat[i]:
            problems.append("cost centre or account is blank")
        if problems:
            issues.add(name, int(df["row"].iat[i]), "; ".join(problems), "row skipped")
        keep.append(not problems)

    out = pd.DataFrame({
        "month": month.dt.to_period("M"), "entity": df["entity"], "account": df["account"],
        "type": kind, "amount": amount, "row": df["row"],
    })
    for col in ("volume", "rate", "prior_year"):
        out[col] = number(df[col]) if col in df.columns else np.nan
        if col in df.columns:
            bad = (df[col].astype(str).str.strip() != "") & out[col].isna()
            for i in np.flatnonzero(bad.to_numpy() & np.array(keep)):
                issues.add(name, int(df["row"].iat[i]), f"{col} '{df[col].iat[i]}' is not a number", f"{col} ignored")
    out = out[keep].copy()
    out.loc[out["type"] == "operating_expense", "volume"] = np.nan   # volumes only matter for sales and cost of sales

    has_rate = out["volume"].notna() & out["rate"].notna()
    expected = out["volume"] * out["rate"]
    off = has_rate & ((out["amount"] - expected).abs() > np.maximum(1.0, 0.005 * out["amount"].abs()))
    for _, r in out[off].iterrows():
        issues.add(name, int(r["row"]), f"amount {r['amount']:,.0f} differs from volume x rate "
                   f"({r['volume']:,.0f} x {r['rate']:,.2f})", "amount used")

    dupes = out.duplicated(KEY, keep=False)
    for (m, e, a), g in out[dupes].groupby(KEY):
        issues.add(name, ", ".join(map(str, g["row"])), f"{len(g)} rows for {m} / {e} / {a}", "amounts added together")
    agg = out.groupby(KEY, as_index=False).agg(
        type=("type", "first"), amount=("amount", "sum"),
        volume=("volume", lambda s: s.sum(min_count=1)), prior_year=("prior_year", lambda s: s.sum(min_count=1)))
    return agg


def build_lines(actuals: pd.DataFrame, budget: pd.DataFrame, cfg: dict, issues: Issues,
                month: str | None = None) -> tuple[pd.DataFrame, pd.Period, pd.PeriodIndex]:
    """One row per month x cost centre x account for the whole financial year, actual and budget side by side."""
    if actuals.empty:
        raise SystemExit("The actuals file has no usable rows.")
    report = pd.Period(month, "M") if month else actuals["month"].max()
    start_month = int(cfg["fiscal_year_start_month"])
    fy_start = pd.Period(year=report.year if report.month >= start_month else report.year - 1,
                         month=start_month, freq="M")
    fy = pd.period_range(fy_start, periods=12, freq="M")
    closed = pd.period_range(fy_start, report, freq="M")

    outside = actuals[~actuals["month"].isin(closed)]
    if len(outside):
        issues.add("actuals", "", f"{len(outside)} rows are outside {fy_start} to {report}", "not used for this report")
    missing_months = sorted(set(closed) - set(actuals["month"]))
    for m in missing_months:
        issues.add("actuals", "", f"no actuals at all for {m}", "actuals taken as zero for that month")
    act = actuals[actuals["month"].isin(closed)].rename(columns={"amount": "actual", "volume": "act_vol"})
    bud = budget[budget["month"].isin(fy)].rename(columns={"amount": "budget", "volume": "bud_vol"})
    merged = act.merge(bud.drop(columns="prior_year"), on=KEY, how="outer", suffixes=("_a", "_b"))
    clash = merged["type_a"].notna() & merged["type_b"].notna() & (merged["type_a"] != merged["type_b"])
    for _, r in merged[clash].drop_duplicates(["entity", "account"]).iterrows():
        issues.add("actuals", "", f"{r['entity']} / {r['account']} is '{r['type_a']}' in actuals but "
                   f"'{r['type_b']}' in budget", "budget type used")
    merged["type"] = merged["type_b"].combine_first(merged["type_a"])

    # complete grid: every line for every month of the year, so runs of months have no gaps
    line_keys = merged.groupby(["entity", "account"], as_index=False)["type"].first()
    grid = line_keys.merge(pd.DataFrame({"month": fy}), how="cross")
    lines = grid.merge(merged.drop(columns=["type", "type_a", "type_b"]), on=KEY, how="left")

    is_closed = lines["month"].isin(closed)
    no_actual = is_closed & lines["actual"].isna() & lines["budget"].fillna(0).ne(0) \
        & ~lines["month"].isin(missing_months)
    for _, r in lines[no_actual].iterrows():
        issues.add("actuals", "", f"no actual for budgeted line {r['month']} / {r['entity']} / {r['account']}",
                   "actual taken as zero")
    unbudgeted = is_closed & lines["budget"].isna() & lines["actual"].fillna(0).ne(0)
    for _, r in lines[unbudgeted].iterrows():
        issues.add("budget", "", f"{r['month']} / {r['entity']} / {r['account']} has an actual but no budget",
                   "budget taken as zero")
    lines["actual"] = lines["actual"].where(~is_closed, lines["actual"].fillna(0.0))
    lines.loc[~is_closed, "actual"] = np.nan
    lines["budget"] = lines["budget"].fillna(0.0)

    account_line = {}
    for line, accounts in (cfg.get("pl_lines") or {}).items():
        for account in accounts or []:
            account_line[str(account)] = line
    lines["pl_line"] = lines["account"].map(account_line)
    for _, r in line_keys[~line_keys["account"].isin(account_line)].iterrows():
        issues.add("config", "", f"account '{r['account']}' ({r['entity']}) is not in pl_lines",
                   f"shown as 'Unmapped {TYPE_NAMES[r['type']]}'")
    lines["pl_line"] = lines["pl_line"].fillna("Unmapped " + lines["type"].map(TYPE_NAMES))
    mixed = lines.groupby("pl_line")["type"].nunique()
    for line in mixed[mixed > 1].index:
        issues.add("config", "", f"P&L line '{line}' mixes account types", "each type shown separately")
    lines["sign"] = np.where(lines["type"] == "revenue", 1.0, -1.0)
    lines = lines.sort_values(["entity", "account", "month"]).reset_index(drop=True)
    return lines, report, fy


# ------------------------------------------------------------------ periods
def period_months(report: pd.Period, fy: pd.PeriodIndex) -> dict[str, list[pd.Period]]:
    elapsed = (report - fy[0]).n
    quarter_start = fy[0] + (elapsed // 3) * 3
    return {"month": [report],
            "qtd": list(pd.period_range(quarter_start, report, freq="M")),
            "ytd": list(pd.period_range(fy[0], report, freq="M"))}


def period_label(key: str, months: list[pd.Period], fy: pd.PeriodIndex) -> str:
    first, last = months[0], months[-1]
    span = last.strftime("%B %Y") if first == last else f"{first.strftime('%b')}-{last.strftime('%b %Y')}"
    if key == "month":
        return last.strftime("%B %Y")
    if key == "qtd":
        return f"Q{(first - fy[0]).n // 3 + 1} to date ({span})"
    return f"Year to date ({span})"


def fy_label(fy: pd.PeriodIndex) -> str:
    return f"FY {fy[0].year}-{str(fy[-1].year)[2:]}"


# ------------------------------------------------------------------ flags
def add_flags(lines: pd.DataFrame, report: pd.Period, cfg: dict) -> pd.DataFrame:
    """Monthly variances with timing and recurring flags, for the closed months only."""
    f = cfg["flags"]
    monthly = lines[lines["month"] <= report].sort_values(["entity", "account", "month"]).copy()
    monthly["variance"] = monthly["actual"] - monthly["budget"]
    monthly["effect"] = monthly["sign"] * monthly["variance"]
    tolerance = float(f["timing_tolerance_pct"]) / 100
    timing_min, rec_min = float(f["timing_min_abs"]), float(f["recurring_min_abs"])
    timing_month, timing_var, run, since = [], [], [], []
    for _, g in monthly.groupby(["entity", "account"], sort=False):
        v = g["variance"].to_numpy()
        months = list(g["month"])
        n = len(v)
        t_month, t_var, r_len, r_since = [None] * n, [np.nan] * n, [0] * n, [None] * n
        for i in range(n):
            big = abs(v[i]) >= rec_min
            if big and i > 0 and r_len[i - 1] > 0 and np.sign(v[i]) == np.sign(v[i - 1]):
                r_len[i], r_since[i] = r_len[i - 1] + 1, r_since[i - 1]
            elif big:
                r_len[i], r_since[i] = 1, months[i]
            if i > 0:
                a, b = v[i - 1], v[i]
                if (np.sign(a) == -np.sign(b) != 0 and min(abs(a), abs(b)) >= timing_min
                        and abs(a + b) <= tolerance * max(abs(a), abs(b))):
                    t_month[i], t_var[i] = months[i - 1], a
                    if t_month[i - 1] is None:
                        t_month[i - 1], t_var[i - 1] = months[i], b
        timing_month += t_month
        timing_var += t_var
        run += r_len
        since += r_since
    monthly["timing_with"] = timing_month
    monthly["timing_other_variance"] = timing_var
    monthly["run_months"] = run
    monthly["run_since"] = since
    monthly["recurring"] = monthly["run_months"] >= int(f["recurring_months"])
    return monthly


# ------------------------------------------------------------------ variances
def label_for(effect: float) -> str:
    return "Favourable" if effect > 0 else "Unfavourable" if effect < 0 else "On budget"


def is_material(variance: float, budget: float, rule: dict) -> bool:
    """Both tests must pass: the rupee amount and the % of budget. Unbudgeted lines need only the rupee test."""
    if abs(variance) < float(rule["abs"]):
        return False
    if budget == 0:
        return True
    return abs(variance) / abs(budget) * 100 >= float(rule["pct"])


def period_variance(monthly: pd.DataFrame, months: list[pd.Period], rule: dict, report: pd.Period) -> pd.DataFrame:
    """Variance for each cost centre and account over a set of months, with drivers and the latest flags."""
    sub = monthly[monthly["month"].isin(months)]
    sums = lambda s: s.sum(min_count=1)  # noqa: E731
    out = sub.groupby(["entity", "account", "type", "pl_line", "sign"], as_index=False).agg(
        actual=("actual", "sum"), budget=("budget", "sum"), act_vol=("act_vol", sums),
        bud_vol=("bud_vol", sums), prior_year=("prior_year", sums))
    out["variance"] = out["actual"] - out["budget"]
    out["pct"] = np.where(out["budget"] != 0, out["variance"] / out["budget"].abs().replace(0, np.nan) * 100, np.nan)
    out["effect"] = out["sign"] * out["variance"]
    out["label"] = out["effect"].map(label_for)
    out["material"] = [is_material(v, b, rule) for v, b in zip(out["variance"], out["budget"])]

    # volume and price (or rate) effects for lines that carry volumes
    has_vol = out["type"].isin(["revenue", "cost_of_sales"]) & (out["act_vol"] > 0) & (out["bud_vol"] > 0)
    price_a = out["actual"] / out["act_vol"]
    price_b = out["budget"] / out["bud_vol"]
    out["volume_effect"] = np.where(has_vol, (out["act_vol"] - out["bud_vol"]) * price_b, np.nan)
    out["rate_effect"] = np.where(has_vol, (price_a - price_b) * out["act_vol"], np.nan)
    out["rate_change_pct"] = np.where(has_vol, (price_a / price_b - 1) * 100, np.nan)

    latest = monthly[monthly["month"] == report][["entity", "account", "timing_with", "timing_other_variance",
                                                   "run_months", "run_since", "recurring", "variance"]]
    latest = latest.rename(columns={"variance": "month_variance"})
    out = out.merge(latest, on=["entity", "account"], how="left")
    return out.sort_values("effect", key=lambda s: -s.abs()).reset_index(drop=True)


# ------------------------------------------------------------------ P&L tables
def pl_table(df: pd.DataFrame, values: list[str]) -> pd.DataFrame:
    """Sum by P&L line in config order and add subtotals: gross margin, total operating expenses, EBITDA."""
    order = {line: i for i, line in enumerate(df.attrs.get("line_order", []))}
    by_line = df.groupby(["type", "pl_line"], as_index=False)[values].sum(min_count=1)
    by_line["order"] = by_line["pl_line"].map(order).fillna(len(order))
    rows = []

    def add(name, kind, sign, frame):
        row = {"line": name, "kind": kind, "sign": sign}
        for v in values:
            row[v] = frame[v].sum(min_count=1) if isinstance(frame, pd.DataFrame) else frame[v]
        rows.append(row)

    groups = {t: by_line[by_line["type"] == t].sort_values(["order", "pl_line"]) for t in TYPES}
    totals = {}
    for t, title in (("revenue", "Total revenue"), ("cost_of_sales", "Total cost of sales")):
        for _, r in groups[t].iterrows():
            add(r["pl_line"], "line", 1.0 if t == "revenue" else -1.0, r)
        totals[t] = groups[t][values].sum(min_count=1)
        if len(groups[t]) > 1:
            add(title, "subtotal", 1.0 if t == "revenue" else -1.0, groups[t])
    gm = {v: _nz(totals["revenue"][v]) - _nz(totals["cost_of_sales"][v]) for v in values}
    add("Gross margin", "total", 1.0, gm)
    for _, r in groups["operating_expense"].iterrows():
        add(r["pl_line"], "line", -1.0, r)
    opex = groups["operating_expense"][values].sum(min_count=1)
    if len(groups["operating_expense"]) > 1:
        add("Total operating expenses", "subtotal", -1.0, groups["operating_expense"])
    add("EBITDA", "total", 1.0, {v: gm[v] - _nz(opex[v]) for v in values})
    return pd.DataFrame(rows)


def _nz(value) -> float:
    return 0.0 if value is None or (isinstance(value, float) and math.isnan(value)) else float(value)


def summary_pl(variances: dict[str, pd.DataFrame], line_order: list[str]) -> pd.DataFrame:
    """Summary P&L with actual, budget and variance for each period side by side."""
    tables = []
    for key, df in variances.items():
        df = df.copy()
        df.attrs["line_order"] = line_order
        t = pl_table(df, ["actual", "budget", "prior_year"])
        t[f"{key}_actual"], t[f"{key}_budget"], t[f"{key}_py"] = t["actual"], t["budget"], t["prior_year"]
        t[f"{key}_variance"] = t["actual"] - t["budget"]
        t[f"{key}_pct"] = np.where(t["budget"] != 0, t[f"{key}_variance"] / t["budget"].abs().replace(0, np.nan) * 100,
                                   np.nan)
        t[f"{key}_effect"] = t["sign"] * t[f"{key}_variance"]
        tables.append(t.drop(columns=["actual", "budget", "prior_year"]))
    out = tables[0]
    for t in tables[1:]:
        out = out.merge(t.drop(columns=["kind", "sign"]), on="line", sort=False)
    return out


def headline(summary: pd.DataFrame, key: str) -> dict:
    """Revenue, gross margin and EBITDA for one period, for the executive summary."""
    def pick(name):
        rows = summary[summary["line"] == name]
        if rows.empty:
            return None
        r = rows.iloc[0]
        return {"actual": r[f"{key}_actual"], "budget": r[f"{key}_budget"], "variance": r[f"{key}_variance"],
                "pct": _nz(r[f"{key}_pct"])}
    revenue_name = "Total revenue" if (summary["line"] == "Total revenue").any() else \
        summary[(summary["kind"] == "line") & (summary["sign"] > 0)]["line"].iloc[0]
    return {"revenue": pick(revenue_name), "gross_margin": pick("Gross margin"), "ebitda": pick("EBITDA")}


def outlook_table(lines: pd.DataFrame, report: pd.Period, line_order: list[str], run_rate: bool) -> pd.DataFrame:
    """Full-year outlook: YTD actual + remaining budget, and optionally a run-rate view."""
    df = lines.copy()
    df["ytd_actual"] = df["actual"].where(df["month"] <= report)
    df["ytd_budget"] = df["budget"].where(df["month"] <= report, 0.0)
    df["remaining_budget"] = df["budget"].where(df["month"] > report, 0.0)
    df["fy_budget"] = df["budget"]
    agg = df.groupby(["type", "pl_line"], as_index=False)[["ytd_actual", "ytd_budget", "remaining_budget",
                                                           "fy_budget"]].sum()
    agg.attrs["line_order"] = line_order
    t = pl_table(agg, ["ytd_actual", "ytd_budget", "remaining_budget", "fy_budget"])
    t["outlook"] = t["ytd_actual"] + t["remaining_budget"]
    t["outlook_vs_budget"] = t["outlook"] - t["fy_budget"]
    if run_rate:
        # the YTD actual-to-budget ratio applied to the full-year budget, so seasonality is respected
        t["run_rate"] = np.where(t["ytd_budget"] != 0, t["ytd_actual"] / t["ytd_budget"].replace(0, np.nan)
                                 * t["fy_budget"], t["ytd_actual"])
        t["run_rate_vs_budget"] = t["run_rate"] - t["fy_budget"]
    return t


# ------------------------------------------------------------------ price-volume-mix
def pvm(monthly: pd.DataFrame, months: list[pd.Period], product_col: str = "entity") -> tuple[pd.DataFrame, dict]:
    """Price-volume-mix for revenue and gross margin by product.

    For each product with budget volume Vb, actual volume Va, budget price Pb and actual price Pa:
        volume  = (total actual volume - total budget volume) x budget share of the product x Pb
        mix     = (actual share - budget share) x total actual volume x Pb
        price   = (Pa - Pb) x Va
    Volume + mix = (Va - Vb) x Pb, so volume + mix + price = actual revenue - budget revenue exactly.
    Gross margin uses the budget margin per unit instead of Pb for volume and mix, the same price
    effect, and a cost effect = -(actual cost per unit - budget cost per unit) x Va.
    """
    sub = monthly[monthly["month"].isin(months)]
    rev_lines = monthly[(monthly["type"] == "revenue")].groupby(["entity", "account"])["bud_vol"].apply(
        lambda s: s.notna().any())
    vol_keys = set(rev_lines[rev_lines].index)
    is_vol_rev = pd.Series([(e, a) in vol_keys for e, a in zip(sub["entity"], sub["account"])], index=sub.index)
    rev = sub[is_vol_rev].groupby(product_col)[["actual", "budget", "act_vol", "bud_vol"]].sum()
    products = list(rev.index)
    cos = sub[(sub["type"] == "cost_of_sales") & sub[product_col].isin(products)].groupby(product_col)[
        ["actual", "budget"]].sum().reindex(products, fill_value=0.0)

    t = pd.DataFrame(index=pd.Index(products, name="product"))
    t["budget_volume"], t["actual_volume"] = rev["bud_vol"], rev["act_vol"]
    t["budget_revenue"], t["actual_revenue"] = rev["budget"], rev["actual"]
    t["budget_cost"], t["actual_cost"] = cos["budget"], cos["actual"]
    valid = (t["budget_volume"] > 0) & (t["actual_volume"] > 0)
    vb, va = t["budget_volume"].where(valid), t["actual_volume"].where(valid)
    pb, pa = t["budget_revenue"] / vb, t["actual_revenue"] / va
    cb, ca = t["budget_cost"] / vb, t["actual_cost"] / va
    mb = pb - cb
    vtot_b, vtot_a = vb.sum(), va.sum()
    share_b, share_a = vb / vtot_b, va / vtot_a
    t["budget_price"], t["actual_price"] = pb, pa
    t["budget_unit_cost"], t["actual_unit_cost"] = cb, ca
    t["rev_volume"] = ((vtot_a - vtot_b) * share_b * pb).fillna(0.0)
    t["rev_mix"] = ((share_a - share_b) * vtot_a * pb).fillna(0.0)
    t["rev_price"] = ((pa - pb) * va).fillna(0.0)
    t["rev_total"] = t["actual_revenue"] - t["budget_revenue"]
    t["rev_new_or_dropped"] = np.where(valid, 0.0, t["rev_total"])   # no volume on one side: cannot be split
    t["gm_volume"] = ((vtot_a - vtot_b) * share_b * mb).fillna(0.0)
    t["gm_mix"] = ((share_a - share_b) * vtot_a * mb).fillna(0.0)
    t["gm_price"] = t["rev_price"]
    t["gm_cost"] = (-(ca - cb) * va).fillna(0.0)
    t["gm_total"] = (t["actual_revenue"] - t["actual_cost"]) - (t["budget_revenue"] - t["budget_cost"])
    t["gm_new_or_dropped"] = np.where(valid, 0.0, t["gm_total"])
    rev_parts = t[["rev_volume", "rev_mix", "rev_price", "rev_new_or_dropped"]].sum(axis=1)
    gm_parts = t[["gm_volume", "gm_mix", "gm_price", "gm_cost", "gm_new_or_dropped"]].sum(axis=1)
    t["rev_check"] = rev_parts - t["rev_total"]
    t["gm_check"] = gm_parts - t["gm_total"]
    check = {"revenue": float(t["rev_check"].abs().max()) if len(t) else 0.0,
             "gross_margin": float(t["gm_check"].abs().max()) if len(t) else 0.0,
             "products": products, "not_split": [p for p, ok in zip(products, valid) if not ok]}
    return t.reset_index(), check


def ebitda_bridge(variance: pd.DataFrame, pvm_table: pd.DataFrame, line_order: list[str],
                  product_col: str = "entity") -> list[tuple[str, float]]:
    """Budget EBITDA to actual EBITDA in driver steps; the steps add up to the EBITDA variance."""
    products = set(pvm_table["product"])
    steps = [("Sales volume", pvm_table["gm_volume"].sum()), ("Sales mix", pvm_table["gm_mix"].sum()),
             ("Selling price", pvm_table["gm_price"].sum()), ("Cost per unit", pvm_table["gm_cost"].sum())]
    if pvm_table["gm_new_or_dropped"].abs().sum() > 0:
        steps.append(("New or dropped products", pvm_table["gm_new_or_dropped"].sum()))
    in_pvm = variance[product_col].isin(products) if product_col in variance else False
    vol_rev = variance["type"].eq("revenue") & variance["bud_vol"].notna() & in_pvm
    other_rev = variance[variance["type"].eq("revenue") & ~vol_rev]["effect"].sum()
    other_cos = variance[variance["type"].eq("cost_of_sales") & ~in_pvm]["effect"].sum()
    if other_rev:
        steps.append(("Other revenue", other_rev))
    if other_cos:
        steps.append(("Other cost of sales", other_cos))
    opex = variance[variance["type"] == "operating_expense"].groupby("pl_line")["effect"].sum()
    order = {line: i for i, line in enumerate(line_order)}
    for line in sorted(opex.index, key=lambda x: (order.get(x, len(order)), x)):
        steps.append((line, float(opex[line])))
    return [(name, float(value)) for name, value in steps]


# ------------------------------------------------------------------ commentary
class Wording:
    """The commentary templates from the YAML file, compiled once."""

    def __init__(self, path: Path):
        raw = yaml.safe_load(Path(path).read_text(encoding="utf-8"))
        env = Environment(undefined=StrictUndefined, autoescape=False)
        env.filters.update(rs=format_rs, num=lambda v: indian_number(round(v)), pct=format_pct)
        self.words = {k: v for k, v in raw.items() if isinstance(v, dict)}
        self.templates = {k: env.from_string(v) for k, v in raw.items() if isinstance(v, str)}
        needed = {"item", "volume_driver", "price_driver", "join_same", "join_offset", "timing_flag",
                  "recurring_flag", "summary", "summary_driver"}
        missing = needed - set(self.templates)
        if missing or not {"labels", "direction", "timing_words"} <= set(self.words):
            raise SystemExit(f"{Path(path).name}: missing template(s) {', '.join(sorted(missing)) or 'word lists'}")

    def render(self, name: str, **context) -> str:
        return " ".join(self.templates[name].render(**context).split())

    def label(self, effect: float) -> str:
        return self.words["labels"]["favourable" if effect > 0 else "unfavourable"]


def describe_drivers(row: pd.Series, wording: Wording, cfg: dict) -> str:
    """Name the volume and price (or rate) drivers: the ones that caused the variance, then the offsets."""
    if pd.isna(row.get("volume_effect")) or row["variance"] == 0:
        return ""
    revenue = row["type"] == "revenue"
    unit, singular = cfg["volume_unit"], cfg["volume_unit_singular"]
    parts = [
        (row["volume_effect"], wording.render("volume_driver", quantity=row["act_vol"] - row["bud_vol"], unit=unit,
                                              effect=row["volume_effect"])),
        (row["rate_effect"], wording.render("price_driver", change_pct=row["rate_change_pct"], revenue=revenue,
                                            unit_singular=singular, effect=row["rate_effect"])),
    ]
    floor = float(cfg["drivers"]["min_share"]) * abs(row["variance"])
    parts = [p for p in parts if abs(p[0]) >= floor and abs(p[0]) >= 0.5]
    same = sorted([p for p in parts if np.sign(p[0]) == np.sign(row["variance"])], key=lambda p: -abs(p[0]))
    offset = sorted([p for p in parts if np.sign(p[0]) != np.sign(row["variance"])], key=lambda p: -abs(p[0]))
    text = f" {wording.render('join_same')} ".join(p[1] for p in same)
    if offset:
        text += f" {wording.render('join_offset')} " + f" {wording.render('join_same')} ".join(p[1] for p in offset)
    return text


def describe_item(row: pd.Series, wording: Wording, cfg: dict, with_timing: bool) -> str:
    """One sentence for one material line, ending with [reason] for the analyst."""
    kind = "revenue" if row["type"] == "revenue" else "cost"
    up = "up" if row["variance"] > 0 else "down"
    flags = []
    if with_timing and isinstance(row.get("timing_with"), pd.Period):
        other_up = "up" if row["timing_other_variance"] > 0 else "down"
        flags.append(wording.render("timing_flag", amount=row["timing_other_variance"],
                                    other_words=wording.words["timing_words"][kind][other_up],
                                    other_month=row["timing_with"].strftime("%B %Y")))
    if bool(row.get("recurring")):
        flags.append(wording.render("recurring_flag", label=wording.label(row["sign"] * row["month_variance"]),
                                    months=int(row["run_months"]), since=row["run_since"].strftime("%B %Y")))
    return wording.render("item", account=row["account"], entity=row["entity"], variance=row["variance"],
                          pct=None if pd.isna(row["pct"]) else row["pct"],
                          direction=wording.words["direction"][kind][up], label=wording.label(row["effect"]),
                          drivers=describe_drivers(row, wording, cfg), flags=flags)


def commentary_items(variance: pd.DataFrame, wording: Wording, cfg: dict, period: str) -> pd.DataFrame:
    """Material lines only, largest absolute impact first, each with its drafted sentence."""
    material = variance[variance["material"]].copy()
    material = material.sort_values("variance", key=lambda s: -s.abs())
    material["sentence"] = [describe_item(r, wording, cfg, with_timing=(period == "month"))
                            for _, r in material.iterrows()]
    material.insert(0, "rank", range(1, len(material) + 1))
    return material


def executive_summary(head: dict, variance: pd.DataFrame, wording: Wording, label: str) -> str:
    top = variance.reindex(variance["effect"].abs().sort_values(ascending=False).index).head(3)
    phrases = [wording.render("summary_driver", account=r["account"], entity=r["entity"], effect=r["effect"],
                              label=wording.label(r["effect"])) for _, r in top.iterrows()]
    drivers = phrases[0] if len(phrases) == 1 else ", ".join(phrases[:-1]) + " and " + phrases[-1]
    rev, gm = head["revenue"], head["gross_margin"]
    gm_pct_a = gm["actual"] / rev["actual"] * 100 if rev["actual"] else 0.0
    gm_pct_b = gm["budget"] / rev["budget"] * 100 if rev["budget"] else 0.0
    return wording.render("summary", period=label, revenue=rev, gross_margin=gm, ebitda=head["ebitda"],
                          gm_pct_actual=gm_pct_a, gm_pct_budget=gm_pct_b, drivers=drivers)


# ------------------------------------------------------------------ the whole run
@dataclass
class Result:
    report: pd.Period
    fy: pd.PeriodIndex
    labels: dict
    monthly: pd.DataFrame
    variances: dict
    summary: pd.DataFrame
    outlook: pd.DataFrame
    pvm: dict
    pvm_checks: dict
    bridge: list
    items: dict
    exec_summary: dict
    issues: pd.DataFrame
    markdown: str
    files: list = field(default_factory=list)


def analyse(actuals_path: Path, budget_path: Path, cfg: dict, wording: Wording, month: str | None = None) -> Result:
    issues = Issues()
    actuals = load_ledger(Path(actuals_path), cfg, issues)
    budget = load_ledger(Path(budget_path), cfg, issues)
    lines, report, fy = build_lines(actuals, budget, cfg, issues, month)
    line_order = list((cfg.get("pl_lines") or {}).keys())
    monthly = add_flags(lines, report, cfg)
    months = period_months(report, fy)
    labels = {k: period_label(k, m, fy) for k, m in months.items()}
    variances = {k: period_variance(monthly, m, cfg["materiality"][k], report) for k, m in months.items()}
    summary = summary_pl(variances, line_order)
    outlook = outlook_table(lines, report, line_order, bool(cfg["outlook"].get("run_rate", True)))
    product_col = cfg["pvm"].get("product_column", "entity")
    pvm_tables, pvm_checks = {}, {}
    for k in ("month", "ytd"):
        pvm_tables[k], pvm_checks[k] = pvm(monthly, months[k], product_col)
        for p in pvm_checks[k]["not_split"]:
            issues.add("pvm", "", f"{p} has no volume in the budget or the actuals for {labels[k]}",
                       "variance shown as 'new or dropped', not split")
    bridge = ebitda_bridge(variances["ytd"], pvm_tables["ytd"], line_order, product_col)
    items = {k: commentary_items(variances[k], wording, cfg, k) for k in PERIODS}
    execs = {k: executive_summary(headline(summary, k), variances[k], wording, labels[k]) for k in ("month", "ytd")}
    result = Result(report, fy, labels, monthly, variances, summary, outlook, pvm_tables, pvm_checks, bridge,
                    items, execs, issues.frame(), "")
    result.markdown = render_markdown(result, cfg)
    return result


# ------------------------------------------------------------------ outputs
def render_markdown(r: Result, cfg: dict) -> str:
    out = [f"# Variance commentary: {r.labels['month']}", "",
           f"{cfg['report_title']}, {fy_label(r.fy)}. Drafted from the numbers by fixed rules; "
           "replace every [reason] with the explanation before the pack goes out.", "",
           "## Executive summary", "", r.exec_summary["month"], "", r.exec_summary["ytd"], ""]
    for key in PERIODS:
        rule = cfg["materiality"][key]
        items = r.items[key]
        out += [f"## {r.labels[key]}", "",
                f"{len(items)} of {len(r.variances[key])} lines are material (at least {format_rs(rule['abs'])} "
                f"and {rule['pct']}% of budget), largest first.", ""]
        out += [f"{i}. {s}" for i, s in zip(items["rank"], items["sentence"])] or ["No material variances."]
        out.append("")
    o = r.outlook
    out += [f"## Full-year outlook ({fy_label(r.fy)})", "",
            "Outlook = year-to-date actual + budget for the remaining months. "
            "Run-rate = year-to-date actual / year-to-date budget x full-year budget.", "",
            "| P&L line | FY budget | Outlook | vs budget |" + (" Run-rate | vs budget |" if "run_rate" in o else ""),
            "|---|---:|---:|---:|" + ("---:|---:|" if "run_rate" in o else "")]
    for _, row in o.iterrows():
        cells = [row["line"], format_rs(row["fy_budget"]), format_rs(row["outlook"]), format_rs(row["outlook_vs_budget"])]
        if "run_rate" in o:
            cells += [format_rs(row["run_rate"]), format_rs(row["run_rate_vs_budget"])]
        out.append("| " + " | ".join(cells) + " |")
    if len(r.issues):
        out += ["", "## Data issues", "", f"{len(r.issues)} input problem(s) were found; see the Data issues sheet.", ""]
        for _, issue in r.issues.iterrows():
            where = issue["file"] if issue["row"] == "" else f"{issue['file']} row {issue['row']}"
            out.append(f"- {where}: {issue['problem']} ({issue['action']})")
    return "\n".join(out) + "\n"


FILL_HEAD = PatternFill("solid", fgColor="1F4E78")
FILL_FAV = PatternFill("solid", fgColor="DCE6F2")
FILL_ADV = PatternFill("solid", fgColor="FBE3BF")
FILL_TOTAL = PatternFill("solid", fgColor="F2F2F2")
LAKH_FMT = '#,##0.0;-#,##0.0;"-"'
RS_FMT = '#,##0;-#,##0;"-"'
PCT_FMT = '0.0"%";-0.0"%";"-"'


def _header(ws, row: int, names: list[str]) -> None:
    for c, name in enumerate(names, start=1):
        cell = ws.cell(row=row, column=c, value=name)
        cell.font, cell.fill = Font(bold=True, color="FFFFFF"), FILL_HEAD
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _table(ws, df: pd.DataFrame, start: int, formats: dict, widths: dict | None = None) -> int:
    """Write a DataFrame with a styled header; returns the next free row."""
    _header(ws, start, list(df.columns))
    for i, row in enumerate(df.itertuples(index=False), start=start + 1):
        for c, value in enumerate(row, start=1):
            if isinstance(value, float) and math.isnan(value):
                value = None
            elif isinstance(value, (np.floating, np.integer)):
                value = value.item()
            elif isinstance(value, pd.Period):
                value = str(value)
            elif isinstance(value, (np.bool_,)):
                value = bool(value)
            cell = ws.cell(row=i, column=c, value=value)
            fmt = formats.get(df.columns[c - 1])
            if fmt:
                cell.number_format = fmt
    for c, name in enumerate(df.columns, start=1):
        ws.column_dimensions[get_column_letter(c)].width = (widths or {}).get(name, max(11, min(40, len(name) + 3)))
    return start + len(df) + 2


def _fav_rule(ws, ref: str) -> None:
    ws.conditional_formatting.add(ref, CellIsRule(operator="greaterThan", formula=["0.05"], fill=FILL_FAV))
    ws.conditional_formatting.add(ref, CellIsRule(operator="lessThan", formula=["-0.05"], fill=FILL_ADV))


def write_workbook(r: Result, cfg: dict, path: Path) -> None:
    wb = Workbook()

    # Summary P&L, in Rs lakh
    ws = wb.active
    ws.title = "Summary P&L"
    ws["A1"] = f"{cfg['report_title']}: P&L vs budget, {r.labels['month']} ({fy_label(r.fy)})"
    ws["A1"].font = Font(bold=True, size=13)
    ws["A2"] = "Rs lakh. Fav/(Adv) is the effect on profit: positive = favourable, negative = unfavourable."
    ws["A2"].font = Font(italic=True, color="595959")
    names = ["Actual", "Budget", "Variance", "Var %", "Fav/(Adv)", "Prior year"]
    _header(ws, 4, ["P&L line"] + names * 3)
    for p, key in enumerate(PERIODS):
        col = 2 + p * len(names)
        ws.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + len(names) - 1)
        cell = ws.cell(row=3, column=col, value=r.labels[key])
        cell.font, cell.alignment = Font(bold=True, color="1F4E78"), Alignment(horizontal="center")
    for i, row in enumerate(r.summary.itertuples(index=False), start=5):
        row = row._asdict()
        ws.cell(row=i, column=1, value=row["line"])
        for p, key in enumerate(PERIODS):
            values = [row[f"{key}_actual"], row[f"{key}_budget"], row[f"{key}_variance"], row[f"{key}_pct"],
                      row[f"{key}_effect"], row[f"{key}_py"]]
            for j, v in enumerate(values):
                cell = ws.cell(row=i, column=2 + p * len(names) + j)
                if v is not None and not (isinstance(v, float) and math.isnan(v)):
                    cell.value = float(v) if j == 3 else float(v) / 1e5
                cell.number_format = PCT_FMT if j == 3 else LAKH_FMT
        if row["kind"] != "line":
            for c in range(1, 2 + 3 * len(names)):
                ws.cell(row=i, column=c).font = Font(bold=True)
                ws.cell(row=i, column=c).fill = FILL_TOTAL
    last = 4 + len(r.summary)
    for p in range(3):
        letter = get_column_letter(2 + p * len(names) + 4)
        _fav_rule(ws, f"{letter}5:{letter}{last}")
    ws.column_dimensions["A"].width = 28
    for c in range(2, 2 + 3 * len(names)):
        ws.column_dimensions[get_column_letter(c)].width = 10
    ws.freeze_panes = "B5"

    # Variance detail: every cost centre and account for each period
    ws = wb.create_sheet("Variance detail")
    frames = []
    for key in PERIODS:
        v = r.variances[key].copy()
        v.insert(0, "period", r.labels[key])
        frames.append(v)
    detail = pd.concat(frames, ignore_index=True)
    detail["timing_with"] = detail["timing_with"].map(lambda p: str(p) if isinstance(p, pd.Period) else "")
    detail["recurring"] = np.where(detail["recurring"], detail["run_months"].astype(int).astype(str) + " months", "")
    detail["material"] = np.where(detail["material"], "Yes", "")
    detail = detail[["period", "entity", "account", "type", "pl_line", "actual", "budget", "variance", "pct", "effect",
                     "label", "material", "volume_effect", "rate_effect", "timing_with", "recurring"]]
    detail.columns = ["Period", "Cost centre", "Account", "Type", "P&L line", "Actual", "Budget", "Variance",
                      "Var %", "Fav/(Adv)", "Label", "Material", "Volume effect", "Price/rate effect",
                      "Timing pair (month)", "Recurring"]
    rs = {c: RS_FMT for c in ["Actual", "Budget", "Variance", "Fav/(Adv)", "Volume effect", "Price/rate effect"]}
    _table(ws, detail, 1, {**rs, "Var %": PCT_FMT}, {"Period": 30, "Cost centre": 20, "Account": 24, "P&L line": 24})
    _fav_rule(ws, f"J2:J{len(detail) + 1}")
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:P{len(detail) + 1}"

    # Monthly detail: the series behind the timing and recurring flags
    ws = wb.create_sheet("Monthly detail")
    m = r.monthly[["month", "entity", "account", "type", "actual", "budget", "variance", "effect", "timing_with",
                   "run_months"]].copy()
    m["timing_with"] = m["timing_with"].map(lambda p: str(p) if isinstance(p, pd.Period) else "")
    m.columns = ["Month", "Cost centre", "Account", "Type", "Actual", "Budget", "Variance", "Fav/(Adv)",
                 "Timing pair (month)", "Months running same direction"]
    _table(ws, m, 1, {c: RS_FMT for c in ["Actual", "Budget", "Variance", "Fav/(Adv)"]},
           {"Cost centre": 20, "Account": 24})
    _fav_rule(ws, f"H2:H{len(m) + 1}")
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:J{len(m) + 1}"

    # PVM bridge
    ws = wb.create_sheet("PVM bridge")
    notes = [
        "Price-volume-mix (PVM) splits the variance of each product into three parts. Rs, actual minus budget.",
        "Volume: the change in total units sold, valued at each product's budget price and budget share of units.",
        "Mix: selling more of some products and less of others, valued at budget prices. A positive mix means "
        "the sales moved towards higher-priced products.",
        "Price: the change in price per unit times the units actually sold.",
        "Gross margin uses the budget margin per unit for volume and mix, the same price effect, and a cost "
        "effect: the change in cost per unit times actual units (higher cost is negative).",
        "Check = sum of the parts minus the total variance; it must be zero.",
    ]
    row = 1
    for n in notes:
        ws.cell(row=row, column=1, value=n).alignment = Alignment(wrap_text=False)
        row += 1
    row += 1
    for key in ("month", "ytd"):
        t = r.pvm[key]
        ws.cell(row=row, column=1, value=f"Revenue PVM: {r.labels[key]}").font = Font(bold=True, color="1F4E78")
        rev = t[["product", "budget_volume", "actual_volume", "budget_price", "actual_price", "budget_revenue",
                 "actual_revenue", "rev_volume", "rev_mix", "rev_price", "rev_new_or_dropped", "rev_total",
                 "rev_check"]].copy()
        rev.loc[len(rev)] = ["Total"] + [rev[c].sum() if c not in ("budget_price", "actual_price") else np.nan
                                         for c in rev.columns[1:]]
        rev.columns = ["Product", "Budget volume", "Actual volume", "Budget price", "Actual price", "Budget revenue",
                       "Actual revenue", "Volume", "Mix", "Price", "New or dropped", "Total variance", "Check"]
        fmts = {c: RS_FMT for c in rev.columns[1:]}
        fmts.update({"Budget price": "#,##0.00", "Actual price": "#,##0.00", "Check": "0.00"})
        row = _table(ws, rev, row + 1, fmts, {"Product": 26})
        ws.cell(row=row - 1, column=1, value=f"Gross margin PVM: {r.labels[key]}").font = Font(bold=True,
                                                                                               color="1F4E78")
        gm = t[["product", "budget_unit_cost", "actual_unit_cost", "gm_volume", "gm_mix", "gm_price", "gm_cost",
                "gm_new_or_dropped", "gm_total", "gm_check"]].copy()
        gm.loc[len(gm)] = ["Total"] + [gm[c].sum() if "unit_cost" not in c else np.nan for c in gm.columns[1:]]
        gm.columns = ["Product", "Budget cost per unit", "Actual cost per unit", "Volume", "Mix", "Price",
                      "Cost per unit", "New or dropped", "Total variance", "Check"]
        fmts = {c: RS_FMT for c in gm.columns[1:]}
        fmts.update({"Budget cost per unit": "#,##0.00", "Actual cost per unit": "#,##0.00", "Check": "0.00"})
        row = _table(ws, gm, row, fmts, {"Product": 26}) + 1
    ws.cell(row=row, column=1, value=f"EBITDA bridge: {r.labels['ytd']}").font = Font(bold=True, color="1F4E78")
    ytd = headline(r.summary, "ytd")["ebitda"]
    bridge = pd.DataFrame([("Budget EBITDA", ytd["budget"])] + r.bridge + [("Actual EBITDA", ytd["actual"])],
                          columns=["Step", "Rs"])
    bridge.loc[len(bridge)] = ["Check (budget + steps - actual)", ytd["budget"] + sum(v for _, v in r.bridge)
                               - ytd["actual"]]
    _table(ws, bridge, row + 1, {"Rs": RS_FMT}, {"Step": 26})

    # Commentary
    ws = wb.create_sheet("Commentary")
    frames = []
    for key in PERIODS:
        it = r.items[key]
        frames.append(pd.DataFrame({"Period": r.labels[key], "Rank": it["rank"], "Cost centre": it["entity"],
                                    "Account": it["account"], "Fav/(Adv) Rs": it["effect"],
                                    "Drafted commentary": it["sentence"], "Analyst comment": ""}))
    summary_rows = pd.DataFrame({"Period": [r.labels["month"], r.labels["ytd"]], "Rank": [0, 0],
                                 "Cost centre": "All", "Account": "Executive summary", "Fav/(Adv) Rs": np.nan,
                                 "Drafted commentary": [r.exec_summary["month"], r.exec_summary["ytd"]],
                                 "Analyst comment": ""})
    com = pd.concat([summary_rows] + frames, ignore_index=True)
    _table(ws, com, 1, {"Fav/(Adv) Rs": RS_FMT}, {"Period": 28, "Rank": 6, "Cost centre": 20, "Account": 24,
                                                   "Fav/(Adv) Rs": 13, "Drafted commentary": 90,
                                                   "Analyst comment": 45})
    for row in ws.iter_rows(min_row=2, min_col=6, max_col=7):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    _fav_rule(ws, f"E2:E{len(com) + 1}")
    ws.freeze_panes = "A2"

    # Outlook
    ws = wb.create_sheet("Outlook")
    o = r.outlook.drop(columns=["kind", "sign"]).copy()
    for c in o.columns[1:]:
        o[c] = o[c] / 1e5
    o.columns = [c.replace("_", " ").capitalize() for c in o.columns]
    o = o.rename(columns={"Line": "P&L line (Rs lakh)", "Ytd actual": "YTD actual", "Ytd budget": "YTD budget",
                          "Fy budget": "FY budget", "Outlook": "Outlook (YTD actual + remaining budget)",
                          "Run rate": "Run-rate", "Run rate vs budget": "Run-rate vs budget"})
    _table(ws, o, 1, {c: LAKH_FMT for c in o.columns[1:]}, {"P&L line (Rs lakh)": 28})

    # Data issues
    ws = wb.create_sheet("Data issues")
    issues = r.issues if len(r.issues) else pd.DataFrame([{"file": "", "row": "", "problem": "No problems found",
                                                          "action": ""}])
    _table(ws, issues, 1, {}, {"file": 14, "row": 10, "problem": 80, "action": 40})

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def _style(ax) -> None:
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.spines["left"].set_color(GREY)
    ax.spines["bottom"].set_color(GREY)
    ax.tick_params(colors=GREY)


def chart_bridge(r: Result, path: Path) -> None:
    """Waterfall from budget EBITDA to actual EBITDA, year to date, in Rs lakh."""
    ytd = headline(r.summary, "ytd")["ebitda"]
    steps = [(n, v) for n, v in r.bridge if abs(v) >= 0.5]
    names = [textwrap.fill(n, 11) for n in ["Budget EBITDA"] + [n for n, _ in steps] + ["Actual EBITDA"]]
    fig, ax = plt.subplots(figsize=(11, 5.8))
    level = ytd["budget"] / 1e5
    ax.bar(0, level, color=NAVY, width=0.65)
    ax.text(0, level, f"{level:,.1f}", ha="center", va="bottom", fontsize=9, color=GREY)
    for i, (_, value) in enumerate(steps, start=1):
        v = value / 1e5
        bottom = level if v >= 0 else level + v
        ax.bar(i, abs(v), bottom=bottom, color=LIGHT_BLUE if v >= 0 else AMBER, width=0.65)
        ax.text(i, bottom + abs(v), f"{v:+,.1f}", ha="center", va="bottom", fontsize=9, color=GREY)
        ax.plot([i - 0.675, i - 0.325], [level, level], color=GREY, lw=0.6)
        level += v
    end = len(steps) + 1
    ax.bar(end, ytd["actual"] / 1e5, color=NAVY, width=0.65)
    ax.text(end, ytd["actual"] / 1e5, f"{ytd['actual'] / 1e5:,.1f}", ha="center", va="bottom", fontsize=9,
            color=GREY)
    ax.set_xticks(range(len(names)), names, fontsize=8.5)
    ax.set_ylabel("Rs lakh", color=GREY)
    # a bridge is about the steps, so the axis starts below the lowest point (and the chart says so)
    levels = np.cumsum([ytd["budget"]] + [v for _, v in steps]) / 1e5
    top, lowest = max(levels.max(), ytd["actual"] / 1e5), min(levels.min(), ytd["actual"] / 1e5)
    span = max(top - lowest, abs(top) * 0.02, 1.0)
    unit = 10 ** math.floor(math.log10(span))
    low = math.floor((lowest - 1.5 * span) / unit) * unit
    low = 0.0 if low < 0 <= lowest else low
    ax.set_ylim(low, top + 0.35 * span)
    worst = min(steps, key=lambda s: s[1]) if steps else ("none", 0)
    _style(ax)
    ax.set_title(f"{r.labels['ytd']}: EBITDA {format_rs(ytd['actual'])} against a budget of {format_rs(ytd['budget'])}"
                 f"\nThe biggest gap is {worst[0].lower()} ({format_rs(abs(worst[1]))} unfavourable)",
                 loc="left", fontsize=12, color="black")
    fig.text(0.01, 0.01, f"Rs lakh. Blue = favourable, amber = unfavourable. The axis starts at {low:,.0f}, not zero. "
             "Sales volume, mix, price and cost per unit come from the gross-margin PVM split.",
             fontsize=8.5, color=GREY)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(path, dpi=120)
    plt.close(fig)


def chart_heatmap(r: Result, path: Path) -> None:
    """Effect on EBITDA by cost centre and month, in Rs lakh."""
    grid = r.monthly.pivot_table(index="entity", columns="month", values="effect", aggfunc="sum") / 1e5
    grid = grid.loc[grid.sum(axis=1).sort_values().index]
    # colour scale capped at the 95th percentile, so one very large month does not wash out the rest
    limit = max(1.0, float(np.nanpercentile(np.abs(grid.to_numpy()), 95)))
    cmap = LinearSegmentedColormap.from_list("fav", [AMBER, "#FFFFFF", NAVY])
    fig, ax = plt.subplots(figsize=(11, 0.48 * len(grid) + 1.9))
    ax.imshow(grid.to_numpy(), cmap=cmap, vmin=-limit, vmax=limit, aspect="auto")
    for (i, j), value in np.ndenumerate(grid.to_numpy()):
        dark = abs(value) > 0.55 * limit
        ax.text(j, i, f"{value:+.1f}", ha="center", va="center", fontsize=8.5,
                color="white" if dark else "black")
    ax.set_xticks(range(grid.shape[1]), [m.strftime("%b %y") for m in grid.columns], fontsize=9)
    ax.set_yticks(range(grid.shape[0]), grid.index, fontsize=9)
    for side in ("top", "right", "left", "bottom"):
        ax.spines[side].set_visible(False)
    ax.tick_params(length=0, colors=GREY)
    worst = grid.sum(axis=1).idxmin()
    ax.set_title(f"{worst} is the largest drag on EBITDA year to date "
                 f"({format_rs(abs(grid.loc[worst].sum()) * 1e5)} unfavourable)",
                 loc="left", fontsize=12)
    fig.text(0.01, 0.01, "Effect on EBITDA, Rs lakh: blue = favourable, amber = unfavourable. "
             "Cost centres sorted by year-to-date total, worst first.", fontsize=8.5, color=GREY)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(path, dpi=120)
    plt.close(fig)


def write_outputs(r: Result, cfg: dict, outdir: Path, charts: bool = True) -> list[Path]:
    outdir.mkdir(parents=True, exist_ok=True)
    files = [outdir / "variance_report.xlsx", outdir / "commentary.md"]
    write_workbook(r, cfg, files[0])
    files[1].write_text(r.markdown, encoding="utf-8")
    if charts:
        files += [outdir / "ebitda_bridge.png", outdir / "variance_heatmap.png"]
        chart_bridge(r, files[2])
        chart_heatmap(r, files[3])
    r.files = files
    return files


def print_report(r: Result, cfg: dict) -> None:
    print(f"{cfg['report_title']}: {r.labels['month']} close, {fy_label(r.fy)}")
    print(f"Input problems reported: {len(r.issues)}")
    print()
    print(f"{'Rs lakh':<26}{'Month act':>10}{'budget':>9}{'var':>8}  {'YTD act':>9}{'budget':>9}{'var':>8}")
    for _, row in r.summary.iterrows():
        print(f"{row['line']:<26}{row['month_actual'] / 1e5:>10.1f}{row['month_budget'] / 1e5:>9.1f}"
              f"{row['month_effect'] / 1e5:>+8.1f}  {row['ytd_actual'] / 1e5:>9.1f}{row['ytd_budget'] / 1e5:>9.1f}"
              f"{row['ytd_effect'] / 1e5:>+8.1f}")
    print("(var = effect on profit: + favourable, - unfavourable)")
    print()
    for key in PERIODS:
        print(f"Material lines, {r.labels[key]}: {len(r.items[key])} of {len(r.variances[key])}")
    for key in ("month", "ytd"):
        c = r.pvm_checks[key]
        print(f"PVM check, {r.labels[key]}: largest gap between parts and total = "
              f"revenue Rs {c['revenue']:.6f}, gross margin Rs {c['gross_margin']:.6f}")
    print()
    print(r.exec_summary["month"])
    print()
    for i, s in zip(r.items["month"]["rank"], r.items["month"]["sentence"]):
        print(f"{i}. {s}")
    print()
    for f in r.files:
        print(f"Written: {f.relative_to(f.parents[1]) if len(f.parents) > 1 else f}")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Budget variance analysis with drafted commentary.")
    parser.add_argument("--config", default=str(HERE / "config.yaml"), help="YAML settings (default: config.yaml)")
    parser.add_argument("--actuals", help="actuals CSV (default: from the config)")
    parser.add_argument("--budget", help="budget CSV (default: from the config)")
    parser.add_argument("--template", help="commentary wording YAML (default: from the config)")
    parser.add_argument("--month", help="month to report, e.g. 2026-10 (default: latest month in the actuals)")
    parser.add_argument("--output", help="output folder (default: from the config)")
    parser.add_argument("--no-charts", action="store_true", help="skip the PNG charts")
    parser.add_argument("--quiet", action="store_true", help="do not log each input problem")
    args = parser.parse_args(argv)
    logging.basicConfig(level=logging.ERROR if args.quiet else logging.WARNING, format="%(levelname)s %(message)s")

    config_path = Path(args.config)
    cfg = load_config(config_path if config_path.exists() else None)
    files = cfg["files"]
    actuals = Path(args.actuals) if args.actuals else resolve(cfg, files["actuals"])
    budget = Path(args.budget) if args.budget else resolve(cfg, files["budget"])
    template = Path(args.template) if args.template else resolve(cfg, files["template"])
    outdir = Path(args.output) if args.output else resolve(cfg, files["output"])
    for p in (actuals, budget, template):
        if not p.exists():
            print(f"File not found: {p}", file=sys.stderr)
            return 1

    result = analyse(actuals, budget, cfg, Wording(template), args.month)
    write_outputs(result, cfg, outdir, charts=not args.no_charts)
    print_report(result, cfg)
    return 0


if __name__ == "__main__":
    sys.exit(main())
