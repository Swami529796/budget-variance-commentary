"""Tests for variance_commentary.py. Run with: python -m pytest"""
import sys
from pathlib import Path

import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

import variance_commentary as vc  # noqa: E402

WORDING = vc.Wording(ROOT / "templates" / "commentary.yaml")


def small_config(**extra):
    cfg = vc.load_config(None)
    cfg["pl_lines"] = {"Revenue": ["Sales"], "Rent": ["Rent"]}
    cfg["materiality"]["month"] = {"abs": 100_000, "pct": 5}
    cfg.update(extra)
    return cfg


def write_csv(path, rows, prior_year=False):
    cols = ["month", "cost_centre", "account", "account_type", "amount"] + (["prior_year"] if prior_year else [])
    pd.DataFrame(rows, columns=cols).to_csv(path, index=False)
    return path


def test_indian_number_formatting():
    assert vc.indian_number(1234567) == "12,34,567"
    assert vc.indian_number(123456789) == "12,34,56,789"
    assert vc.indian_number(999) == "999"
    assert vc.indian_number(-100000) == "-1,00,000"
    assert vc.format_rs(12_300_000) == "Rs 1.23 crore"
    assert vc.format_rs(1_240_000) == "Rs 12.4 lakh"
    assert vc.format_rs(85_000) == "Rs 85,000"
    assert vc.format_rs(-1_750_000) == "-Rs 17.5 lakh"
    assert vc.format_rs(9_999_999) == "Rs 1.00 crore"        # 99.99 lakh rounds up, so it is shown in crore


def test_sign_convention_revenue_versus_cost(tmp_path):
    # revenue Rs 10 lakh above budget is good; rent Rs 2 lakh over budget is bad
    actuals = write_csv(tmp_path / "a.csv", [("2026-04", "Shop", "Sales", "revenue", 11_000_000),
                                             ("2026-04", "Office", "Rent", "opex", 1_200_000)])
    budget = write_csv(tmp_path / "b.csv", [("2026-04", "Shop", "Sales", "revenue", 10_000_000),
                                            ("2026-04", "Office", "Rent", "operating_expense", 1_000_000)])
    r = vc.analyse(actuals, budget, small_config(), WORDING)
    v = r.variances["month"].set_index("account")
    assert v.loc["Sales", "variance"] == 1_000_000 and v.loc["Sales", "label"] == "Favourable"
    assert v.loc["Rent", "variance"] == 200_000 and v.loc["Rent", "label"] == "Unfavourable"
    assert v.loc["Rent", "effect"] == -200_000
    ebitda = r.summary.set_index("line").loc["EBITDA"]
    assert ebitda["month_effect"] == 800_000
    sentences = " ".join(r.items["month"]["sentence"])
    assert "Sales (Shop) is Rs 10.0 lakh (10.0%) above budget, favourable." in sentences
    assert "Rent (Office) is Rs 2.0 lakh (20.0%) over budget, unfavourable." in sentences


def test_bad_rows_are_reported_not_dropped_silently(tmp_path):
    actuals = write_csv(tmp_path / "a.csv", [("2026-04", "Shop", "Sales", "revenue", 11_000_000),
                                             ("2026-04", "Office", "Rent", "capex", 1_200_000),
                                             ("2026-04", "Office", "Rent", "opex", "abc")])
    budget = write_csv(tmp_path / "b.csv", [("2026-04", "Shop", "Sales", "revenue", 10_000_000)])
    r = vc.analyse(actuals, budget, small_config(), WORDING)
    problems = " | ".join(r.issues["problem"])
    assert "account type 'capex' is not one of" in problems
    assert "amount 'abc' is not a number" in problems
    assert (r.issues["action"] == "row skipped").sum() == 2
    assert "Rent" not in set(r.variances["month"]["account"])


def test_materiality_needs_both_the_rupee_and_the_percent_test():
    rule = {"abs": 500_000, "pct": 5}
    assert not vc.is_material(600_000, 20_000_000, rule)    # Rs 6 lakh but only 3% of budget
    assert not vc.is_material(100_000, 500_000, rule)       # 20% of budget but only Rs 1 lakh
    assert vc.is_material(600_000, 5_000_000, rule)         # Rs 6 lakh and 12%
    assert vc.is_material(-600_000, 5_000_000, rule)        # an under-spend counts the same way
    assert vc.is_material(600_000, 0, rule)                 # unbudgeted: only the rupee test applies


def test_pvm_parts_add_up_exactly_to_the_variance():
    # product A: 100 -> 150 units, price 10 -> 11, unit cost 6 -> 6.50
    # product B: 100 -> 50 units, price 20 -> 20, unit cost 10 -> 10
    rows = [("A", "Sales", "revenue", 1650, 1000, 150, 100), ("A", "Cost", "cost_of_sales", 975, 600, None, None),
            ("B", "Sales", "revenue", 1000, 2000, 50, 100), ("B", "Cost", "cost_of_sales", 500, 1000, None, None)]
    monthly = pd.DataFrame(rows, columns=["entity", "account", "type", "actual", "budget", "act_vol", "bud_vol"])
    month = pd.Period("2026-04", "M")
    monthly["month"] = month
    t, check = vc.pvm(monthly, [month])
    t = t.set_index("product")
    # total units unchanged, so no volume effect; the shift to cheaper A is a negative mix
    assert t["rev_volume"].abs().sum() == pytest.approx(0)
    assert t.loc["A", "rev_mix"] == pytest.approx(500) and t.loc["B", "rev_mix"] == pytest.approx(-1000)
    assert t.loc["A", "rev_price"] == pytest.approx(150)
    assert t["rev_total"].sum() == pytest.approx(-350)
    assert t.loc["A", "gm_cost"] == pytest.approx(-75)
    assert t["gm_total"].sum() == pytest.approx(-225)
    assert check["revenue"] < 1e-9 and check["gross_margin"] < 1e-9


def test_timing_and_recurring_flags():
    months = pd.period_range("2026-04", periods=6, freq="M")
    lines = pd.DataFrame({
        "month": list(months) * 3,
        "entity": ["Mkt"] * 6 + ["Plant"] * 6 + ["Sales"] * 6,
        "account": ["Ads"] * 6 + ["Power"] * 6 + ["Travel"] * 6,
        "budget": [1_000_000.0] * 18,
        # Ads: +6 lakh then -5.5 lakh (timing). Power: +3 lakh for four months. Travel: +6 then -2 (not timing)
        "actual": [1_000_000, 1_000_000, 1_600_000, 450_000, 1_000_000, 1_000_000,
                   1_000_000, 1_000_000, 1_300_000, 1_300_000, 1_300_000, 1_300_000,
                   1_000_000, 1_600_000, 800_000, 1_000_000, 1_000_000, 1_000_000],
        "sign": [-1.0] * 18,
    })
    flagged = vc.add_flags(lines, months[-1], vc.load_config(None)).set_index(["account", "month"])
    assert flagged.loc[("Ads", months[3]), "timing_with"] == months[2]
    assert flagged.loc[("Ads", months[2]), "timing_with"] == months[3]
    assert pd.isna(flagged.loc[("Travel", months[2]), "timing_with"])
    power = flagged.loc[("Power", months[-1])]
    assert power["recurring"] and power["run_months"] == 4 and power["run_since"] == months[2]
    assert not flagged.loc[("Power", months[3]), "recurring"]        # only two months running at that point


def test_commentary_sentence_names_the_drivers():
    row = pd.Series({
        "entity": "Namkeen", "account": "Sales revenue", "type": "revenue", "sign": 1.0,
        "budget": 14_000_000.0, "actual": 13_525_960.0, "variance": -474_040.0, "pct": -474_040 / 14_000_000 * 100,
        "effect": -474_040.0, "act_vol": 18_760.0, "bud_vol": 20_000.0,
        "volume_effect": -1_240 * 700.0, "rate_effect": 21 * 18_760.0, "rate_change_pct": 3.0,
        "timing_with": None, "timing_other_variance": float("nan"), "recurring": True, "run_months": 3,
        "run_since": pd.Period("2026-09", "M"), "month_variance": -474_040.0,
    })
    cfg = vc.load_config(ROOT / "config.yaml")
    assert vc.describe_item(row, WORDING, cfg, with_timing=True) == (
        "Sales revenue (Namkeen) is Rs 4.7 lakh (3.4%) below budget, unfavourable: volume 1,240 cases below "
        "budget (Rs 8.7 lakh) partly offset by a 3.0% higher price (Rs 3.9 lakh). "
        "Unfavourable for 3 months running, since September 2026. [reason]")


def test_sample_data_end_to_end(tmp_path):
    cfg = vc.load_config(ROOT / "config.yaml")
    r = vc.analyse(ROOT / "data" / "actuals.csv", ROOT / "data" / "budget.csv", cfg, WORDING)
    assert str(r.report) == "2026-11"
    month = r.items["month"].set_index(["entity", "account"])["sentence"]

    # price up, volume down on Namkeen: both drivers named, volume first
    namkeen = month[("Namkeen", "Sales revenue")]
    assert "below budget, unfavourable: volume 2,640 cases below budget" in namkeen
    assert "partly offset by a 3.0% higher price" in namkeen
    # the marketing overspend in October reverses in November
    ads = month[("Marketing", "Advertising & promotion")]
    assert "under budget, favourable" in ads
    assert "Likely timing: it reverses a Rs 18.0 lakh overspend in October 2026." in ads
    # the utilities overrun is recurring
    assert "Unfavourable for 6 months running, since June 2026." in month[("Plant Operations", "Power & fuel")]
    # immaterial: big in rupees but small in %, and big in % but small in rupees
    for key in [("Biscuits", "Sales revenue"), ("Finance & IT", "Software licences")]:
        assert key not in month.index
        v = r.variances["month"].set_index(["entity", "account"]).loc[key]
        assert abs(v["variance"]) > 0 and not v["material"]
    assert all(s.endswith("[reason]") for s in month)
    effects = r.items["month"]["variance"].abs().tolist()
    assert effects == sorted(effects, reverse=True)

    # PVM and the bridge add up
    assert r.pvm_checks["ytd"]["revenue"] < 0.01 and r.pvm_checks["ytd"]["gross_margin"] < 0.01
    ebitda = r.summary.set_index("line").loc["EBITDA"]
    assert sum(v for _, v in r.bridge) == pytest.approx(ebitda["ytd_variance"], abs=0.01)
    # outlook = YTD actual + remaining budget
    o = r.outlook.set_index("line").loc["EBITDA"]
    assert o["outlook"] == pytest.approx(o["ytd_actual"] + o["remaining_budget"])

    # the planted input problems are reported
    assert len(r.issues) == 3

    files = vc.write_outputs(r, cfg, tmp_path, charts=True)
    assert all(f.exists() for f in files)
    from openpyxl import load_workbook
    wb = load_workbook(files[0], read_only=True)
    assert {"Summary P&L", "Variance detail", "PVM bridge", "Commentary"} <= set(wb.sheetnames)
    rows = list(wb["Commentary"].iter_rows(values_only=True))
    assert rows[0][-1] == "Analyst comment" and all(row[-1] in (None, "") for row in rows[1:])
    wb.close()
