import openpyxl
import pandas as pd
import pytest

import synthetic
from conftest import fake_fred, fake_prices
from evpipe import xbrl
from evpipe.mapping import load_item_map, standardize
from evpipe.pipeline import load_macro, run_company, tag_report
from evpipe.quality import run_checks


@pytest.fixture
def result(project, edgar, db):
    macro = load_macro(project, db, fetcher=fake_fred)
    return run_company("TSTR", project, edgar, db, macro=macro, price_fetcher=fake_prices)


def _val(li, item, fy):
    return li[(li["item"] == item) & (li["fiscal_year"] == fy)]["value"].iloc[0]


def test_years_and_core_values(result):
    li = result.line_items
    assert result.years == list(range(2015, 2025))
    assert _val(li, "revenue", 2024) == synthetic.financials(2024)["rev"]
    assert _val(li, "revenue", 2016) == synthetic.financials(2016)["rev"]   # old SalesRevenueNet tag
    assert _val(li, "revenue", 2021) == synthetic.financials(2021)["rev"] + 5e6  # restated value
    assert _val(li, "capex", 2024) == -synthetic.financials(2024)["capex"]      # outflow negative


def test_every_reported_number_is_traceable(result):
    rep = result.line_items[result.line_items["method"] == "reported"]
    assert rep["tag"].notna().all() and rep["accn"].notna().all()
    assert rep["source_url"].str.startswith("https://www.sec.gov/Archives/edgar/data/999999/").all()
    der = result.line_items[result.line_items["method"] == "derived"]
    assert der["derivation"].notna().all()


def test_split_adjusted_shares_consistent(result):
    li = result.line_items
    s2016 = _val(li, "shares_diluted", 2016)       # from a pre-split filing -> x50
    s2024 = _val(li, "shares_diluted", 2024)
    assert s2016 == synthetic.financials(2016)["shares"] * 50
    assert s2024 == synthetic.financials(2024)["shares"] * 50
    eps16 = _val(li, "eps_diluted", 2016)
    ni16 = _val(li, "net_income", 2016)
    assert abs(eps16 - ni16 / s2016) < 0.01


def test_derived_items(result):
    li = result.line_items
    fy = 2024
    d = synthetic.financials(fy)
    tl = li[(li["item"] == "total_liabilities") & (li["fiscal_year"] == fy)].iloc[0]
    assert tl["method"] == "derived"
    assert tl["value"] == d["cl"] + d["ltd"]
    assert _val(li, "fcf", fy) == d["cfo"] - d["capex"]
    assert _val(li, "ebitda", fy) == d["op"] + d["da"]
    assert _val(li, "net_debt", fy) == d["cur_debt"] + d["ltd"] - d["cash"]


def test_qc_clean_company_has_no_fail(result):
    qc = result.qc
    assert result.qc_summary["FAIL"] == 0, qc[qc["status"] == "FAIL"]
    checks = set(qc.loc[qc["status"] == "PASS", "check"])
    assert "BS: Total assets = Total liabilities & equity" in checks
    assert "CF: CFO + CFI + CFF + FX = Net change in cash" in checks
    assert "IS: Diluted EPS ~ NI / diluted shares" in checks
    assert any(qc["check"] == "Share-basis change (split)")


def test_qc_catches_broken_balance_sheet(project, edgar):
    facts = xbrl.facts_to_frame(synthetic.build())
    annual = xbrl.annual_facts(facts, ["10-K"], (340, 380))
    cal = xbrl.fiscal_calendar(annual).tail(5)
    dd = xbrl.dedupe(annual)
    mask = (dd["tag"] == "Assets") & (dd["end"] == cal["period_end"].iloc[-1])
    dd.loc[mask, "val"] += 50e6
    im = load_item_map(project["_paths"]["line_items"])
    li, cand = standardize(dd, cal, im, ticker="TSTR", cik=synthetic.CIK)
    qc = run_checks(li, cand, im, "TSTR", project["qc"], 5)
    fails = qc[qc["status"] == "FAIL"]
    assert "BS: Total assets = Total liabilities & equity" in set(fails["check"])


def test_missing_required_item_flagged(project):
    facts = xbrl.facts_to_frame(synthetic.build())
    facts = facts[facts["tag"] != "IncomeTaxExpenseBenefit"]
    annual = xbrl.annual_facts(facts, ["10-K"], (340, 380))
    cal = xbrl.fiscal_calendar(annual).tail(3)
    im = load_item_map(project["_paths"]["line_items"])
    li, cand = standardize(xbrl.dedupe(annual), cal, im, ticker="TSTR", cik=synthetic.CIK)
    qc = run_checks(li, cand, im, "TSTR", project["qc"], 3)
    assert (qc["check"] == "Missing required: income_tax").sum() == 3


def test_overrides_manual_value(project, edgar, db):
    ov = project["_paths"]["overrides_dir"] / "TSTR.yaml"
    ov.write_text("manual:\n  rnd:\n    2024:\n      value: 7000000\n      source: '10-K p.1'\n")
    res = run_company("TSTR", project, edgar, db, skip_market=True)
    r = res.line_items[(res.line_items["item"] == "rnd") & (res.line_items["fiscal_year"] == 2024)].iloc[0]
    assert r["method"] == "manual" and r["value"] == 7e6 and "10-K p.1" in r["source"]


def test_database_contents(result, db):
    n = db.query("SELECT count(*) n FROM line_items WHERE ticker='TSTR'")["n"][0]
    assert n == len(result.line_items)
    assert db.query("SELECT count(*) n FROM raw_facts")["n"][0] > 500
    wide = db.query("SELECT * FROM v_financials_wide WHERE ticker='TSTR'")
    assert len(wide) == 10 and "revenue" in wide.columns
    m = db.query("SELECT metric FROM market_data WHERE ticker='TSTR' AND fiscal_year IS NULL")
    assert {"share_price", "shares_outstanding", "market_cap"} <= set(m["metric"])
    assert db.query("SELECT count(*) n FROM macro_series WHERE series_id='DGS10'")["n"][0] > 1000


def test_rerun_replaces_rows(result, project, edgar, db):
    run_company("TSTR", project, edgar, db, skip_market=True)
    n = db.query("SELECT count(*) n FROM line_items WHERE ticker='TSTR'")["n"][0]
    assert n == len(result.line_items)


def test_excel_layout(result):
    wb = openpyxl.load_workbook(result.excel_path)
    assert wb.sheetnames == ["Cover", "IS", "BS", "CF", "Supplemental", "Market", "Macro", "QC", "Data",
                             "Candidates"]
    ws = wb["IS"]
    assert ws["A5"].value == "key" and ws["C5"].value == "FY2015" and ws["L5"].value == "FY2024"
    keys = {ws.cell(r, 1).value: r for r in range(7, ws.max_row + 1)}
    rev = ws.cell(keys["revenue"], 12)
    assert rev.value == pytest.approx(synthetic.financials(2024)["rev"] / 1e6)
    assert rev.font.color.rgb.endswith("0000FF") and "accn" in rev.comment.text
    # derived lines are live Excel formulas
    sup = wb["Supplemental"]
    skeys = {sup.cell(r, 1).value: r for r in range(7, sup.max_row + 1)}
    f = sup.cell(skeys["fcf"], 12).value
    assert f.startswith("='CF'!L") and "+'CF'!L" in f
    bs = wb["BS"]
    bkeys = {bs.cell(r, 1).value: r for r in range(7, bs.max_row + 1)}
    assert str(bs.cell(bkeys["total_liabilities"], 12).value).startswith("=")
    assert wb["Data"].tables["tbl_data"].ref.startswith("A1:")


def test_tag_report(project, edgar):
    path = tag_report("TSTR", project, edgar)
    df = pd.read_excel(path)
    row = df[df["tag"] == "SalesRevenueNet"].iloc[0]
    assert "revenue#" in row["mapped_to"]
