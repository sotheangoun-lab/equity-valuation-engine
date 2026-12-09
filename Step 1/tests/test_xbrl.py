import pandas as pd

import synthetic
from evpipe import xbrl

FORMS = ["10-K", "10-K/A"]


def _annual():
    return xbrl.annual_facts(xbrl.facts_to_frame(synthetic.build()), FORMS, (340, 380))


def test_quarterly_facts_excluded():
    a = _annual()
    dur = a[a["start"].notna()]
    assert dur["duration_days"].between(340, 380).all()


def test_fiscal_year_labels_follow_filing_fy_not_end_date():
    cal = xbrl.fiscal_calendar(_annual())
    row = cal[cal["fiscal_year"] == 2024].iloc[0]
    # FY2024 ends early Feb 2025 (retailer convention, like Home Depot)
    assert row["period_end"] == pd.Timestamp(synthetic.fy_end(2024))
    assert row["period_end"].year == 2025
    assert row["primary_accn"] == synthetic.accn(2024)
    # comparatives-only years (before first filing) get fallback labels without collisions
    assert list(cal["fiscal_year"]) == list(range(2013, 2025))


def test_53_week_year_is_annual():
    cal = xbrl.fiscal_calendar(_annual())
    days = (cal["period_end"] - cal["period_start"]).dt.days + 1
    assert set(days) <= {364, 371}
    assert 371 in set(days)


def test_dedupe_latest_vs_original():
    a = _annual()
    end = pd.Timestamp(synthetic.fy_end(2021))
    tag = "RevenueFromContractWithCustomerExcludingAssessedTax"
    latest = xbrl.dedupe(a, "latest")
    orig = xbrl.dedupe(a, "original")
    pick = lambda d: d[(d["tag"] == tag) & (d["end"] == end) & d["start"].notna()]["val"].iloc[0]  # noqa: E731
    base = synthetic.financials(2021)["rev"]
    assert pick(latest) == base + 5e6
    assert pick(orig) == base
    assert latest[(latest["tag"] == tag) & (latest["end"] == end) & latest["start"].notna()]["restated"].iloc[0]


def test_split_detection():
    factors, events = xbrl.detect_splits(_annual())
    assert len(events) == 1 and events[0]["ratio"] == 50
    assert factors[synthetic.accn(2024)] == 1.0
    assert factors[synthetic.accn(2023)] == 1.0
    assert factors[synthetic.accn(2022)] == 50
    assert factors[synthetic.accn(2016)] == 50


def test_no_split_when_none():
    a = xbrl.annual_facts(xbrl.facts_to_frame(synthetic.build(split=False)), FORMS, (340, 380))
    factors, events = xbrl.detect_splits(a)
    assert events == [] and set(factors.values()) == {1.0}


def test_mislabelled_fy_does_not_drop_a_year():
    cf = synthetic.build()
    # FY2019 10-K wrongly tagged fy=2020 (so two filings claim FY2020)
    for tag in cf["facts"]["us-gaap"].values():
        for recs in tag["units"].values():
            for r in recs:
                if r["accn"] == synthetic.accn(2019):
                    r["fy"] = 2020
    a = xbrl.annual_facts(xbrl.facts_to_frame(cf), FORMS, (340, 380))
    cal = xbrl.fiscal_calendar(a)
    assert list(cal["fiscal_year"]) == list(range(2013, 2025))
    assert cal.set_index("fiscal_year").loc[2019, "period_end"] == pd.Timestamp(synthetic.fy_end(2019))


def _retag(cf, fn):
    for tax in cf["facts"].values():
        for tag in tax.values():
            for recs in tag["units"].values():
                for r in recs:
                    r["fy"] = fn(r["accn"], r["fy"])
    return xbrl.annual_facts(xbrl.facts_to_frame(cf), FORMS, (340, 380))


def test_older_filings_on_a_different_fy_convention_are_relabelled():
    # TJX-style: filings up to FY2020 tagged one year behind the company's current naming
    # (end-year naming in the latest 10-K) -> labels must follow the latest convention, no gap.
    old = {synthetic.accn(y) for y in range(2013, 2021)}
    a = _retag(synthetic.build(), lambda accn, fy: fy if accn in old else fy + 1)
    cal = xbrl.fiscal_calendar(a)
    assert list(cal["fiscal_year"]) == list(range(2014, 2026))
    assert (cal["fiscal_year"] == cal["period_end"].dt.year).all()


def test_middle_filings_with_wrong_fy_do_not_create_gap():
    # KR-style: two filings mid-history tagged one year ahead, latest one correct.
    bad = {synthetic.accn(2022), synthetic.accn(2023)}
    a = _retag(synthetic.build(), lambda accn, fy: fy + 1 if accn in bad else fy)
    cal = xbrl.fiscal_calendar(a)
    assert list(cal["fiscal_year"]) == list(range(2013, 2025))
    assert cal.set_index("fiscal_year").loc[2023, "period_end"] == pd.Timestamp(synthetic.fy_end(2023))


def test_fy_offset_override():
    cal = xbrl.fiscal_calendar(_annual(), fy_offset=0)
    assert (cal["fiscal_year"] == cal["period_end"].dt.year).all()
