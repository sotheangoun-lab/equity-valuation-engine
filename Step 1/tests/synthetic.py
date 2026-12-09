"""Build a synthetic SEC companyfacts JSON that mimics real EDGAR structure and quirks.

Company "TSTR" (CIK 0000999999) - a retailer with 52/53-week fiscal years ending near 1 Feb:
  * each 10-K reports 3 years of IS/CF and 2 balance sheets, fy = the filing's fiscal year
  * revenue tag switches from SalesRevenueNet to RevenueFromContractWithCustomer... (ASC 606) in FY2018
  * FY2021 revenue restated (+5m) in the FY2022 10-K
  * 50-for-1 stock split effective before the FY2023 10-K (shares/EPS recast only from that filing on)
  * a Q4 (13-week) revenue fact inside each 10-K, which must be ignored
  * no us-gaap:Liabilities total (must be derived)
"""
from __future__ import annotations

from datetime import date, timedelta

CIK = "0000999999"
TICKER = "TSTR"
FIRST_FY, LAST_FY = 2015, 2024
SPLIT_FILING_FY = 2023  # filings for FY >= this report post-split share counts
SPLIT = 50


def fy_end(fy: int) -> date:
    # Saturday closest to 31 Jan of fy+1 (gives some 53-week years)
    d = date(fy + 1, 1, 31)
    sat = d + timedelta(days=(5 - d.weekday()))
    if (sat - d).days > 3:
        sat -= timedelta(days=7)
    return sat


def fy_start(fy: int) -> date:
    return fy_end(fy - 1) + timedelta(days=1)


def financials(fy: int) -> dict[str, float]:
    i = fy - FIRST_FY + 2  # data exists for 2 years before FIRST_FY (comparatives)
    m = 1e6
    rev = round(1000 * 1.08 ** i) * m
    cogs = round(rev * 0.65 / m) * m
    gp = rev - cogs
    sga = round(rev * 0.20 / m) * m
    op = gp - sga
    interest = 20 * m
    pretax = op - interest
    tax = round(pretax * 0.25 / m) * m
    ni = pretax - tax
    shares = (100 - i) * m                   # pre-split basis
    da = round(rev * 0.03 / m) * m
    capex = round(rev * 0.05 / m) * m
    cash = (200 + 15 * i) * m
    inv = round(rev * 0.15 / m) * m
    oca = 50 * m
    ca = cash + inv + oca
    ppe = (900 + 40 * i) * m
    assets = ca + ppe
    ap = round(rev * 0.10 / m) * m
    cur_debt = 30 * m
    cl = ap + cur_debt
    ltd = (500 - 10 * i) * m
    equity = assets - cl - ltd
    cfo = ni + da + 10 * m
    cfi = -capex - 5 * m
    return dict(rev=rev, cogs=cogs, gp=gp, sga=sga, op=op, interest=interest, pretax=pretax, tax=tax, ni=ni,
                shares=shares, da=da, capex=capex, cash=cash, inv=inv, oca=oca, ca=ca, ppe=ppe, assets=assets,
                ap=ap, cur_debt=cur_debt, cl=cl, ltd=ltd, equity=equity, cfo=cfo, cfi=cfi)


def accn(fy: int) -> str:
    return f"0000999999-{(fy + 1) % 100:02d}-{fy:06d}"


def filed(fy: int) -> str:
    return (fy_end(fy) + timedelta(days=45)).isoformat()


def build(restate: bool = True, split: bool = True) -> dict:
    facts: dict[str, dict] = {"us-gaap": {}, "dei": {}}

    def add(tax, tag, unit, val, end, start, filing_fy, form="10-K", fp="FY"):
        units = facts[tax].setdefault(tag, {"label": tag, "description": "", "units": {}})["units"]
        rec = {"end": end.isoformat(), "val": val, "accn": accn(filing_fy), "fy": filing_fy, "fp": fp,
               "form": form, "filed": filed(filing_fy)}
        if start is not None:
            rec = {"start": start.isoformat(), **rec}
        units.setdefault(unit, []).append(rec)

    for f_fy in range(FIRST_FY, LAST_FY + 1):
        post_split = split and f_fy >= SPLIT_FILING_FY
        for p_fy in (f_fy, f_fy - 1, f_fy - 2):  # 3 years of flows
            d = financials(p_fy)
            s, e = fy_start(p_fy), fy_end(p_fy)
            rev = d["rev"] + (5e6 if (restate and p_fy == 2021 and f_fy >= 2022) else 0)
            rev_tag = "RevenueFromContractWithCustomerExcludingAssessedTax" if f_fy >= 2018 else "SalesRevenueNet"
            # post-ASC606 filings keep showing earlier years under the new tag (as real filers do)
            add("us-gaap", rev_tag, "USD", rev, e, s, f_fy)
            gp = rev - d["cogs"]; op = gp - d["sga"]; pretax = op - d["interest"]
            tax = d["tax"]; ni = pretax - tax
            for tag, v in (("CostOfGoodsAndServicesSold", d["cogs"]), ("GrossProfit", gp),
                           ("SellingGeneralAndAdministrativeExpense", d["sga"]), ("OperatingIncomeLoss", op),
                           ("InterestExpense", d["interest"]),
                           ("IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest", pretax),
                           ("IncomeTaxExpenseBenefit", tax), ("NetIncomeLoss", ni),
                           ("DepreciationDepletionAndAmortization", d["da"]),
                           ("PaymentsToAcquirePropertyPlantAndEquipment", d["capex"])):
                add("us-gaap", tag, "USD", v, e, s, f_fy)
            sh = d["shares"] * (SPLIT if post_split else 1)
            add("us-gaap", "WeightedAverageNumberOfDilutedSharesOutstanding", "shares", sh, e, s, f_fy)
            add("us-gaap", "WeightedAverageNumberOfSharesOutstandingBasic", "shares", sh * 0.99, e, s, f_fy)
            add("us-gaap", "EarningsPerShareDiluted", "USD/shares", round(ni / sh, 2), e, s, f_fy)
            # cash flow
            cfo = ni + d["da"] + 10e6
            cfi = -d["capex"] - 5e6
            prev_cash = financials(p_fy - 1)["cash"]
            netchg = d["cash"] - prev_cash
            cff = netchg - cfo - cfi
            for tag, v in (("NetCashProvidedByUsedInOperatingActivities", cfo),
                           ("NetCashProvidedByUsedInInvestingActivities", cfi),
                           ("NetCashProvidedByUsedInFinancingActivities", cff),
                           ("CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalentsPeriodIncreaseDecreaseIncludingExchangeRateEffect", netchg)):
                add("us-gaap", tag, "USD", v, e, s, f_fy)
        # Q4 (13 weeks) revenue disclosed in the 10-K - must NOT be treated as annual
        e = fy_end(f_fy)
        add("us-gaap", "RevenueFromContractWithCustomerExcludingAssessedTax", "USD",
            financials(f_fy)["rev"] * 0.27, e, e - timedelta(days=90), f_fy, fp="FY")
        for p_fy in (f_fy, f_fy - 1):  # 2 balance sheets
            d = financials(p_fy)
            e = fy_end(p_fy)
            for tag, v in (("CashAndCashEquivalentsAtCarryingValue", d["cash"]), ("InventoryNet", d["inv"]),
                           ("PrepaidExpenseAndOtherAssetsCurrent", d["oca"]), ("AssetsCurrent", d["ca"]),
                           ("PropertyPlantAndEquipmentNet", d["ppe"]), ("Assets", d["assets"]),
                           ("AccountsPayableCurrent", d["ap"]), ("LongTermDebtCurrent", d["cur_debt"]),
                           ("LiabilitiesCurrent", d["cl"]), ("LongTermDebtNoncurrent", d["ltd"]),
                           ("StockholdersEquity", d["equity"]), ("LiabilitiesAndStockholdersEquity", d["assets"]),
                           ("CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents", d["cash"])):
                add("us-gaap", tag, "USD", v, e, None, f_fy)
        # cover page
        so = financials(f_fy)["shares"] * (SPLIT if (split and f_fy >= SPLIT_FILING_FY) else 1) * 0.98
        add("dei", "EntityCommonStockSharesOutstanding", "shares", so,
            fy_end(f_fy) + timedelta(days=40), None, f_fy)
    return {"cik": int(CIK), "entityName": "Test Retail Corp", "facts": facts}


def tickers_json() -> dict:
    return {"0": {"cik_str": int(CIK), "ticker": TICKER, "title": "TEST RETAIL CORP"}}
