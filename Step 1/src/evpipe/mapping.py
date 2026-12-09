"""Map XBRL facts to the standard line-item set, keeping the source of every number."""
from __future__ import annotations

import copy
import logging
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pandas as pd

from .config import load_yaml
from .edgar import filing_index_url

log = logging.getLogger(__name__)

STATEMENT_ORDER = ["IS", "BS", "CF", "SUPP"]


@dataclass
class LineItem:
    key: str
    label: str
    statement: str
    period: str                      # duration | instant
    unit: str                        # USD | shares | USD/shares
    tags: list[tuple[str, str]]      # [(taxonomy, tag)]
    sign: float = 1.0
    required: bool = False
    derive: dict[str, Any] | None = None
    order: int = 0

    @property
    def split_sensitive(self) -> bool:
        return self.unit in ("shares", "USD/shares")


@dataclass
class ItemMap:
    items: dict[str, LineItem]
    manual: dict[str, dict[int, dict]] = field(default_factory=dict)

    def by_statement(self, statement: str) -> list[LineItem]:
        return sorted((i for i in self.items.values() if i.statement == statement), key=lambda i: i.order)


def _parse_tag(t: str) -> tuple[str, str]:
    return tuple(t.split(":", 1)) if ":" in t else ("us-gaap", t)  # type: ignore[return-value]


def _make_item(key: str, spec: dict, order: int) -> LineItem:
    return LineItem(
        key=key,
        label=spec.get("label", key),
        statement=spec["statement"],
        period=spec["period"],
        unit=spec.get("unit", "USD"),
        tags=[_parse_tag(t) for t in spec.get("tags") or []],
        sign=float(spec.get("sign", 1)),
        required=bool(spec.get("required", False)),
        derive=spec.get("derive"),
        order=order,
    )


def load_fy_offset(overrides_dir: Path | None, ticker: str) -> int | None:
    """Optional `fiscal_year_offset` (0 = year named by its end, -1 = by its start) from the
    company's override file; None = take it from the latest 10-K."""
    if not overrides_dir:
        return None
    path = Path(overrides_dir) / f"{ticker.upper()}.yaml"
    if not path.exists():
        return None
    v = (load_yaml(path) or {}).get("fiscal_year_offset")
    return int(v) if v is not None else None


def load_item_map(line_items_path: Path, overrides_dir: Path | None = None, ticker: str | None = None) -> ItemMap:
    spec = load_yaml(line_items_path)["items"]
    spec = copy.deepcopy(spec)
    manual: dict[str, dict[int, dict]] = {}

    ov_path = Path(overrides_dir) / f"{ticker.upper()}.yaml" if (overrides_dir and ticker) else None
    if ov_path and ov_path.exists():
        ov = load_yaml(ov_path)
        log.info("Applying overrides from %s", ov_path.name)
        for key, item_spec in (ov.get("extra_items") or {}).items():
            spec[key] = item_spec
        for key, tags in (ov.get("prepend_tags") or {}).items():
            spec[key]["tags"] = list(tags) + [t for t in spec[key].get("tags", []) if t not in tags]
        for key, tags in (ov.get("exclude_tags") or {}).items():
            spec[key]["tags"] = [t for t in spec[key].get("tags", []) if t not in set(tags)]
        for key, d in (ov.get("derive") or {}).items():
            spec[key]["derive"] = d
        manual = {k: {int(fy): v for fy, v in years.items()} for k, years in (ov.get("manual") or {}).items()}

    items = {k: _make_item(k, v, i) for i, (k, v) in enumerate(spec.items())}
    # Derived items need their components first: order derivations topologically.
    return ItemMap(items=items, manual=manual)


def _derive_order(items: dict[str, LineItem]) -> list[str]:
    done: list[str] = []
    seen: set[str] = set()

    def visit(k: str, stack: tuple = ()):
        if k in seen or k not in items:
            return
        if k in stack:
            raise ValueError(f"Circular derive formula involving {k}")
        for comp in (items[k].derive or {}).get("formula", {}):
            visit(comp, stack + (k,))
        seen.add(k)
        if items[k].derive:
            done.append(k)

    for k in items:
        visit(k)
    return done


def standardize(
    facts: pd.DataFrame,
    calendar: pd.DataFrame,
    item_map: ItemMap,
    *,
    ticker: str,
    cik: str,
    split_factors: dict[str, float] | None = None,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Return (line_items, candidates).

    facts:    deduped annual facts (one row per tag/period)
    calendar: fiscal_calendar() output restricted to the years wanted
    """
    split_factors = split_factors or {}
    records: list[dict] = []
    candidates: list[dict] = []
    fact_idx = facts.set_index(["taxonomy", "tag"]).sort_index()

    for _, cal in calendar.iterrows():
        fy, p_end, p_start = int(cal["fiscal_year"]), cal["period_end"], cal["period_start"]
        base = {"ticker": ticker, "cik": cik, "fiscal_year": fy, "period_start": p_start, "period_end": p_end}

        for item in item_map.items.values():
            chosen = None
            for rank, (tax, tag) in enumerate(item.tags):
                if (tax, tag) not in fact_idx.index:
                    continue
                f = fact_idx.loc[[(tax, tag)]]
                f = f[(f["unit"] == item.unit) & (f["end"] == p_end)]
                f = f[f["start"].isna()] if item.period == "instant" else f[f["start"].notna()]
                if f.empty:
                    continue
                f = f.sort_values("filed").iloc[-1]
                factor = split_factors.get(f["accn"], 1.0) if item.split_sensitive else 1.0
                raw = float(f["val"])
                adj = raw * factor if item.unit == "shares" else (raw / factor if item.unit == "USD/shares" else raw)
                cand = {
                    **base, "item": item.key, "taxonomy": tax, "tag": tag, "priority": rank,
                    "value_reported": raw, "value": adj * item.sign, "accn": f["accn"], "form": f["form"],
                    "filed": f["filed"], "chosen": chosen is None,
                }
                candidates.append(cand)
                if chosen is None:
                    chosen = {**cand, "split_factor": factor, "restated": bool(f.get("restated", False)),
                              "n_filings": int(f.get("n_filings", 1))}

            manual = item_map.manual.get(item.key, {}).get(fy)
            if manual is not None:
                records.append({
                    **base, "item": item.key, "value": float(manual["value"]) * item.sign,
                    "value_reported": float(manual["value"]), "taxonomy": None, "tag": None,
                    "accn": None, "form": None, "filed": pd.NaT, "method": "manual",
                    "derivation": None, "source_note": manual.get("source", "manual input (no source given)"),
                    "split_factor": 1.0, "restated": False, "n_filings": 0,
                })
            elif chosen is not None:
                chosen.pop("priority"); chosen.pop("chosen")
                records.append({**chosen, "method": "reported", "derivation": None, "source_note": None})

    li = pd.DataFrame(records)
    li = _apply_derivations(li, calendar, item_map, ticker, cik)
    cand = pd.DataFrame(candidates)

    if li.empty:
        return li, cand
    meta = {k: (i.label, i.statement, i.unit, i.order, i.required) for k, i in item_map.items.items()}
    li["label"] = li["item"].map(lambda k: meta[k][0])
    li["statement"] = li["item"].map(lambda k: meta[k][1])
    li["unit"] = li["item"].map(lambda k: meta[k][2])
    li["item_order"] = li["item"].map(lambda k: meta[k][3])
    li["source_url"] = li["accn"].map(lambda a: filing_index_url(cik, a) if isinstance(a, str) else None)
    li["source"] = li.apply(_source_text, axis=1)
    cols = ["ticker", "cik", "fiscal_year", "period_start", "period_end", "statement", "item_order", "item",
            "label", "value", "unit", "method", "taxonomy", "tag", "derivation", "accn", "form", "filed",
            "source_url", "source", "source_note", "value_reported", "split_factor", "restated", "n_filings"]
    li = li[cols].sort_values(["statement", "item_order", "fiscal_year"]).reset_index(drop=True)
    return li, cand


def _apply_derivations(li: pd.DataFrame, calendar: pd.DataFrame, item_map: ItemMap, ticker: str, cik: str):
    if li.empty:
        li = pd.DataFrame(columns=["fiscal_year", "item", "value", "method"])
    values = {(int(r.fiscal_year), r.item): r.value for r in li.itertuples()}
    new_rows = []
    for key in _derive_order(item_map.items):
        item = item_map.items[key]
        d = item.derive
        mode = d.get("mode", "fallback")
        formula: dict[str, float] = d["formula"]
        optional = set(d.get("optional", []))
        for _, cal in calendar.iterrows():
            fy = int(cal["fiscal_year"])
            if mode == "fallback" and (fy, key) in values:
                continue
            comps = {c: values.get((fy, c)) for c in formula}
            missing = [c for c, v in comps.items() if v is None and c not in optional]
            if missing or all(v is None for v in comps.values()):
                continue
            val = sum(coef * (comps[c] or 0.0) for c, coef in formula.items())
            if mode == "always" and (fy, key) in values:
                li = li[~((li["fiscal_year"] == fy) & (li["item"] == key))]
            values[(fy, key)] = val
            expr = " ".join(f"{'+' if coef >= 0 else '-'} {'' if abs(coef) == 1 else f'{abs(coef)}*'}{c}"
                            for c, coef in formula.items()).lstrip("+ ")
            new_rows.append({
                "ticker": ticker, "cik": cik, "fiscal_year": fy, "period_start": cal["period_start"],
                "period_end": cal["period_end"], "item": key, "value": val, "value_reported": None,
                "method": "derived", "derivation": expr, "taxonomy": None, "tag": None, "accn": None,
                "form": None, "filed": pd.NaT, "source_note": None, "split_factor": 1.0, "restated": False,
                "n_filings": 0,
            })
    if new_rows:
        li = pd.concat([li, pd.DataFrame(new_rows)], ignore_index=True) if not li.empty else pd.DataFrame(new_rows)
    return li


def _source_text(r) -> str:
    if r["method"] == "derived":
        return f"Derived: {r['derivation']}"
    if r["method"] == "manual":
        return f"Manual: {r['source_note']}"
    filed = r["filed"].date() if pd.notna(r["filed"]) else "?"
    s = f"{r['taxonomy']}:{r['tag']} | {r['form']} accn {r['accn']} filed {filed}"
    if r.get("split_factor", 1.0) not in (1.0, None) and r["unit"] in ("shares", "USD/shares"):
        s += f" | split-adjusted (x{r['split_factor']:g} shares)"
    if r.get("restated"):
        s += " | value differs across filings (see candidates/raw_facts)"
    return s
