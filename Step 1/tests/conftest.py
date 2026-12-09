import json
import shutil
from datetime import date

import pandas as pd
import pytest

import synthetic
from evpipe.config import PROJECT_ROOT, load_settings
from evpipe.db import Database
from evpipe.edgar import EdgarClient


@pytest.fixture
def project(tmp_path):
    """A throw-away project root with the real config and a pre-filled EDGAR cache."""
    shutil.copytree(PROJECT_ROOT / "config", tmp_path / "config")
    cache = tmp_path / "data" / "cache"
    cache.mkdir(parents=True)
    (cache / "company_tickers.json").write_text(json.dumps(synthetic.tickers_json()))
    (cache / f"companyfacts_CIK{synthetic.CIK}.json").write_text(json.dumps(synthetic.build()))
    settings = load_settings(root=tmp_path)
    return settings


@pytest.fixture
def edgar(project):
    return EdgarClient("offline test", project["_paths"]["cache_dir"], offline=True)


@pytest.fixture
def db(project):
    d = Database(project["_paths"]["db"])
    yield d
    d.close()


def fake_prices(ticker, start, end):
    dates = pd.bdate_range(start, end)
    return pd.DataFrame({"date": dates, "close": [50.0 + i * 0.01 for i in range(len(dates))]}), "fake prices"


def fake_fred(series_id, start):
    dates = pd.bdate_range(start, date(2025, 6, 30))
    return pd.DataFrame({"date": dates, "value": 4.0}), "fake FRED"
