"""Run with: python -m pytest tests

These pin the headline numbers to the filing and to the Excel databook,
so a code change that moves them is caught straight away.
"""
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "analytics"))

import qoe  # noqa: E402

DATA = qoe.build()


def test_reported_ebitda_matches_company_kpi():
    # Company's EBITDA reconciliation, DRHP PDF page 440
    assert DATA["summary"]["reported_ebitda"] == {"FY24": 1535.89, "FY25": 1627.19, "FY26": 1927.70}


def test_adjusted_ebitda_matches_databook_defaults():
    # Same switches as the Excel QoE_Bridge defaults
    assert DATA["defaults"]["adjusted_ebitda"] == {"FY24": 1390.02, "FY25": 1469.56, "FY26": 1442.28}


def test_net_debt_matches_note_44():
    assert DATA["net_debt"]["reported"] == {"FY24": 2599.99, "FY25": 3447.83, "FY26": 4387.89}


def test_adjusted_net_debt_matches_databook():
    assert DATA["defaults"]["adjusted_net_debt"]["FY26"] == 4858.35


def test_market_value_at_top_of_band():
    # About Rs 3,211 crore per public IPO summaries
    assert round(DATA["defaults"]["valuation_high"]["market_value_m"]) == 32116


def test_flag_count():
    assert sum(f["status"] == "red" for f in DATA["flags"]) == 11
