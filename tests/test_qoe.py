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
    # Company's EBITDA reconciliation, RHP PDF page 480
    assert DATA["summary"]["reported_ebitda"] == {"FY24": 1535.89, "FY25": 1627.19, "FY26": 1927.70}


def test_adjusted_ebitda_matches_databook_defaults():
    # Same switches as the Excel QoE_Bridge defaults
    assert DATA["defaults"]["adjusted_ebitda"] == {"FY24": 1390.02, "FY25": 1469.56, "FY26": 1442.28}


def test_net_debt_matches_note_44():
    assert DATA["net_debt"]["reported"] == {"FY24": 2599.99, "FY25": 3447.83, "FY26": 4387.89}


def test_adjusted_net_debt_matches_databook():
    # Includes the group's Rs 734.49m EPCG duty at risk (RHP p57)
    assert DATA["defaults"]["adjusted_net_debt"]["FY26"] == 5353.16


def test_operating_cash_flow_is_the_restated_rhp_figure():
    # The DRHP showed Rs 184.76m; the RHP moved capital advances to investing
    assert DATA["cash"]["cfo"]["FY26"] == 748.71


def test_cases_bracket_the_base_case():
    c = {k: v["adjusted_ebitda"]["FY26"] for k, v in DATA["cases"].items()}
    assert c["buyer"] == DATA["defaults"]["adjusted_ebitda"]["FY26"]
    assert c["buyer"] < c["middle"] < c["seller"] < DATA["summary"]["reported_ebitda"]["FY26"]


def test_q1_stub_ties_to_filed_profit():
    q = DATA["stub"]
    assert q["pbt"] == 212.71 and q["revenue"] == 3228.84


def test_market_value_at_top_of_band():
    # Rs 3,211.56 crore: 289,329,792 post-issue shares x Rs 111
    assert round(DATA["defaults"]["valuation_high"]["market_value_m"]) == 32116


def test_flag_count():
    assert sum(f["status"] == "red" for f in DATA["flags"]) == 11
