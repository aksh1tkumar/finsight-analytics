import pytest
from checks import detect_anomalies


PREVIOUS = {
    "revenue": 1200,
    "net_profit": 180,
    "operating_profit": 260,
    "interest_expense": 50,
    "total_assets": 1800,
    "total_liabilities": 950,
    "total_equity": 850,
    "current_assets": 600,
    "current_liabilities": 350,
    "total_debt": 500,
    "operating_cash_flow": 200
}


BASELINE = {
    "revenue": 1400,
    "net_profit": 210,
    "operating_profit": 300,
    "interest_expense": 60,
    "total_assets": 2100,
    "total_liabilities": 1100,
    "total_equity": 1000,
    "current_assets": 700,
    "current_liabilities": 400,
    "total_debt": 600,
    "operating_cash_flow": 240
}


def test_clean_baseline():
    flags = detect_anomalies(
        BASELINE.copy(), PREVIOUS.copy()
    )
    assert flags == []


@pytest.mark.parametrize(
    "changes, expected, severity",
    [
        (
            {"total_assets": 2500},
            "Balance sheet mismatch",
            "High"
        ),
        (
            {"current_assets": 200},
            "Low current ratio",
            "High"
        ),
        (
            {"total_debt": 3000},
            "High debt-to-equity ratio",
            "Medium"
        ),
        (
            {"interest_expense": 500},
            "Low interest coverage",
            "High"
        ),
        (
            {"operating_cash_flow": -200},
            "Positive profit but negative operating cash flow",
            "High"
        ),
        (
            {"revenue": 1800, "net_profit": 270},
            "Unusual revenue change",
            "Medium"
        ),
        (
            {"net_profit": 70},
            "Profit margin declined",
            "Medium"
        )
    ]
)
def test_anomaly_detection(changes, expected, severity):
    data = BASELINE.copy()
    data.update(changes)

    flags = detect_anomalies(
        data, PREVIOUS.copy()
    )

    assert len(flags) == 1
    assert expected in flags[0]["message"]
    assert flags[0]["severity"] == severity
