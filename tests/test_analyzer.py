from checks import percentage_change
from normalizer import normalize_label, normalize_value


def test_revenue_growth():
    assert percentage_change(150, 100) == 50.0


def test_revenue_decline():
    assert percentage_change(80, 100) == -20.0


def test_no_change():
    assert percentage_change(100, 100) == 0.0


def test_revenue_label():
    assert normalize_label(
        "Revenue from Operations"
    ) == "revenue"


def test_number_with_comma():
    assert normalize_value("25,000") == 25000.0


def test_negative_number():
    assert normalize_value("(25,000)") == -25000.0


def test_missing_value():
    assert normalize_value("N/A") is None