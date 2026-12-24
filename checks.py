import math


THRESHOLDS = {
    "revenue_change": 30,
    "margin_decline": 5,
    "current_ratio": 1,
    "debt_to_equity": 2,
    "interest_coverage": 1.5,
    "balance_tolerance": 0.01
}


def safe_divide(a, b):
    if a is None or b is None:
        return None

    if not math.isfinite(a) or not math.isfinite(b):
        return None

    if b == 0:
        return None

    return a / b


def percentage_change(current, previous):
    if current is None or previous is None:
        return None

    if previous <= 0:
        return None

    result = safe_divide(
        current - previous, previous
    )

    return result * 100 if result is not None else None


def calculate_ratios(data, previous=None):
    ratios = {}

    margin = safe_divide(
        data.get("net_profit"),
        data.get("revenue")
    )

    ratios["net_profit_margin"] = (
        margin * 100 if margin is not None else None
    )

    ratios["current_ratio"] = safe_divide(
        data.get("current_assets"),
        data.get("current_liabilities")
    )

    equity = data.get("total_equity")

    ratios["debt_to_equity"] = (
        safe_divide(data.get("total_debt"), equity)
        if equity is not None and equity > 0
        else None
    )

    ratios["interest_coverage"] = safe_divide(
        data.get("operating_profit"),
        data.get("interest_expense")
    )

    ratios["return_on_assets"] = None

    if previous is not None:
        assets = data.get("total_assets")
        old_assets = previous.get("total_assets")

        if assets is not None and old_assets is not None:
            average_assets = (assets + old_assets) / 2

            roa = safe_divide(
                data.get("net_profit"),
                average_assets
            )

            if roa is not None:
                ratios["return_on_assets"] = roa * 100

    return ratios


def detect_anomalies(current, previous=None):
    flags = []
    ratios = calculate_ratios(current, previous)

    def add_flag(severity, message):
        flags.append({
            "severity": severity,
            "message": message
        })

    assets = current.get("total_assets")
    liabilities = current.get("total_liabilities")
    equity = current.get("total_equity")

    if all(v is not None for v in [
        assets, liabilities, equity
    ]):
        difference = assets - liabilities - equity

        if abs(difference) > THRESHOLDS["balance_tolerance"]:
            add_flag(
                "High",
                f"Balance sheet mismatch: {difference:.2f}"
            )

    current_ratio = ratios["current_ratio"]

    if current_ratio is not None:
        if current_ratio < THRESHOLDS["current_ratio"]:
            add_flag("High", "Low current ratio")

    debt_ratio = ratios["debt_to_equity"]

    if debt_ratio is not None:
        if debt_ratio > THRESHOLDS["debt_to_equity"]:
            add_flag("Medium", "High debt-to-equity ratio")

    if equity is not None and equity <= 0:
        add_flag("High", "Non-positive total equity")

    coverage = ratios["interest_coverage"]

    if coverage is not None:
        if coverage < THRESHOLDS["interest_coverage"]:
            add_flag("High", "Low interest coverage")

    profit = current.get("net_profit")
    cash_flow = current.get("operating_cash_flow")

    if profit is not None and cash_flow is not None:
        if profit > 0 and cash_flow < 0:
            add_flag(
                "High",
                "Positive profit but negative operating cash flow"
            )

    if previous is not None:
        growth = percentage_change(
            current.get("revenue"),
            previous.get("revenue")
        )

        if growth is not None:
            if abs(growth) > THRESHOLDS["revenue_change"]:
                add_flag(
                    "Medium",
                    f"Unusual revenue change: {growth:.2f}%"
                )

        old_margin = calculate_ratios(
            previous
        )["net_profit_margin"]

        new_margin = ratios["net_profit_margin"]

        if old_margin is not None and new_margin is not None:
            decline = old_margin - new_margin

            if decline > THRESHOLDS["margin_decline"]:
                add_flag(
                    "Medium",
                    f"Profit margin declined by {decline:.2f} percentage points"
                )

    return flags
