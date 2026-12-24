def generate_risk_summary(ratios, flags):

    high = sum(
        flag["severity"].lower() == "high"
        for flag in flags
    )

    medium = sum(
        flag["severity"].lower() == "medium"
        for flag in flags
    )

    total = len(flags)

    if high >= 1:
        risk_level = "High Risk"

    elif medium >= 1 or total > 0:
        risk_level = "Moderate Risk"

    else:
        risk_level = "No Flagged Risk"

    strengths = []
    weaknesses = []
    combined_risks = []

    margin = ratios.get("net_profit_margin")
    current = ratios.get("current_ratio")
    debt = ratios.get("debt_to_equity")
    coverage = ratios.get("interest_coverage")
    roa = ratios.get("return_on_assets")

    if margin is not None:

        if margin >= 10:
            strengths.append(
                f"Positive profitability: "
                f"net profit margin is {margin:.2f}%."
            )

        elif margin < 5:
            weaknesses.append(
                f"Weak profitability: "
                f"net profit margin is {margin:.2f}%."
            )

    if current is not None:

        if current >= 1.5:
            strengths.append(
                f"Current ratio of {current:.2f}x "
                "indicates a liquidity cushion."
            )

        elif current < 1:
            weaknesses.append(
                f"Current ratio of {current:.2f}x "
                "indicates potential liquidity pressure."
            )

    if debt is not None:

        if 0 <= debt <= 1:
            strengths.append(
                f"Debt-to-equity ratio of {debt:.2f}x "
                "indicates relatively limited leverage."
            )

        elif debt > 2:
            weaknesses.append(
                f"Debt-to-equity ratio of {debt:.2f}x "
                "indicates elevated leverage."
            )

    if coverage is not None:

        if coverage >= 3:
            strengths.append(
                f"Interest coverage of {coverage:.2f}x "
                "indicates an interest servicing cushion."
            )

        elif coverage < 1.5:
            weaknesses.append(
                f"Interest coverage of {coverage:.2f}x "
                "indicates debt servicing pressure."
            )

    if roa is not None and roa > 0:

        strengths.append(
            f"Positive return on assets of {roa:.2f}%."
        )

    if (
        current is not None
        and debt is not None
        and current < 1
        and debt > 2
    ):

        combined_risks.append(
            "Weak liquidity combined with elevated "
            "leverage may increase refinancing pressure."
        )

    if (
        debt is not None
        and coverage is not None
        and debt > 2
        and coverage < 1.5
    ):

        combined_risks.append(
            "Elevated debt combined with weak interest "
            "coverage may increase debt servicing risk."
        )

    if total == 0:

        summary = (
            "No anomalies were identified by the "
            "available financial screening checks. "
            "This does not guarantee financial health."
        )

    else:

        summary = (
            f"The company has {total} detected "
            f"financial anomalies, including {high} "
            f"high-severity and {medium} medium-severity "
            "alerts. Further financial investigation "
            "is recommended."
        )

    priority_flags = sorted(
        flags,
        key=lambda flag: {
            "high": 0,
            "medium": 1,
            "low": 2
        }.get(flag["severity"].lower(), 3)
    )

    questions = [
        flag["question"]
        for flag in priority_flags
        if flag.get("question")
    ]

    return {
        "risk_level": risk_level,
        "total_anomalies": total,
        "high_severity": high,
        "medium_severity": medium,
        "summary": summary,
        "strengths": strengths,
        "weaknesses": weaknesses,
        "combined_risks": combined_risks,
        "management_questions": questions
    }
