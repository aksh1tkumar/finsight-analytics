INTERPRETATIONS = {
    "unusual revenue change": {
        "explanation": (
            "Revenue may have changed due to demand, "
            "pricing, acquisitions or one-time sales."
        ),
        "risk": "Unstable or unsustainable revenue growth.",
        "question": (
            "What factors contributed to the significant "
            "change in revenue?"
        )
    },

    "profit margin declined": {
        "explanation": (
            "Operating costs may have increased or "
            "the company may have reduced selling prices."
        ),
        "risk": "Declining profitability.",
        "question": (
            "Which expenses or pricing decisions "
            "caused the margin deterioration?"
        )
    },

    "low current ratio": {
        "explanation": (
            "Current liabilities exceed current assets."
        ),
        "risk": "Short-term liquidity pressure.",
        "question": (
            "How does management plan to meet "
            "short-term financial obligations?"
        )
    },

    "high debt-to-equity ratio": {
        "explanation": (
            "The company relies heavily on debt financing "
            "relative to its equity."
        ),
        "risk": "Elevated financial leverage.",
        "question": (
            "What is the company's debt repayment strategy?"
        )
    },

    "low interest coverage": {
        "explanation": (
            "Operating earnings may be insufficient "
            "to comfortably cover interest expenses."
        ),
        "risk": "Debt servicing pressure.",
        "question": (
            "How will the company improve its "
            "ability to service interest payments?"
        )
    },

    "balance sheet mismatch": {
        "explanation": (
            "Assets do not equal liabilities plus equity. "
            "This may indicate missing data, rounding "
            "differences or reporting errors."
        ),
        "risk": "Financial data reliability concerns.",
        "question": (
            "Can the accounting team reconcile "
            "the balance sheet difference?"
        )
    },

    "positive profit but negative operating cash flow": {
        "explanation": (
            "Reported profits may not be converting "
            "into cash due to working capital movements "
            "or non-cash accounting items."
        ),
        "risk": "Potential earnings quality concerns.",
        "question": (
            "Why is operating cash flow negative "
            "despite positive reported profits?"
        )
    },

    "non-positive total equity": {
        "explanation": (
            "Accumulated losses or other equity movements "
            "may have reduced shareholders' equity."
        ),
        "risk": "Potential solvency concerns.",
        "question": (
            "What steps are being taken to restore "
            "the company's equity position?"
        )
    }
}


def interpret_flags(flags):
    results = []

    for flag in flags:
        message = flag["message"].lower()

        interpretation = {
            "explanation": "Further investigation is required.",
            "risk": "Potential financial concern.",
            "question": "Can management explain this anomaly?"
        }

        for keyword, details in INTERPRETATIONS.items():
            if keyword in message:
                interpretation = details
                break

        results.append({
            "severity": flag["severity"],
            "message": flag["message"],
            **interpretation
        })

    return results
