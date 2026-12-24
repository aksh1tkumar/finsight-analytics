import pandas as pd
from normalizer import normalize_value


def parse_screener_data(dataframe):

    financial_data = {}
    section = None
    years = {}
    total_count = 0

    sections = {
        "profit & loss": "profit",
        "balance sheet": "balance",
        "cash flow": "cashflow",
        "quarters": "ignore",
        "price": "ignore",
        "derived": "ignore"
    }

    mappings = {
        "profit": {
            "sales": "revenue",
            "net profit": "net_profit",
            "interest": "interest_expense",
            "profit before tax": "profit_before_tax",
            "other income": "other_income",
            "depreciation": "depreciation"
        },
        "balance": {
            "equity share capital": "share_capital",
            "reserves": "reserves",
            "borrowings": "total_debt",
            "other liabilities": "other_liabilities",
            "receivables": "receivables",
            "inventory": "inventory"
        },
        "cashflow": {
            "cash from operating activity":
                "operating_cash_flow"
        }
    }

    for _, row in dataframe.iterrows():

        label = str(row.iloc[0]).strip().lower()
        label = label.rstrip(":")

        if label in sections:
            section = sections[label]
            years = {}
            total_count = 0
            continue

        if section not in mappings:
            continue

        if label == "report date":

            years = {}

            for col in range(1, len(row)):

                value = row.iloc[col]

                if pd.isna(value):
                    continue

                if isinstance(value, (int, float)):
                    continue

                date = pd.to_datetime(
                    value, errors="coerce"
                )

                if pd.notna(date):
                    years[col] = str(date.year)

            continue

        if not years:
            continue

        if section == "balance" and label == "total":

            total_count += 1

            if total_count == 1:
                key = "reported_funding_total"

            elif total_count == 2:
                key = "total_assets"

            else:
                continue

        else:
            key = mappings[section].get(label)

        if not key:
            continue

        for col, year in years.items():

            value = normalize_value(row.iloc[col])

            if value is None:
                continue

            financial_data.setdefault(year, {})

            existing = financial_data[year].get(key)

            if existing is not None and existing != value:
                raise ValueError(
                    f"Conflicting values for {key} in {year}"
                )

            financial_data[year][key] = value

    for year, data in financial_data.items():

        if all(
            key in data
            for key in ["share_capital", "reserves"]
        ):

            data["total_equity"] = (
                data["share_capital"]
                + data["reserves"]
            )

        if all(
            key in data
            for key in ["total_debt", "other_liabilities"]
        ):

            data["total_liabilities"] = (
                data["total_debt"]
                + data["other_liabilities"]
            )

        if all(
            key in data
            for key in [
                "profit_before_tax",
                "interest_expense",
                "other_income"
            ]
        ):

            data["operating_profit"] = (
                data["profit_before_tax"]
                + data["interest_expense"]
                - data["other_income"]
            )

    if not financial_data:
        raise ValueError(
            "No annual Screener financial data found."
        )

    return financial_data
