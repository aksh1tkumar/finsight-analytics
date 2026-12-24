import re
import pandas as pd


LABEL_MAP = {
    "revenue": [
        "revenue", "sales", "net sales",
        "revenue from operations", "turnover"
    ],
    "net_profit": [
        "net profit", "profit after tax",
        "pat", "net income"
    ],
    "total_assets": [
        "total assets"
    ],
    "total_liabilities": [
        "total liabilities"
    ],
    "total_equity": [
        "total equity", "shareholders funds",
        "shareholders equity"
    ],
    "current_assets": [
        "current assets", "total current assets"
    ],
    "current_liabilities": [
        "current liabilities",
        "total current liabilities"
    ],
    "total_debt": [
        "total debt", "total borrowings"
    ],
    "inventory": [
        "inventory", "inventories", "stock"
    ],
    "receivables": [
        "trade receivables",
        "accounts receivable", "debtors"
    ],
    "operating_profit": [
        "operating profit", "ebit"
    ],
    "operating_cash_flow": [
        "operating cash flow",
        "cash flow from operating activities",
        "cash from operating activity"
    ],
    "interest_expense": [
        "interest expense", "finance costs",
        "interest cost"
    ]
}


def clean_label(label):
    label = str(label).lower().strip()
    label = re.sub(r"[^a-z0-9\s]", "", label)
    return " ".join(label.split())


def normalize_label(label):
    cleaned = clean_label(label)

    for standard, aliases in LABEL_MAP.items():
        if cleaned in aliases:
            return standard

    return cleaned.replace(" ", "_")


def normalize_value(value):
    if pd.isna(value):
        return None

    text = str(value).strip()

    if text in ["", "-", "—", "N/A"]:
        return None

    text = text.replace(",", "")
    text = text.replace("₹", "")

    if text.startswith("(") and text.endswith(")"):
        text = "-" + text[1:-1]

    try:
        return float(text)
    except ValueError:
        return None
