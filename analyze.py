import argparse
import math
import re

from parser import load_financial_data
from normalizer import normalize_label, normalize_value
from checks import calculate_ratios, detect_anomalies
from interpreter import interpret_flags
from screener_parser import parse_screener_data

def prepare_financial_data(raw_data):

    if "Data Sheet" in raw_data:

        sheet = raw_data["Data Sheet"]

        if str(sheet.iloc[0, 0]).strip().upper() == "COMPANY NAME":
            return parse_screener_data(sheet)

    financial_data = {}

    for sheet_name, dataframe in raw_data.items():

        years = {}
        header_row = None

        for row_index, row in dataframe.iterrows():
            detected_years = {}

            for col_index in range(1, len(row)):
                text = str(row.iloc[col_index]).strip()

                match = re.fullmatch(
                    r"(?:FY\s*)?(20\d{2})(?:\.0)?",
                    text,
                    re.IGNORECASE
                )

                if match:
                    detected_years[col_index] = match.group(1)

            if len(detected_years) >= 2:
                years = detected_years
                header_row = row_index
                break

        if header_row is None:
            print(f"Skipped sheet: {sheet_name}")
            continue

        for row_index, row in dataframe.iterrows():

            if row_index <= header_row:
                continue

            label = normalize_label(row.iloc[0])

            if not label:
                continue

            for col_index, year in years.items():

                value = normalize_value(
                    row.iloc[col_index]
                )

                if value is None:
                    continue

                if not math.isfinite(value):
                    continue

                financial_data.setdefault(year, {})

                existing = financial_data[year].get(label)

                if existing is not None and existing != value:
                    raise ValueError(
                        f"Conflicting values for {label} in {year}"
                    )

                financial_data[year][label] = value

    return financial_data


def analyze_financial_statement(file_path):

    raw_data = load_financial_data(file_path)

    financial_data = prepare_financial_data(raw_data)

    if not financial_data:
        raise ValueError(
            "No valid financial data found."
        )

    years = sorted(financial_data.keys())

    print("\n" + "=" * 55)
    print("FINANCIAL STATEMENT ANALYZER")
    print("=" * 55)

    previous = None

    for year in years:

        current = financial_data[year]

        ratios = calculate_ratios(current, previous)

        flags = detect_anomalies(current, previous)

        interpretations = interpret_flags(flags)

        print(f"\nFINANCIAL YEAR: {year}")
        print("-" * 55)

        print("\nFINANCIAL RATIOS")

        for name, value in ratios.items():

            display_name = name.replace("_", " ").title()

            if value is None:
                print(f"{display_name}: N/A")
            elif name in (
                "net_profit_margin",
                "return_on_assets"
            ):
                print(f"{display_name}: {value:.2f}%")
            else:
                print(f"{display_name}: {value:.2f}x")

        print("\nFINANCIAL ANOMALIES")

        if not interpretations:
            print("No anomalies detected by available checks.")

        for number, item in enumerate(
            interpretations, start=1
        ):

            print(f"\n{number}. {item['message']}")
            print(f"Severity: {item['severity']}")
            print(f"Explanation: {item['explanation']}")
            print(f"Risk: {item['risk']}")
            print(f"Management Question: {item['question']}")

        previous = current

    print("\n" + "=" * 55)
    print("ANALYSIS COMPLETED")
    print("=" * 55)


if __name__ == "__main__":

    cli = argparse.ArgumentParser(
        description="Financial Statement Analyzer"
    )

    cli.add_argument(
        "file",
        help="Path to Excel or CSV financial statement"
    )

    args = cli.parse_args()

    try:
        analyze_financial_statement(args.file)

    except Exception as error:
        cli.exit(1, f"Error: {error}\n")
