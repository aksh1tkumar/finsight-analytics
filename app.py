import streamlit as st
import pandas as pd
import plotly.express as px
import tempfile

from pathlib import Path
from io import BytesIO

from parser import load_financial_data
from analyze import prepare_financial_data
from checks import calculate_ratios, detect_anomalies
from interpreter import interpret_flags
from risk_summary import generate_risk_summary

st.set_page_config(
page_title="FinSight Analytics",
    page_icon="📊",
    layout="wide"
)

st.title("📊 FinSight Analytics")
st.markdown("#### Financial Statement Analysis & Risk Intelligence")

st.caption(
    "Financial Performance Analysis | Risk Detection | "
    "Financial Due Diligence"
)

st.sidebar.header("Analysis Settings")

uploaded_file = st.sidebar.file_uploader(
    "Upload Financial Statement",
    type=["xlsx", "csv"]
)

use_sample = st.sidebar.checkbox(
    "Use sample company data",
    value=False
)

st.sidebar.info(
    "Upload a financial statement containing "
    "at least two financial years."
)


def format_value(name, value):

    if value is None or pd.isna(value):
        return "N/A"

    if name in [
        "net_profit_margin",
        "return_on_assets",
        "revenue_growth"
    ]:
        return f"{value:.2f}%"

    return f"{value:.2f}x"


if uploaded_file is None and not use_sample:

    st.info(
        "Upload an Excel or CSV file from the sidebar "
        "or select the sample company."
    )

    st.stop()


try:

    if uploaded_file is not None:

        with tempfile.TemporaryDirectory() as folder:

            file_path = Path(folder) / (
                "statement" +
                Path(uploaded_file.name).suffix
            )

            file_path.write_bytes(
                uploaded_file.getvalue()
            )

            raw_data = load_financial_data(
                str(file_path)
            )

        company_name = Path(uploaded_file.name).stem

    else:

        file_path = (
            Path(__file__).parent
            / "data"
            / "sample_company.xlsx"
        )

        raw_data = load_financial_data(str(file_path))

        company_name = "Sample Company"

    financial_data = prepare_financial_data(raw_data)

    if not financial_data:
        raise ValueError("No valid financial data found.")

    years = sorted(financial_data.keys())

    all_ratios = {}
    all_flags = {}
    previous = None

    for year in years:

        current = financial_data[year]

        all_ratios[year] = calculate_ratios(
            current, previous
        )

        flags = detect_anomalies(
            current, previous
        )

        all_flags[year] = interpret_flags(flags)

        previous = current

except Exception as error:

    st.error(f"Analysis failed: {error}")

    st.stop()


financial_df = pd.DataFrame.from_dict(
    financial_data,
    orient="index"
)

financial_df.index.name = "Financial Year"

ratios_df = pd.DataFrame.from_dict(
    all_ratios,
    orient="index"
)

ratios_df.index.name = "Financial Year"

selected_year = st.sidebar.selectbox(
    "Select Financial Year",
    years,
    index=len(years) - 1
)

selected_ratios = all_ratios[selected_year]

selected_flags = all_flags[selected_year]

st.success("Financial statement analyzed successfully.")

st.header(company_name.replace("_", " ").title())

st.subheader(f"Financial Overview — FY{selected_year}")

# EXECUTIVE FINANCIAL SUMMARY

risk = generate_risk_summary(
    selected_ratios,
    selected_flags
)

with st.expander(
    "Executive Financial Summary",
    expanded=True
):

    if risk["risk_level"] == "High Risk":
        st.error(risk["risk_level"])

    elif risk["risk_level"] == "Moderate Risk":
        st.warning(risk["risk_level"])

    else:
        st.success(risk["risk_level"])

    st.write(risk["summary"])

    c1, c2, c3 = st.columns(3)

    c1.metric(
        "Total Alerts",
        risk["total_anomalies"]
    )

    c2.metric(
        "High Severity",
        risk["high_severity"]
    )

    c3.metric(
        "Medium Severity",
        risk["medium_severity"]
    )

    left, right = st.columns(2)

    with left:

        st.markdown("### Financial Strengths")

        if not risk["strengths"]:
            st.info("No strengths identified by these rules.")

        for item in risk["strengths"]:
            st.write("• " + item)

    with right:

        st.markdown("### Financial Weaknesses")

        if not risk["weaknesses"]:
            st.info("No weaknesses identified by these rules.")

        for item in risk["weaknesses"]:
            st.write("• " + item)

    st.markdown("### Combined Financial Risks")

    if not risk["combined_risks"]:
        st.info("No combined risks identified.")

    for item in risk["combined_risks"]:
        st.warning(item)

    st.markdown("### Priority Management Questions")

    if not risk["management_questions"]:
        st.info("No anomaly-based questions generated.")

    for number, question in enumerate(
        risk["management_questions"], start=1
    ):
        st.write(f"{number}. {question}")

    st.caption(
        "Risk classification is based on predefined "
        "screening rules, not a formal credit rating. "
        "Thresholds may vary by industry."
    )


# KEY PERFORMANCE INDICATORS

col1, col2, col3, col4 = st.columns(4)

col1.metric(
    "Net Profit Margin",
    format_value(
        "net_profit_margin",
        selected_ratios.get("net_profit_margin")
    )
)

col2.metric(
    "Current Ratio",
    format_value(
        "current_ratio",
        selected_ratios.get("current_ratio")
    )
)

col3.metric(
    "Debt-to-Equity",
    format_value(
        "debt_to_equity",
        selected_ratios.get("debt_to_equity")
    )
)

col4.metric(
    "Financial Anomalies",
    len(selected_flags)
)


# DASHBOARD TABS

tab1, tab2, tab3, tab4 = st.tabs([
    "Financial Trends",
    "Ratio Analysis",
    "Risk Assessment",
    "Financial Statements"
])


def show_chart(dataframe, columns, title):

    available = [
        column for column in columns
        if column in dataframe.columns
    ]

    if not available:

        st.info("Required financial data unavailable.")

        return

    chart_data = dataframe[available].copy()

    chart_data.columns = [
        name.replace("_", " ").title()
        for name in chart_data.columns
    ]

    chart_data = chart_data.reset_index()

    figure = px.line(
        chart_data,
        x="Financial Year",
        y=list(chart_data.columns[1:]),
        markers=True,
        title=title
    )

    figure.update_layout(
        xaxis_title="Financial Year",
        yaxis_title="Reported Value",
        legend_title=""
    )

    st.plotly_chart(
        figure,
        width="stretch"
    )


# FINANCIAL TRENDS

with tab1:

    left, right = st.columns(2)

    with left:

        show_chart(
            financial_df,
            ["revenue"],
            "Revenue Growth Trend"
        )

        show_chart(
            financial_df,
            ["total_assets", "total_liabilities"],
            "Assets vs Liabilities"
        )

    with right:

        show_chart(
            financial_df,
            ["net_profit", "operating_profit"],
            "Profitability Trend"
        )

        show_chart(
            financial_df,
            ["operating_cash_flow"],
            "Operating Cash Flow"
        )


# RATIO ANALYSIS

with tab2:

    st.subheader("Financial Ratio Summary")

    formatted_ratios = ratios_df.copy().astype(object)

    for column in formatted_ratios.columns:

        formatted_ratios[column] = (
            ratios_df[column].apply(
                lambda value: format_value(
                    column, value
                )
            )
        )

    formatted_ratios.columns = [
        name.replace("_", " ").title()
        for name in formatted_ratios.columns
    ]

    st.dataframe(
        formatted_ratios,
        width="stretch"
    )

    left, right = st.columns(2)

    with left:

        show_chart(
            ratios_df,
            ["net_profit_margin", "return_on_assets"],
            "Profitability Ratios (%)"
        )

        show_chart(
            ratios_df,
            ["current_ratio"],
            "Liquidity Trend (x)"
        )

    with right:

        show_chart(
            ratios_df,
            ["debt_to_equity"],
            "Debt-to-Equity Trend (x)"
        )

        show_chart(
            ratios_df,
            ["interest_coverage"],
            "Interest Coverage Trend (x)"
        )


# RISK ASSESSMENT

with tab3:

    st.subheader(
        f"Financial Risk Assessment — FY{selected_year}"
    )

    high_count = sum(
        flag["severity"].lower() == "high"
        for flag in selected_flags
    )

    medium_count = sum(
        flag["severity"].lower() == "medium"
        for flag in selected_flags
    )

    c1, c2, c3 = st.columns(3)

    c1.metric("Total Anomalies", len(selected_flags))

    c2.metric("High Severity", high_count)

    c3.metric("Medium Severity", medium_count)

    if not selected_flags:

        st.success(
            "No anomalies detected by available checks."
        )

    for number, flag in enumerate(
        selected_flags, start=1
    ):

        with st.expander(
            f"{number}. {flag['message']}",
            expanded=True
        ):

            if flag["severity"].lower() == "high":

                st.error(
                    f"Severity: {flag['severity']}"
                )

            else:

                st.warning(
                    f"Severity: {flag['severity']}"
                )

            st.markdown("**Explanation**")
            st.write(flag["explanation"])

            st.markdown("**Financial Risk**")
            st.write(flag["risk"])

            st.markdown("**Management Question**")
            st.write(flag["question"])


# FINANCIAL STATEMENTS

with tab4:

    st.subheader("Normalized Financial Statements")

    display_df = financial_df.T.copy()

    display_df.index = [
        name.replace("_", " ").title()
        for name in display_df.index
    ]

    st.dataframe(
        display_df,
        width="stretch"
    )


# EXCEL REPORT GENERATION

st.divider()

st.subheader("Download Financial Analysis Report")

anomaly_records = []

for year, flags in all_flags.items():

    for flag in flags:

        anomaly_records.append({
            "Financial Year": year,
            "Anomaly": flag["message"],
            "Severity": flag["severity"],
            "Explanation": flag["explanation"],
            "Risk": flag["risk"],
            "Management Question": flag["question"]
        })

anomalies_df = pd.DataFrame(
    anomaly_records,
    columns=[
        "Financial Year",
        "Anomaly",
        "Severity",
        "Explanation",
        "Risk",
        "Management Question"
    ]
)

output = BytesIO()

with pd.ExcelWriter(
    output,
    engine="xlsxwriter"
) as writer:

    financial_df.T.to_excel(
        writer,
        sheet_name="Financial Statements"
    )

    ratios_df.to_excel(
        writer,
        sheet_name="Financial Ratios"
    )

    anomalies_df.to_excel(
        writer,
        sheet_name="Risk Assessment",
        index=False
    )

    for worksheet in writer.sheets.values():

        worksheet.set_column("A:A", 28)
        worksheet.set_column("B:F", 24)
        worksheet.freeze_panes(1, 1)

    writer.sheets["Risk Assessment"].set_column(
        "D:F", 55
    )

st.download_button(
    label="Download Excel Analysis Report",
    data=output.getvalue(),
    file_name="Financial_Analysis_Report.xlsx",
    mime=(
        "application/vnd.openxmlformats-"
        "officedocument.spreadsheetml.sheet"
    )
)

st.divider()

st.caption(
    "Financial Statement Analyzer | "
    "Rule-based financial risk detection. "
    "Anomalies are indicators for further investigation "
    "and not conclusive evidence of fraud."
)
