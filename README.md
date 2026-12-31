# FinSight Analytics

### Financial Statement Analysis & Risk Intelligence

FinSight Analytics is an automated financial analysis application designed to evaluate corporate financial performance, identify potential financial risks, and generate professional financial reports.

The application converts multi-year financial statements into actionable insights through financial ratio analysis, historical trend analysis, and rule-based anomaly detection.

## Live Application

Access the deployed application through Streamlit Community Cloud.

[Launch FinSight Analytics]([https://finsight-analytics-2nfiqtx7hl6psrhjxseyrz.streamlit.app](https://finsight-financial-analyzer.streamlit.app/?utm_source=chatgpt.com))

## Project Objectives

- Automate financial statement analysis.
- Identify potential financial anomalies and warning signs.
- Evaluate profitability, liquidity, leverage, and financial performance.
- Reduce manual financial screening efforts.
- Generate structured financial dashboards and reports.

## Key Features

### 1. Financial Data Processing

- Excel and CSV file support.
- Multi-year financial statement analysis.
- Support for Screener.in financial exports.
- Financial statement label normalization.
- Missing financial data handling.

### 2. Financial Ratio Analysis

The application evaluates key financial metrics, including:

- Net Profit Margin
- Current Ratio
- Debt-to-Equity Ratio
- Interest Coverage Ratio
- Return on Assets
- Year-on-Year Revenue Growth

### 3. Financial Risk Detection

A rule-based screening system identifies potential financial anomalies, including unusual financial movements and deteriorating financial ratios.

The application provides:

- Financial risk classification.
- Severity-based anomaly alerts.
- Financial strengths and weaknesses.
- Potential explanations for detected anomalies.
- Priority management investigation questions.

### 4. Interactive Financial Dashboard

The Streamlit dashboard provides:

- Executive financial summary.
- Financial performance indicators.
- Historical financial trends.
- Profitability analysis.
- Financial ratio visualization.
- Financial risk assessment.
- Normalized financial statements.

### 5. Automated Excel Reporting

Users can download a professionally formatted Excel workbook containing five dedicated worksheets:

| Worksheet | Description |
|---|---|
| Executive Dashboard | Key financial indicators and executive summary |
| Financial Statements | Normalized historical financial data |
| Ratio Analysis | Multi-year financial ratio calculations |
| Financial Trends | Financial performance charts and growth analysis |
| Risk Assessment | Financial anomalies and investigation questions |

## Application Architecture

```text
Financial Statements (Excel / CSV)
              |
              v
      Financial Data Parser
              |
              v
       Label Normalization
              |
              v
      Financial Ratio Analysis
              |
              v
      Rule-Based Risk Detection
              |
              v
      Financial Interpretation
              |
              v
      Interactive Dashboard
              |
              v
      Downloadable Excel Report
```

## Technology Stack

| Technology | Purpose |
|---|---|
| Python | Application logic and financial calculations |
| Pandas | Financial data processing |
| NumPy | Numerical operations |
| Streamlit | Interactive web application |
| Plotly | Interactive financial visualization |
| Matplotlib | Data visualization |
| OpenPyXL | Excel data processing |
| XlsxWriter | Excel report generation |
| Pytest | Automated testing |
| Git and GitHub | Version control |
| Streamlit Community Cloud | Application deployment |

## Project Structure

```text
finsight-analytics/
|
|-- app.py
|-- analyze.py
|-- checks.py
|-- parser.py
|-- screener_parser.py
|-- normalizer.py
|-- interpreter.py
|-- risk_summary.py
|-- excel_report.py
|-- requirements.txt
|-- README.md
|-- .gitignore
|-- data/
|-- tests/
```

## How to Run Locally

Clone the repository:

```bash
git clone https://github.com/Freakokok/finsight-analytics.git
```

Navigate to the project directory:

```bash
cd finsight-analytics
```

Install the required dependencies:

```bash
pip install -r requirements.txt
```

Launch the application:

```bash
python -m streamlit run app.py
```

## How to Use

1. Open the application.
2. Upload an Excel or CSV financial statement.
3. Alternatively, select the built-in sample company.
4. Select the financial year for analysis.
5. Review the executive financial summary.
6. Explore financial trends and ratios.
7. Review detected financial anomalies.
8. Download the Excel financial analysis report.

## Testing and Validation

The project includes automated tests for financial analysis and anomaly detection.

Run the test suite using:

```bash
python -m pytest
```

Financial statements from companies such as TCS and Swiggy have also been used during application development and functional testing.

## Business Applications

- Financial statement analysis
- Equity research
- Credit risk screening
- Financial due diligence
- Corporate financial analysis
- Preliminary audit risk assessment
- Financial performance monitoring

## Limitations

- Analysis depends on the accuracy and completeness of uploaded financial statements.
- Certain financial ratios may be unavailable when required data is missing.
- Risk thresholds are rule-based and may vary across industries.
- Financial anomalies indicate areas requiring further investigation and are not conclusive evidence of fraud.
- The application is not a substitute for professional auditing, credit ratings, or investment analysis.

## Author

**Akshit Kumar**

B.Com (Hons.) | Shri Ram College of Commerce  
University of Delhi

Finance | Business Analytics | Financial Modelling

## Disclaimer

FinSight Analytics is an independent educational and portfolio project developed for financial analysis and research purposes.
