"""FinSight's presentation-ready Excel export.

The analysis engine remains the source of financial amounts, its existing
ratios, and risk assessments. This module also calculates transparent,
export-only annual growth measures from normalized statement data.
It creates a five-sheet XLSX using the existing XlsxWriter dependency.
"""

from datetime import datetime, timezone
from io import BytesIO
import math
import re
from textwrap import wrap

import xlsxwriter


NAVY = "#142D47"
NAVY2 = "#21476B"
TEAL = "#087F83"
BLUE = "#326C9B"
INK = "#20364A"
MUTED = "#587084"
PALE = "#EDF4F8"
WHITE = "#FFFFFF"
BG = "#F3F6F9"
LINE = "#D7E2EB"
RED = "#A62737"
RED_BG = "#FCE8EB"
AMBER = "#945900"
AMBER_BG = "#FFF0CE"
GREEN = "#17634A"
GREEN_BG = "#E5F3ED"

PERCENT_KEYS = {"net_profit_margin", "return_on_assets", "revenue_growth"}
EXPORT_GROWTH = {
    "revenue_yoy_growth": ("revenue", "percent"),
    "net_profit_yoy_growth": ("net_profit", "percent"),
    "net_profit_yoy_change": ("net_profit", "amount"),
}
AMOUNT_FORMAT = '#,##0.00;[Red](#,##0.00);0.00'
PERCENT_FORMAT = '0.00%;[Red](0.00%);0.00%'
MULTIPLE_FORMAT = '0.00"x";[Red](0.00"x");0.00"x"'
INTEGER_FORMAT = '#,##0'
RATIO_DESCRIPTIONS = {
    "net_profit_margin": "Net profit as a share of revenue.",
    "return_on_assets": "Profitability relative to the asset base.",
    "revenue_growth": "Revenue growth supplied by the existing analysis engine.",
    "revenue_yoy_growth": "Report calculation: current revenue / prior annual revenue - 1; positive prior revenue required.",
    "net_profit_yoy_growth": "Report calculation: current net profit / prior annual net profit - 1; positive prior profit required.",
    "current_ratio": "Short-term assets relative to short-term liabilities.",
    "debt_to_equity": "Debt relative to equity. Interpret alongside equity and the business model.",
    "interest_coverage": "Ability to cover interest expense from earnings.",
}
NAMES = {
    "net_profit_margin": "Net Profit Margin",
    "return_on_assets": "Return on Assets",
    "revenue_growth": "Revenue Growth (Engine)",
    "revenue_yoy_growth": "Revenue Growth (YoY)",
    "net_profit_yoy_growth": "Net Profit Growth (YoY)",
    "net_profit_yoy_change": "Net Profit Change (YoY)",
    "current_ratio": "Current Ratio",
    "debt_to_equity": "Debt-to-Equity",
    "interest_coverage": "Interest Coverage",
    "operating_cash_flow": "Operating Cash Flow",
    "net_profit": "Net Profit",
    "operating_profit": "Operating Profit",
    "total_assets": "Total Assets",
    "total_liabilities": "Total Liabilities",
    "ebit": "EBIT",
    "ebitda": "EBITDA",
}
FINANCIAL_ORDER = (
    "revenue", "operating_profit", "net_profit", "total_assets",
    "total_liabilities", "total_equity", "equity", "total_debt",
    "debt", "current_assets", "current_liabilities",
    "operating_cash_flow", "investing_cash_flow", "financing_cash_flow",
)
RATIO_ORDER = (
    "revenue_growth", "net_profit_margin", "return_on_assets",
    "current_ratio", "debt_to_equity", "interest_coverage",
)


def _label(key):
    return NAMES.get(str(key), str(key).replace("_", " ").title())


def _year_label(year):
    year = str(year)
    return year if year.upper().startswith("FY") else f"FY{year}"


def _number(value):
    """Return a finite number, distinguishing missing information from zero."""
    if value is None or isinstance(value, bool):
        return None
    try:
        number = float(value)
        return number if math.isfinite(number) else None
    except (TypeError, ValueError, OverflowError):
        return None


def _ratio_value(key, value):
    number = _number(value)
    # FinSight's format_value() expects these three ratios in percentage points.
    if number is not None and key in PERCENT_KEYS:
        return number / 100
    return number



def _annual_year(year):
    """Recognize the same integer / FY labels already used by FinSight."""
    match = re.fullmatch(r"(?:FY\s*)?(\d{4})", str(year).strip(), re.IGNORECASE)
    return int(match.group(1)) if match else None


def _consecutive(previous, current):
    left, right = _annual_year(previous), _annual_year(current)
    return left is not None and right is not None and right - left == 1


def _growth_values(data, years):
    """Export-only calculations. No mutation of the analysis engine's ratios."""
    result = {}
    for i, year in enumerate(years):
        result[year] = {key: None for key in EXPORT_GROWTH}
        if i == 0 or not _consecutive(years[i - 1], year):
            continue
        for key, (metric, kind) in EXPORT_GROWTH.items():
            current = _number(data[year].get(metric))
            prior = _number(data[years[i - 1]].get(metric))
            if current is None or prior is None:
                continue
            if kind == "percent":
                # A negative or zero base makes a growth percentage misleading.
                if prior <= 0:
                    continue
                value = current / prior - 1
            else:
                value = current - prior
            result[year][key] = value if math.isfinite(value) else None
    return result


def _growth_formula(key, year_index, financial_rows):
    """Excel formula with guarded inputs and a cached result at report creation."""
    metric, kind = EXPORT_GROWTH[key]
    current = _cell_ref("Financial Statements", financial_rows[metric], year_index + 1)
    prior = _cell_ref("Financial Statements", financial_rows[metric], year_index)
    valid = f"AND(ISNUMBER({current}),ISNUMBER({prior})"
    if kind == "percent":
        valid += f",{prior}>0)"
        expression = f"{current}/{prior}-1"
    else:
        valid += ")"
        expression = f"{current}-{prior}"
    return f'=IF({valid},{expression},"")'


def _liquidity_missing_reason(data):
    if (_number(data.get("current_assets")) is None or
            _number(data.get("current_liabilities")) is None):
        return "Current asset/liability data missing"
    return "Current ratio inputs unusable"


def _leverage_missing_reason(data):
    equity = _number(data.get("total_equity", data.get("equity")))
    if equity is not None and equity <= 0:
        return "Equity is zero or negative"
    return "Debt/equity inputs unavailable"

def _keys(records, preferred):
    existing = list(dict.fromkeys(k for row in records.values() for k in row))
    return [k for k in preferred if k in existing] + [
        k for k in existing if k not in preferred
    ]


def _text(value, default="N/A"):
    if value is None:
        return default
    value = str(value).strip()
    return value[:32767] if value else default


def _items(value):
    if value is None:
        return []
    if isinstance(value, str):
        return [value] if value.strip() else []
    return [_text(item) for item in value if item is not None and str(item).strip()]


def report_filename(company_name, selected_year):
    """Safe, company-specific download filename."""
    company = re.sub(r"[^A-Za-z0-9_-]+", "_", str(company_name)).strip("_")[:75]
    year = re.sub(r"[^A-Za-z0-9_-]+", "_", _year_label(selected_year))[:30]
    return f"FinSight_{company or 'Company'}_{year}_Financial_Report.xlsx"


def _formats(workbook):
    """Use consistent corporate typography and colors across every worksheet."""
    def fmt(**props):
        return workbook.add_format({
            "font_name": "Calibri", "font_size": 10,
            "font_color": INK, "valign": "vcenter", **props,
        })

    forms = {
        "dashboard_bg": fmt(bg_color=BG),
        "title": fmt(bold=True, font_size=19, font_color=WHITE, bg_color=NAVY,
                     indent=1),
        "subtitle": fmt(font_size=10, font_color=WHITE, bg_color=NAVY2, indent=1),
        "section": fmt(bold=True, font_color=WHITE, bg_color=NAVY2, indent=1,
                       font_size=11),
        "note": fmt(font_color=MUTED, text_wrap=True, bg_color=PALE, indent=1),
        "body": fmt(text_wrap=True, bg_color=WHITE, bottom=1, bottom_color=LINE,
                    indent=1),
        "body_light": fmt(text_wrap=True, bg_color=PALE, bottom=1,
                          bottom_color=LINE, indent=1),
        "header": fmt(bold=True, font_color=WHITE, bg_color=NAVY2,
                      text_wrap=True, align="center", bottom=1, bottom_color=NAVY),
        "year_header": fmt(bold=True, font_color=WHITE, bg_color=TEAL,
                           text_wrap=True, align="center", bottom=1,
                           bottom_color=NAVY),
        "card_label": fmt(bold=True, font_color=MUTED, bg_color=WHITE, indent=1,
                          font_size=11),
        "card_text": fmt(bold=True, font_size=19, bg_color=WHITE, indent=1,
                         font_color=NAVY, text_wrap=True),
        "card_note": fmt(font_color=MUTED, font_size=9, bg_color=WHITE, indent=1),
        "missing": fmt(font_color=MUTED, align="right", bg_color=WHITE,
                       bottom=1, bottom_color=LINE),
        "missing_alt": fmt(font_color=MUTED, align="right", bg_color=PALE,
                           bottom=1, bottom_color=LINE),
        "chart_empty": fmt(font_color=MUTED, bg_color=WHITE, border=1,
                           border_color=LINE, align="center", text_wrap=True),
        "high": fmt(bold=True, font_color=RED, bg_color=RED_BG, text_wrap=True,
                    align="center"),
        "medium": fmt(bold=True, font_color=AMBER, bg_color=AMBER_BG,
                      text_wrap=True, align="center"),
        "low": fmt(bold=True, font_color=GREEN, bg_color=GREEN_BG,
                   text_wrap=True, align="center"),
        "neutral": fmt(bold=True, font_color=MUTED, bg_color=PALE,
                       text_wrap=True, align="center"),
        "good_text": fmt(font_color=GREEN, bg_color=GREEN_BG, text_wrap=True,
                         indent=1),
        "warning_text": fmt(font_color=AMBER, bg_color=AMBER_BG, text_wrap=True,
                            indent=1),
    }
    for kind, num in [("amount", AMOUNT_FORMAT), ("percent", PERCENT_FORMAT),
                      ("multiple", MULTIPLE_FORMAT), ("count", INTEGER_FORMAT)]:
        for suffix, bg in [("", WHITE), ("_alt", PALE), ("_selected", "#E2F2F2")]:
            forms[kind + suffix] = fmt(num_format=num, align="right", bg_color=bg,
                                       bottom=1, bottom_color=LINE,
                                       bold=suffix == "_selected")
        forms["card_" + kind] = fmt(bold=True, font_size=19, font_color=NAVY,
                                     bg_color=WHITE, num_format=num, indent=1)
    return forms


def _add_sheet(workbook, name, color, zoom=95):
    sheet = workbook.add_worksheet(name)
    sheet.hide_gridlines(2)
    sheet.set_tab_color(color)
    sheet.set_zoom(zoom)
    sheet.set_landscape()
    sheet.set_paper(9)  # A4
    sheet.set_margins(0.30, 0.30, 0.35, 0.55)
    sheet.fit_to_pages(1, 0)
    sheet.set_footer("&LFinSight Analytics&CPage &P of &N&RFinancial analysis", {"margin": 0.20})
    return sheet


def _title(sheet, formats, title, subtitle, last_col):
    sheet.set_row(0, 9)
    sheet.set_row(1, 31)
    sheet.set_row(2, 23)
    sheet.merge_range(1, 0, 1, last_col, title, formats["title"])
    sheet.merge_range(2, 0, 2, last_col, subtitle, formats["subtitle"])


def _note(sheet, formats, row, last_col, text, height=32):
    sheet.set_row(row, height)
    sheet.merge_range(row, 0, row, last_col, text, formats["note"])


def _write_value(sheet, row, col, value, kind, formats, style="", formula=None):
    if value is None:
        sheet.write_string(row, col, "N/A",
                           formats["missing_alt" if style == "_alt" else "missing"])
    elif formula is not None:
        sheet.write_formula(row, col, formula, formats[kind + style], value)
    else:
        sheet.write_number(row, col, value, formats[kind + style])


def _table(sheet, top, left, bottom, right, headers, name, formats):
    # True Excel tables provide filtering and professional table headers.
    sheet.add_table(top, left, bottom, right, {
        "name": name, "style": "Table Style Medium 2",
        "columns": [{"header": str(h), "header_format": formats["header"]}
                    for h in headers],
        "autofilter": True,
    })


def _matrix(sheet, formats, company, years, selected_year, records, keys,
            ratio_sheet=False, growth=None, financial_rows=None):
    """Keep complete original normalized financials/ratios, one row per item."""
    extra = 1 if ratio_sheet else 0
    last_col = len(years) + extra
    title = "Ratio Analysis" if ratio_sheet else "Financial Statements"
    _title(sheet, formats, title, f"{company} | {_year_label(selected_year)} selected",
           last_col)
    sheet.set_column(0, 0, 32)
    sheet.set_column(1, len(years), 19)
    if ratio_sheet:
        sheet.set_column(last_col, last_col, 62)
    note = (
        "Engine ratios retain their original values. The two YoY growth rows are calculated "
        "from consecutive annual statement values, with a positive prior-year base required. "
        "N/A indicates unavailable or undefined data."
        if ratio_sheet else
        "Source: uploaded financial statement or built-in sample, after FinSight "
        "normalization. Amounts retain the source's reported units. N/A = unavailable."
    )
    _note(sheet, formats, 4, last_col, note, 39 if ratio_sheet else 30)
    top = 6
    headers = ["Financial Ratio" if ratio_sheet else "Financial Item"] + [
        _year_label(y) for y in years
    ] + (["Interpretation / definition"] if ratio_sheet else [])
    body_last = top + max(len(keys), 1)
    _table(sheet, top, 0, body_last, last_col, headers,
           "FinSightRatioTable" if ratio_sheet else "FinSightFinancialTable", formats)
    sheet.set_row(top, 25)
    index = {}
    for col, year in enumerate(years, 1):
        if year == selected_year:
            sheet.write_string(top, col, _year_label(year), formats["year_header"])
    for i, key in enumerate(keys, top + 1):
        index[key] = i
        alt = "_alt" if (i - top) % 2 == 0 else ""
        sheet.set_row(i, 38 if key in EXPORT_GROWTH else (29 if ratio_sheet else 21))
        sheet.write_string(i, 0, _label(key),
                           formats["body_light" if alt else "body"])
        for col, year in enumerate(years, 1):
            style = "_selected" if year == selected_year else alt
            if ratio_sheet and key in EXPORT_GROWTH:
                value = growth[year].get(key)
                kind = EXPORT_GROWTH[key][1]
                formula = (_growth_formula(key, col - 1, financial_rows)
                           if value is not None else None)
                _write_value(sheet, i, col, value, kind, formats, style, formula)
            else:
                raw = records[year].get(key)
                value = _ratio_value(key, raw) if ratio_sheet else _number(raw)
                kind = (("percent" if key in PERCENT_KEYS else "multiple")
                        if ratio_sheet else "amount")
                _write_value(sheet, i, col, value, kind, formats, style)
        if ratio_sheet:
            sheet.write_string(i, last_col,
                               RATIO_DESCRIPTIONS.get(key,
                               "Ratio calculated by the FinSight analysis engine."),
                               formats["body_light" if alt else "body"])
    if not keys:
        sheet.write_string(top + 1, 0, "No data available", formats["body"])
    sheet.freeze_panes(top + 1, 1)
    sheet.repeat_rows(top)
    sheet.print_area(0, 0, body_last, last_col)
    return index


def _cell_ref(sheet_name, row, col):
    from xlsxwriter.utility import xl_rowcol_to_cell
    return "'" + sheet_name.replace("'", "''") + "'!" + xl_rowcol_to_cell(
        row, col, row_abs=True, col_abs=True
    )


def _build_trends(sheet, formats, company, years, selected_year, financial_data,
                  all_ratios, financial_rows, ratio_rows, growth):
    """Two smaller historical tables with linked values and true chart gaps."""
    groups = [
        ("REPORTED FINANCIAL PERFORMANCE", "FinSightPerformanceTable", [
            ("financial", "revenue", "Revenue"),
            ("financial", "net_profit", "Net Profit"),
            ("financial", "operating_profit", "Operating Profit"),
            ("financial", "total_assets", "Total Assets"),
            ("financial", "total_liabilities", "Total Liabilities"),
            ("financial", "operating_cash_flow", "Operating Cash Flow"),
        ]),
        ("GROWTH, PROFITABILITY & FINANCIAL HEALTH", "FinSightHealthTable", [
            ("growth", "revenue_yoy_growth", "Revenue Growth %"),
            ("growth", "net_profit_yoy_growth", "Net Profit Growth %"),
            ("growth", "net_profit_yoy_change", "Net Profit Change"),
            ("ratio", "net_profit_margin", "Net Profit Margin"),
            ("ratio", "return_on_assets", "Return on Assets"),
            ("ratio", "current_ratio", "Current Ratio"),
            ("ratio", "debt_to_equity", "Debt-to-Equity"),
            ("ratio", "interest_coverage", "Interest Coverage"),
        ]),
    ]
    max_col = 9
    _title(sheet, formats, "Financial Trends",
           f"{company} | Historical performance across all available years", max_col)
    sheet.set_column(0, 0, 17)
    sheet.set_column(1, max_col, 18.5)
    sheet.set_zoom(90)
    _note(sheet, formats, 4, max_col,
          "Financial amounts retain source-reported units. Blank numeric cells indicate "
          "unavailable or undefined observations; charts leave these as gaps.", 31)

    chart_info = {}
    section_row = 6
    for group_title, table_name, metrics in groups:
        sheet.set_row(section_row, 23)
        sheet.merge_range(section_row, 0, section_row, max_col,
                          group_title, formats["section"])
        top = section_row + 1
        end = top + len(years)
        headers = ["Financial Year"] + [header for _, _, header in metrics]
        _table(sheet, top, 0, end, len(headers) - 1, headers, table_name, formats)
        sheet.set_row(top, 34)
        for i, year in enumerate(years, 1):
            row = top + i
            sheet.set_row(row, 20)
            alt = "_alt" if i % 2 == 0 else ""
            style = "_selected" if year == selected_year else alt
            sheet.write_string(row, 0, _year_label(year),
                               formats["body_light" if alt else "body"])
            for col, (source, key, _) in enumerate(metrics, 1):
                if source == "growth":
                    value = growth[year][key]
                    kind = EXPORT_GROWTH[key][1]
                    if key in ratio_rows:
                        formula = "=" + _cell_ref("Ratio Analysis", ratio_rows[key], i)
                    else:
                        formula = (_growth_formula(key, i - 1, financial_rows)
                                   if value is not None else None)
                elif source == "ratio":
                    value = _ratio_value(key, all_ratios[year].get(key))
                    kind = "percent" if key in PERCENT_KEYS else "multiple"
                    formula = ("=" + _cell_ref("Ratio Analysis", ratio_rows[key], i)
                               if value is not None and key in ratio_rows else None)
                else:
                    value = _number(financial_data[year].get(key))
                    kind = "amount"
                    formula = ("=" + _cell_ref("Financial Statements", financial_rows[key], i)
                               if value is not None and key in financial_rows else None)
                ident = (source, key)
                spec = chart_info.setdefault(ident, {
                    "categories": ["Financial Trends", top + 1, 0, end, 0],
                    "values": ["Financial Trends", top + 1, col, end, col],
                    "categories_data": [_year_label(y) for y in years],
                    "values_data": [],
                })
                spec["values_data"].append(value)
                if value is None:
                    # Keep this an actual blank and explicitly retain None in the
                    # chart XML cache. A styled blank by itself can cache as zero.
                    sheet.write_blank(row, col, None, formats[kind + style])
                else:
                    _write_value(sheet, row, col, value, kind, formats, style, formula)
        section_row = end + 3

    # Explain data availability at its point of use.
    _note(sheet, formats, section_row - 1, max_col,
          "YoY calculations require consecutive financial years. Growth % requires a "
          "positive prior-year base. Net profit change is current minus prior profit "
          "in reported units, including changes in losses.", 36)
    missing_liquidity = sum(_number(all_ratios[y].get("current_ratio")) is None for y in years)
    nonpositive_equity = [y for y in years
                          if (_number(financial_data[y].get("total_equity",
                                                          financial_data[y].get("equity"))) is not None
                              and _number(financial_data[y].get("total_equity",
                                                               financial_data[y].get("equity"))) <= 0
                              and _number(all_ratios[y].get("debt_to_equity")) is None)]
    if missing_liquidity or nonpositive_equity:
        remarks = []
        if missing_liquidity:
            remarks.append(f"Current ratio unavailable for {missing_liquidity} of {len(years)} "
                           "periods. Check current assets and current liabilities.")
        if nonpositive_equity:
            labels = ", ".join(_year_label(y) for y in nonpositive_equity)
            remarks.append(f"Debt-to-equity not reported where equity was non-positive: {labels}.")
        _note(sheet, formats, section_row, max_col, " ".join(remarks), 39)
        section_row += 1
    sheet.freeze_panes(0, 1)  # Keep the year column visible without pinning the tables above charts.
    return chart_info, section_row, max_col

def _chart(workbook, sheet, formats, chart_info, row, col, title, keys, *,
           chart_type="line", axis_format="amount", width=555, height=244,
           placeholder_cols=6, placeholder_rows=11, missing_reason=None):
    """Each chart is a genuine editable Excel chart referencing trend cells."""
    series = [(key, chart_info[key]) for key in keys if key in chart_info
              and any(value is not None for value in chart_info[key]["values_data"])]
    if not series:
        sheet.merge_range(row, col, row + placeholder_rows, col + placeholder_cols,
                          title + "\n" + (missing_reason or "Required financial data unavailable"),
                          formats["chart_empty"])
        return
    # Single-point line charts still display a marker for the available period.
    chart = workbook.add_chart({"type": chart_type})
    colors = [TEAL, NAVY2, "#D68B36", BLUE]
    for i, ((_, key), spec) in enumerate(series):
        color = colors[i % len(colors)]
        options = {
            "name": _label(key),
            "categories": spec["categories"],
            "values": spec["values"],
            "categories_data": spec["categories_data"],
            # Explicit cache prevents a missing data point from appearing as zero.
            "values_data": spec["values_data"],
        }
        if chart_type == "column":
            # Use the same fill for positive and negative observations. Some
            # spreadsheet viewers misrender negative bars with color inversion.
            options.update({"fill": {"color": color},
                            "border": {"none": True}})
        else:
            options.update({"line": {"color": color, "width": 2.25},
                            "marker": {"type": "circle", "size": 4,
                                       "border": {"color": color},
                                       "fill": {"color": WHITE}}})
        chart.add_series(options)
    chart.set_title({"name": title,
                     "name_font": {"name": "Calibri", "size": 13,
                                   "bold": True, "color": NAVY}})
    chart.set_chartarea({"border": {"color": LINE}, "fill": {"color": WHITE}})
    chart.set_plotarea({"border": {"none": True}, "fill": {"color": WHITE}})
    chart.set_legend({"position": "bottom", "font": {"name": "Calibri", "size": 9,
                                                        "color": INK}} if len(series) > 1
                     else {"none": True})
    chart.set_x_axis({"num_font": {"name": "Calibri", "size": 8, "color": MUTED},
                      "line": {"color": LINE}, "major_tick_mark": "none",
                      "label_position": "low",
                      "interval_unit": max(1, math.ceil(len(series[0][1]["values_data"]) / 10))})
    values = [v for _, spec in series for v in spec["values_data"] if v is not None]
    span = max(values) - min(values)
    if span == 0:
        span = abs(max(values))
    if not math.isfinite(span):
        span = 1.0
    # Ratio labels need enough precision to distinguish close tick marks.
    if axis_format == "multiple":
        decimals = 2 if span <= 0 else max(2, min(6, math.ceil(-math.log10(max(span / 6, 1e-12)))))
        num_format = "0." + "0" * decimals + '"x"'
    elif axis_format == "percent":
        scaled_span = span * 100
        decimals = 1 if scaled_span <= 0 else max(1, min(4, math.ceil(-math.log10(max(scaled_span / 6, 1e-12)))))
        num_format = "0." + "0" * decimals + "%"
    else:
        decimals = 0 if span <= 0 else max(0, min(4, math.ceil(-math.log10(max(span / 6, 1e-12)))))
        num_format = "#,##0" + ("." + "0" * decimals if decimals else "")
    chart.set_y_axis({"num_format": num_format, "num_font": {"name": "Calibri",
                       "size": 9, "color": MUTED},
                      "line": {"none": True}, "major_tick_mark": "none",
                      "major_gridlines": {"visible": True, "line": {"color": LINE}}})
    chart.show_blanks_as("gap")
    chart.set_size({"width": width, "height": height})
    sheet.insert_chart(row, col, chart, {"x_offset": 0, "y_offset": 0})


def _risk_level_format(level, formats):
    level = str(level).lower()
    if "high" in level:
        return formats["high"]
    if "medium" in level or "moderate" in level:
        return formats["medium"]
    if "low" in level:
        return formats["low"]
    return formats["neutral"]


def _wrapped_height(text, width, minimum=25, maximum=409):
    # Excel row heights use points, with a hard limit of 409 points.
    count = sum(max(1, len(wrap(line, width=max(1, width))))
                for line in str(text).splitlines() or [""])
    return min(maximum, max(minimum, count * 15 + 8))


def _dashboard(workbook, sheet, f, company, years, selected_year,
               financial_data, all_ratios, selected_risk, total_alerts,
               financial_rows, ratio_rows, chart_info, growth):
    # Presentation layout; 12 content columns, three narrow gutters.
    sheet.set_zoom(80)
    sheet.set_column_pixels(0, 0, 22)
    for col in range(1, 16):
        sheet.set_column_pixels(col, col, 16 if col in (4, 8, 12) else 90)
    sheet.set_column_pixels(16, 16, 22)
    for row in range(58):
        sheet.set_row_pixels(row, 20)
        for col in range(17):
            sheet.write_blank(row, col, None, f["dashboard_bg"])
    sheet.center_horizontally()
    sheet.set_paper(8)  # A3 landscape dashboard, one presentation page.
    sheet.fit_to_pages(1, 1)
    sheet.merge_range(1, 1, 2, 15, "FinSight Analytics  /  Executive Financial Dashboard", f["title"])
    sheet.merge_range(3, 1, 3, 15,
                      f"{company}   |   {_year_label(selected_year)}   |   "
                      f"{_year_label(years[0])}–{_year_label(years[-1])} history",
                      f["subtitle"])
    financial = financial_data[selected_year]
    ratios = all_ratios[selected_year]
    year_col = years.index(selected_year) + 1
    revenue_growth = growth[selected_year]["revenue_yoy_growth"]
    net_profit_change = growth[selected_year]["net_profit_yoy_change"]
    revenue_detail = (f"YoY growth: {revenue_growth:+.2%}"
                      if revenue_growth is not None else "Reported units")
    profit_detail = (f"YoY change: {net_profit_change:+,.2f}"
                     if net_profit_change is not None else "Reported units")
    cards = [
        ("Revenue", "financial", "revenue", "amount", revenue_detail),
        ("Net Profit", "financial", "net_profit", "amount", profit_detail),
        ("Net Profit Margin", "ratio", "net_profit_margin", "percent", "Profitability"),
        ("Debt-to-Equity", "ratio", "debt_to_equity", "multiple", "Leverage"),
        ("Current Ratio", "ratio", "current_ratio", "multiple", "Liquidity"),
        ("Return on Assets", "ratio", "return_on_assets", "percent", "Asset efficiency"),
        ("Operating Cash Flow", "financial", "operating_cash_flow", "amount", "Reported units"),
        ("Risk Alerts", "risk", "total_anomalies", "count", "Selected-year flags"),
    ]
    for i, (label, source, key, kind, detail) in enumerate(cards):
        col = [1, 5, 9, 13][i % 4]
        row = 5 if i < 4 else 10
        sheet.merge_range(row, col, row, col + 2, label, f["card_label"])
        number, reference = None, None
        if source == "financial":
            number = _number(financial.get(key))
            if key in financial_rows:
                reference = _cell_ref("Financial Statements", financial_rows[key], year_col)
        elif source == "ratio":
            number = _ratio_value(key, ratios.get(key))
            if key in ratio_rows:
                reference = _cell_ref("Ratio Analysis", ratio_rows[key], year_col)
        else:
            number = total_alerts
        sheet.merge_range(row + 1, col, row + 2, col + 2, "", f["card_" + kind])
        if number is None:
            sheet.write_string(row + 1, col, "N/A", f["card_text"])
            if key == "current_ratio":
                detail = _liquidity_missing_reason(financial)
            elif key == "debt_to_equity":
                detail = _leverage_missing_reason(financial)
            else:
                detail = "Data unavailable"
        elif reference:
            sheet.write_formula(row + 1, col, "=" + reference,
                                f["card_" + kind], number)
        else:
            sheet.write_number(row + 1, col, number, f["card_" + kind])
        sheet.merge_range(row + 3, col, row + 3, col + 2, detail, f["card_note"])

    level = _text(selected_risk.get("risk_level"), "Not assessed")
    sheet.merge_range(15, 1, 16, 3, level, _risk_level_format(level, f))
    summary = (f"{total_alerts} selected-year alerts"
               f"  |  High: {selected_risk.get('high_severity', 'N/A')}"
               f"  |  Medium: {selected_risk.get('medium_severity', 'N/A')}")
    sheet.merge_range(15, 5, 16, 15, summary, f["body"])
    sheet.merge_range(18, 1, 18, 15, "HISTORICAL PERFORMANCE", f["section"])
    _chart(workbook, sheet, f, chart_info, 19, 1, "Revenue", [
        ("financial", "revenue")], chart_type="column")
    _chart(workbook, sheet, f, chart_info, 19, 9, "Profitability", [
        ("financial", "net_profit"), ("financial", "operating_profit")])
    _chart(workbook, sheet, f, chart_info, 33, 1, "Operating Cash Flow", [
        ("financial", "operating_cash_flow")], chart_type="column")
    _chart(workbook, sheet, f, chart_info, 33, 9, "Profitability Ratios", [
        ("ratio", "net_profit_margin"), ("ratio", "return_on_assets")],
        axis_format="percent")
    sheet.merge_range(47, 1, 47, 15, "EXECUTIVE SUMMARY", f["section"])
    summary_text = _text(selected_risk.get("summary"), "No summary available.")
    sheet.merge_range(48, 1, 50, 15, summary_text, f["body"])
    # Expand the final row if a rule-generated narrative is unusually long.
    required = _wrapped_height(summary_text, 158, 45)
    if required > 45:
        sheet.set_row(50, min(409, required - 30))
    sheet.merge_range(52, 1, 53, 15,
                      "Amounts retain source-reported units. N/A = unavailable. "
                      "Charts show all available periods. See Risk Assessment for "
                      "findings and management questions.", f["note"])
    sheet.merge_range(54, 1, 55, 15,
                      "Screening output only. Risk alerts are indicators for further "
                      "investigation and do not establish fraud or a formal credit rating.",
                      f["note"])
    sheet.merge_range(57, 1, 57, 15,
                      "FinSight Analytics | Generated " +
                      datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
                      f["card_note"])
    sheet.print_area(0, 0, 57, 16)
    sheet.activate()


def _risk_sheet(sheet, f, company, years, selected_year, all_flags, selected_risk):
    last_col = 5
    _title(sheet, f, "Risk Assessment", f"{company} | {_year_label(selected_year)} selected",
           last_col)
    for col, width in enumerate([17, 42, 14, 54, 54, 54]):
        sheet.set_column(col, col, width)
    level = _text(selected_risk.get("risk_level"), "Not assessed")
    sheet.set_row(4, 27)
    sheet.merge_range(4, 0, 4, 1, level, _risk_level_format(level, f))
    sheet.merge_range(4, 2, 4, 5,
                      f"Selected year: {len(all_flags.get(selected_year, []))} alerts | "
                      f"High: {selected_risk.get('high_severity', 'N/A')} | "
                      f"Medium: {selected_risk.get('medium_severity', 'N/A')}", f["section"])
    summary = _text(selected_risk.get("summary"), "No summary available.")
    sheet.set_row(5, _wrapped_height(summary, 160, 31))
    sheet.merge_range(5, 0, 5, 5, summary, f["body"])

    row = 7
    sections = [
        ("FINANCIAL STRENGTHS", "strengths", "No strengths identified by available rules.", "good_text"),
        ("FINANCIAL WEAKNESSES", "weaknesses", "No weaknesses identified by available rules.", "warning_text"),
        ("COMBINED FINANCIAL RISKS", "combined_risks", "No combined risks identified.", "warning_text"),
        ("PRIORITY MANAGEMENT QUESTIONS", "management_questions",
         "No anomaly-based questions generated.", "body"),
    ]
    for title, key, empty, fmt in sections:
        sheet.set_row(row, 23)
        sheet.merge_range(row, 0, row, 5, title, f["section"])
        row += 1
        items = _items(selected_risk.get(key))
        for idx, item in enumerate(items or [empty], 1):
            line = f"{idx}. {item}" if items else item
            sheet.set_row(row, _wrapped_height(line, 160, 26))
            sheet.merge_range(row, 0, row, 5, line, f[fmt if items else "body"])
            row += 1
        row += 1

    sheet.set_row(row, 25)
    sheet.merge_range(row, 0, row, 5, "DETAILED ANOMALY LOG  /  ALL AVAILABLE YEARS",
                      f["section"])
    row += 1
    _note(sheet, f, row, 5, "The table contains all flagged items from the analysis engine. "
          "Use the Financial Year filter to view an individual year. "
          "No flagged anomalies does not establish that a company has no risk.", 30)
    row += 2
    headers = ["Financial Year", "Anomaly", "Severity", "Explanation",
               "Financial Risk", "Management Question"]
    flags = [(year, flag) for year in reversed(years) for flag in all_flags.get(year, [])]
    top = row
    if flags:
        _table(sheet, top, 0, top + len(flags), 5, headers, "FinSightRiskLog", f)
        sheet.set_row(top, 28)
        for i, (year, flag) in enumerate(flags, top + 1):
            values = [_year_label(year), _text(flag.get("message")),
                      _text(flag.get("severity")), _text(flag.get("explanation")),
                      _text(flag.get("risk")), _text(flag.get("question"))]
            sheet.set_row(i, max(_wrapped_height(t, w, 32) for t, w in
                                 zip(values, [17, 40, 14, 52, 52, 52])))
            style = f["body_light" if (i - top) % 2 == 0 else "body"]
            for col, value in enumerate(values):
                if col == 2:
                    level = value.lower()
                    style_for_value = f.get(level, f["neutral"])
                else:
                    style_for_value = style
                sheet.write_string(i, col, value, style_for_value)
        # Keep severity colors responsive if a reviewer edits a cell in Excel.
        for severity in ("high", "medium", "low"):
            sheet.conditional_format(top + 1, 2, top + len(flags), 2, {
                "type": "text", "criteria": "containing",
                "value": severity, "format": f[severity],
            })
        row = top + len(flags) + 1
    else:
        for col, header in enumerate(headers):
            sheet.write_string(top, col, header, f["header"])
        sheet.set_row(top, 26)
        sheet.set_row(top + 1, 34)
        sheet.merge_range(top + 1, 0, top + 1, 5,
                          "No anomalies were flagged by the available checks for any "
                          "of the analyzed financial years.", f["body"])
        row = top + 2
    _note(sheet, f, row + 1, 5,
          "Rule-based screening only. Thresholds may differ by industry. "
          "Review source disclosures, missing data and accounting context. "
          "Re-run FinSight after changing source data to refresh all risk findings.", 32)
    # Freeze only the title area so lengthy summaries do not lock the screen.
    sheet.freeze_panes(3, 0)
    sheet.set_paper(8)  # A3 for wider, narrative-rich risk log.
    sheet.print_area(0, 0, row + 1, last_col)


def build_excel_report(company_name, financial_data, all_ratios, all_flags,
                       selected_year, selected_risk):
    """Return XLSX bytes from the live FinSight analysis results.

    Parameters match the dictionaries and selected-year risk summary from app.py.
    The workbook is a report snapshot, preserving the analyzer's calculations.
    """
    if not financial_data or selected_year not in financial_data:
        raise ValueError("No financial data for the selected financial year.")
    years = sorted(financial_data.keys())
    all_ratios = {year: all_ratios.get(year, {}) for year in years}
    all_flags = {year: all_flags.get(year, []) for year in years}
    growth = _growth_values(financial_data, years)
    company = _text(str(company_name).replace("_", " "), "Company")
    output = BytesIO()
    with xlsxwriter.Workbook(output, {
        "in_memory": True, "strings_to_formulas": False,
        "strings_to_urls": False, "strings_to_numbers": False,
    }) as workbook:
        workbook.set_properties({
            "title": f"FinSight Financial Report - {company}",
            "subject": f"Financial statement analysis for {_year_label(selected_year)}",
            "author": "FinSight Analytics",
            "comments": "Generated from existing FinSight analysis outputs.",
        })
        f = _formats(workbook)
        dashboard = _add_sheet(workbook, "Executive Dashboard", TEAL, 80)
        financials = _add_sheet(workbook, "Financial Statements", NAVY2)
        ratios = _add_sheet(workbook, "Ratio Analysis", BLUE)
        trends = _add_sheet(workbook, "Financial Trends", TEAL, 85)
        risks = _add_sheet(workbook, "Risk Assessment", "#B06331", 80)
        financial_rows = _matrix(financials, f, company, years, selected_year,
                                 financial_data, _keys(financial_data, FINANCIAL_ORDER))
        ratio_keys = _keys(all_ratios, RATIO_ORDER)
        ratio_keys += [key for key in ("revenue_yoy_growth", "net_profit_yoy_growth")
                       if key not in ratio_keys]
        ratio_rows = _matrix(ratios, f, company, years, selected_year, all_ratios,
                             ratio_keys, ratio_sheet=True, growth=growth,
                             financial_rows=financial_rows)
        chart_info, next_row, last_col = _build_trends(
            trends, f, company, years, selected_year, financial_data, all_ratios,
            financial_rows, ratio_rows, growth)
        section = next_row + 2
        trends.set_row(section, 25)
        trends.merge_range(section, 0, section, last_col,
                           "DETAILED PERFORMANCE & FINANCIAL HEALTH", f["section"])
        trend_charts = [
            ("Assets vs Liabilities", [("financial", "total_assets"),
                                      ("financial", "total_liabilities")], "amount", "line", None),
            ("Revenue Growth (YoY)", [("growth", "revenue_yoy_growth")], "percent", "line",
             "Two consecutive years with positive prior revenue are required."),
            ("Liquidity", [("ratio", "current_ratio")], "multiple", "line",
             "Current ratio unavailable. Check current assets and current liabilities."),
            ("Leverage", [("ratio", "debt_to_equity")], "multiple", "line",
             "Debt-to-equity unavailable. Check debt and positive total equity."),
            ("Interest Coverage", [("ratio", "interest_coverage")], "multiple", "line", None),
            ("Net Profit Change (YoY)", [("growth", "net_profit_yoy_change")], "amount", "column",
             "Consecutive years of net profit are required."),
        ]
        for i, (title, series, kind, chart_type, reason) in enumerate(trend_charts):
            row = section + 1 + (i // 2) * 13
            col = 0 if i % 2 == 0 else 5
            _chart(workbook, trends, f, chart_info, row, col, title, series,
                   axis_format=kind, chart_type=chart_type, width=550, height=230,
                   placeholder_cols=3, placeholder_rows=10, missing_reason=reason)
        trends.print_area(0, 0, section + 39, last_col)
        trends.set_paper(8)
        trends.set_portrait()
        trends.center_horizontally()
        trends.fit_to_pages(1, 1)
        _risk_sheet(risks, f, company, years, selected_year, all_flags, selected_risk)
        _dashboard(workbook, dashboard, f, company, years, selected_year,
                   financial_data, all_ratios, selected_risk,
                   len(all_flags[selected_year]), financial_rows, ratio_rows, chart_info, growth)
    return output.getvalue()
