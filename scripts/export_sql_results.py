"""Execute the business SQL and export its result sets to one workbook."""

import math
import re
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from load_mysql import load_mysql_connector, required_environment


ROOT = Path(__file__).resolve().parents[1]
SQL_PATH = ROOT / "sql" / "business_analysis.sql"
RESULT_PATH = ROOT / "data" / "interim" / "upi_sql_business_results.xlsx"
PYTHON_RESULTS_PATH = ROOT / "data" / "interim" / "upi_phase3_statistical_analysis.xlsx"
EXPECTED_QUERY_COUNT = 16


def read_query_sections():
    """Extract labeled single-statement queries, ignoring SQL line comments."""
    contents = SQL_PATH.read_text(encoding="utf-8")
    matches = list(re.finditer(
        r"(?m)^-- Query (\d{2}):\s*(.+)$",
        contents,
    ))
    if len(matches) != EXPECTED_QUERY_COUNT:
        raise ValueError(
            "Expected {} labeled queries, found {}".format(
                EXPECTED_QUERY_COUNT, len(matches)
            )
        )

    queries = []
    for index, match in enumerate(matches):
        end = matches[index + 1].start() if index + 1 < len(matches) else len(contents)
        section = contents[match.end():end]
        sql = "\n".join(
            line for line in section.splitlines()
            if not line.lstrip().startswith("--")
        ).strip().rstrip()
        if not sql.endswith(";"):
            raise ValueError("Query {} is missing its terminator".format(match[1]))
        sql = sql[:-1].strip()
        if not sql:
            raise ValueError("Query {} is empty".format(match[1]))
        queries.append((match[1], match[2].strip(), sql))
    return queries


def safe_sheet_name(number, title, used_names):
    """Create a unique Excel sheet name from a numbered query title."""
    cleaned = re.sub(r"[\[\]:*?/\\]", " ", title).strip()
    base = "Q{} {}".format(number, cleaned)[:31]
    name = base
    suffix = 2
    while name in used_names:
        ending = " ({})".format(suffix)
        name = base[:31 - len(ending)] + ending
        suffix += 1
    used_names.add(name)
    return name


def fetch_query_results(cursor, queries):
    """Execute every query independently and retain its column names and rows."""
    results = []
    used_names = {"Read Me"}
    for number, title, sql in queries:
        cursor.execute(sql)
        if cursor.description is None:
            raise ValueError("Query {} returned no result-set metadata".format(number))
        columns = [item[0] for item in cursor.description]
        records = cursor.fetchall()
        frame = pd.DataFrame(records, columns=columns)
        results.append((
            safe_sheet_name(number, title, used_names),
            title,
            frame,
        ))
    return results


def compare_sql_with_python(results):
    """Compare selected SQL outputs with the completed statistical workbook."""
    if not PYTHON_RESULTS_PATH.exists():
        raise FileNotFoundError(
            "Python comparison workbook is missing: {}".format(
                PYTHON_RESULTS_PATH
            )
        )
    python_monthly = pd.read_excel(
        PYTHON_RESULTS_PATH, sheet_name="Monthly Role KPIs"
    )
    python_monthly = python_monthly.loc[
        python_monthly["participant_role"].eq("remitter")
    ].sort_values("reporting_period")
    sql_monthly = results[1][2].sort_values("month_key")
    comparisons = []

    def add_comparison(name, period, metric, sql_value, python_value):
        sql_number = float(sql_value)
        python_number = float(python_value)
        difference = sql_number - python_number
        comparisons.append({
            "comparison": name,
            "reporting_period": period,
            "metric": metric,
            "sql_value": sql_number,
            "python_value": python_number,
            "sql_minus_python": difference,
            "status": (
                "PASS"
                if math.isclose(
                    sql_number,
                    python_number,
                    rel_tol=1e-10,
                    abs_tol=1e-10,
                )
                else "MISMATCH"
            ),
        })

    if len(sql_monthly) != len(python_monthly):
        comparisons.append({
            "comparison": "Q02 monthly remitter KPIs",
            "reporting_period": "ALL",
            "metric": "row_count",
            "sql_value": len(sql_monthly),
            "python_value": len(python_monthly),
            "sql_minus_python": len(sql_monthly) - len(python_monthly),
            "status": "MISMATCH",
        })
    shared_periods = sorted(
        set(sql_monthly["month_key"]) & set(python_monthly["reporting_period"])
    )
    if len(shared_periods) != 24:
        comparisons.append({
            "comparison": "Q02 monthly remitter KPIs",
            "reporting_period": "ALL",
            "metric": "shared_reporting_months",
            "sql_value": len(shared_periods),
            "python_value": 24,
            "sql_minus_python": len(shared_periods) - 24,
            "status": "MISMATCH",
        })

    sql_by_month = sql_monthly.set_index("month_key")
    python_by_month = python_monthly.set_index("reporting_period")
    monthly_mapping = (
        ("eligible_bank_rows", "eligible_rows"),
        ("eligible_volume_mn", "eligible_volume_mn"),
        ("volume_weighted_approval_percent", "volume_weighted_approved_percent"),
        (
            "volume_weighted_business_declined_percent",
            "volume_weighted_business_declined_percent",
        ),
        (
            "volume_weighted_technical_declined_percent",
            "volume_weighted_technical_declined_percent",
        ),
    )
    for period in shared_periods:
        for sql_column, python_column in monthly_mapping:
            add_comparison(
                "Q02 monthly remitter KPIs",
                period,
                sql_column,
                sql_by_month.loc[period, sql_column],
                python_by_month.loc[period, python_column],
            )

    sql_reversal = results[15][2]
    python_reversal = pd.read_excel(
        PYTHON_RESULTS_PATH, sheet_name="Reversal Sensitivity"
    ).iloc[0]
    reversal_mapping = (
        (
            "Observed archive values (all valid months)",
            "eligible_rows",
            "source_valid_rows_all_months",
        ),
        (
            "Observed archive values (all valid months)",
            "eligible_reversal_count_mn",
            "source_valid_reversal_count_mn_all_months",
        ),
        (
            "Observed archive values (all valid months)",
            "reversal_count_weighted_success_percent",
            "observed_weighted_success_all_months_percent",
        ),
        (
            "Review-gated primary KPI",
            "eligible_rows",
            "primary_kpi_rows_after_month_review",
        ),
        (
            "Review-gated primary KPI",
            "eligible_reversal_count_mn",
            "primary_kpi_reversal_count_mn",
        ),
        (
            "Review-gated primary KPI",
            "reversal_count_weighted_success_percent",
            "primary_kpi_weighted_success_percent",
        ),
    )
    for basis, sql_column, python_column in reversal_mapping:
        sql_rows = sql_reversal.loc[
            sql_reversal["result_basis"].eq(basis)
        ]
        if len(sql_rows) != 1:
            raise ValueError(
                "Supplemental SQL result is missing its expected basis: {}".format(
                    basis
                )
            )
        add_comparison(
            "Q16 reversal sensitivity",
            "ALL",
            "{} ({})".format(sql_column, basis),
            sql_rows.iloc[0][sql_column],
            python_reversal[python_column],
        )
    return pd.DataFrame(comparisons)


def style_sheet(worksheet):
    """Apply simple workbook navigation and readable column widths."""
    worksheet.freeze_panes = "A2"
    if worksheet.max_row > 1 and worksheet.max_column > 0:
        worksheet.auto_filter.ref = worksheet.dimensions
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for column_number in range(1, worksheet.max_column + 1):
        letter = worksheet.cell(1, column_number).column_letter
        values = [
            str(worksheet.cell(row, column_number).value)
            for row in range(1, min(worksheet.max_row, 250) + 1)
            if worksheet.cell(row, column_number).value is not None
        ]
        worksheet.column_dimensions[letter].width = min(
            max(max((len(value) for value in values), default=12) + 2, 12),
            38,
        )
        header = str(worksheet.cell(1, column_number).value or "").lower()
        if "percent" in header or "percentage" in header:
            number_format = "0.00"
        elif any(token in header for token in ("_mn", "volume", "value", "count")):
            number_format = "#,##0.00"
        else:
            number_format = None
        if number_format:
            for row in range(2, worksheet.max_row + 1):
                worksheet.cell(row, column_number).number_format = number_format


def excel_value_matches(expected, actual):
    """Compare SQL values with the values read back from Excel."""
    if expected is None or pd.isna(expected):
        return actual is None
    if isinstance(expected, Decimal):
        return isinstance(actual, (int, float)) and math.isclose(
            float(expected), float(actual), rel_tol=1e-14, abs_tol=1e-14
        )
    if isinstance(expected, (int, float)) and isinstance(actual, (int, float)):
        return math.isclose(expected, actual, rel_tol=1e-14, abs_tol=1e-14)
    if isinstance(expected, (date, datetime)) and isinstance(actual, (date, datetime)):
        expected_date = expected.date() if isinstance(expected, datetime) else expected
        actual_date = actual.date() if isinstance(actual, datetime) else actual
        return expected_date == actual_date
    return expected == actual


def write_results_workbook(results, comparisons):
    """Write all result sets and verify exported worksheet data."""
    temporary_path = RESULT_PATH.with_name(RESULT_PATH.stem + ".writing.xlsx")
    if RESULT_PATH.exists():
        raise FileExistsError(
            "Refusing to overwrite an existing SQL results workbook: {}".format(
                RESULT_PATH
            )
        )
    if temporary_path.exists():
        raise FileExistsError(
            "Refusing to overwrite an existing temporary workbook: {}".format(
                temporary_path
            )
        )

    readme = pd.DataFrame([
        ("Database", "upi_payment_analytics"),
        ("Query count", len(results)),
        ("Exported at", datetime.now().astimezone().isoformat(timespec="seconds")),
        (
            "Reversal results",
            "Query 07 uses the review-gated KPI view. Supplemental query 16 "
            "shows observed-valid and review-gated results separately.",
        ),
        (
            "Number formats",
            "Workbook number formats change display only; SQL result values "
            "are not rounded before export.",
        ),
    ], columns=["Item", "Details"])
    frames = (
        [("Read Me", "Export notes", readme)]
        + results
        + [("SQL vs Python", "Selected KPI comparisons", comparisons)]
    )

    try:
        with pd.ExcelWriter(temporary_path, engine="openpyxl") as writer:
            for sheet_name, _, frame in frames:
                frame.to_excel(writer, sheet_name=sheet_name, index=False)
            for worksheet in writer.book.worksheets:
                style_sheet(worksheet)

        workbook = load_workbook(temporary_path, data_only=True)
        expected_sheets = [name for name, _, _ in frames]
        if workbook.sheetnames != expected_sheets:
            raise ValueError("SQL workbook has unexpected worksheet names")
        for sheet_name, _, frame in frames:
            worksheet = workbook[sheet_name]
            if worksheet.max_row != len(frame) + 1:
                raise ValueError(
                    "{} exported row count differs from SQL result".format(
                        sheet_name
                    )
                )
            if worksheet.freeze_panes != "A2":
                raise ValueError("{} lacks a frozen header".format(sheet_name))
            if len(frame.columns) and not worksheet.auto_filter.ref:
                raise ValueError("{} lacks an Excel filter".format(sheet_name))
            for row_number, values in enumerate(
                frame.itertuples(index=False, name=None), start=2
            ):
                for column_number, expected in enumerate(values, start=1):
                    actual = worksheet.cell(row_number, column_number).value
                    if not excel_value_matches(expected, actual):
                        raise ValueError(
                            "{} cell {},{} differs from the SQL result".format(
                                sheet_name, row_number, column_number
                            )
                        )
        workbook.close()
        temporary_path.replace(RESULT_PATH)
    except Exception:
        if temporary_path.exists():
            temporary_path.unlink()
        raise


def main():
    """Connect with local environment credentials, execute and export queries."""
    queries = read_query_sections()
    config = required_environment()
    connector = load_mysql_connector()
    connection = connector.connect(**config)
    try:
        cursor = connection.cursor()
        results = fetch_query_results(cursor, queries)
    finally:
        connection.close()

    comparisons = compare_sql_with_python(results)
    write_results_workbook(results, comparisons)
    print("SQL execution and workbook validation: PASS")
    print("Business SQL queries executed: {}".format(len(queries)))
    print("SQL/Python KPI comparisons: {}".format(
        comparisons["status"].value_counts().to_dict()
    ))
    for sheet_name, _, frame in results:
        print("{}: {} rows".format(sheet_name, len(frame)))
    print("SQL results workbook: {}".format(RESULT_PATH))


if __name__ == "__main__":
    main()
