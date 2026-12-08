"""Extract the approved UPI source files into one traceable Excel workbook."""

import json
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill


ROOT = Path(__file__).resolve().parents[1]
RAW_ROOT = ROOT / "data" / "raw"
OUTPUT_PATH = ROOT / "data" / "interim" / "upi_data_exploration.xlsx"

ROLES = {
    "remitter": {
        "member_field": "upi_remitter_banks",
        "rank_field": "sr_no",
        "metric_fields": {
            "total_volume_mn": "total_volume_in_mn",
            "approved_percent": "approved_percent",
            "business_declined_percent": "bd_percent",
            "technical_declined_percent": "td_percent",
            "debit_reversal_count_mn": "total_debit_reversal_count_in_mn",
            "debit_reversal_success_percent": "debit_reversal_success_percent",
        },
    },
    "beneficiary": {
        "member_field": "upi_beneficiary_banks",
        "rank_field": "srno",
        "metric_fields": {
            "total_volume_mn": "total_volume_in_mn",
            "approved_percent": "approved_percent",
            "business_declined_percent": "bd_percent",
            "technical_declined_percent": "td_percent",
            "deemed_approved_percent": "deemed_approved_percent",
        },
    },
}

NATIONAL_COLUMNS = {
    "Month": "source_month_label",
    "No. of Banks live on UPI": "banks_live_on_upi",
    "Volume (In Mn.)": "upi_volume_mn",
    "Value (In Cr.)": "upi_value_crore",
}

REFERENCE_RECORDS = (
    {
        "role": "remitter",
        "bank": "State Bank of India",
        "values": {
            "total_volume_mn": "5368.74",
            "approved_percent": "93.66",
            "business_declined_percent": "5.92",
            "technical_declined_percent": "0.42",
            "debit_reversal_count_mn": "14.51",
            "debit_reversal_success_percent": "97.89",
        },
    },
    {
        "role": "remitter",
        "bank": "HDFC Bank Ltd.",
        "values": {
            "total_volume_mn": "1581.09",
            "approved_percent": "95.37",
            "business_declined_percent": "4.63",
            "technical_declined_percent": "0.01",
            "debit_reversal_count_mn": "3.51",
            "debit_reversal_success_percent": "98.73",
        },
    },
    {
        "role": "beneficiary",
        "bank": "Yes Bank Ltd.",
        "values": {
            "total_volume_mn": "8090.56",
            "approved_percent": "99.95",
            "business_declined_percent": "0.00",
            "technical_declined_percent": "0.04",
            "deemed_approved_percent": "0.00",
        },
    },
    {
        "role": "beneficiary",
        "bank": "State Bank of India",
        "values": {
            "total_volume_mn": "2060.53",
            "approved_percent": "99.53",
            "business_declined_percent": "0.16",
            "technical_declined_percent": "0.31",
            "deemed_approved_percent": "0.11",
        },
    },
)


def reporting_periods():
    """Build the approved monthly labels from April 2024 through March 2026."""
    periods = []
    year, month = 2024, 4
    while (year, month) <= (2026, 3):
        periods.append("{:04d}-{:02d}".format(year, month))
        month += 1
        if month == 13:
            year += 1
            month = 1
    return periods


def period_from_json_row(row, filename):
    """Build YYYY-MM from the source year and abbreviated month fields."""
    try:
        month_date = datetime.strptime(
            "{} {}".format(row["month"], row["year"]), "%b %Y"
        )
    except (KeyError, TypeError, ValueError) as error:
        raise ValueError(
            "{} has an invalid source year/month: {}".format(filename, error)
        ) from error
    return month_date.strftime("%Y-%m")


def expected_json_filenames(role):
    """Create the exact filenames expected for one participant role."""
    return {
        "ecosystem_{}_{}.json".format(role, period)
        for period in reporting_periods()
    }


def read_json_records(role):
    """Read each role's JSON files and map nested data.results rows to columns."""
    source_dir = RAW_ROOT / role
    files = sorted(source_dir.glob("ecosystem_*.json"))
    expected_names = expected_json_filenames(role)
    actual_names = {path.name for path in files}

    if actual_names != expected_names:
        missing = sorted(expected_names - actual_names)
        unexpected = sorted(actual_names - expected_names)
        raise ValueError(
            "{} JSON files do not match approved coverage; missing={}, "
            "unexpected={}".format(role, missing, unexpected)
        )

    config = ROLES[role]
    source_fields = {
        "id",
        config["rank_field"],
        config["member_field"],
        "product_name",
        "tab_name",
        "type_name",
        "year",
        "month",
        *config["metric_fields"].values(),
    }
    frames = []

    for path in files:
        with path.open("r", encoding="utf-8") as source_file:
            payload = json.load(source_file)

        try:
            source_records = payload["data"]["results"]
        except (KeyError, TypeError) as error:
            raise ValueError(
                "{} is missing the nested data.results list".format(path.name)
            ) from error

        if not isinstance(source_records, list):
            raise ValueError("{} data.results is not a list".format(path.name))
        if len(source_records) != 50:
            raise ValueError(
                "{} has {} records; expected 50".format(path.name, len(source_records))
            )

        filename_period = path.stem.rsplit("_", 1)[-1]
        mapped_records = []
        for row_number, source_record in enumerate(source_records, start=1):
            missing_fields = source_fields - set(source_record)
            if missing_fields:
                raise ValueError(
                    "{} result {} is missing fields: {}".format(
                        path.name, row_number, sorted(missing_fields)
                    )
                )

            row_period = period_from_json_row(source_record, path.name)
            if row_period != filename_period:
                raise ValueError(
                    "{} result {} reports {}, not {}".format(
                        path.name, row_number, row_period, filename_period
                    )
                )
            if source_record["type_name"] != role:
                raise ValueError(
                    "{} result {} has unexpected role {!r}".format(
                        path.name, row_number, source_record["type_name"]
                    )
                )

            record = {
                "source_filename": path.name,
                "source_row_number": row_number,
                "source_record_id": source_record["id"],
                "bank_rank": source_record[config["rank_field"]],
                "bank_name": source_record[config["member_field"]],
                "product_name": source_record["product_name"],
                "source_tab": source_record["tab_name"],
                "participant_role": source_record["type_name"],
                "reporting_year": source_record["year"],
                "reporting_month": source_record["month"],
                "reporting_period": row_period,
            }
            for output_column, source_field in config["metric_fields"].items():
                record[output_column] = source_record[source_field]
            mapped_records.append(record)

        frames.append(pd.DataFrame.from_records(mapped_records))

    return pd.concat(frames, ignore_index=True)


def period_from_excel_label(value, filename, row_number):
    """Convert the workbook's month label to a YYYY-MM reporting key."""
    try:
        return datetime.strptime(str(value).strip(), "%B-%Y").strftime("%Y-%m")
    except ValueError as error:
        raise ValueError(
            "{} row {} has an invalid month label {!r}".format(
                filename, row_number, value
            )
        ) from error


def read_national_records():
    """Read both national workbooks and concatenate their monthly records."""
    national_dir = RAW_ROOT / "national"
    files = sorted(
        path for path in national_dir.glob("*.xlsx")
        if not path.name.startswith("~$")
    )
    if len(files) != 2:
        raise ValueError(
            "Expected the two official national workbooks; found {}".format(
                len(files)
            )
        )

    expected_source_columns = list(NATIONAL_COLUMNS)
    frames = []
    for path in files:
        workbook = pd.ExcelFile(path, engine="openpyxl")
        if "Product Statistics" not in workbook.sheet_names:
            raise ValueError(
                "{} has no 'Product Statistics' worksheet".format(path.name)
            )

        source_frame = pd.read_excel(
            path,
            sheet_name="Product Statistics",
            dtype=object,
            keep_default_na=False,
            engine="openpyxl",
        )
        if list(source_frame.columns) != expected_source_columns:
            raise ValueError(
                "{} has unexpected columns: {}".format(
                    path.name, list(source_frame.columns)
                )
            )
        if len(source_frame) != 12:
            raise ValueError(
                "{} has {} rows; expected 12".format(path.name, len(source_frame))
            )

        frame = source_frame.rename(columns=NATIONAL_COLUMNS).copy()
        frame.insert(0, "source_filename", path.name)
        frame.insert(1, "source_row_number", range(2, len(frame) + 2))
        frame["reporting_period"] = [
            period_from_excel_label(label, path.name, row_number)
            for label, row_number in zip(
                frame["source_month_label"], frame["source_row_number"]
            )
        ]
        ordered_columns = [
            "source_filename",
            "source_row_number",
            "reporting_period",
            "source_month_label",
            "banks_live_on_upi",
            "upi_volume_mn",
            "upi_value_crore",
        ]
        frames.append(frame[ordered_columns])

    return pd.concat(frames, ignore_index=True)


def validate_coverage(frame, label):
    """Check all 24 expected reporting months appear in a data frame."""
    expected = reporting_periods()
    observed = sorted(set(frame["reporting_period"].tolist()))
    if observed != expected:
        missing = sorted(set(expected) - set(observed))
        unexpected = sorted(set(observed) - set(expected))
        raise ValueError(
            "{} monthly coverage mismatch; missing={}, unexpected={}".format(
                label, missing, unexpected
            )
        )


def validate_bank_frame(frame, role):
    """Check counts, source traceability, and one bank row per month."""
    if len(frame) != 1200:
        raise ValueError("{} has {} rows; expected 1200".format(role, len(frame)))
    if frame["source_filename"].isna().any():
        raise ValueError("{} has rows without source filenames".format(role))
    if frame.duplicated(["source_filename", "source_row_number"]).any():
        raise ValueError("{} has duplicate source row references".format(role))
    if frame.duplicated(["reporting_period", "bank_name"]).any():
        raise ValueError("{} has duplicate bank records within a month".format(role))
    validate_coverage(frame, role)


def decimal_value(value):
    """Convert a displayed metric to Decimal only for reference comparisons."""
    return Decimal(str(value).replace(",", "").replace("%", "").strip())


def validate_reference_records(remitter, beneficiary):
    """Compare the four approved August 2025 reference rows without rounding."""
    frames = {"remitter": remitter, "beneficiary": beneficiary}
    for reference in REFERENCE_RECORDS:
        frame = frames[reference["role"]]
        matches = frame[
            (frame["reporting_period"] == "2025-08")
            & (frame["bank_name"].str.casefold() == reference["bank"].casefold())
        ]
        if len(matches) != 1:
            raise ValueError(
                "Reference {} {} matched {} rows".format(
                    reference["role"], reference["bank"], len(matches)
                )
            )
        row = matches.iloc[0]
        for column, expected in reference["values"].items():
            if decimal_value(row[column]) != Decimal(expected):
                raise ValueError(
                    "Reference mismatch for {} {} {}: {!r} != {}".format(
                        reference["role"], reference["bank"], column,
                        row[column], expected
                    )
                )


def validate_flagged_values(remitter, beneficiary):
    """Ensure all previously reported exceptional source strings are retained."""
    observed = {
        "debit reversal count '-'": int(
            (remitter["debit_reversal_count_mn"] == "-").sum()
        ),
        "debit reversal success 'NaN%'": int(
            (remitter["debit_reversal_success_percent"] == "NaN%").sum()
        ),
        "beneficiary approved '124.22%'": int(
            (beneficiary["approved_percent"] == "124.22%").sum()
        ),
    }
    expected = {
        "debit reversal count '-'": 19,
        "debit reversal success 'NaN%'": 3,
        "beneficiary approved '124.22%'": 1,
    }
    if observed != expected:
        raise ValueError(
            "Previously flagged source values were not preserved: {}".format(
                observed
            )
        )
    return observed


def validate_national_frame(frame):
    """Check national row count, coverage, duplicate months, and traceability."""
    if len(frame) != 24:
        raise ValueError(
            "National data has {} rows; expected 24".format(len(frame))
        )
    if frame["source_filename"].isna().any():
        raise ValueError("National data has rows without source filenames")
    if frame.duplicated(["source_filename", "source_row_number"]).any():
        raise ValueError("National data has duplicate source row references")
    if frame["reporting_period"].duplicated().any():
        raise ValueError("National data has duplicate reporting months")
    validate_coverage(frame, "National")


def format_worksheet(worksheet, frame):
    """Apply simple readable headers, filters, frozen panes, and column widths."""
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")

    for column_number, column_name in enumerate(frame.columns, start=1):
        values = [column_name]
        values.extend(frame[column_name].dropna().astype(str).tolist())
        width = min(max(max(map(len, values)) + 2, 12), 42)
        worksheet.column_dimensions[
            worksheet.cell(row=1, column=column_number).column_letter
        ].width = width


def export_workbook(frames):
    """Write the three extracted DataFrames to separate Excel worksheets."""
    if OUTPUT_PATH.exists():
        raise FileExistsError(
            "{} already exists; refusing to overwrite it".format(OUTPUT_PATH)
        )
    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)

    with pd.ExcelWriter(OUTPUT_PATH, engine="openpyxl") as writer:
        for sheet_name, frame in frames.items():
            frame.to_excel(writer, sheet_name=sheet_name, index=False)
            format_worksheet(writer.sheets[sheet_name], frame)


def values_match(expected, actual):
    """Compare a source DataFrame cell with its value read back from Excel."""
    if isinstance(expected, str):
        return isinstance(actual, str) and expected == actual
    if pd.isna(expected):
        return actual == "" or pd.isna(actual)
    return expected == actual


def validate_export(frames):
    """Read the finished workbook and compare every cell with its source frame."""
    workbook = pd.ExcelFile(OUTPUT_PATH, engine="openpyxl")
    expected_sheets = list(frames)
    if workbook.sheet_names != expected_sheets:
        raise ValueError(
            "Workbook sheets are {}; expected {}".format(
                workbook.sheet_names, expected_sheets
            )
        )

    for sheet_name, expected_frame in frames.items():
        exported_frame = pd.read_excel(
            OUTPUT_PATH,
            sheet_name=sheet_name,
            dtype=object,
            keep_default_na=False,
            engine="openpyxl",
        )
        if list(exported_frame.columns) != list(expected_frame.columns):
            raise ValueError("{} exported column names changed".format(sheet_name))
        if exported_frame.shape != expected_frame.shape:
            raise ValueError(
                "{} exported shape {} differs from {}".format(
                    sheet_name, exported_frame.shape, expected_frame.shape
                )
            )

        for row_number in range(len(expected_frame)):
            for column_name in expected_frame.columns:
                expected_value = expected_frame.iloc[row_number][column_name]
                actual_value = exported_frame.iloc[row_number][column_name]
                if not values_match(expected_value, actual_value):
                    raise ValueError(
                        "{} row {} column {} changed: {!r} -> {!r}".format(
                            sheet_name, row_number + 2, column_name,
                            expected_value, actual_value
                        )
                    )


def print_frame_details(name, frame):
    """Print the shape, column names, and pandas dtypes for one extracted table."""
    print("{} shape: {}".format(name, frame.shape))
    print("{} columns: {}".format(name, list(frame.columns)))
    print(
        "{} dtypes: {}".format(
            name, {column: str(dtype) for column, dtype in frame.dtypes.items()}
        )
    )


def main():
    """Extract, validate, and export the three approved datasets once."""
    remitter = read_json_records("remitter")
    beneficiary = read_json_records("beneficiary")
    national = read_national_records()

    validate_bank_frame(remitter, "remitter")
    validate_bank_frame(beneficiary, "beneficiary")
    validate_national_frame(national)
    validate_reference_records(remitter, beneficiary)
    flagged_values = validate_flagged_values(remitter, beneficiary)

    frames = {
        "Remitter": remitter,
        "Beneficiary": beneficiary,
        "National": national,
    }
    export_workbook(frames)
    validate_export(frames)

    print("JSON and Excel extraction validation: PASS")
    print("Rows: remitter={}, beneficiary={}, national={}".format(
        len(remitter), len(beneficiary), len(national)
    ))
    print("Reporting coverage: {} through {} (24 months)".format(
        reporting_periods()[0], reporting_periods()[-1]
    ))
    print("Previously flagged metric values preserved: {}".format(flagged_values))
    print("August 2025 reference records: all four passed")
    print("Exported workbook cell-by-cell validation: PASS")
    print("Workbook: {}".format(OUTPUT_PATH))
    for sheet_name, frame in frames.items():
        print_frame_details(sheet_name, frame)


if __name__ == "__main__":
    main()
