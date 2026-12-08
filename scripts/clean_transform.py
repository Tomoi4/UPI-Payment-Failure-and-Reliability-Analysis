"""Profile, clean, transform, report, and validate the approved UPI datasets."""

import csv
import hashlib
import math
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime
from decimal import Decimal, InvalidOperation
from numbers import Number
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, FormulaRule
from openpyxl.styles import Font, PatternFill


ROOT = Path(__file__).resolve().parents[1]
EXPLORATION_PATH = ROOT / "data" / "interim" / "upi_data_exploration.xlsx"
PROCESSED_DIR = ROOT / "data" / "processed"
ANALYSIS_PATH = ROOT / "data" / "interim" / "upi_analysis.xlsx"
QUALITY_REPORT_PATH = ROOT / "docs" / "data_quality_report.md"
DICTIONARY_PATH = ROOT / "docs" / "data_dictionary.md"
VERIFICATION_PATH = ROOT / "docs" / "data_verification.md"
SOURCE_MANIFEST_PATH = ROOT / "docs" / "source_manifest.csv"
REPORTING_PERIODS = [
    "{:04d}-{:02d}".format(year, month)
    for year, month in (
        (year, month)
        for year in range(2024, 2027)
        for month in range(1, 13)
        if (year, month) >= (2024, 4) and (year, month) <= (2026, 3)
    )
]
PERCENTAGE_TOLERANCE = Decimal("0.02")

ROLE_METRICS = {
    "remitter": {
        "sheet": "Remitter",
        "bank_field": "upi_remitter_banks",
        "rank_field": "sr_no",
        "metrics": {
            "total_volume_mn": "total_volume_in_mn",
            "approved_percent": "approved_percent",
            "business_declined_percent": "bd_percent",
            "technical_declined_percent": "td_percent",
            "debit_reversal_count_mn": "total_debit_reversal_count_in_mn",
            "debit_reversal_success_percent": "debit_reversal_success_percent",
        },
    },
    "beneficiary": {
        "sheet": "Beneficiary",
        "bank_field": "upi_beneficiary_banks",
        "rank_field": "srno",
        "metrics": {
            "total_volume_mn": "total_volume_in_mn",
            "approved_percent": "approved_percent",
            "business_declined_percent": "bd_percent",
            "technical_declined_percent": "td_percent",
            "deemed_approved_percent": "deemed_approved_percent",
        },
    },
}

NATIONAL_METRICS = {
    "banks_live_on_upi": "banks_live_on_upi",
    "upi_volume_mn": "upi_volume_mn",
    "upi_value_crore": "upi_value_crore",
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

ANOMALY_COLUMNS = [
    "dataset",
    "reporting_period",
    "bank_name_original",
    "source_filename",
    "source_row_number",
    "metric",
    "anomaly_type",
    "original_value",
    "cleaned_value",
    "handling",
    "detail",
]


def normalize_bank_name(value):
    """Return a conservative match key and cleaned display spelling."""
    display = " ".join(unicodedata.normalize("NFKC", str(value)).split())
    return display.casefold(), display


def parse_source_number(value):
    """Parse a displayed number without rounding and report missing markers."""
    if value is None or pd.isna(value):
        return None, "source_null"

    text = unicodedata.normalize("NFKC", str(value))
    compact = "".join(text.split())
    if compact.casefold() in {"", "-", "nan%", "nan", "na", "n/a", "null"}:
        return None, "missing_marker"

    compact = compact.replace(",", "").replace("%", "")
    try:
        number = Decimal(compact)
    except InvalidOperation:
        return None, "unparseable_numeric"
    if not number.is_finite():
        return None, "unparseable_numeric"
    return number, None


def as_float(number):
    """Convert a parsed decimal to a pandas-compatible numeric value."""
    return pd.NA if number is None else float(number)


def add_anomaly(
    anomalies,
    dataset,
    row,
    metric,
    anomaly_type,
    original_value,
    cleaned_value,
    handling,
    detail,
):
    """Add a traceable exception; never change the source value."""
    anomalies.append({
        "dataset": dataset,
        "reporting_period": row.get("reporting_period", ""),
        "bank_name_original": row.get("bank_name_original", ""),
        "source_filename": row.get("source_filename", ""),
        "source_row_number": row.get("source_row_number", ""),
        "metric": metric,
        "anomaly_type": anomaly_type,
        "original_value": original_value,
        "cleaned_value": cleaned_value,
        "handling": handling,
        "detail": detail,
    })


def read_phase2a_workbook():
    """Read the validated Phase 2A workbook without changing it."""
    if not EXPLORATION_PATH.exists():
        raise FileNotFoundError(
            "Phase 2A workbook is missing: {}".format(EXPLORATION_PATH)
        )

    frames = {}
    with pd.ExcelFile(EXPLORATION_PATH, engine="openpyxl") as workbook:
        expected_sheets = ["Remitter", "Beneficiary", "National"]
        if workbook.sheet_names != expected_sheets:
            raise ValueError(
                "Unexpected Phase 2A worksheets: {}".format(workbook.sheet_names)
            )
        for sheet_name in expected_sheets:
            frames[sheet_name] = pd.read_excel(
                workbook,
                sheet_name=sheet_name,
                dtype=object,
                keep_default_na=False,
            )

    expected_rows = {"Remitter": 1200, "Beneficiary": 1200, "National": 24}
    for sheet_name, expected_count in expected_rows.items():
        if len(frames[sheet_name]) != expected_count:
            raise ValueError(
                "{} has {} rows; expected {}".format(
                    sheet_name, len(frames[sheet_name]), expected_count
                )
            )
    return frames


def build_bank_name_map(source_frames):
    """Standardize only case and whitespace; retain suffix/punctuation variants."""
    spellings = defaultdict(Counter)
    original_variants = {}
    for role, frame in source_frames.items():
        role_variants = defaultdict(set)
        for value in frame["bank_name"]:
            key, display = normalize_bank_name(value)
            spellings[key][display] += 1
            role_variants[key].add(str(value))
        original_variants[role] = {
            key: sorted(values)
            for key, values in role_variants.items()
            if len(values) > 1
        }

    canonical_names = {
        key: counts.most_common(1)[0][0]
        for key, counts in spellings.items()
    }
    return canonical_names, original_variants


def add_calendar_fields(frame):
    """Add calendar and April-to-March Indian financial calendar fields."""
    frame["reporting_date"] = pd.to_datetime(
        frame["reporting_period"] + "-01", format="%Y-%m-%d"
    )
    frame["calendar_year"] = frame["reporting_date"].dt.year.astype("Int64")
    frame["calendar_month"] = frame["reporting_date"].dt.month.astype("Int64")
    frame["financial_year"] = [
        "FY{}-{:02d}".format(
            year if month >= 4 else year - 1,
            ((year if month >= 4 else year - 1) + 1) % 100,
        )
        for year, month in zip(
            frame["calendar_year"], frame["calendar_month"]
        )
    ]
    frame["financial_quarter"] = [
        "Q{}".format(((month - 4) % 12) // 3 + 1)
        for month in frame["calendar_month"]
    ]


def add_numeric_metrics(frame, source_frame, dataset, metric_sources, anomalies):
    """Create numeric metric columns and keep every original value beside them."""
    for metric, source_column in metric_sources.items():
        raw_column = metric + "_raw"
        frame[raw_column] = source_frame[source_column]
        parsed_values = []

        for position, raw_value in enumerate(source_frame[source_column]):
            number, parse_issue = parse_source_number(raw_value)
            parsed_values.append(as_float(number))
            if parse_issue:
                row = frame.iloc[position].to_dict()
                add_anomaly(
                    anomalies,
                    dataset,
                    row,
                    metric,
                    parse_issue,
                    raw_value,
                    None,
                    "Numeric field set to null; original retained in *_raw column.",
                    "The source value is not a usable numeric measurement.",
                )
                continue

            if metric.endswith("_percent") and not Decimal("0") <= number <= Decimal("100"):
                row = frame.iloc[position].to_dict()
                add_anomaly(
                    anomalies,
                    dataset,
                    row,
                    metric,
                    "percentage_out_of_range",
                    raw_value,
                    float(number),
                    "Numeric value retained; excluded from derived estimates.",
                    "Percentage is outside the conventional 0 to 100 range.",
                )

            if metric.endswith("_mn") and number < 0:
                row = frame.iloc[position].to_dict()
                add_anomaly(
                    anomalies,
                    dataset,
                    row,
                    metric,
                    "negative_count_or_volume",
                    raw_value,
                    float(number),
                    "Numeric value retained and flagged.",
                    "A count or volume cannot be interpreted as negative here.",
                )

        frame[metric] = pd.array(parsed_values, dtype="Float64")


def clean_bank_frame(source_frame, role, canonical_names, anomalies):
    """Convert one bank role while preserving source values and trace columns."""
    config = ROLE_METRICS[role]
    key_and_display = [
        normalize_bank_name(value) for value in source_frame["bank_name"]
    ]

    frame = pd.DataFrame({
        "source_filename": source_frame["source_filename"],
        "source_row_number": pd.to_numeric(
            source_frame["source_row_number"], errors="raise"
        ).astype("Int64"),
        "source_record_id": pd.to_numeric(
            source_frame["source_record_id"], errors="raise"
        ).astype("Int64"),
        "bank_rank_raw": source_frame["bank_rank"],
        "bank_rank": pd.to_numeric(
            source_frame["bank_rank"], errors="raise"
        ).astype("Int64"),
        "bank_name_original": source_frame["bank_name"],
        "bank_name_key": [key for key, _ in key_and_display],
        "bank_name_standardized": [
            canonical_names[key] for key, _ in key_and_display
        ],
        "product_name": source_frame["product_name"],
        "source_tab": source_frame["source_tab"],
        "participant_role": source_frame["participant_role"],
        "reporting_year_raw": source_frame["reporting_year"],
        "reporting_month_raw": source_frame["reporting_month"],
        "reporting_period": source_frame["reporting_period"],
    })
    frame["reporting_year"] = pd.to_numeric(
        source_frame["reporting_year"], errors="raise"
    ).astype("Int64")
    add_calendar_fields(frame)

    # Phase 2A already mapped original JSON field names to these output columns.
    metric_sources = {metric: metric for metric in config["metrics"]}
    add_numeric_metrics(
        frame, source_frame, role, metric_sources, anomalies
    )

    core_percentages = [
        "approved_percent",
        "business_declined_percent",
        "technical_declined_percent",
    ]
    sums = []
    statuses = []
    estimate_columns = {
        "estimated_approved_transactions_mn": "approved_percent",
        "estimated_business_declined_transactions_mn": "business_declined_percent",
        "estimated_technical_declined_transactions_mn": "technical_declined_percent",
    }
    if role == "beneficiary":
        estimate_columns["estimated_deemed_approved_transactions_mn"] = (
            "deemed_approved_percent"
        )
    estimates = {column: [] for column in estimate_columns}

    for position in range(len(frame)):
        row = frame.iloc[position].to_dict()
        raw_components = {
            metric: source_frame.iloc[position][metric_sources[metric]]
            for metric in core_percentages
        }
        decimals = {
            metric: parse_source_number(raw)[0]
            for metric, raw in raw_components.items()
        }
        if any(value is None for value in decimals.values()):
            total = None
            status = "missing_or_unparseable_component"
        elif any(
            value < Decimal("0") or value > Decimal("100")
            for value in decimals.values()
        ):
            total = sum(decimals.values(), Decimal("0"))
            status = "invalid_percentage_component"
        else:
            total = sum(decimals.values(), Decimal("0"))
            status = (
                "within_rounding_tolerance"
                if abs(total - Decimal("100")) <= PERCENTAGE_TOLERANCE
                else "review"
            )

        sums.append(pd.NA if total is None else float(total))
        statuses.append(status)
        if status != "within_rounding_tolerance":
            raw_sum = "; ".join(
                "{}={!r}".format(metric, raw_components[metric])
                for metric in core_percentages
            )
            add_anomaly(
                anomalies,
                role,
                row,
                "approved+business_declined+technical_declined",
                "percentage_components_do_not_reconcile",
                raw_sum,
                None if total is None else float(total),
                "Source rates retained; row excluded from estimated category counts.",
                "The three displayed categories differ from 100 by more than "
                "0.02 percentage points or include an invalid/missing component. "
                "Official definitions were not independently verified.",
            )

        can_estimate = (
            status == "within_rounding_tolerance"
            and pd.notna(frame.iloc[position]["total_volume_mn"])
            and frame.iloc[position]["total_volume_mn"] >= 0
        )
        for estimate_column, percentage_column in estimate_columns.items():
            rate, issue = parse_source_number(
                source_frame.iloc[position][metric_sources[percentage_column]]
            )
            valid_rate = (
                issue is None and Decimal("0") <= rate <= Decimal("100")
            )
            if can_estimate and valid_rate:
                volume, volume_issue = parse_source_number(
                    source_frame.iloc[position][metric_sources["total_volume_mn"]]
                )
                estimate = volume * rate / Decimal("100") if volume_issue is None else None
                estimates[estimate_column].append(as_float(estimate))
            else:
                estimates[estimate_column].append(pd.NA)

    frame["primary_percentage_sum_pct"] = pd.array(sums, dtype="Float64")
    frame["primary_percentage_sum_status"] = statuses
    for column, values in estimates.items():
        frame[column] = pd.array(values, dtype="Float64")

    ordered_columns = [
        "source_filename",
        "source_row_number",
        "source_record_id",
        "bank_rank_raw",
        "bank_rank",
        "bank_name_original",
        "bank_name_standardized",
        "bank_name_key",
        "product_name",
        "source_tab",
        "participant_role",
        "reporting_year_raw",
        "reporting_year",
        "reporting_month_raw",
        "reporting_period",
        "reporting_date",
        "calendar_year",
        "calendar_month",
        "financial_year",
        "financial_quarter",
    ]
    for metric in metric_sources:
        ordered_columns.extend([metric + "_raw", metric])
    ordered_columns.extend([
        "primary_percentage_sum_pct",
        "primary_percentage_sum_status",
    ])
    ordered_columns.extend(estimates)
    return frame[ordered_columns]


def clean_national_frame(source_frame, anomalies):
    """Parse the national workbook's numeric text while preserving raw cells."""
    frame = pd.DataFrame({
        "source_filename": source_frame["source_filename"],
        "source_row_number": pd.to_numeric(
            source_frame["source_row_number"], errors="raise"
        ).astype("Int64"),
        "source_month_label": source_frame["source_month_label"],
        "reporting_period": source_frame["reporting_period"],
    })
    add_calendar_fields(frame)

    for metric in NATIONAL_METRICS:
        raw_column = metric + "_raw"
        frame[raw_column] = source_frame[metric]
        parsed_values = []
        for position, raw_value in enumerate(source_frame[metric]):
            number, issue = parse_source_number(raw_value)
            parsed_values.append(as_float(number))
            if issue:
                row = frame.iloc[position].to_dict()
                add_anomaly(
                    anomalies,
                    "national",
                    row,
                    metric,
                    issue,
                    raw_value,
                    None,
                    "Numeric field set to null; original retained in *_raw column.",
                    "The national source value could not be parsed as numeric.",
                )
            elif number < 0:
                row = frame.iloc[position].to_dict()
                add_anomaly(
                    anomalies,
                    "national",
                    row,
                    metric,
                    "negative_count_or_value",
                    raw_value,
                    float(number),
                    "Numeric value retained and flagged.",
                    "A bank count, volume, or value cannot be interpreted as negative.",
                )
        if metric == "banks_live_on_upi":
            frame[metric] = pd.array(parsed_values, dtype="Int64")
        else:
            frame[metric] = pd.array(parsed_values, dtype="Float64")

    columns = [
        "source_filename",
        "source_row_number",
        "source_month_label",
        "reporting_period",
        "reporting_date",
        "calendar_year",
        "calendar_month",
        "financial_year",
        "financial_quarter",
    ]
    for metric in NATIONAL_METRICS:
        columns.extend([metric + "_raw", metric])
    return frame[columns].sort_values("reporting_period").reset_index(drop=True)


def make_anomaly_frame(anomalies):
    """Create a stable tabular anomaly log, including a header when empty."""
    return pd.DataFrame(anomalies, columns=ANOMALY_COLUMNS)


def bank_participation_summary(frames):
    """Describe only changes in the displayed monthly Top 50 member-name sets."""
    rows = []
    for role, frame in frames.items():
        monthly_names = {
            period: set(group["bank_name_key"])
            for period, group in frame.groupby("reporting_period")
        }
        previous = set()
        for period in REPORTING_PERIODS:
            current = monthly_names.get(period, set())
            entering = sorted(current - previous) if previous else []
            leaving = sorted(previous - current) if previous else []
            rows.append({
                "dataset": role.title(),
                "reporting_period": period,
                "top50_rows": int(
                    (frame["reporting_period"] == period).sum()
                ),
                "distinct_normalized_names": len(current),
                "entered_top50_count": len(entering),
                "left_top50_count": len(leaving),
                "entered_top50_names": "; ".join(entering),
                "left_top50_names": "; ".join(leaving),
                "transition_note": "baseline" if not previous else "set comparison",
            })
            previous = current
    return pd.DataFrame(rows)


def percentage_check_frame(frames):
    """Prepare row-level source data used by the workbook's Excel formulas."""
    rows = []
    for role, frame in frames.items():
        for _, row in frame.iterrows():
            rows.append({
                "dataset": role.title(),
                "reporting_period": row["reporting_period"],
                "bank_name": row["bank_name_standardized"],
                "source_filename": row["source_filename"],
                "approved_percent": row["approved_percent"],
                "business_declined_percent": row["business_declined_percent"],
                "technical_declined_percent": row["technical_declined_percent"],
            })
    return pd.DataFrame(rows)


def add_source_manifest_hashes():
    """Verify every existing raw source against its Phase 1 manifest hash."""
    with SOURCE_MANIFEST_PATH.open(
        "r", newline="", encoding="utf-8-sig"
    ) as source:
        manifest_rows = list(csv.DictReader(source))

    checked = 0
    mismatches = []
    for row in manifest_rows:
        filename = row["File name"]
        if filename.startswith("ecosystem_remitter_"):
            path = ROOT / "data" / "raw" / "remitter" / filename
        elif filename.startswith("ecosystem_beneficiary_"):
            path = ROOT / "data" / "raw" / "beneficiary" / filename
        elif filename.lower().endswith((".xlsx", ".xlsm")):
            path = ROOT / "data" / "raw" / "national" / filename
        else:
            continue

        if not path.exists():
            mismatches.append("{} is missing".format(filename))
            continue
        actual_hash = hashlib.sha256(path.read_bytes()).hexdigest()
        if actual_hash != row["SHA-256 hash"]:
            mismatches.append("{} hash differs from source manifest".format(filename))
        checked += 1

    return checked, mismatches


def percentage_summary(frames):
    """Summarize the three primary percentage components without pooling roles."""
    summary = {}
    for role, frame in frames.items():
        status_counts = frame["primary_percentage_sum_status"].value_counts()
        numeric_sums = frame["primary_percentage_sum_pct"].dropna()
        distribution = Counter(
            "{:.2f}".format(float(value)) for value in numeric_sums
        )
        summary[role] = {
            "within_tolerance": int(status_counts.get("within_rounding_tolerance", 0)),
            "review": int(status_counts.get("review", 0)),
            "invalid_component": int(
                status_counts.get("invalid_percentage_component", 0)
            ),
            "missing_component": int(
                status_counts.get("missing_or_unparseable_component", 0)
            ),
            "min_sum": float(numeric_sums.min()) if len(numeric_sums) else None,
            "max_sum": float(numeric_sums.max()) if len(numeric_sums) else None,
            "exactly_100": distribution.get("100.00", 0),
            "below_100_by_001": distribution.get("99.99", 0),
            "above_100_by_001": distribution.get("100.01", 0),
        }
    return summary


def find_reference_rows(frames):
    """Return mismatches against the four approved reference observations."""
    mismatches = []
    for reference in REFERENCE_RECORDS:
        frame = frames[reference["role"]]
        key, _ = normalize_bank_name(reference["bank"])
        matches = frame[
            (frame["reporting_period"] == "2025-08")
            & (frame["bank_name_key"] == key)
        ]
        if len(matches) != 1:
            mismatches.append(
                "{} {} matched {} rows".format(
                    reference["role"], reference["bank"], len(matches)
                )
            )
            continue
        row = matches.iloc[0]
        for metric, expected in reference["values"].items():
            raw_column = metric + "_raw"
            actual, issue = parse_source_number(row[raw_column])
            if issue or actual != Decimal(expected):
                mismatches.append(
                    "{} {} {}: {!r}, expected {}".format(
                        reference["role"], reference["bank"], metric,
                        row[raw_column], expected
                    )
                )
    return mismatches


def expected_financial_fields(period):
    """Independently calculate calendar and Indian financial labels."""
    year, month = (int(value) for value in period.split("-"))
    financial_start = year if month >= 4 else year - 1
    return {
        "calendar_year": year,
        "calendar_month": month,
        "financial_year": "FY{}-{:02d}".format(
            financial_start, (financial_start + 1) % 100
        ),
        "financial_quarter": "Q{}".format(((month - 4) % 12) // 3 + 1),
    }


def validate_frames(source_frames, clean_frames, national, anomaly_frame):
    """Run consolidated structural, numeric, date, and provenance checks."""
    exceptions = []
    expected_counts = {"remitter": 1200, "beneficiary": 1200}
    for role, expected_count in expected_counts.items():
        frame = clean_frames[role]
        if len(frame) != expected_count:
            exceptions.append(
                "{} output has {} rows, expected {}".format(role, len(frame), expected_count)
            )
        observed_periods = sorted(set(frame["reporting_period"]))
        if observed_periods != REPORTING_PERIODS:
            exceptions.append("{} monthly coverage is incomplete".format(role))
        trace_missing = frame[
            frame["source_filename"].isna()
            | frame["source_row_number"].isna()
            | frame["source_record_id"].isna()
        ]
        if len(trace_missing):
            exceptions.append(
                "{} has {} rows without complete source references".format(
                    role, len(trace_missing)
                )
            )
        raw_duplicates = frame.duplicated(
            ["reporting_period", "bank_name_original"]
        ).sum()
        normalized_duplicates = frame.duplicated(
            ["reporting_period", "bank_name_key"]
        ).sum()
        if raw_duplicates:
            exceptions.append(
                "{} has {} duplicate source bank/month rows".format(
                    role, raw_duplicates
                )
            )
        if normalized_duplicates:
            exceptions.append(
                "{} has {} bank/month duplicates after case/space normalization; "
                "no rows were removed".format(role, normalized_duplicates)
            )

        for metric in ROLE_METRICS[role]["metrics"]:
            if not pd.api.types.is_numeric_dtype(frame[metric].dtype):
                exceptions.append("{} {} is not numeric".format(role, metric))
            if not frame[metric + "_raw"].equals(source_frames[
                ROLE_METRICS[role]["sheet"]
            ][metric]):
                exceptions.append(
                    "{} {} raw values differ from the Phase 2A source".format(
                        role, metric
                    )
                )

        estimate_rates = {
            "estimated_approved_transactions_mn": "approved_percent",
            "estimated_business_declined_transactions_mn":
                "business_declined_percent",
            "estimated_technical_declined_transactions_mn":
                "technical_declined_percent",
        }
        if role == "beneficiary":
            estimate_rates["estimated_deemed_approved_transactions_mn"] = (
                "deemed_approved_percent"
            )
        for _, row in frame.iterrows():
            volume, volume_issue = parse_source_number(row["total_volume_mn_raw"])
            eligible = (
                row["primary_percentage_sum_status"]
                == "within_rounding_tolerance"
                and volume_issue is None
                and volume is not None
                and volume >= 0
            )
            for estimate_column, rate_column in estimate_rates.items():
                rate, rate_issue = parse_source_number(
                    row[rate_column + "_raw"]
                )
                expected_estimate = None
                if (
                    eligible
                    and rate_issue is None
                    and rate is not None
                    and Decimal("0") <= rate <= Decimal("100")
                ):
                    expected_estimate = volume * rate / Decimal("100")

                actual_estimate = row[estimate_column]
                if expected_estimate is None:
                    if pd.notna(actual_estimate):
                        exceptions.append(
                            "{} {} should not have a derived estimate".format(
                                role, estimate_column
                            )
                        )
                elif (
                    pd.isna(actual_estimate)
                    or abs(
                        Decimal(str(float(actual_estimate)))
                        - expected_estimate
                    ) > Decimal("0.000000001")
                ):
                    exceptions.append(
                        "{} {} has an incorrect derived estimate".format(
                            role, estimate_column
                        )
                    )

        for _, row in frame.iterrows():
            expected_date = expected_financial_fields(row["reporting_period"])
            for field, expected_value in expected_date.items():
                actual_value = row[field]
                if field in ("calendar_year", "calendar_month"):
                    actual_value = int(actual_value)
                else:
                    actual_value = str(actual_value)
                if actual_value != expected_value:
                    exceptions.append(
                        "{} {} has incorrect {}".format(
                            role, row["reporting_period"], field
                        )
                    )
                    break

    if len(national) != 24:
        exceptions.append(
            "National output has {} rows, expected 24".format(len(national))
        )
    if sorted(set(national["reporting_period"])) != REPORTING_PERIODS:
        exceptions.append("National monthly coverage is incomplete")
    if national["reporting_period"].duplicated().any():
        exceptions.append("National output contains duplicate months")
    if national["source_filename"].isna().any() or national[
        "source_row_number"
    ].isna().any():
        exceptions.append("National output has missing source references")

    for metric in NATIONAL_METRICS:
        if not pd.api.types.is_numeric_dtype(national[metric].dtype):
            exceptions.append("National {} is not numeric".format(metric))
        cleaned_raw = national.set_index("reporting_period")[
            metric + "_raw"
        ].sort_index()
        source_raw = source_frames["National"].set_index(
            "reporting_period"
        )[metric].sort_index()
        if not cleaned_raw.equals(source_raw):
            exceptions.append(
                "National {} raw values differ from the Phase 2A source".format(
                    metric
                )
            )

    if not pd.api.types.is_numeric_dtype(national["banks_live_on_upi"].dtype):
        exceptions.append("National bank count is not numeric")

    expected_marker_counts = {
        ("remitter", "debit_reversal_count_mn_raw", "-"): 19,
        ("remitter", "debit_reversal_success_percent_raw", "NaN%"): 3,
        ("beneficiary", "approved_percent_raw", "124.22%"): 1,
    }
    for (role, column, marker), expected_count in expected_marker_counts.items():
        actual_count = int((clean_frames[role][column] == marker).sum())
        if actual_count != expected_count:
            exceptions.append(
                "{} {} marker {!r}: found {}, expected {}".format(
                    role, column, marker, actual_count, expected_count
                )
            )

    reference_mismatches = find_reference_rows(clean_frames)
    exceptions.extend(reference_mismatches)
    hashes_checked, hash_mismatches = add_source_manifest_hashes()
    exceptions.extend(hash_mismatches)

    expected_anomalies = {
        "missing_marker": 22,
        "percentage_out_of_range": 1,
        "percentage_components_do_not_reconcile": 53,
    }
    actual_anomalies = anomaly_frame["anomaly_type"].value_counts().to_dict()
    anomaly_summary = {
        kind: int(actual_anomalies.get(kind, 0))
        for kind in expected_anomalies
    }
    for kind, expected_count in expected_anomalies.items():
        if anomaly_summary[kind] != expected_count:
            exceptions.append(
                "Expected {} {} anomalies, found {}".format(
                    expected_count, kind, anomaly_summary[kind]
                )
            )

    return {
        "exceptions": exceptions,
        "references_passed": len(REFERENCE_RECORDS) - len(reference_mismatches),
        "hashes_checked": hashes_checked,
        "hash_mismatches": hash_mismatches,
        "anomaly_summary": anomaly_summary,
    }


def validate_csv_roundtrip(frames):
    """Confirm cleaned CSV counts, coverage, trace fields, and numeric columns."""
    checks = []
    for role in ("remitter", "beneficiary"):
        path = PROCESSED_DIR / "{}_cleaned.csv".format(role)
        exported = pd.read_csv(path, keep_default_na=True)
        source = frames[role]
        checks.append(
            "{} CSV: {} rows".format(role, len(exported))
        )
        if len(exported) != len(source):
            raise ValueError("{} CSV row count changed".format(role))
        if exported["source_filename"].isna().any():
            raise ValueError("{} CSV lost source filenames".format(role))
        if sorted(exported["reporting_period"].unique().tolist()) != REPORTING_PERIODS:
            raise ValueError("{} CSV lost reporting periods".format(role))
        for metric in ROLE_METRICS[role]["metrics"]:
            if not pd.api.types.is_numeric_dtype(exported[metric].dtype):
                raise ValueError("{} CSV metric {} is not numeric".format(role, metric))

    national_path = PROCESSED_DIR / "national_cleaned.csv"
    national_csv = pd.read_csv(national_path, keep_default_na=True)
    if len(national_csv) != 24:
        raise ValueError("National CSV row count changed")
    if sorted(national_csv["reporting_period"].unique().tolist()) != REPORTING_PERIODS:
        raise ValueError("National CSV lost reporting periods")
    for metric in NATIONAL_METRICS:
        if not pd.api.types.is_numeric_dtype(national_csv[metric].dtype):
            raise ValueError("National CSV metric {} is not numeric".format(metric))
    checks.append("national CSV: {} rows".format(len(national_csv)))
    return checks


def profile_frame(frame):
    """Summarize dtype, missing-value, and duplicate counts for one table."""
    return {
        "rows": len(frame),
        "columns": len(frame.columns),
        "dtypes": Counter(str(dtype) for dtype in frame.dtypes),
        "missing_cells": int(frame.isna().sum().sum()),
    }


def write_clean_csvs(frames, national):
    """Write exactly three cleaned data tables for downstream tools."""
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    for role, frame in frames.items():
        frame.to_csv(
            PROCESSED_DIR / "{}_cleaned.csv".format(role),
            index=False,
            na_rep="",
        )
    national.to_csv(
        PROCESSED_DIR / "national_cleaned.csv",
        index=False,
        na_rep="",
    )


def style_sheet(worksheet, dataframe):
    """Add readable headers, filters, frozen panes, and practical widths."""
    worksheet.freeze_panes = "A2"
    if worksheet.max_row > 1 and worksheet.max_column > 0:
        worksheet.auto_filter.ref = worksheet.dimensions

    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")

    for column_number, column_name in enumerate(dataframe.columns, start=1):
        sample_values = [column_name]
        sample_values.extend(
            dataframe[column_name].dropna().astype(str).head(500).tolist()
        )
        width = min(max(max(map(len, sample_values)) + 2, 12), 42)
        worksheet.column_dimensions[
            worksheet.cell(row=1, column=column_number).column_letter
        ].width = width
        if column_name == "reporting_date":
            number_format = "mmm yyyy"
        elif column_name.endswith("_percent") or column_name == "primary_percentage_sum_pct":
            number_format = "0.00"
        elif (
            column_name.endswith("_mn")
            or column_name.endswith("_crore")
            or column_name.startswith("estimated_")
        ):
            number_format = "#,##0.00"
        else:
            number_format = None
        if number_format:
            for row_number in range(2, worksheet.max_row + 1):
                worksheet.cell(row_number, column_number).number_format = number_format


def add_line_chart(worksheet, dataframe, title, value_column, anchor):
    """Add one monthly line chart to a worksheet."""
    chart = LineChart()
    chart.title = title
    chart.style = 13
    chart.height = 8
    chart.width = 16
    chart.y_axis.title = value_column
    chart.x_axis.title = "Reporting month"
    period_column = dataframe.columns.get_loc("reporting_period") + 1
    value_column_number = dataframe.columns.get_loc(value_column) + 1
    chart.add_data(
        Reference(
            worksheet,
            min_col=value_column_number,
            min_row=1,
            max_row=len(dataframe) + 1,
        ),
        titles_from_data=True,
    )
    chart.set_categories(
        Reference(
            worksheet,
            min_col=period_column,
            min_row=2,
            max_row=len(dataframe) + 1,
        )
    )
    worksheet.add_chart(chart, anchor)


def build_analysis_workbook(
    clean_frames,
    national,
    anomaly_frame,
    participation,
    check_rows,
    monthly_quality,
):
    """Build the separate Excel workbook with profiles, formulas, and charts."""
    with pd.ExcelWriter(ANALYSIS_PATH, engine="openpyxl") as writer:
        clean_frames["remitter"].to_excel(
            writer, sheet_name="Remitter Profile", index=False
        )
        clean_frames["beneficiary"].to_excel(
            writer, sheet_name="Beneficiary Profile", index=False
        )
        national.to_excel(writer, sheet_name="National Monthly", index=False)
        participation.to_excel(writer, sheet_name="Participation", index=False)
        check_rows.to_excel(writer, sheet_name="Percentage Checks", index=False)
        monthly_quality.to_excel(writer, sheet_name="Monthly Quality", index=False)
        anomaly_frame.to_excel(writer, sheet_name="Anomaly Log", index=False)

        overview = writer.book.create_sheet("Overview", 0)
        overview["A1"] = "UPI Payment Failure and Transaction Reliability"
        overview["A1"].font = Font(bold=True, size=16, color="1F1F1F")
        overview["A2"] = "Automated Phase 2B–2E exploration; not transaction-level data"
        overview["A4"] = "Dataset"
        overview["B4"] = "Validated records (Excel formula)"
        overview["C4"] = "Reporting coverage"
        overview["D4"] = "Important interpretation"
        for cell in overview[4]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")

        overview_rows = [
            ("Remitter", "Remitter Profile", 1200,
             "Top 50 bank aggregates; do not call their sum national UPI volume."),
            ("Beneficiary", "Beneficiary Profile", 1200,
             "Separate role and denominator; do not combine with remitter."),
            ("National", "National Monthly", 24,
             "NPCI national product statistics; no national failure rate derived."),
        ]
        for row_number, (label, sheet_name, expected, note) in enumerate(
            overview_rows, start=5
        ):
            overview.cell(row_number, 1, label)
            overview.cell(
                row_number,
                2,
                "=COUNTA('{}'!$A:$A)-1".format(sheet_name),
            )
            overview.cell(row_number, 3, "2024-04 to 2026-03")
            overview.cell(row_number, 4, note)
            overview.cell(row_number, 5, "Expected rows: {}".format(expected))

        overview["A10"] = "Percentage check"
        overview["B10"] = (
            "=COUNTIF('Percentage Checks'!$J:$J,\"review\")"
        )
        overview["C10"] = "Rows beyond the ±0.02 percentage-point screen"
        overview["A11"] = "Anomaly log rows"
        overview["B11"] = "=COUNTA('Anomaly Log'!$A:$A)-1"
        overview["C11"] = "Includes missing markers and percentage issues"
        overview["A13"] = "Formula behavior"
        overview["B13"] = (
            "Excel recalculates formulas when opened; openpyxl does not calculate them."
        )
        overview.column_dimensions["A"].width = 22
        overview.column_dimensions["B"].width = 34
        overview.column_dimensions["C"].width = 38
        overview.column_dimensions["D"].width = 72
        overview.column_dimensions["E"].width = 20
        overview.freeze_panes = "A5"

        workbook = writer.book
        workbook.calculation.fullCalcOnLoad = True
        workbook.calculation.forceFullCalc = True
        workbook.calculation.calcMode = "auto"

        frame_map = {
            "Remitter Profile": clean_frames["remitter"],
            "Beneficiary Profile": clean_frames["beneficiary"],
            "National Monthly": national,
            "Participation": participation,
            "Percentage Checks": check_rows,
            "Monthly Quality": monthly_quality,
            "Anomaly Log": anomaly_frame,
        }
        for sheet_name, frame in frame_map.items():
            style_sheet(writer.sheets[sheet_name], frame)

        national_sheet = writer.sheets["National Monthly"]
        for metric in ("upi_volume_mn", "upi_value_crore"):
            column_number = national.columns.get_loc(metric) + 1
            for row_number in range(2, len(national) + 2):
                national_sheet.cell(row_number, column_number).number_format = "#,##0.00"
        banks_column = national.columns.get_loc("banks_live_on_upi") + 1
        for row_number in range(2, len(national) + 2):
            national_sheet.cell(row_number, banks_column).number_format = "#,##0"
        add_line_chart(
            national_sheet, national, "National UPI Volume (Mn.)",
            "upi_volume_mn", "L2"
        )
        add_line_chart(
            national_sheet, national, "National UPI Value (Cr.)",
            "upi_value_crore", "L18"
        )
        add_line_chart(
            national_sheet, national, "Banks Live on UPI",
            "banks_live_on_upi", "L34"
        )

        participation_sheet = writer.sheets["Participation"]
        for role_index, role in enumerate(("Remitter", "Beneficiary")):
            role_rows = participation[
                participation["dataset"] == role
            ].reset_index(drop=True)
            role_first_row = 2 + role_index * len(REPORTING_PERIODS)
            role_last_row = role_first_row + len(REPORTING_PERIODS) - 1
            role_chart = LineChart()
            role_chart.title = "{} Top 50 membership changes".format(role)
            role_chart.style = 13
            role_chart.height = 8
            role_chart.width = 16
            role_chart.y_axis.title = "Bank-name set changes"
            role_chart.x_axis.title = "Reporting month"
            change_columns = [
                participation.columns.get_loc("entered_top50_count") + 1,
                participation.columns.get_loc("left_top50_count") + 1,
            ]
            for column_number in change_columns:
                role_chart.add_data(
                    Reference(
                        participation_sheet,
                        min_col=column_number,
                        min_row=1,
                        max_row=len(participation) + 1,
                    ),
                    titles_from_data=True,
                )
            role_chart.set_categories(
                Reference(
                    participation_sheet,
                    min_col=participation.columns.get_loc("reporting_period") + 1,
                    min_row=role_first_row,
                    max_row=role_last_row,
                )
            )
            participation_sheet.add_chart(
                role_chart, "J{}".format(2 + role_index * 17)
            )

        checks_sheet = writer.sheets["Percentage Checks"]
        status_column = 10
        for row_number in range(2, len(check_rows) + 2):
            checks_sheet.cell(row_number, 8).value = (
                "=SUM(E{}:G{})".format(row_number, row_number)
            )
            checks_sheet.cell(row_number, 9).value = (
                "=H{}-100".format(row_number)
            )
            checks_sheet.cell(row_number, status_column).value = (
                '=IF(COUNT(E{0}:G{0})<3,"missing",'
                'IF(AND(E{0}>=0,E{0}<=100,F{0}>=0,F{0}<=100,'
                'G{0}>=0,G{0}<=100,ABS(I{0})<=0.02),'
                '"rounding-consistent","review"))'
            ).format(row_number)
            checks_sheet.cell(row_number, 8).number_format = "0.00"
            checks_sheet.cell(row_number, 9).number_format = "0.00"
        checks_sheet.auto_filter.ref = "A1:J{}".format(len(check_rows) + 1)

        checks_sheet.conditional_formatting.add(
            "J2:J{}".format(len(check_rows) + 1),
            FormulaRule(
                formula=['$J2="review"'],
                fill=PatternFill("solid", fgColor="FFC7CE"),
            ),
        )
        checks_sheet.conditional_formatting.add(
            "I2:I{}".format(len(check_rows) + 1),
            ColorScaleRule(
                start_type="min", start_color="63BE7B",
                mid_type="percentile", mid_value=50, mid_color="FFEB84",
                end_type="max", end_color="F8696B",
            ),
        )

        monthly_sheet = writer.sheets["Monthly Quality"]
        for row_number in range(2, len(monthly_quality) + 2):
            period_cell = "A{}".format(row_number)
            for column_number, role in ((2, "Remitter"), (3, "Beneficiary")):
                monthly_sheet.cell(row_number, column_number).value = (
                    "=COUNTIFS('Percentage Checks'!$A:$A,\"{}\","
                    "'Percentage Checks'!$B:$B,{},"
                    "'Percentage Checks'!$J:$J,\"review\")".format(
                        role, period_cell
                    )
                )
        monthly_sheet.conditional_formatting.add(
            "B2:C{}".format(len(monthly_quality) + 1),
            ColorScaleRule(
                start_type="min", start_color="63BE7B",
                mid_type="percentile", mid_value=50, mid_color="FFEB84",
                end_type="max", end_color="F8696B",
            ),
        )
        quality_chart = LineChart()
        quality_chart.title = "Monthly percentage-sum review rows"
        quality_chart.style = 13
        quality_chart.height = 8
        quality_chart.width = 16
        quality_chart.y_axis.title = "Rows flagged for review"
        quality_chart.x_axis.title = "Reporting month"
        quality_chart.add_data(
            Reference(
                monthly_sheet, min_col=2, max_col=3, min_row=1,
                max_row=len(monthly_quality) + 1
            ),
            titles_from_data=True,
        )
        quality_chart.set_categories(
            Reference(
                monthly_sheet, min_col=1, min_row=2,
                max_row=len(monthly_quality) + 1
            )
        )
        monthly_sheet.add_chart(quality_chart, "E2")


def markdown_table(headers, rows):
    """Render a small Markdown table with escaped cell separators."""
    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join("---" for _ in headers) + " |",
    ]
    for row in rows:
        values = [
            str(value).replace("|", "\\|").replace("\n", " ")
            for value in row
        ]
        lines.append("| " + " | ".join(values) + " |")
    return lines


def write_quality_report(
    source_frames,
    clean_frames,
    national,
    anomaly_frame,
    name_variants,
    participation,
    summary,
    whitespace_counts,
    hash_count,
    workbook_charts,
):
    """Write one consolidated profiling, anomaly, and validation report."""
    percentage_stats = percentage_summary(clean_frames)
    lines = [
        "# Consolidated data quality and anomaly report",
        "",
        "Run date: {}. Phase 2B–2E outputs were created from the validated "
        "Phase 2A workbook; no source files were downloaded or edited.".format(
            datetime.now().date().isoformat()
        ),
        "",
        "## Scope and input profile",
        "",
        "- Historical coverage: April 2024–March 2026 (24 months).",
        "- Input: `data/interim/upi_data_exploration.xlsx`.",
        "- Input records: {} remitter, {} beneficiary, and {} national "
        "monthly rows ({} dataset rows across the three separate datasets).".format(
            len(source_frames["Remitter"]),
            len(source_frames["Beneficiary"]),
            len(source_frames["National"]),
            sum(len(frame) for frame in source_frames.values()),
        ),
        "- Input source values had no empty cells in the Phase 2A columns. Missing "
        "reversal values were represented as literal strings, not blanks.",
        "- National workbook cells had {} leading/trailing whitespace values "
        "across the bank-count and volume fields; numeric cleaning trims this "
        "whitespace while retaining the original value in its `*_raw` column.".format(
            sum(whitespace_counts.values())
        ),
        "- Duplicate bank/month rows in source data: {} remitter, {} beneficiary. "
        "Duplicate national reporting months: {}.".format(
            int(source_frames["Remitter"].duplicated(
                ["reporting_period", "bank_name"]
            ).sum()),
            int(source_frames["Beneficiary"].duplicated(
                ["reporting_period", "bank_name"]
            ).sum()),
            int(source_frames["National"]["reporting_period"].duplicated().sum()),
        ),
        "",
        "## Bank names and Top 50 participation",
        "",
        "- Conservative normalization only collapses whitespace and case. It "
        "preserves punctuation, legal suffixes, and other wording. The original "
        "name remains in `bank_name_original`; `bank_name_key` supports matching.",
        "- Role-specific distinct normalized names: remitter {}, beneficiary {}. "
        "Names seen in all 24 monthly Top 50 lists: remitter {}, beneficiary {}.".format(
            clean_frames["remitter"]["bank_name_key"].nunique(),
            clean_frames["beneficiary"]["bank_name_key"].nunique(),
            clean_frames["remitter"].groupby("bank_name_key")[
                "reporting_period"
            ].nunique().eq(24).sum(),
            clean_frames["beneficiary"].groupby("bank_name_key")[
                "reporting_period"
            ].nunique().eq(24).sum(),
        ),
        "- Source spelling variants that normalize to the same case/whitespace "
        "key: remitter {}, beneficiary {} groups. Punctuation/suffix variants "
        "are not merged without authoritative evidence.".format(
            len(name_variants["remitter"]),
            len(name_variants["beneficiary"]),
        ),
        "- Month-to-month changes in the displayed Top 50 name sets are "
        "descriptive list changes, not evidence that a bank entered or left UPI. "
        "Per-month details and names are in the analysis workbook's `Participation` sheet.",
        "",
        "### Observed case/whitespace spelling variants",
        "",
    ]
    source_profile_rows = []
    for sheet_name, frame in source_frames.items():
        if sheet_name in ("Remitter", "Beneficiary"):
            duplicate_count = int(
                frame.duplicated(["reporting_period", "bank_name"]).sum()
            )
        else:
            duplicate_count = int(
                frame.duplicated(["reporting_period"]).sum()
            )
        source_profile_rows.append((
            sheet_name,
            len(frame),
            len(frame.columns),
            ", ".join(
                "{}: {}".format(dtype, count)
                for dtype, count in sorted(
                    Counter(str(dtype) for dtype in frame.dtypes).items()
                )
            ),
            int(frame.isna().sum().sum()),
            int(frame.astype(object).eq("").sum().sum()),
            duplicate_count,
        ))

    source_metric_values = []
    for role, config in ROLE_METRICS.items():
        source_frame = source_frames[config["sheet"]]
        source_metric_values.extend(
            source_frame[column].tolist()
            for column in config["metrics"]
        )
    source_metric_values = [
        value for column_values in source_metric_values for value in column_values
    ]
    comma_separated_count = sum(
        isinstance(value, str) and "," in value
        for value in source_metric_values
    )
    percent_suffixed_count = sum(
        isinstance(value, str) and "%" in value
        for value in source_metric_values
    )

    lines.extend([
        "",
        "### Worksheet profile",
        "",
    ])
    lines.extend(markdown_table(
        [
            "Source worksheet",
            "Rows",
            "Columns",
            "Source dtypes",
            "Null cells",
            "Empty-string cells",
            "Duplicate month/member rows",
        ],
        source_profile_rows,
    ))
    lines.extend([
        "",
        "- Source numeric formatting observed: {} metric cells contain thousands "
        "separators; {} percentage cells include a `%` suffix; {} national "
        "numeric cells have surrounding whitespace. Original displayed values "
        "are retained in `*_raw` columns.".format(
            comma_separated_count,
            percent_suffixed_count,
            sum(whitespace_counts.values()),
        ),
        "- In cleaned tables, numeric measurements use nullable `Float64` or "
        "`Int64` types; reporting dates use pandas datetime, and source text "
        "columns remain strings. Missing markers are counted separately from "
        "empty cells and remain visible in raw-value columns.",
        "",
        "### Cleaned table dtype and null profile",
        "",
    ])
    cleaned_profile_rows = []
    for dataset, frame in (
        ("Remitter", clean_frames["remitter"]),
        ("Beneficiary", clean_frames["beneficiary"]),
        ("National", national),
    ):
        cleaned_profile_rows.append((
            dataset,
            len(frame),
            len(frame.columns),
            ", ".join(
                "{}: {}".format(dtype, count)
                for dtype, count in sorted(
                    Counter(str(dtype) for dtype in frame.dtypes).items()
                )
            ),
            int(frame.isna().sum().sum()),
        ))
    lines.extend(markdown_table(
        ["Cleaned dataset", "Rows", "Columns", "Dtype counts", "Null cells"],
        cleaned_profile_rows,
    ))

    for role in ("remitter", "beneficiary"):
        lines.append("**{}**".format(role.title()))
        if not name_variants[role]:
            lines.append("- None observed.")
        else:
            lines.extend(
                "- `{}`: {}".format(key, ", ".join(values))
                for key, values in sorted(name_variants[role].items())
            )

    lines.extend([
        "",
        "## Percentage component investigation",
        "",
        "- Diagnostic: `approved_percent + business_declined_percent + "
        "technical_declined_percent`, compared with 100 using a ±0.02 "
        "percentage-point screen. With three source values displayed to two "
        "decimal places, this is a rounding-oriented screen, not proof of an "
        "official accounting identity.",
        "- The beneficiary `deemed_approved_percent` is not added to the three "
        "primary categories because its definition/overlap was not independently "
        "verified. Remitter and beneficiary rates remain separate.",
        "- Remitter: {} of 1,200 rows within the screen; {} review rows; sums "
        "range from {} to {}.".format(
            percentage_stats["remitter"]["within_tolerance"],
            percentage_stats["remitter"]["review"]
            + percentage_stats["remitter"]["invalid_component"],
            percentage_stats["remitter"]["min_sum"],
            percentage_stats["remitter"]["max_sum"],
        ),
        "- Beneficiary: {} of 1,200 rows within the screen; {} review rows; sums "
        "range from {} to {}.".format(
            percentage_stats["beneficiary"]["within_tolerance"],
            percentage_stats["beneficiary"]["review"]
            + percentage_stats["beneficiary"]["invalid_component"],
            percentage_stats["beneficiary"]["min_sum"],
            percentage_stats["beneficiary"]["max_sum"],
        ),
        "- Displayed-sum distribution (rows): remitter: exactly 100.00% = {}, "
        "99.99% = {}, 100.01% = {}; beneficiary: exactly 100.00% = {}, "
        "99.99% = {}, 100.01% = {}. Differences of 0.01 percentage point "
        "are consistent with displayed rounding; the 0.02-point screen is a "
        "diagnostic, not an asserted NPCI rule.".format(
            percentage_stats["remitter"]["exactly_100"],
            percentage_stats["remitter"]["below_100_by_001"],
            percentage_stats["remitter"]["above_100_by_001"],
            percentage_stats["beneficiary"]["exactly_100"],
            percentage_stats["beneficiary"]["below_100_by_001"],
            percentage_stats["beneficiary"]["above_100_by_001"],
        ),
        "- All 50 beneficiary rows for 2025-01 have approved/BD/TD values around "
        "0.92%–1.00% and sums around 0.99%–1.01%. This is preserved as published; "
        "no decimal shift or correction was inferred. The source offers no "
        "definition explaining this cluster.",
        "- A further beneficiary sum discrepancy occurs for 2024-09 "
        "(124.59%, including the 124.22% approved value) and two rows in "
        "2024-11 (99.92% and 99.97%). These rows remain flagged.",
        "- No percentage-based national failure rate was calculated. No "
        "remitter/beneficiary volumes were combined.",
        "",
        "## Missing and invalid metric values",
        "",
        "- The 19 remitter debit-reversal count markers `-` and three "
        "debit-reversal-success markers `NaN%` became null in the numeric "
        "columns; each literal source value remains in its corresponding "
        "`*_raw` column and the anomaly log.",
        "- The beneficiary 124.22% approval value remains numeric 124.22 and "
        "is retained verbatim in `approved_percent_raw`. It is flagged as "
        "out-of-range and its row's percentage-derived estimates are null.",
        "- Estimates are produced only when the total volume and all three "
        "primary rates are numeric, within 0–100, and reconcile within ±0.02 "
        "percentage points. They are labeled estimated millions of transactions "
        "because both input volume and published percentages are rounded.",
        "- Separate estimates for beneficiary deemed-approved percentage are "
        "not added to approved estimates; they may overlap.",
        "- No averages or zeros were substituted for missing metrics.",
        "",
        "## Anomaly log",
        "",
        "The table below gives every row-level numeric/percentage exception. "
        "The percentage-sum entry for a row may coexist with a field-level "
        "out-of-range entry.",
        "",
    ])
    if anomaly_frame.empty:
        lines.append("- No row-level anomalies recorded.")
    else:
        for row in anomaly_frame.itertuples(index=False):
            lines.append(
                "- **{}** — {} `{}` row {} ({}, {}): source `{}`; parsed `{}`. "
                "{}".format(
                    row.anomaly_type,
                    row.dataset,
                    row.reporting_period,
                    row.source_row_number,
                    row.bank_name_original or "national aggregate",
                    row.metric,
                    row.original_value,
                    row.cleaned_value,
                    row.handling,
                )
            )

    lines.extend([
        "",
        "## Automated deliverables and validation",
        "",
        "- Clean CSVs: `data/processed/remitter_cleaned.csv` ({} rows), "
        "`beneficiary_cleaned.csv` ({} rows), and `national_cleaned.csv` "
        "({} rows).".format(
            len(clean_frames["remitter"]),
            len(clean_frames["beneficiary"]),
            len(national),
        ),
        "- Separate analysis workbook: `data/interim/upi_analysis.xlsx`; the "
        "Phase 2A workbook was not overwritten. It includes profiles, monthly "
        "national charts, Top 50 presence changes, Excel percentage-sum formulas, "
        "conditional formatting, and an anomaly log.",
        "- Source SHA-256 checks: {} manifest-listed files checked; {} "
        "mismatches.".format(hash_count, len(summary["hash_mismatches"])),
        "- August 2025 comparison: {} of 4 supplied reference records passed.".format(
            summary["references_passed"]
        ),
        "- Structural, CSV round-trip, calendar, numeric-type, source-trace, "
        "and workbook checks: {}.".format(
            "PASS with documented anomalies"
            if not summary["exceptions"]
            else "exceptions: " + "; ".join(summary["exceptions"])
        ),
        "",
        "## Limitations and decisions",
        "",
        "- The source tables are monthly Top 50 bank aggregates, not a complete "
        "bank universe or transaction-level data. A bank outside a month's "
        "Top 50 is not thereby proven inactive.",
        "- BD and TD are expanded in the cleaned column names for readability; "
        "their official metric definitions and denominators were not independently "
        "verified because live NPCI source access was previously unavailable.",
        "- `estimated_*_transactions_mn` fields are approximations obtained by "
        "multiplying reported monthly volume by a displayed rounded percentage. "
        "They are not exact counts and must not be summed across bank roles to "
        "claim national transaction totals.",
        "- No technical root cause, causal relationship, or national failure rate "
        "is inferred. Redistribution permissions remain unverified.",
        "",
        "## Implementation and execution notes",
        "",
        "- **Phase 2B:** `read_phase2a_workbook`, `profile_frame`, "
        "`bank_participation_summary`, and `percentage_summary` profile the "
        "three validated worksheets, names, monthly presence, and published "
        "percentage sums.",
        "- **Phase 2C:** `parse_source_number`, `clean_bank_frame`, and "
        "`clean_national_frame` use `Decimal` for parsing, pandas nullable "
        "numeric columns for downstream work, and parallel `*_raw` columns "
        "plus `data_quality_report.md` entries for provenance. No source file "
        "is edited and no missing value is imputed.",
        "- **Phase 2D:** `add_calendar_fields` assigns calendar and Indian "
        "financial labels. Estimate columns multiply reported role volume by "
        "the corresponding rate only for rows passing the documented checks; "
        "they remain estimates, not transaction counts.",
        "- **Phase 2E:** `validate_frames`, `validate_csv_roundtrip`, and "
        "`validate_analysis_workbook` check coverage, counts, duplicates, "
        "types, source references, hashes, reference rows, workbook sheets, "
        "formulas, and charts.",
        "- pandas reads the Phase 2A workbook and writes three distinct CSVs. "
        "`pandas.ExcelWriter` with openpyxl creates the separate analysis "
        "workbook; openpyxl adds `SUM`, `COUNTIF`, and `COUNTIFS` formulas, "
        "conditional formatting, and line charts. Excel calculates formulas "
        "when the workbook is opened; openpyxl does not calculate formula "
        "results itself.",
        "- Run from the workspace with "
        "`.venv\\Scripts\\python.exe scripts\\clean_transform.py`. "
        "The implementation uses the existing pandas, NumPy, and openpyxl "
        "versions and does not install packages.",
        "",
        "## Excel practice (optional, for later study)",
        "",
        "1. In `Percentage Checks`, inspect the formula `SUM` of approved, BD, "
        "and TD percentages and the `review` conditional formatting. Compare it "
        "with `Monthly Quality`; the workbook recalculates formulas when opened "
        "in Excel.",
        "2. Create a PivotTable from `Remitter Profile`: rows = `financial_year`, "
        "columns = `financial_quarter`, values = count of `source_record_id`. "
        "Use this only to practise time grouping; it is not transaction count.",
        "3. For each role separately, create a PivotTable with `reporting_period` "
        "as rows, `financial_year` as a filter, and average `approved_percent` "
        "as a descriptive unweighted bank average. Do not present it as a "
        "volume-weighted network rate.",
        "4. Apply conditional formatting to `primary_percentage_sum_status` "
        "and compare visually with the `National Monthly` line charts.",
        "5. Use `source_filename` and `source_row_number` to trace any selected "
        "row back to its source.",
        "",
        "## Interview practice",
        "",
        "- **Why keep remitter and beneficiary separate?** They describe different "
        "roles and potentially different denominators; combining their volumes "
        "could double count or misrepresent the network.",
        "- **Why preserve `-` and `NaN%` in raw columns?** They distinguish "
        "published missing/undefined markers from numeric zero and maintain "
        "source provenance.",
        "- **Why are transaction estimates labeled estimates?** The published "
        "volumes and percentages are rounded, so multiplication cannot recover "
        "an exact integer transaction count.",
        "- **Does a Top 50 exit mean a bank stopped UPI participation?** No. It "
        "only means its name is absent from that month's published Top 50 list.",
        "- **What does a percentage sum of 100 prove?** Only that the displayed "
        "components pass this diagnostic; it does not independently establish "
        "NPCI's formal definitions or denominators.",
        "",
        "No MySQL, Power BI, machine learning, or Phase 3 work was started.",
        "",
    ])
    QUALITY_REPORT_PATH.write_text("\n".join(lines), encoding="utf-8")


def field_description(column, dataset):
    """Explain a cleaned column, its provenance, unit, or derived meaning."""
    fixed = {
        "source_filename": "Original file name from which this row was extracted.",
        "source_row_number": "One-based JSON results position or original worksheet row.",
        "source_record_id": "Source API record identifier; not a transaction ID.",
        "bank_rank_raw": "Original source rank text.",
        "bank_rank": "Numeric rank in that month's published Top 50.",
        "bank_name_original": "Original bank name exactly as extracted.",
        "bank_name_standardized": "Most frequent source spelling after whitespace/case grouping only.",
        "bank_name_key": "Case-folded, whitespace-collapsed match key; punctuation and suffixes remain.",
        "product_name": "Source product label.",
        "source_tab": "Source API tab label.",
        "participant_role": "Source remitter or beneficiary role.",
        "reporting_year_raw": "Original year field from JSON.",
        "reporting_year": "Numeric reporting year.",
        "reporting_month_raw": "Original abbreviated month field from JSON.",
        "source_month_label": "Original national workbook month label.",
        "reporting_period": "Standardized YYYY-MM month key.",
        "reporting_date": "First calendar day of the reporting month.",
        "calendar_year": "Calendar year of the reporting month.",
        "calendar_month": "Calendar month number, January=1.",
        "financial_year": "Indian financial year, April through March.",
        "financial_quarter": "Indian financial quarter: Q1 Apr-Jun, Q2 Jul-Sep, Q3 Oct-Dec, Q4 Jan-Mar.",
        "banks_live_on_upi": "Number of banks live on UPI, unit: banks.",
        "upi_volume_mn": "National UPI volume, source unit: millions of transactions.",
        "upi_value_crore": "National UPI transaction value, source unit: crore rupees.",
        "primary_percentage_sum_pct": "Diagnostic sum of approved, BD, and TD percentages; not a new business rate.",
        "primary_percentage_sum_status": "Rounding-screen status for the three displayed percentage components.",
        "estimated_approved_transactions_mn": "Estimated million transactions: volume x approved percentage / 100; rounded inputs.",
        "estimated_business_declined_transactions_mn": "Estimated million transactions from BD%; rounded inputs.",
        "estimated_technical_declined_transactions_mn": "Estimated million transactions from TD%; rounded inputs.",
        "estimated_deemed_approved_transactions_mn": "Separate estimate from deemed-approved%; may overlap approved.",
    }
    if column in fixed:
        return fixed[column]
    if column.endswith("_raw"):
        return "Unmodified source value for `{}`; retained for provenance.".format(
            column[:-4]
        )
    if column.endswith("_percent"):
        return "Numeric percentage points from the source; 93.66 means 93.66%, not 0.9366."
    if column == "total_volume_mn":
        return "Role-specific total volume, source unit: millions of transactions."
    if column == "debit_reversal_count_mn":
        return "Published debit reversal count, source unit: millions; markers become null in the numeric field."
    if column == "bank_name_key":
        return "Conservative name matching key."
    return "Numeric cleaned field or source context from the {} dataset.".format(dataset)


def write_data_dictionary(clean_frames, national):
    """Write column mappings, units, and cleaning semantics for all three CSVs."""
    output_frames = {
        "Remitter": clean_frames["remitter"],
        "Beneficiary": clean_frames["beneficiary"],
        "National": national,
    }
    lines = [
        "# Cleaned UPI data dictionary",
        "",
        "Generated by `scripts/clean_transform.py`. Raw value columns ending "
        "`_raw` preserve the Phase 2A workbook's original cell text/value. "
        "Numeric columns are parsed for downstream use; CSV blanks in those "
        "columns represent nulls, never imputed zeros.",
        "",
        "All bank role metrics remain in their published source units. Percentages "
        "are stored in percentage points (for example 93.66 means 93.66%). "
        "The national fields retain the source units of banks, million "
        "transactions, and crore rupees.",
        "",
        "A derived `reporting_date` is the first day of each reporting month. "
        "Financial years follow April–March and quarters follow April–June "
        "(Q1), July–September (Q2), October–December (Q3), January–March (Q4).",
        "",
    ]
    source_mapping_rows = []
    for role, config in ROLE_METRICS.items():
        source_mapping_rows.extend([
            (role, "id", "source_record_id"),
            (role, config["rank_field"], "bank_rank_raw / bank_rank"),
            (role, config["bank_field"], "bank_name_original"),
            (role, "year", "reporting_year_raw / reporting_year"),
            (role, "month", "reporting_month_raw"),
            (role, "year + month", "reporting_period (derived YYYY-MM key)"),
        ])
        source_mapping_rows.extend(
            (role, source_field, output_field + "_raw / " + output_field)
            for output_field, source_field in config["metrics"].items()
        )
    source_mapping_rows.extend([
        ("National Excel", "Month", "source_month_label / reporting_period"),
        (
            "National Excel",
            "No. of Banks live on UPI",
            "banks_live_on_upi_raw / banks_live_on_upi",
        ),
        (
            "National Excel",
            "Volume (In Mn.)",
            "upi_volume_mn_raw / upi_volume_mn",
        ),
        (
            "National Excel",
            "Value (In Cr.)",
            "upi_value_crore_raw / upi_value_crore",
        ),
    ])
    lines.extend([
        "## Original source field mapping",
        "",
        "Bank metric names below are the original JSON keys. The Phase 2A "
        "workbook already mapped these keys to readable columns; the cleaned "
        "CSV stores the parsed value and its original Phase 2A value side by side.",
        "",
    ])
    lines.extend(markdown_table(
        ["Dataset", "Original source field", "Cleaned column(s)"],
        source_mapping_rows,
    ))
    lines.append("")

    for dataset, frame in output_frames.items():
        lines.extend([
            "## {}".format(dataset),
            "",
            "Cleaned CSV: `data/processed/{}_cleaned.csv`.".format(
                dataset.lower()
            ),
            "",
        ])
        rows = []
        for column in frame.columns:
            rows.append((
                column,
                str(frame[column].dtype),
                field_description(column, dataset.lower()),
            ))
        lines.extend(markdown_table(["Column", "Pandas dtype", "Meaning / source mapping"], rows))
        lines.append("")

    lines.extend([
        "## Source fields excluded",
        "",
        "The Phase 2A workbook's administrative API fields (`status`, "
        "`totalCount`, `table_headers`, `fileUrl`, `created_at`, `updated_at`, "
        "`published_at`, `created_by_id`, `updated_by_id`, and `locale`) are "
        "not included in cleaned analytical CSVs. Source identifiers, ranks, "
        "participant roles, products, tab names, reporting period, file names, "
        "and row references are retained.",
        "",
        "## Naming and estimate policy",
        "",
        "Bank matching changes only case and whitespace. Punctuation, `Ltd`/"
        "`Limited`, and other wording are not merged without authoritative "
        "evidence. The original spelling remains alongside the standardized "
        "display name and match key.",
        "",
        "Estimated category transaction counts are expressed in millions and "
        "computed from reported volume times the corresponding percentage "
        "divided by 100 only when the three primary components are valid and "
        "reconcile within 0.02 percentage points. They are approximate because "
        "source percentages and volumes are rounded. Beneficiary deemed-approved "
        "estimates are separate and are not added to approved estimates.",
        "",
    ])
    DICTIONARY_PATH.write_text("\n".join(lines), encoding="utf-8")


def update_verification_document(report_summary, clean_frames, national):
    """Append/replace the Phase 2B–2E results while preserving prior findings."""
    marker = "## Phase 2B–2E profiling, cleaning, transformation, and validation"
    text = VERIFICATION_PATH.read_text(encoding="utf-8")
    section = [
        marker,
        "",
        "- Executed with the selected project `.venv`; dependency versions were "
        "unchanged.",
        "- Created `data/interim/upi_analysis.xlsx`; retained the Phase 2A "
        "`upi_data_exploration.xlsx` unchanged.",
        "- Created cleaned CSVs in `data/processed/`: {} remitter, {} beneficiary, "
        "{} national rows.".format(
            len(clean_frames["remitter"]),
            len(clean_frames["beneficiary"]),
            len(national),
        ),
        "- Reporting coverage is complete for April 2024–March 2026. All "
        "{} manifest-listed raw source files matched their recorded SHA-256 "
        "hashes.".format(report_summary["hashes_checked"]),
        "- {} of four supplied August 2025 reference rows passed. Percentage "
        "and percentage-sum exceptions remain preserved and are documented "
        "in `docs/data_quality_report.md`.".format(
            report_summary["references_passed"]
        ),
        "- Bank roles were not combined; no national failure rate, imputation, "
        "or root-cause attribution was created.",
        "- Phase 2B–2E are complete. MySQL/Power BI implementation and later "
        "analysis phases have not started.",
        "",
    ]
    if marker in text:
        text = text[:text.index(marker)].rstrip() + "\n\n"
    VERIFICATION_PATH.write_text(
        text + "\n".join(section),
        encoding="utf-8",
    )


def write_csvs_and_docs(
    source_frames,
    clean_frames,
    national,
    anomaly_frame,
    name_variants,
    participation,
    summary,
    whitespace_counts,
):
    """Write the three CSVs, analysis workbook, dictionary, and report."""
    write_clean_csvs(clean_frames, national)
    check_rows = percentage_check_frame(clean_frames)
    monthly_quality = pd.DataFrame({
        "reporting_period": REPORTING_PERIODS,
        "remitter_review_rows": [None] * len(REPORTING_PERIODS),
        "beneficiary_review_rows": [None] * len(REPORTING_PERIODS),
    })
    build_analysis_workbook(
        clean_frames,
        national,
        anomaly_frame,
        participation,
        check_rows,
        monthly_quality,
    )
    write_data_dictionary(clean_frames, national)
    write_quality_report(
        source_frames,
        clean_frames,
        national,
        anomaly_frame,
        name_variants,
        participation,
        summary,
        whitespace_counts,
        summary["hashes_checked"],
        6,
    )
    update_verification_document(summary, clean_frames, national)


def validate_analysis_workbook(
    clean_frames,
    national,
    anomaly_frame,
    participation,
    check_rows,
    monthly_quality,
):
    """Verify sheet names, data dimensions, formulas, formatting, and charts."""
    workbook = load_workbook(ANALYSIS_PATH, data_only=False)
    expected_sheets = [
        "Overview",
        "Remitter Profile",
        "Beneficiary Profile",
        "National Monthly",
        "Participation",
        "Percentage Checks",
        "Monthly Quality",
        "Anomaly Log",
    ]
    if workbook.sheetnames != expected_sheets:
        raise ValueError(
            "Analysis workbook sheets differ: {}".format(workbook.sheetnames)
        )

    content_frames = {
        "Remitter Profile": clean_frames["remitter"],
        "Beneficiary Profile": clean_frames["beneficiary"],
        "National Monthly": national,
        "Participation": participation,
        "Percentage Checks": check_rows.iloc[:, :7],
        "Monthly Quality": monthly_quality.iloc[:, :1],
        "Anomaly Log": anomaly_frame,
    }
    for sheet_name, frame in content_frames.items():
        worksheet = workbook[sheet_name]
        expected_headers = list(frame.columns)
        actual_headers = [
            worksheet.cell(1, column_number).value
            for column_number in range(1, len(expected_headers) + 1)
        ]
        if actual_headers != expected_headers:
            raise ValueError("{} headers differ from the DataFrame".format(sheet_name))
        for row_number, values in enumerate(
            frame.itertuples(index=False, name=None), start=2
        ):
            for column_number, expected in enumerate(values, start=1):
                actual = worksheet.cell(row_number, column_number).value
                if pd.isna(expected):
                    matches = actual is None
                elif expected == "":
                    matches = actual in ("", None)
                elif isinstance(expected, pd.Timestamp):
                    matches = actual == expected.to_pydatetime()
                elif isinstance(expected, Number) and not isinstance(expected, bool):
                    matches = (
                        isinstance(actual, Number)
                        and math.isclose(
                            float(actual),
                            float(expected),
                            rel_tol=1e-12,
                            abs_tol=1e-12,
                        )
                    )
                else:
                    matches = actual == expected
                if not matches:
                    raise ValueError(
                        "{} cell {}{} differs from the DataFrame".format(
                            sheet_name,
                            worksheet.cell(row_number, column_number).column_letter,
                            row_number,
                        )
                    )

    expected_rows = {
        "Remitter Profile": len(clean_frames["remitter"]),
        "Beneficiary Profile": len(clean_frames["beneficiary"]),
        "National Monthly": len(national),
        "Participation": 48,
        "Percentage Checks": 2400,
        "Monthly Quality": 24,
        "Anomaly Log": len(anomaly_frame),
    }
    formula_count = 0
    chart_count = 0
    for sheet_name, expected_count in expected_rows.items():
        worksheet = workbook[sheet_name]
        if worksheet.max_row - 1 != expected_count:
            raise ValueError(
                "{} has {} data rows, expected {}".format(
                    sheet_name, worksheet.max_row - 1, expected_count
                )
            )
        if worksheet.freeze_panes != "A2" and sheet_name != "Overview":
            raise ValueError("{} header row is not frozen".format(sheet_name))
        if not worksheet.auto_filter.ref:
            raise ValueError("{} has no Excel filter".format(sheet_name))
        chart_count += len(worksheet._charts)
        for row in worksheet.iter_rows():
            formula_count += sum(
                1 for cell in row
                if isinstance(cell.value, str) and cell.value.startswith("=")
            )

    if formula_count < 2400:
        raise ValueError("Analysis workbook is missing expected Excel formulas")
    if chart_count != 6:
        raise ValueError(
            "Analysis workbook has {} charts; expected 6".format(chart_count)
        )
    return formula_count, chart_count


def main():
    """Run the approved Phase 2B–2E workflow once and report outcomes."""
    source_frames = read_phase2a_workbook()
    before_hash_count, before_hash_mismatches = add_source_manifest_hashes()
    if before_hash_mismatches:
        raise ValueError(
            "Raw source integrity check failed before processing: {}".format(
                before_hash_mismatches
            )
        )

    canonical_names, name_variants = build_bank_name_map({
        "remitter": source_frames["Remitter"],
        "beneficiary": source_frames["Beneficiary"],
    })

    anomalies = []
    clean_frames = {
        role: clean_bank_frame(
            source_frames[config["sheet"]],
            role,
            canonical_names,
            anomalies,
        )
        for role, config in ROLE_METRICS.items()
    }
    national_source = source_frames["National"]
    whitespace_counts = {
        column: int(sum(
            isinstance(value, str) and value != value.strip()
            for value in national_source[column]
        ))
        for column in ("banks_live_on_upi", "upi_volume_mn", "upi_value_crore")
    }
    national = clean_national_frame(national_source, anomalies)
    anomaly_frame = make_anomaly_frame(anomalies)

    summary = validate_frames(
        source_frames, clean_frames, national, anomaly_frame
    )
    if summary["exceptions"]:
        raise ValueError(
            "Blocking validation failures: {}".format(summary["exceptions"])
        )

    participation = bank_participation_summary(clean_frames)
    check_rows = percentage_check_frame(clean_frames)
    write_clean_csvs(clean_frames, national)
    monthly_quality = pd.DataFrame({
        "reporting_period": REPORTING_PERIODS,
        "remitter_review_rows": [None] * len(REPORTING_PERIODS),
        "beneficiary_review_rows": [None] * len(REPORTING_PERIODS),
    })
    build_analysis_workbook(
        clean_frames,
        national,
        anomaly_frame,
        participation,
        check_rows,
        monthly_quality,
    )
    csv_checks = validate_csv_roundtrip(
        {**clean_frames, "national": national}
    )
    formula_count, chart_count = validate_analysis_workbook(
        clean_frames,
        national,
        anomaly_frame,
        participation,
        check_rows,
        monthly_quality,
    )

    final_hash_count, final_hash_mismatches = add_source_manifest_hashes()
    if final_hash_mismatches or final_hash_count != before_hash_count:
        raise ValueError(
            "Raw source integrity changed during processing: {}".format(
                final_hash_mismatches
            )
        )
    summary["hashes_checked"] = final_hash_count
    summary["hash_mismatches"] = final_hash_mismatches
    summary["exceptions"] = []

    write_data_dictionary(clean_frames, national)
    write_quality_report(
        source_frames,
        clean_frames,
        national,
        anomaly_frame,
        name_variants,
        participation,
        summary,
        whitespace_counts,
        final_hash_count,
        chart_count,
    )
    update_verification_document(summary, clean_frames, national)

    print("Phase 2B–2E validation: PASS with documented source anomalies")
    print("Project interpreter: {}".format(ROOT / ".venv" / "Scripts" / "python.exe"))
    print("Records: remitter={}, beneficiary={}, national={}".format(
        len(clean_frames["remitter"]),
        len(clean_frames["beneficiary"]),
        len(national),
    ))
    print("Reporting coverage: {} through {}".format(
        REPORTING_PERIODS[0], REPORTING_PERIODS[-1]
    ))
    print("Row-level anomaly entries: {}".format(len(anomaly_frame)))
    print("Percentage reconciliation: {}".format(percentage_summary(clean_frames)))
    print("Bank spelling variant groups: remitter={}, beneficiary={}".format(
        len(name_variants["remitter"]), len(name_variants["beneficiary"])
    ))
    print("Manifest-listed raw files verified: {}".format(final_hash_count))
    print("August 2025 reference rows passed: {}".format(
        summary["references_passed"]
    ))
    print("CSV round-trip checks: {}".format("; ".join(csv_checks)))
    print("Analysis workbook formulas={}, charts={}".format(
        formula_count, chart_count
    ))
    print("Analysis workbook: {}".format(ANALYSIS_PATH))
    print("Clean CSV directory: {}".format(PROCESSED_DIR))
    print("Quality report: {}".format(QUALITY_REPORT_PATH))
    print("Data dictionary: {}".format(DICTIONARY_PATH))


if __name__ == "__main__":
    main()
