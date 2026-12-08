"""Build a monthly UPI reporting workbook from the validated Phase 2 CSVs."""

import argparse
import csv
import hashlib
import os
import re
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.series import SeriesLabel
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Font, PatternFill


ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data" / "processed"
INTERIM_DIR = ROOT / "data" / "interim"
REPORT_DIR = ROOT / "reports"
MANIFEST_PATH = ROOT / "docs" / "source_manifest.csv"
STATISTICAL_WORKBOOK = INTERIM_DIR / "upi_phase3_statistical_analysis.xlsx"
SQL_WORKBOOK = INTERIM_DIR / "upi_sql_business_results.xlsx"
EXPECTED_ROWS = {"remitter": 1200, "beneficiary": 1200, "national": 24}
EXPECTED_PERIODS = [
    str(period) for period in pd.period_range("2024-04", "2026-03", freq="M")
]
ROLES = ("remitter", "beneficiary")
PERCENTAGE_COLUMNS = (
    "approved_percent",
    "business_declined_percent",
    "technical_declined_percent",
)
ESTIMATE_COLUMNS = {
    "approved_percent": "estimated_approved_transactions_mn",
    "business_declined_percent": "estimated_business_declined_transactions_mn",
    "technical_declined_percent": "estimated_technical_declined_transactions_mn",
}
EXPECTED_SHEETS = [
    "Executive Summary",
    "National Trends",
    "Transaction Reliability",
    "Bank Performance",
    "Debit Reversals",
    "Data Quality",
    "Business Observations",
]
INTEGER_COLUMNS = {
    "source_row_number",
    "source_record_id",
    "bank_rank",
    "banks_live_on_upi",
    "calendar_year",
    "calendar_month",
    "source_bank_rows",
    "eligible_bank_rows",
    "excluded_bank_rows",
    "observed_valid_rows",
    "review_gated_rows",
    "eligible_months_24m",
    "top50_months_24m",
    "technical_decline_rank",
    "estimated_decline_contribution_rank",
}
QUALITY_COUNT_METRICS = {
    "Source bank-month rows",
    "Primary KPI eligible rows",
    "Primary KPI excluded rows",
    "Primary percentage reconciliation exceptions",
    "Debit reversal count '-' markers",
    "Debit reversal success 'NaN%' markers",
    "Beneficiary approval '124.22%' values",
    "Percent-marked reversal count values",
    "Beneficiary reconciliation-flagged rows",
    "Suppressed beneficiary derived estimates",
}


def verify_raw_manifest():
    """Verify every raw file against the Phase 1 manifest before reporting."""
    with MANIFEST_PATH.open(
        "r", newline="", encoding="utf-8-sig"
    ) as manifest_file:
        manifest_rows = list(csv.DictReader(manifest_file))

    checked = 0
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
        if not path.is_file():
            raise FileNotFoundError("Manifest source is missing: {}".format(filename))
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        if digest != row["SHA-256 hash"]:
            raise ValueError("Raw-source hash mismatch: {}".format(filename))
        checked += 1

    if checked != 50:
        raise ValueError("Verified {} raw files; expected 50".format(checked))
    return checked


def read_inputs():
    """Read the three cleaned CSVs while retaining source marker strings."""
    raw_text_columns = {
        "bank_rank_raw": "string",
        "total_volume_mn_raw": "string",
        "approved_percent_raw": "string",
        "business_declined_percent_raw": "string",
        "technical_declined_percent_raw": "string",
        "debit_reversal_count_mn_raw": "string",
        "debit_reversal_success_percent_raw": "string",
        "deemed_approved_percent_raw": "string",
        "upi_volume_mn_raw": "string",
        "upi_value_crore_raw": "string",
    }
    frames = {
        "remitter": pd.read_csv(
            DATA_DIR / "remitter_cleaned.csv", dtype=raw_text_columns
        ),
        "beneficiary": pd.read_csv(
            DATA_DIR / "beneficiary_cleaned.csv", dtype=raw_text_columns
        ),
        "national": pd.read_csv(
            DATA_DIR / "national_cleaned.csv", dtype=raw_text_columns
        ),
    }

    required = {
        "remitter": {
            "source_filename", "source_row_number", "reporting_period",
            "reporting_date", "bank_name_key", "bank_name_original",
            "bank_name_standardized", "bank_rank", "total_volume_mn",
            *PERCENTAGE_COLUMNS, "debit_reversal_count_mn",
            "debit_reversal_count_mn_raw", "debit_reversal_success_percent",
            "debit_reversal_success_percent_raw",
            "primary_percentage_sum_status",
            *ESTIMATE_COLUMNS.values(),
        },
        "beneficiary": {
            "source_filename", "source_row_number", "reporting_period",
            "reporting_date", "bank_name_key", "bank_name_original",
            "bank_name_standardized", "bank_rank", "total_volume_mn",
            *PERCENTAGE_COLUMNS, "primary_percentage_sum_status",
            *ESTIMATE_COLUMNS.values(),
            "estimated_deemed_approved_transactions_mn",
            "approved_percent_raw",
        },
        "national": {
            "source_filename", "source_row_number", "reporting_period",
            "reporting_date", "financial_year", "financial_quarter",
            "banks_live_on_upi", "upi_volume_mn", "upi_value_crore",
        },
    }
    for name, frame in frames.items():
        missing = required[name].difference(frame.columns)
        if missing:
            raise ValueError(
                "{} CSV is missing required columns: {}".format(
                    name, ", ".join(sorted(missing))
                )
            )
        if len(frame) != EXPECTED_ROWS[name]:
            raise ValueError(
                "{} CSV has {} rows; expected {}".format(
                    name, len(frame), EXPECTED_ROWS[name]
                )
            )
        if frame["reporting_period"].nunique() != 24:
            raise ValueError("{} CSV does not cover 24 distinct months".format(name))
        if sorted(frame["reporting_period"].unique()) != EXPECTED_PERIODS:
            raise ValueError("{} CSV has unexpected month coverage".format(name))
        if frame["source_filename"].isna().any():
            raise ValueError("{} CSV contains a missing source filename".format(name))
        if frame["source_row_number"].isna().any():
            raise ValueError("{} CSV contains a missing source row reference".format(name))
        if frame.duplicated(["source_filename", "source_row_number"]).any():
            raise ValueError(
                "{} CSV contains duplicate source filename/row references".format(name)
            )

    for role in ROLES:
        frame = frames[role]
        if frame.duplicated(["reporting_period", "bank_name_key"]).any():
            raise ValueError("{} has duplicate bank/month identities".format(role))
        if frame["primary_percentage_sum_status"].isna().any():
            raise ValueError("{} has a missing primary quality status".format(role))

    if frames["national"]["reporting_period"].duplicated().any():
        raise ValueError("National statistics contain duplicate reporting months")
    source_file_counts = {
        "remitter": frames["remitter"]["source_filename"].nunique(),
        "beneficiary": frames["beneficiary"]["source_filename"].nunique(),
        "national": frames["national"]["source_filename"].nunique(),
    }
    if source_file_counts != {"remitter": 24, "beneficiary": 24, "national": 2}:
        raise ValueError(
            "Source file coverage changed: {!r}".format(source_file_counts)
        )

    marker_counts = {
        "remitter_reversal_count_dash": int(
            frames["remitter"]["debit_reversal_count_mn_raw"].eq("-").sum()
        ),
        "remitter_reversal_success_nan": int(
            frames["remitter"]["debit_reversal_success_percent_raw"]
            .eq("NaN%").sum()
        ),
        "beneficiary_124_22_percent": int(
            frames["beneficiary"]["approved_percent_raw"]
            .eq("124.22%").sum()
        ),
        "percent_marked_reversal_count": int(
            frames["remitter"]["debit_reversal_count_mn_raw"]
            .str.contains("%", regex=False, na=False).sum()
        ),
    }
    expected_markers = {
        "remitter_reversal_count_dash": 19,
        "remitter_reversal_success_nan": 3,
        "beneficiary_124_22_percent": 1,
        "percent_marked_reversal_count": 1,
    }
    if marker_counts != expected_markers:
        raise ValueError(
            "Known source markers changed: {!r}".format(marker_counts)
        )

    beneficiary = frames["beneficiary"]
    flagged_beneficiary = int(
        beneficiary["primary_percentage_sum_status"]
        .ne("within_rounding_tolerance").sum()
    )
    suppressed_estimates = int(
        beneficiary.loc[
            beneficiary["primary_percentage_sum_status"]
            .ne("within_rounding_tolerance"),
            list(ESTIMATE_COLUMNS.values())
            + ["estimated_deemed_approved_transactions_mn"],
        ].isna().sum().sum()
    )
    if flagged_beneficiary != 53 or suppressed_estimates != 212:
        raise ValueError(
            "Beneficiary quality counts changed: flagged={}, suppressed={}".format(
                flagged_beneficiary, suppressed_estimates
            )
        )

    return frames, marker_counts, flagged_beneficiary, suppressed_estimates


def eligible_role_rows(frame):
    """Apply the exact Phase 3 primary-rate eligibility screen."""
    eligible = (
        frame["primary_percentage_sum_status"]
        .eq("within_rounding_tolerance")
        & frame["total_volume_mn"].notna()
        & frame["total_volume_mn"].ge(0)
    )
    for column in PERCENTAGE_COLUMNS:
        eligible &= frame[column].between(0, 100, inclusive="both")
    return frame.loc[eligible].copy()


def weighted_rate(frame, metric, weight="total_volume_mn"):
    """Calculate a rate only with its matching, non-negative denominator."""
    values = pd.to_numeric(frame[metric], errors="coerce")
    weights = pd.to_numeric(frame[weight], errors="coerce")
    usable = values.notna() & weights.notna() & weights.ge(0)
    denominator = float(weights.loc[usable].sum())
    if denominator <= 0:
        return np.nan
    return float((values.loc[usable] * weights.loc[usable]).sum() / denominator)


def read_review_months():
    """Reuse the already validated Phase 3 monthly reversal review labels."""
    if not STATISTICAL_WORKBOOK.is_file():
        raise FileNotFoundError(
            "Required Phase 3 workbook is missing: {}".format(
                STATISTICAL_WORKBOOK
            )
        )
    monthly = pd.read_excel(
        STATISTICAL_WORKBOOK, sheet_name="Reversal Monthly"
    )
    required = {"reporting_period", "reversal_kpi_status"}
    if not required.issubset(monthly.columns):
        raise ValueError("Phase 3 Reversal Monthly sheet has an unexpected schema")
    review_months = set(
        monthly.loc[
            monthly["reversal_kpi_status"]
            .eq("review_statistical_month_outlier"),
            "reporting_period",
        ].astype(str)
    )
    if not review_months.issubset(set(EXPECTED_PERIODS)):
        raise ValueError("A reversal review period is outside the source coverage")
    if review_months != {"2024-06", "2024-10"}:
        raise ValueError(
            "Existing reversal review months changed: {!r}".format(review_months)
        )
    return monthly, review_months


def make_monthly_national(national):
    """Prepare national product trends without deriving failure rates."""
    result = national.sort_values("reporting_period").copy()
    result["reporting_date"] = pd.to_datetime(result["reporting_date"])
    result["volume_mom_growth_percent"] = np.nan
    result["value_mom_growth_percent"] = np.nan
    for index in range(1, len(result)):
        current = pd.Period(result.iloc[index]["reporting_period"], freq="M")
        previous = pd.Period(result.iloc[index - 1]["reporting_period"], freq="M")
        if current.ordinal - previous.ordinal != 1:
            continue
        previous_volume = float(result.iloc[index - 1]["upi_volume_mn"])
        previous_value = float(result.iloc[index - 1]["upi_value_crore"])
        if previous_volume:
            result.loc[result.index[index], "volume_mom_growth_percent"] = (
                float(result.iloc[index]["upi_volume_mn"]) / previous_volume - 1
            )
        if previous_value:
            result.loc[result.index[index], "value_mom_growth_percent"] = (
                float(result.iloc[index]["upi_value_crore"]) / previous_value - 1
            )
    return result[
        [
            "reporting_period", "reporting_date", "financial_year",
            "financial_quarter", "banks_live_on_upi", "upi_volume_mn",
            "upi_value_crore", "volume_mom_growth_percent",
            "value_mom_growth_percent", "source_filename", "source_row_number",
        ]
    ]


def make_monthly_reliability(frames, eligible):
    """Calculate separate role rates, denominators, and eligible coverage."""
    rows = []
    for period in EXPECTED_PERIODS:
        for role in ROLES:
            source_month = frames[role].loc[
                frames[role]["reporting_period"].eq(period)
            ]
            valid_month = eligible[role].loc[
                eligible[role]["reporting_period"].eq(period)
            ]
            source_volume = float(
                source_month["total_volume_mn"].sum(min_count=1)
            )
            eligible_volume = float(
                valid_month["total_volume_mn"].sum(min_count=1)
            )
            row = {
                "reporting_period": period,
                "participant_role": role,
                "source_bank_rows": len(source_month),
                "eligible_bank_rows": len(valid_month),
                "excluded_bank_rows": len(source_month) - len(valid_month),
                "source_volume_mn": source_volume,
                "eligible_volume_mn": eligible_volume,
                "eligible_volume_coverage_percent": (
                    100 * eligible_volume / source_volume
                    if source_volume > 0 else np.nan
                ),
            }
            for metric, estimate in ESTIMATE_COLUMNS.items():
                row["volume_weighted_" + metric] = weighted_rate(
                    valid_month, metric
                )
                row[estimate] = float(valid_month[estimate].sum(min_count=1))
            rows.append(row)
    return pd.DataFrame(rows)


def make_bank_performance(frames, eligible, period):
    """Build current-month bank rows with role-separated 24-month rankings."""
    history_rows = []
    top50_months = {}
    for role in ROLES:
        source = frames[role]
        valid = eligible[role]
        top50_months[role] = (
            source.groupby("bank_name_key")["reporting_period"].nunique().to_dict()
        )
        for (bank_key, bank_name), group in valid.groupby(
            ["bank_name_key", "bank_name_standardized"], sort=True
        ):
            history_rows.append({
                "participant_role": role,
                "bank_name_key": bank_key,
                "bank_name_standardized": bank_name,
                "eligible_months": int(group["reporting_period"].nunique()),
                "weighted_approval_percent": weighted_rate(
                    group, "approved_percent"
                ),
                "weighted_business_declined_percent": weighted_rate(
                    group, "business_declined_percent"
                ),
                "weighted_technical_declined_percent": weighted_rate(
                    group, "technical_declined_percent"
                ),
                "estimated_technical_declines_24m_mn": float(
                    group["estimated_technical_declined_transactions_mn"]
                    .sum(min_count=1)
                ),
            })
    history = pd.DataFrame(history_rows)
    history["ranking_eligible"] = history["eligible_months"].ge(18)
    history["technical_decline_rank"] = pd.NA
    history["estimated_decline_contribution_rank"] = pd.NA
    for role in ROLES:
        candidates = history.loc[
            history["participant_role"].eq(role)
            & history["ranking_eligible"]
        ]
        rounded_rates = candidates["weighted_technical_declined_percent"].map(
            lambda rate: float(
                Decimal(str(rate)).quantize(
                    Decimal("0.0000000001"),
                    rounding=ROUND_HALF_UP,
                )
            )
        )
        history.loc[candidates.index, "technical_decline_rank"] = (
            rounded_rates
            .rank(method="dense", ascending=True).astype("Int64")
        )
        history.loc[candidates.index, "estimated_decline_contribution_rank"] = (
            candidates["estimated_technical_declines_24m_mn"]
            .rank(method="dense", ascending=False).astype("Int64")
        )

    current_estimates = {}
    for role in ROLES:
        current = eligible[role].loc[
            eligible[role]["reporting_period"].eq(period)
        ]
        current_estimates[role] = float(
            current["estimated_technical_declined_transactions_mn"]
            .sum(min_count=1)
        )

    history_by_key = {
        (row["participant_role"], row["bank_name_key"]): row
        for _, row in history.iterrows()
    }
    output = []
    for role in ROLES:
        current = frames[role].loc[frames[role]["reporting_period"].eq(period)]
        valid_keys = set(
            eligible[role].loc[
                eligible[role]["reporting_period"].eq(period), "bank_name_key"
            ]
        )
        for _, row in current.iterrows():
            history_row = history_by_key.get((role, row["bank_name_key"]), {})
            estimate = row.get("estimated_technical_declined_transactions_mn")
            role_estimate = current_estimates[role]
            output.append({
                "participant_role": role,
                "reporting_period": period,
                "bank_name_original": row["bank_name_original"],
                "bank_name_standardized": row["bank_name_standardized"],
                "bank_rank": row["bank_rank"],
                "source_filename": row["source_filename"],
                "source_row_number": row["source_row_number"],
                "primary_kpi_eligible": row["bank_name_key"] in valid_keys,
                "total_volume_mn": row["total_volume_mn"],
                "approved_percent": row["approved_percent"],
                "business_declined_percent": row["business_declined_percent"],
                "technical_declined_percent": row["technical_declined_percent"],
                "estimated_technical_declines_mn": estimate,
                "estimated_technical_share_current_month_percent": (
                    100 * float(estimate) / role_estimate
                    if pd.notna(estimate) and role_estimate > 0 else np.nan
                ),
                "eligible_months_24m": history_row.get("eligible_months"),
                "top50_months_24m": top50_months[role].get(
                    row["bank_name_key"], 0
                ),
                "top50_coverage_percent": (
                    100 * top50_months[role].get(row["bank_name_key"], 0) / 24
                ),
                "weighted_technical_decline_percent_24m":
                    history_row.get("weighted_technical_declined_percent"),
                "technical_decline_rank_18m_min":
                    history_row.get("technical_decline_rank"),
                "estimated_decline_contribution_rank_18m_min":
                    history_row.get("estimated_decline_contribution_rank"),
                "ranking_eligible_18m_min": bool(
                    history_row.get("ranking_eligible", False)
                ),
            })
    return pd.DataFrame(output).sort_values(
        ["participant_role", "estimated_technical_declines_mn"],
        ascending=[True, False], na_position="last",
    ).reset_index(drop=True)


def make_reversal_outputs(remitter, review_months, selected_period):
    """Keep observed-valid and month-review-gated reversal results separate."""
    valid = remitter.loc[
        remitter["debit_reversal_count_mn"].notna()
        & remitter["debit_reversal_count_mn"].ge(0)
        & remitter["debit_reversal_success_percent"].between(
            0, 100, inclusive="both"
        )
        & ~remitter["debit_reversal_count_mn_raw"]
        .astype("string").str.contains("%", regex=False, na=False)
    ].copy()

    monthly_rows = []
    for period in EXPECTED_PERIODS:
        month = valid.loc[valid["reporting_period"].eq(period)]
        gated = month.loc[~month["reporting_period"].isin(review_months)]
        is_review_month = period in review_months
        monthly_rows.append({
            "reporting_period": period,
            "observed_valid_rows": len(month),
            "review_gated_rows": len(gated),
            "observed_reversal_count_mn": float(
                month["debit_reversal_count_mn"].sum()
            ),
            "review_gated_reversal_count_mn": (
                np.nan if is_review_month
                else float(gated["debit_reversal_count_mn"].sum())
            ),
            "observed_valid_success_percent": weighted_rate(
                month, "debit_reversal_success_percent",
                "debit_reversal_count_mn",
            ),
            "review_gated_success_percent": (
                np.nan if is_review_month else weighted_rate(
                    gated, "debit_reversal_success_percent",
                    "debit_reversal_count_mn",
                )
            ),
            "review_status": (
                "Review flag; not confirmed source error"
                if period in review_months else "Included in primary KPI"
            ),
        })

    current = valid.loc[valid["reporting_period"].eq(selected_period)].copy()
    current["review_gated_success_percent"] = current[
        "debit_reversal_success_percent"
    ]
    if selected_period in review_months:
        current["review_gated_success_percent"] = np.nan
    by_bank = current[
        [
            "reporting_period", "bank_name_original", "bank_name_standardized",
            "source_filename", "source_row_number", "debit_reversal_count_mn",
            "debit_reversal_success_percent", "review_gated_success_percent",
        ]
    ].rename(columns={
        "debit_reversal_count_mn": "observed_valid_reversal_count_mn",
        "debit_reversal_success_percent": "observed_valid_success_percent",
    })
    sensitivity = {
        "observed_valid_rows": int(len(valid)),
        "review_gated_rows": int(
            valid.loc[~valid["reporting_period"].isin(review_months)].shape[0]
        ),
        "observed_valid_reversal_count_mn": float(
            valid["debit_reversal_count_mn"].sum()
        ),
        "review_gated_reversal_count_mn": float(
            valid.loc[~valid["reporting_period"].isin(review_months),
                      "debit_reversal_count_mn"].sum()
        ),
        "observed_valid_success_percent": weighted_rate(
            valid, "debit_reversal_success_percent", "debit_reversal_count_mn"
        ),
        "review_gated_success_percent": weighted_rate(
            valid.loc[~valid["reporting_period"].isin(review_months)],
            "debit_reversal_success_percent", "debit_reversal_count_mn",
        ),
        "review_months": ", ".join(sorted(review_months)),
    }
    return pd.DataFrame(monthly_rows), by_bank, sensitivity


def make_quality_report(
    frames, eligible, period, review_months, marker_counts,
    flagged_beneficiary, suppressed_estimates, validation_rows,
):
    """Summarize current-month and full-period coverage and quality exceptions."""
    rows = []

    def add(metric, scope, value, interpretation):
        rows.append({
            "metric": metric,
            "scope": scope,
            "value": value,
            "interpretation": interpretation,
        })

    for role in ROLES:
        source = frames[role]
        valid = eligible[role]
        for scope, selected_source, selected_valid in (
            ("All 24 months", source, valid),
            (
                period,
                source.loc[source["reporting_period"].eq(period)],
                valid.loc[valid["reporting_period"].eq(period)],
            ),
        ):
            source_volume = float(selected_source["total_volume_mn"].sum())
            eligible_volume = float(selected_valid["total_volume_mn"].sum())
            add(
                "Source bank-month rows", role + " / " + scope,
                len(selected_source), "Aggregate published bank observations."
            )
            add(
                "Primary KPI eligible rows", role + " / " + scope,
                len(selected_valid),
                "All three primary rates are within 0-100 and reconcile within 0.02 percentage points.",
            )
            add(
                "Primary KPI excluded rows", role + " / " + scope,
                len(selected_source) - len(selected_valid),
                "Rows remain in the source dataset; affected KPIs are excluded.",
            )
            add(
                "Eligible source-volume coverage percent", role + " / " + scope,
                100 * eligible_volume / source_volume if source_volume else np.nan,
                "Eligible volume divided by the same role's total listed volume.",
            )
            non_reconciled = int(
                selected_source["primary_percentage_sum_status"]
                .ne("within_rounding_tolerance").sum()
            )
            add(
                "Primary percentage reconciliation exceptions",
                role + " / " + scope, non_reconciled,
                "Diagnostic only; does not establish a source error.",
            )

    add(
        "Debit reversal count '-' markers", "All 24 months",
        marker_counts["remitter_reversal_count_dash"],
        "Parsed as missing; original raw marker is retained.",
    )
    add(
        "Debit reversal success 'NaN%' markers", "All 24 months",
        marker_counts["remitter_reversal_success_nan"],
        "Undefined source values; not replaced with zero.",
    )
    add(
        "Beneficiary approval '124.22%' values", "All 24 months",
        marker_counts["beneficiary_124_22_percent"],
        "Preserved as published and excluded by the primary quality screen.",
    )
    add(
        "Percent-marked reversal count values", "All 24 months",
        marker_counts["percent_marked_reversal_count"],
        "Unexpected unit marker; excluded from reversal weighting.",
    )
    add(
        "Beneficiary reconciliation-flagged rows", "All 24 months",
        flagged_beneficiary,
        "The 53 rows include Jan 2025, Nov 2024, and Sep 2024 records.",
    )
    add(
        "Suppressed beneficiary derived estimates", "All 24 months",
        suppressed_estimates,
        "212 estimates are null because source components fail the quality screen.",
    )
    add(
        "Reversal month review flags", "All 24 months",
        ", ".join(sorted(review_months)),
        "Statistical review flags, not confirmed source errors.",
    )
    for validation in validation_rows:
        add(
            "Report parity: " + validation["check"],
            "SQL/Python reference",
            validation["status"],
            validation["details"],
        )
    add(
        "Top 50 coverage limitation", "All 24 months",
        "Top 50 lists only",
        "Absence from a monthly list does not prove that a bank stopped participating.",
    )
    add(
        "National-statistics limitation", "All 24 months",
        "Aggregate product statistics",
        "National volume/value have different scope; do not derive national failure rates.",
    )
    add(
        "Transaction-grain limitation", "All 24 months",
        "Aggregate records",
        "These rows are not individual payments and do not establish technical root causes.",
    )
    return pd.DataFrame(rows)


def find_sheet(path, prefix):
    workbook = pd.ExcelFile(path)
    matches = [
        name for name in workbook.sheet_names
        if name.casefold().startswith(prefix.casefold())
    ]
    if len(matches) != 1:
        raise ValueError(
            "Expected one {!r} worksheet in {}; found {}".format(
                prefix, path.name, matches
            )
        )
    return pd.read_excel(path, sheet_name=matches[0])


def validate_references(
    national, reliability, reversal_monthly, reversal_sensitivity,
):
    """Compare selected output values with existing SQL and Python workbooks."""
    results = []

    def compare(check, expected, actual, source):
        expected_values = np.asarray(expected, dtype=float)
        actual_values = np.asarray(actual, dtype=float)
        if expected_values.shape != actual_values.shape:
            raise ValueError(
                "{} comparison shape mismatch: {} vs {}".format(
                    check, expected_values.shape, actual_values.shape
                )
            )
        differences = np.abs(expected_values - actual_values)
        max_difference = (
            float(np.nanmax(differences)) if differences.size else 0.0
        )
        if not np.allclose(
            expected_values, actual_values, rtol=0, atol=1e-8, equal_nan=True
        ):
            raise ValueError(
                "{} does not match {} (max difference {})".format(
                    check, source, max_difference
                )
            )
        results.append({
            "check": check,
            "status": "PASS",
            "details": "{}; maximum absolute difference {:.17g}".format(
                source, max_difference
            ),
        })

    sql_national = find_sheet(SQL_WORKBOOK, "Q01 ")
    sql_monthly_remitter = find_sheet(SQL_WORKBOOK, "Q02 ")
    sql_monthly_roles = find_sheet(SQL_WORKBOOK, "Q05 ")
    sql_reversal = find_sheet(SQL_WORKBOOK, "Q16 ")
    python_monthly = find_sheet(STATISTICAL_WORKBOOK, "Monthly Role KPIs")
    python_reversal = find_sheet(STATISTICAL_WORKBOOK, "Reversal Monthly")
    python_sensitivity = find_sheet(STATISTICAL_WORKBOOK, "Reversal Sensitivity")
    python_distribution = find_sheet(STATISTICAL_WORKBOOK, "Distribution Stats")

    if len(sql_national) != 24:
        raise ValueError("SQL national query no longer has 24 months")
    merged = national.merge(
        sql_national,
        left_on="reporting_period",
        right_on="month_key",
        suffixes=("_report", "_sql"),
        validate="one_to_one",
    ).sort_values("reporting_period")
    for column in ("upi_volume_mn", "upi_value_crore"):
        compare(
            "National " + column,
            merged[column + "_sql"],
            merged[column + "_report"],
            "SQL Q01",
        )

    sql_role_keys = set(zip(
        sql_monthly_roles["participant_role"],
        sql_monthly_roles["month_key"],
    ))
    report_role_keys = set(zip(
        reliability["participant_role"], reliability["reporting_period"]
    ))
    report_keys_with_eligible_rows = set(
        zip(
            reliability.loc[
                reliability["eligible_bank_rows"].gt(0), "participant_role"
            ],
            reliability.loc[
                reliability["eligible_bank_rows"].gt(0), "reporting_period"
            ],
        )
    )
    if sql_role_keys != report_keys_with_eligible_rows:
        raise ValueError(
            "SQL Q05 month groups do not match report months with eligible rows"
        )
    omitted_role_keys = report_role_keys - sql_role_keys
    results.append({
        "check": "SQL Q05 omitted groups have zero eligible rows",
        "status": "PASS",
        "details": "Omitted groups: {}; each has zero eligible records and no rate result."
        .format(sorted(omitted_role_keys)),
    })
    monthly_by_role = reliability.merge(
        sql_monthly_roles[[
            "participant_role", "month_key", "eligible_bank_rows",
            "eligible_volume_mn", "volume_weighted_business_declined_percent",
            "volume_weighted_technical_declined_percent",
        ]],
        left_on=["participant_role", "reporting_period"],
        right_on=["participant_role", "month_key"],
        suffixes=("_report", "_sql"),
        how="inner",
        validate="one_to_one",
    ).sort_values(["participant_role", "reporting_period"])
    compare(
        "Eligible rows by role/month",
        monthly_by_role["eligible_bank_rows_sql"],
        monthly_by_role["eligible_bank_rows_report"],
        "SQL Q05",
    )
    compare(
        "Eligible volume by role/month",
        monthly_by_role["eligible_volume_mn_sql"],
        monthly_by_role["eligible_volume_mn_report"],
        "SQL Q05",
    )
    for metric in (
        "volume_weighted_business_declined_percent",
        "volume_weighted_technical_declined_percent",
    ):
        compare(
            metric + " by role/month",
            monthly_by_role[metric + "_sql"],
            monthly_by_role[metric + "_report"],
            "SQL Q05",
        )

    remitter = reliability.loc[
        reliability["participant_role"].eq("remitter")
    ].merge(
        sql_monthly_remitter,
        left_on="reporting_period",
        right_on="month_key",
        suffixes=("_report", "_sql"),
        validate="one_to_one",
    ).sort_values("reporting_period")
    for metric in (
        "eligible_bank_rows", "eligible_volume_mn",
        "volume_weighted_approved_percent",
        "volume_weighted_business_declined_percent",
        "volume_weighted_technical_declined_percent",
    ):
        report_metric = (
            metric
            if metric == "volume_weighted_approved_percent"
            else metric + "_report"
        )
        sql_metric = (
            "volume_weighted_approval_percent"
            if metric == "volume_weighted_approved_percent"
            else metric
        )
        sql_column = (
            sql_metric
            if metric == "volume_weighted_approved_percent"
            else sql_metric + "_sql"
        )
        compare(
            "Remitter " + metric + " by month",
            remitter[sql_column],
            remitter[report_metric],
            "SQL Q02",
        )

    for basis, result_key in (
        ("Observed archive values (all valid months)", "observed_valid"),
        ("Review-gated primary KPI", "review_gated"),
    ):
        sql_row = sql_reversal.loc[sql_reversal["result_basis"].eq(basis)]
        if len(sql_row) != 1:
            raise ValueError("SQL Q16 is missing basis {!r}".format(basis))
        sql_row = sql_row.iloc[0]
        compare(
            "Reversal {} count".format(result_key),
            [sql_row["eligible_rows"]],
            [reversal_sensitivity[result_key + "_rows"]],
            "SQL Q16",
        )
        compare(
            "Reversal {} weighted success".format(result_key),
            [sql_row["reversal_count_weighted_success_percent"]],
            [reversal_sensitivity[result_key + "_success_percent"]],
            "SQL Q16",
        )

    py_monthly = python_monthly.sort_values(
        ["participant_role", "reporting_period"]
    )
    report_monthly = reliability.sort_values(
        ["participant_role", "reporting_period"]
    )
    compare(
        "Eligible rows by role/month",
        py_monthly["eligible_rows"],
        report_monthly["eligible_bank_rows"],
        "Python Monthly Role KPIs",
    )
    compare(
        "Eligible volume by role/month",
        py_monthly["eligible_volume_mn"],
        report_monthly["eligible_volume_mn"],
        "Python Monthly Role KPIs",
    )
    for metric in (
        "volume_weighted_approved_percent",
        "volume_weighted_business_declined_percent",
        "volume_weighted_technical_declined_percent",
    ):
        compare(
            metric + " by role/month",
            py_monthly[metric],
            report_monthly[metric],
            "Python Monthly Role KPIs",
        )

    py_rev = python_reversal.sort_values("reporting_period")
    report_rev = reversal_monthly.sort_values("reporting_period")
    for metric in (
        "observed_reversal_count_mn",
        "observed_valid_success_percent",
        "review_gated_reversal_count_mn",
        "review_gated_success_percent",
    ):
        compare(
            "Reversal " + metric + " by month",
            (
                py_rev["observed_reversal_count_mn"]
                if metric == "observed_reversal_count_mn"
                else py_rev["observed_reversal_count_weighted_success_percent"]
                if metric == "observed_valid_success_percent"
                else py_rev["primary_kpi_reversal_count_mn"]
                if metric == "review_gated_reversal_count_mn"
                else py_rev["reversal_count_weighted_success_percent"]
            ),
            report_rev[metric],
            "Python Reversal Monthly",
        )

    py_sens = python_sensitivity.iloc[0]
    compare(
        "Reversal observed weighted success",
        [py_sens["observed_weighted_success_all_months_percent"]],
        [reversal_sensitivity["observed_valid_success_percent"]],
        "Python Reversal Sensitivity",
    )
    compare(
        "Reversal review-gated weighted success",
        [py_sens["primary_kpi_weighted_success_percent"]],
        [reversal_sensitivity["review_gated_success_percent"]],
        "Python Reversal Sensitivity",
    )

    for role in ROLES:
        role_rates = eligible_role_rows(
            pd.read_csv(DATA_DIR / (role + "_cleaned.csv"))
        )
        role_stats = python_distribution.loc[
            python_distribution["participant_role"].eq(role)
        ]
        for metric in PERCENTAGE_COLUMNS:
            stat_row = role_stats.loc[role_stats["metric"].eq(metric)]
            expected_rate = weighted_rate(role_rates, metric)
            compare(
                "{} historical weighted {}".format(role, metric),
                [stat_row.iloc[0]["volume_weighted_mean_percentage_points"]],
                [expected_rate],
                "Python Distribution Stats",
            )
    return results


def make_executive_summary(
    period, national, reliability, reversal_sensitivity, review_months,
):
    """Summarize the selected month using role-specific denominators."""
    current_national = national.loc[
        national["reporting_period"].eq(period)
    ].iloc[0]
    month_value = pd.Period(period, freq="M")
    previous_period = str(month_value - 1)
    prior_national = national.loc[
        national["reporting_period"].eq(previous_period)
    ]
    rows = []

    def add(metric, value, unit, interpretation):
        rows.append({
            "reporting_period": period,
            "metric": metric,
            "value": value,
            "unit": unit,
            "interpretation": interpretation,
        })

    add(
        "National UPI volume",
        current_national["upi_volume_mn"],
        "million transactions",
        "National product statistic; not a bank-role denominator.",
    )
    add(
        "National UPI transaction value",
        current_national["upi_value_crore"],
        "crore rupees",
        "National product statistic; no national failure rate is inferred.",
    )
    if len(prior_national) == 1:
        prior = prior_national.iloc[0]
        add(
            "National volume month-over-month growth",
            float(current_national["upi_volume_mn"])
            / float(prior["upi_volume_mn"]) - 1,
            "percent change",
            "Compared with the previous consecutive available month.",
        )
        add(
            "National value month-over-month growth",
            float(current_national["upi_value_crore"])
            / float(prior["upi_value_crore"]) - 1,
            "percent change",
            "Compared with the previous consecutive available month.",
        )
    else:
        add(
            "National month-over-month comparison",
            np.nan, "not available",
            "No previous consecutive available reporting month.",
        )

    for role in ROLES:
        row = reliability.loc[
            reliability["participant_role"].eq(role)
            & reliability["reporting_period"].eq(period)
        ].iloc[0]
        for metric in PERCENTAGE_COLUMNS:
            add(
                "{} volume-weighted {}".format(role.title(), metric),
                row["volume_weighted_" + metric],
                "percent",
                "Weighted by eligible volume for the same participant role.",
            )
        add(
            "{} eligible-volume coverage".format(role.title()),
            row["eligible_volume_coverage_percent"],
            "percent",
            "Eligible listed volume divided by total listed volume for this role.",
        )

    add(
        "Observed-valid reversal success (April 2024–March 2026)",
        reversal_sensitivity["observed_valid_success_percent"],
        "percent",
        "Count-weighted across all valid reporting months; invalid and missing values are excluded.",
    )
    add(
        "Review-gated reversal success (April 2024–March 2026)",
        reversal_sensitivity["review_gated_success_percent"],
        "percent",
        "Count-weighted; excludes June and October 2024 statistical review months.",
    )
    add(
        "Reversal KPI difference (gated minus observed)",
        reversal_sensitivity["review_gated_success_percent"]
        - reversal_sensitivity["observed_valid_success_percent"],
        "percentage points",
        "Sensitivity difference; review flags are not confirmed source errors.",
    )
    add(
        "Review-flagged reversal months",
        ", ".join(sorted(review_months)),
        "reporting periods",
        "Historical statistical review labels reused from the validated Phase 3 workbook.",
    )
    add(
        "Data coverage",
        "April 2024–March 2026",
        "24 months",
        "Current source ends in March 2026; this workflow does not acquire future data.",
    )
    return pd.DataFrame(rows)


def make_business_observations(
    period, national, reliability, bank_performance, reversal_sensitivity,
):
    """Produce concise observations from calculated values, not causal claims."""
    rows = []
    current = national.loc[national["reporting_period"].eq(period)].iloc[0]
    previous_period = str(pd.Period(period, freq="M") - 1)
    previous = national.loc[national["reporting_period"].eq(previous_period)]

    def add(topic, observation, evidence):
        rows.append({
            "topic": topic,
            "observation": observation,
            "evidence_or_caveat": evidence,
        })

    if len(previous) == 1:
        prior = previous.iloc[0]
        volume_change = (
            float(current["upi_volume_mn"]) / float(prior["upi_volume_mn"]) - 1
        ) * 100
        value_change = (
            float(current["upi_value_crore"]) / float(prior["upi_value_crore"]) - 1
        ) * 100
        add(
            "National monthly movement",
            "Volume changed {:+.2f}% and transaction value changed {:+.2f}% versus {}."
            .format(volume_change, value_change, previous_period),
            "National product statistics; not a failure rate.",
        )

    for role in ROLES:
        current_role = reliability.loc[
            reliability["participant_role"].eq(role)
            & reliability["reporting_period"].eq(period)
        ].iloc[0]
        prior_role = reliability.loc[
            reliability["participant_role"].eq(role)
            & reliability["reporting_period"].eq(previous_period)
        ]
        if len(prior_role) == 1:
            prior_row = prior_role.iloc[0]
            approval_delta = (
                current_role["volume_weighted_approved_percent"]
                - prior_row["volume_weighted_approved_percent"]
            )
            technical_delta = (
                current_role["volume_weighted_technical_declined_percent"]
                - prior_row["volume_weighted_technical_declined_percent"]
            )
            add(
                role.title() + " reliability",
                "Approval changed {:+.2f} pp; technical decline changed {:+.2f} pp."
                .format(approval_delta, technical_delta),
                "Eligible-volume weighted; a percentage-point change, not percent change.",
            )
        add(
            role.title() + " eligible coverage",
            "{:.2f}% of listed volume was eligible.".format(
                current_role["eligible_volume_coverage_percent"]
            ),
            "{} eligible rows of {} source rows.".format(
                int(current_role["eligible_bank_rows"]),
                int(current_role["source_bank_rows"]),
            ),
        )

        leaders = bank_performance.loc[
            bank_performance["participant_role"].eq(role)
            & bank_performance["primary_kpi_eligible"]
        ].nlargest(3, "estimated_technical_declines_mn")
        if not leaders.empty:
            names = "; ".join(
                "{} ({:.2f} million estimated)".format(
                    row["bank_name_standardized"],
                    row["estimated_technical_declines_mn"],
                )
                for _, row in leaders.iterrows()
            )
            add(
                role.title() + " largest estimated technical-decline contributions",
                names,
                "Derived from rounded published volume and percentage values; estimates, not exact counts.",
            )

    add(
        "Debit reversal sensitivity",
        "Across April 2024–March 2026: observed-valid {:.2f}%; "
        "review-gated {:.2f}% (difference {:+.2f} pp)."
        .format(
            reversal_sensitivity["observed_valid_success_percent"],
            reversal_sensitivity["review_gated_success_percent"],
            reversal_sensitivity["review_gated_success_percent"]
            - reversal_sensitivity["observed_valid_success_percent"],
        ),
        "Count-weighted; June and October 2024 are review flags, not confirmed source errors.",
    )
    return pd.DataFrame(rows)


def safe_excel_value(value):
    """Convert pandas and NumPy scalar values to values openpyxl can store."""
    if value is None or value is pd.NA:
        return None
    if isinstance(value, (np.bool_, bool)):
        return bool(value)
    if isinstance(value, (np.integer,)):
        return int(value)
    if isinstance(value, (np.floating, float)):
        return None if not np.isfinite(value) else float(value)
    if isinstance(value, pd.Timestamp):
        return value.to_pydatetime()
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    return value


def write_report(path, tables, period):
    """Write seven formatted worksheets and two simple trend charts."""
    from openpyxl import Workbook

    workbook = Workbook()
    workbook.remove(workbook.active)
    for sheet_name in EXPECTED_SHEETS:
        frame = tables[sheet_name]
        worksheet = workbook.create_sheet(sheet_name)
        worksheet["A1"] = "UPI Monthly Reporting Pack"
        worksheet["A1"].font = Font(
            name="Aptos Display", size=18, bold=True, color="FFFFFF"
        )
        worksheet["A1"].fill = PatternFill("solid", fgColor="17365D")
        worksheet.merge_cells(start_row=1, start_column=1,
                              end_row=1, end_column=max(4, len(frame.columns)))
        worksheet["A2"] = (
            "Reporting month: {} | Generated from validated local CSVs | "
            "Source coverage: April 2024–March 2026".format(period)
        )
        worksheet["A2"].font = Font(
            name="Aptos", size=10, italic=True, color="404040"
        )
        for column_index, column in enumerate(frame.columns, start=1):
            cell = worksheet.cell(row=4, column=column_index, value=str(column))
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E78")
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        for row_index, record in enumerate(
            frame.itertuples(index=False, name=None), start=5
        ):
            for column_index, value in enumerate(record, start=1):
                worksheet.cell(
                    row=row_index, column=column_index,
                    value=safe_excel_value(value),
                )
        worksheet.freeze_panes = "A5"
        worksheet.auto_filter.ref = "A4:{}{}".format(
            worksheet.cell(row=4, column=max(1, len(frame.columns))).column_letter,
            max(4, 4 + len(frame)),
        )
        worksheet.row_dimensions[4].height = 32

        width_overrides = {
            "reporting_period": 16,
            "reporting_date": 20,
            "metric": 40,
            "topic": 34,
            "unit": 24,
            "interpretation": 58,
            "evidence_or_caveat": 58,
            "observation": 58,
            "bank_name_original": 30,
            "bank_name_standardized": 30,
            "source_filename": 42,
        }
        column_widths = {}
        for column_index, column in enumerate(frame.columns, start=1):
            values = [str(column)]
            if len(frame):
                values.extend(
                    str(value) for value in frame[column]
                    if pd.notna(value)
                )
            longest_line = max(
                len(line)
                for value in values
                for line in value.splitlines() or [""]
            )
            width = width_overrides.get(
                column, min(max(longest_line + 2, 12), 42)
            )
            letter = worksheet.cell(
                row=4, column=column_index
            ).column_letter
            worksheet.column_dimensions[letter].width = width
            column_widths[column_index] = width

        for row in worksheet.iter_rows(
            min_row=5, max_row=4 + len(frame), max_col=len(frame.columns)
        ):
            wrapped_lines = 1
            for cell in row:
                cell.alignment = Alignment(
                    vertical="top", wrap_text=True
                )
                column_name = frame.columns[cell.column - 1]
                if sheet_name == "Executive Summary":
                    unit_index = list(frame.columns).index("unit") + 1
                    unit = worksheet.cell(row=cell.row, column=unit_index).value
                else:
                    unit = None

                quality_metric = None
                if sheet_name == "Data Quality" and column_name == "value":
                    quality_metric = frame.iloc[cell.row - 5]["metric"]

                is_integer = (
                    column_name in INTEGER_COLUMNS
                    or pd.api.types.is_integer_dtype(frame[column_name].dtype)
                    or (
                        sheet_name == "Data Quality"
                        and column_name == "value"
                        and quality_metric in QUALITY_COUNT_METRICS
                    )
                )
                if is_integer:
                    cell.number_format = "#,##0"
                elif (
                    column_name in {
                        "volume_mom_growth_percent",
                        "value_mom_growth_percent",
                    }
                    or (sheet_name == "Executive Summary" and unit == "percent change")
                ):
                    cell.number_format = "0.00%"
                elif (
                    column_name.endswith("_percent")
                    or column_name.endswith("_pct")
                    or (
                        sheet_name == "Executive Summary"
                        and unit == "percent"
                    )
                    or (
                        sheet_name == "Data Quality"
                        and column_name == "value"
                        and quality_metric == "Eligible source-volume coverage percent"
                    )
                ):
                    cell.number_format = '0.00"%"'
                elif isinstance(cell.value, (int, float)):
                    cell.number_format = "#,##0.00"

                if cell.value is not None:
                    text = str(cell.value)
                    width = max(column_widths[cell.column] - 2, 1)
                    wrapped_lines = max(
                        wrapped_lines,
                        sum(
                            max(1, (len(line) + width - 1) // width)
                            for line in text.splitlines() or [""]
                        ),
                    )
            worksheet.row_dimensions[row[0].row].height = min(
                max(15, wrapped_lines * 15), 90
            )

    national_sheet = workbook["National Trends"]
    if len(tables["National Trends"]) > 0:
        for metric, title, anchor in (
            ("upi_volume_mn", "National UPI volume (million transactions)", "M4"),
            ("upi_value_crore", "National UPI transaction value (crore)", "M21"),
        ):
            column_index = list(tables["National Trends"].columns).index(metric) + 1
            chart = LineChart()
            chart.title = title
            chart.y_axis.title = metric
            chart.x_axis.title = "Reporting month"
            chart.height = 7
            chart.width = 13
            chart.add_data(
                Reference(
                    national_sheet, min_col=column_index, min_row=4,
                    max_row=4 + len(tables["National Trends"]),
                ),
                titles_from_data=True,
            )
            category_index = list(
                tables["National Trends"].columns
            ).index("reporting_period") + 1
            chart.set_categories(
                Reference(
                    national_sheet, min_col=category_index, min_row=5,
                    max_row=4 + len(tables["National Trends"]),
                )
            )
            chart.legend = None
            national_sheet.add_chart(chart, anchor)

    reliability_sheet = workbook["Transaction Reliability"]
    reliability_columns = list(tables["Transaction Reliability"].columns)
    for role_index, role in enumerate(ROLES):
        title = "Monthly {} technical decline".format(role.title())
        anchor = "S{}".format(4 if role_index == 0 else 20)
        metric = "volume_weighted_technical_declined_percent"
        column_index = reliability_columns.index(metric) + 1
        first_data_row = 5 + role_index * len(EXPECTED_PERIODS)
        last_data_row = first_data_row + len(EXPECTED_PERIODS) - 1
        chart = LineChart()
        chart.title = title
        chart.y_axis.title = "Percentage points"
        chart.x_axis.title = "Reporting month"
        chart.height = 7
        chart.width = 13
        chart.add_data(
            Reference(
                reliability_sheet, min_col=column_index,
                min_row=first_data_row, max_row=last_data_row,
            ),
            titles_from_data=False,
        )
        chart.series[0].tx = SeriesLabel(v=role.title())
        period_column = reliability_columns.index("reporting_period") + 1
        chart.set_categories(
            Reference(
                reliability_sheet, min_col=period_column,
                min_row=first_data_row, max_row=last_data_row,
            )
        )
        reliability_sheet.add_chart(chart, anchor)

    quality_sheet = workbook["Data Quality"]
    quality_frame = tables["Data Quality"]
    value_column = list(quality_frame.columns).index("value") + 1
    value_letter = quality_sheet.cell(
        row=4, column=value_column
    ).column_letter
    for row_index, quality_row in quality_frame.iterrows():
        excel_row = 5 + row_index
        metric = quality_row["metric"]
        cell_range = "{}{}".format(value_letter, excel_row)
        if metric == "Eligible source-volume coverage percent":
            quality_sheet.conditional_formatting.add(
                cell_range,
                ColorScaleRule(
                    start_type="num", start_value=0, start_color="F8696B",
                    mid_type="num", mid_value=90, mid_color="FFEB84",
                    end_type="num", end_value=100, end_color="63BE7B",
                ),
            )
        elif metric in {
            "Primary KPI excluded rows",
            "Primary percentage reconciliation exceptions",
        }:
            quality_sheet.conditional_formatting.add(
                cell_range,
                CellIsRule(
                    operator="equal", formula=["0"],
                    fill=PatternFill("solid", fgColor="E2F0D9"),
                ),
            )
            quality_sheet.conditional_formatting.add(
                cell_range,
                CellIsRule(
                    operator="greaterThan", formula=["0"],
                    fill=PatternFill("solid", fgColor="FFF2CC"),
                ),
            )

    workbook.properties.title = "UPI Monthly Reporting Pack {}".format(period)
    workbook.properties.subject = (
        "Validated aggregate UPI reliability reporting; estimates are identified."
    )
    workbook.properties.creator = "UPI Payment Analytics Project"
    workbook.save(path)


def validate_workbook(path, tables):
    """Verify generated sheet names, row counts, headers, and key values."""
    workbook = load_workbook(path, read_only=False, data_only=True)
    if workbook.sheetnames != EXPECTED_SHEETS:
        raise ValueError("Generated workbook has unexpected worksheets")
    if workbook["Executive Summary"]["A1"].value != "UPI Monthly Reporting Pack":
        raise ValueError("Generated workbook title marker is missing")
    workbook.close()
    for sheet_name, expected in tables.items():
        actual = pd.read_excel(path, sheet_name=sheet_name, header=3)
        if list(actual.columns) != list(expected.columns):
            raise ValueError(
                "{} worksheet columns differ from the extracted table".format(
                    sheet_name
                )
            )
        if len(actual) != len(expected):
            raise ValueError(
                "{} worksheet has {} rows; expected {}".format(
                    sheet_name, len(actual), len(expected)
                )
            )
        for column in expected.columns:
            for row_number, (expected_value, actual_value) in enumerate(
                zip(expected[column], actual[column]), start=5
            ):
                expected_missing = bool(pd.isna(expected_value))
                actual_missing = bool(pd.isna(actual_value))
                if expected_missing and actual_missing:
                    continue
                if expected_missing != actual_missing:
                    raise ValueError(
                        "{} worksheet null mismatch in {} row {}".format(
                            sheet_name, column, row_number
                        )
                    )
                if isinstance(expected_value, (bool, np.bool_)):
                    equal = bool(expected_value) == bool(actual_value)
                elif isinstance(expected_value, (int, float, np.integer, np.floating)):
                    equal = np.isclose(
                        float(expected_value), float(actual_value),
                        rtol=0, atol=1e-9,
                    )
                elif isinstance(expected_value, (pd.Timestamp, np.datetime64)):
                    equal = pd.Timestamp(expected_value) == pd.Timestamp(actual_value)
                else:
                    equal = str(expected_value) == str(actual_value)
                if not equal:
                    raise ValueError(
                        "{} worksheet value mismatch in {} row {}".format(
                            sheet_name, column, row_number
                        )
                    )


def report_path(period):
    """Return a deterministic filename without overwriting an unrelated file."""
    path = REPORT_DIR / "upi_monthly_report_{}.xlsx".format(period)
    if path.exists():
        workbook = load_workbook(path, read_only=True, data_only=True)
        owned = (
            workbook.sheetnames == EXPECTED_SHEETS
            and workbook["Executive Summary"]["A1"].value
            == "UPI Monthly Reporting Pack"
        )
        workbook.close()
        if not owned:
            raise FileExistsError(
                "Refusing to overwrite an unrecognized file: {}".format(path)
            )
    return path


def generate_report(period=None):
    """Validate sources, calculate report tables, and write one monthly workbook."""
    raw_count = verify_raw_manifest()
    frames, markers, flagged_beneficiary, suppressed_estimates = read_inputs()
    if period is None:
        period = frames["national"]["reporting_period"].max()
    if not re.fullmatch(r"\d{4}-\d{2}", period):
        raise ValueError("Report month must use YYYY-MM format")
    if period not in EXPECTED_PERIODS:
        raise ValueError("Requested month is outside the validated data coverage")
    for name, frame in frames.items():
        if period not in set(frame["reporting_period"]):
            raise ValueError("{} has no records for {}".format(name, period))

    review_workbook, review_months = read_review_months()
    eligible = {
        role: eligible_role_rows(frames[role]) for role in ROLES
    }
    national = make_monthly_national(frames["national"])
    reliability = make_monthly_reliability(frames, eligible)
    bank_performance = make_bank_performance(frames, eligible, period)
    reversal_monthly, reversal_banks, reversal_sensitivity = (
        make_reversal_outputs(frames["remitter"], review_months, period)
    )
    validations = validate_references(
        national, reliability, reversal_monthly, reversal_sensitivity
    )
    executive = make_executive_summary(
        period, national, reliability, reversal_sensitivity, review_months
    )
    observations = make_business_observations(
        period, national, reliability, bank_performance, reversal_sensitivity
    )
    quality = make_quality_report(
        frames, eligible, period, review_months, markers,
        flagged_beneficiary, suppressed_estimates, validations,
    )

    reversal_display = reversal_monthly.copy()
    reversal_display["review_gated_status"] = reversal_display[
        "reporting_period"
    ].isin(review_months).map({
        True: "Excluded from review-gated KPI",
        False: "Included in review-gated KPI",
    })
    tables = {
        "Executive Summary": executive,
        "National Trends": national,
        "Transaction Reliability": reliability.sort_values(
            ["participant_role", "reporting_period"]
        ).reset_index(drop=True),
        "Bank Performance": bank_performance,
        "Debit Reversals": pd.concat(
            [
                reversal_display.assign(record_type="Monthly"),
                reversal_banks.assign(record_type="Selected-month bank"),
            ],
            ignore_index=True, sort=False,
        ),
        "Data Quality": quality,
        "Business Observations": observations,
    }

    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    final_path = report_path(period)
    temporary_path = final_path.with_name(final_path.stem + ".tmp.xlsx")
    try:
        write_report(temporary_path, tables, period)
        validate_workbook(temporary_path, tables)
        os.replace(temporary_path, final_path)
    finally:
        if temporary_path.exists():
            temporary_path.unlink()

    national_row = national.loc[national["reporting_period"].eq(period)].iloc[0]
    latest_rates = reliability.loc[
        reliability["reporting_period"].eq(period)
    ].set_index("participant_role")
    return {
        "output_path": final_path,
        "period": period,
        "raw_hashes_verified": raw_count,
        "shapes": {name: frame.shape for name, frame in frames.items()},
        "national_volume_mn": float(national_row["upi_volume_mn"]),
        "national_value_crore": float(national_row["upi_value_crore"]),
        "latest_role_rates": latest_rates,
        "reversal_sensitivity": reversal_sensitivity,
        "review_months": sorted(review_months),
        "validation_count": len(validations),
        "validation_pass_count": sum(
            row["status"] == "PASS" for row in validations
        ),
        "sheets": EXPECTED_SHEETS,
        "workbook_row_counts": {
            name: len(frame) for name, frame in tables.items()
        },
    }


def parse_args():
    parser = argparse.ArgumentParser(
        description=(
            "Generate a monthly Excel report from validated local CSVs. "
            "No data acquisition or database writes are performed."
        )
    )
    parser.add_argument(
        "--month",
        help="Reporting month in YYYY-MM format; default is latest available.",
    )
    parser.add_argument(
        "--source",
        choices=("csv",),
        default="csv",
        help="Validated existing-data source; MySQL is not queried by this script.",
    )
    return parser.parse_args()


def main():
    args = parse_args()
    result = generate_report(args.month)
    print("Source mode: validated cleaned CSV fallback (read-only)")
    print("Reporting month: {}".format(result["period"]))
    print("Input shapes: {}".format(result["shapes"]))
    print("Raw source hashes verified: {}".format(
        result["raw_hashes_verified"]
    ))
    print(
        "National UPI: {:.2f} million transactions; {:.2f} crore rupees".format(
            result["national_volume_mn"], result["national_value_crore"]
        )
    )
    for role, row in result["latest_role_rates"].iterrows():
        print(
            "{}: approval {:.4f}%, business decline {:.4f}%, "
            "technical decline {:.4f}%, eligible volume coverage {:.2f}%"
            .format(
                role,
                row["volume_weighted_approved_percent"],
                row["volume_weighted_business_declined_percent"],
                row["volume_weighted_technical_declined_percent"],
                row["eligible_volume_coverage_percent"],
            )
        )
    reversal = result["reversal_sensitivity"]
    print(
        "Reversals: observed-valid {:.4f}% ({} rows); review-gated "
        "{:.4f}% ({} rows); review months {}".format(
            reversal["observed_valid_success_percent"],
            reversal["observed_valid_rows"],
            reversal["review_gated_success_percent"],
            reversal["review_gated_rows"],
            ", ".join(result["review_months"]),
        )
    )
    print(
        "SQL/Python parity checks: {}/{} PASS".format(
            result["validation_pass_count"], result["validation_count"]
        )
    )
    print("Workbook checks: {} sheets; rows {}".format(
        len(result["sheets"]), result["workbook_row_counts"]
    ))
    print("Report: {}".format(result["output_path"]))


if __name__ == "__main__":
    main()
