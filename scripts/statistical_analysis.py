"""Analyze validated aggregate UPI data without changing source or Phase 2 files."""

import argparse
import csv
import hashlib
import math
import xml.sax.saxutils as xml_escape
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import ColorScaleRule
from openpyxl.styles import Font, PatternFill


ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data" / "processed"
RESULT_PATH = ROOT / "data" / "interim" / "upi_phase3_statistical_analysis.xlsx"
CHART_DIR = DATA_DIR / "statistical_charts"
MANIFEST_PATH = ROOT / "docs" / "source_manifest.csv"
REPORTING_PERIODS = [
    "{:04d}-{:02d}".format(year, month)
    for year in range(2024, 2027)
    for month in range(1, 13)
    if (year, month) >= (2024, 4) and (year, month) <= (2026, 3)
]
MINIMUM_BANK_MONTHS = 18
PERCENTAGE_COLUMNS = (
    "approved_percent",
    "business_declined_percent",
    "technical_declined_percent",
)
ROLE_FILES = {
    "remitter": "remitter_cleaned.csv",
    "beneficiary": "beneficiary_cleaned.csv",
}
EXPECTED_CHART_FILES = {
    "beneficiary_monthly_weighted_rates.svg",
    "beneficiary_technical_decline_pareto.svg",
    "national_upi_value.svg",
    "national_upi_volume.svg",
    "remitter_monthly_weighted_rates.svg",
    "remitter_reversal_success.svg",
    "remitter_technical_decline_pareto.svg",
}
PREVIOUS_WORKBOOK_SHEETS = [
    "Read Me",
    "National Trends",
    "Monthly Role KPIs",
    "Quarterly KPIs",
    "Rolling 3 Months",
    "Distribution Stats",
    "Bank Variability",
    "Reversal Monthly",
    "Reversal by Bank",
    "Correlations",
    "IQR Summary",
    "IQR Outliers",
    "Tech Pareto Remitter",
    "Tech Pareto Benef",
    "Sensitivity",
    "Quality Coverage",
]


def validate_existing_generated_outputs():
    """Allow replacement only when existing outputs match this script's layout."""
    if RESULT_PATH.exists():
        workbook = load_workbook(RESULT_PATH, read_only=True, data_only=False)
        current_sheets = workbook.sheetnames
        workbook.close()
        if current_sheets not in (
            PREVIOUS_WORKBOOK_SHEETS,
            PREVIOUS_WORKBOOK_SHEETS[:9]
            + ["Reversal Sensitivity"]
            + PREVIOUS_WORKBOOK_SHEETS[9:],
        ):
            raise ValueError(
                "Existing workbook does not match a known generated layout; "
                "refusing to replace it."
            )
    if CHART_DIR.exists():
        if not CHART_DIR.is_dir():
            raise ValueError("Chart output path exists and is not a directory.")
        current_files = {
            path.name for path in CHART_DIR.iterdir() if path.is_file()
        }
        has_directories = any(path.is_dir() for path in CHART_DIR.iterdir())
        if current_files != EXPECTED_CHART_FILES or has_directories:
            raise ValueError(
                "Existing chart folder contains unexpected content; "
                "refusing to replace it."
            )


def clear_generated_chart_dir(directory):
    """Remove only SVG files from a known generated chart directory."""
    if not directory.exists():
        return
    for path in directory.iterdir():
        if not path.is_file() or path.suffix.lower() != ".svg":
            raise ValueError(
                "Unexpected content in generated chart folder: {}".format(path)
            )
        path.unlink()
    directory.rmdir()


def verify_raw_manifest():
    """Confirm source files still match Phase 1 SHA-256 values."""
    with MANIFEST_PATH.open(
        "r", newline="", encoding="utf-8-sig"
    ) as manifest_file:
        rows = list(csv.DictReader(manifest_file))

    checked = 0
    for row in rows:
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
            raise FileNotFoundError("Manifest source is missing: {}".format(filename))
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        if digest != row["SHA-256 hash"]:
            raise ValueError("Raw source hash changed: {}".format(filename))
        checked += 1
    if checked != 50:
        raise ValueError("Checked {} raw files; expected 50".format(checked))
    return checked


def read_and_validate_inputs():
    """Read the three cleaned CSVs and verify their actual schema and coverage."""
    frames = {
        role: pd.read_csv(DATA_DIR / filename)
        for role, filename in ROLE_FILES.items()
    }
    frames["national"] = pd.read_csv(DATA_DIR / "national_cleaned.csv")

    expected_counts = {"remitter": 1200, "beneficiary": 1200, "national": 24}
    for name, expected_count in expected_counts.items():
        frame = frames[name]
        if len(frame) != expected_count:
            raise ValueError(
                "{} has {} rows, expected {}".format(
                    name, len(frame), expected_count
                )
            )
        if frame["reporting_period"].nunique() != 24:
            raise ValueError("{} does not have 24 unique months".format(name))
        if sorted(frame["reporting_period"].unique()) != REPORTING_PERIODS:
            raise ValueError("{} month coverage is incomplete".format(name))
        if frame.duplicated().any():
            raise ValueError("{} contains duplicate complete rows".format(name))
        if frame["source_filename"].isna().any():
            raise ValueError("{} has missing source filenames".format(name))

    for role in ROLE_FILES:
        frame = frames[role]
        if frame["primary_percentage_sum_status"].isna().any():
            raise ValueError("{} quality status is missing".format(role))
        if frame.duplicated(["reporting_period", "bank_name_original"]).any():
            raise ValueError("{} has duplicate source bank/month rows".format(role))
        for column in ("total_volume_mn",) + PERCENTAGE_COLUMNS:
            if column not in frame.columns:
                raise ValueError("{} lacks required column {}".format(role, column))

    expected_markers = (
        ("remitter", "debit_reversal_count_mn_raw", "-", 19),
        ("remitter", "debit_reversal_success_percent_raw", "NaN%", 3),
        ("beneficiary", "approved_percent_raw", "124.22%", 1),
    )
    for role, column, marker, expected in expected_markers:
        actual = int((frames[role][column] == marker).sum())
        if actual != expected:
            raise ValueError(
                "{} {} marker count is {}, expected {}".format(
                    role, column, actual, expected
                )
            )

    return frames


def eligible_role_rows(frame):
    """Return rows whose primary rates pass the published-data quality screen."""
    valid = (
        frame["primary_percentage_sum_status"]
        .eq("within_rounding_tolerance")
        & frame["total_volume_mn"].notna()
        & frame["total_volume_mn"].ge(0)
    )
    for column in PERCENTAGE_COLUMNS:
        valid &= frame[column].between(0, 100, inclusive="both")
    return frame.loc[valid].copy()


def weighted_mean(values, weights):
    """Calculate a weight-matched mean, returning null for no positive weight."""
    values = pd.to_numeric(values, errors="coerce")
    weights = pd.to_numeric(weights, errors="coerce")
    usable = values.notna() & weights.notna() & weights.ge(0)
    values = values.loc[usable]
    weights = weights.loc[usable]
    denominator = float(weights.sum())
    if not len(values) or denominator <= 0:
        return np.nan
    return float(np.average(values.to_numpy(dtype=float), weights=weights.to_numpy(dtype=float)))


def weighted_rate(frame, metric):
    """Weight a source percentage by the matching eligible volume."""
    return weighted_mean(frame[metric], frame["total_volume_mn"])


def monthly_role_kpis(frames, eligible):
    """Calculate separate monthly role rates and expose record/volume coverage."""
    rows = []
    for role in ROLE_FILES:
        source = frames[role]
        valid = eligible[role]
        for period in REPORTING_PERIODS:
            all_month = source.loc[source["reporting_period"] == period]
            month = valid.loc[valid["reporting_period"] == period]
            source_volume = float(all_month["total_volume_mn"].sum(min_count=1))
            eligible_volume = float(month["total_volume_mn"].sum(min_count=1))
            row = {
                "participant_role": role,
                "reporting_period": period,
                "source_rows": len(all_month),
                "eligible_rows": len(month),
                "excluded_rows": len(all_month) - len(month),
                "eligible_row_coverage_percent":
                    100 * len(month) / len(all_month) if len(all_month) else np.nan,
                "source_volume_mn": source_volume,
                "eligible_volume_mn": eligible_volume,
                "eligible_volume_coverage_percent":
                    100 * eligible_volume / source_volume
                    if source_volume > 0 else np.nan,
            }
            for metric in PERCENTAGE_COLUMNS:
                row["volume_weighted_" + metric] = weighted_rate(month, metric)
                estimate_metric = {
                    "approved_percent": "estimated_approved_transactions_mn",
                    "business_declined_percent":
                        "estimated_business_declined_transactions_mn",
                    "technical_declined_percent":
                        "estimated_technical_declined_transactions_mn",
                }[metric]
                row[estimate_metric] = float(
                    month[estimate_metric].sum(min_count=1)
                )
            rows.append(row)
    return pd.DataFrame(rows)


def national_trends(national):
    """Keep national volume/value trends separate from bank failure metrics."""
    columns = [
        "reporting_period",
        "reporting_date",
        "financial_year",
        "financial_quarter",
        "banks_live_on_upi",
        "upi_volume_mn",
        "upi_value_crore",
        "source_filename",
        "source_row_number",
    ]
    return national[columns].sort_values("reporting_period").reset_index(drop=True)


def quarterly_kpis(eligible):
    """Compute volume-weighted quarter rates without pooling participant roles."""
    rows = []
    for role, frame in eligible.items():
        for (financial_year, financial_quarter), group in frame.groupby(
            ["financial_year", "financial_quarter"], sort=True
        ):
            row = {
                "participant_role": role,
                "financial_year": financial_year,
                "financial_quarter": financial_quarter,
                "source_months_with_eligible_rows":
                    group["reporting_period"].nunique(),
                "eligible_bank_month_rows": len(group),
                "eligible_volume_mn": float(group["total_volume_mn"].sum()),
            }
            for metric in PERCENTAGE_COLUMNS:
                row["volume_weighted_" + metric] = weighted_rate(group, metric)
                estimate_column = {
                    "approved_percent": "estimated_approved_transactions_mn",
                    "business_declined_percent":
                        "estimated_business_declined_transactions_mn",
                    "technical_declined_percent":
                        "estimated_technical_declined_transactions_mn",
                }[metric]
                row[estimate_column] = float(group[estimate_column].sum())
            rows.append(row)
    return pd.DataFrame(rows)


def rolling_three_month_kpis(monthly):
    """Compute trailing 3-month volume-weighted rates within each role."""
    rows = []
    for role in ROLE_FILES:
        role_months = (
            monthly.loc[monthly["participant_role"] == role]
            .sort_values("reporting_period")
            .reset_index(drop=True)
        )
        for index, row in role_months.iterrows():
            start = max(0, index - 2)
            window = role_months.iloc[start:index + 1]
            denominator = float(window["eligible_volume_mn"].sum())
            result = {
                "participant_role": role,
                "reporting_period": row["reporting_period"],
                "window_start": window.iloc[0]["reporting_period"],
                "months_in_window": len(window),
                "eligible_volume_mn_3m": denominator,
            }
            for metric in PERCENTAGE_COLUMNS:
                numerator = float(
                    (window["eligible_volume_mn"]
                     * window["volume_weighted_" + metric]).sum(min_count=1)
                )
                result["rolling_3m_" + metric] = (
                    numerator / denominator if denominator > 0 else np.nan
                )
            rows.append(result)
    return pd.DataFrame(rows)


def distribution_statistics(eligible, frames):
    """Describe valid bank-month rate distributions and weighted role means."""
    rows = []
    for role, frame in eligible.items():
        source_volume = float(frames[role]["total_volume_mn"].sum())
        eligible_volume = float(frame["total_volume_mn"].sum())
        for metric in PERCENTAGE_COLUMNS:
            values = frame[metric].dropna()
            rows.append({
                "participant_role": role,
                "metric": metric,
                "eligible_bank_month_rows": len(values),
                "eligible_row_coverage_percent":
                    100 * len(values) / len(frames[role]),
                "mean_percentage_points": float(values.mean()),
                "median_percentage_points": float(values.median()),
                "volume_weighted_mean_percentage_points":
                    weighted_rate(frame, metric),
                "sample_stddev_percentage_points":
                    float(values.std(ddof=1)) if len(values) > 1 else np.nan,
                "q1_percentage_points": float(values.quantile(0.25)),
                "q3_percentage_points": float(values.quantile(0.75)),
                "iqr_percentage_points":
                    float(values.quantile(0.75) - values.quantile(0.25)),
                "minimum_percentage_points": float(values.min()),
                "maximum_percentage_points": float(values.max()),
                "eligible_volume_mn": eligible_volume,
                "eligible_volume_coverage_percent":
                    100 * eligible_volume / source_volume
                    if source_volume > 0 else np.nan,
            })
    return pd.DataFrame(rows)


def bank_variability(eligible):
    """Summarize bank-level valid monthly rates and mark adequate coverage."""
    rows = []
    for role, frame in eligible.items():
        for bank_key, group in frame.groupby("bank_name_key", sort=True):
            rates = group["technical_declined_percent"].dropna()
            approvals = group["approved_percent"].dropna()
            rows.append({
                "participant_role": role,
                "bank_name_key": bank_key,
                "bank_name_standardized": group["bank_name_standardized"].iloc[0],
                "eligible_months": group["reporting_period"].nunique(),
                "eligible_volume_mn": float(group["total_volume_mn"].sum()),
                "weighted_approval_percent":
                    weighted_rate(group, "approved_percent"),
                "weighted_business_declined_percent":
                    weighted_rate(group, "business_declined_percent"),
                "weighted_technical_declined_percent":
                    weighted_rate(group, "technical_declined_percent"),
                "technical_monthly_mean_percentage_points":
                    float(rates.mean()),
                "technical_monthly_stddev_percentage_points":
                    float(rates.std(ddof=0)) if len(rates) else np.nan,
                "technical_monthly_iqr_percentage_points":
                    float(rates.quantile(0.75) - rates.quantile(0.25)),
                "approval_monthly_stddev_percentage_points":
                    float(approvals.std(ddof=1))
                    if len(approvals) > 1 else np.nan,
                "minimum_coverage_for_ranking":
                    group["reporting_period"].nunique() >= MINIMUM_BANK_MONTHS,
            })
    result = pd.DataFrame(rows)
    result["approval_rank_within_role"] = pd.NA
    for role, indexes in result.groupby("participant_role").groups.items():
        candidates = result.loc[indexes].loc[
            result.loc[indexes, "minimum_coverage_for_ranking"]
        ]
        ranks = candidates["weighted_approval_percent"].rank(
            method="dense", ascending=False
        ).astype("Int64")
        result.loc[ranks.index, "approval_rank_within_role"] = ranks
    return result.sort_values(
        ["participant_role", "approval_rank_within_role", "bank_name_standardized"],
        na_position="last",
    ).reset_index(drop=True)


def reversal_statistics(remitter):
    """Weight reversal success by count and gate month-level IQR anomalies."""
    count_has_percent = (
        remitter["debit_reversal_count_mn_raw"]
        .astype("string")
        .str.contains("%", regex=False, na=False)
    )
    valid = remitter.loc[
        remitter["debit_reversal_count_mn"].notna()
        & remitter["debit_reversal_count_mn"].ge(0)
        & remitter["debit_reversal_success_percent"].between(
            0, 100, inclusive="both"
        )
        & ~count_has_percent
    ].copy()
    observed_monthly_rates = {}
    for period in REPORTING_PERIODS:
        group = valid.loc[valid["reporting_period"] == period]
        observed_monthly_rates[period] = weighted_mean(
                group["debit_reversal_success_percent"],
                group["debit_reversal_count_mn"],
            )

    finite_rates = pd.Series(
        [rate for rate in observed_monthly_rates.values() if pd.notna(rate)],
        dtype="float64",
    )
    q1 = float(finite_rates.quantile(0.25))
    q3 = float(finite_rates.quantile(0.75))
    iqr = q3 - q1
    lower_fence = q1 - 1.5 * iqr
    upper_fence = q3 + 1.5 * iqr
    review_periods = {
        period
        for period, rate in observed_monthly_rates.items()
        if pd.notna(rate) and (rate < lower_fence or rate > upper_fence)
    }

    monthly_rows = []
    for period in REPORTING_PERIODS:
        group = valid.loc[valid["reporting_period"] == period]
        observed_count = float(group["debit_reversal_count_mn"].sum())
        observed_rate = observed_monthly_rates[period]
        flagged = period in review_periods
        monthly_rows.append({
            "reporting_period": period,
            "source_valid_rows": len(group),
            "primary_kpi_eligible_rows": 0 if flagged else len(group),
            "observed_reversal_count_mn": observed_count,
            "primary_kpi_reversal_count_mn":
                np.nan if flagged else observed_count,
            "observed_reversal_count_weighted_success_percent": observed_rate,
            "reversal_count_weighted_success_percent":
                np.nan if flagged else observed_rate,
            "monthly_iqr_lower_fence_percent": lower_fence,
            "monthly_iqr_upper_fence_percent": upper_fence,
            "reversal_kpi_status":
                "review_statistical_month_outlier" if flagged else "eligible",
        })

    kpi_valid = valid.loc[
        ~valid["reporting_period"].isin(review_periods)
    ].copy()
    bank_rows = []
    for bank_key, group in kpi_valid.groupby("bank_name_key", sort=True):
        bank_rows.append({
            "bank_name_key": bank_key,
            "bank_name_standardized": group["bank_name_standardized"].iloc[0],
            "eligible_reversal_months": group["reporting_period"].nunique(),
            "eligible_reversal_rows": len(group),
            "eligible_reversal_count_mn":
                float(group["debit_reversal_count_mn"].sum()),
            "reversal_count_weighted_success_percent": weighted_mean(
                group["debit_reversal_success_percent"],
                group["debit_reversal_count_mn"],
            ),
            "minimum_coverage_for_ranking":
                group["reporting_period"].nunique() >= MINIMUM_BANK_MONTHS,
        })
    by_bank = pd.DataFrame(bank_rows)
    if len(by_bank):
        by_bank = by_bank.sort_values(
            ["minimum_coverage_for_ranking",
             "reversal_count_weighted_success_percent"],
            ascending=[False, False],
        ).reset_index(drop=True)
    all_month_rate = weighted_mean(
        valid["debit_reversal_success_percent"],
        valid["debit_reversal_count_mn"],
    )
    primary_rate = weighted_mean(
        kpi_valid["debit_reversal_success_percent"],
        kpi_valid["debit_reversal_count_mn"],
    )
    sensitivity = pd.DataFrame([{
        "source_valid_rows_all_months": len(valid),
        "primary_kpi_rows_after_month_review": len(kpi_valid),
        "valid_rows_in_review_months": len(valid) - len(kpi_valid),
        "source_valid_reversal_count_mn_all_months":
            float(valid["debit_reversal_count_mn"].sum()),
        "primary_kpi_reversal_count_mn":
            float(kpi_valid["debit_reversal_count_mn"].sum()),
        "observed_weighted_success_all_months_percent": all_month_rate,
        "primary_kpi_weighted_success_percent": primary_rate,
        "primary_minus_observed_percentage_points":
            primary_rate - all_month_rate,
        "review_months": ", ".join(sorted(review_periods)),
        "review_method":
            "Month-level Tukey IQR fences (Q1 - 1.5*IQR, Q3 + 1.5*IQR) "
            "on 24 count-weighted monthly rates.",
        "interpretation":
            "Review flags are not proof of source error. Source values remain "
            "unchanged and are shown separately; flagged months are withheld "
            "from primary reversal KPIs pending independent verification.",
    }])
    return (
        pd.DataFrame(monthly_rows),
        by_bank,
        valid,
        kpi_valid,
        review_periods,
        sensitivity,
    )


def correlation_results(eligible):
    """Calculate descriptive Pearson correlations on matched valid bank-months."""
    rows = []
    pairs = (
        ("approved_percent", "technical_declined_percent"),
        ("business_declined_percent", "technical_declined_percent"),
    )
    for role, frame in eligible.items():
        for first, second in pairs:
            matched = frame[[first, second]].dropna()
            correlation = np.nan
            if (
                len(matched) >= 2
                and matched[first].nunique() > 1
                and matched[second].nunique() > 1
            ):
                correlation = float(
                    np.corrcoef(
                        matched[first].to_numpy(dtype=float),
                        matched[second].to_numpy(dtype=float),
                    )[0, 1]
                )
            rows.append({
                "participant_role": role,
                "metric_1": first,
                "metric_2": second,
                "matched_bank_month_rows": len(matched),
                "pearson_correlation": correlation,
                "interpretation_note":
                    "Descriptive aggregate association; not causation. "
                    "Outcome percentages may be compositionally related.",
            })
    return pd.DataFrame(rows)


def iqr_outliers(eligible):
    """Flag valid metric values outside Tukey IQR fences without removing them."""
    summaries = []
    outlier_frames = []
    for role, frame in eligible.items():
        values = frame["technical_declined_percent"].dropna()
        q1 = float(values.quantile(0.25))
        q3 = float(values.quantile(0.75))
        iqr = q3 - q1
        lower = q1 - 1.5 * iqr
        upper = q3 + 1.5 * iqr
        flagged = frame.loc[
            frame["technical_declined_percent"].lt(lower)
            | frame["technical_declined_percent"].gt(upper)
        ].copy()
        summaries.append({
            "participant_role": role,
            "eligible_observations": len(values),
            "q1_percentage_points": q1,
            "q3_percentage_points": q3,
            "iqr_percentage_points": iqr,
            "lower_fence_percentage_points": lower,
            "upper_fence_percentage_points": upper,
            "statistical_outliers": len(flagged),
            "source_quality_status":
                "All candidates passed the source percentage consistency screen.",
        })
        if len(flagged):
            flagged["participant_role"] = role
            flagged["statistical_outlier"] = True
            flagged["source_data_error_status"] = (
                "Not established; a statistical outlier is not proof of source error."
            )
            outlier_frames.append(flagged[[
                "participant_role",
                "reporting_period",
                "bank_name_standardized",
                "source_filename",
                "source_row_number",
                "technical_declined_percent",
                "primary_percentage_sum_status",
                "statistical_outlier",
                "source_data_error_status",
            ]])
    outliers = (
        pd.concat(outlier_frames, ignore_index=True)
        if outlier_frames else pd.DataFrame(columns=[
            "participant_role", "reporting_period", "bank_name_standardized",
            "source_filename", "source_row_number", "technical_declined_percent",
            "primary_percentage_sum_status", "statistical_outlier",
            "source_data_error_status",
        ])
    )
    return pd.DataFrame(summaries), outliers


def technical_pareto(eligible):
    """Rank full-archive estimates for banks meeting the 18-month threshold."""
    result = {}
    for role, frame in eligible.items():
        grouped = frame.groupby(
            ["bank_name_key", "bank_name_standardized"], as_index=False
        ).agg(
            eligible_months=("reporting_period", "nunique"),
            eligible_volume_mn=("total_volume_mn", "sum"),
            estimated_technical_declines_mn=(
                "estimated_technical_declined_transactions_mn", "sum"
            ),
        )
        grouped["eligible_for_bank_ranking"] = (
            grouped["eligible_months"] >= MINIMUM_BANK_MONTHS
        )
        grouped = grouped.loc[grouped["eligible_for_bank_ranking"]].copy()
        grouped = grouped.sort_values(
            ["estimated_technical_declines_mn", "bank_name_key"],
            ascending=[False, True],
        ).reset_index(drop=True)
        total = float(grouped["estimated_technical_declines_mn"].sum())
        grouped["contribution_percent"] = (
            100 * grouped["estimated_technical_declines_mn"] / total
            if total > 0 else np.nan
        )
        grouped["cumulative_contribution_percent"] = (
            grouped["contribution_percent"].cumsum()
        )
        result[role] = grouped
    return result


def sensitivity_analysis(frames, eligible):
    """Show an explicitly non-KPI comparison for individually valid flagged rows."""
    rows = []
    for role in ROLE_FILES:
        source = frames[role]
        strict = eligible[role]
        for metric in PERCENTAGE_COLUMNS:
            relaxed_mask = (
                source["total_volume_mn"].notna()
                & source["total_volume_mn"].ge(0)
                & source[metric].between(0, 100, inclusive="both")
            )
            relaxed = source.loc[relaxed_mask]
            strict_rate = weighted_rate(strict, metric)
            relaxed_rate = weighted_rate(relaxed, metric)
            total_source_volume = float(source["total_volume_mn"].sum())
            strict_volume = float(strict["total_volume_mn"].sum())
            relaxed_volume = float(relaxed["total_volume_mn"].sum())
            rows.append({
                "participant_role": role,
                "metric": metric,
                "strict_eligible_rows": len(strict),
                "strict_volume_mn": strict_volume,
                "strict_source_volume_coverage_percent":
                    100 * strict_volume / total_source_volume
                    if total_source_volume > 0 else np.nan,
                "relaxed_rows_individually_in_range": len(relaxed),
                "flagged_rows_added_only_for_sensitivity":
                    len(relaxed) - len(strict),
                "relaxed_volume_mn": relaxed_volume,
                "relaxed_weighted_rate_percent": relaxed_rate,
                "strict_weighted_rate_percent": strict_rate,
                "sensitivity_minus_strict_percentage_points":
                    relaxed_rate - strict_rate,
                "warning":
                    "Sensitivity only; relaxed results are not an analytical KPI. "
                    "Out-of-range values remain excluded.",
            })
    return pd.DataFrame(rows)


def quality_coverage(
    frames, eligible, reversal_valid, reversal_kpi_valid, reversal_review_periods
):
    """Report source-quality flags and role-specific analytical coverage."""
    rows = []
    for role in ROLE_FILES:
        source = frames[role]
        good = eligible[role]
        for period in REPORTING_PERIODS:
            all_month = source.loc[source["reporting_period"] == period]
            eligible_month = good.loc[good["reporting_period"] == period]
            rows.append({
                "participant_role": role,
                "reporting_period": period,
                "source_rows": len(all_month),
                "eligible_primary_metric_rows": len(eligible_month),
                "excluded_primary_metric_rows":
                    len(all_month) - len(eligible_month),
                "eligible_volume_mn": float(
                    eligible_month["total_volume_mn"].sum()
                ),
                "source_volume_mn": float(all_month["total_volume_mn"].sum()),
                "primary_metric_status_counts": "; ".join(
                    "{}={}".format(status, count)
                    for status, count in all_month[
                        "primary_percentage_sum_status"
                    ].value_counts().items()
                ),
            })
    reversal_rows = int(len(reversal_valid))
    reversal_missing_count = int(
        frames["remitter"]["debit_reversal_count_mn"].isna().sum()
    )
    reversal_missing_rate = int(
        frames["remitter"]["debit_reversal_success_percent"].isna().sum()
    )
    reversal_count_unit_markers = int(
        frames["remitter"]["debit_reversal_count_mn_raw"]
        .astype("string")
        .str.contains("%", regex=False, na=False)
        .sum()
    )
    flagged_month_rows = int(
        reversal_valid["reporting_period"]
        .isin(reversal_review_periods)
        .sum()
    )
    rows.extend([
        {
            "participant_role": "remitter_reversal_source_eligible",
            "reporting_period": "ALL",
            "source_rows": len(frames["remitter"]),
            "eligible_primary_metric_rows": reversal_rows,
            "excluded_primary_metric_rows":
                len(frames["remitter"]) - reversal_rows,
            "eligible_volume_mn": np.nan,
            "source_volume_mn": np.nan,
            "primary_metric_status_counts":
                "missing counts={}; missing success={}; count-field percent "
                "markers excluded={}".format(
                    reversal_missing_count,
                    reversal_missing_rate,
                    reversal_count_unit_markers,
                ),
        },
        {
            "participant_role": "remitter_reversal_primary_kpi",
            "reporting_period": "ALL",
            "source_rows": len(frames["remitter"]),
            "eligible_primary_metric_rows": len(reversal_kpi_valid),
            "excluded_primary_metric_rows":
                len(frames["remitter"]) - len(reversal_kpi_valid),
            "eligible_volume_mn": np.nan,
            "source_volume_mn": np.nan,
            "primary_metric_status_counts":
                "month-level review flags={}; valid rows withheld from primary "
                "reversal KPI={}; review months={}".format(
                    len(reversal_review_periods),
                    flagged_month_rows,
                    ", ".join(sorted(reversal_review_periods)),
                ),
        },
    ])
    return pd.DataFrame(rows)


def safe_number(value):
    """Return a finite float or None for chart rendering."""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    return number if math.isfinite(number) else None


def write_svg_line(path, title, labels, series, y_label):
    """Write a small standalone SVG line chart using only the standard library."""
    width, height = 1080, 600
    left, right, top, bottom = 90, 300, 70, 95
    plot_width = width - left - right
    plot_height = height - top - bottom
    all_values = [
        safe_number(value)
        for values in series.values()
        for value in values
        if safe_number(value) is not None
    ]
    if not all_values:
        return
    minimum, maximum = min(all_values), max(all_values)
    if minimum == maximum:
        padding = max(abs(minimum) * 0.05, 1.0)
        minimum -= padding
        maximum += padding
    else:
        padding = (maximum - minimum) * 0.08
        minimum -= padding
        maximum += padding

    def x_position(index):
        return left + (
            plot_width * index / max(len(labels) - 1, 1)
        )

    def y_position(value):
        return top + plot_height * (maximum - value) / (maximum - minimum)

    colors = ("#1f77b4", "#d62728", "#2ca02c", "#9467bd")
    elements = [
        '<svg xmlns="http://www.w3.org/2000/svg" width="{}" height="{}" '
        'viewBox="0 0 {} {}">'.format(width, height, width, height),
        '<rect width="100%" height="100%" fill="white"/>',
        '<text x="{}" y="35" font-size="21" font-family="Arial" '
        'font-weight="bold">{}</text>'.format(
            left, xml_escape.escape(title)
        ),
    ]
    for tick in range(6):
        value = minimum + (maximum - minimum) * tick / 5
        y = y_position(value)
        elements.append(
            '<line x1="{}" y1="{:.1f}" x2="{}" y2="{:.1f}" '
            'stroke="#dddddd"/>'.format(left, y, width - right + 10, y)
        )
        elements.append(
            '<text x="{}" y="{:.1f}" text-anchor="end" font-size="12" '
            'font-family="Arial">{:.2f}</text>'.format(left - 10, y + 4, value)
        )
    elements.extend([
        '<line x1="{}" y1="{}" x2="{}" y2="{}" stroke="#333"/>'.format(
            left, top + plot_height, width - right + 10, top + plot_height
        ),
        '<text transform="translate(24,{}) rotate(-90)" text-anchor="middle" '
        'font-size="14" font-family="Arial">{}</text>'.format(
            top + plot_height / 2, xml_escape.escape(y_label)
        ),
    ])
    tick_indexes = sorted(set(
        [0, len(labels) - 1]
        + list(range(0, len(labels), max(1, len(labels) // 8)))
    ))
    for index in tick_indexes:
        x = x_position(index)
        elements.append(
            '<text x="{:.1f}" y="{}" text-anchor="middle" font-size="11" '
            'font-family="Arial">{}</text>'.format(
                x, top + plot_height + 24, xml_escape.escape(str(labels[index]))
            )
        )

    for series_index, (name, values) in enumerate(series.items()):
        color = colors[series_index % len(colors)]
        segments = []
        current_segment = []
        for index, value in enumerate(values):
            number = safe_number(value)
            if number is not None:
                current_segment.append("{:.1f},{:.1f}".format(
                    x_position(index), y_position(number)
                ))
            elif current_segment:
                segments.append(current_segment)
                current_segment = []
        if current_segment:
            segments.append(current_segment)
        if segments:
            for points in segments:
                if len(points) > 1:
                    elements.append(
                        '<polyline fill="none" stroke="{}" stroke-width="2.5" '
                        'points="{}"/>'.format(color, " ".join(points))
                    )
            for index, value in enumerate(values):
                number = safe_number(value)
                if number is None:
                    continue
                elements.append(
                    '<circle cx="{:.1f}" cy="{:.1f}" r="2.8" fill="{}"/>'
                    .format(x_position(index), y_position(number), color)
                )
        legend_y = top + series_index * 25
        legend_x = width - right + 35
        elements.extend([
            '<line x1="{}" y1="{}" x2="{}" y2="{}" stroke="{}" '
            'stroke-width="3"/>'.format(
                legend_x, legend_y, legend_x + 28, legend_y, color
            ),
            '<text x="{}" y="{}" font-size="12" font-family="Arial">{}</text>'
            .format(
                legend_x + 36, legend_y + 4, xml_escape.escape(name)
            ),
        ])
    elements.append("</svg>")
    path.write_text("\n".join(elements), encoding="utf-8")


def write_svg_pareto(path, title, frame):
    """Write a ranked estimated-contribution bar chart in SVG format."""
    top_rows = frame.head(15).iloc[::-1]
    width, height = 1120, max(360, 28 * len(top_rows) + 115)
    left, right, top, bottom = 310, 95, 55, 55
    plot_width = width - left - right
    max_value = float(top_rows["estimated_technical_declines_mn"].max())
    max_value = max(max_value, 1e-12)
    elements = [
        '<svg xmlns="http://www.w3.org/2000/svg" width="{}" height="{}" '
        'viewBox="0 0 {} {}">'.format(width, height, width, height),
        '<rect width="100%" height="100%" fill="white"/>',
        '<text x="{}" y="30" font-size="19" font-family="Arial" '
        'font-weight="bold">{}</text>'.format(left, xml_escape.escape(title)),
    ]
    for index, row in enumerate(top_rows.itertuples(index=False)):
        y = top + index * 27
        value = float(row.estimated_technical_declines_mn)
        bar_width = plot_width * value / max_value
        elements.extend([
            '<text x="{}" y="{}" text-anchor="end" font-size="11" '
            'font-family="Arial">{}</text>'.format(
                left - 8, y + 15,
                xml_escape.escape(str(row.bank_name_standardized)[:42]),
            ),
            '<rect x="{}" y="{}" width="{:.1f}" height="18" fill="#2878b5"/>'
            .format(left, y, bar_width),
            '<text x="{:.1f}" y="{}" font-size="10" font-family="Arial">'
            '{:.2f} Mn ({:.1f}%)</text>'.format(
                left + bar_width + 5, y + 14, value,
                float(row.contribution_percent),
            ),
        ])
    elements.extend([
        '<text x="{}" y="{}" font-size="12" font-family="Arial">'
        'Estimated million declines; rates and volumes are rounded source values.'
        '</text>'.format(left, height - 15),
        "</svg>",
    ])
    path.write_text("\n".join(elements), encoding="utf-8")


def style_workbook_sheet(worksheet):
    """Add usable headers, filters, frozen panes, widths, and number formats."""
    worksheet.freeze_panes = "A2"
    if worksheet.max_row > 1 and worksheet.max_column > 0:
        worksheet.auto_filter.ref = worksheet.dimensions
    for cell in worksheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
    for column_number in range(1, worksheet.max_column + 1):
        letter = worksheet.cell(1, column_number).column_letter
        samples = [
            str(worksheet.cell(row, column_number).value)
            for row in range(1, min(worksheet.max_row, 250) + 1)
            if worksheet.cell(row, column_number).value is not None
        ]
        worksheet.column_dimensions[letter].width = min(
            max(max((len(item) for item in samples), default=12) + 2, 12),
            38,
        )
        header = str(worksheet.cell(1, column_number).value or "").lower()
        if any(token in header for token in ("percent", "percentage", "pp")):
            number_format = "0.00"
        elif any(token in header for token in ("_mn", "crore", "volume")):
            number_format = "#,##0.00"
        else:
            number_format = None
        if number_format:
            for row in range(2, worksheet.max_row + 1):
                worksheet.cell(row, column_number).number_format = number_format


def workbook_cell_matches(expected, actual):
    """Compare a DataFrame scalar with its exported Excel representation."""
    if pd.isna(expected):
        return actual is None
    if isinstance(expected, np.generic):
        expected = expected.item()
    if isinstance(expected, pd.Timestamp):
        expected = expected.to_pydatetime()
    if isinstance(expected, (int, float)) and isinstance(actual, (int, float)):
        return math.isclose(expected, actual, rel_tol=1e-14, abs_tol=1e-14)
    return expected == actual


def build_results_workbook(
    tables, monthly, national, reversal_monthly, pareto, replace_existing=False
):
    """Write analytical tables and Excel charts to a single separate workbook."""
    temporary_path = RESULT_PATH.with_name(
        RESULT_PATH.stem + ".writing.xlsx"
    )
    if temporary_path.exists():
        raise FileExistsError("Temporary workbook already exists: {}".format(temporary_path))
    try:
        with pd.ExcelWriter(temporary_path, engine="openpyxl") as writer:
            for sheet_name, frame in tables.items():
                frame.to_excel(writer, sheet_name=sheet_name[:31], index=False)
            book = writer.book
            for worksheet in book.worksheets:
                style_workbook_sheet(worksheet)

            national_sheet = writer.sheets["National Trends"]
            for metric, anchor, title in (
                ("upi_volume_mn", "K2", "National UPI Volume (Mn.)"),
                ("upi_value_crore", "K19", "National UPI Value (Crore Rupees)"),
            ):
                chart = LineChart()
                chart.title = title
                chart.y_axis.title = metric
                chart.x_axis.title = "Reporting month"
                chart.height = 8
                chart.width = 16
                column = national.columns.get_loc(metric) + 1
                chart.add_data(
                    Reference(
                        national_sheet,
                        min_col=column,
                        min_row=1,
                        max_row=len(national) + 1,
                    ),
                    titles_from_data=True,
                )
                period_column = national.columns.get_loc("reporting_period") + 1
                chart.set_categories(Reference(
                    national_sheet,
                    min_col=period_column,
                    min_row=2,
                    max_row=len(national) + 1,
                ))
                national_sheet.add_chart(chart, anchor)

            monthly_sheet = writer.sheets["Monthly Role KPIs"]
            for index, role in enumerate(("remitter", "beneficiary")):
                first_row = 2 + index * len(REPORTING_PERIODS)
                last_row = first_row + len(REPORTING_PERIODS) - 1
                chart = LineChart()
                chart.title = "{} approval and technical decline".format(role.title())
                chart.y_axis.title = "Percent (percentage points)"
                chart.x_axis.title = "Reporting month"
                chart.height = 8
                chart.width = 16
                for metric in (
                    "volume_weighted_approved_percent",
                    "volume_weighted_technical_declined_percent",
                ):
                    column = monthly.columns.get_loc(metric) + 1
                    chart.add_data(
                        Reference(
                            monthly_sheet,
                            min_col=column,
                            min_row=1,
                            max_row=len(monthly) + 1,
                        ),
                        titles_from_data=True,
                    )
                period_column = monthly.columns.get_loc("reporting_period") + 1
                chart.set_categories(Reference(
                    monthly_sheet,
                    min_col=period_column,
                    min_row=first_row,
                    max_row=last_row,
                ))
                monthly_sheet.add_chart(chart, "N{}".format(2 + index * 17))

            reversal_sheet = writer.sheets["Reversal Monthly"]
            chart = LineChart()
            chart.title = "Reversal success: primary KPI (review months omitted)"
            chart.y_axis.title = "Percent (percentage points)"
            chart.x_axis.title = "Reporting month"
            chart.height = 8
            chart.width = 16
            metric = "reversal_count_weighted_success_percent"
            chart.add_data(
                Reference(
                    reversal_sheet,
                    min_col=reversal_monthly.columns.get_loc(metric) + 1,
                    min_row=1,
                    max_row=len(reversal_monthly) + 1,
                ),
                titles_from_data=True,
            )
            chart.set_categories(Reference(
                reversal_sheet,
                min_col=reversal_monthly.columns.get_loc("reporting_period") + 1,
                min_row=2,
                max_row=len(reversal_monthly) + 1,
            ))
            reversal_sheet.add_chart(chart, "G2")

            for role, sheet_name in (
                ("remitter", "Tech Pareto Remitter"),
                ("beneficiary", "Tech Pareto Benef"),
            ):
                frame = pareto[role]
                worksheet = writer.sheets[sheet_name]
                chart = BarChart()
                chart.type = "bar"
                chart.style = 10
                chart.title = "{} estimated technical declines (Mn.)".format(
                    role.title()
                )
                chart.x_axis.title = "Estimated million transactions"
                chart.y_axis.title = "Bank"
                chart.height = 10
                chart.width = 18
                value_column = frame.columns.get_loc(
                    "estimated_technical_declines_mn"
                ) + 1
                chart.add_data(
                    Reference(
                        worksheet,
                        min_col=value_column,
                        min_row=1,
                        max_row=min(len(frame), 15) + 1,
                    ),
                    titles_from_data=True,
                )
                bank_column = frame.columns.get_loc(
                    "bank_name_standardized"
                ) + 1
                chart.set_categories(Reference(
                    worksheet,
                    min_col=bank_column,
                    min_row=2,
                    max_row=min(len(frame), 15) + 1,
                ))
                worksheet.add_chart(chart, "J2")

            for sheet_name in ("IQR Outliers", "Sensitivity"):
                worksheet = writer.sheets[sheet_name]
                if worksheet.max_row > 1 and worksheet.max_column > 0:
                    worksheet.conditional_formatting.add(
                        "A2:{}{}".format(
                            worksheet.cell(
                                1, worksheet.max_column
                            ).column_letter,
                            worksheet.max_row,
                        ),
                        ColorScaleRule(
                            start_type="min", start_color="63BE7B",
                            mid_type="percentile", mid_value=50,
                            mid_color="FFEB84",
                            end_type="max", end_color="F8696B",
                        ),
                    )

        workbook = load_workbook(temporary_path, data_only=False)
        expected_sheets = list(tables)
        if workbook.sheetnames != expected_sheets:
            raise ValueError("Unexpected analytical workbook worksheets")
        chart_count = sum(len(sheet._charts) for sheet in workbook.worksheets)
        if chart_count != 7:
            raise ValueError(
                "Expected 7 workbook charts, found {}".format(chart_count)
            )
        for sheet_name, frame in tables.items():
            worksheet = workbook[sheet_name[:31]]
            if worksheet.max_row != len(frame) + 1:
                raise ValueError(
                    "{} exported row count differs from its DataFrame".format(
                        sheet_name
                    )
                )
            if worksheet.freeze_panes != "A2" or not worksheet.auto_filter.ref:
                raise ValueError("{} lacks standard table controls".format(sheet_name))
            for row_number, values in enumerate(
                frame.itertuples(index=False, name=None), start=2
            ):
                for column_number, expected in enumerate(values, start=1):
                    actual = worksheet.cell(row_number, column_number).value
                    if not workbook_cell_matches(expected, actual):
                        raise ValueError(
                            "{} cell {},{} differs from its DataFrame value".format(
                                sheet_name, row_number, column_number
                            )
                        )
        if RESULT_PATH.exists() and not replace_existing:
            raise FileExistsError(
                "Refusing to overwrite an existing results workbook: {}".format(
                    RESULT_PATH
                )
            )
        backup_path = RESULT_PATH.with_name(RESULT_PATH.name + ".previous")
        if backup_path.exists():
            raise FileExistsError(
                "Refusing to use existing workbook backup: {}".format(backup_path)
            )
        if RESULT_PATH.exists():
            RESULT_PATH.replace(backup_path)
        try:
            temporary_path.replace(RESULT_PATH)
        except Exception:
            if backup_path.exists() and not RESULT_PATH.exists():
                backup_path.replace(RESULT_PATH)
            raise
        if backup_path.exists():
            backup_path.unlink()
        return chart_count
    except Exception:
        if temporary_path.exists():
            temporary_path.unlink()
        raise


def write_charts(
    monthly, national, reversal_monthly, pareto, replace_existing=False
):
    """Create standalone SVGs using standard-library XML/text output."""
    build_dir = CHART_DIR.with_name(CHART_DIR.name + ".writing")
    if build_dir.exists():
        raise FileExistsError(
            "Refusing to overwrite existing chart build folder: {}".format(
                build_dir
            )
        )
    build_dir.mkdir(parents=True)
    nat = national.sort_values("reporting_period")
    write_svg_line(
        build_dir / "national_upi_volume.svg",
        "National UPI monthly volume",
        nat["reporting_period"].tolist(),
        {"UPI volume (millions)": nat["upi_volume_mn"].tolist()},
        "Millions of transactions",
    )
    write_svg_line(
        build_dir / "national_upi_value.svg",
        "National UPI monthly value",
        nat["reporting_period"].tolist(),
        {"UPI value (crore rupees)": nat["upi_value_crore"].tolist()},
        "Crore rupees",
    )
    for role in ROLE_FILES:
        role_monthly = monthly.loc[
            monthly["participant_role"] == role
        ].sort_values("reporting_period")
        write_svg_line(
            build_dir / "{}_monthly_weighted_rates.svg".format(role),
            "{} eligible-volume-weighted rates".format(role.title()),
            role_monthly["reporting_period"].tolist(),
            {
                "Approval rate": role_monthly[
                    "volume_weighted_approved_percent"
                ].tolist(),
                "Business decline rate": role_monthly[
                    "volume_weighted_business_declined_percent"
                ].tolist(),
                "Technical decline rate": role_monthly[
                    "volume_weighted_technical_declined_percent"
                ].tolist(),
            },
            "Percent (percentage points)",
        )
    write_svg_line(
        build_dir / "remitter_reversal_success.svg",
        "Remitter reversal success: KPI and review-only source observations",
        reversal_monthly["reporting_period"].tolist(),
        {
            "Primary KPI (review months omitted)": reversal_monthly[
                "reversal_count_weighted_success_percent"
            ].tolist(),
            "Observed flagged-month value (review only)": [
                row.observed_reversal_count_weighted_success_percent
                if row.reversal_kpi_status == "review_statistical_month_outlier"
                else np.nan
                for row in reversal_monthly.itertuples(index=False)
            ],
        },
        "Percent (percentage points)",
    )
    for role in ROLE_FILES:
        write_svg_pareto(
            build_dir / "{}_technical_decline_pareto.svg".format(role),
            "{} estimated technical decline contribution (eligible rows)"
            .format(role.title()),
            pareto[role],
        )
    chart_names = sorted(path.name for path in build_dir.glob("*.svg"))
    if set(chart_names) != EXPECTED_CHART_FILES:
        clear_generated_chart_dir(build_dir)
        raise ValueError("Unexpected standalone chart file set.")

    backup_dir = CHART_DIR.with_name(CHART_DIR.name + ".previous")
    if CHART_DIR.exists():
        if not replace_existing:
            clear_generated_chart_dir(build_dir)
            raise FileExistsError(
                "Refusing to overwrite existing chart folder: {}".format(CHART_DIR)
            )
        if backup_dir.exists():
            clear_generated_chart_dir(build_dir)
            raise FileExistsError(
                "Refusing to use existing chart backup: {}".format(backup_dir)
            )
        CHART_DIR.replace(backup_dir)
    try:
        build_dir.replace(CHART_DIR)
    except Exception:
        if backup_dir.exists() and not CHART_DIR.exists():
            backup_dir.replace(CHART_DIR)
        clear_generated_chart_dir(build_dir)
        raise
    if backup_dir.exists():
        clear_generated_chart_dir(backup_dir)
    return chart_names


def main():
    """Run the statistical analysis and write validated reporting outputs."""
    parser = argparse.ArgumentParser(
        description="Analyze validated aggregate UPI data without changing sources."
    )
    parser.add_argument(
        "--replace-generated",
        action="store_true",
        help=(
            "Replace only the analysis workbook and chart folder after checking "
            "that they match this script's generated layout."
        ),
    )
    arguments = parser.parse_args()

    if (RESULT_PATH.exists() or CHART_DIR.exists()) and not arguments.replace_generated:
        raise FileExistsError(
            "Generated outputs already exist. Review them and rerun with "
            "--replace-generated only to replace this script's own verified outputs."
        )
    if arguments.replace_generated:
        validate_existing_generated_outputs()

    hashes_checked = verify_raw_manifest()
    frames = read_and_validate_inputs()
    eligible = {
        role: eligible_role_rows(frames[role])
        for role in ROLE_FILES
    }
    monthly = monthly_role_kpis(frames, eligible)
    national = national_trends(frames["national"])
    quarterly = quarterly_kpis(eligible)
    rolling = rolling_three_month_kpis(monthly)
    stats = distribution_statistics(eligible, frames)
    variability = bank_variability(eligible)
    (
        reversal_monthly,
        reversal_by_bank,
        reversal_valid,
        reversal_kpi_valid,
        reversal_review_periods,
        reversal_sensitivity,
    ) = reversal_statistics(frames["remitter"])
    correlations = correlation_results(eligible)
    iqr_summary, outliers = iqr_outliers(eligible)
    pareto = technical_pareto(eligible)
    sensitivity = sensitivity_analysis(frames, eligible)
    coverage = quality_coverage(
        frames,
        eligible,
        reversal_valid,
        reversal_kpi_valid,
        reversal_review_periods,
    )

    if len(monthly) != 48 or len(national) != 24:
        raise ValueError("Monthly result shapes are incomplete")
    if int(monthly["eligible_rows"].sum()) != (
        len(eligible["remitter"]) + len(eligible["beneficiary"])
    ):
        raise ValueError("Monthly KPI eligible-row totals do not reconcile")
    if len(eligible["remitter"]) != 1200 or len(eligible["beneficiary"]) != 1147:
        raise ValueError("Unexpected strict eligibility counts")
    if int((eligible["beneficiary"]["reporting_period"] == "2025-01").sum()):
        raise ValueError("January 2025 beneficiary rows unexpectedly passed")
    if hashes_checked != 50:
        raise ValueError("Raw source hash verification did not cover 50 files")
    if reversal_review_periods != {"2024-06", "2024-10"}:
        raise ValueError(
            "Unexpected reversal-success month review flags: {}".format(
                sorted(reversal_review_periods)
            )
        )
    if int(
        frames["remitter"]["debit_reversal_count_mn_raw"]
        .astype("string")
        .str.contains("%", regex=False, na=False)
        .sum()
    ) != 1:
        raise ValueError("Unexpected count-field percent-marker count")

    readme = pd.DataFrame([
        ("Scope", "Monthly aggregate data; April 2024 through March 2026."),
        ("Eligibility", "Core rates are included only when all three are in 0-100 and the source sum status is within_rounding_tolerance."),
        ("Roles", "Remitter and beneficiary are analyzed separately; volumes are never added."),
        ("Weights", "Approval/business/technical rates use total role volume. Reversal success uses reversal count."),
        ("Rounding", "Input values are retained at full precision; workbook number formats display two decimals."),
        ("Estimates", "Rate-derived transaction amounts are estimates from rounded published percentages."),
        ("Coverage ranking", "Bank rankings require at least 18 eligible reporting months out of 24."),
        ("Outliers", "Bank-month IQR outliers are retained; they are not proof of source errors."),
        ("Reversal review", "June and October 2024 are month-level IQR review flags; source values remain visible, but these months are withheld from primary reversal KPIs pending independent verification."),
        ("Reversal sensitivity", "The reversal sensitivity table compares the full observed archive rate with the primary KPI excluding IQR-flagged months; neither result verifies the live NPCI value."),
        ("Reversal count marker", "One October 2024 source reversal-count field is '0.00%'; it is excluded from reversal weighting because the unit marker is unexpected."),
        ("Correlation", "Matched bank-month correlations are descriptive and do not establish causation."),
        ("National data", "Product statistics are descriptive; no national failure rate is computed."),
        ("Reproducibility", "Raw source SHA-256 files verified: {}".format(hashes_checked)),
    ], columns=["Topic", "Interpretation"])

    tables = {
        "Read Me": readme,
        "National Trends": national,
        "Monthly Role KPIs": monthly,
        "Quarterly KPIs": quarterly,
        "Rolling 3 Months": rolling,
        "Distribution Stats": stats,
        "Bank Variability": variability,
        "Reversal Monthly": reversal_monthly,
        "Reversal by Bank": reversal_by_bank,
        "Reversal Sensitivity": reversal_sensitivity,
        "Correlations": correlations,
        "IQR Summary": iqr_summary,
        "IQR Outliers": outliers,
        "Tech Pareto Remitter": pareto["remitter"],
        "Tech Pareto Benef": pareto["beneficiary"],
        "Sensitivity": sensitivity,
        "Quality Coverage": coverage,
    }
    chart_count = build_results_workbook(
        tables,
        monthly,
        national,
        reversal_monthly,
        pareto,
        replace_existing=arguments.replace_generated,
    )
    chart_names = write_charts(
        monthly,
        national,
        reversal_monthly,
        pareto,
        replace_existing=arguments.replace_generated,
    )

    verified = load_workbook(RESULT_PATH, data_only=False)
    workbook_rows = {
        sheet.title: sheet.max_row - 1
        for sheet in verified.worksheets
    }
    if workbook_rows["National Trends"] != 24:
        raise ValueError("Workbook national trend row count is incorrect")
    if workbook_rows["Monthly Role KPIs"] != 48:
        raise ValueError("Workbook role-month KPI row count is incorrect")

    print("Statistical analysis: PASS")
    print("Raw source files SHA-256 verified: {}".format(hashes_checked))
    print("Eligible bank-month records: remitter={}, beneficiary={}".format(
        len(eligible["remitter"]), len(eligible["beneficiary"])
    ))
    print("Eligible volume coverage (%): {}".format({
        role: round(
            100 * eligible[role]["total_volume_mn"].sum()
            / frames[role]["total_volume_mn"].sum(),
            2,
        )
        for role in ROLE_FILES
    }))
    print("Reversal eligible rows: {}".format(len(reversal_valid)))
    print("Reversal primary-KPI eligible rows: {}".format(len(reversal_kpi_valid)))
    print("Reversal months withheld for review: {}".format(
        ", ".join(sorted(reversal_review_periods))
    ))
    print("Reversal weighted rates (observed vs primary KPI): {}".format(
        reversal_sensitivity[[
            "observed_weighted_success_all_months_percent",
            "primary_kpi_weighted_success_percent",
        ]].iloc[0].to_dict()
    ))
    print("Technical IQR outliers: {}".format(
        iqr_summary.set_index("participant_role")[
            "statistical_outliers"
        ].to_dict()
    ))
    print("Pearson correlations: {}".format(
        correlations[[
            "participant_role", "metric_1", "metric_2",
            "matched_bank_month_rows", "pearson_correlation",
        ]].to_dict("records")
    ))
    print("Workbook charts: {}".format(chart_count))
    print("Standalone SVG charts: {}".format(", ".join(chart_names)))
    print("Results workbook: {}".format(RESULT_PATH))
    print("Statistical chart folder: {}".format(CHART_DIR))


if __name__ == "__main__":
    main()
