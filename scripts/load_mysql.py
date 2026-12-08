"""Safely load the validated Phase 2 CSVs into the dedicated MySQL schema."""

import csv
import hashlib
import json
import os
from decimal import Decimal
from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data" / "processed"
MANIFEST_PATH = ROOT / "docs" / "source_manifest.csv"
EXPECTED_DATABASE = "upi_payment_analytics"
EXPECTED_COUNTS = {
    "fact_remitter_performance": 1200,
    "fact_beneficiary_performance": 1200,
    "fact_national_monthly_statistics": 24,
}
REQUIRED_VIEWS = {
    "vw_remitter_kpi_eligible",
    "vw_beneficiary_kpi_eligible",
    "vw_remitter_monthly_kpis",
    "vw_beneficiary_monthly_kpis",
    "vw_remitter_reversal_kpi_eligible",
    "vw_remitter_monthly_reversal_kpis",
    "vw_national_monthly_statistics",
}
EXPECTED_REVERSAL_REVIEW_PERIODS = {"2024-06", "2024-10"}


def load_mysql_connector():
    """Import the optional connector only when live loading is requested."""
    try:
        import mysql.connector
    except ImportError as error:
        raise RuntimeError(
            "MySQL Connector/Python is missing from this interpreter. Verify "
            "the project .venv and the pinned dependency in requirements.txt."
        ) from error
    return mysql.connector


def required_environment():
    """Read connection settings without logging credential values."""
    required = ("UPI_DB_USER", "UPI_DB_PASSWORD")
    missing = [name for name in required if not os.environ.get(name)]
    if missing:
        raise RuntimeError(
            "Set these environment variables locally before connecting: {}".format(
                ", ".join(missing)
            )
        )
    database = os.environ.get("UPI_DB_NAME", EXPECTED_DATABASE)
    if database != EXPECTED_DATABASE:
        raise ValueError(
            "UPI_DB_NAME must be the dedicated database {!r}".format(
                EXPECTED_DATABASE
            )
        )
    return {
        "host": os.environ.get("UPI_DB_HOST", "127.0.0.1"),
        "port": int(os.environ.get("UPI_DB_PORT", "3306")),
        "user": os.environ["UPI_DB_USER"],
        "password": os.environ["UPI_DB_PASSWORD"],
        "database": EXPECTED_DATABASE,
        "connection_timeout": 8,
        "autocommit": False,
    }


def verify_raw_manifest():
    """Confirm all 50 raw source files still match their manifest hashes."""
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
            raise FileNotFoundError("Raw manifest file missing: {}".format(filename))
        actual = hashlib.sha256(path.read_bytes()).hexdigest()
        if actual != row["SHA-256 hash"]:
            raise ValueError("Raw source hash mismatch: {}".format(filename))
        checked += 1
    if checked != 50:
        raise ValueError("Verified {} raw files; expected 50".format(checked))
    return checked


def read_cleaned_csvs():
    """Load cleaned files, preserving raw source fields as text."""
    remitter = pd.read_csv(
        DATA_DIR / "remitter_cleaned.csv",
        dtype={
            "bank_rank_raw": "string",
            "total_volume_mn_raw": "string",
            "approved_percent_raw": "string",
            "business_declined_percent_raw": "string",
            "technical_declined_percent_raw": "string",
            "debit_reversal_count_mn_raw": "string",
            "debit_reversal_success_percent_raw": "string",
        },
    )
    beneficiary = pd.read_csv(
        DATA_DIR / "beneficiary_cleaned.csv",
        dtype={
            "bank_rank_raw": "string",
            "total_volume_mn_raw": "string",
            "approved_percent_raw": "string",
            "business_declined_percent_raw": "string",
            "technical_declined_percent_raw": "string",
            "deemed_approved_percent_raw": "string",
        },
    )
    national = pd.read_csv(
        DATA_DIR / "national_cleaned.csv",
        dtype={
            "banks_live_on_upi_raw": "string",
            "upi_volume_mn_raw": "string",
            "upi_value_crore_raw": "string",
        },
    )
    expected = {"remitter": 1200, "beneficiary": 1200, "national": 24}
    for name, frame in (
        ("remitter", remitter),
        ("beneficiary", beneficiary),
        ("national", national),
    ):
        if len(frame) != expected[name]:
            raise ValueError(
                "{} CSV has {} rows, expected {}".format(
                    name, len(frame), expected[name]
                )
            )
        if frame["source_filename"].isna().any():
            raise ValueError("{} CSV has missing source filenames".format(name))
    return remitter, beneficiary, national


def value(row, column):
    """Return a Python scalar, preserving nulls rather than substituting zero."""
    item = row[column]
    return None if pd.isna(item) else item


def decimal_value(row, column):
    """Convert a present numeric CSV cell to exact decimal text."""
    item = value(row, column)
    return None if item is None else Decimal(str(item))


def text_value(row, column):
    """Return a raw/source label as text without trimming or normalizing it."""
    item = value(row, column)
    return None if item is None else str(item)


def reversal_month_outliers(remitter):
    """Find source-wide reversal months outside the observed monthly IQR fences."""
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
    ]
    rates = {}
    for period, group in valid.groupby("reporting_period", sort=True):
        total_count = float(group["debit_reversal_count_mn"].sum())
        if total_count > 0:
            rates[str(period)] = float(
                (
                    group["debit_reversal_count_mn"]
                    * group["debit_reversal_success_percent"]
                ).sum()
                / total_count
            )
    values = pd.Series(list(rates.values()), dtype="float64")
    q1 = values.quantile(0.25)
    q3 = values.quantile(0.75)
    lower_fence = q1 - 1.5 * (q3 - q1)
    upper_fence = q3 + 1.5 * (q3 - q1)
    flagged = {
        period for period, rate in rates.items()
        if rate < lower_fence or rate > upper_fence
    }
    if flagged != EXPECTED_REVERSAL_REVIEW_PERIODS:
        raise ValueError(
            "Reversal month review flags differ from the validated dataset: "
            "{}".format(sorted(flagged))
        )
    return flagged


def quality_flags(row, role, reversal_review_periods=frozenset()):
    """Build explicit machine-readable flags from existing source values."""
    flags = []
    if row["primary_percentage_sum_status"] != "within_rounding_tolerance":
        flags.append("percentage_components_unreconciled")
    for metric in (
        "approved_percent",
        "business_declined_percent",
        "technical_declined_percent",
    ):
        item = decimal_value(row, metric)
        if item is not None and not Decimal("0") <= item <= Decimal("100"):
            flags.append(metric + "_out_of_range")
    if role == "remitter":
        count = decimal_value(row, "debit_reversal_count_mn")
        success = decimal_value(row, "debit_reversal_success_percent")
        count_raw = text_value(row, "debit_reversal_count_mn_raw")
        if count_raw is not None and "%" in count_raw:
            flags.append("reversal_count_has_unexpected_percent_symbol")
        if str(row["reporting_period"]) in reversal_review_periods:
            flags.append("reversal_success_month_iqr_outlier")
        if count is None:
            flags.append("debit_reversal_count_missing_or_undefined")
        if success is None:
            flags.append("debit_reversal_success_missing_or_undefined")
        elif not Decimal("0") <= success <= Decimal("100"):
            flags.append("debit_reversal_success_out_of_range")
    return json.dumps(flags, separators=(",", ":"), ensure_ascii=False)


def fingerprint(parameters):
    """Hash the complete insert payload for conflict-safe repeatable loading."""
    body = json.dumps(
        parameters,
        default=str,
        ensure_ascii=False,
        separators=(",", ":"),
    ).encode("utf-8")
    return hashlib.sha256(body).hexdigest()


def ensure_month(cursor, row):
    """Insert a month dimension row or verify an existing row is identical."""
    month_key = str(row["reporting_period"])
    reporting_date = pd.Timestamp(row["reporting_date"]).date()
    expected = (
        reporting_date,
        int(row["calendar_year"]),
        int(row["calendar_month"]),
        str(row["financial_year"]),
        str(row["financial_quarter"]),
    )
    cursor.execute(
        "SELECT reporting_date, calendar_year, calendar_month, "
        "financial_year, financial_quarter FROM dim_month WHERE month_key=%s",
        (month_key,),
    )
    existing = cursor.fetchone()
    if existing is None:
        cursor.execute(
            "INSERT INTO dim_month "
            "(month_key, reporting_date, calendar_year, calendar_month, "
            "financial_year, financial_quarter) VALUES (%s, %s, %s, %s, %s, %s)",
            (month_key,) + expected,
        )
    elif tuple(existing) != expected:
        raise ValueError("Conflicting existing month dimension row: " + month_key)


def ensure_bank(cursor, role, row):
    """Insert a role-specific bank identity or reject a conflicting mapping."""
    key = str(row["bank_name_key"])
    standardized = str(row["bank_name_standardized"])
    cursor.execute(
        "SELECT bank_id, bank_name_standardized FROM dim_bank "
        "WHERE participant_role=%s AND bank_name_key=%s",
        (role, key),
    )
    existing = cursor.fetchone()
    if existing is not None:
        if existing[1] != standardized:
            raise ValueError(
                "Existing bank dimension spelling conflicts for role/key "
                "{}/{}".format(role, key)
            )
        return int(existing[0])

    cursor.execute(
        "INSERT INTO dim_bank "
        "(participant_role, bank_name_key, bank_name_standardized) "
        "VALUES (%s, %s, %s)",
        (role, key, standardized),
    )
    return int(cursor.lastrowid)


def insert_if_identical(cursor, table, unique_filter, columns, parameters):
    """Insert a new fact or skip an exact replay; reject conflicting replay."""
    digest = fingerprint(parameters)
    where_clause = " AND ".join(
        "{}=%s".format(column) for column in unique_filter
    )
    cursor.execute(
        "SELECT source_fingerprint FROM {} WHERE {}".format(
            table, where_clause
        ),
        tuple(parameters[columns.index(column)] for column in unique_filter),
    )
    existing = cursor.fetchone()
    if existing is not None:
        if existing[0] != digest:
            raise ValueError(
                "Refusing to overwrite conflicting existing row in {}".format(table)
            )
        return "unchanged"

    insert_columns = list(columns) + ["source_fingerprint"]
    insert_values = tuple(parameters) + (digest,)
    placeholders = ", ".join(["%s"] * len(insert_columns))
    cursor.execute(
        "INSERT INTO {} ({}) VALUES ({})".format(
            table, ", ".join(insert_columns), placeholders
        ),
        insert_values,
    )
    return "inserted"


def remitter_parameters(row, bank_id, reversal_review_periods):
    """Map one remitter CSV row to its relational fact record."""
    columns = [
        "month_key", "bank_id", "source_filename", "source_row_number",
        "source_record_id", "bank_rank", "bank_rank_raw",
        "bank_name_original", "source_tab", "product_name",
        "total_volume_mn", "total_volume_mn_raw",
        "approved_percent", "approved_percent_raw",
        "business_declined_percent", "business_declined_percent_raw",
        "technical_declined_percent", "technical_declined_percent_raw",
        "debit_reversal_count_mn", "debit_reversal_count_mn_raw",
        "debit_reversal_success_percent", "debit_reversal_success_percent_raw",
        "primary_percentage_sum_pct", "primary_percentage_sum_status",
        "estimated_approved_transactions_mn",
        "estimated_business_declined_transactions_mn",
        "estimated_technical_declined_transactions_mn", "quality_flags",
    ]
    parameters = (
        str(row["reporting_period"]),
        bank_id,
        text_value(row, "source_filename"),
        int(row["source_row_number"]),
        int(row["source_record_id"]),
        int(row["bank_rank"]),
        text_value(row, "bank_rank_raw"),
        text_value(row, "bank_name_original"),
        text_value(row, "source_tab"),
        text_value(row, "product_name"),
        decimal_value(row, "total_volume_mn"),
        text_value(row, "total_volume_mn_raw"),
        decimal_value(row, "approved_percent"),
        text_value(row, "approved_percent_raw"),
        decimal_value(row, "business_declined_percent"),
        text_value(row, "business_declined_percent_raw"),
        decimal_value(row, "technical_declined_percent"),
        text_value(row, "technical_declined_percent_raw"),
        decimal_value(row, "debit_reversal_count_mn"),
        text_value(row, "debit_reversal_count_mn_raw"),
        decimal_value(row, "debit_reversal_success_percent"),
        text_value(row, "debit_reversal_success_percent_raw"),
        decimal_value(row, "primary_percentage_sum_pct"),
        str(row["primary_percentage_sum_status"]),
        decimal_value(row, "estimated_approved_transactions_mn"),
        decimal_value(row, "estimated_business_declined_transactions_mn"),
        decimal_value(row, "estimated_technical_declined_transactions_mn"),
        quality_flags(row, "remitter", reversal_review_periods),
    )
    return columns, parameters


def beneficiary_parameters(row, bank_id):
    """Map one beneficiary CSV row to its relational fact record."""
    columns = [
        "month_key", "bank_id", "source_filename", "source_row_number",
        "source_record_id", "bank_rank", "bank_rank_raw",
        "bank_name_original", "source_tab", "product_name",
        "total_volume_mn", "total_volume_mn_raw",
        "approved_percent", "approved_percent_raw",
        "business_declined_percent", "business_declined_percent_raw",
        "technical_declined_percent", "technical_declined_percent_raw",
        "deemed_approved_percent", "deemed_approved_percent_raw",
        "primary_percentage_sum_pct", "primary_percentage_sum_status",
        "estimated_approved_transactions_mn",
        "estimated_business_declined_transactions_mn",
        "estimated_technical_declined_transactions_mn",
        "estimated_deemed_approved_transactions_mn", "quality_flags",
    ]
    parameters = (
        str(row["reporting_period"]),
        bank_id,
        text_value(row, "source_filename"),
        int(row["source_row_number"]),
        int(row["source_record_id"]),
        int(row["bank_rank"]),
        text_value(row, "bank_rank_raw"),
        text_value(row, "bank_name_original"),
        text_value(row, "source_tab"),
        text_value(row, "product_name"),
        decimal_value(row, "total_volume_mn"),
        text_value(row, "total_volume_mn_raw"),
        decimal_value(row, "approved_percent"),
        text_value(row, "approved_percent_raw"),
        decimal_value(row, "business_declined_percent"),
        text_value(row, "business_declined_percent_raw"),
        decimal_value(row, "technical_declined_percent"),
        text_value(row, "technical_declined_percent_raw"),
        decimal_value(row, "deemed_approved_percent"),
        text_value(row, "deemed_approved_percent_raw"),
        decimal_value(row, "primary_percentage_sum_pct"),
        str(row["primary_percentage_sum_status"]),
        decimal_value(row, "estimated_approved_transactions_mn"),
        decimal_value(row, "estimated_business_declined_transactions_mn"),
        decimal_value(row, "estimated_technical_declined_transactions_mn"),
        decimal_value(row, "estimated_deemed_approved_transactions_mn"),
        quality_flags(row, "beneficiary"),
    )
    return columns, parameters


def national_parameters(row):
    """Map one national CSV row to its monthly statistics fact record."""
    columns = [
        "month_key", "source_filename", "source_row_number",
        "source_month_label", "banks_live_on_upi", "banks_live_on_upi_raw",
        "upi_volume_mn", "upi_volume_mn_raw", "upi_value_crore",
        "upi_value_crore_raw",
    ]
    parameters = (
        str(row["reporting_period"]),
        text_value(row, "source_filename"),
        int(row["source_row_number"]),
        text_value(row, "source_month_label"),
        int(row["banks_live_on_upi"]),
        text_value(row, "banks_live_on_upi_raw"),
        decimal_value(row, "upi_volume_mn"),
        text_value(row, "upi_volume_mn_raw"),
        decimal_value(row, "upi_value_crore"),
        text_value(row, "upi_value_crore_raw"),
    )
    return columns, parameters


def require_schema_and_views(cursor):
    """Refuse loading until the expected dedicated schema and views exist."""
    cursor.execute("SELECT DATABASE()")
    current_database = cursor.fetchone()[0]
    if current_database != EXPECTED_DATABASE:
        raise ValueError(
            "Connected to {!r}, not the dedicated project database".format(
                current_database
            )
        )
    cursor.execute(
        "SELECT TABLE_NAME FROM INFORMATION_SCHEMA.TABLES "
        "WHERE TABLE_SCHEMA=%s AND TABLE_TYPE='BASE TABLE'",
        (EXPECTED_DATABASE,),
    )
    tables = {row[0] for row in cursor.fetchall()}
    required_tables = {
        "dim_month",
        "dim_bank",
        *EXPECTED_COUNTS,
    }
    if not required_tables.issubset(tables):
        raise RuntimeError(
            "Run sql/schema.sql as an authorized database administrator first."
        )
    cursor.execute(
        "SELECT TABLE_NAME FROM INFORMATION_SCHEMA.VIEWS "
        "WHERE TABLE_SCHEMA=%s",
        (EXPECTED_DATABASE,),
    )
    views = {row[0] for row in cursor.fetchall()}
    if not REQUIRED_VIEWS.issubset(views):
        raise RuntimeError(
            "Run sql/reporting_views.sql as an authorized database administrator "
            "before ingestion."
        )


def validate_database(cursor):
    """Verify counts, keys, coverage, nulls, traceability, and quality flags."""
    for table, expected_count in EXPECTED_COUNTS.items():
        cursor.execute("SELECT COUNT(*) FROM " + table)
        actual_count = int(cursor.fetchone()[0])
        if actual_count != expected_count:
            raise ValueError(
                "{} contains {} rows; expected {}".format(
                    table, actual_count, expected_count
                )
            )

    cursor.execute("SELECT COUNT(*) FROM dim_month")
    if int(cursor.fetchone()[0]) != 24:
        raise ValueError("Month dimension must contain exactly 24 months")
    cursor.execute("SELECT COUNT(*) FROM dim_bank")
    if int(cursor.fetchone()[0]) != 218:
        raise ValueError("Role-specific bank dimension must contain 218 identities")

    required_unique_indexes = {
        ("dim_month", "PRIMARY"),
        ("dim_month", "uq_dim_month_reporting_date"),
        ("dim_bank", "PRIMARY"),
        ("dim_bank", "uq_dim_bank_role_key"),
        ("fact_remitter_performance", "PRIMARY"),
        ("fact_remitter_performance", "uq_remitter_month_bank"),
        ("fact_remitter_performance", "uq_remitter_source_row"),
        ("fact_beneficiary_performance", "PRIMARY"),
        ("fact_beneficiary_performance", "uq_beneficiary_month_bank"),
        ("fact_beneficiary_performance", "uq_beneficiary_source_row"),
        ("fact_national_monthly_statistics", "PRIMARY"),
        ("fact_national_monthly_statistics", "uq_national_month"),
        ("fact_national_monthly_statistics", "uq_national_source_row"),
    }
    cursor.execute(
        "SELECT TABLE_NAME, INDEX_NAME FROM INFORMATION_SCHEMA.STATISTICS "
        "WHERE TABLE_SCHEMA=%s AND NON_UNIQUE=0",
        (EXPECTED_DATABASE,),
    )
    existing_unique_indexes = set(cursor.fetchall())
    if not required_unique_indexes.issubset(existing_unique_indexes):
        raise ValueError(
            "Required primary/unique indexes are missing: {}".format(
                sorted(required_unique_indexes - existing_unique_indexes)
            )
        )

    required_foreign_keys = {
        "fk_remitter_month",
        "fk_remitter_bank",
        "fk_beneficiary_month",
        "fk_beneficiary_bank",
        "fk_national_month",
    }
    cursor.execute(
        "SELECT CONSTRAINT_NAME FROM INFORMATION_SCHEMA.KEY_COLUMN_USAGE "
        "WHERE TABLE_SCHEMA=%s AND REFERENCED_TABLE_NAME IS NOT NULL",
        (EXPECTED_DATABASE,),
    )
    existing_foreign_keys = {row[0] for row in cursor.fetchall()}
    if not required_foreign_keys.issubset(existing_foreign_keys):
        raise ValueError(
            "Required foreign keys are missing: {}".format(
                sorted(required_foreign_keys - existing_foreign_keys)
            )
        )

    period_queries = (
        ("remitter", "fact_remitter_performance"),
        ("beneficiary", "fact_beneficiary_performance"),
        ("national", "fact_national_monthly_statistics"),
    )
    for label, table in period_queries:
        cursor.execute(
            "SELECT MIN(month_key), MAX(month_key), COUNT(DISTINCT month_key) "
            "FROM " + table
        )
        if tuple(cursor.fetchone()) != ("2024-04", "2026-03", 24):
            raise ValueError("{} reporting-period coverage differs".format(label))

    integrity_queries = (
        (
            "remitter",
            "SELECT COUNT(*) FROM fact_remitter_performance f "
            "LEFT JOIN dim_bank b ON b.bank_id=f.bank_id "
            "LEFT JOIN dim_month m ON m.month_key=f.month_key "
            "WHERE b.bank_id IS NULL OR m.month_key IS NULL",
        ),
        (
            "beneficiary",
            "SELECT COUNT(*) FROM fact_beneficiary_performance f "
            "LEFT JOIN dim_bank b ON b.bank_id=f.bank_id "
            "LEFT JOIN dim_month m ON m.month_key=f.month_key "
            "WHERE b.bank_id IS NULL OR m.month_key IS NULL",
        ),
        (
            "national",
            "SELECT COUNT(*) FROM fact_national_monthly_statistics f "
            "LEFT JOIN dim_month m ON m.month_key=f.month_key "
            "WHERE m.month_key IS NULL",
        ),
    )
    for name, query in integrity_queries:
        cursor.execute(query)
        if int(cursor.fetchone()[0]):
            raise ValueError("{} facts contain broken foreign keys".format(name))

    uniqueness_queries = (
        (
            "remitter month-bank",
            "SELECT COUNT(*)-COUNT(DISTINCT month_key, bank_id) "
            "FROM fact_remitter_performance",
        ),
        (
            "remitter source-row",
            "SELECT COUNT(*)-COUNT(DISTINCT source_filename, source_row_number) "
            "FROM fact_remitter_performance",
        ),
        (
            "beneficiary month-bank",
            "SELECT COUNT(*)-COUNT(DISTINCT month_key, bank_id) "
            "FROM fact_beneficiary_performance",
        ),
        (
            "beneficiary source-row",
            "SELECT COUNT(*)-COUNT(DISTINCT source_filename, source_row_number) "
            "FROM fact_beneficiary_performance",
        ),
        (
            "national month",
            "SELECT COUNT(*)-COUNT(DISTINCT month_key) "
            "FROM fact_national_monthly_statistics",
        ),
        (
            "source traceability",
            "SELECT (SELECT COUNT(*) FROM fact_remitter_performance "
            "WHERE source_filename IS NULL OR source_filename='' "
            "OR source_row_number IS NULL OR source_row_number=0) + "
            "(SELECT COUNT(*) FROM fact_beneficiary_performance "
            "WHERE source_filename IS NULL OR source_filename='' "
            "OR source_row_number IS NULL OR source_row_number=0) + "
            "(SELECT COUNT(*) FROM fact_national_monthly_statistics "
            "WHERE source_filename IS NULL OR source_filename='' "
            "OR source_row_number IS NULL OR source_row_number=0)",
        ),
    )
    for label, query in uniqueness_queries:
        cursor.execute(query)
        if int(cursor.fetchone()[0]):
            raise ValueError("{} duplicates or missing references found".format(label))

    checks = {
        "remitter NULL reversal counts": (
            "SELECT COUNT(*) FROM fact_remitter_performance "
            "WHERE debit_reversal_count_mn IS NULL",
            19,
        ),
        "remitter NULL reversal success values": (
            "SELECT COUNT(*) FROM fact_remitter_performance "
            "WHERE debit_reversal_success_percent IS NULL",
            3,
        ),
        "remitter '-' reversal counts": (
            "SELECT COUNT(*) FROM fact_remitter_performance "
            "WHERE debit_reversal_count_mn_raw='-'",
            19,
        ),
        "remitter NaN% reversal rates": (
            "SELECT COUNT(*) FROM fact_remitter_performance "
            "WHERE debit_reversal_success_percent_raw='NaN%'",
            3,
        ),
        "beneficiary 124.22% approval": (
            "SELECT COUNT(*) FROM fact_beneficiary_performance "
            "WHERE approved_percent_raw='124.22%' AND approved_percent=124.22",
            1,
        ),
        "beneficiary flagged primary-rate rows": (
            "SELECT COUNT(*) FROM fact_beneficiary_performance "
            "WHERE primary_percentage_sum_status<>'within_rounding_tolerance'",
            53,
        ),
        "beneficiary suppressed estimates": (
            "SELECT COUNT(*) FROM fact_beneficiary_performance "
            "WHERE primary_percentage_sum_status<>'within_rounding_tolerance' "
            "AND estimated_approved_transactions_mn IS NULL "
            "AND estimated_business_declined_transactions_mn IS NULL "
            "AND estimated_technical_declined_transactions_mn IS NULL "
            "AND estimated_deemed_approved_transactions_mn IS NULL",
            53,
        ),
        "unexpected reversal-count percent marker": (
            "SELECT COUNT(*) FROM fact_remitter_performance "
            "WHERE debit_reversal_count_mn_raw='0.00%' "
            "AND JSON_CONTAINS(quality_flags, "
            "JSON_QUOTE('reversal_count_has_unexpected_percent_symbol'))",
            1,
        ),
    }
    for label, (query, expected) in checks.items():
        cursor.execute(query)
        actual = int(cursor.fetchone()[0])
        if actual != expected:
            raise ValueError(
                "{} check found {}, expected {}".format(label, actual, expected)
            )

    cursor.execute(
        "SELECT COUNT(*), COUNT(DISTINCT month_key) "
        "FROM fact_remitter_performance "
        "WHERE JSON_CONTAINS(quality_flags, "
        "JSON_QUOTE('reversal_success_month_iqr_outlier'))"
    )
    if tuple(cursor.fetchone()) != (100, 2):
        raise ValueError(
            "Expected 100 remitter rows across two flagged reversal months"
        )

    cursor.execute(
        "SELECT MIN(month_key), MAX(month_key), COUNT(DISTINCT month_key) "
        "FROM fact_national_monthly_statistics"
    )
    if tuple(cursor.fetchone()) != ("2024-04", "2026-03", 24):
        raise ValueError("National fact month coverage differs from approval")

    view_checks = (
        (
            "invalid remitter primary KPI rows",
            "SELECT COUNT(*) FROM vw_remitter_kpi_eligible "
            "WHERE primary_percentage_sum_status<>'within_rounding_tolerance' "
            "OR approved_percent NOT BETWEEN 0 AND 100 "
            "OR business_declined_percent NOT BETWEEN 0 AND 100 "
            "OR technical_declined_percent NOT BETWEEN 0 AND 100",
        ),
        (
            "invalid beneficiary primary KPI rows",
            "SELECT COUNT(*) FROM vw_beneficiary_kpi_eligible "
            "WHERE primary_percentage_sum_status<>'within_rounding_tolerance' "
            "OR approved_percent NOT BETWEEN 0 AND 100 "
            "OR business_declined_percent NOT BETWEEN 0 AND 100 "
            "OR technical_declined_percent NOT BETWEEN 0 AND 100",
        ),
        (
            "flagged reversal values entering primary KPI view",
            "SELECT COUNT(*) FROM vw_remitter_reversal_kpi_eligible "
            "WHERE JSON_CONTAINS(quality_flags, "
            "JSON_QUOTE('reversal_success_month_iqr_outlier')) "
            "OR JSON_CONTAINS(quality_flags, "
            "JSON_QUOTE('reversal_count_has_unexpected_percent_symbol'))",
        ),
    )
    for label, query in view_checks:
        cursor.execute(query)
        if int(cursor.fetchone()[0]):
            raise ValueError(label)


def load_all(cursor, remitter, beneficiary, national):
    """Load dimensions and facts in one transaction without overwriting rows."""
    reversal_review_periods = reversal_month_outliers(remitter)
    months = pd.concat([
        remitter[[
            "reporting_period", "reporting_date", "calendar_year",
            "calendar_month", "financial_year", "financial_quarter",
        ]],
        national[[
            "reporting_period", "reporting_date", "calendar_year",
            "calendar_month", "financial_year", "financial_quarter",
        ]],
    ]).drop_duplicates("reporting_period").sort_values("reporting_period")
    for _, row in months.iterrows():
        ensure_month(cursor, row)

    inserted = CounterLike()
    role_frames = (("remitter", remitter), ("beneficiary", beneficiary))
    for role, frame in role_frames:
        for _, row in frame.iterrows():
            bank_id = ensure_bank(cursor, role, row)
            columns, parameters = (
                remitter_parameters(row, bank_id, reversal_review_periods)
                if role == "remitter"
                else beneficiary_parameters(row, bank_id)
            )
            table = (
                "fact_remitter_performance"
                if role == "remitter"
                else "fact_beneficiary_performance"
            )
            result = insert_if_identical(
                cursor,
                table,
                ("month_key", "bank_id"),
                columns,
                parameters,
            )
            inserted[table + "_" + result] += 1

    for _, row in national.iterrows():
        columns, parameters = national_parameters(row)
        result = insert_if_identical(
            cursor,
            "fact_national_monthly_statistics",
            ("month_key",),
            columns,
            parameters,
        )
        inserted["fact_national_monthly_statistics_" + result] += 1
    return inserted


class CounterLike(dict):
    """Small dependency-free counter for insert/replay totals."""

    def __missing__(self, key):
        return 0


def main():
    """Run a conflict-safe, transactional MySQL load and consolidated checks."""
    connector = load_mysql_connector()
    config = required_environment()
    hash_count = verify_raw_manifest()
    remitter, beneficiary, national = read_cleaned_csvs()

    connection = connector.connect(**config)
    try:
        connection.start_transaction()
        cursor = connection.cursor()
        require_schema_and_views(cursor)
        inserted = load_all(cursor, remitter, beneficiary, national)
        validate_database(cursor)
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()

    print("MySQL ingestion validation: PASS")
    print("Database: {}".format(EXPECTED_DATABASE))
    print("Source hashes verified: {}".format(hash_count))
    print("Fact counts: {}".format(EXPECTED_COUNTS))
    print("Inserted/replayed rows: {}".format(dict(inserted)))
    print("Credentials were read from environment variables, not printed.")


if __name__ == "__main__":
    main()
