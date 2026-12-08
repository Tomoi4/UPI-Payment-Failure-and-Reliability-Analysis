"""Acquire and validate the approved, commit-pinned UPI bank datasets."""

import csv
import hashlib
import json
import sys
import time
import urllib.error
import urllib.request
from collections import Counter, defaultdict
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
COMMIT = "714f6a6dfbe2d8895755fbbe86b4a03a78aaed04"
ARCHIVE_BASE = (
    "https://raw.githubusercontent.com/MuhamedRezin/"
    "upi-payment-failure-economics/" + COMMIT + "/data/raw/"
)
ARCHIVE_MANIFEST_URL = ARCHIVE_BASE + "_manifest.json"
OFFICIAL_URL = "https://www.npci.org.in/what-we-do/upi/upi-ecosystem-statistics"
TIMEOUT_SECONDS = 30
REQUEST_PAUSE_SECONDS = 0.15

ROLE_FIELDS = {
    "remitter": {
        "member": "upi_remitter_banks",
        "metrics": (
            "total_volume_in_mn",
            "approved_percent",
            "bd_percent",
            "td_percent",
            "total_debit_reversal_count_in_mn",
            "debit_reversal_success_percent",
        ),
    },
    "beneficiary": {
        "member": "upi_beneficiary_banks",
        "metrics": (
            "total_volume_in_mn",
            "approved_percent",
            "bd_percent",
            "td_percent",
            "deemed_approved_percent",
        ),
    },
}

MONTH_NAMES = (
    "Jan", "Feb", "Mar", "Apr", "May", "Jun",
    "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
)

REFERENCE_VALUES = (
    {
        "role": "remitter",
        "member": "State Bank of India",
        "expected": {
            "total_volume_in_mn": "5368.74",
            "approved_percent": "93.66",
            "bd_percent": "5.92",
            "td_percent": "0.42",
            "total_debit_reversal_count_in_mn": "14.51",
            "debit_reversal_success_percent": "97.89",
        },
    },
    {
        "role": "remitter",
        "member": "HDFC Bank Ltd.",
        "expected": {
            "total_volume_in_mn": "1581.09",
            "approved_percent": "95.37",
            "bd_percent": "4.63",
            "td_percent": "0.01",
            "total_debit_reversal_count_in_mn": "3.51",
            "debit_reversal_success_percent": "98.73",
        },
    },
    {
        "role": "beneficiary",
        "member": "Yes Bank Ltd.",
        "expected": {
            "total_volume_in_mn": "8090.56",
            "approved_percent": "99.95",
            "bd_percent": "0.00",
            "td_percent": "0.04",
            "deemed_approved_percent": "0.00",
        },
    },
    {
        "role": "beneficiary",
        "member": "State Bank of India",
        "expected": {
            "total_volume_in_mn": "2060.53",
            "approved_percent": "99.53",
            "bd_percent": "0.16",
            "td_percent": "0.31",
            "deemed_approved_percent": "0.11",
        },
    },
)

MANIFEST_COLUMNS = (
    "File name",
    "Dataset type",
    "Reporting period",
    "Original publisher",
    "Official source URL",
    "Archive download URL",
    "Archive commit",
    "Acquisition date",
    "SHA-256 hash",
    "Expected row count",
    "Actual row count",
    "Validation status",
)


def reporting_months():
    """Return all approved reporting months, including both endpoints."""
    months = []
    year, month = 2024, 4
    while (year, month) <= (2026, 3):
        months.append((year, month))
        month += 1
        if month == 13:
            year += 1
            month = 1
    return months


def sha256_bytes(contents):
    """Return the SHA-256 digest of the original file bytes."""
    return hashlib.sha256(contents).hexdigest()


def request_bytes(url):
    """Fetch one URL with a timeout and a descriptive user agent."""
    request = urllib.request.Request(
        url,
        headers={"User-Agent": "UPI-Payment-Analytics-Phase1C/1.0"},
    )
    with urllib.request.urlopen(request, timeout=TIMEOUT_SECONDS) as response:
        return response.read()


def load_archive_manifest(issues):
    """Read the pinned archive manifest as the expected-row-count reference."""
    try:
        payload = request_bytes(ARCHIVE_MANIFEST_URL)
        manifest = json.loads(payload)
        if not isinstance(manifest, list):
            raise ValueError("archive manifest is not a JSON list")
        return {
            entry["file"]: entry["rows"]
            for entry in manifest
            if isinstance(entry, dict)
            and isinstance(entry.get("file"), str)
            and isinstance(entry.get("rows"), int)
        }
    except (urllib.error.URLError, TimeoutError, json.JSONDecodeError, ValueError, KeyError) as error:
        issues.append("Could not read the pinned archive manifest: {}".format(error))
        return {}


def decode_json(contents, filename):
    """Parse JSON without changing the bytes that will be retained on disk."""
    try:
        return json.loads(contents)
    except (UnicodeDecodeError, json.JSONDecodeError) as error:
        raise ValueError("invalid JSON response for {}: {}".format(filename, error))


def acquire_file(filename, destination):
    """Reuse an existing file or save a valid JSON response without overwriting."""
    if destination.exists():
        return destination.read_bytes(), "reused-existing-file"

    url = ARCHIVE_BASE + filename
    try:
        contents = request_bytes(url)
    except urllib.error.HTTPError as error:
        return None, "HTTP {}: {}".format(error.code, error.reason)
    except (urllib.error.URLError, TimeoutError, OSError) as error:
        return None, "request failed: {}".format(error)

    try:
        decode_json(contents, filename)
    except ValueError as error:
        return None, str(error)

    destination.parent.mkdir(parents=True, exist_ok=True)
    try:
        with destination.open("xb") as output:
            output.write(contents)
    except FileExistsError:
        return destination.read_bytes(), "file appeared during download; reused without overwrite"
    except OSError as error:
        return None, "could not save response: {}".format(error)

    time.sleep(REQUEST_PAUSE_SECONDS)
    return contents, "downloaded"


def parse_decimal(value):
    """Read a displayed metric for validation only; never rewrite source values."""
    if value is None or isinstance(value, bool):
        raise InvalidOperation
    text = str(value).strip().replace(",", "")
    if text.endswith("%"):
        text = text[:-1].strip()
    return Decimal(text)


def validate_dataset(contents, filename, role, year, month, expected_rows):
    """Check structure, reporting period, role, values and duplicate members."""
    issues = []
    missing_values = Counter()
    unexpected_values = []
    schema_signatures = Counter()
    duplicate_members = []
    rows = []

    try:
        payload = decode_json(contents, filename)
    except ValueError as error:
        return None, {"issues": [str(error)]}

    data = payload.get("data") if isinstance(payload, dict) else None
    if not isinstance(data, dict):
        return None, {"issues": ["JSON has no object at data"]}
    results = data.get("results")
    if not isinstance(results, list):
        return None, {"issues": ["data.results is not a list"]}
    rows = results

    if payload.get("status") != 200:
        issues.append("top-level status is not 200")
    if data.get("totalCount") != len(rows):
        issues.append(
            "data.totalCount {} does not match {} result rows".format(
                data.get("totalCount"), len(rows)
            )
        )
    if expected_rows is not None and len(rows) != expected_rows:
        issues.append(
            "actual row count {} differs from archive manifest {}".format(
                len(rows), expected_rows
            )
        )

    headers = data.get("table_headers")
    header_items = headers.get("headers") if isinstance(headers, dict) else None
    if not isinstance(header_items, list):
        issues.append("data.table_headers.headers is missing or is not a list")
        header_items = []
    header_signature = tuple(
        header.get("header_key")
        for header in header_items
        if isinstance(header, dict)
    )
    header_names = set(header_signature)

    member_field = ROLE_FIELDS[role]["member"]
    required_fields = {member_field, *ROLE_FIELDS[role]["metrics"]}
    missing_header_fields = sorted(required_fields - header_names)
    if missing_header_fields:
        issues.append(
            "role-specific table header keys missing: {}".format(
                ", ".join(missing_header_fields)
            )
        )

    name_counts = Counter()
    for row_number, row in enumerate(rows, start=1):
        if not isinstance(row, dict):
            issues.append("result row {} is not an object".format(row_number))
            continue
        schema_signatures[tuple(sorted(row.keys()))] += 1
        missing_keys = required_fields - set(row)
        if missing_keys:
            issues.append(
                "row {} missing required keys: {}".format(
                    row_number, ", ".join(sorted(missing_keys))
                )
            )

        for field in row:
            if row[field] is None or row[field] == "":
                missing_values[field] += 1

        if str(row.get("type_name", "")).casefold() != role:
            issues.append(
                "row {} type_name {!r} does not match {}".format(
                    row_number, row.get("type_name"), role
                )
            )
        if str(row.get("year", "")) != str(year):
            issues.append(
                "row {} year {!r} does not match {}".format(
                    row_number, row.get("year"), year
                )
            )
        if str(row.get("month", "")).casefold() != MONTH_NAMES[month - 1].casefold():
            issues.append(
                "row {} month {!r} does not match {}".format(
                    row_number, row.get("month"), MONTH_NAMES[month - 1]
                )
            )

        member = row.get(member_field)
        if not isinstance(member, str) or not member.strip():
            unexpected_values.append(
                "{} row {} has missing or non-text member name".format(filename, row_number)
            )
        else:
            name_counts[member.strip().casefold()] += 1

        for field in ROLE_FIELDS[role]["metrics"]:
            value = row.get(field)
            if field not in row or value is None or value == "":
                continue
            try:
                number = parse_decimal(value)
                if number < 0:
                    unexpected_values.append(
                        "{} row {} has negative {}={!r}".format(
                            filename, row_number, field, value
                        )
                    )
                if field.endswith("_percent") and not Decimal("0") <= number <= Decimal("100"):
                    unexpected_values.append(
                        "{} row {} has out-of-range {}={!r}".format(
                            filename, row_number, field, value
                        )
                    )
            except (InvalidOperation, ValueError):
                unexpected_values.append(
                    "{} row {} has non-numeric {}={!r}".format(
                        filename, row_number, field, value
                    )
                )

    duplicate_members = sorted(name for name, count in name_counts.items() if count > 1)
    if duplicate_members:
        issues.append(
            "duplicate member names: {}".format(", ".join(duplicate_members))
        )
    if len(schema_signatures) > 1:
        issues.append(
            "within-file record schema varies across {} row-key structures".format(
                len(schema_signatures)
            )
        )

    return rows, {
        "issues": issues,
        "missing_values": missing_values,
        "unexpected_values": unexpected_values,
        "schema_signatures": schema_signatures,
        "header_signature": header_signature,
        "duplicate_members": duplicate_members,
    }


def compare_references(rows_by_file, comparison_results):
    """Compare four specified August 2025 records without rounding source values."""
    for reference in REFERENCE_VALUES:
        role = reference["role"]
        filename = "ecosystem_{}_2025-08.json".format(role)
        rows = rows_by_file.get(filename)
        if rows is None:
            comparison_results.append(
                "{} {}: NOT COMPARED (August 2025 file unavailable)".format(
                    role, reference["member"]
                )
            )
            continue

        member_field = ROLE_FIELDS[role]["member"]
        matches = [
            row for row in rows
            if isinstance(row, dict)
            and str(row.get(member_field, "")).casefold()
            == reference["member"].casefold()
        ]
        if len(matches) != 1:
            comparison_results.append(
                "{} {}: FAIL (found {} matching member rows)".format(
                    role, reference["member"], len(matches)
                )
            )
            continue

        row = matches[0]
        differences = []
        for field, expected_text in reference["expected"].items():
            try:
                actual = parse_decimal(row.get(field))
                expected = Decimal(expected_text)
            except (InvalidOperation, ValueError):
                differences.append("{}={!r}".format(field, row.get(field)))
                continue
            if actual != expected:
                differences.append(
                    "{} actual={!s}, expected={!s}".format(field, actual, expected)
                )
        if differences:
            comparison_results.append(
                "{} {}: FAIL ({})".format(
                    role, reference["member"], "; ".join(differences)
                )
            )
        else:
            comparison_results.append(
                "{} {}: PASS (all {} supplied values match)".format(
                    role, reference["member"], len(reference["expected"])
                )
            )


def write_source_manifest(path, rows):
    """Write one provenance row for every expected dataset and found workbook."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8") as output:
        writer = csv.DictWriter(output, fieldnames=MANIFEST_COLUMNS)
        writer.writeheader()
        writer.writerows(rows)


def build_verification_report(path, report):
    """Write observed coverage and validation outcomes for this acquisition run."""
    lines = [
        "# Phase 1C data verification",
        "",
        "Acquisition and validation run date: {}.".format(report["date"]),
        "",
        "## Provenance and scope",
        "",
        "- Original publisher: National Payments Corporation of India (NPCI).",
        "- Official source: {}.".format(OFFICIAL_URL),
        "- Historical archive: `MuhamedRezin/upi-payment-failure-economics`, "
        "commit `{}`.".format(COMMIT),
        "- Archive manifest: `data/raw/_manifest.json` at the pinned commit, "
        "retrieved for expected row counts only; it is not copied into the workspace.",
        "- Requested coverage: April 2024 through March 2026 inclusive.",
        "- Direct NPCI live-page access during this run: {}.".format(
            report["official_access"]
        ),
        "- No raw source data was transformed, rounded, filled, or replaced.",
        "",
        "## Acquisition and coverage",
        "",
        "- Expected ecosystem files: 48 (24 months for each role).",
        "- Downloaded during this run: {}.".format(report["downloaded"]),
        "- Reused existing files without overwrite: {}.".format(report["reused"]),
        "- Available ecosystem files: {}.".format(report["available"]),
        "- Missing / failed ecosystem files: {}.".format(report["failed"]),
        "- Remitter: {} files, {} records, {} distinct reporting months "
        "({} through {}).".format(
            report["role_files"]["remitter"],
            report["role_rows"]["remitter"],
            len(report["role_months"]["remitter"]),
            report["role_months"]["remitter"][0]
            if report["role_months"]["remitter"] else "none",
            report["role_months"]["remitter"][-1]
            if report["role_months"]["remitter"] else "none",
        ),
        "- Beneficiary: {} files, {} records, {} distinct reporting months "
        "({} through {}).".format(
            report["role_files"]["beneficiary"],
            report["role_rows"]["beneficiary"],
            len(report["role_months"]["beneficiary"]),
            report["role_months"]["beneficiary"][0]
            if report["role_months"]["beneficiary"] else "none",
            report["role_months"]["beneficiary"][-1]
            if report["role_months"]["beneficiary"] else "none",
        ),
        "- Expected archive rows for a complete period: {} remitter and {} "
        "beneficiary records.".format(
            report["expected_role_rows"]["remitter"],
            report["expected_role_rows"]["beneficiary"],
        ),
        "- Actual row totals: {} remitter and {} beneficiary records.".format(
            report["role_rows"]["remitter"], report["role_rows"]["beneficiary"]
        ),
        "",
        "## Schema, missing values and duplicates",
        "",
        "- Record-key structures seen per role: {}.".format(
            "; ".join(report["schemas"]) if report["schemas"] else "none"
        ),
        "- Missing / null / empty cells: {}.".format(
            "; ".join(
                "{}={}".format(field, count)
                for field, count in sorted(report["missing_values"].items())
            ) or "none observed"
        ),
        "- Duplicate member records: {}.".format(
            "; ".join(report["duplicates"]) if report["duplicates"] else "none observed"
        ),
        "- Unexpected values: {}.".format(
            "{} flagged".format(len(report["unexpected_values"]))
            if report["unexpected_values"] else "none flagged by the basic checks"
        ),
    ]

    if report["unexpected_values"]:
        lines.extend(["", "Examples:"])
        lines.extend("- `{}`".format(value) for value in report["unexpected_values"][:30])

    lines.extend(["", "## August 2025 reference comparison", ""])
    lines.extend("- {}".format(result) for result in report["references"])
    lines.append(
        "- These are comparisons to the four values supplied for this task; "
        "they are not independent live NPCI verification."
    )

    lines.extend(["", "## National statistics workbooks", ""])
    if report["workbooks"]:
        lines.append(
            "- Workbooks found and hashed: {}. See `source_manifest.csv` for "
            "file names, hashes, and the supplied official source.".format(
                ", ".join(report["workbooks"])
            )
        )
        lines.append(
            "- Manually downloaded source URLs and workbook row counts were not "
            "independently established in this run."
        )
    else:
        lines.append(
            "- No Excel workbook was present in `data/raw/national`; no workbook "
            "was invented, substituted, or marked as acquired."
        )

    lines.extend([
        "",
        "## Validation issues",
        "",
    ])
    if report["issues"]:
        lines.extend("- {}".format(issue) for issue in report["issues"])
    else:
        lines.append("- No acquisition or structural validation issues recorded.")

    lines.extend([
        "",
        "## Coverage and interpretation limitations",
        "",
        "- The archive contains NPCI Top 50 member tables only; banks outside each "
        "monthly top 50 are absent. Membership and ranking can change by month, "
        "so this is not a complete or necessarily stable bank panel.",
        "- These are aggregated bank-level metrics, not transaction-level records. "
        "They do not identify individual payments, failure causes, customer "
        "attributes, or enough detail to infer causation.",
        "- Values and displayed precision are retained as published in the "
        "archived JSON; the acquisition stage does not normalize or interpret them.",
        "- Redistribution permissions for the archived files have not been "
        "verified. No open-data license is claimed.",
        "",
        "The source manifest is `source_manifest.csv`. Phase 2 work (cleaning, "
        "database development, or analysis) has not been started.",
        "",
    ])
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text("\n".join(lines), encoding="utf-8")


def main():
    """Acquire the approved files, validate them, and write provenance outputs."""
    acquisition_date = date.today().isoformat()
    raw_root = ROOT / "data" / "raw"
    for folder in ("remitter", "beneficiary", "national"):
        (raw_root / folder).mkdir(parents=True, exist_ok=True)

    issues = []
    archive_rows = load_archive_manifest(issues)
    manifest_rows = []
    rows_by_file = {}
    role_rows = Counter()
    role_files = Counter()
    role_months = defaultdict(set)
    schema_by_role = defaultdict(Counter)
    header_schema_by_role = defaultdict(Counter)
    missing_values = Counter()
    unexpected_values = []
    duplicates = []
    downloaded = 0
    reused = 0
    failed = 0
    available = 0

    for year, month in reporting_months():
        period = "{}-{:02d}".format(year, month)
        for role in ("remitter", "beneficiary"):
            filename = "ecosystem_{}_{}.json".format(role, period)
            destination = raw_root / role / filename
            expected_rows = archive_rows.get(filename)
            contents, acquisition_status = acquire_file(
                filename, destination
            )
            if contents is None:
                failed += 1
                status = "acquisition_failed: {}".format(acquisition_status)
                issues.append("{}: {}".format(filename, acquisition_status))
                actual_rows = ""
                file_hash = ""
            else:
                available += 1
                if acquisition_status == "downloaded":
                    downloaded += 1
                else:
                    reused += 1
                file_hash = sha256_bytes(contents)
                rows, validation = validate_dataset(
                    contents, filename, role, year, month, expected_rows
                )
                if rows is None:
                    status = "validation_failed: " + "; ".join(validation["issues"])
                    issues.extend("{}: {}".format(filename, issue)
                                  for issue in validation["issues"])
                    actual_rows = ""
                else:
                    rows_by_file[filename] = rows
                    actual_rows = len(rows)
                    role_rows[role] += len(rows)
                    role_files[role] += 1
                    role_months[role].add(period)
                    for signature, count in validation["schema_signatures"].items():
                        schema_by_role[role][signature] += count
                    header_schema_by_role[role][validation["header_signature"]] += 1
                    missing_values.update(validation["missing_values"])
                    unexpected_values.extend(validation["unexpected_values"])
                    issues.extend(validation["unexpected_values"])
                    duplicates.extend(
                        "{}: {}".format(filename, member)
                        for member in validation["duplicate_members"]
                    )
                    issues.extend(
                        "{}: {}".format(filename, issue)
                        for issue in validation["issues"]
                    )
                    status = (
                        "valid"
                        if not validation["issues"] and not validation["unexpected_values"]
                        else "validation_issues"
                    )
                    if acquisition_status != "downloaded":
                        status += "; " + acquisition_status

            manifest_rows.append({
                "File name": filename,
                "Dataset type": "{} bank performance".format(role),
                "Reporting period": period,
                "Original publisher": "National Payments Corporation of India (NPCI)",
                "Official source URL": OFFICIAL_URL,
                "Archive download URL": ARCHIVE_BASE + filename,
                "Archive commit": COMMIT,
                "Acquisition date": acquisition_date,
                "SHA-256 hash": file_hash,
                "Expected row count": expected_rows if expected_rows is not None else "",
                "Actual row count": actual_rows,
                "Validation status": status,
            })

    references = []
    compare_references(rows_by_file, references)
    issues.extend(
        "Reference comparison: {}".format(result)
        for result in references
        if "FAIL" in result or "NOT COMPARED" in result
    )

    national_dir = raw_root / "national"
    workbook_paths = sorted(
        path for path in national_dir.iterdir()
        if path.is_file() and path.suffix.casefold() in {".xls", ".xlsx", ".xlsm"}
    )
    workbook_names = []
    for workbook in workbook_paths:
        workbook_names.append(workbook.name)
        manifest_rows.append({
            "File name": workbook.name,
            "Dataset type": "National statistics workbook",
            "Reporting period": "Not assessed",
            "Original publisher": "National Payments Corporation of India (NPCI)",
            "Official source URL": OFFICIAL_URL,
            "Archive download URL": "",
            "Archive commit": "",
            "Acquisition date": "Not recorded (pre-existing workbook)",
            "SHA-256 hash": sha256_bytes(workbook.read_bytes()),
            "Expected row count": "",
            "Actual row count": "Not assessed",
            "Validation status": "found; source URL and workbook structure not verified",
        })

    write_source_manifest(ROOT / "docs" / "source_manifest.csv", manifest_rows)

    expected_role_rows = {
        role: sum(
            archive_rows.get(
                "ecosystem_{}_{}.json".format(role, period), 0
            )
            for year, month in reporting_months()
            for period in ["{}-{:02d}".format(year, month)]
        )
        for role in ("remitter", "beneficiary")
    }
    schemas = []
    for role in ("remitter", "beneficiary"):
        signatures = schema_by_role[role]
        header_signatures = header_schema_by_role[role]
        schemas.append(
            "{}: {} record-key structure(s), {} table-header structure(s)".format(
                role, len(signatures), len(header_signatures)
            )
        )
        if len(signatures) > 1:
            issues.append(
                "{}: schema differences observed in record keys across months".format(role)
            )
        if len(header_signatures) > 1:
            issues.append(
                "{}: schema differences observed in table-header keys across months".format(
                    role
                )
            )

    official_access = "not verified (the supplied official page returned HTTP 403)"
    report = {
        "date": acquisition_date,
        "official_access": official_access,
        "downloaded": downloaded,
        "reused": reused,
        "available": available,
        "failed": failed,
        "role_rows": role_rows,
        "role_files": role_files,
        "role_months": {
            role: sorted(role_months[role]) for role in ("remitter", "beneficiary")
        },
        "expected_role_rows": expected_role_rows,
        "schemas": schemas,
        "missing_values": missing_values,
        "unexpected_values": unexpected_values,
        "duplicates": duplicates,
        "references": references,
        "workbooks": workbook_names,
        "issues": issues,
    }
    build_verification_report(ROOT / "docs" / "data_verification.md", report)

    print("Acquisition date: {}".format(acquisition_date))
    print(
        "Ecosystem files: {} downloaded, {} reused, {} available, {} failed".format(
            downloaded, reused, available, failed
        )
    )
    print(
        "Rows: {} remitter and {} beneficiary".format(
            role_rows["remitter"], role_rows["beneficiary"]
        )
    )
    print("Reference comparisons:")
    for result in references:
        print("  " + result)
    print("National workbooks found: {}".format(len(workbook_paths)))
    print("Validation issues: {}".format(len(issues)))
    if issues:
        print("See docs/data_verification.md for the issue list.")
    return 1 if failed or issues else 0


if __name__ == "__main__":
    sys.exit(main())
