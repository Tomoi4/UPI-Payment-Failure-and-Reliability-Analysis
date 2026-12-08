"""Apply the documented DAX model and PBIR layouts to the existing PBIP project."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import textwrap
import uuid
from pathlib import Path
from typing import Any


ROOT = Path(__file__).resolve().parents[1]
MODEL = ROOT / "reports" / "upi_reliability.SemanticModel" / "definition"
REPORT = ROOT / "reports" / "upi_reliability.Report" / "definition"
MEASURE_DOC = ROOT / "powerbi" / "dax_measures.md"
MEASURE_TABLE = MODEL / "tables" / "_Measures.tmdl"
REPORT_SCHEMA = (
    "https://developer.microsoft.com/json-schemas/fabric/item/report/"
    "definition/visualContainer/2.13.0/schema.json"
)
PAGE_SCHEMA = (
    "https://developer.microsoft.com/json-schemas/fabric/item/report/"
    "definition/page/2.1.0/schema.json"
)
PAGES_SCHEMA = (
    "https://developer.microsoft.com/json-schemas/fabric/item/report/"
    "definition/pagesMetadata/1.1.0/schema.json"
)
MONTH_PAGE_ID = "395d4c8dabf2f7e81a5d"


def stable_id(value: str) -> str:
    return hashlib.sha256(value.encode("utf-8")).hexdigest()[:20]


def lineage_id(value: str) -> str:
    return str(uuid.uuid5(uuid.NAMESPACE_URL, f"upi-payment-analytics:{value}"))


def parse_documented_dax() -> tuple[list[tuple[str, str]], dict[str, list[str]]]:
    text = MEASURE_DOC.read_text(encoding="utf-8")
    blocks = re.findall(r"```DAX\s*\n(.*?)\n```", text, flags=re.IGNORECASE | re.DOTALL)
    declarations: list[tuple[str, str]] = []
    columns: dict[str, list[str]] = {}
    declaration_pattern = re.compile(r"^([A-Za-z][A-Za-z0-9 _().%-]*)\s*=\s*$")

    for block in blocks:
        lines = block.splitlines()
        starts: list[tuple[int, str]] = []
        for index, line in enumerate(lines):
            candidate = line.strip()
            match = declaration_pattern.fullmatch(candidate)
            if not match:
                continue
            name = match.group(1).strip()
            if name.upper().startswith("VAR "):
                continue
            starts.append((index, name))

        for position, (start, name) in enumerate(starts):
            end = starts[position + 1][0] if position + 1 < len(starts) else len(lines)
            body_lines = lines[start + 1 : end]
            body = "\n".join(
                line for line in body_lines if not line.lstrip().startswith("--")
            ).strip()
            if not body:
                raise ValueError(f"Empty DAX expression for {name}")
            if name == "primary_kpi_eligible":
                table = (
                    "fact_remitter_performance"
                    if "fact_remitter_performance[" in body
                    else "fact_beneficiary_performance"
                )
                columns.setdefault(table, []).append(body)
            else:
                declarations.append((name, body))

    names = [name for name, _ in declarations]
    if len(names) != len(set(names)):
        duplicates = sorted({name for name in names if names.count(name) > 1})
        raise ValueError(f"Duplicate documented measure names: {duplicates}")
    if len(declarations) != 67:
        raise ValueError(
            f"Expected 67 documented measures, found {len(declarations)}"
        )
    if set(columns) != {"fact_remitter_performance", "fact_beneficiary_performance"}:
        raise ValueError("Both role-specific primary KPI columns must be documented")
    return declarations, columns


def measure_format(name: str) -> str:
    if name.endswith(("(Mn)", "(Crore)")):
        return "#,##0.00"
    if name.endswith("(pp)"):
        return '0.00" pp"'
    if (
        name.endswith((" Rows", " Months", " Exceptions", " Source Values", " Bank Order"))
        or "Rank (" in name
        or "Missing Reversal" in name
        or name == "Total Source Observations"
    ):
        return "#,##0"
    if name.endswith("Growth") or "Coverage" in name or "Contribution %" in name:
        return "0.00%"
    if any(token in name for token in ("Approval", "Decline", "Success", "Benchmark")):
        return '0.00"%"'
    return "#,##0.00"


def measure_folder(name: str) -> str:
    if name.startswith("National"):
        return "National"
    if name.startswith("Total "):
        return "Data Quality"
    role = "Remitter" if name.startswith("Remitter") or "Reversal" in name else "Beneficiary"
    if "Estimated" in name:
        section = "Estimates"
    elif any(token in name for token in ("Rank", "Coverage", "Benchmark", "Top 50", "Contribution", "Reporting Months")):
        section = "Bank Performance"
    elif "Reversal" in name or "KPI Difference" in name:
        section = "Debit Reversals"
    elif any(token in name for token in ("Excluded", "Exception", "Source Values", "Missing")):
        section = "Data Quality"
    else:
        section = "Primary KPIs"
    return f"{role}\\{section}"


def update_measure_table(measures: list[tuple[str, str]]) -> None:
    text = MEASURE_TABLE.read_text(encoding="utf-8")
    placeholder_at = text.index("\n\tcolumn Placeholder")
    existing_match = re.search(
        r"(?ms)^\tmeasure 'National UPI Volume \(Mn\)' =.*?(?=^\tmeasure |^\tcolumn Placeholder)",
        text,
    )
    if not existing_match:
        raise ValueError("Existing National UPI Volume (Mn) measure is missing")

    existing = existing_match.group(0)
    if "formatString:" not in existing:
        existing = existing.replace(
            "\n\t\tlineageTag:",
            '\n\t\tdisplayFolder: National\n\t\tformatString: #,##0.00\n\t\tlineageTag:',
            1,
        )
    existing = existing.rstrip() + "\n"
    generated: list[str] = []
    for name, expression in measures:
        if name == "National UPI Volume (Mn)":
            continue
        body = "\n".join(f"\t\t\t{line}" if line else "" for line in expression.splitlines())
        generated.append(
            f"\tmeasure '{name}' =\n"
            f"{body}\n"
            f"\t\tdisplayFolder: {measure_folder(name)}\n"
            f"\t\tformatString: {measure_format(name)}\n"
            f"\t\tlineageTag: {lineage_id('measure:' + name)}\n"
        )

    prefix = text[: existing_match.start()]
    rebuilt = prefix + existing + "\n" + "\n".join(generated)
    MEASURE_TABLE.write_text(rebuilt + text[placeholder_at:], encoding="utf-8")


def update_raw_columns_and_partitions() -> int:
    changed = 0
    for path in (MODEL / "tables").glob("*.tmdl"):
        text = path.read_text(encoding="utf-8")
        original = text
        column_pattern = re.compile(
            r"(?ms)^\tcolumn ([A-Za-z0-9_]+_raw)\n(.*?)(?=^\t(?:column |partition ))"
        )

        def normalize_column(match: re.Match[str]) -> str:
            nonlocal changed
            name, body = match.group(1), match.group(2)
            body = re.sub(r"(?m)^\t\tdataType: (?:int64|double|decimal)\s*$", "\t\tdataType: string", body)
            body = re.sub(r"(?m)^\t\tformatString: .*\n", "", body)
            body = re.sub(r"(?m)^\t\tsummarizeBy: sum\s*$", "\t\tsummarizeBy: none", body)
            body = re.sub(r"(?m)^\t\tannotation PBI_FormatHint = \{.*\}\n", "", body)
            if body != match.group(2):
                changed += 1
            return f"\tcolumn {name}\n{body}"

        text = column_pattern.sub(normalize_column, text)
        text = re.sub(
            r'(\{"([A-Za-z0-9_]+_raw)",\s*)([^}]+)(\})',
            r"\1type text\4",
            text,
        )
        if text != original:
            path.write_text(text, encoding="utf-8")
    return changed


def add_eligibility_columns(columns: dict[str, list[str]]) -> None:
    for table, expressions in columns.items():
        if len(expressions) != 1:
            raise ValueError(f"Expected one eligibility formula for {table}")
        path = MODEL / "tables" / f"{table}.tmdl"
        text = path.read_text(encoding="utf-8")
        text, removed = re.subn(
            r"(?ms)^\tcolumn primary_kpi_eligible(?:\s*=\s*)?.*?"
            r"(?=^\t(?:column |partition ))",
            "",
            text,
        )
        partition_at = text.index("\n\tpartition ")
        body = "\n".join(f"\t\t\t{line}" if line else "" for line in expressions[0].splitlines())
        column = (
            "\n\tcolumn primary_kpi_eligible =\n"
            f"{body}\n"
            "\t\tdataType: int64\n"
            "\t\tformatString: 0\n"
            f"\t\tlineageTag: {lineage_id('column:' + table + ':primary_kpi_eligible')}\n"
            "\t\tsummarizeBy: none\n"
        )
        path.write_text(text[:partition_at] + column + text[partition_at:], encoding="utf-8")
        if removed > 1:
            print(f"Removed {removed - 1} duplicate {table}.primary_kpi_eligible declarations.")


def field(table: str, column: str, is_measure: bool = False) -> dict[str, Any]:
    kind = "Measure" if is_measure else "Column"
    return {
        "field": {
            kind: {
                "Expression": {"SourceRef": {"Entity": table}},
                "Property": column,
            }
        },
        "queryRef": f"{table}.{column}",
        "nativeQueryRef": column,
        "active": True,
    }


def role_projections(items: list[tuple[str, str, str]]) -> dict[str, Any]:
    roles: dict[str, Any] = {}
    for role, table, column in items:
        is_measure = table == "_Measures"
        roles.setdefault(role, {"projections": []})["projections"].append(
            field(table, column, is_measure=is_measure)
        )
    return roles


def visual(
    page_id: str,
    key: str,
    visual_type: str,
    roles: list[tuple[str, str, str]],
    position: tuple[int, int, int, int],
    title: str,
    sort: tuple[str, str, str] | None = None,
) -> tuple[str, dict[str, Any]]:
    visual_id = (
        "b0a0595e493efccf5358"
        if page_id == MONTH_PAGE_ID and key == "national-volume"
        else stable_id(f"{page_id}:{key}")
    )
    query: dict[str, Any] = {"queryState": role_projections(roles)}
    if sort:
        sort_table, sort_measure, direction = sort
        query["sortDefinition"] = {
            "sort": [
                {
                    "field": {
                        "Measure": {
                            "Expression": {"SourceRef": {"Entity": sort_table}},
                            "Property": sort_measure,
                        }
                    },
                    "direction": direction,
                }
            ],
            "isDefaultSort": True,
        }
    x, y, width, height = position
    visual_definition: dict[str, Any] = {
        "visualType": visual_type,
        "query": query,
        "drillFilterOtherVisuals": True,
        "visualContainerObjects": {
            "title": [
                {
                    "properties": {
                        "text": {
                            "expr": {
                                "Literal": {
                                    "Value": "'" + title.replace("'", "''") + "'"
                                }
                            }
                        },
                        "show": {"expr": {"Literal": {"Value": "true"}}},
                        "titleWrap": {"expr": {"Literal": {"Value": "true"}}},
                    }
                }
            ]
        },
    }
    if visual_type == "card":
        visual_definition["objects"] = {
            "categoryLabels": [
                {"properties": {"show": {"expr": {"Literal": {"Value": "false"}}}}}
            ]
        }
    obj = {
        "$schema": REPORT_SCHEMA,
        "name": visual_id,
        "position": {
            "x": x,
            "y": y,
            "z": 0,
            "height": height,
            "width": width,
            "tabOrder": 0,
        },
        "visual": visual_definition,
        "howCreated": "Default",
    }
    return visual_id, obj


def measure_role(name: str, role: str = "Y") -> tuple[str, str, str]:
    return (role, "_Measures", name)


def column_role(table: str, name: str, role: str = "Category") -> tuple[str, str, str]:
    return (role, table, name)


def card(key: str, measure_name: str, position: tuple[int, int, int, int], page_id: str) -> tuple[str, dict[str, Any]]:
    return visual(page_id, key, "card", [measure_role(measure_name, "Values")], position, measure_name)


def chart(
    page_id: str,
    key: str,
    chart_type: str,
    category: tuple[str, str, str],
    measures: list[str],
    position: tuple[int, int, int, int],
    sort: tuple[str, str, str] | None = None,
) -> tuple[str, dict[str, Any]]:
    roles = [category] + [measure_role(name) for name in measures]
    title = key.replace("-", " ").title()
    if len(measures) == 1 and measures[0] not in title:
        title = f"{title} - {measures[0]}"
    return visual(page_id, key, chart_type, roles, position, title, sort)


def table_visual(
    page_id: str,
    key: str,
    fields: list[tuple[str, str, str]],
    position: tuple[int, int, int, int],
) -> tuple[str, dict[str, Any]]:
    return visual(
        page_id,
        key,
        "tableEx",
        [("Values", table, name) for _, table, name in fields],
        position,
        key.replace("-", " ").title(),
    )


def slicer(
    page_id: str,
    key: str,
    table: str,
    column: str,
    position: tuple[int, int, int, int],
) -> tuple[str, dict[str, Any]]:
    return visual(
        page_id,
        key,
        "slicer",
        [column_role(table, column, "Values")],
        position,
        f"Filter: {column.replace('_', ' ').title()}",
    )


def matrix_visual(
    page_id: str,
    key: str,
    rows: list[tuple[str, str]],
    measures: list[str],
    position: tuple[int, int, int, int],
) -> tuple[str, dict[str, Any]]:
    roles = [("Rows", table, column) for table, column in rows]
    roles += [measure_role(name, "Values") for name in measures]
    return visual(page_id, key, "matrix", roles, position, key.replace("-", " ").title())


def textbox(
    page_id: str,
    key: str,
    text: str,
    position: tuple[int, int, int, int],
) -> tuple[str, dict[str, Any]]:
    visual_id = stable_id(f"{page_id}:{key}")
    x, y, width, height = position
    return visual_id, {
        "$schema": REPORT_SCHEMA,
        "name": visual_id,
        "position": {
            "x": x,
            "y": y,
            "z": 0,
            "height": height,
            "width": width,
            "tabOrder": 0,
        },
        "visual": {
            "visualType": "textbox",
            "objects": {
                "general": [
                    {
                        "properties": {
                            "paragraphs": [
                                {
                                    "textRuns": [
                                        {
                                            "value": text,
                                            "textStyle": {
                                                "fontFamily": "'Segoe UI', wf_segoe-ui_normal, helvetica, arial, sans-serif",
                                                "fontSize": "11pt",
                                                "color": "#17365D",
                                            },
                                        }
                                    ]
                                }
                            ]
                        }
                    }
                ]
            },
            "visualContainerObjects": {
                "title": [
                    {"properties": {"show": {"expr": {"Literal": {"Value": "false"}}}}}
                ],
                "background": [
                    {"properties": {"show": {"expr": {"Literal": {"Value": "false"}}}}}
                ],
                "border": [
                    {"properties": {"show": {"expr": {"Literal": {"Value": "false"}}}}}
                ],
            },
            "drillFilterOtherVisuals": True,
        },
        "howCreated": "Default",
    }


def build_pages() -> tuple[list[dict[str, Any]], dict[str, list[tuple[str, dict[str, Any]]]]]:
    pages = [
        ("exec_overview", "Executive Overview", MONTH_PAGE_ID),
        ("transaction_reliability", "Transaction Reliability", stable_id("page:transaction_reliability")),
        ("bank_performance", "Bank Performance", stable_id("page:bank_performance")),
        ("debit_reversals", "Debit Reversal Analysis", stable_id("page:debit_reversals")),
        ("data_quality", "Data Quality and Coverage", stable_id("page:data_quality")),
    ]
    report_pages: dict[str, list[tuple[str, dict[str, Any]]]] = {}

    page_id = pages[0][2]
    items = [
        slicer(page_id, "month-slicer", "dim_month", "month_key", (24, 20, 430, 120)),
        slicer(page_id, "financial-year-slicer", "dim_month", "financial_year", (470, 20, 430, 120)),
        textbox(page_id, "aggregate-data-subtitle",
                "Published aggregate monthly data; not transaction-level records.",
                (920, 20, 976, 120)),
    ]
    overview_measures = [
        "National UPI Volume (Mn)", "National UPI Value (Crore)",
        "National Volume MoM Growth", "National Value MoM Growth",
        "National UPI Volume FY Growth", "National UPI Value FY Growth",
        "Remitter Volume-Weighted Approval", "Remitter Volume-Weighted Technical Decline",
        "Remitter Eligible Volume Coverage", "Beneficiary Volume-Weighted Approval",
        "Beneficiary Volume-Weighted Technical Decline", "Beneficiary Eligible Volume Coverage",
    ]
    for index, name in enumerate(overview_measures):
        row, column = divmod(index, 6)
        items.append(card(f"overview-card-{index}", name, (24 + column * 312, 155 + row * 130, 296, 112), page_id))
    items.extend(
        [
            chart(page_id, "national-volume", "lineChart", column_role("dim_month", "month_key"),
                      ["National UPI Volume (Mn)"], (24, 425, 920, 260)),
            chart(page_id, "national-value", "lineChart", column_role("dim_month", "month_key"),
                  ["National UPI Value (Crore)"], (976, 425, 920, 260)),
            matrix_visual(page_id, "national-quarter-matrix",
                          [("dim_month", "financial_year"), ("dim_month", "financial_quarter")],
                          ["National UPI Volume (Mn)", "National UPI Value (Crore)"],
                          (24, 705, 1872, 340)),
        ]
    )
    report_pages[page_id] = items

    page_id = pages[1][2]
    items = [
        slicer(page_id, "month-slicer", "dim_month", "month_key", (24, 20, 430, 110)),
        slicer(page_id, "financial-year-slicer", "dim_month", "financial_year", (470, 20, 430, 110)),
        card("remitter-eligible-coverage", "Remitter Eligible Volume Coverage", (930, 20, 430, 110), page_id),
        card("beneficiary-eligible-coverage", "Beneficiary Eligible Volume Coverage", (1390, 20, 506, 110), page_id),
        chart(page_id, "remitter-monthly-rates", "lineChart", column_role("dim_month", "month_key"),
              ["Remitter Volume-Weighted Approval", "Remitter Volume-Weighted Business Decline",
               "Remitter Volume-Weighted Technical Decline"], (24, 150, 920, 260)),
        chart(page_id, "beneficiary-monthly-rates", "lineChart", column_role("dim_month", "month_key"),
              ["Beneficiary Volume-Weighted Approval", "Beneficiary Volume-Weighted Business Decline",
               "Beneficiary Volume-Weighted Technical Decline"], (976, 150, 920, 260)),
        chart(page_id, "remitter-technical-estimates", "clusteredColumnChart",
              column_role("dim_month", "month_key"), ["Remitter Estimated Technical Declines (Mn)"],
              (24, 430, 920, 260)),
        chart(page_id, "beneficiary-technical-estimates", "clusteredColumnChart",
              column_role("dim_month", "month_key"), ["Beneficiary Estimated Technical Declines (Mn)"],
              (976, 430, 920, 260)),
        chart(page_id, "remitter-rolling-technical", "lineChart", column_role("dim_month", "month_key"),
              ["Remitter Rolling 3-Month Technical Decline"], (24, 710, 920, 330)),
        chart(page_id, "beneficiary-rolling-technical", "lineChart", column_role("dim_month", "month_key"),
              ["Beneficiary Rolling 3-Month Technical Decline"], (976, 710, 920, 330)),
    ]
    report_pages[page_id] = items

    page_id = pages[2][2]
    items = [
        slicer(page_id, "participant-role-slicer", "dim_bank", "participant_role", (24, 20, 450, 105)),
        slicer(page_id, "bank-slicer", "dim_bank", "bank_name_standardized", (498, 20, 450, 105)),
        slicer(page_id, "month-slicer", "dim_month", "month_key", (972, 20, 450, 105)),
        slicer(page_id, "financial-year-slicer", "dim_month", "financial_year", (1446, 20, 450, 105)),
    ]
    for role, bank_measure, rank_measure in [
        ("remitter", "Remitter Estimated Technical Declines (Mn)", "Remitter Technical-Decline Rank (18m minimum)"),
        ("beneficiary", "Beneficiary Estimated Technical Declines (Mn)", "Beneficiary Technical-Decline Rank (18m minimum)"),
    ]:
        role_title = role.title()
        status_column = (
            "quality_flags_text"
            if role == "remitter"
            else "primary_percentage_sum_status"
        )
        items.append(
            chart(page_id, f"{role}-rank", "clusteredBarChart",
                  column_role("dim_bank", "bank_name_standardized"),
                  [rank_measure], (24 if role == "remitter" else 976, 145, 920, 215),
                  sort=("_Measures", rank_measure, "Ascending"))
        )
        table_fields = [
            ("", "dim_bank", "bank_name_standardized"),
            ("", "dim_bank", "participant_role"),
            ("", f"fact_{role}_performance", "bank_rank"),
            ("", "_Measures", f"{role_title} Volume-Weighted Approval"),
            ("", "_Measures", f"{role_title} Volume-Weighted Technical Decline"),
            ("", "_Measures", f"{role_title} Monthly Technical Benchmark"),
            ("", "_Measures", f"{role_title} Gap to Monthly Benchmark (pp)"),
            ("", "_Measures", f"{role_title} Eligible Reporting Months"),
            ("", "_Measures", f"{role_title} Reporting-Month Coverage"),
            ("", "_Measures", f"{role_title} Top 50 List Coverage"),
            ("", "_Measures", bank_measure),
            ("", f"fact_{role}_performance", "source_filename"),
            ("", f"fact_{role}_performance", "source_row_number"),
            ("", f"fact_{role}_performance", status_column),
        ]
        table_roles = [
            (role, table, name)
            for _, table, name in table_fields
        ]
        items.append(visual(
            page_id, f"{role}-performance-table", "tableEx",
            [("Values", table, name) for _, table, name in table_roles],
            (24 if role == "remitter" else 976, 380, 920, 230),
            f"{role_title} Bank Performance and Source Trace",
        ))
        items.append(
            chart(page_id, f"{role}-technical-pareto-bars", "clusteredColumnChart",
                  column_role("dim_bank", "bank_name_standardized"), [bank_measure],
                  (24 if role == "remitter" else 976, 625, 920, 195),
                  sort=("_Measures", bank_measure, "Descending"))
        )
        cumulative = f"{role_title} Cumulative Technical Contribution %"
        items.append(
            chart(page_id, f"{role}-technical-pareto-cumulative", "lineChart",
                  column_role("dim_bank", "bank_name_standardized"), [cumulative],
                  (24 if role == "remitter" else 976, 835, 920, 200),
                  sort=("_Measures", bank_measure, "Descending"))
        )
    report_pages[page_id] = items

    page_id = pages[3][2]
    items = [
        slicer(page_id, "month-slicer", "dim_month", "month_key", (24, 20, 430, 110)),
        slicer(page_id, "participant-role-slicer", "dim_bank", "participant_role", (470, 20, 430, 110)),
    ]
    reversal_cards = [
        "Observed-Valid Reversal Success", "Review-Gated Reversal Success",
        "Reversal KPI Difference (pp)", "Observed-Valid Reversal Count (Mn)",
        "Remitter Missing Reversal Counts", "Remitter Missing Reversal Success Values",
    ]
    for index, name in enumerate(reversal_cards):
        row, column = divmod(index, 4)
        items.append(card(f"reversal-card-{index}", name, (24 + column * 468, 145 + row * 125, 450, 108), page_id))
    items.extend(
        [
            textbox(page_id, "reversal-scope-warning",
                    "April 2024–March 2026. Observed-valid includes June and October 2024 review months; review-gated excludes them. "
                    "Nineteen missing counts, three undefined success values, and one percent-marked count are never coerced to zero. "
                    "Statistical review flags are not confirmed source errors.",
                    (24, 390, 1872, 24)),
            chart(page_id, "reversal-success-by-month", "lineChart",
                  column_role("dim_month", "month_key"),
                  ["Observed-Valid Reversal Success", "Review-Gated Reversal Success"],
                  (24, 420, 920, 275)),
            chart(page_id, "reversal-count-by-month", "clusteredColumnChart",
                  column_role("dim_month", "month_key"), ["Observed-Valid Reversal Count (Mn)"],
                  (976, 420, 920, 275)),
            table_visual(page_id, "reversal-bank-table",
                         [("Values", "dim_bank", "bank_name_standardized"),
                          ("Values", "fact_remitter_performance", "reporting_period"),
                          ("Values", "fact_remitter_performance", "debit_reversal_count_mn"),
                          ("Values", "fact_remitter_performance", "debit_reversal_success_percent"),
                          ("Values", "_Measures", "Observed-Valid Reversal Rows"),
                          ("Values", "fact_remitter_performance", "source_filename"),
                          ("Values", "fact_remitter_performance", "source_row_number"),
                          ("Values", "fact_remitter_performance", "quality_flags_text")],
                         (24, 715, 1872, 330)),
        ]
    )
    report_pages[page_id] = items

    page_id = pages[4][2]
    items = []
    quality_cards = [
        "Total Source Observations", "Total Reporting Months",
        "Remitter Eligible Volume Coverage", "Beneficiary Eligible Volume Coverage",
        "Remitter Missing Reversal Counts", "Remitter Missing Reversal Success Values",
        "Beneficiary Primary-Rate Exceptions", "Beneficiary 124.22% Source Values",
    ]
    for index, name in enumerate(quality_cards):
        row, column = divmod(index, 4)
        items.append(card(f"quality-card-{index}", name, (24 + column * 468, 20 + row * 118, 450, 102), page_id))
    items.extend(
        [
            textbox(page_id, "quality-and-provenance-note",
                    "Aggregate statistics only. Missing and ineligible values remain blank or excluded. "
                    "National UPI statistics do not provide bank-role failure rates.",
                    (24, 248, 1872, 22)),
            matrix_visual(page_id, "remitter-month-quality-matrix",
                          [("dim_month", "month_key")],
                          ["Remitter Eligible Rows", "Remitter Excluded Rows",
                           "Remitter Source Volume (Mn)", "Remitter Eligible Volume (Mn)",
                           "Remitter Eligible Volume Coverage"], (24, 275, 920, 300)),
            matrix_visual(page_id, "beneficiary-month-quality-matrix",
                          [("dim_month", "month_key")],
                          ["Beneficiary Eligible Rows", "Beneficiary Excluded Rows",
                           "Beneficiary Source Volume (Mn)", "Beneficiary Eligible Volume (Mn)",
                           "Beneficiary Eligible Volume Coverage"], (976, 275, 920, 300)),
            table_visual(page_id, "beneficiary-quality-exceptions",
                         [("Values", "dim_month", "month_key"),
                          ("Values", "dim_bank", "bank_name_standardized"),
                          ("Values", "fact_beneficiary_performance", "approved_percent"),
                          ("Values", "fact_beneficiary_performance", "primary_percentage_sum_status"),
                          ("Values", "fact_beneficiary_performance", "primary_percentage_sum_status"),
                          ("Values", "fact_beneficiary_performance", "source_filename"),
                          ("Values", "fact_beneficiary_performance", "source_row_number")],
                         (24, 595, 1872, 450)),
        ]
    )
    report_pages[page_id] = items

    page_metadata = [
        {"name": page_id, "displayName": display, "id": page_id}
        for _, display, page_id in pages
    ]
    return page_metadata, report_pages


def write_report(page_metadata: list[dict[str, Any]], report_pages: dict[str, list[tuple[str, dict[str, Any]]]]) -> int:
    pages_file = REPORT / "pages" / "pages.json"
    old_page_data = json.loads(pages_file.read_text(encoding="utf-8"))
    allowed_current = {MONTH_PAGE_ID}
    expected_page_names = [page["name"] for page in page_metadata]
    current_page_names = set(old_page_data.get("pageOrder", []))
    generated_names = set(expected_page_names)
    if not current_page_names.issubset(allowed_current | generated_names):
        raise ValueError("Unexpected report pages detected; refusing to replace user pages")

    pages_file.write_text(
        json.dumps(
            {
                "$schema": PAGES_SCHEMA,
                "pageOrder": expected_page_names,
                "activePageName": expected_page_names[0],
            },
            indent=2,
        )
        + "\n",
        encoding="utf-8",
    )
    visual_count = 0
    for page in page_metadata:
        page_id = page["id"]
        page_dir = REPORT / "pages" / page_id
        page_dir.mkdir(parents=True, exist_ok=True)
        (page_dir / "page.json").write_text(
            json.dumps(
                {
                    "$schema": PAGE_SCHEMA,
                    "name": page_id,
                    "displayName": page["displayName"],
                    "displayOption": "FitToPage",
                    "height": 1080,
                    "width": 1920,
                },
                indent=2,
            )
            + "\n",
            encoding="utf-8",
        )
        visuals_dir = page_dir / "visuals"
        visuals_dir.mkdir(exist_ok=True)
        for visual_id, data in report_pages[page_id]:
            visual_dir = visuals_dir / visual_id
            visual_dir.mkdir(exist_ok=True)
            (visual_dir / "visual.json").write_text(
                json.dumps(data, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8",
            )
            visual_count += 1
    return visual_count


def add_reporting_month_measure(measures: list[tuple[str, str]]) -> None:
    if not any(name == "Total Reporting Months" for name, _ in measures):
        measures.append(("Total Reporting Months", "DISTINCTCOUNT ( dim_month[month_key] )"))


def normalized_dax(expression: str) -> str:
    return " ".join(textwrap.dedent(expression).split())


def validate_tmdl_structure() -> list[str]:
    errors: list[str] = []
    declaration_pattern = re.compile(
        r"^(?P<indent>\t*)(?P<kind>ref table|table|relationship|expression|"
        r"column|measure|partition|hierarchy|model|database)\s+"
        r"(?P<name>'(?:[^']|'')*'|[A-Za-z0-9_][A-Za-z0-9_-]*)"
        r"(?:\s*=.*)?$"
    )
    declarations_seen: dict[tuple[str, str, str], Path] = {}
    table_pattern = re.compile(r"(?m)^table\s+([A-Za-z_][A-Za-z0-9_-]*)$")

    for path in sorted(MODEL.rglob("*.tmdl")):
        text = path.read_text(encoding="utf-8")
        lines = text.splitlines()
        table_match = table_pattern.search(text)
        table_name = table_match.group(1) if table_match else ""
        objects: list[tuple[int, int, str, str, int]] = []

        for line_index, line in enumerate(lines):
            match = declaration_pattern.fullmatch(line)
            if not match:
                continue
            kind = match.group("kind")
            name = match.group("name")
            indent = len(match.group("indent"))
            if kind in {"column", "measure", "partition", "hierarchy"}:
                scope = table_name or str(path.relative_to(MODEL))
            elif kind == "ref table":
                scope = str(path.relative_to(MODEL))
            else:
                scope = ""
            identity = (scope, kind, name)
            if identity in declarations_seen:
                errors.append(
                    f"{path.relative_to(MODEL)}:{line_index + 1}: duplicate "
                    f"{kind} declaration {name!r} (also in "
                    f"{declarations_seen[identity].relative_to(MODEL)})"
                )
            else:
                declarations_seen[identity] = path
            objects.append((line_index, indent, kind, name, len(objects)))

        for object_index, (start, indent, kind, name, _) in enumerate(objects):
            end = len(lines)
            for next_start, next_indent, *_ in objects[object_index + 1 :]:
                if next_indent <= indent:
                    end = next_start
                    break

            property_indent = indent + 1
            property_pattern = re.compile(
                rf"^\t{{{property_indent}}}([A-Za-z_][A-Za-z0-9_]*)\s*[:=]"
            )
            annotation_pattern = re.compile(
                rf"^\t{{{property_indent}}}annotation\s+"
                r"([A-Za-z_][A-Za-z0-9_]*)\s*="
            )
            properties_seen: set[str] = set()
            for property_index in range(start + 1, end):
                line = lines[property_index]
                annotation_match = annotation_pattern.match(line)
                property_match = property_pattern.match(line)
                property_name = (
                    "annotation:" + annotation_match.group(1)
                    if annotation_match
                    else property_match.group(1) if property_match else None
                )
                if property_name is None:
                    continue
                if property_name in properties_seen:
                    errors.append(
                        f"{path.relative_to(MODEL)}:{property_index + 1}: "
                        f"duplicate {property_name!r} property in "
                        f"{kind} {name!r}"
                    )
                properties_seen.add(property_name)
    return errors


def static_validate() -> None:
    errors: list[str] = validate_tmdl_structure()
    table_columns: dict[str, set[str]] = {}
    model_measures: list[str] = []
    for path in (MODEL / "tables").glob("*.tmdl"):
        text = path.read_text(encoding="utf-8")
        table_match = re.search(r"(?m)^table ([^\r\n]+)", text)
        if not table_match:
            errors.append(f"{path.name}: missing table declaration")
            continue
        table_name = table_match.group(1).strip()
        table_columns[table_name] = set(
            re.findall(r"(?m)^\tcolumn ([A-Za-z0-9_]+)", text)
        )
        model_measures.extend(
            re.findall(r"(?m)^\tmeasure '([^']+)' =", text)
        )

    required_tables = {
        "dim_month",
        "dim_bank",
        "fact_remitter_performance",
        "fact_beneficiary_performance",
        "fact_national_monthly_statistics",
        "_Measures",
    }
    if not required_tables.issubset(table_columns):
        errors.append(f"Missing model tables: {sorted(required_tables - set(table_columns))}")
    expected_measures, expected_columns = parse_documented_dax()
    add_reporting_month_measure(expected_measures)
    expected_names = {name for name, _ in expected_measures}
    if len(model_measures) != len(set(model_measures)):
        errors.append("Duplicate measure declarations in TMDL")
    if set(model_measures) != expected_names:
        errors.append(
            f"TMDL/document measure mismatch: missing={sorted(expected_names - set(model_measures))}, "
            f"extra={sorted(set(model_measures) - expected_names)}"
        )
    measure_table_text = MEASURE_TABLE.read_text(encoding="utf-8")
    tmdl_measure_formulas = {
        name: normalized_dax(expression)
        for name, expression in re.findall(
            r"(?ms)^\tmeasure '([^']+)' =([^\n]*\n.*?)(?=^\t\t(?:displayFolder|formatString|lineageTag):)",
            measure_table_text,
        )
    }
    if set(tmdl_measure_formulas) != expected_names:
        errors.append(
            "TMDL measure formula inventory mismatch: "
            f"missing={sorted(expected_names - set(tmdl_measure_formulas))}, "
            f"extra={sorted(set(tmdl_measure_formulas) - expected_names)}"
        )
    for name, expression in expected_measures:
        if tmdl_measure_formulas.get(name) != normalized_dax(expression):
            errors.append(f"{name}: TMDL expression differs from the approved DAX documentation")

    for table, formulas in expected_columns.items():
        table_text = (MODEL / "tables" / f"{table}.tmdl").read_text(encoding="utf-8")
        declaration_count = len(
            re.findall(
                r"(?m)^\tcolumn primary_kpi_eligible(?:\s*=|$)",
                table_text,
            )
        )
        if declaration_count != 1:
            errors.append(
                f"{table}: expected exactly one primary_kpi_eligible column, "
                f"found {declaration_count}"
            )
        if len(formulas) != 1:
            errors.append(f"{table}: expected exactly one documented eligibility formula")
        else:
            column_match = re.search(
                r"(?ms)^\tcolumn primary_kpi_eligible\s*=\s*\n(.*?)"
                r"(?=^\t\tdataType:)",
                table_text,
            )
            if not column_match or normalized_dax(column_match.group(1)) != normalized_dax(formulas[0]):
                errors.append(f"{table}: primary_kpi_eligible expression differs from approved DAX")

    raw_column_count = 0
    for path in (MODEL / "tables").glob("*.tmdl"):
        text = path.read_text(encoding="utf-8")
        for column_name in re.findall(r"(?m)^\tcolumn ([A-Za-z0-9_]+_raw)\s*$", text):
            raw_column_count += 1
            match = re.search(
                rf"(?ms)^\tcolumn {re.escape(column_name)}\n(.*?)(?=^\t(?:column |partition ))",
                text,
            )
            if not match or not re.search(r"(?m)^\t\tdataType: string$", match.group(1)):
                errors.append(f"{path.name}: {column_name} is not preserved as text")
        for raw_type in re.findall(r'\{"([A-Za-z0-9_]+_raw)",\s*([^}]+)\}', text):
            if raw_type[1].strip() != "type text":
                errors.append(f"{path.name}: {raw_type[0]} partition type is not text")

    formula_map = dict(expected_measures)
    formula_map["Total Reporting Months"] = "DISTINCTCOUNT ( dim_month[month_key] )"
    known_measure_names = set(formula_map)
    known_table_names = set(table_columns)
    variable_names = {
        name
        for expression in formula_map.values()
        for name in re.findall(r"\bVAR\s+([A-Za-z_][A-Za-z0-9_]*)", expression, re.IGNORECASE)
    }
    variable_names.update({"MonthlyRate", "BankContribution"})
    for measure_name, expression in formula_map.items():
        for table_name, column_name in re.findall(
            r"\b([A-Za-z_][A-Za-z0-9_]*)\[([^\]]+)\]", expression
        ):
            if table_name not in known_table_names:
                errors.append(f"{measure_name}: unknown table {table_name}")
            elif column_name not in table_columns[table_name]:
                errors.append(f"{measure_name}: unknown column {table_name}[{column_name}]")
        for reference in re.findall(r"(?<![\w.])\[([^\]]+)\]", expression):
            if reference not in known_measure_names and reference not in variable_names:
                errors.append(f"{measure_name}: unresolved measure/variable [{reference}]")
    primary_rates = [
        "Remitter Volume-Weighted Approval",
        "Remitter Volume-Weighted Business Decline",
        "Remitter Volume-Weighted Technical Decline",
        "Beneficiary Volume-Weighted Approval",
        "Beneficiary Volume-Weighted Business Decline",
        "Beneficiary Volume-Weighted Technical Decline",
    ]
    for name in primary_rates:
        if "primary_kpi_eligible" not in formula_map.get(name, ""):
            errors.append(f"{name}: missing primary KPI eligibility gate")
    for name in (
        "Observed-Valid Reversal Success",
        "Review-Gated Reversal Success",
    ):
        expression = formula_map.get(name, "")
        if "debit_reversal_count_mn" not in expression or "NOT CONTAINSSTRING" not in expression:
            errors.append(f"{name}: reversal count weighting or raw unit gate missing")

    pages_file = REPORT / "pages" / "pages.json"
    pages_data = json.loads(pages_file.read_text(encoding="utf-8"))
    page_order = pages_data["pageOrder"]
    if len(page_order) != 5 or len(page_order) != len(set(page_order)):
        errors.append(f"Expected five unique report pages, found {len(page_order)}")
    visual_count = 0
    allowed_visuals = {
        "card",
        "lineChart",
        "clusteredColumnChart",
        "clusteredBarChart",
        "tableEx",
        "matrix",
        "pivotTable",
        "slicer",
        "textbox",
    }
    for page_id in page_order:
        page_dir = REPORT / "pages" / page_id
        page_path = page_dir / "page.json"
        if not page_path.is_file():
            errors.append(f"Missing page definition: {page_path}")
            continue
        page = json.loads(page_path.read_text(encoding="utf-8"))
        if page.get("name") != page_id:
            errors.append(f"{page_path.name}: page name does not match folder")
        width, height = page.get("width", 0), page.get("height", 0)
        for visual_path in (page_dir / "visuals").glob("*/visual.json"):
            visual_count += 1
            visual_data = json.loads(visual_path.read_text(encoding="utf-8"))
            if visual_data.get("name") != visual_path.parent.name:
                errors.append(f"{visual_path}: visual name does not match folder")
            position = visual_data.get("position", {})
            if (
                position.get("x", -1) < 0
                or position.get("y", -1) < 0
                or position.get("x", 0) + position.get("width", 0) > width
                or position.get("y", 0) + position.get("height", 0) > height
            ):
                errors.append(f"{visual_path}: visual position exceeds page bounds")
            if visual_data.get("$schema") not in {REPORT_SCHEMA, REPORT_SCHEMA.replace("2.13.0", "2.15.0")}:
                errors.append(f"{visual_path}: unexpected PBIR visual schema URL")
            visual_definition = visual_data.get("visual", {})
            visual_type = visual_definition.get("visualType")
            if visual_type not in allowed_visuals:
                errors.append(f"{visual_path}: unsupported visual type {visual_type}")
            query_state = visual_definition.get("query", {}).get("queryState", {})
            measure_entities: set[str] = set()
            for role_data in query_state.values():
                for projection in role_data.get("projections", []):
                    field_data = projection.get("field", {})
                    if "Measure" in field_data:
                        definition = field_data["Measure"]
                        entity = definition["Expression"]["SourceRef"]["Entity"]
                        name = definition["Property"]
                        measure_entities.add(entity)
                        if entity != "_Measures" or name not in expected_names:
                            errors.append(f"{visual_path}: unresolved measure {entity}[{name}]")
                    elif "Column" in field_data:
                        definition = field_data["Column"]
                        entity = definition["Expression"]["SourceRef"]["Entity"]
                        name = definition["Property"]
                        if entity not in table_columns or name not in table_columns.get(entity, set()):
                            errors.append(f"{visual_path}: unresolved column {entity}[{name}]")
                    else:
                        errors.append(f"{visual_path}: invalid field projection")
            if "Remitter" in " ".join(
                projection.get("nativeQueryRef", "")
                for role_data in query_state.values()
                for projection in role_data.get("projections", [])
            ) and "Beneficiary" in " ".join(
                projection.get("nativeQueryRef", "")
                for role_data in query_state.values()
                for projection in role_data.get("projections", [])
            ):
                errors.append(f"{visual_path}: remitter and beneficiary metrics share a visual")

    if visual_count != 70:
        errors.append(f"Expected 70 visual containers, found {visual_count}")
    relationships = (MODEL / "relationships.tmdl").read_text(encoding="utf-8")
    required_relationships = [
        ("dim_month.month_key", "fact_remitter_performance.month_key"),
        ("dim_month.month_key", "fact_beneficiary_performance.month_key"),
        ("dim_month.month_key", "fact_national_monthly_statistics.month_key"),
        ("dim_bank.bank_id", "fact_remitter_performance.bank_id"),
        ("dim_bank.bank_id", "fact_beneficiary_performance.bank_id"),
    ]
    for dimension, fact in required_relationships:
        if not re.search(
            rf"fromColumn: {re.escape(fact)}\s+toColumn: {re.escape(dimension)}",
            relationships,
        ):
            errors.append(f"Missing intended relationship {dimension} -> {fact}")

    backup = ROOT / "reports" / "upi_reliability_pbip_backup_20261202.zip"
    pbix = ROOT / "reports" / "upi_reliability.pbix"
    original_pbix_sha256 = "516AA0903ED8777FAC6131C102694B99A46E4A7BF8CDDD90522C2BC259A11CC5"
    if not backup.is_file():
        errors.append("Pre-edit PBIP backup is missing")
    if not pbix.is_file() or hashlib.sha256(pbix.read_bytes()).hexdigest().upper() != original_pbix_sha256:
        errors.append("Original PBIX hash differs from the pre-edit snapshot")

    if errors:
        raise ValueError("Static validation failed:\n- " + "\n- ".join(errors))
    print(
        f"Static validation passed: {len(model_measures)} measures, "
        f"{sum(map(len, expected_columns.values()))} calculated columns, "
        f"{len(page_order)} pages, {visual_count} visuals, {raw_column_count} raw text fields."
    )
    print("Validated DAX references, report field bindings, layout bounds, five relationships, and original PBIX hash.")
    print("This is static file validation, not Power BI Desktop runtime validation.")


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--check-only", action="store_true", help="Validate documented DAX without writing files")
    parser.add_argument("--validate-only", action="store_true", help="Run static validation of generated PBIP files")
    args = parser.parse_args()
    if args.check_only and args.validate_only:
        parser.error("--check-only and --validate-only cannot be combined")
    if args.validate_only:
        static_validate()
        return
    measures, columns = parse_documented_dax()
    add_reporting_month_measure(measures)
    if args.check_only:
        print(f"Parsed {len(measures)} measures and {sum(map(len, columns.values()))} calculated columns.")
        return
    update_raw_columns_and_partitions()
    add_eligibility_columns(columns)
    update_measure_table(measures)
    page_metadata, report_pages = build_pages()
    visual_count = write_report(page_metadata, report_pages)
    print(f"Implemented {len(columns)} calculated columns and {len(measures)} measures.")
    print(f"Created {len(page_metadata)} report pages and {visual_count} visual containers.")
    print("Raw source marker columns now remain text in role and national model partitions.")
    print("Power Query source paths, report.json, and the original PBIX were not changed.")


if __name__ == "__main__":
    main()
