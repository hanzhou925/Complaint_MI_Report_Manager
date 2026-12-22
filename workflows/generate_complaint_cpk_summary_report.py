"""Generate the deterministic Complaint / CpK management-summary table.

The workflow deliberately has no GenAI step.  One JSON row definition is applied
to complaint-level data, metrics are calculated once in Python, and the same
payload drives both the standalone HTML and its native-table PPTX download.
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import os
import re
from calendar import monthrange
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any, Dict, Iterable, List, Sequence, Tuple

import generate_product_channel_analysis_pages_v2 as renderer
import generate_raw_complaint_productivity_suite_report_v2 as complaint_v2


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_OUT_DIR = BASE_DIR / "product_channel_output"
DEFAULT_BQ_PROJECT = complaint_v2.DEFAULT_BQ_PROJECT
DEFAULT_BQ_DATASET = complaint_v2.DEFAULT_BQ_DATASET
DEFAULT_BQ_RAW_TABLE = complaint_v2.DEFAULT_BQ_RAW_TABLE
DEFAULT_BQ_ACTIVE_CUSTOMER_TABLE = "CR_complaint_active_cust_count_monthly_first_snapshot"
DEFAULT_BQ_CREDENTIALS = complaint_v2.DEFAULT_BQ_CREDENTIALS
DEFAULT_HTTPS_PROXY = complaint_v2.DEFAULT_HTTPS_PROXY
DEFAULT_NO_PROXY = complaint_v2.DEFAULT_NO_PROXY

RED = "#a81414"
DEEP_RED = "#870000"
GOOD_BG = "#dcebd6"
BAD_BG = "#f2d0cd"


def read_csv(path: Path) -> List[Dict[str, Any]]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        return [dict(row) for row in csv.DictReader(handle)]


def parse_month(value: Any) -> str | None:
    return complaint_v2.parse_report_month(value)


def month_add(month: str, offset: int) -> str:
    return renderer.month_add(month, offset)


def month_label(month: str) -> str:
    return renderer.month_label(month)


def month_end(month: str) -> date:
    year, number = map(int, month.split("-"))
    return date(year, number, monthrange(year, number)[1])


def parse_date(value: Any) -> date | None:
    if value in (None, ""):
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = str(value).strip()
    match = re.search(r"(20\d{2})[-/](\d{1,2})[-/](\d{1,2})", text)
    if not match:
        return None
    return date(int(match.group(1)), int(match.group(2)), int(match.group(3)))


def html_escape(value: Any) -> str:
    return renderer.html_escape(value)


def safe_number(value: Any) -> float | None:
    if value in (None, "", "-", "N/A"):
        return None
    try:
        result = float(str(value).replace(",", "").strip())
    except (TypeError, ValueError):
        return None
    return result if math.isfinite(result) else None


def pct_change(current: float | None, comparison: float | None) -> float | None:
    if current is None or comparison in (None, 0):
        return None
    return (current / comparison - 1.0) * 100.0


def round_half_up(value: float | None, digits: int = 0) -> float | None:
    """Round a report metric using conventional business rounding."""
    if value is None:
        return None
    quantum = Decimal("1").scaleb(-digits)
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))


def fmt_integer(value: float | None) -> str:
    rounded = round_half_up(value)
    return "-" if rounded is None else f"{int(rounded):,}"


def fmt_cpk(value: float | None) -> str:
    rounded = round_half_up(value, 3)
    return "-" if rounded is None else f"{rounded:.3f}"


def fmt_pct(value: float | None) -> str:
    if value is None:
        return "N/A"
    # Business-report percentages use conventional half-up rounding. Keep
    # this explicit so 53.846% renders as 54%, including in future runtimes.
    rounded = int(round_half_up(value) or 0)
    return f"{'+' if rounded > 0 else ''}{rounded}%"


def load_config(path: Path) -> Dict[str, Any]:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict) or data.get("schema_version") != 1:
        raise ValueError("Config must be a JSON object with schema_version = 1.")
    rows = data.get("rows")
    if not isinstance(rows, list) or not rows:
        raise ValueError("Config must contain a non-empty rows list.")
    report_cfg = data.get("report") or {}
    if not isinstance(report_cfg, dict):
        raise ValueError("report must be an object when supplied.")
    data["report"] = report_cfg
    seen: set[str] = set()
    for index, row in enumerate(rows, start=1):
        if not isinstance(row, dict):
            raise ValueError(f"rows[{index}] must be an object.")
        row_id = str(row.get("row_id") or "").strip()
        name = str(row.get("display_name") or "").strip()
        if not row_id or not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9_.-]*", row_id):
            raise ValueError(f"rows[{index}] has invalid row_id {row_id!r}.")
        if row_id.casefold() in seen:
            raise ValueError(f"Duplicate row_id: {row_id}")
        seen.add(row_id.casefold())
        if not name:
            raise ValueError(f"Row {row_id} must define display_name.")
        filter_node = row.get("filter")
        if filter_node != {"all_rows": True}:
            complaint_v2.validate_filter_node(filter_node, f"row {row_id} filter")
        column = str(row.get("active_customer_column") or "").strip()
        active_source = str(row.get("active_customer_source") or "bigquery").strip().casefold()
        if active_source not in {"bigquery", "manual"}:
            raise ValueError(
                f"Row {row_id} active_customer_source must be 'bigquery' or 'manual'."
            )
        row["active_customer_source"] = active_source
        target = row.get("target_cpk")
        if target not in (None, "") and (safe_number(target) is None or safe_number(target) <= 0):
            raise ValueError(f"Row {row_id} target_cpk must be a positive number or null.")
        if column and not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", column):
            raise ValueError(f"Row {row_id} has unsafe active_customer_column {column!r}.")
        row["manual_active_customer_by_month"] = validate_manual_active_customer_map(
            row.get("manual_active_customer_by_month"), row_id, "manual_active_customer_by_month",
            required=active_source == "manual",
        )
        indent = int(row.get("indent_level") or 0)
        if indent < 0 or indent > 4:
            raise ValueError(f"Row {row_id} indent_level must be between 0 and 4.")
    return data


def validate_manual_active_customer_map(
    value: Any, row_id: str, field_name: str, *, required: bool,
) -> Dict[str, Any]:
    if value in (None, ""):
        return {}
    if not isinstance(value, dict):
        raise ValueError(f"Row {row_id} {field_name} must be a YYYY-MM to number object.")
    result: Dict[str, Any] = {}
    for month, raw_number in value.items():
        month_key = str(month).strip()
        if not re.fullmatch(r"20\d{2}-(0[1-9]|1[0-2])", month_key):
            raise ValueError(f"Row {row_id} {field_name} has invalid month {month!r}; use YYYY-MM.")
        # Preserve unusable values for audit. Selection later accepts only a
        # positive finite number; otherwise the report renders a placeholder and warns.
        result[month_key] = raw_number
    return result


def setup_bigquery(credentials: str | None, https_proxy: str | None, no_proxy: str | None) -> Any:
    renderer.setup_bigquery_environment(credentials, https_proxy, no_proxy)
    try:
        from google.cloud import bigquery
    except ImportError as exc:
        raise RuntimeError(
            "google-cloud-bigquery is required for --from-bigquery. Install google-cloud-bigquery, "
            "google-api-core and db-dtypes in the active venv."
        ) from exc
    return bigquery


def schema_map(client: Any, table_id: str) -> Dict[str, str]:
    return {field.name.casefold(): field.name for field in client.get_table(table_id).schema}


def choose_schema_field(schema: Dict[str, str], candidates: Iterable[str], label: str) -> str:
    for candidate in candidates:
        actual = schema.get(str(candidate).casefold())
        if actual:
            return actual
    raise ValueError(f"Could not find {label}. Tried: {', '.join(candidates)}")


def resolve_bigquery_months(
    client: Any,
    bigquery: Any,
    table_id: str,
    report_month: str | None,
    image_mth_dt: str | None,
) -> Tuple[str, str]:
    schema = schema_map(client, table_id)
    bank_col = choose_schema_field(schema, ["BANK_FIRST_RECD_DT"], "complaint received date")
    image_col = choose_schema_field(schema, ["IMAGE_MTH_DT", "image_mth_dt", "IMAGE_MTH", "image_mth"], "complaint image month")
    if not image_mth_dt:
        row = next(iter(client.query(f"SELECT MAX(`{image_col}`) AS value FROM `{table_id}`").result()))
        image_mth_dt = str(row.value)
    if not report_month:
        query = f"""
        SELECT FORMAT_DATE('%Y-%m', MAX(DATE(`{bank_col}`))) AS value
        FROM `{table_id}` WHERE `{image_col}` = @image_value
        """
        image_type = "DATE" if parse_date(image_mth_dt) else "STRING"
        image_value: Any = parse_date(image_mth_dt) if image_type == "DATE" else image_mth_dt
        config = bigquery.QueryJobConfig(query_parameters=[bigquery.ScalarQueryParameter("image_value", image_type, image_value)])
        row = next(iter(client.query(query, job_config=config).result()))
        report_month = str(row.value or "")
    if not re.fullmatch(r"20\d{2}-\d{2}", report_month or ""):
        raise ValueError(f"Could not resolve a valid report month: {report_month!r}")
    return report_month, image_mth_dt


def read_bigquery_complaints(
    *, project: str, dataset: str, table: str, report_month: str | None,
    image_mth_dt: str | None, credentials: str | None, https_proxy: str | None,
    no_proxy: str | None,
) -> Tuple[List[Dict[str, Any]], str, str]:
    bigquery = setup_bigquery(credentials, https_proxy, no_proxy)
    client = bigquery.Client(project=project)
    table_id = f"{project}.{dataset}.{table}"
    report_month, image_mth_dt = resolve_bigquery_months(client, bigquery, table_id, report_month, image_mth_dt)
    schema = schema_map(client, table_id)

    candidates: List[str] = []
    candidates.extend(complaint_v2.DATE_FIELDS)
    candidates.extend(complaint_v2.ID_FIELDS)
    candidates.extend(complaint_v2.COUNT_FIELDS)
    candidates.extend(complaint_v2.KEYWORD_FIELDS)
    candidates.extend(["IMAGE_MTH_DT", "IMAGE_MTH"])
    for aliases in complaint_v2.RAW_FIELD_ALIASES.values():
        candidates.extend(aliases)
    selected: List[str] = []
    for candidate in candidates:
        actual = schema.get(candidate.casefold())
        if actual and actual not in selected:
            selected.append(actual)
    bank_col = choose_schema_field(schema, ["BANK_FIRST_RECD_DT"], "complaint received date")
    image_col = choose_schema_field(schema, ["IMAGE_MTH_DT", "image_mth_dt", "IMAGE_MTH", "image_mth"], "complaint image month")
    l1_col = next((schema.get(x.casefold()) for x in complaint_v2.RAW_FIELD_ALIASES["l1_l2_list"] if schema.get(x.casefold())), None)
    expressions = [f"TO_JSON_STRING(`{x}`) AS `{x}`" if x == l1_col else f"`{x}`" for x in selected]
    report_year = int(report_month[:4])
    start_date = date(report_year - 1, 1, 1)
    image_type = "DATE" if parse_date(image_mth_dt) else "STRING"
    image_value: Any = parse_date(image_mth_dt) if image_type == "DATE" else image_mth_dt
    query = f"""
    SELECT {', '.join(expressions)}
    FROM `{table_id}`
    WHERE DATE(`{bank_col}`) BETWEEN @start_date AND @end_date
      AND `{image_col}` = @image_value
    """
    config = bigquery.QueryJobConfig(query_parameters=[
        bigquery.ScalarQueryParameter("start_date", "DATE", start_date),
        bigquery.ScalarQueryParameter("end_date", "DATE", month_end(report_month)),
        bigquery.ScalarQueryParameter("image_value", image_type, image_value),
    ])
    print(f"Reading complaint table: {table_id}")
    print(f"Complaint snapshot: {image_mth_dt}; report month: {report_month}")
    result = client.query(query, job_config=config).result()
    rows = [{key: complaint_v2.coerce_raw_bigquery_value(value) for key, value in dict(row).items()} for row in result]
    return rows, report_month, image_mth_dt


def read_bigquery_active_customers(
    *, project: str, dataset: str, table: str, report_month: str,
    requested_columns: Sequence[str], credentials: str | None, https_proxy: str | None,
    no_proxy: str | None,
) -> List[Dict[str, Any]]:
    bigquery = setup_bigquery(credentials, https_proxy, no_proxy)
    client = bigquery.Client(project=project)
    table_id = f"{project}.{dataset}.{table}"
    schema = schema_map(client, table_id)
    bank_col = choose_schema_field(schema, ["bank_first_recd_dt", "BANK_FIRST_RECD_DT"], "active-customer bank_first_recd_dt")
    actual_columns: List[str] = []
    missing: List[str] = []
    for requested in requested_columns:
        actual = schema.get(requested.casefold())
        (actual_columns if actual else missing).append(actual or requested)
    if missing:
        print(
            "WARNING: Active-customer columns not found in BigQuery; affected CpK values "
            "will render as '-' / N/A: " + ", ".join(missing)
        )
    report_year, report_month_number = map(int, report_month.split("-"))
    requested_months = {
        *(f"{report_year - 1}-{month:02d}" for month in range(1, 13)),
        *(f"{report_year}-{month:02d}" for month in range(1, report_month_number + 1)),
    }
    requested_dates = [date(*map(int, month.split("-")), 1) for month in sorted(requested_months)]
    select_cols = [bank_col] + [x for x in actual_columns if x != bank_col]
    query = f"""
    SELECT {', '.join(f'`{x}`' for x in select_cols)}
    FROM `{table_id}`
    WHERE DATE(`{bank_col}`) IN UNNEST(@requested_dates)
    """
    config = bigquery.QueryJobConfig(query_parameters=[
        bigquery.ArrayQueryParameter("requested_dates", "DATE", requested_dates)
    ])
    print(
        f"Reading active-customer table: {table_id}; "
        f"requested bank_first_recd_dt values={[value.isoformat() for value in requested_dates]}"
    )
    return [dict(row) for row in client.query(query, job_config=config).result()]


def source_image_month(raw_rows: Sequence[Dict[str, Any]]) -> str | None:
    values: List[str] = []
    for row in raw_rows:
        value = complaint_v2.first_present(row, ["IMAGE_MTH_DT", "image_mth_dt", "IMAGE_MTH", "image_mth"])
        parsed = parse_month(value)
        if parsed:
            values.append(parsed)
    return max(values) if values else None


def item_key(row, index):
    value = complaint_v2.complaint_item_identity(row)
    return ("id", value) if value is not None else ("missing", "")


def distinct_volume(rows):
    ids = {value for row in rows if (value := complaint_v2.complaint_item_identity(row)) is not None}
    return len(ids), "COUNT(DISTINCT COMPLAINT_ITEM_NUMBER)"


def rows_in_months(rows: Sequence[Dict[str, Any]], months: Iterable[str]) -> List[Dict[str, Any]]:
    allowed = set(months)
    return [row for row in rows if row.get("report_month") in allowed]


def apply_row_filter(rows: Sequence[Dict[str, Any]], node: Dict[str, Any]) -> List[Dict[str, Any]]:
    if node == {"all_rows": True}:
        return list(rows)
    return [row for row in rows if complaint_v2.row_matches_filter(row, node)]


def casefold_row(row: Dict[str, Any]) -> Dict[str, Any]:
    return {str(key).casefold(): value for key, value in row.items()}


def select_active_base_for_month(
    rows: Sequence[Dict[str, Any]], column: str, requested_month: str,
) -> Tuple[float | None, str | None, bool]:
    """Use only the requested month-start; missing monthly bases are not imputed."""
    lookup: Dict[date, List[Dict[str, Any]]] = {}
    for original in rows:
        row = casefold_row(original)
        row_date = parse_date(row.get("bank_first_recd_dt"))
        if row_date:
            lookup.setdefault(row_date, []).append(row)
    year, month = map(int, requested_month.split("-"))
    candidate_date = date(year, month, 1)
    for row in lookup.get(candidate_date, []):
        value = safe_number(row.get(column.casefold()))
        if value is not None and value > 0:
            return value, candidate_date.isoformat(), False
    return None, None, False


def select_manual_active_base_for_month(
    values_by_month: Dict[str, Any], requested_month: str,
) -> Tuple[float | None, str | None, bool]:
    """Use only the exact config month; missing monthly bases are not imputed."""
    value = safe_number(values_by_month.get(requested_month))
    if value is not None and value > 0:
        return value, f"{requested_month}-01", False
    return None, None, False


def average_monthly_cpk(
    scoped_rows: Sequence[Dict[str, Any]], months: Sequence[str],
    base_selector,
) -> Tuple[float | None, List[Dict[str, Any]], List[str]]:
    """Average only valid Monthly CpK values and report excluded months."""
    monthly: List[Dict[str, Any]] = []
    missing_months: List[str] = []
    for month in months:
        complaints, _ = distinct_volume(rows_in_months(scoped_rows, [month]))
        base, base_date, fallback = base_selector(month)
        value = complaints / base * 1000 if base not in (None, 0) else None
        if value is None:
            missing_months.append(month)
        monthly.append({
            "month": month, "complaints": complaints,
            "active_customer_base": base, "active_customer_base_date": base_date,
            "fallback_used": fallback, "monthly_cpk": value,
        })
    valid_values = [float(item["monthly_cpk"]) for item in monthly if item["monthly_cpk"] is not None]
    average = sum(valid_values) / len(valid_values) if valid_values else None
    return average, monthly, missing_months


def calculate_page_rows(
    config: Dict[str, Any], normalised_rows: List[Dict[str, Any]], active_rows: List[Dict[str, Any]],
    report_month: str, *, nrc_only: bool,
) -> Tuple[List[Dict[str, Any]], List[str]]:
    """Calculate one page from the same row definitions, optionally restricted to the shared nr_china_nexus_indc-based NRC group."""
    year, elapsed_months = map(int, report_month.split("-"))
    current_months = [f"{year}-{month:02d}" for month in range(1, elapsed_months + 1)]
    prior_months = [f"{year - 1}-{month:02d}" for month in range(1, 13)]
    page_id = "nrc_only" if nrc_only else "all_complaints"
    output_rows: List[Dict[str, Any]] = []
    warnings: List[str] = []
    for spec in config["rows"]:
        all_complaint_scoped = apply_row_filter(normalised_rows, spec["filter"])
        scoped = all_complaint_scoped
        if nrc_only:
            scoped = [
                row for row in scoped
                if row.get("nrc_flag") == "NRC"
            ]
        if not scoped:
            warnings.append(f"[{page_id}] {spec['row_id']}: filter matched no complaint rows in the loaded history window")
        current, method = distinct_volume(rows_in_months(scoped, [report_month]))
        previous, _ = distinct_volume(rows_in_months(scoped, [month_add(report_month, -1)]))
        ytd_total, _ = distinct_volume(rows_in_months(scoped, current_months))
        prior_total, _ = distinct_volume(rows_in_months(scoped, prior_months))
        all_complaint_ytd_total, _ = distinct_volume(
            rows_in_months(all_complaint_scoped, current_months)
        )
        nrc_share_ytd = (
            ytd_total / all_complaint_ytd_total * 100
            if nrc_only and all_complaint_ytd_total > 0 else None
        )
        # Store the same whole-number averages shown in the report, then use
        # those final displayed values as the inputs to Complaint Volume YoY.
        ytd_average = round_half_up(ytd_total / elapsed_months)
        prior_average = round_half_up(prior_total / 12)
        complaint_mom = pct_change(current, previous)
        complaint_yoy = pct_change(ytd_average, prior_average)

        if not nrc_only:
            active_source = str(spec.get("active_customer_source") or "bigquery")
            active_column = str(spec.get("active_customer_column") or "").strip()
            manual_active_values = spec.get("manual_active_customer_by_month") or {}
            target = safe_number(spec.get("target_cpk"))
        else:
            # The NRC page is complaint-volume only. Active-customer settings are
            # deliberately ignored because no NRC CpK is calculated or rendered.
            active_source = active_column = None
            manual_active_values = {}
            target = None
        current_base = prior_base = None
        current_base_date = prior_base_date = None
        current_base_fallback = prior_base_fallback = False
        prior_base_month = f"{year - 1}-12"
        current_cpk = prior_cpk = None
        current_monthly_cpk: List[Dict[str, Any]] = []
        prior_monthly_cpk: List[Dict[str, Any]] = []
        current_missing_base_months: List[str] = []
        prior_missing_base_months: List[str] = []
        if not nrc_only:
            if active_source == "manual":
                selector = lambda month: select_manual_active_base_for_month(manual_active_values, month)
                source_label = "manual config"
            elif active_column:
                selector = lambda month: select_active_base_for_month(active_rows, active_column, month)
                source_label = active_column
            else:
                selector = lambda month: (None, None, False)
                source_label = "active customer source"
            current_cpk, current_monthly_cpk, current_missing_base_months = average_monthly_cpk(
                scoped, current_months, selector
            )
            prior_cpk, prior_monthly_cpk, prior_missing_base_months = average_monthly_cpk(
                scoped, prior_months, selector
            )
            # CpK is displayed to three decimals on this report.  YoY and
            # target variance must therefore use these final rounded values.
            current_cpk = round_half_up(current_cpk, 3)
            prior_cpk = round_half_up(prior_cpk, 3)
            current_base, current_base_date, current_base_fallback = selector(report_month)
            prior_base, prior_base_date, prior_base_fallback = selector(prior_base_month)
            if current_missing_base_months:
                warnings.append(
                    f"[{page_id}] {spec['row_id']}: excluded YTD Monthly CpK month(s) because "
                    f"{source_label} is missing/invalid: {', '.join(current_missing_base_months)}"
                )
            if prior_missing_base_months:
                warnings.append(
                    f"[{page_id}] {spec['row_id']}: excluded prior-year Monthly CpK month(s) because "
                    f"{source_label} is missing/invalid: {', '.join(prior_missing_base_months)}"
                )
        output_rows.append({
            "row_id": spec["row_id"], "display_name": spec["display_name"],
            "indent_level": int(spec.get("indent_level") or 0),
            "underline": bool(spec.get("underline", True)), "filter": spec["filter"],
            "nrc_filter": {"field": complaint_v2.NRC_SOURCE_FIELD, "operator": "eq", "value": complaint_v2.NRC_SOURCE_VALUES[0]} if nrc_only else None,
            "current_complaints": current, "previous_complaints": previous,
            "complaint_mom_pct": complaint_mom, "ytd_total_complaints": ytd_total,
            "ytd_monthly_average": ytd_average, "prior_year_total_complaints": prior_total,
            "prior_year_monthly_average": prior_average, "complaint_yoy_pct": complaint_yoy,
            "nrc_share_ytd_pct": nrc_share_ytd,
            "nrc_share_ytd_numerator": ytd_total if nrc_only else None,
            "nrc_share_ytd_denominator": all_complaint_ytd_total if nrc_only else None,
            "active_customer_source": active_source,
            "active_customer_column": active_column if active_source == "bigquery" else None,
            "manual_active_customer_by_month": manual_active_values if active_source == "manual" else None,
            "current_active_customer_base_requested_month": report_month,
            "current_active_customer_base": current_base, "current_active_customer_base_date": current_base_date,
            "current_active_customer_base_fallback_used": current_base_fallback,
            "prior_active_customer_base_requested_month": prior_base_month,
            "prior_active_customer_base": prior_base, "prior_active_customer_base_date": prior_base_date,
            "prior_active_customer_base_fallback_used": prior_base_fallback,
            "current_ytd_monthly_cpk": current_monthly_cpk,
            "prior_year_monthly_cpk": prior_monthly_cpk,
            "current_ytd_cpk_included_month_count": len(current_months) - len(current_missing_base_months),
            "prior_year_cpk_included_month_count": len(prior_months) - len(prior_missing_base_months),
            "current_ytd_missing_active_base_months": current_missing_base_months,
            "prior_year_missing_active_base_months": prior_missing_base_months,
            "current_ytd_cpk": current_cpk, "prior_year_cpk": prior_cpk,
            "cpk_yoy_pct": pct_change(current_cpk, prior_cpk), "target_cpk": target,
            "cpk_vs_target_pct": pct_change(current_cpk, target), "count_method": method,
        })
    return output_rows, warnings


def calculate_payload(
    config: Dict[str, Any], normalised_rows: List[Dict[str, Any]], active_rows: List[Dict[str, Any]],
    report_month: str, image_month: str,
) -> Dict[str, Any]:
    report_cfg = config.get("report") or {}
    _, elapsed_months = map(int, report_month.split("-"))
    threshold = float(report_cfg.get("movement_highlight_threshold_pct", 20))
    all_rows, all_warnings = calculate_page_rows(
        config, normalised_rows, active_rows, report_month, nrc_only=False
    )
    nrc_rows, nrc_warnings = calculate_page_rows(
        config, normalised_rows, active_rows, report_month, nrc_only=True
    )
    title = str(report_cfg.get("title") or "Complaint & CpK Summary")
    nrc_title = str(report_cfg.get("nrc_title") or "NRC Only Complaint & CpK Summary")
    return {
        "schema_version": 1,
        "title": title,
        "report_month": report_month, "report_month_label": month_label(report_month),
        "complaint_image_month": image_month, "elapsed_months": elapsed_months,
        "movement_highlight_threshold_pct": threshold,
        "formulae": {
            "complaint_mom": "current-month distinct complaints / prior-month distinct complaints - 1",
            "complaint_ytd": "YTD distinct complaints / elapsed calendar months",
            "complaint_yoy": "rounded whole-number current YTD monthly average / rounded whole-number prior calendar-year monthly average - 1",
            "nrc_share_ytd": "YTD NRC distinct complaints / YTD total distinct complaints for the same configured row",
            "cpk_monthly": "monthly distinct complaints / same-month active customer base * 1000",
            "cpk_ytd": "arithmetic average of valid monthly CpK from January through report month; months missing active base are excluded",
            "cpk_prior_year": "arithmetic average of valid prior-calendar-year monthly CpK values; months missing active base are excluded",
            "cpk_yoy": "current YTD average monthly CpK rounded to 3 decimals / prior-year average monthly CpK rounded to 3 decimals - 1",
            "cpk_vs_target": "current YTD CpK / configured target CpK - 1",
        },
        "pages": [
            {"page_id": "all_complaints", "title": title, "nrc_only": False, "include_cpk": True, "include_target": True, "rows": all_rows},
            {"page_id": "nrc_only", "title": nrc_title, "nrc_only": True, "include_cpk": False, "include_target": False, "rows": nrc_rows},
        ],
        # Backward-compatible alias for consumers that previously read the single page.
        "rows": all_rows,
        "warnings": all_warnings + nrc_warnings,
    }


def movement_class(value: float | None, threshold: float) -> str:
    if value is None or abs(round(value, 8)) < threshold:
        return ""
    return "bad" if value > 0 else "good"


def render_page_section(page_data: Dict[str, Any], payload: Dict[str, Any]) -> str:
    threshold = payload["movement_highlight_threshold_pct"]
    rows = page_data["rows"]
    compact = len(rows) > 18
    table_font_size = 14 if compact else 18
    cell_padding = "4px 7px" if compact else "7px 8px"
    include_target = bool(page_data["include_target"])
    nrc_only = bool(page_data["nrc_only"])
    body_rows: List[str] = []
    for row in rows:
        style = f"padding-left:{10 + row['indent_level'] * 28}px"
        name_class = "row-name underline" if row["underline"] else "row-name"
        if nrc_only:
            metric_cells = f"""
          <td>{fmt_integer(row['current_complaints'])}</td>
          <td class="{movement_class(row['complaint_mom_pct'], threshold)}">{fmt_pct(row['complaint_mom_pct'])}</td>
          <td>{fmt_integer(row['ytd_monthly_average'])}</td>
          <td class="{movement_class(row['complaint_yoy_pct'], threshold)}">{fmt_pct(row['complaint_yoy_pct'])}</td>
          <td>{fmt_pct(row['nrc_share_ytd_pct'])}</td>"""
        else:
            target_cell = (
                f'<td class="{movement_class(row["cpk_vs_target_pct"], threshold)}">'
                f'{fmt_pct(row["cpk_vs_target_pct"])}</td>'
            ) if include_target else ""
            metric_cells = f"""
          <td>{fmt_integer(row['current_complaints'])}</td>
          <td class="{movement_class(row['complaint_mom_pct'], threshold)}">{fmt_pct(row['complaint_mom_pct'])}</td>
          <td>{fmt_integer(row['ytd_monthly_average'])}</td>
          <td class="{movement_class(row['complaint_yoy_pct'], threshold)}">{fmt_pct(row['complaint_yoy_pct'])}</td>
          <td>{fmt_cpk(row['current_ytd_cpk'])}</td>
          <td class="{movement_class(row['cpk_yoy_pct'], threshold)}">{fmt_pct(row['cpk_yoy_pct'])}</td>
          {target_cell}"""
        body_rows.append(f"""
        <tr>
          <td class="{name_class}" style="{style}">{html_escape(row['display_name'])}</td>
          {metric_cells}
        </tr>""")
    if nrc_only:
        table_header = (
            '<thead><tr><th rowspan="2">Product / Channel</th>'
            '<th colspan="4">Complaint Volume</th><th colspan="1">NRC Share</th></tr>'
            f'<tr><th>{html_escape(payload["report_month_label"])}</th><th>MoM*</th>'
            f'<th>YTD<br>{html_escape(payload["report_month_label"])}</th><th>YoY^</th><th>YTD</th></tr></thead>'
        )
        notes = (
            f'<b>Note:</b><br>* Absolute MoM / YoY of {threshold:g}% or more is highlighted '
            '(increase red; decrease green).<br>'
            '^ Complaint YoY compares the NRC current YTD monthly average with the NRC prior '
            'calendar-year monthly average.<br>'
            'NRC Share YTD = YTD distinct complaints where nr_china_nexus_indc = '
            'NR (Mainland/Macau/Taiwan) / YTD total distinct complaints under the same configured row filter.'
        )
        metric_count = 5
    else:
        target_header = "<th>Vs Target</th>" if include_target else ""
        table_header = (
            '<thead><tr><th rowspan="2">Product / Channel</th><th colspan="4"># Complaints (per month)</th>'
            f'<th colspan="{3 if include_target else 2}">CpK (Complaints per \'K customers)</th></tr>'
            f'<tr><th>{html_escape(payload["report_month_label"])}</th><th>MoM*</th>'
            f'<th>YTD<br>{html_escape(payload["report_month_label"])}</th><th>YoY^</th>'
            f'<th>YTD<br>{html_escape(payload["report_month_label"])}</th><th>YoY^</th>{target_header}</tr></thead>'
        )
        target_note = " / target variance" if include_target else ""
        notes = (
            f'<b>Note:</b><br>* Absolute MoM / YoY{target_note} of {threshold:g}% or more is highlighted '
            '(increase red; decrease green).<br>'
            '^ Complaint YoY compares current YTD monthly average with the prior calendar-year monthly average. '
            'CpK YoY compares current YTD average monthly CpK with prior-year average monthly CpK.<br>'
            "Monthly CpK = monthly distinct complaints / that month's active customer base × 1,000; "
            "YTD/Prior Year CpK is the arithmetic average of those monthly CpK values. A dash means the row has no "
            f"configured/available customer base{(' or target' if include_target else '')}."
        )
        metric_count = 7 if include_target else 6
    return f"""
<section class="page" data-page-id="{html_escape(page_data['page_id'])}" style="--table-font:{table_font_size}px;--cell-padding:{cell_padding}">
<h1>{html_escape(page_data['title'])}</h1>
<table aria-label="{html_escape(page_data['title'])}">
<colgroup><col class="name">{''.join('<col class="metric">' for _ in range(metric_count))}</colgroup>
{table_header}
<tbody>{''.join(body_rows)}</tbody></table>
<div class="notes">{notes}</div>
<footer>INTERNAL</footer></section>"""


def render_html(payload: Dict[str, Any], output: Path) -> None:
    sections = "".join(render_page_section(page_data, payload) for page_data in payload["pages"])
    payload_json = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    pptx_js = renderer.read_js_dependency(
        "PptxGenJS", "PPTXGEN_MIN_JS_PATH",
        renderer.PPTXGEN_MIN_JS_CANDIDATES + renderer.node_path_candidates("pptxgenjs", "dist/pptxgen.min.js"),
    )
    jszip_js = renderer.read_js_dependency(
        "JSZip", "JSZIP_MIN_JS_PATH",
        renderer.JSZIP_MIN_JS_CANDIDATES + renderer.node_path_candidates("jszip", "dist/jszip.min.js"),
    )
    download_name = f"complaint_cpk_summary_{payload['report_month']}.pptx"
    page = f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html_escape(payload['title'])}</title>
<style>
*{{box-sizing:border-box}} body{{margin:0;background:#ececec;font-family:Arial,Helvetica,sans-serif;color:#161616}}
.toolbar{{position:sticky;top:0;z-index:5;width:1600px;margin:auto;padding:10px 0;text-align:right}}
button{{border:0;border-radius:4px;background:{DEEP_RED};color:white;font-weight:700;padding:9px 15px;cursor:pointer}}
.page{{width:1600px;min-height:900px;margin:0 auto 24px;padding:34px 70px 26px;background:white;box-shadow:0 7px 22px #0002}}
h1{{margin:0 0 18px;color:{DEEP_RED};font-size:31px}} table{{width:100%;border-collapse:collapse;table-layout:fixed;font-size:18px}}
col.name{{width:33%}} th,td{{border:1px solid #969696;text-align:center;line-height:1.05}}
thead th{{background:{RED};color:#fff;border-color:#751010;font-weight:700}} thead tr:first-child th{{font-size:20px}}
table{{font-size:var(--table-font)}} th,td{{padding:var(--cell-padding)}} td:first-child{{text-align:left;font-weight:600}} .underline{{text-decoration:underline}} tbody tr:nth-child(even) td{{background:#eeeeec}}
tbody tr td.bad{{background:{BAD_BG};font-weight:700}} tbody tr td.good{{background:{GOOD_BG};font-weight:700}}
.notes{{margin-top:12px;font-size:13px;line-height:1.28;color:#333}} .notes b{{font-style:italic}} footer{{text-align:center;margin-top:9px;font-weight:700;letter-spacing:.08em}}
@media(max-width:1600px){{.toolbar,.page{{width:100%}}.page{{overflow-x:auto}}}} @media print{{body{{background:#fff}}.toolbar{{display:none}}.page{{margin:0;box-shadow:none}}}}
</style></head><body>
<div class="toolbar"><button id="pptx-download" type="button">Download as PPTX</button></div>
{sections}
<script>{jszip_js}</script><script>{pptx_js}</script><script>
const payload={payload_json}; const PptxCtor=window.pptxgenjs||window.pptxgen||window.PptxGenJS;
const fmtInt=v=>v==null?'-':Math.round(v).toLocaleString('en-US'); const fmtCpk=v=>v==null?'-':Number(v).toFixed(3);
const roundPct=v=>v<0?-Math.round(-v):Math.round(v);
const fmtPct=v=>{{if(v==null)return 'N/A';const n=roundPct(Number(v));return `${{n>0?'+':''}}${{n}}%`;}};
const colorFor=v=>v==null||Math.abs(Number(v.toFixed(8)))<payload.movement_highlight_threshold_pct?'F2F2F0':v>0?'F2D0CD':'DCEBD6';
document.getElementById('pptx-download').addEventListener('click',async()=>{{
 if(!PptxCtor){{alert('PPTX library is unavailable.');return}} const pptx=new PptxCtor(); pptx.layout='LAYOUT_WIDE'; pptx.author='Complaint MI workflow';
 const headerCell=text=>({{text,options:{{fill:'A81414',color:'FFFFFF',bold:true,align:'center',valign:'middle'}}}});
 for(const pageData of payload.pages){{
 const slide=pptx.addSlide(); slide.background={{color:'FFFFFF'}}; slide.addText(pageData.title,{{x:.45,y:.22,w:12.45,h:.38,fontFace:'Arial',fontSize:23,bold:true,color:'870000',margin:0}});
 const headers=pageData.nrc_only
  ?[headerCell(''),headerCell(payload.report_month_label),headerCell('MoM*'),headerCell(`YTD\n${{payload.report_month_label}}`),headerCell('YoY^'),headerCell('YTD')]
  :[headerCell(''),headerCell(payload.report_month_label),headerCell('MoM*'),headerCell(`YTD\n${{payload.report_month_label}}`),headerCell('YoY^'),headerCell(`YTD\n${{payload.report_month_label}}`),headerCell('YoY^')];
 if(!pageData.nrc_only&&pageData.include_target) headers.push(headerCell('Vs Target'));
 const rows=pageData.rows.map((r,i)=>{{ const complaintCells=[
  {{text:`${{'  '.repeat(r.indent_level)}}${{r.display_name}}`,options:{{align:'left',bold:true,breakLine:false,fill:i%2?'EEEEEC':'F8F8F6'}}}},
  {{text:fmtInt(r.current_complaints),options:{{fill:i%2?'EEEEEC':'F8F8F6'}}}},
  {{text:fmtPct(r.complaint_mom_pct),options:{{fill:colorFor(r.complaint_mom_pct),bold:Math.abs(r.complaint_mom_pct||0)>=payload.movement_highlight_threshold_pct}}}},
  {{text:fmtInt(r.ytd_monthly_average),options:{{fill:i%2?'EEEEEC':'F8F8F6'}}}},
  {{text:fmtPct(r.complaint_yoy_pct),options:{{fill:colorFor(r.complaint_yoy_pct),bold:Math.abs(r.complaint_yoy_pct||0)>=payload.movement_highlight_threshold_pct}}}}
 ]; if(pageData.nrc_only){{complaintCells.push({{text:fmtPct(r.nrc_share_ytd_pct),options:{{fill:i%2?'EEEEEC':'F8F8F6'}}}});return complaintCells}}
 complaintCells.push(
  {{text:fmtCpk(r.current_ytd_cpk),options:{{fill:i%2?'EEEEEC':'F8F8F6'}}}},
  {{text:fmtPct(r.cpk_yoy_pct),options:{{fill:colorFor(r.cpk_yoy_pct),bold:Math.abs(r.cpk_yoy_pct||0)>=payload.movement_highlight_threshold_pct}}}}
 ); if(pageData.include_target) complaintCells.push({{text:fmtPct(r.cpk_vs_target_pct),options:{{fill:colorFor(r.cpk_vs_target_pct),bold:Math.abs(r.cpk_vs_target_pct||0)>=payload.movement_highlight_threshold_pct}}}}); return complaintCells; }});
 const tableX=.45, groupY=.72, groupH=.30, tableY=1.02;
 const addGroup=(x,w,text)=>{{slide.addShape(pptx.ShapeType.rect,{{x,y:groupY,w,h:groupH,fill:{{color:'A81414'}},line:{{color:'751010',pt:.6}}}});slide.addText(text,{{x:x+.03,y:groupY+.035,w:w-.06,h:groupH-.06,fontFace:'Arial',fontSize:11,bold:true,color:'FFFFFF',align:'center',valign:'middle',margin:0}})}};
 const colW=pageData.nrc_only?[4.35,1.55,1.45,1.65,1.45,2.00]:pageData.include_target?[4.05,1.20,1.12,1.22,1.12,1.25,1.12,1.37]:[4.35,1.32,1.22,1.32,1.22,1.40,1.62];
 const nameW=colW[0], complaintW=colW.slice(1,5).reduce((a,b)=>a+b,0), finalGroupW=colW.slice(5).reduce((a,b)=>a+b,0);
 addGroup(tableX,nameW,'Product / Channel'); addGroup(tableX+nameW,complaintW,'Complaint Volume'); addGroup(tableX+nameW+complaintW,finalGroupW,pageData.nrc_only?'NRC Share':"CpK (Complaints per 'K customers)");
 slide.addTable([headers].concat(rows),{{x:tableX,y:tableY,w:12.45,h:5.65,colW,border:{{type:'solid',color:'999999',pt:.6}},fontFace:'Arial',fontSize:10,margin:.035,align:'center',valign:'middle',color:'111111',autoFit:false,
  rowH:.24,bold:false,fill:'F8F8F6',breakLine:false,
  _arrObjTabHeadRows:[0,1]}});
 const scopeNote=pageData.nrc_only?' NRC Share YTD = YTD NRC distinct complaints / YTD total distinct complaints under the same row filter.':' CpK = distinct complaints / active customer base × 1,000.';
 slide.addText(`Note: absolute movement of ${{payload.movement_highlight_threshold_pct}}% or more is highlighted.${{scopeNote}}`,{{x:.48,y:6.84,w:12.1,h:.24,fontFace:'Arial',fontSize:8,color:'444444',margin:0}});
 slide.addText('INTERNAL',{{x:5.7,y:7.18,w:1.9,h:.18,fontFace:'Arial',fontSize:8,bold:true,align:'center',margin:0}});
 }}
 await pptx.writeFile({{fileName:{json.dumps(download_name)}}});
}});
</script></body></html>"""
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(page, encoding="utf-8")


def export_pptx_from_html(html_path: Path, pptx_path: Path, browser_channel: str) -> None:
    """Click the standalone HTML's own export button in a headless browser."""
    try:
        from playwright.sync_api import sync_playwright
    except ImportError as exc:
        raise RuntimeError(
            "--export-pptx requires Playwright in the active venv. Install playwright, or open the HTML "
            "and use its Download as PPTX button manually."
        ) from exc
    with sync_playwright() as playwright:
        launch_args: Dict[str, Any] = {"headless": True}
        if browser_channel != "chromium":
            launch_args["channel"] = browser_channel
        browser = playwright.chromium.launch(**launch_args)
        page = browser.new_page()
        page.goto(html_path.resolve().as_uri(), wait_until="load")
        with page.expect_download(timeout=60_000) as download_info:
            page.locator("#pptx-download").click()
        pptx_path.parent.mkdir(parents=True, exist_ok=True)
        download_info.value.save_as(str(pptx_path))
        browser.close()


def main(argv=None, manager=None) -> int:
    parser = argparse.ArgumentParser(description="Generate Complaint / CpK summary HTML with PPTX download.")
    parser.add_argument("--config", required=True, help="Summary row JSON config.")
    parser.add_argument("--raw-file", help="Complaint-level CSV alternative to BigQuery.")
    parser.add_argument("--active-customer-file", help="Active-customer CSV alternative to BigQuery.")
    parser.add_argument("--from-bigquery", action="store_true", help="Read both source tables from BigQuery.")
    parser.add_argument("--report-month", help="YYYY-MM; default is latest complaint month in selected snapshot.")
    parser.add_argument("--image-mth-dt", help="Complaint snapshot date/month; default is latest in raw table.")
    parser.add_argument("--bq-project", default=os.environ.get("PROJECT", DEFAULT_BQ_PROJECT))
    parser.add_argument("--bq-dataset", default=os.environ.get("BQ_DATASET", DEFAULT_BQ_DATASET))
    parser.add_argument("--bq-raw-table", default=os.environ.get("BQ_RAW_TABLE", DEFAULT_BQ_RAW_TABLE))
    parser.add_argument("--bq-active-customer-table", default=os.environ.get("BQ_ACTIVE_CUSTOMER_TABLE", DEFAULT_BQ_ACTIVE_CUSTOMER_TABLE))
    parser.add_argument("--bq-credentials", default=os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", DEFAULT_BQ_CREDENTIALS))
    parser.add_argument("--https-proxy", default=os.environ.get("HTTPS_PROXY", DEFAULT_HTTPS_PROXY))
    parser.add_argument("--no-proxy", default=os.environ.get("NO_PROXY", DEFAULT_NO_PROXY))
    parser.add_argument("--output-dir", default=str(DEFAULT_OUT_DIR))
    parser.add_argument("--export-pptx", action="store_true", help="Also create the PPTX automatically from the generated HTML.")
    parser.add_argument("--browser-channel", choices=["chrome", "msedge", "chromium"], default="chrome")
    args = parser.parse_args(argv)
    args.manager = manager

    config = load_config(Path(args.config))
    config_report = config.get("report") or {}
    requested_report_month = args.report_month or parse_month(config_report.get("report_month"))
    requested_image = args.image_mth_dt or config_report.get("image_mth_dt")
    if args.from_bigquery:
        raw_source, report_month, resolved_image = (manager.complaints if manager else read_bigquery_complaints)(
            project=args.bq_project, dataset=args.bq_dataset, table=args.bq_raw_table,
            report_month=requested_report_month, image_mth_dt=requested_image,
            credentials=args.bq_credentials, https_proxy=args.https_proxy, no_proxy=args.no_proxy,
        )
    elif args.raw_file:
        raw_source = read_csv(Path(args.raw_file))
        resolved_image = requested_image or source_image_month(raw_source)
        if resolved_image and source_image_month(raw_source):
            selected_snapshot = parse_month(resolved_image)
            raw_source = [
                row for row in raw_source
                if parse_month(complaint_v2.first_present(row, ["IMAGE_MTH_DT", "image_mth_dt", "IMAGE_MTH", "image_mth"])) == selected_snapshot
            ]
        normalised_probe = complaint_v2.normalise_raw_rows(raw_source)
        report_month = requested_report_month or max((row["report_month"] for row in normalised_probe), default="")
        resolved_image = resolved_image or report_month
    else:
        raise ValueError("Use --from-bigquery or provide --raw-file.")
    if not report_month:
        raise ValueError("No report month could be resolved from complaint data.")
    normalised = complaint_v2.normalise_raw_rows(raw_source)
    complaint_image_month = parse_month(resolved_image) or report_month
    active_columns = set()
    for row in config["rows"]:
        if row.get("active_customer_source") == "bigquery":
            active_columns.add(str(row.get("active_customer_column") or "").strip())
    active_columns = sorted(column for column in active_columns if column)
    if args.from_bigquery and active_columns:
        active_rows = read_bigquery_active_customers(
            project=args.bq_project, dataset=args.bq_dataset, table=args.bq_active_customer_table,
            report_month=report_month, requested_columns=active_columns,
            credentials=args.bq_credentials, https_proxy=args.https_proxy, no_proxy=args.no_proxy,
        )
    elif args.active_customer_file and active_columns:
        active_rows = read_csv(Path(args.active_customer_file))
    elif not active_columns:
        active_rows = []
    else:
        raise ValueError(
            "With --raw-file, also provide --active-customer-file when any row uses "
            "active_customer_source = bigquery."
        )

    payload = calculate_payload(config, normalised, active_rows, report_month, complaint_image_month)
    output_dir = Path(args.output_dir)
    stem = str(config_report.get("output_stem") or "complaint_cpk_summary").strip()
    html_path = output_dir / f"{stem}_{report_month}.html"
    metrics_path = output_dir / f"{stem}_metrics_{report_month}.json"
    complaint_v2.render_locked(render_html, payload, html_path)
    metrics_path.parent.mkdir(parents=True, exist_ok=True)
    metrics_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    pptx_path = output_dir / f"{stem}_{report_month}.pptx"
    if args.export_pptx:
        export_pptx_from_html(html_path, pptx_path, args.browser_channel)
    print(f"HTML report: {html_path}")
    if args.export_pptx:
        print(f"PPTX report: {pptx_path}")
    print(f"Metrics audit: {metrics_path}")
    print(
        f"Report month: {report_month}; complaint IMAGE_MTH: {complaint_image_month}; "
        f"pages: {len(payload['pages'])}; rows per page: "
        + ", ".join(f"{page['page_id']}={len(page['rows'])}" for page in payload["pages"])
    )
    for warning in payload["warnings"]:
        print(f"WARNING: {warning}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
