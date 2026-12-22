"""
Generate complaint analysis pages directly from customer-level complaint raw data.

This workflow keeps the existing HTML/PPTX output format, but changes the data
and summarisation path:

1. Python reads complaint-level rows.
2. Python calculates monthly trend, MoM, Prior Year Avg, YTD Avg, top tables,
   candidate pain points, NRC highlights, and additional dimension candidates.
3. Python prepares a Productivity Suite prompt package with customer-level
   keyword evidence.
4. Optional Playwright or Selenium control opens https://ai.global.hsbc/ and
   submits the prompt package to the company GenAI Productivity Suite.
5. The returned JSON summary is validated and rendered with the existing fixed
   HTML/PPTX renderer.

Example:

  python generate_raw_complaint_productivity_suite_report.py ^
    --from-bigquery ^
    --report-month 2026-04 ^
    --analysis-feature product_channel ^
    --categories "Credit Cards & Reward+" ^
    --use-productivity-suite
"""

from __future__ import annotations

import argparse
import base64
import csv
import html
import json
import os
import re
import shutil
import subprocess
import tempfile
import time
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any, Dict, Iterable, List, Tuple

import generate_product_channel_analysis_pages as base


BASE_DIR = Path(__file__).resolve().parent
OUT_DIR = BASE_DIR / "product_channel_output"
PRODUCTIVITY_SUITE_AGENT_PROMPT_PATH = BASE_DIR / "RAW_COMPLAINT_PRODUCTIVITY_SUITE_AGENT_PROMPT.md"
DEFAULT_BQ_PROJECT = "hsbc-10505826-ihubhkds-prod"
DEFAULT_BQ_DATASET = "DS_AMH_WPB_DNA_CUS_CECR_PROD"
DEFAULT_BQ_RAW_TABLE = "consolidated_complaint_reporting_monthly_snapshot"
DEFAULT_BQ_CREDENTIALS = r"C:\Users\45340361\AppData\Roaming\gcloud\application_default_credentials.json"
DEFAULT_HTTPS_PROXY = "http://googleapis-prod.gcp.cloud.uk.hsbc:3128"
DEFAULT_NO_PROXY = ".hsbc"

DATE_FIELDS = [
    "BANK_FIRST_RECD_DT",
    "RESOLVED_DT",
]

REPORT_MONTH_DATE_FIELDS = [
    "BANK_FIRST_RECD_DT",
]

ID_FIELDS = [
    "COMPLAINT_ITEM_NUMBER",
    "COMPLAINT_REF_NUMBER",
]

COUNT_FIELDS = [
    "count_in_complaint_report",
    "COUNT_IN_COMPLAINT_REPORT",
    "complaint_volume",
    "COMPLAINT_VOLUME",
]

KEYWORD_FIELDS = [
    "keyword_field",
]

PS_FILE_INPUT_SELECTORS = [
    "#file-upload-input",
    "input[type='file']",
]

PS_UPLOAD_BUTTON_SELECTORS = [
    "label#ps-id-add-files[for='file-upload-input']",
    "#ps-id-add-files",
    "#ps-id-add-files > svg",
    "[data-testid='file-upload-input-label']",
    "button:has-text('+')",
    "[role='button']:has-text('+')",
    "button[aria-label*='添加']",
    "button[aria-label*='上传']",
    "button[aria-label*='Attach']",
    "button[aria-label*='Upload']",
]

PS_CHAT_INPUT_SELECTORS = [
    "#core-prompt-editor",
    "[data-testid='ps-id-context-editor']",
    "#ps-id-context-input-area [contenteditable='true']",
    "[data-testid='session-context-input-area'] [contenteditable='true']",
    "#ps-id-context-input-area [role='textbox']",
    "[data-testid='session-context-input-area'] [role='textbox']",
    "#ps-id-prompt-input-area [contenteditable='true']",
    "#ps-id-prompt-input-area div[role='textbox']",
    "#ps-id-chat-input-section [contenteditable='true']",
    "#ps-id-chat-input-section div[role='textbox']",
    "#_r_0_",
    "[contenteditable='true']",
    "div[role='textbox']",
    "textarea",
    "input[type='text']",
]

PS_SEND_SELECTORS = [
    "#ps-id-submit-context-button",
    "[data-testid='session-go-button']",
    "button#ps-id-submit-context-button[aria-label='提交提示词']",
    "button[aria-label='提交提示词']",
    "button[type='submit']",
    "button[aria-label*='发送']",
    "button[aria-label*='提交']",
    "button[aria-label*='Send']",
    "button[title*='Send']",
]

PS_RESPONSE_SELECTORS = [
    "#ps-id-virtuoso-chat-list .role-assistant",
    "#ps-id-virtuoso-chat-list [id$='-assistant']",
    "#ps-id-chat-area-root .role-assistant",
    ".exchange-card.role-assistant",
    ".role-assistant",
    "div[role='listitem'][exchange-card='true'].role-assistant",
    "[id$='-assistant']",
    "[class*='assistant']",
    "[class*='message']",
]

RAW_FIELD_ALIASES = {
    "future_complaint_category": ["future_complaint_category", "FUTURE_COMPLAINT_CATEGORY", "complaint_category", "COMPLAINT_CATEGORY"],
    "product_channel": ["product_channel", "PRODUCT_CHANNEL", "complaint_product_channel1", "COMPLAINT_PRODUCT_CHANNEL1"],
    "CUST_SEG": ["CUST_SEG", "cust_seg", "customer_segment_dna", "CUSTOMER_SEGMENT_DNA", "customer_segment_l1", "CUSTOMER_SEGMENT_L1"],
    "international": ["international", "INTERNATIONAL", "international_customer", "INTERNATIONAL_CUSTOMER"],
    "gc_indicator": ["gc_indicator", "GC_INDICATOR", "gc_flag_dna", "GC_FLAG_DNA"],
    # NRC_CUSTOMER is the raw-table source of truth. nrc_flag is retained only
    # as the derived NRC/NON_NRC field required by the shared report renderer.
    "nrc_customer": ["NRC_CUSTOMER", "nrc_customer"],
    "nr_china_nexus_indc": ["nr_china_nexus_indc", "NR_CHINA_NEXUS_INDC"],
    "l1_l2_list": [
        "l1_l2_list",
        "L1_L2_LIST",
    ],
    "areaissl1": ["areaissl1", "AREAISSL1"],
    "areaissl2": ["areaissl2", "AREAISSL2"],
    "areaissl3": ["areaissl3", "AREAISSL3"],
    "complaint_reason_code": ["complaint_reason_code", "COMPLAINT_REASON_CODE", "complaint_reason_desc", "COMPLAINT_REASON_DESC"],
    "case_type": ["case_type", "CASE_TYPE", "case_type_crms", "CASE_TYPE_CRMS"],
    "fraud_indicator": ["fraud_indicator", "FRAUD_INDICATOR", "fraud_indc", "FRAUD_INDC"],
    "journey_grouping": ["journey_grouping", "JOURNEY_GROUPING"],
}

def read_csv_rows(path: Path) -> List[Dict[str, Any]]:
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return [dict(row) for row in csv.DictReader(f)]


def read_data_dictionary(path: Path | None) -> List[Dict[str, Any]]:
    if not path or not path.exists():
        return []
    return read_csv_rows(path)


def coerce_raw_bigquery_value(value: Any) -> Any:
    """Preserve nested/repeated BigQuery RECORD values while coercing scalars."""
    if isinstance(value, dict):
        return {key: coerce_raw_bigquery_value(item) for key, item in value.items()}
    # BigQuery Row objects expose keys/items and may also behave like a tuple.
    # Resolve their named fields before the generic sequence branch, otherwise
    # nested STRUCT field names (L1/L2) can be lost.
    if hasattr(value, "keys"):
        try:
            return {
                key: coerce_raw_bigquery_value(value[key])
                for key in value.keys()
            }
        except (KeyError, TypeError, ValueError):
            pass
    if isinstance(value, (list, tuple)):
        return [coerce_raw_bigquery_value(item) for item in value]
    return base.coerce(base.serialise_bigquery_value(value))


def read_bigquery_raw_rows(
    *,
    project: str,
    dataset: str,
    table: str,
    report_month: str,
    image_mth_dt: str | None,
    analysis_feature: str | None,
    categories: List[str] | None,
    credentials_path: str | None,
    https_proxy: str | None,
    no_proxy: str | None,
) -> List[Dict[str, Any]]:
    """Read complaint-level raw rows directly from BigQuery.

    We pull a bounded history window rather than the full raw table:
    report month minus 17 months through report month. This covers the latest
    six-month trend, MoM checks, current-year YTD, and the complete previous
    calendar year when report_month is in the current year.
    """
    base.setup_bigquery_environment(credentials_path, https_proxy, no_proxy)
    os.environ["PROJECT"] = project
    try:
        from google.cloud import bigquery
    except ImportError as exc:
        raise RuntimeError(
            "google-cloud-bigquery is not installed. Install it with: "
            "pip install google-cloud-bigquery google-api-core db-dtypes pandas"
        ) from exc

    client = bigquery.Client(project=project)
    table_id = f"{project}.{dataset}.{table}"
    table_meta = client.get_table(table_id)
    schema_columns = {field.name.lower(): field.name for field in table_meta.schema}

    def existing_columns(candidates: Iterable[str]) -> List[str]:
        found = []
        for candidate in candidates:
            actual = schema_columns.get(str(candidate).lower())
            if actual and actual not in found:
                found.append(actual)
        return found

    required_candidates = []
    required_candidates.extend(DATE_FIELDS)
    required_candidates.extend(ID_FIELDS)
    required_candidates.extend(COUNT_FIELDS)
    required_candidates.extend(KEYWORD_FIELDS)
    required_candidates.append("IMAGE_MTH_DT")
    for aliases in RAW_FIELD_ALIASES.values():
        required_candidates.extend(aliases)
    selected_columns = existing_columns(required_candidates)
    date_column = next(iter(existing_columns(["BANK_FIRST_RECD_DT"])), None)
    image_column = next(iter(existing_columns(["IMAGE_MTH_DT", "image_mth_dt"])), None)
    if not date_column:
        raise ValueError(f"BANK_FIRST_RECD_DT was not found in BigQuery table schema: {table_id}")
    if not image_column:
        raise ValueError(f"IMAGE_MTH_DT was not found in BigQuery table schema: {table_id}")

    category_column = None
    if analysis_feature and categories:
        category_column = next(iter(existing_columns(RAW_FIELD_ALIASES.get(analysis_feature, [analysis_feature]))), None)
        if not category_column:
            print(f"No BigQuery column found for analysis feature {analysis_feature}; category filter will run in Python.")

    if not image_mth_dt:
        latest_query = f"SELECT MAX(`{image_column}`) AS image_mth_dt FROM `{table_id}`"
        latest_result = client.query(latest_query).result()
        image_mth_dt = next(latest_result).image_mth_dt
        if not image_mth_dt:
            raise ValueError(f"No IMAGE_MTH_DT found in BigQuery table: {table_id}")
        image_mth_dt = str(image_mth_dt)
        print(f"No --image-mth-dt supplied. Using latest IMAGE_MTH_DT: {image_mth_dt}")

    l1_l2_column = next(iter(existing_columns(RAW_FIELD_ALIASES["l1_l2_list"])), None)
    select_expressions = []
    for col in selected_columns:
        if l1_l2_column and col == l1_l2_column:
            # Make ARRAY<STRUCT<L1,L2>> transport independent of BigQuery
            # client Row/tuple behaviour. This keeps one source row per
            # complaint (no UNNEST) while preserving both nested field names.
            select_expressions.append(f"TO_JSON_STRING(`{col}`) AS `{col}`")
        else:
            select_expressions.append(f"`{col}`")
    select_clause = ",\n      ".join(select_expressions)
    category_filter_sql = ""
    query_parameters = [
        bigquery.ScalarQueryParameter("report_month_start", "DATE", f"{report_month}-01"),
        bigquery.ScalarQueryParameter("image_mth_dt", "DATE", image_mth_dt),
    ]
    if category_column and categories:
        category_filter_sql = f"""
      AND UPPER(TRIM(CAST(`{category_column}` AS STRING))) IN UNNEST(@category_values)"""
        query_parameters.append(
            bigquery.ArrayQueryParameter(
                "category_values",
                "STRING",
                [str(category).strip().upper() for category in categories if str(category).strip()],
            )
        )

    query = f"""
    SELECT
      {select_clause}
    FROM `{table_id}`
    WHERE `{date_column}` BETWEEN DATE_SUB(@report_month_start, INTERVAL 17 MONTH)
      AND LAST_DAY(@report_month_start, MONTH)
      AND `{image_column}` = @image_mth_dt
      {category_filter_sql}
    """
    job_config = bigquery.QueryJobConfig(query_parameters=query_parameters)
    print(f"Reading BigQuery raw complaint table: {table_id}")
    print(f"Filtering IMAGE_MTH_DT = {image_mth_dt}")
    print(f"Selecting {len(selected_columns)} required columns instead of SELECT *")
    if l1_l2_column:
        print(f"Preserving repeated RECORD {l1_l2_column} as JSON (without UNNEST)")
    else:
        print("WARNING: l1_l2_list was not found in the BigQuery top-level schema.")
    if category_column and categories:
        print(f"Pushing category filter to BigQuery: {category_column} IN {categories}")
    result = client.query(query, job_config=job_config).result()
    rows = []
    for row in result:
        rows.append({key: coerce_raw_bigquery_value(value) for key, value in dict(row).items()})
    return rows


def first_present(row: Dict[str, Any], names: Iterable[str]) -> Any:
    for name in names:
        if name in row and row.get(name) not in (None, ""):
            return row.get(name)
    return None


def normalise_yes_no(value: Any, yes_label: str = "Y", no_label: str = "N") -> str:
    text = str(value or "").strip().upper()
    if text in {"Y", "YES", "TRUE", "1", "NRC"}:
        return yes_label
    if text in {"N", "NO", "FALSE", "0", "NON_NRC", "NON-NRC"}:
        return no_label
    return text or no_label


def normalise_nrc_customer(value):
    text = str(value or "").strip()
    target = "NR (Mainland/Macau/Taiwan)"
    return ("NRC", target) if text.casefold() == target.casefold() else ("Non NRC", text or "Unclassified")


def normalise_l1_l2_list(value: Any) -> List[Dict[str, str]]:
    """Normalise ARRAY<STRUCT<L1 STRING, L2 STRING>> into distinct L1/L2 pairs.

    BigQuery returns repeated RECORD values as a sequence of Row-like objects.
    Local CSV fixtures may contain the equivalent JSON array of objects.
    """
    if value in (None, ""):
        return [{"L1": "Unclassified", "L2": "Unclassified"}]
    values: Any = value
    if isinstance(value, str):
        text = value.strip()
        if text.startswith("[") and text.endswith("]"):
            try:
                values = json.loads(text)
            except json.JSONDecodeError:
                values = [text]
        else:
            values = [text]
    if not isinstance(values, (list, tuple, set)):
        values = [values]

    pairs: List[Dict[str, str]] = []
    for item in values:
        record: Dict[str, Any] = {}
        if isinstance(item, dict):
            record = item
        elif hasattr(item, "keys"):
            try:
                record = dict(item)
            except (TypeError, ValueError):
                record = {}

        if record:
            casefolded = {str(key).upper(): val for key, val in record.items()}
            l1_raw = casefolded.get("L1")
            l2_raw = casefolded.get("L2")
        else:
            # Compatibility for a manually prepared CSV containing one label.
            l1_raw, l2_raw = item, None

        l1 = re.sub(r"\s+", " ", str(l1_raw or "")).strip() or "Unclassified"
        l2 = re.sub(r"\s+", " ", str(l2_raw or "")).strip() or "Unclassified"
        pair = {"L1": l1, "L2": l2}
        if pair not in pairs:
            pairs.append(pair)
    return pairs or [{"L1": "Unclassified", "L2": "Unclassified"}]


def parse_report_month(value: Any) -> str | None:
    if value in (None, ""):
        return None
    text = str(value).strip()
    # Accept YYYY-MM, YYYY/MM/DD, YYYY-MM-DD, and common timestamp prefixes.
    m = re.search(r"(20\d{2})[-/](\d{1,2})", text)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
    m = re.search(r"(\d{1,2})[-/]([A-Za-z]{3})[-/](20\d{2})", text)
    if m:
        months = {name: idx for idx, name in enumerate(["JAN", "FEB", "MAR", "APR", "MAY", "JUN", "JUL", "AUG", "SEP", "OCT", "NOV", "DEC"], start=1)}
        mon = months.get(m.group(2).upper())
        if mon:
            return f"{int(m.group(3)):04d}-{mon:02d}"
    return None


def row_weight(row):
    """Compatibility indicator only; actual volumes count distinct item IDs."""
    value = row.get("COMPLAINT_ITEM_NUMBER")
    return int(value is not None and str(value).strip() != "")


def keyword_text(row: Dict[str, Any]) -> str:
    parts = []
    for field in KEYWORD_FIELDS:
        value = row.get(field)
        if value not in (None, ""):
            parts.append(str(value).strip())
    return " | ".join(dict.fromkeys(parts))


def normalise_raw_row(row: Dict[str, Any]) -> Dict[str, Any] | None:
    month = parse_report_month(first_present(row, REPORT_MONTH_DATE_FIELDS))
    if not month:
        return None
    out = {"report_month": month, "complaint_volume": row_weight(row), "_raw": row}
    for field in ID_FIELDS + DATE_FIELDS:
        out[field] = first_present(row, [field])
    for target, aliases in RAW_FIELD_ALIASES.items():
        value = first_present(row, aliases)
        if target == "nr_china_nexus_indc":
            out["nrc_flag"], out["nr_china_nexus_indc"] = normalise_nrc_customer(value)
        elif target == "l1_l2_list":
            out[target] = normalise_l1_l2_list(value)
        elif target in {"international", "gc_indicator", "fraud_indicator"}:
            out[target] = normalise_yes_no(value)
        else:
            out[target] = base.normalise_category(value)
    out["keyword_text"] = keyword_text(row)
    return out


def normalise_raw_rows(rows: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    normalised = []
    for row in rows:
        item = normalise_raw_row(row)
        if item:
            normalised.append(item)
    return normalised


def complaint_item_identity(row):
    value = row.get("COMPLAINT_ITEM_NUMBER")
    if value is None or str(value).strip() == "":
        return None
    return str(value)


def aggregate_raw_rows(rows: List[Dict[str, Any]], extra_group_fields: Iterable[str] = ()) -> List[Dict[str, Any]]:
    """Aggregate complaint rows without exploding l1_l2_list.

    l1_l2_list is intentionally absent from group_fields. Its repeated RECORDs
    are expanded only by write_raw_evidence_csv, never by the numeric path used
    for monthly, MoM, prior-year, YTD, overall, or NRC metrics.
    """
    group_fields = [
        "report_month",
        "future_complaint_category",
        "product_channel",
        "CUST_SEG",
        "international",
        "gc_indicator",
        "nrc_flag",
        "areaissl1",
        "areaissl2",
        "areaissl3",
        "complaint_reason_code",
        "case_type",
        "fraud_indicator",
        "journey_grouping",
        "nrc_customer",
        "nr_china_nexus_indc",
    ]
    group_fields = list(dict.fromkeys([*group_fields, *extra_group_fields]))
    # Retain anonymous identity tokens through dimensional aggregation so totals
    # can union IDs across groups rather than sum overlapping distinct counts.
    identity_tokens = {}
    grouped = defaultdict(set)
    for row in rows:
        identity = complaint_item_identity(row)
        if identity is None:
            continue
        token = identity_tokens.setdefault(identity, len(identity_tokens))
        key = tuple(row.get(field) or "Unclassified" for field in group_fields)
        grouped[key].add(token)
    out = []
    for key, identities in grouped.items():
        item = dict(zip(group_fields, key))
        item["complaint_volume"] = len(identities)
        item["_distinct_complaint_tokens"] = sorted(identities)
        out.append(item)

    return out


def filter_raw_rows(
    rows: List[Dict[str, Any]],
    analysis_feature: str,
    category_value: str,
    report_month: str | None = None,
    nrc_only: bool = False,
    journey: str | None = None,
    future_category: str | None = None,
) -> List[Dict[str, Any]]:
    out = []
    for row in rows:
        if base.normalise_category(row.get(analysis_feature)) != category_value:
            continue
        if report_month and row.get("report_month") != report_month:
            continue
        if nrc_only and row.get("nrc_flag") != "NRC":
            continue
        if journey and (row.get("journey_grouping") or "Unclassified") != journey:
            continue
        if future_category and (row.get("future_complaint_category") or "Unclassified") != future_category:
            continue
        out.append(row)
    return out


def sample_keyword_evidence(rows: List[Dict[str, Any]], limit: int = 18) -> List[Dict[str, Any]]:
    """Return compact, anonymised keyword examples for the GenAI prompt.

    This intentionally excludes customer identifiers and keeps only the fields
    needed to interpret the complaint language.
    """
    evidence = []
    seen = set()
    for row in rows:
        text = re.sub(r"\s+", " ", row.get("keyword_text") or "").strip()
        if not text or text in seen:
            continue
        seen.add(text)
        evidence.append({
            "report_month": row.get("report_month"),
            "journey_grouping": row.get("journey_grouping"),
            "future_complaint_category": row.get("future_complaint_category"),
            "complaint_reason_code": row.get("complaint_reason_code"),
            "areaissl2": row.get("areaissl2"),
            "nrc_flag": row.get("nrc_flag"),
            "nrc_customer": row.get("nrc_customer"),
            "l1_l2_list": row.get("l1_l2_list"),
            "keyword_text": text[:900],
        })
        if len(evidence) >= limit:
            break
    return evidence


def keyword_themes(rows: List[Dict[str, Any]], limit: int = 12) -> List[Dict[str, Any]]:
    """Simple local keyword frequency helper for fallback and prompt context."""
    counter: Counter[str] = Counter()
    for row in rows:
        text = (row.get("keyword_text") or "").lower()
        for token in re.findall(r"[a-z][a-z\-]{3,}|[\u4e00-\u9fff]{2,}", text):
            if token in {"customer", "complaint", "issue", "please", "would", "could", "because", "about", "with", "from"}:
                continue
            counter[token] += 1
    return [{"term": term, "count": count} for term, count in counter.most_common(limit)]


def build_l1_metric_candidates(
    raw_rows: List[Dict[str, Any]],
    analysis_feature: str,
    category_value: str,
    report_month: str,
    nrc_only: bool = False,
) -> List[Dict[str, Any]]:
    """Calculate per-L1 current volume and MoM without duplicating within L1.

    Each distinct COMPLAINT_ITEM_NUMBER contributes once per classified L1 found
    in its repeated l1_l2_list. Empty/Unclassified L1 is excluded from metrics
    but remains available in raw evidence for narrative wording. Multiple L2
    records under the same L1 do not multiply that L1's volume. Different L1
    values remain multi-label and must not be summed to reconstruct the page
    total.
    """
    previous_month = base.month_add(report_month, -1)
    current = defaultdict(set)
    previous = defaultdict(set)
    for row in raw_rows:
        if base.normalise_category(row.get(analysis_feature)) != category_value:
            continue
        if nrc_only and row.get("nrc_flag") != "NRC":
            continue
        month = row.get("report_month")
        if month not in {report_month, previous_month}:
            continue
        distinct_l1 = set()
        for pair in row.get("l1_l2_list") or []:
            l1_value = str(pair.get("L1") or "").strip()
            if l1_value.casefold() in {"", "unclassified", "null", "none", "n/a", "na"}:
                continue
            distinct_l1.add(l1_value)
        identity = complaint_item_identity(row)
        if identity is None:
            continue
        target = current if month == report_month else previous
        for l1_value in distinct_l1:
            target[l1_value].add(identity)

    candidates = []
    for l1_value in sorted(set(current) | set(previous)):
        volume = len(current.get(l1_value, set()))
        previous_volume = len(previous.get(l1_value, set()))
        candidates.append({
            "l1_value": l1_value,
            "volume": volume,
            "previous_volume": previous_volume,
            "mom_rate": base.pct(volume, previous_volume),
        })
    return sorted(
        candidates,
        key=lambda item: (-item["volume"], -abs(item["mom_rate"]), item["l1_value"].casefold()),
    )


def build_l1_narrative_evidence_candidates(
    raw_rows: List[Dict[str, Any]],
    analysis_feature: str,
    category_value: str,
    report_month: str,
    nrc_only: bool = False,
    examples_per_l1: int = 8,
) -> List[Dict[str, Any]]:
    """Expose classified current-month L1 evidence for reliable item mapping.

    This is narrative/mapping evidence only. It deliberately contains no
    counts, shares, or rankings and therefore cannot become a competing numeric
    source of truth. One keyword example is retained once per L1 even when the
    complaint has several L2 records under that L1.
    """
    evidence: Dict[str, Dict[str, Any]] = {}
    for row in raw_rows:
        if row.get("report_month") != report_month:
            continue
        if base.normalise_category(row.get(analysis_feature)) != category_value:
            continue
        if nrc_only and row.get("nrc_flag") != "NRC":
            continue
        text = re.sub(r"\s+", " ", row.get("keyword_text") or "").strip()
        pairs_by_l1: Dict[str, set[str]] = defaultdict(set)
        for pair in row.get("l1_l2_list") or []:
            l1_value = str(pair.get("L1") or "").strip()
            if l1_value.casefold() in {"", "unclassified", "null", "none", "n/a", "na"}:
                continue
            l2_value = str(pair.get("L2") or "").strip()
            if l2_value.casefold() not in {"", "unclassified", "null", "none", "n/a", "na"}:
                pairs_by_l1[l1_value].add(l2_value)
            else:
                pairs_by_l1.setdefault(l1_value, set())
        for l1_value, l2_values in pairs_by_l1.items():
            item = evidence.setdefault(l1_value, {
                "l1_value": l1_value,
                "l2_values": set(),
                "keyword_examples": [],
            })
            item["l2_values"].update(l2_values)
            if text and text not in item["keyword_examples"] and len(item["keyword_examples"]) < examples_per_l1:
                item["keyword_examples"].append(text[:900])

    return [
        {
            "l1_value": item["l1_value"],
            "l2_values": sorted(item["l2_values"]),
            "keyword_examples": item["keyword_examples"],
        }
        for item in sorted(evidence.values(), key=lambda x: x["l1_value"].casefold())
    ]


def ranked_top_l1_targets(
    metric_candidates: List[Dict[str, Any]],
    evidence_candidates: List[Dict[str, Any]],
    limit: int = 3,
) -> List[Dict[str, Any]]:
    """Return the deterministic current-volume L1 targets for narrative output."""
    evidence_by_l1 = {
        str(item.get("l1_value") or "").casefold(): item
        for item in evidence_candidates
    }
    targets = []
    # Re-sort locally as a defensive guarantee: current volume descending,
    # absolute MoM descending, then L1 alphabetically for a stable final tie.
    ordered_candidates = sorted(
        metric_candidates,
        key=lambda item: (
            -int(item.get("volume") or 0),
            -abs(float(item.get("mom_rate") or 0)),
            str(item.get("l1_value") or "").casefold(),
        ),
    )
    # Previous-month-only L1 values are not current pain points.
    for candidate in ordered_candidates:
        if int(candidate.get("volume") or 0) <= 0:
            continue
        l1_value = str(candidate.get("l1_value") or "").strip()
        evidence = evidence_by_l1.get(l1_value.casefold(), {})
        targets.append({
            "rank": len(targets) + 1,
            "l1_value": l1_value,
            "volume": int(candidate.get("volume") or 0),
            "previous_volume": int(candidate.get("previous_volume") or 0),
            "mom_rate": candidate.get("mom_rate") or 0,
            "l2_values": evidence.get("l2_values") or [],
            "keyword_examples": evidence.get("keyword_examples") or [],
        })
        if len(targets) >= limit:
            break
    return targets


def enrich_payload_with_raw_evidence(
    payload: Dict[str, Any],
    raw_rows: List[Dict[str, Any]],
    analysis_feature: str,
    category_value: str,
    report_month: str,
) -> Dict[str, Any]:
    category_month_rows = filter_raw_rows(raw_rows, analysis_feature, category_value, report_month)
    payload["rawKeywordEvidence"] = sample_keyword_evidence(category_month_rows, 24)
    payload["rawKeywordThemes"] = keyword_themes(category_month_rows, 16)
    payload["l1PainPointMetricCandidates"] = build_l1_metric_candidates(
        raw_rows, analysis_feature, category_value, report_month
    )
    payload["nrcL1PainPointMetricCandidates"] = build_l1_metric_candidates(
        raw_rows, analysis_feature, category_value, report_month, nrc_only=True
    )
    payload["classifiedL1NarrativeEvidence"] = build_l1_narrative_evidence_candidates(
        raw_rows, analysis_feature, category_value, report_month
    )
    payload["nrcClassifiedL1NarrativeEvidence"] = build_l1_narrative_evidence_candidates(
        raw_rows, analysis_feature, category_value, report_month, nrc_only=True
    )
    payload["rankedTopL1PainPointTargets"] = ranked_top_l1_targets(
        payload["l1PainPointMetricCandidates"],
        payload["classifiedL1NarrativeEvidence"],
    )
    payload["rankedTopNrcL1HighlightTargets"] = ranked_top_l1_targets(
        payload["nrcL1PainPointMetricCandidates"],
        payload["nrcClassifiedL1NarrativeEvidence"],
    )

    for candidate in payload.get("fullPainPointCandidates", []):
        rows = filter_raw_rows(
            raw_rows,
            analysis_feature,
            category_value,
            report_month,
            journey=candidate.get("title"),
            future_category=candidate.get("category"),
        )
        candidate["keywordEvidence"] = sample_keyword_evidence(rows, 8)
        candidate["keywordThemes"] = keyword_themes(rows, 8)

    for candidate in payload.get("nrcHighlightCandidates", []):
        rows = filter_raw_rows(
            raw_rows,
            analysis_feature,
            category_value,
            report_month,
            nrc_only=True,
            journey=candidate.get("title"),
            future_category=candidate.get("category"),
        )
        candidate["keywordEvidence"] = sample_keyword_evidence(rows, 8)
        candidate["keywordThemes"] = keyword_themes(rows, 8)

    return payload


def build_raw_payloads(
    raw_rows: List[Dict[str, Any]],
    report_month: str,
    analysis_feature: str,
    categories: List[str] | None,
) -> List[Dict[str, Any]]:
    aggregate_rows = aggregate_raw_rows(raw_rows)
    if categories:
        category_values = [base.normalise_category(x) for x in categories]
    else:
        current_rows = [r for r in aggregate_rows if r.get("report_month") == report_month]
        groups = defaultdict(list)
        for row in current_rows:
            groups[base.normalise_category(row.get(analysis_feature))].append(row)
        totals = {key: base.sum_volume(group) for key, group in groups.items()}
        category_values = [k for k, _ in sorted(totals.items(), key=lambda x: x[1], reverse=True)[:8]]

    payloads = []
    for category_value in category_values:
        payload = base.rollup_category_payload(aggregate_rows, analysis_feature, category_value, report_month)
        payloads.append(enrich_payload_with_raw_evidence(payload, raw_rows, analysis_feature, category_value, report_month))
    return payloads


def build_productivity_prompt_package(
    payloads: List[Dict[str, Any]],
    field_dictionary: List[Dict[str, Any]],
    raw_agent_prompt: str,
) -> Dict[str, Any]:
    return {
        "agent_instructions": raw_agent_prompt,
        "field_dictionary": field_dictionary[:300],
        "pages": payloads,
        "strict_output_schema": {
            "pages": [
                {
                    "category_value": "string",
                    "headline": "concise string: maximum two short sentences",
                    "majorPainPoints": [{
                        "l1_value": "exact value from rankedTopL1PainPointTargets; return one item for each target in rank order",
                        "title": "concise string",
                        "metric": "",
                        "bullets": ["maximum 3 concise strings"],
                    }],
                    "nrcHighlights": [{
                        "l1_value": "exact value from rankedTopNrcL1HighlightTargets; return one item for each target in rank order",
                        "title": "concise string",
                        "metric": "",
                        "bullets": ["maximum 3 concise strings"],
                    }],
                    "dimensionInsights": [],
                    "resolutions": ["string"],
                    "dataCaveats": ["string"],
                }
            ]
        },
    }


def write_raw_evidence_csv(
    raw_rows: List[Dict[str, Any]],
    analysis_feature: str,
    payloads: List[Dict[str, Any]],
    report_month: str,
    out_path: Path,
    max_chars_per_chunk: int = 30000,
) -> Path:
    """Write category × NRC group × L1/L2 keyword evidence.

    Numeric reporting metrics still come from Python calculations. This file is
    only for GenAI to inspect customer-language evidence. To avoid exposing
    complaint-level identifiers or dates, keyword_field text is aggregated by
    report month, requested analysis feature/category, NRC_CUSTOMER group, and
    every L1/L2 pair in the complaint's l1_l2_list repeated RECORD.
    """
    categories = {base.normalise_category(p.get("category_value")) for p in payloads}
    fields = [
        "report_month",
        "analysis_feature",
        "category_value",
        "nrc_customer_group",
        "l1_value",
        "l2_value",
        "chunk_index",
        "chunk_count",
        "source_keyword_count",
        "keyword_field_text",
    ]
    texts_by_combination: Dict[Tuple[str, str, str, str], List[str]] = defaultdict(list)
    for row in raw_rows:
        if row.get("report_month") != report_month:
            continue
        category = base.normalise_category(row.get(analysis_feature))
        text = re.sub(r"\s+", " ", row.get("keyword_text") or "").strip()
        if category in categories and text:
            nrc_group = "NRC" if row.get("nrc_flag") == "NRC" else "Non NRC"
            default_pairs = [{"L1": "Unclassified", "L2": "Unclassified"}]
            for l1_l2_pair in row.get("l1_l2_list") or default_pairs:
                l1_value = str(l1_l2_pair.get("L1") or "Unclassified")
                l2_value = str(l1_l2_pair.get("L2") or "Unclassified")
                key = (category, nrc_group, l1_value, l2_value)
                texts_by_combination[key].append(text)

    output_rows = []
    for category, nrc_group, l1_value, l2_value in sorted(texts_by_combination):
        texts = texts_by_combination[(category, nrc_group, l1_value, l2_value)]
        chunks = []
        current = ""
        for text in texts:
            item = f"- {text}"
            if current and len(current) + len(item) + 1 > max_chars_per_chunk:
                chunks.append(current)
                current = item
            else:
                current = f"{current}\n{item}" if current else item
        if current:
            chunks.append(current)
        for idx, chunk in enumerate(chunks, start=1):
            output_rows.append({
                "report_month": report_month,
                "analysis_feature": analysis_feature,
                "category_value": category,
                "nrc_customer_group": nrc_group,
                "l1_value": l1_value,
                "l2_value": l2_value,
                "chunk_index": idx,
                "chunk_count": len(chunks),
                "source_keyword_count": len(texts),
                "keyword_field_text": chunk,
            })

    out_path.parent.mkdir(parents=True, exist_ok=True)
    with out_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(output_rows)
    return out_path


def write_prompt_package_docx(prompt_package: Dict[str, Any], out_path: Path) -> Path:
    """Write the JSON prompt package as .docx for upload-restricted web apps.

    This uses only the Python standard library to avoid an extra dependency on
    the work laptop. The document body is plain text containing a JSON package.
    """
    text = (
        "PRODUCTIVITY SUITE PROMPT PACKAGE\n"
        "This Word document contains a plain-text JSON package. Please parse the JSON below and follow "
        "agent_instructions exactly. Return JSON only using strict_output_schema.\n\n"
        "BEGIN_JSON\n"
        f"{json.dumps(prompt_package, indent=2, ensure_ascii=False)}\n"
        "END_JSON\n"
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    paragraphs = []
    for line in text.splitlines():
        escaped = html.escape(line)
        paragraphs.append(f"<w:p><w:r><w:t xml:space=\"preserve\">{escaped}</w:t></w:r></w:p>")
    document_xml = (
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
        "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">"
        f"<w:body>{''.join(paragraphs)}<w:sectPr/></w:body>"
        "</w:document>"
    )
    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", rels)
        zf.writestr("word/document.xml", document_xml)
    return out_path


def extract_json_object(text: str) -> Dict[str, Any]:
    text = text.strip()
    if not text:
        raise ValueError("Productivity Suite returned an empty response; no JSON object could be parsed.")
    fenced = re.search(r"```(?:json)?\s*(\{.*?\})\s*```", text, flags=re.S)
    if fenced:
        text = fenced.group(1)
    decoder = json.JSONDecoder()
    candidates = [0] if text.startswith("{") else []
    candidates.extend(match.start() for match in re.finditer(r"\{", text))
    seen = set()
    for start in candidates:
        if start in seen:
            continue
        seen.add(start)
        try:
            obj, _ = decoder.raw_decode(text[start:])
            if isinstance(obj, dict):
                return obj
        except json.JSONDecodeError:
            continue
    preview = text[:800].replace("\n", "\\n")
    raise ValueError(f"Could not parse a JSON object from Productivity Suite response. Response preview: {preview}")


CONTROL_CHAR_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def clean_summary_text(value: Any) -> str:
    """Normalize AI-returned text before it is embedded into HTML/JavaScript."""
    if value is None:
        return ""
    text = str(value)
    text = text.replace("\ufeff", "").replace("\u2028", " ").replace("\u2029", " ")
    text = CONTROL_CHAR_RE.sub(" ", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def clean_string_list(value: Any) -> List[str]:
    """Coerce AI-returned scalar/list content into a clean list of strings."""
    if value is None:
        return []
    if isinstance(value, list):
        source = value
    else:
        source = [value]
    cleaned = []
    for item in source:
        if isinstance(item, dict):
            item = item.get("text") or item.get("message") or item.get("title") or json.dumps(item, ensure_ascii=False)
        text = clean_summary_text(item)
        if text:
            cleaned.append(text)
    return cleaned


def clean_narrative_items(value: Any) -> List[Dict[str, Any]]:
    """Coerce narrative sections and enforce at most three bullets per item.

    Item count is capped only after deterministic L1 ranking is applied, so a
    non-compliant model response cannot push a required Top-3 L1 out merely by
    returning an extra item first.
    """
    if not isinstance(value, list):
        return []
    items = []
    for item in value:
        if isinstance(item, dict):
            title = clean_summary_text(item.get("title"))
            metric = clean_summary_text(item.get("metric"))
            l1_keys = ("l1_value", "L1", "l1", "primary_l1", "primaryL1")
            # Preserve the original model-output state when an already-cleaned
            # summary passes through this function again. Otherwise the empty
            # l1_value inserted by the first pass is incorrectly treated as an
            # explicit Unclassified mapping on the second pass.
            if "_l1_mapping_provided" in item:
                l1_mapping_provided = bool(item.get("_l1_mapping_provided"))
            else:
                l1_mapping_provided = any(key in item for key in l1_keys)
            raw_l1_value = next((item.get(key) for key in l1_keys if item.get(key) is not None), None)
            l1_value = clean_summary_text(raw_l1_value)
            bullets = clean_string_list(item.get("bullets"))[:3]
        else:
            title = clean_summary_text(item)
            metric = ""
            l1_value = ""
            l1_mapping_provided = False
            bullets = []
        if title or metric or bullets:
            items.append({
                "l1_value": l1_value,
                "_l1_mapping_provided": l1_mapping_provided,
                "title": title,
                "metric": metric,
                "bullets": bullets,
            })
    return items


L1_MATCH_STOPWORDS = {
    "about", "after", "also", "bank", "complaint", "complaints", "customer", "customers",
    "from", "have", "into", "issue", "issues", "more", "only", "other", "their", "there",
    "they", "this", "through", "under", "when", "where", "with", "without",
}


def l1_match_tokens(value: Any) -> set[str]:
    text = clean_summary_text(value).casefold()
    tokens = set()
    for token in re.findall(r"[a-z0-9][a-z0-9\-]{2,}|[\u4e00-\u9fff]{2,}", text):
        token = token.strip("-")
        if token in L1_MATCH_STOPWORDS:
            continue
        # Light stemming is enough to align common labels such as Card/Cards,
        # Payment/Payments and Service/Servicing without changing the wording.
        variants = {token}
        if token.endswith("ies") and len(token) > 4:
            variants.add(token[:-3] + "y")
        if token.endswith("ing") and len(token) > 5:
            variants.add(token[:-3])
            variants.add(token[:-3] + "e")
        if token.endswith("es") and len(token) > 4:
            variants.add(token[:-2])
        if token.endswith("s") and len(token) > 3:
            variants.add(token[:-1])
        tokens.update(variants)
    return tokens


def infer_l1_from_narrative(
    item: Dict[str, Any],
    candidates: List[Dict[str, Any]],
    evidence_candidates: List[Dict[str, Any]],
) -> Dict[str, Any] | None:
    """Resolve a missing/Unclassified mapping only when evidence is clear."""
    candidate_by_folded = {
        str(candidate.get("l1_value") or "").casefold(): candidate
        for candidate in candidates
        if str(candidate.get("l1_value") or "").strip()
    }
    if not candidate_by_folded:
        return None
    if len(candidate_by_folded) == 1:
        return next(iter(candidate_by_folded.values()))

    narrative = " ".join([
        clean_summary_text(item.get("title")),
        " ".join(clean_string_list(item.get("bullets"))),
    ]).strip()
    narrative_folded = narrative.casefold()
    narrative_tokens = l1_match_tokens(narrative)
    scored: List[Tuple[int, str, Dict[str, Any]]] = []
    for evidence in evidence_candidates:
        l1_value = str(evidence.get("l1_value") or "").strip()
        candidate = candidate_by_folded.get(l1_value.casefold())
        if not candidate:
            continue
        score = 0
        l1_tokens = l1_match_tokens(l1_value)
        l1_phrase = re.sub(r"\s+", " ", l1_value.casefold()).strip()
        if l1_phrase and l1_phrase in narrative_folded:
            score += 15
        score += 6 * len(narrative_tokens & l1_tokens)
        l2_tokens = set()
        for l2_value in evidence.get("l2_values") or []:
            l2_tokens.update(l1_match_tokens(l2_value))
        score += 3 * len(narrative_tokens & l2_tokens)
        keyword_tokens = set()
        for example in evidence.get("keyword_examples") or []:
            keyword_tokens.update(l1_match_tokens(example))
        score += min(6, len(narrative_tokens & keyword_tokens))
        scored.append((score, l1_value, candidate))

    if not scored:
        return None
    scored.sort(key=lambda result: (result[0], result[1].casefold()), reverse=True)
    best_score, _, best_candidate = scored[0]
    second_score = scored[1][0] if len(scored) > 1 else 0
    # Require a meaningful semantic signal and separation from alternatives.
    if best_score >= 6 and best_score >= second_score + 2:
        return best_candidate
    return None


def apply_python_l1_metrics(summary: Dict[str, Any], payload: Dict[str, Any]) -> Dict[str, Any]:
    """Enforce Top-3 current-volume L1 order and populate Python metrics."""
    caveats = summary.setdefault("dataCaveats", [])
    sections = [
        ("majorPainPoints", "rankedTopL1PainPointTargets", "classifiedL1NarrativeEvidence"),
        ("nrcHighlights", "rankedTopNrcL1HighlightTargets", "nrcClassifiedL1NarrativeEvidence"),
    ]
    for section_name, candidate_name, evidence_name in sections:
        candidates = payload.get(candidate_name) or []
        evidence_candidates = payload.get(evidence_name) or []
        by_l1 = {str(item.get("l1_value")): item for item in candidates}
        by_l1_folded = {key.casefold(): item for key, item in by_l1.items()}
        ranked_items = []
        used_l1 = set()
        for item in summary.get(section_name, []):
            requested_l1 = clean_summary_text(item.get("l1_value"))
            mapping_provided = bool(item.pop("_l1_mapping_provided", False))
            unclassified = requested_l1.casefold() in {"", "unclassified", "null", "none", "n/a", "na"}
            candidate = None if unclassified else (
                by_l1.get(requested_l1) or by_l1_folded.get(requested_l1.casefold())
            )
            # Only infer when the model omitted/Unclassified the mapping. An
            # explicit non-Top-3 L1 must not be silently relabelled because its
            # title/bullets may have been written from different evidence.
            if not candidate and unclassified:
                candidate = infer_l1_from_narrative(item, candidates, evidence_candidates)
                if candidate:
                    print(
                        f"Resolved {section_name} item '{item.get('title')}' to raw VoC L1 "
                        f"'{candidate['l1_value']}' from classified L1/L2/keyword evidence."
                    )
            if not candidate:
                reason = (
                    "did not map clearly to a ranked Top-3 L1"
                    if not mapping_provided or unclassified
                    else f"returned non-Top-3 L1 '{requested_l1}'"
                )
                caveat = f"{section_name} item '{item.get('title')}' {reason} and was omitted."
                if caveat not in caveats:
                    caveats.append(caveat)
                continue
            candidate_key = str(candidate["l1_value"]).casefold()
            if candidate_key in used_l1:
                caveat = f"Duplicate {section_name} item for L1 '{candidate['l1_value']}' was omitted."
                if caveat not in caveats:
                    caveats.append(caveat)
                continue
            used_l1.add(candidate_key)
            item["l1_value"] = candidate["l1_value"]
            delta = candidate["volume"] - candidate["previous_volume"]
            mom_text = "N/A" if candidate["previous_volume"] == 0 else base.fmt_pct(candidate["mom_rate"])
            item["metric"] = (
                f"{payload['report_month_label']}: {candidate['volume']:,}, "
                f"{delta:+,}/{mom_text} vs prior month"
            )
            item["_l1_rank"] = int(candidate.get("rank") or 999)
            ranked_items.append(item)
        ranked_items.sort(key=lambda item: item.pop("_l1_rank", 999))
        summary[section_name] = ranked_items[:3]
    return summary


def clean_dimension_items(value: Any) -> List[Dict[str, Any]]:
    """Coerce additional dimension insights to a stable, browser-safe schema."""
    if not isinstance(value, list):
        return []
    items = []
    for item in value:
        if isinstance(item, dict):
            title = clean_summary_text(item.get("title"))
            message = clean_summary_text(item.get("message"))
            evidence = clean_summary_text(item.get("evidence"))
        else:
            title = clean_summary_text(item)
            message = ""
            evidence = ""
        if title or message or evidence:
            items.append({"title": title, "message": message, "evidence": evidence})
    return items


def clean_productivity_summary(page: Dict[str, Any]) -> Dict[str, Any]:
    """Return only fields that the report renderer accepts, with safe text values."""
    return {
        "headline": clean_summary_text(page.get("headline")),
        "majorPainPoints": clean_narrative_items(page.get("majorPainPoints")),
        "nrcHighlights": clean_narrative_items(page.get("nrcHighlights")),
        # Temporarily disabled to keep the management-report page concise.
        "dimensionInsights": [],
        "resolutions": clean_string_list(page.get("resolutions")),
        "dataCaveats": clean_string_list(page.get("dataCaveats")),
    }


def escape_html_control_chars(html_path: Path) -> None:
    """Make renderer output browser-safe without changing the shared renderer.

    The shared HTML renderer embeds a PPTX ZIP helper. Some minified helper
    strings contain ZIP signatures such as PK\\x03\\x04. Depending on how the
    dependency was bundled, those can arrive in the HTML as literal control
    characters, which JavaScript parsers reject. Escaping them after rendering
    keeps this raw workflow self-contained and avoids touching the existing
    product-channel renderer.
    """
    text = html_path.read_text(encoding="utf-8")
    escaped = []
    changed = False
    for char in text:
        code = ord(char)
        if (code < 32 and char not in "\n\r\t") or code == 127:
            escaped.append(f"\\x{code:02x}")
            changed = True
        else:
            escaped.append(char)
    if changed:
        html_path.write_text("".join(escaped), encoding="utf-8")


def find_node_executable() -> str | None:
    """Return a usable Node.js executable for HTML syntax validation if available."""
    runtime_name = "node.exe" if os.name == "nt" else "node"
    candidates = [
        os.environ.get("NODE_EXE"),
        os.environ.get("NODE_BINARY"),
        os.environ.get("NODE_PATH"),
        str(
            Path.home()
            / ".cache"
            / "codex-runtimes"
            / "codex-primary-runtime"
            / "dependencies"
            / "node"
            / "bin"
            / runtime_name
        ),
    ]
    for candidate in candidates:
        if not candidate:
            continue
        path = Path(candidate)
        if path.is_dir():
            path = path / runtime_name
        if path.is_file():
            return str(path)
    return shutil.which("node") or shutil.which("node.exe")


def js_source_to_safe_eval_wrapper(name: str, source: str) -> str:
    """Wrap vendor JavaScript as ASCII-only base64 so inline HTML stays parseable.

    This raw workflow reuses the shared HTML renderer, which embeds PPTX export
    libraries as inline scripts. In some locked-down Windows environments those
    minified libraries can be written with parser-hostile bytes or copied in a
    way that breaks the generated page. Encoding the dependency text and
    decoding it in the browser keeps the report standalone while avoiding
    JavaScript syntax errors in the static HTML file.
    """
    encoded = base64.b64encode(source.encode("utf-8")).decode("ascii")
    chunks = [encoded[i : i + 12000] for i in range(0, len(encoded), 12000)]
    return (
        f"/* {name} is base64-wrapped by the raw Productivity Suite workflow. */\n"
        "(function(){\n"
        f"  const parts = {json.dumps(chunks)};\n"
        "  const binary = atob(parts.join(''));\n"
        "  const bytes = new Uint8Array(binary.length);\n"
        "  for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);\n"
        "  const code = new TextDecoder('utf-8').decode(bytes);\n"
        "  (0, eval)(code);\n"
        "})();"
    )


def render_pages_with_safe_embedded_js(pages: List[Tuple[Dict[str, Any], Dict[str, Any]]], html_path: Path) -> None:
    """Render with shared layout but safer raw-workflow dependency embedding."""
    original_reader = getattr(base, "read_js_dependency", None)
    if not callable(original_reader):
        base.render_pages(pages, html_path)
        replace_legacy_nrc_wording(html_path)
        enlarge_raw_pptx_fonts(html_path)
        return

    def safe_reader(name: str, env_var: str, candidates: List[Path]) -> str:
        source = original_reader(name, env_var, candidates)
        return js_source_to_safe_eval_wrapper(name, source)

    base.read_js_dependency = safe_reader
    try:
        base.render_pages(pages, html_path)
    finally:
        base.read_js_dependency = original_reader
    replace_legacy_nrc_wording(html_path)
    enlarge_raw_pptx_fonts(html_path)


def replace_legacy_nrc_wording(html_path: Path) -> None:
    """Keep the shared layout while stating the raw workflow's true NRC rule."""
    text = html_path.read_text(encoding="utf-8")
    text = text.replace(
        "NRC highlights are analysed separately using nrc_flag = NRC within the same selection.",
        "NRC highlights are analysed separately using nr_china_nexus_indc = 'NR (Mainland/Macau/Taiwan)' within the same selection.",
    )
    html_path.write_text(text, encoding="utf-8")


def enlarge_raw_pptx_fonts(html_path: Path) -> None:
    """Enlarge only the PPTX right-side narrative text.

    This single text box contains Major Pain Points, NRC Highlights, and
    Resolution / Pre-emptive measure. Titles, headline, charts, labels, and
    tables retain the shared renderer's original sizes.
    """
    text = html_path.read_text(encoding="utf-8")
    replacements = {
        "fontSize: 5.7,\n        color: \"111111\",": "fontSize: 7,\n        color: \"111111\",",
    }
    for old, new in replacements.items():
        text = text.replace(old, new)
    html_path.write_text(text, encoding="utf-8")


def validate_generated_html(html_path: Path) -> None:
    """Fail fast if the generated standalone HTML contains broken JavaScript."""
    text = html_path.read_text(encoding="utf-8")
    if CONTROL_CHAR_RE.search(text):
        raise ValueError(f"Generated HTML contains control characters: {html_path}")
    scripts = re.findall(r"(?is)<script[^>]*>(.*?)</script>", text)
    if not scripts:
        raise ValueError(f"Generated HTML has no script block to validate: {html_path}")
    node = find_node_executable()
    if not node:
        print("WARNING: Node.js not found; skipped generated HTML JavaScript syntax check. Set NODE_EXE to enable it.")
        return
    tmp_path = None
    try:
        with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as handle:
            tmp_path = Path(handle.name)
            handle.write("\n;\n".join(scripts))
        proc = subprocess.run([node, "--check", str(tmp_path)], capture_output=True, text=True)
        if proc.returncode:
            details = (proc.stderr or proc.stdout or "").strip()
            raise ValueError(f"Generated HTML JavaScript syntax check failed for {html_path}:\n{details}")
    finally:
        if tmp_path:
            tmp_path.unlink(missing_ok=True)


class ProductivitySuiteSeleniumClient:
    """Thin Selenium adapter for the HSBC Productivity Suite web chat.

    The site can change its DOM, so selectors are configurable. The default
    mode supports SSO/manual login, then uploads the generated prompt package
    through a file input and/or pastes the instruction text into the chat box.
    """

    def __init__(
        self,
        url: str,
        chrome_profile: str | None = None,
        chromedriver_path: str | None = None,
        chrome_binary: str | None = None,
        file_input_selector: str | None = None,
        chat_input_selector: str | None = None,
        send_selector: str | None = None,
        response_selector: str | None = None,
        wait_after_open: int = 45,
        response_timeout: int = 240,
    ) -> None:
        self.url = url
        self.chrome_profile = chrome_profile
        self.chromedriver_path = chromedriver_path
        self.chrome_binary = chrome_binary
        self.file_input_selector = file_input_selector or os.environ.get("PS_FILE_INPUT_SELECTOR")
        self.chat_input_selector = chat_input_selector or os.environ.get("PS_CHAT_INPUT_SELECTOR")
        self.send_selector = send_selector or os.environ.get("PS_SEND_SELECTOR")
        self.response_selector = response_selector or os.environ.get("PS_RESPONSE_SELECTOR")
        self.wait_after_open = wait_after_open
        self.response_timeout = response_timeout

    def ask(self, prompt_text: str, upload_files: List[Path]) -> str:
        try:
            from selenium import webdriver
            from selenium.webdriver.chrome.options import Options
            from selenium.webdriver.chrome.service import Service
            from selenium.webdriver.common.by import By
            from selenium.webdriver.support import expected_conditions as EC
            from selenium.webdriver.support.ui import WebDriverWait
        except ImportError as exc:
            raise RuntimeError("Selenium is not installed. Install selenium or run without --use-productivity-suite.") from exc

        options = Options()
        if self.chrome_profile:
            options.add_argument(f"--user-data-dir={self.chrome_profile}")
        if self.chrome_binary:
            options.binary_location = self.chrome_binary
        service = Service(executable_path=self.chromedriver_path) if self.chromedriver_path else None
        driver = webdriver.Chrome(service=service, options=options) if service else webdriver.Chrome(options=options)
        wait = WebDriverWait(driver, self.response_timeout)
        try:
            driver.get(self.url)
            print(f"Opened {self.url}. Complete SSO/login if prompted.")
            time.sleep(self.wait_after_open)

            if self.file_input_selector:
                file_input = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, self.file_input_selector)))
                file_input.send_keys("\n".join(str(p.resolve()) for p in upload_files if p.exists()))

            if self.chat_input_selector:
                chat = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, self.chat_input_selector)))
                chat.clear()
                chat.send_keys(prompt_text)
            else:
                print("No chat input selector supplied. Paste this prompt manually if needed:")
                print(prompt_text[:4000])

            if self.send_selector:
                wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, self.send_selector))).click()
            else:
                print("No send selector supplied. Please click Send manually in the browser.")

            if not self.response_selector:
                input("After Productivity Suite returns JSON, copy it to a .json file or press Enter to read page text...")
                return driver.find_element(By.TAG_NAME, "body").text

            end_time = time.time() + self.response_timeout
            last_text = ""
            while time.time() < end_time:
                elements = driver.find_elements(By.CSS_SELECTOR, self.response_selector)
                if elements:
                    current = elements[-1].text
                    if current and current == last_text and "}" in current:
                        return current
                    last_text = current
                time.sleep(3)
            return last_text
        finally:
            driver.quit()


class ProductivitySuitePlaywrightClient:
    """Playwright adapter for the HSBC Productivity Suite web chat.

    This avoids ChromeDriver / EdgeDriver by controlling an installed Chrome or
    Edge browser through Playwright's Chromium channel support.
    """

    def __init__(
        self,
        url: str,
        browser_channel: str = "chrome",
        user_data_dir: str | None = None,
        file_input_selector: str | None = None,
        upload_button_selector: str | None = None,
        chat_input_selector: str | None = None,
        send_selector: str | None = None,
        response_selector: str | None = None,
        wait_after_open: int = 45,
        response_timeout: int = 240,
        keep_browser_open: bool = False,
    ) -> None:
        self.url = url
        self.browser_channel = browser_channel
        self.user_data_dir = user_data_dir
        self.file_input_selector = file_input_selector or os.environ.get("PS_FILE_INPUT_SELECTOR")
        self.upload_button_selector = upload_button_selector or os.environ.get("PS_UPLOAD_BUTTON_SELECTOR")
        self.chat_input_selector = chat_input_selector or os.environ.get("PS_CHAT_INPUT_SELECTOR")
        self.send_selector = send_selector or os.environ.get("PS_SEND_SELECTOR")
        self.response_selector = response_selector or os.environ.get("PS_RESPONSE_SELECTOR")
        self.wait_after_open = wait_after_open
        self.response_timeout = response_timeout
        self.keep_browser_open = keep_browser_open

    @staticmethod
    def _locator_text(locator: Any) -> str:
        """Read current text from either an input/textarea or contenteditable editor."""
        for getter in (
            lambda: locator.input_value(timeout=1000),
            lambda: locator.inner_text(timeout=1000),
            lambda: locator.evaluate("(el) => el.value || el.textContent || ''"),
        ):
            try:
                return getter() or ""
            except Exception:
                continue
        return ""

    @staticmethod
    def _looks_filled(locator: Any, text: str) -> bool:
        """Confirm that Productivity Suite's rich editor actually received text."""
        actual = " ".join(ProductivitySuitePlaywrightClient._locator_text(locator).split())
        expected = " ".join(text.split())
        return bool(expected and actual and expected[:40] in actual)

    @staticmethod
    def _fill_chat(page: Any, locator: Any, text: str) -> None:
        """Fill Productivity Suite's rich text editor using robust fallbacks."""
        attempts = []
        try:
            locator.fill(text, timeout=3000)
            attempts.append("fill")
            if ProductivitySuitePlaywrightClient._looks_filled(locator, text):
                return
        except Exception:
            pass

        try:
            locator.click()
            page.keyboard.press("Control+A")
            page.keyboard.press("Backspace")
            page.keyboard.insert_text(text)
            attempts.append("keyboard.insert_text")
            page.wait_for_timeout(500)
            if ProductivitySuitePlaywrightClient._looks_filled(locator, text):
                return
        except Exception:
            pass

        try:
            page.context.grant_permissions(["clipboard-read", "clipboard-write"], origin="https://ai.global.hsbc")
            page.evaluate("(text) => navigator.clipboard.writeText(text)", text)
            locator.click()
            page.keyboard.press("Control+A")
            page.keyboard.press("Backspace")
            page.keyboard.press("Control+V")
            attempts.append("clipboard-paste")
            page.wait_for_timeout(500)
            if ProductivitySuitePlaywrightClient._looks_filled(locator, text):
                return
        except Exception:
            pass

        try:
            locator.evaluate(
                """(el, text) => {
                    const target = el.matches('textarea,input,[contenteditable="true"],[role="textbox"]')
                        ? el
                        : el.querySelector('textarea,input,[contenteditable="true"],[role="textbox"]') || el;
                    target.focus();
                    if (target.tagName === 'TEXTAREA' || target.tagName === 'INPUT') {
                        target.value = text;
                    } else {
                        const selection = window.getSelection();
                        const range = document.createRange();
                        range.selectNodeContents(target);
                        selection.removeAllRanges();
                        selection.addRange(range);
                        document.execCommand('delete');
                        document.execCommand('insertText', false, text);
                        if (!target.textContent || !target.textContent.includes(text.slice(0, 20))) {
                            target.textContent = text;
                        }
                    }
                    target.dispatchEvent(new InputEvent('beforeinput', {bubbles: true, inputType: 'insertText', data: text}));
                    target.dispatchEvent(new InputEvent('input', {bubbles: true, inputType: 'insertText', data: text}));
                    target.dispatchEvent(new Event('change', {bubbles: true}));
                }""",
                text,
            )
            attempts.append("dom-input-event")
            page.wait_for_timeout(500)
            if ProductivitySuitePlaywrightClient._looks_filled(locator, text):
                return
        except Exception:
            pass

        raise RuntimeError(f"Could not input chat prompt. Tried: {attempts or 'none'}")

    @staticmethod
    def _click_send(locator: Any) -> None:
        """Click Productivity Suite's send button after it becomes enabled."""
        try:
            locator.wait_for(state="visible", timeout=5000)
            locator.evaluate(
                """(el) => new Promise((resolve, reject) => {
                    const button = el.closest('button') || el;
                    const ready = () => !button.disabled && button.getAttribute('aria-disabled') !== 'true';
                    if (ready()) return resolve();
                    const started = Date.now();
                    const timer = setInterval(() => {
                        if (ready()) {
                            clearInterval(timer);
                            resolve();
                        } else if (Date.now() - started > 8000) {
                            clearInterval(timer);
                            reject(new Error('Send button stayed disabled'));
                        }
                    }, 200);
                })"""
            )
        except Exception:
            pass

        try:
            locator.click(timeout=5000)
            return
        except Exception:
            locator.evaluate("(el) => (el.closest('button') || el).click()")

    @staticmethod
    def _candidates(primary: str | None, defaults: List[str]) -> List[str]:
        items = [primary] if primary else []
        items.extend(defaults)
        return [item for item in dict.fromkeys(items) if item]

    @staticmethod
    def _first_visible(page: Any, selectors: List[str], timeout_ms: int = 2500) -> Tuple[Any | None, str | None]:
        for selector in selectors:
            locator = page.locator(selector).first
            try:
                locator.wait_for(state="visible", timeout=timeout_ms)
                return locator, selector
            except Exception:
                continue
        return None, None

    def ask(self, prompt_text: str, upload_files: List[Path]) -> str:
        try:
            from playwright.sync_api import sync_playwright
        except ImportError as exc:
            raise RuntimeError("Playwright is not installed. Install it with: pip install playwright") from exc

        with sync_playwright() as p:
            launch_kwargs: Dict[str, Any] = {"headless": False}
            if self.browser_channel != "chromium":
                launch_kwargs["channel"] = self.browser_channel

            browser = None
            if self.user_data_dir:
                context = p.chromium.launch_persistent_context(self.user_data_dir, **launch_kwargs)
                page = context.pages[0] if context.pages else context.new_page()
            else:
                browser = p.chromium.launch(**launch_kwargs)
                context = browser.new_context()
                page = context.new_page()

            try:
                page.goto(self.url, wait_until="domcontentloaded", timeout=60000)
                print(f"Opened {self.url}. Complete SSO/login if prompted.")
                time.sleep(self.wait_after_open)

                existing_uploads = [p for p in upload_files if p and p.exists()]
                if existing_uploads:
                    uploaded = False
                    for selector in self._candidates(self.file_input_selector, PS_FILE_INPUT_SELECTORS):
                        try:
                            file_input = page.locator(selector).first
                            file_input.wait_for(state="attached", timeout=4000)
                            file_input.set_input_files([str(path.resolve()) for path in existing_uploads])
                            print(f"Uploaded files through file input selector: {selector}")
                            uploaded = True
                            break
                        except Exception:
                            continue
                    if not uploaded:
                        upload_selectors = self._candidates(self.upload_button_selector, PS_UPLOAD_BUTTON_SELECTORS)
                        if self.file_input_selector:
                            upload_selectors.insert(0, self.file_input_selector)
                        upload_button, used_upload_selector = self._first_visible(page, upload_selectors, timeout_ms=4000)
                        if upload_button:
                            with page.expect_file_chooser(timeout=15000) as chooser_info:
                                upload_button.click()
                            chooser_info.value.set_files([str(path.resolve()) for path in existing_uploads])
                            print(f"Uploaded files through upload button selector: {used_upload_selector}")
                            uploaded = True
                    if uploaded:
                        for path in existing_uploads:
                            print(f"  - {path.resolve()}")
                        time.sleep(3)
                    else:
                        print("No file input selector supplied. Upload these files manually if needed:")
                        for path in existing_uploads:
                            print(f"  - {path.resolve()}")

                chat, used_chat_selector = self._first_visible(
                    page,
                    self._candidates(self.chat_input_selector, PS_CHAT_INPUT_SELECTORS),
                    timeout_ms=15000,
                )
                if chat:
                    print(f"Using chat input selector: {used_chat_selector}")
                    self._fill_chat(page, chat, prompt_text)
                else:
                    print("No chat input selector found. Paste this prompt manually if needed:")
                    print(prompt_text[:4000])

                response_selectors = self._candidates(self.response_selector, PS_RESPONSE_SELECTORS)
                response_start_counts: Dict[str, int] = {}
                for selector in response_selectors:
                    try:
                        response_start_counts[selector] = page.locator(selector).count()
                    except Exception:
                        response_start_counts[selector] = 0

                send, used_send_selector = self._first_visible(
                    page,
                    self._candidates(self.send_selector, PS_SEND_SELECTORS),
                    timeout_ms=15000,
                )
                if send:
                    print(f"Using send selector: {used_send_selector}")
                    self._click_send(send)
                else:
                    print("No send selector found. Please click Send manually in the browser.")

                deadline = time.time() + self.response_timeout
                last_text_by_selector: Dict[str, str] = {}
                while time.time() < deadline:
                    for selector in response_selectors:
                        elements = page.locator(selector)
                        count = elements.count()
                        if count > response_start_counts.get(selector, 0):
                            current = elements.nth(count - 1).inner_text(timeout=5000).strip()
                            if current and current == last_text_by_selector.get(selector) and "}" in current:
                                print(f"Using response selector: {selector}")
                                return current
                            if current:
                                last_text_by_selector[selector] = current
                    time.sleep(3)
                return next((text for text in last_text_by_selector.values() if text), "")
            finally:
                if self.keep_browser_open:
                    input("Press Enter to close browser...")
                context.close()
                if browser:
                    browser.close()


def call_productivity_suite(
    prompt_package: Dict[str, Any],
    prompt_package_upload_path: Path,
    raw_file: Path | None,
    data_dic: Path | None,
    raw_evidence_file: Path | None,
    args: argparse.Namespace,
) -> Dict[str, Any]:
    prompt_text = (
        "All complaint metrics use COUNT(DISTINCT COMPLAINT_ITEM_NUMBER), with no weights or reference-ID fallback. "
        "Please analyse the attached raw complaint prompt package and return strict JSON only. "
        "Do not include markdown, explanations, greetings, or text outside the JSON object. "
        "Use Python-calculated metrics as numeric source of truth. Use the aggregated keyword_field_text as primary "
        "customer-language evidence. Cross-reference l1_value/l2_value when wording every title and bullet, but do not "
        "treat L1/L2 as a golden source or use it to calculate volume, share, ranking, trend, or materiality. "
        "For Major Pain Points, return exactly the available rankedTopL1PainPointTargets in rank order. For NRC Highlights, return "
        "exactly the available rankedTopNrcL1HighlightTargets in rank order. These targets are Python-ranked by current-month L1 "
        "complaint volume. Return each target's exact l1_value as hidden metadata and leave metric empty. For each target, identify "
        "the concrete recurring problem only from aggregated keyword_field_text under that same L1, cross-reference its paired L2, "
        "and verify that the title and every bullet remain within that L1 evidence. Python will populate "
        "the visible L1-based volume and MoM without changing your title or bullets. Never attach an unrelated L1 to an item. "
        "Keep titles self-contained, plain and specific: explicitly name the product/process shown by the evidence (for example, "
        "credit card application rather than application), use approximately 5-9 words, and keep bullets to one concrete fact "
        "in preferably 12-18 words. Avoid opaque/opacity when the actual problem can be stated directly. Terms such as "
        "friction, gaps and challenges are acceptable when tied to a specific product, process or customer problem. "
        "Do not substitute, omit, duplicate or reorder the ranked target L1 values. "
        "For NRC Highlights, use only nrc_customer_group = NRC, which represents nr_china_nexus_indc = NR (Mainland/Macau/Taiwan)."
    )
    upload_files = [prompt_package_upload_path]
    if raw_file:
        upload_files.append(raw_file)
    if raw_evidence_file:
        upload_files.append(raw_evidence_file)
    if data_dic and data_dic.exists():
        upload_files.append(data_dic)
    if args.productivity_client == "playwright":
        client = ProductivitySuitePlaywrightClient(
            url=args.productivity_url,
            browser_channel=args.browser_channel,
            user_data_dir=args.playwright_user_data_dir,
            file_input_selector=args.file_input_selector,
            upload_button_selector=args.upload_button_selector,
            chat_input_selector=args.chat_input_selector,
            send_selector=args.send_selector,
            response_selector=args.response_selector,
            wait_after_open=args.wait_after_open,
            response_timeout=args.response_timeout,
            keep_browser_open=args.keep_browser_open,
        )
    else:
        client = ProductivitySuiteSeleniumClient(
            url=args.productivity_url,
            chrome_profile=args.chrome_profile,
            chromedriver_path=args.chromedriver_path,
            chrome_binary=args.chrome_binary,
            file_input_selector=args.file_input_selector,
            chat_input_selector=args.chat_input_selector,
            send_selector=args.send_selector,
            response_selector=args.response_selector,
            wait_after_open=args.wait_after_open,
            response_timeout=args.response_timeout,
        )
    response_text = client.ask(prompt_text, upload_files)
    first_page = (prompt_package.get("pages") or [{}])[0]
    response_stem = base.output_stem(first_page.get("analysis_feature") or "report")
    response_month = first_page.get("report_month") or "unknown_month"
    raw_response_path = Path(args.out_dir) / f"{response_stem}_productivity_response_raw_{response_month}.txt"
    raw_response_path.parent.mkdir(parents=True, exist_ok=True)
    raw_response_path.write_text(response_text or "", encoding="utf-8")
    try:
        return extract_json_object(response_text)
    except ValueError as exc:
        print(f"WARNING: Productivity Suite response was not valid JSON. Raw response saved to: {raw_response_path}")
        print(f"WARNING: {exc}")
        print("Continuing with local fallback summaries so the HTML report can still be generated.")
        return {
            "pages": [],
            "_parse_error": str(exc),
            "_raw_response_path": str(raw_response_path),
        }


def summaries_from_productivity_result(result: Dict[str, Any], payloads: List[Dict[str, Any]]) -> Dict[str, Dict[str, Any]]:
    by_category = {}
    for page in result.get("pages", []):
        category = base.normalise_category(page.get("category_value"))
        if category:
            by_category[category] = clean_productivity_summary(page)
    # Ensure every page has a valid fallback.
    for payload in payloads:
        cat = payload["category_value"]
        if cat not in by_category:
            by_category[cat] = clean_productivity_summary(base.local_product_summary(payload))
    return by_category


def main() -> int:
    parser = argparse.ArgumentParser(description="Raw complaint + Productivity Suite report workflow")
    parser.add_argument("--raw-file", help="Customer-level complaint raw CSV.")
    parser.add_argument("--from-bigquery", action="store_true", help="Read customer-level complaint raw data directly from BigQuery.")
    parser.add_argument("--bq-project", default=os.environ.get("PROJECT", DEFAULT_BQ_PROJECT))
    parser.add_argument("--bq-dataset", default=os.environ.get("BQ_DATASET", DEFAULT_BQ_DATASET))
    parser.add_argument("--bq-raw-table", default=os.environ.get("BQ_RAW_TABLE", DEFAULT_BQ_RAW_TABLE))
    parser.add_argument("--bq-credentials", default=os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", DEFAULT_BQ_CREDENTIALS))
    parser.add_argument("--https-proxy", default=os.environ.get("HTTPS_PROXY", DEFAULT_HTTPS_PROXY))
    parser.add_argument("--no-proxy", default=os.environ.get("NO_PROXY", DEFAULT_NO_PROXY))
    parser.add_argument("--data-dic", default=str(BASE_DIR / "DATA_DIC.csv"), help="Optional DATA_DIC.csv path.")
    parser.add_argument("--report-month", required=True, help="YYYY-MM report month.")
    parser.add_argument(
        "--image-mth-dt",
        help="Optional BigQuery IMAGE_MTH_DT snapshot date, e.g. 2026-06-30. If omitted, the latest IMAGE_MTH_DT is used.",
    )
    parser.add_argument("--analysis-feature", default="product_channel")
    parser.add_argument("--categories", nargs="*", help="Optional category values under the analysis feature.")
    parser.add_argument("--use-productivity-suite", action="store_true", help="Submit the prompt package to Productivity Suite.")
    parser.add_argument(
        "--productivity-client",
        choices=["playwright", "selenium"],
        default="playwright",
        help="Browser automation backend. Playwright is recommended when ChromeDriver/EdgeDriver is unavailable.",
    )
    parser.add_argument("--productivity-url", default="https://ai.global.hsbc/")
    parser.add_argument("--chrome-profile", help="Optional Chrome user-data-dir for SSO persistence.")
    parser.add_argument(
        "--chromedriver-path",
        default=os.environ.get("CHROMEDRIVER_PATH"),
        help="Optional local/company-approved chromedriver.exe path. Can also be set via CHROMEDRIVER_PATH.",
    )
    parser.add_argument(
        "--chrome-binary",
        default=os.environ.get("CHROME_BINARY"),
        help="Optional Chrome executable path if Chrome is not auto-detected. Can also be set via CHROME_BINARY.",
    )
    parser.add_argument(
        "--browser-channel",
        default="chrome",
        choices=["chrome", "msedge", "chromium"],
        help="Playwright browser channel. Use chrome or msedge to control the installed work-laptop browser.",
    )
    parser.add_argument("--playwright-user-data-dir", help="Optional persistent Playwright profile directory for SSO persistence.")
    parser.add_argument("--keep-browser-open", action="store_true", help="Keep Playwright browser open after the workflow finishes.")
    parser.add_argument("--file-input-selector", help="CSS selector for Productivity Suite file upload input.")
    parser.add_argument("--upload-button-selector", help="CSS selector for the Productivity Suite + / upload button.")
    parser.add_argument("--chat-input-selector", help="CSS selector for Productivity Suite chat input.")
    parser.add_argument("--send-selector", help="CSS selector for Send button.")
    parser.add_argument("--response-selector", help="CSS selector for generated assistant response.")
    parser.add_argument("--wait-after-open", type=int, default=45)
    parser.add_argument("--response-timeout", type=int, default=240)
    parser.add_argument("--summary-json", help="Use an existing Productivity Suite JSON response instead of Selenium.")
    parser.add_argument("--out-dir", default=str(OUT_DIR))
    args = parser.parse_args()

    raw_file = Path(args.raw_file) if args.raw_file else None
    data_dic = Path(args.data_dic) if args.data_dic else None
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    analysis_feature = base.normalise_analysis_feature(args.analysis_feature)
    if args.from_bigquery:
        raw_source_rows = read_bigquery_raw_rows(
            project=args.bq_project,
            dataset=args.bq_dataset,
            table=args.bq_raw_table,
            report_month=args.report_month,
            image_mth_dt=args.image_mth_dt,
            analysis_feature=analysis_feature,
            categories=args.categories,
            credentials_path=args.bq_credentials,
            https_proxy=args.https_proxy,
            no_proxy=args.no_proxy,
        )
    elif raw_file:
        raw_source_rows = read_csv_rows(raw_file)
    else:
        raise ValueError("Provide either --raw-file or --from-bigquery.")

    raw_rows = normalise_raw_rows(raw_source_rows)
    if not raw_rows:
        raise ValueError("No usable raw complaint rows found. Check date columns and CSV headers.")

    def has_classified_l1(row: Dict[str, Any]) -> bool:
        return any(
            str(pair.get("L1") or "").strip().casefold()
            not in {"", "unclassified", "null", "none", "n/a", "na"}
            for pair in row.get("l1_l2_list") or []
        )

    classified_rows = sum(has_classified_l1(row) for row in raw_rows)
    classified_nrc_rows = sum(
        has_classified_l1(row) and row.get("nrc_flag") == "NRC"
        for row in raw_rows
    )
    print(
        f"Parsed classified VoC L1/L2 rows: {classified_rows}/{len(raw_rows)} overall; "
        f"{classified_nrc_rows} NRC rows."
    )
    if classified_rows == 0:
        print(
            "WARNING: No classified L1 values were parsed from l1_l2_list. "
            "Check the BigQuery select log or the raw CSV representation before using item-level L1 metrics."
        )

    payloads = build_raw_payloads(raw_rows, args.report_month, analysis_feature, args.categories)
    for payload in payloads:
        l1_values = [item["l1_value"] for item in payload.get("l1PainPointMetricCandidates", [])]
        nrc_l1_values = [item["l1_value"] for item in payload.get("nrcL1PainPointMetricCandidates", [])]
        ranked_l1 = [
            (item["rank"], item["l1_value"], item["volume"])
            for item in payload.get("rankedTopL1PainPointTargets", [])
        ]
        ranked_nrc_l1 = [
            (item["rank"], item["l1_value"], item["volume"])
            for item in payload.get("rankedTopNrcL1HighlightTargets", [])
        ]
        print(
            f"L1 metric candidates for {payload['category_value']}: "
            f"overall={len(l1_values)} {l1_values}; NRC={len(nrc_l1_values)} {nrc_l1_values}"
        )
        print(
            f"Ranked Top L1 targets for {payload['category_value']}: "
            f"Major={ranked_l1}; NRC={ranked_nrc_l1}"
        )
    field_dictionary = read_data_dictionary(data_dic)
    raw_agent_prompt = PRODUCTIVITY_SUITE_AGENT_PROMPT_PATH.read_text(encoding="utf-8")
    prompt_package = build_productivity_prompt_package(payloads, field_dictionary, raw_agent_prompt)

    stem = base.output_stem(analysis_feature)
    package_path = out_dir / f"{stem}_raw_productivity_prompt_package_{args.report_month}.json"
    package_upload_path = out_dir / f"{stem}_raw_productivity_prompt_package_{args.report_month}.docx"
    payload_path = out_dir / f"{stem}_raw_payloads_{args.report_month}.json"
    raw_evidence_path = out_dir / f"{stem}_raw_keyword_evidence_{args.report_month}.csv"
    summaries_path = out_dir / f"{stem}_raw_summaries_{args.report_month}.json"
    html_path = out_dir / f"{stem}_raw_analysis_{args.report_month}.html"
    package_path.write_text(json.dumps(prompt_package, indent=2, ensure_ascii=False), encoding="utf-8")
    write_prompt_package_docx(prompt_package, package_upload_path)
    payload_path.write_text(json.dumps(payloads, indent=2, ensure_ascii=False), encoding="utf-8")
    write_raw_evidence_csv(raw_rows, analysis_feature, payloads, args.report_month, raw_evidence_path)

    if args.summary_json:
        result = json.loads(Path(args.summary_json).read_text(encoding="utf-8"))
    elif args.use_productivity_suite:
        result = call_productivity_suite(prompt_package, package_upload_path, raw_file, data_dic, raw_evidence_path, args)
    else:
        result = {"pages": []}

    summaries_by_category = summaries_from_productivity_result(result, payloads)
    pages = []
    validations = []
    for payload in payloads:
        summary = clean_productivity_summary(summaries_by_category[payload["category_value"]])
        summary = apply_python_l1_metrics(summary, payload)
        validation = base.validate_summary(summary, payload)
        validations.append({"category_value": payload["category_value"], **validation})
        if not validation["passed"]:
            # Keep the workflow publishable; validation issues are written out
            # for review, but the fixed renderer still uses the best available
            # summary so the analyst can inspect the draft.
            summary.setdefault("dataCaveats", []).extend(validation["issues"])
        pages.append((payload, summary))

    summaries_path.write_text(json.dumps([summary for _, summary in pages], indent=2, ensure_ascii=False), encoding="utf-8")
    (out_dir / f"{stem}_raw_validation_{args.report_month}.json").write_text(json.dumps(validations, indent=2), encoding="utf-8")
    render_pages_with_safe_embedded_js(pages, html_path)
    escape_html_control_chars(html_path)
    validate_generated_html(html_path)

    print(f"HTML report: {html_path}")
    print(f"Prompt package: {package_path}")
    print(f"Prompt package upload file: {package_upload_path}")
    print(f"Payloads: {payload_path}")
    print(f"Raw keyword evidence: {raw_evidence_path}")
    print(f"Summaries: {summaries_path}")
    print(f"Pages: {len(pages)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
