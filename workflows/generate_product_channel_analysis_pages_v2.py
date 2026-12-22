"""
Generate complaint analysis pages from one multidimensional aggregated complaint
table. By default pages are grouped by product_channel, but the same workflow can
render pages by CUST_SEG, international, gc_indicator, or another
dimension available in the aggregated table.

Default demo:
  python generate_product_channel_analysis_pages.py --mock

From local CSV/JSON:
  python generate_product_channel_analysis_pages.py --from-file calculated_tables/multidim_monthly_agg.csv --report-month 2026-04

From BigQuery end-to-end:
  python generate_product_channel_analysis_pages.py --from-bigquery --refresh-bigquery --report-month 2026-04

By another analysis feature:
  python generate_product_channel_analysis_pages.py --mock --analysis-feature CUST_SEG --categories Premier International

Optional GPT:
  set OPENAI_API_KEY=...
  set OPENAI_MODEL=gpt-5-mini
  python generate_product_channel_analysis_pages.py --mock --use-gpt
"""

from __future__ import annotations

import argparse
import base64
import csv
import datetime as dt
import decimal
import json
import os
import random
import shutil
import subprocess
import sys
import tempfile
import urllib.request
import zipfile
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, Iterable, List, Tuple


BASE_DIR = Path(__file__).resolve().parent
OUT_DIR = BASE_DIR / "product_channel_output"
PROMPT_PATH = BASE_DIR / "PRODUCT_CHANNEL_ANALYSIS_AGENT_PROMPT.md"
VENDOR_DIR = BASE_DIR / "assets" / "vendor"
PROJECT_NODE_MODULES = BASE_DIR / "node_modules"
CODEX_NODE_MODULES = (
    Path.home()
    / ".cache"
    / "codex-runtimes"
    / "codex-primary-runtime"
    / "dependencies"
    / "node"
    / "node_modules"
)
PPTXGEN_MIN_JS_CANDIDATES = [
    VENDOR_DIR / "pptxgen.min.js",
    PROJECT_NODE_MODULES / "pptxgenjs" / "dist" / "pptxgen.min.js",
    CODEX_NODE_MODULES / "pptxgenjs" / "dist" / "pptxgen.min.js",
]
JSZIP_MIN_JS_CANDIDATES = [
    VENDOR_DIR / "jszip.min.js",
    PROJECT_NODE_MODULES / "jszip" / "dist" / "jszip.min.js",
    CODEX_NODE_MODULES / "jszip" / "dist" / "jszip.min.js",
]

# BigQuery defaults mirror the notebook setup shown in the workshop screenshot.
# They can all be overridden by CLI arguments or environment variables, so the
# script can run in different user machines / projects without code changes.
DEFAULT_BQ_SQL_PATH = BASE_DIR / "sql" / "create_multidim_complaint_agg_table.sql"
DEFAULT_BQ_PROJECT = "hsbc-10505826-ihubhkds-prod"
DEFAULT_BQ_DATASET = "DS_AMH_WPB_DNA_CUS_CECR_PROD"
DEFAULT_BQ_AGG_TABLE = "calc_complaint_multidim_monthly_agg"
DEFAULT_BQ_CREDENTIALS = r"C:\Users\45340361\AppData\Roaming\gcloud\application_default_credentials.json"


def node_path_candidates(package_name: str, relative_file: str) -> List[Path]:
    """Return dependency candidates declared through NODE_PATH, if any."""
    candidates = []
    for raw_path in os.environ.get("NODE_PATH", "").split(os.pathsep):
        if raw_path.strip():
            candidates.append(Path(raw_path.strip()) / package_name / relative_file)
    return candidates


def read_js_dependency(name: str, env_var: str, candidates: List[Path]) -> str:
    """Load a browser JS dependency for embedding into the standalone HTML.

    The report is often generated on a different machine from the one that reads
    it, so the final HTML must embed these libraries instead of referencing local
    paths. Prefer project-local vendor files for portability; fall back to
    explicit env vars or local node_modules only at generation time.
    """
    env_path = os.environ.get(env_var)
    paths = ([Path(env_path)] if env_path else []) + candidates
    seen = set()
    unique_paths = []
    for path in paths:
        key = str(path)
        if key not in seen:
            seen.add(key)
            unique_paths.append(path)

    for path in unique_paths:
        if path.exists():
            return path.read_text(encoding="utf-8")

    searched = "\n".join(f"  - {p}" for p in unique_paths)
    raise FileNotFoundError(
        f"Cannot find {name} for HTML PPTX export.\n"
        f"Searched:\n{searched}\n\n"
        f"Fix options:\n"
        f"1. Keep {name} under {VENDOR_DIR} so the project is portable; or\n"
        f"2. Set {env_var} to the approved local min.js path; or\n"
        f"3. Install the package under project node_modules."
    )
DEFAULT_BQ_HTTPS_PROXY = "http://googleapis-prod.gcp.cloud.uk.hsbc:3128"
DEFAULT_BQ_NO_PROXY = ".hsbc"

RED = "#a81414"
DEEP_RED = "#880000"
BLACK = "#050505"
GREY = "#b8b8b8"
LIGHT_GREY = "#ededed"
GREEN_SOFT = "#dbeed7"
RED_SOFT = "#f4d0d0"

DIMENSIONS_TO_EXPLORE = [
    "future_complaint_category",
    "CUST_SEG",
    "international",
    "gc_indicator",
    "nr_china_nexus_indc",
    "areaissl1",
    "areaissl2",
    "areaissl3",
    "complaint_reason_code",
    "case_type",
    "fraud_indicator",
]

# Values such as "N" or "Unclassified" usually do not create a useful business
# insight on their own, so the fallback summariser avoids surfacing them as
# standalone dimension hotspots.
LOW_SIGNAL_VALUES = {"", "N", "NO", "FALSE", "0", "UNCLASSIFIED", "-", "NONE", "NULL"}

# Business users may refer to a feature with spaces, mixed casing, or legacy
# names. Normalising here lets CLI/Copilot prompts stay business-friendly while
# the code still uses the actual aggregate-table column names.
ANALYSIS_FEATURE_ALIASES = {
    "product_channel": "product_channel",
    "product channel": "product_channel",
    "cust_seg": "CUST_SEG",
    "cust seg": "CUST_SEG",
    "CUST_SEG": "CUST_SEG",
    "nrc_flag": "nrc_flag",
    "nrc flag": "nrc_flag",
    "nrc": "nrc_flag",
    "gc_indicator": "gc_indicator",
    "gc indicator": "gc_indicator",
    "gc": "gc_indicator",
    "nr_china_nexus_indc": "nr_china_nexus_indc",
    "nr china nexus": "nr_china_nexus_indc",
    "nr_china_nexus": "nr_china_nexus_indc",
    "china nexus": "nr_china_nexus_indc",
}

# These feature pages are segment / flag views rather than product views. For
# them, the bottom-left top-10 movement table should show issue categories, not
# journey grouping, while keeping the same volume/MoM structure and styling.
FUTURE_CATEGORY_TABLE_FEATURES = {
    "nrc_flag",
    "nr_china_nexus_indc",
    "gc_indicator",
    "CUST_SEG",
}


def normalise_category(value: Any) -> str:
    text = str(value if value is not None else "").strip()
    return text or "Unclassified"


def normalise_analysis_feature(feature: str) -> str:
    key = str(feature or "").strip().lower().replace("-", " ").replace("__", "_")
    key = " ".join(key.split())
    underscore_key = key.replace(" ", "_")
    return ANALYSIS_FEATURE_ALIASES.get(key) or ANALYSIS_FEATURE_ALIASES.get(underscore_key) or underscore_key


def table_group_field_for_feature(analysis_feature: str) -> str:
    if analysis_feature in FUTURE_CATEGORY_TABLE_FEATURES:
        return "future_complaint_category"
    return "journey_grouping"


def display_feature_name(feature: str) -> str:
    return feature.replace("_", " ").title()


def business_field_label(field: str) -> str:
    labels = {
        "future_complaint_category": "future complaint category",
        "CUST_SEG": "customer segment",
        "international": "international customer flag",
        "gc_indicator": "GC indicator",
        "nr_china_nexus_indc": "NR China Nexus",
        "areaissl1": "issue area level 1",
        "areaissl2": "issue area level 2",
        "areaissl3": "issue area level 3",
        "complaint_reason_code": "complaint reason",
        "case_type": "case type",
        "fraud_indicator": "fraud indicator",
        "journey_grouping": "journey grouping",
        "product_channel": "product channel",
    }
    return labels.get(field, display_feature_name(field).lower())


def output_stem(analysis_feature: str) -> str:
    if analysis_feature == "product_channel":
        return "product_channel"
    stem = "".join(ch if ch.isalnum() or ch in ("_", "-") else "_" for ch in analysis_feature.lower())
    return stem.strip("_") or "analysis"


def coerce(value: Any) -> Any:
    if value is None:
        return None
    text = str(value).strip()
    if text == "":
        return None
    try:
        if "." in text:
            return float(text)
        return int(text)
    except ValueError:
        return text


def read_rows(path: Path) -> List[Dict[str, Any]]:
    # Local-file mode is useful for Copilot-only runs or offline testing, where
    # the calculated BigQuery table has already been downloaded as CSV/JSON.
    if path.suffix.lower() == ".json":
        data = json.loads(path.read_text(encoding="utf-8"))
        rows = data if isinstance(data, list) else data.get("rows", [])
        return [{k: coerce(v) for k, v in r.items()} for r in rows]
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        return [{k: coerce(v) for k, v in r.items()} for r in csv.DictReader(f)]


def setup_bigquery_environment(credentials_path: str | None, https_proxy: str | None, no_proxy: str | None) -> None:
    # The BigQuery client reads authentication and proxy settings from
    # environment variables. Setting them here keeps the workflow self-contained.
    if credentials_path:
        os.environ["GOOGLE_APPLICATION_CREDENTIALS"] = credentials_path
    if https_proxy:
        os.environ["HTTPS_PROXY"] = https_proxy
        os.environ["https_proxy"] = https_proxy
    if no_proxy:
        os.environ["NO_PROXY"] = no_proxy
        os.environ["no_proxy"] = no_proxy


def render_bigquery_sql(sql_path: Path, project: str, dataset: str, agg_table: str, report_month: str) -> str:
    # The SQL file is kept as a reusable template. At runtime we inject the
    # report month, project id, and target aggregate table name requested by CLI.
    sql = sql_path.read_text(encoding="utf-8")
    report_month_date = f"{report_month}-01" if len(report_month) == 7 else report_month
    sql = sql.replace("PROJECT_ID", project)
    default_target = f"`{project}.{DEFAULT_BQ_DATASET}.{DEFAULT_BQ_AGG_TABLE}`"
    requested_target = f"`{project}.{dataset}.{agg_table}`"
    sql = sql.replace(default_target, requested_target)
    sql = sql.replace("DECLARE p_report_month DATE DEFAULT DATE '2026-04-01';", f"DECLARE p_report_month DATE DEFAULT DATE '{report_month_date}';")
    return sql


def serialise_bigquery_value(value: Any) -> Any:
    # BigQuery row objects can contain date/datetime/Decimal values. Converting
    # them to plain Python values keeps downstream JSON, HTML, and validation
    # logic simple and consistent with CSV input.
    if isinstance(value, (dt.date, dt.datetime)):
        return value.isoformat()
    if isinstance(value, decimal.Decimal):
        return float(value)
    return value


def run_bigquery_sql_and_fetch_rows(
    *,
    project: str,
    dataset: str,
    agg_table: str,
    report_month: str,
    sql_path: Path,
    credentials_path: str | None,
    https_proxy: str | None,
    no_proxy: str | None,
    refresh_bigquery: bool,
) -> List[Dict[str, Any]]:
    # End-to-end BigQuery mode:
    # 1. configure credentials/proxy,
    # 2. optionally run the CREATE OR REPLACE TABLE SQL,
    # 3. read the refreshed aggregate table back into Python rows.
    setup_bigquery_environment(credentials_path, https_proxy, no_proxy)
    os.environ["PROJECT"] = project
    try:
        from google.cloud import bigquery
    except ImportError as exc:
        raise RuntimeError(
            "google-cloud-bigquery is not installed. Install it with: "
            "pip install google-cloud-bigquery google-api-core db-dtypes pandas"
        ) from exc

    client = bigquery.Client(project=project)
    table_id = f"{project}.{dataset}.{agg_table}"
    if refresh_bigquery:
        # This step replaces the manual "run SQL in BigQuery UI" action.
        sql = render_bigquery_sql(sql_path, project, dataset, agg_table, report_month)
        print(f"Refreshing BigQuery aggregated table: {table_id}")
        client.query(sql).result()

    # The prior-year bar uses all twelve months of the previous calendar year.
    # A fixed 17-month lookback drops Jan-Mar for Jul-Sep report months (and
    # progressively more months later in the year), understating that bar.
    history_start = prior_calendar_year_start(report_month)
    query = f"""
    SELECT *
    FROM `{table_id}`
    WHERE bank_first_recd_month BETWEEN DATE '{history_start}'
      AND LAST_DAY(DATE '{report_month}-01', MONTH)
    ORDER BY bank_first_recd_month, product_channel, journey_grouping
    """
    print(f"Reading BigQuery aggregated table: {table_id}")
    result = client.query(query).result()
    rows = []
    for row in result:
        item = {k: serialise_bigquery_value(v) for k, v in dict(row).items()}
        rows.append({k: coerce(v) for k, v in item.items()})
    return rows


def fmt_pct(value: Any) -> str:
    value = int(round(value or 0))
    return f"{'+' if value > 0 else ''}{value}%"


def pct(curr: float, prev: float) -> int:
    return int(round((curr - prev) / prev * 100)) if prev else 0


def html_escape(value: Any) -> str:
    return (
        str(value if value is not None else "-")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&#39;")
    )


def month_add(month: str, offset: int) -> str:
    y, m = map(int, month.split("-"))
    total = y * 12 + (m - 1) + offset
    return f"{total // 12}-{(total % 12) + 1:02d}"


def month_label(month: str) -> str:
    names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    y, m = map(int, month.split("-"))
    return f"{names[m - 1]} {str(y)[2:]}"


def month_range(start_month: str, end_month: str) -> List[str]:
    months = []
    current = start_month
    while current <= end_month:
        months.append(current)
        current = month_add(current, 1)
    return months


def ytd_months(report_month: str, year_offset: int = 0) -> List[str]:
    year, month = map(int, report_month.split("-"))
    target_year = year + year_offset
    return [f"{target_year}-{m:02d}" for m in range(1, month + 1)]


def prior_calendar_year_months(report_month: str) -> List[str]:
    year, _ = map(int, report_month.split("-"))
    prior_year = year - 1
    return [f"{prior_year}-{m:02d}" for m in range(1, 13)]


def prior_calendar_year_start(report_month: str) -> str:
    """Earliest month needed for the full previous-calendar-year average."""
    return prior_calendar_year_months(report_month)[0] + "-01"


def average_monthly_volume(rows: List[Dict[str, Any]], months: List[str]) -> int:
    if not months:
        return 0
    monthly_totals = [sum_volume(r for r in rows if r.get("report_month") == m) for m in months]
    return int(round(sum(monthly_totals) / len(monthly_totals)))


def sum_volume(rows):
    identities = set()
    for row in rows:
        if "_distinct_complaint_tokens" in row:
            tokens = row["_distinct_complaint_tokens"]
            if isinstance(tokens, str):
                tokens = json.loads(tokens)
            identities.update(tokens or [])
        elif "COMPLAINT_ITEM_NUMBER" in row or "complaint_item_number" in row:
            identity = row.get("COMPLAINT_ITEM_NUMBER", row.get("complaint_item_number"))
            if identity is not None and str(identity).strip():
                identities.add(str(identity))
        else:
            raise ValueError("Distinct complaint counting requires COMPLAINT_ITEM_NUMBER or "
                             "_distinct_complaint_tokens. Regenerate legacy aggregate inputs; "
                             "complaint_volume weights cannot establish distinct totals.")
    return len(identities)


def sum_field(rows: Iterable[Dict[str, Any]], field: str) -> float:
    return float(sum(float(r.get(field) or 0) for r in rows))


def filter_category(
    rows: List[Dict[str, Any]],
    analysis_feature: str,
    category_value: str,
    nrc_only: bool | None = None,
) -> List[Dict[str, Any]]:
    # Every generated page is scoped to one category value under the selected
    # analysis feature. NRC pages use the same category filter plus nrc_flag=NRC.
    out = [r for r in rows if normalise_category(r.get(analysis_feature)) == category_value]
    if nrc_only is True:
        out = [r for r in out if str(r.get("nrc_flag")).upper() == "NRC"]
    return out


def filter_product(rows: List[Dict[str, Any]], product: str, nrc_only: bool | None = None) -> List[Dict[str, Any]]:
    return filter_category(rows, "product_channel", product, nrc_only)


def mock_multidim_rows(report_month: str) -> List[Dict[str, Any]]:
    # Mock mode exists only for demo / development. Production should use either
    # --from-bigquery or --from-file so all figures come from controlled data.
    random.seed(26)
    products = {
        "Credit Cards & Reward+": {
            "monthly": [909, 1036, 1066, 826, 985, 934],
            "journeys": ["Card Services", "Fees, Charges & Rates", "Card Applications", "Fraud", "Card Offers", "Correspondence"],
            "cats": ["Fraud and dispute handling", "Fees and charges", "Application rejection", "Reward offers"],
        },
        "Payments": {
            "monthly": [458, 591, 687, 620, 611, 583],
            "journeys": ["Lead Time/Tracking", "Fees, Charges & Rates", "Fraud", "Payee and Limit Setup/Submission", "RFI", "Rejected Transaction"],
            "cats": ["Fees and charges", "Fraud / Mule / Control", "Payment submission", "Rejected transaction"],
        },
        "Contact Center & Remote Channel": {
            "monthly": [375, 369, 365, 281, 357, 330],
            "journeys": ["Staff cannot help to resolve", "Wait Times", "Non-Staff Others", "Operation", "ID&V", "Staff Others"],
            "cats": ["Staff response", "Bot/chat friction", "Wait times", "Channel access"],
        },
        "RWD": {
            "monthly": [410, 520, 507, 686, 505, 421],
            "journeys": ["No response / Fail to follow up", "Staff Courtesy / Attitude", "Job Knowledge", "Operation Procedures", "Other", "Environment", "Card / Cash retained"],
            "cats": ["Branch Staff related", "Branch Non-Staff related", "ATM/SSM related"],
        },
        "Account / Savings - HSBC One": {
            "monthly": [196, 270, 311, 243, 388, 394],
            "journeys": ["Account Services", "Account Closure", "Account Opening", "Fees, Charges & Rates", "Fraud", "Marketing & Campaigns"],
            "cats": ["Fraud control restrictions", "Fees", "Customer information update", "A/C Conversion", "Deceased account"],
        },
    }
    months = [month_add(report_month, i) for i in range(-5, 1)]
    rows: List[Dict[str, Any]] = []
    for product, spec in products.items():
        prior_avg = round(sum(spec["monthly"]) / len(spec["monthly"]) * random.uniform(0.85, 1.25))
        ytd_avg = round(sum(spec["monthly"][-4:]) / 4 * random.uniform(0.95, 1.12))
        for month, total in zip(months, spec["monthly"]):
            prev_total = spec["monthly"][months.index(month) - 1] if months.index(month) > 0 else 0
            remaining = total
            for idx, journey in enumerate(spec["journeys"]):
                if idx == len(spec["journeys"]) - 1:
                    vol = max(remaining, 0)
                else:
                    share = 0.28 if idx == 0 else random.uniform(0.07, 0.18)
                    vol = int(total * share)
                    remaining -= vol
                nrc_vol = int(vol * random.uniform(0.08, 0.22))
                non_nrc_vol = vol - nrc_vol
                for nrc_flag, subvol in [("NRC", nrc_vol), ("NON_NRC", non_nrc_vol)]:
                    if subvol <= 0:
                        continue
                    category = spec["cats"][idx % len(spec["cats"])]
                    segment = random.choice(["Premier", "Mass", "Advance", "Non-HKID", "International"])
                    case_type = random.choice(["Complaint", "Enquiry conversion", "Escalated", "Regulatory"])
                    fraud = "Y" if "Fraud" in category or random.random() < 0.08 else "N"
                    area2 = random.choice([journey, category, "Policy control", "Staff handling", "Digital channel"])
                    rows.append({
                        "report_month": month,
                        "month_label": month_label(month),
                        "bank_first_recd_month": f"{month}-01",
                        "future_complaint_category": category,
                        "product_channel": product,
                        "CUST_SEG": segment,
                        "international": "Y" if segment == "International" else "N",
                        "gc_indicator": random.choice(["Y", "N", "N"]),
                        "nr_china_nexus_indc": random.choice(["Y", "N", "N", "N"]),
                        "nrc_flag": nrc_flag,
                        "areaissl1": journey,
                        "areaissl2": area2,
                        "areaissl3": random.choice([category, "Process", "Communication", "System"]),
                        "complaint_reason_code": category,
                        "case_type": case_type,
                        "fraud_indicator": fraud,
                        "journey_grouping": journey,
                        "complaint_volume": subvol,
                        "_distinct_complaint_tokens": [f"mock-{len(rows)}-{i}" for i in range(subvol)],
                        "prev_month_volume": int(subvol * random.uniform(0.75, 1.25)),
                        "mom_rate": random.choice([-25, -18, -12, -5, 1, 4, 6, 12, 18, 28, 45]),
                        "prior_year_average": round(prior_avg / len(spec["journeys"]) * random.uniform(0.6, 1.4), 3),
                        "ytd_average": round(ytd_avg / len(spec["journeys"]) * random.uniform(0.7, 1.5), 3),
                        "yoy_rate": random.choice([-45, -22, -5, 0, 8, 25, 57, 89]),
                    })
    return rows


def rollup_category_payload(
    rows: List[Dict[str, Any]],
    analysis_feature: str,
    category_value: str,
    report_month: str,
    *,
    scoped_rows: List[Dict[str, Any]] | None = None,
    page_id: str | None = None,
    page_title: str | None = None,
    table_group_field_override: str | None = None,
    table_display_name: str | None = None,
    table_row_label: str | None = None,
    table_top_n: int = 10,
) -> Dict[str, Any]:
    # Convert the wide aggregate table into one compact payload for one report
    # page. This payload is the contract passed to GPT or the local fallback
    # summariser, and also feeds the fixed HTML renderer.
    category_rows = list(scoped_rows) if scoped_rows is not None else filter_category(rows, analysis_feature, category_value)
    nrc_rows = [r for r in category_rows if str(r.get("nrc_flag")).upper() == "NRC"]
    months = [month_add(report_month, i) for i in range(-5, 1)]
    last3 = [month_add(report_month, i) for i in range(-2, 1)]
    table_group_field = table_group_field_override or table_group_field_for_feature(analysis_feature)
    table_group_label = table_row_label or display_feature_name(table_group_field)
    table_title = f"Monthly Top complaint area by {table_display_name or display_feature_name(table_group_field)}"

    def rows_for_month(source: List[Dict[str, Any]], m: str) -> List[Dict[str, Any]]:
        return [r for r in source if r.get("report_month") == m]

    current_rows = rows_for_month(category_rows, report_month)
    previous_rows = rows_for_month(category_rows, month_add(report_month, -1))
    current_nrc_rows = rows_for_month(nrc_rows, report_month)
    previous_nrc_rows = rows_for_month(nrc_rows, month_add(report_month, -1))
    current_volume = sum_volume(current_rows)
    previous_volume = sum_volume(previous_rows)
    nrc_current = sum_volume(current_nrc_rows)
    nrc_previous = sum_volume(previous_nrc_rows)

    # Left-side bar chart: latest six monthly full-version volumes for this
    # selected category, not just NRC.
    trend = []
    for m in months:
        m_rows = rows_for_month(category_rows, m)
        trend.append({
            "report_month": m,
            "month_label": month_label(m),
            "volume": sum_volume(m_rows),
        })

    # Prior Year Avg / YTD Avg must be calculated after the page-level filter is
    # applied. Do not aggregate SQL-level average columns here: summing or
    # averaging pre-computed averages across lower-grain combinations creates an
    # average-of-averages error. Instead, recompute from page-level monthly
    # complaint totals. Prior Year Avg is fixed as the full previous calendar
    # year's monthly average, i.e. Jan-Dec prior-year total divided by 12.
    prior_avg = average_monthly_volume(category_rows, prior_calendar_year_months(report_month))
    ytd_avg = average_monthly_volume(category_rows, ytd_months(report_month, 0))

    # Bottom-left table: by default top journey groupings; for flag/segment
    # analysis pages, top future complaint categories. The structure remains
    # last-three-month volume + MoM rate.
    table_group_values = sorted({r.get(table_group_field) or "Unclassified" for r in category_rows})
    movement_table = []
    for group_value in table_group_values:
        # Hide these exact categories only in the movement table, before its
        # top-N cutoff. Keep source rows for page metrics and narrative evidence.
        if " ".join(str(group_value).split()).casefold() in {"only in cms", "only in crms"}:
            continue
        item = {"group_field": table_group_field, "group_label": table_group_label, "group_value": group_value}
        total_last3 = 0
        for m in last3:
            m_rows = [r for r in category_rows if r.get("report_month") == m and (r.get(table_group_field) or "Unclassified") == group_value]
            vol = sum_volume(m_rows)
            prev = sum_volume([r for r in category_rows if r.get("report_month") == month_add(m, -1) and (r.get(table_group_field) or "Unclassified") == group_value])
            item[m] = {"volume": vol, "mom_rate": pct(vol, prev)}
            total_last3 += vol
        item["total_last3"] = total_last3
        movement_table.append(item)
    # The displayed movement table ranks journeys by the report month's
    # complaint volume. Use the three-month total only to break ties.
    movement_table.sort(key=lambda x: (
        -x[report_month]["volume"],
        -x["total_last3"],
        str(x["group_value"]).casefold(),
    ))

    def candidate_rows(source: List[Dict[str, Any]], n: int = 4) -> List[Dict[str, Any]]:
        # Candidate pain points are ranked journey/category combinations. The
        # source can be full-version rows or NRC-only rows, depending on section.
        grouped: Dict[Tuple[str, str], List[Dict[str, Any]]] = defaultdict(list)
        for r in source:
            if r.get("report_month") == report_month:
                grouped[(r.get("journey_grouping") or "Unclassified", r.get("future_complaint_category") or "Unclassified")].append(r)
        out = []
        for (journey, category), group_rows in grouped.items():
            vol = sum_volume(group_rows)
            previous_group_rows = [
                r for r in source
                if r.get("report_month") == month_add(report_month, -1)
                and (r.get("journey_grouping") or "Unclassified") == journey
                and (r.get("future_complaint_category") or "Unclassified") == category
            ]
            prev = sum_volume(previous_group_rows)

            supporting_dimensions = []
            supporting_fields = [
                d for d in DIMENSIONS_TO_EXPLORE
                if d not in {analysis_feature, "future_complaint_category"}
            ]
            for dim in supporting_fields:
                value_groups: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
                for r in group_rows:
                    value_groups[str(r.get(dim) or "Unclassified")].append(r)
                for value, dim_rows in value_groups.items():
                    if str(value).upper() in LOW_SIGNAL_VALUES:
                        continue
                    dim_vol = sum_volume(dim_rows)
                    dim_share = round(dim_vol / vol * 100) if vol else 0
                    if dim_vol < max(5, vol * 0.12):
                        continue
                    dim_prev = sum_volume([
                        r for r in previous_group_rows
                        if str(r.get(dim) or "Unclassified") == value
                    ])
                    dim_mom = pct(dim_vol, dim_prev)
                    if dim_share < 20 and abs(dim_mom) < 25:
                        continue
                    supporting_dimensions.append({
                        "dimension": dim,
                        "dimension_label": business_field_label(dim),
                        "value": value,
                        "volume": dim_vol,
                        "share": dim_share,
                        "previous_volume": dim_prev,
                        "mom_rate": dim_mom,
                    })
            supporting_dimensions.sort(
                key=lambda x: (x["share"], abs(x["mom_rate"]), x["volume"]),
                reverse=True,
            )
            out.append({
                "title": journey,
                "category": category,
                "volume": vol,
                "previous_volume": prev,
                "mom_rate": pct(vol, prev),
                "supportingDimensions": supporting_dimensions[:5],
            })
        return sorted(out, key=lambda x: (x["volume"], abs(x["mom_rate"])), reverse=True)[:n]

    category_current_by_month = rows_for_month(category_rows, report_month)
    category_previous_by_month = rows_for_month(category_rows, month_add(report_month, -1))

    # Peer comparison is always against other category values of the same
    # analysis feature. If analysis_feature=CUST_SEG, the peers are
    # other segments; if product_channel, peers are other product channels.
    peer_current_rows = [] if scoped_rows is not None else [
        r for r in rows
        if r.get("report_month") == report_month
        and normalise_category(r.get(analysis_feature)) != category_value
    ]
    peer_categories = sorted({normalise_category(r.get(analysis_feature)) for r in peer_current_rows})

    dimension_insights = []
    for dim in [d for d in DIMENSIONS_TO_EXPLORE if d != analysis_feature]:
        # Scan dimensions not already used for page selection. A value is only
        # surfaced when it is large enough and either moved sharply MoM or is
        # unusually concentrated versus peer categories.
        grouped: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
        for r in category_current_by_month:
            grouped[str(r.get(dim) or "Unclassified")].append(r)
        for value, group_rows in grouped.items():
            vol = sum_volume(group_rows)
            if vol < max(8, current_volume * 0.06):
                continue
            prev = sum_volume([r for r in category_previous_by_month if str(r.get(dim) or "Unclassified") == value])
            peer_volumes = []
            for peer_category in peer_categories:
                peer_category_rows = [
                    r for r in peer_current_rows
                    if normalise_category(r.get(analysis_feature)) == peer_category
                ]
                peer_total = sum_volume(peer_category_rows)
                if not peer_total:
                    continue
                peer_value_volume = sum_volume([r for r in peer_category_rows if str(r.get(dim) or "Unclassified") == value])
                peer_volumes.append(round(peer_value_volume / peer_total * 100))
            peer_avg_share = round(sum(peer_volumes) / len(peer_volumes)) if peer_volumes else 0
            peer_max_share = max(peer_volumes) if peer_volumes else 0
            share = round(vol / current_volume * 100) if current_volume else 0
            mom = pct(vol, prev)
            share_gap_vs_peer_avg = share - peer_avg_share
            is_material = (
                vol >= max(12, current_volume * 0.08)
                and (
                    abs(mom) >= 30
                    or share_gap_vs_peer_avg >= 12
                    or (share >= 25 and peer_avg_share <= 12)
                )
            )
            if not is_material:
                continue
            dimension_insights.append({
                "dimension": dim,
                "value": value,
                "volume": vol,
                "previous_volume": prev,
                "share": share,
                "mom_rate": mom,
                "peer_avg_share": peer_avg_share,
                "peer_max_share": peer_max_share,
                "share_gap_vs_peer_avg": share_gap_vs_peer_avg,
                "reason_to_show": (
                    "sharp MoM movement" if abs(mom) >= 30
                    else f"higher concentration than peer {analysis_feature} groups"
                ),
            })
    dimension_insights.sort(
        key=lambda x: (abs(x["mom_rate"]) >= 30, x["share_gap_vs_peer_avg"], x["share"], x["volume"]),
        reverse=True,
    )

    return {
        "page_id": page_id or f"{analysis_feature}:{category_value}",
        "pageTitle": page_title or category_value,
        "report_month": report_month,
        "report_month_label": month_label(report_month),
        "analysis_feature": analysis_feature,
        "analysis_feature_label": display_feature_name(analysis_feature),
        "category_value": category_value,
        "product_channel": category_value if analysis_feature == "product_channel" else None,
        "overall": {
            "current_volume": current_volume,
            "previous_volume": previous_volume,
            "mom_rate": pct(current_volume, previous_volume),
            "prior_year_average": prior_avg,
            "ytd_average": ytd_avg,
            "yoy_rate": pct(ytd_avg, prior_avg),
        },
        "nrc": {
            "current_volume": nrc_current,
            "previous_volume": nrc_previous,
            "mom_rate": pct(nrc_current, nrc_previous),
            "share_of_full": round(nrc_current / current_volume * 100) if current_volume else 0,
        },
        "monthlyTrend": trend,
        "tableGroupField": table_group_field,
        "tableGroupLabel": table_group_label,
        "tableTitle": table_title,
        "tableRowsLast3Months": movement_table[:max(1, min(int(table_top_n or 10), 50))],
        "journeyLast3Months": movement_table[:10],
        "fullPainPointCandidates": candidate_rows(category_rows, 5),
        "nrcHighlightCandidates": candidate_rows(nrc_rows, 4),
        "dimensionInsights": dimension_insights[:12],
    }


def rollup_product_payload(rows: List[Dict[str, Any]], product: str, report_month: str) -> Dict[str, Any]:
    return rollup_category_payload(rows, "product_channel", product, report_month)


def complaint_headline(payload: Dict[str, Any]) -> str | None:
    """Format the header from Python metrics and the final ranked Major topics.

    Incomplete legacy payloads retain their supplied headline. YTD comparison
    keeps the existing prior-calendar-year monthly-average denominator.
    """
    overall = payload.get("overall") or {}
    fields = ("current_volume", "previous_volume", "ytd_average", "prior_year_average")
    if any(overall.get(field) is None for field in fields):
        return None
    current, previous, ytd, prior = (overall[field] for field in fields)
    topic = payload.get("pageTitle") or payload.get("category_value") or payload.get("product_channel") or "Selected category"
    change = current - previous
    movement = ("increased MoM to" if change > 0 else "decreased MoM to" if change < 0
                else "remained unchanged MoM at")
    mom_rate = f"{pct(current, previous):+d}%" if previous else "N/A"
    yoy_rate = f"{pct(ytd, prior):+d}%" if prior else "N/A"
    headline = (f"{topic} complaints {movement} {current:,} ({change:+,} / {mom_rate}), "
                f"with YTD avg at {ytd:,} (YoY {ytd - prior:+,} / {yoy_rate}).")
    # An explicitly empty final selection must not fall back to a candidate pool.
    if "rankedTopJourneyPainPointTargets" in payload:
        targets = payload["rankedTopJourneyPainPointTargets"] or []
        names = [target["journey_grouping"] for target in targets[:2]]
    else:
        names = [target["title"] for target in (payload.get("fullPainPointCandidates") or [])[:2]]
    if names:
        headline += (" Major pain points are " if len(names) == 2 else " Major pain point is ") + " & ".join(names) + "."
    return headline


def local_product_summary(payload: Dict[str, Any]) -> Dict[str, Any]:
    # Offline deterministic fallback. In production, --use-gpt can replace this
    # with GPT-generated wording while keeping the same payload and JSON schema.
    category_value = payload.get("pageTitle") or payload.get("category_value") or payload.get("product_channel") or "Selected category"
    feature_label = payload.get("analysis_feature_label") or "Analysis Feature"
    headline = complaint_headline(payload) or ""
    top_candidates = payload["fullPainPointCandidates"][:3]

    def candidate_bullets(c: Dict[str, Any], is_nrc: bool = False) -> List[str]:
        prefix = "NRC complaints" if is_nrc else "Complaints"
        bullets = []
        supporting = c.get("supportingDimensions", [])[:3]
        if supporting:
            top_support = supporting[0]
            bullets.append(
                f"{prefix} are concentrated in {c['category']} with a clear {top_support['dimension_label']} signal: "
                f"{top_support['value']} ({top_support['volume']:,} cases, {top_support['share']}% of this pain point, "
                f"{fmt_pct(top_support['mom_rate'])} MoM)."
            )
            if len(supporting) > 1:
                second = supporting[1]
                bullets.append(
                    f"Cross-checking other dimensions also points to {second['dimension_label']} = {second['value']} "
                    f"({second['volume']:,} cases, {second['share']}% share, {fmt_pct(second['mom_rate'])} MoM), "
                    "which helps narrow the likely customer/process driver."
                )
        else:
            bullets.append(
                f"{prefix} are mainly visible in {c['category']} under {c['title']} "
                f"({c['volume']:,} cases, {fmt_pct(c['mom_rate'])} MoM); no additional dimension was strong enough to isolate a narrower driver."
            )
        return bullets

    major = []
    for c in top_candidates:
        major.append({
            "title": c["title"],
            "metric": f"{payload['report_month_label']}: {c['volume']:,}, {c['volume'] - c['previous_volume']:+,}/{fmt_pct(c['mom_rate'])} vs prior month",
            "bullets": candidate_bullets(c),
        })

    nrc_highlights = []
    for c in payload["nrcHighlightCandidates"][:3]:
        nrc_highlights.append({
            "title": c["title"],
            "metric": f"{payload['report_month_label']}: {c['volume']:,}, {c['volume'] - c['previous_volume']:+,}/{fmt_pct(c['mom_rate'])} vs prior month",
            "bullets": candidate_bullets(c, is_nrc=True),
        })

    def business_dimension_label(x: Dict[str, Any]) -> Tuple[str, str]:
        # Translate technical dimension names into business-readable insight
        # frames, so the HTML does not simply list raw values like gc_indicator=Y.
        dim = x["dimension"]
        value = str(x["value"])
        value_l = value.lower()
        if dim == "fraud_indicator" and value.upper() == "Y":
            return (
                "Fraud-related cases are materially concentrated",
                "Fraud-related complaints appear more prominent in this product than the portfolio norm, so fraud control rules, scam-dispute handling, or customer education may need targeted review."
            )
        if dim in {"international", "gc_indicator"} and value.upper() == "Y":
            return (
                "International / GC customers show a distinctive complaint pattern",
                "The concentration suggests the issue may be linked to cross-border, global-customer, documentation, or servicing handoff needs rather than a broad domestic-customer pattern."
            )
        if dim == "CUST_SEG":
            return (
                f"{value} customers are over-represented",
                f"The complaint mix is unusually concentrated in the {value} segment, which may warrant segment-specific comms, eligibility explanation, or frontline handling checks."
            )
        if dim in {"areaissl1", "areaissl2", "areaissl3", "future_complaint_category", "complaint_reason_code"}:
            return (
                f"{value} is emerging as a specific driver",
                f"{value} stands out versus peer {feature_label.lower()} groups or last month, indicating a more specific process, policy, or customer-experience driver behind the headline movement."
            )
        if dim == "case_type":
            return (
                f"{value} case type is unusually visible",
                f"The case type mix suggests complaints may be affected by handling route or escalation path, not just the underlying product issue."
            )
        return (
            f"{value} is a notable sub-segment",
            "This sub-segment is materially different versus peers or last month and may help narrow the follow-up analysis."
        )

    dimension_insights = []
    used_titles = set()
    used_values = set()
    for x in payload["dimensionInsights"]:
        if str(x["value"]).upper() in LOW_SIGNAL_VALUES:
            continue
        if x["value"] in used_values and x["dimension"] in {"complaint_reason_code", "areaissl2", "areaissl3"}:
            continue
        title, base_message = business_dimension_label(x)
        if title in used_titles:
            continue
        if x["reason_to_show"] == "sharp MoM movement":
            context = f"It also moved sharply versus last month ({fmt_pct(x['mom_rate'])} MoM)."
        else:
            context = (
                f"Its share is higher than peer {feature_label.lower()} groups "
                f"({x['share']}% vs {x['peer_avg_share']}% peer average)."
            )
        dimension_insights.append({
            "title": title,
            "message": f"{base_message} {context}",
            "evidence": (
                f"{x['volume']:,} cases, {x['share']}% share, {fmt_pct(x['mom_rate'])} MoM; "
                f"peer average share {x['peer_avg_share']}%"
            ),
        })
        used_titles.add(title)
        used_values.add(x["value"])
        if len(dimension_insights) >= 2:
            break

    resolutions = [
        f"Review top journey drivers for {category_value} and confirm whether the top dimension concentrations are operationally actionable.",
        "Prepare customer communication or frontline guidance for high-growth issue categories.",
        "Track NRC share and top NRC journey next month to confirm whether mitigation is reducing avoidable complaints.",
    ]
    return {
        "headline": headline,
        "majorPainPoints": major,
        "nrcHighlights": nrc_highlights,
        "dimensionInsights": [],
        "resolutions": resolutions,
        "dataCaveats": ["Local deterministic summary used; business owner should review wording before publication."],
    }


def call_gpt(payload: Dict[str, Any]) -> Dict[str, Any]:
    # GPT mode only generates the narrative JSON. The code still owns all
    # calculations, validations, charts, tables, and final HTML formatting.
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        raise RuntimeError("OPENAI_API_KEY is not set.")
    prompt = PROMPT_PATH.read_text(encoding="utf-8")
    body = {
        "model": os.getenv("OPENAI_MODEL", "gpt-5-mini"),
        "input": [
            {"role": "system", "content": prompt},
            {"role": "user", "content": json.dumps(payload, ensure_ascii=False)},
        ],
        "text": {"format": {"type": "json_object"}},
    }
    req = urllib.request.Request(
        "https://api.openai.com/v1/responses",
        data=json.dumps(body).encode("utf-8"),
        headers={"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=60) as resp:
        raw = json.loads(resp.read().decode("utf-8"))
    text = raw.get("output_text")
    if not text:
        text = "".join(c.get("text", "") for item in raw.get("output", []) for c in item.get("content", []))
    return json.loads(text)


def trend_svg(payload: Dict[str, Any]) -> str:
    # Render the management-report style bar chart directly in HTML/SVG. This
    # removes the need to screenshot Looker while preserving a stable format.
    trend = payload["monthlyTrend"]
    values = [x["volume"] for x in trend] + [payload["overall"]["prior_year_average"], payload["overall"]["ytd_average"]]
    # A nonempty all-zero series must also have a nonzero drawing scale.
    # This changes only the scale, never the reported volumes or averages.
    max_v = max([1] + values)
    width, height, base = 560, 300, 246
    bars = []
    x = 28
    for item in trend:
        h = int(item["volume"] / max_v * 205)
        bars.append(f"""
        <rect x="{x}" y="{base-h}" width="46" height="{h}" fill="{RED}"></rect>
        <text x="{x+23}" y="{base-h-8}" text-anchor="middle" font-size="14" font-weight="700" fill="{DEEP_RED}">{item['volume']:,}</text>
        <text x="{x+23}" y="{base+18}" text-anchor="middle" font-size="11">{html_escape(item['month_label'])}</text>
        """)
        x += 62
    for label_lines, value, color in [
        (("Prior Year", "Avg"), payload["overall"]["prior_year_average"], BLACK),
        (("YTD Avg",), payload["overall"]["ytd_average"], RED),
    ]:
        h = int(value / max_v * 205)
        label = "".join(
            f'<tspan x="{x+23}" dy="{0 if index == 0 else 12}">{html_escape(line)}</tspan>'
            for index, line in enumerate(label_lines)
        )
        bars.append(f"""
        <rect x="{x}" y="{base-h}" width="46" height="{h}" fill="{color}"></rect>
        <text x="{x+23}" y="{base-h-8}" text-anchor="middle" font-size="14" font-weight="700" fill="{color}">{value:,}</text>
        <text x="{x+23}" y="{base+17}" text-anchor="middle" font-size="10">{label}</text>
        """)
        x += 72
    return f"""<svg viewBox="0 0 {width} {height}" class="trend-chart" role="img" aria-label="Monthly complaint volume trend">
      <line x1="18" y1="{base}" x2="540" y2="{base}" stroke="#333" stroke-width="1"></line>
      <line x1="18" y1="{base-205}" x2="540" y2="{base-205}" stroke="#ddd" stroke-width="1"></line>
      {''.join(bars)}
    </svg>"""


def movement_class(value: Any) -> str:
    value = int(value or 0)
    if value >= 20:
        return "bad"
    if value <= -20:
        return "good"
    return ""


def journey_table_html(payload: Dict[str, Any]) -> str:
    # Render the latest three months of top movements. Product pages use Journey
    # Grouping; selected flag/segment pages use Future Complaint Category. The
    # MoM rate here is recalculated after applying the selected page filter.
    months = [month_add(payload["report_month"], i) for i in range(-2, 1)]
    header = "".join(f"<th colspan='2'>{m}</th>" for m in months)
    sub = "".join("<th>Volume</th><th>MoM Rate</th>" for _ in months)
    rows = []
    table_rows = payload.get("tableRowsLast3Months") or payload["journeyLast3Months"]
    group_label = payload.get("tableGroupLabel") or "Journey Grouping"
    caption = payload.get("tableTitle") or (
        "Monthly Top complaint area by Journey"
        if payload.get("tableGroupField") != "future_complaint_category"
        else "Monthly Top complaint area by Future Complaint Category"
    )
    for row in table_rows:
        cells = []
        for m in months:
            item = row.get(m, {"volume": 0, "mom_rate": 0})
            cells.append(f"<td>{item['volume']:,}</td><td class='{movement_class(item['mom_rate'])}'>{fmt_pct(item['mom_rate'])}</td>")
        group_value = row.get("group_value") or row.get("journey_grouping") or row.get("future_complaint_category") or "Unclassified"
        rows.append(f"<tr><td>{html_escape(group_value)}</td>{''.join(cells)}</tr>")
    return f"""
    <h2 class="table-caption">{html_escape(caption)}</h2>
    <table class="journey-table">
      <thead>
        <tr><th>BANK FIRST RECD DT Month</th>{header}</tr>
        <tr><th>{html_escape(group_label).upper()}</th>{sub}</tr>
      </thead>
      <tbody>{''.join(rows)}</tbody>
    </table>
    """


def summary_for_display(payload: Dict[str, Any], summary: Dict[str, Any]) -> Dict[str, Any]:
    """Prepare one shared summary for HTML and its PPT download.

    Never modify detailed bullets while adding the independent header overview.
    Empty Python target lists also override obsolete no-result AI placeholders.
    """
    result = dict(summary)
    emerging = summary.get("emergingIssues") or []
    if (payload.get("rankedTopEmergingJourneyIssueTargets") == []
            or payload.get("right_panel_mode") == "enhanced_care_needs"):
        emerging = []
    else:
        emerging = [item for item in emerging if not any(
            "no journey met the emerging issue criteria" in str(text).casefold()
            for text in [item.get("title", ""), *item.get("bullets", [])])]
    result["emergingIssues"] = emerging
    # Actions are mapped by Journey identity inside Major items, never by the
    # position of the legacy page-level action list.
    for section in ("majorPainPoints", "emergingIssues", "nrcHighlights", "premierHighlights"):
        result[section] = [dict(item, suggestedResolution=(item.get('suggestedResolution') or '')
            if payload.get("resolution_source", "ai") == "ai" and section == 'majorPainPoints' and item.get('bullets')
            and payload.get('right_panel_mode') != 'enhanced_care_needs' else '')
            for item in result.get(section) or [] if not item.get("pageScopeExclusionReason")
            and not item.get("confirmedNoUsableBullets")]
    result["resolutions"] = []
    # Select in business priority order before grouping. Export only the visible fields.
    measures = (summary.get("businessResolutions") or []) if payload.get("resolution_source") == "excel" else []
    visible = measures[:payload.get("max_resolutions", 5)]
    groups = {"Completed": [], "In Progress": [], "In Discovery": []}
    for rank, item in enumerate(visible):
        topic = item.get("topic") if payload.get("show_resolution_topic") else ""
        date_suffix = f" ({item['tcd']})" if item.get("tcd") else ""
        groups[item["status"]].append({"rank": rank, "label": f"[{topic}] " if topic else "",
                                       "text": item["resolution"] + date_suffix})
    result["businessResolutionGroups"] = {status: rows for status, rows in groups.items() if rows}
    result["businessResolutionCount"] = len(measures)
    result["businessResolutionNote"] = (f"Showing {len(visible)} of {len(measures)} measures."
                                        if len(visible) < len(measures) else "")
    # One reference = one case. Keep the full response in the workflow's audit
    # JSON; cap only the shared HTML/PPT display model, without mutating inputs.
    case_targets = payload.get("regulatoryUpheldCaseTargets", []) if payload.get("show_regulatory_upheld_cases") else []
    case_by_ref = {item.get("complaint_ref_number"): item
                   for item in summary.get("regulatoryUpheldCases", [])}
    result["regulatoryUpheldCases"] = []
    result["regulatoryCaseLines"] = []
    for target in case_targets[:5]:
        ref = target["complaint_ref_number"]
        item = case_by_ref.get(ref, {})
        text = str(item.get("text") or "").strip()
        if not text:
            text = ("Case summary pending review." if target.get("evidence_available")
                    else "No keyword evidence available for this case.")
        result["regulatoryUpheldCases"].append({"complaint_ref_number": ref, "text": text})
        result["regulatoryCaseLines"].append(f"{text} ({ref})")
    total = len(case_targets)
    result["regulatoryCaseNote"] = (f"Showing {min(5, total)} of {total} cases." if total > 5 else "")
    overview = str(summary.get("managementOverview") or "").strip()
    result["headline"] = complaint_headline(payload) or str(summary.get("headline") or "")
    result["headerText"] = result["headline"] + ("\n" + overview if overview else "")
    return result


RESOLUTION_TITLE = "Resolution / Pre-emptive measure:"


def business_resolution_html(summary):
    groups = summary["businessResolutionGroups"]
    if not groups:
        return ""
    parts = [f'<div class="business-resolutions"><h3>{RESOLUTION_TITLE}</h3>']
    for status, items in groups.items():
        parts.append(f'<div class="text-block"><b>{html_escape(status)}</b><ul>')
        for item in items:
            label = f'<b>{html_escape(item["label"])}</b>' if item["label"] else ""
            parts.append(f'<li data-rank="{item["rank"]}">{label}{html_escape(item["text"])}</li>')
        parts.append('</ul></div>')
    parts.append(f'<p class="topic-resolution">{summary["businessResolutionNote"]}</p></div>')
    return "".join(parts)


def regulatory_section_html(summary):
    lines = summary.get("regulatoryCaseLines") or []
    if not lines:
        return ""
    bullets = "".join(f"<li>{html_escape(text)}</li>" for text in lines)
    note = summary.get("regulatoryCaseNote")
    note_html = f'<p class="topic-resolution">{html_escape(note)}</p>' if note else ""
    return f'<div class="regulatory-cases"><h3>Regulatory Upheld Case:</h3><div class="text-block"><ul>{bullets}</ul>{note_html}</div></div>'


def regulatory_section_lines(summary):
    lines = summary.get("regulatoryCaseLines") or []
    if not lines:
        return []
    return ["Regulatory Upheld Case:", *[f"- {line}" for line in lines],
            *([summary["regulatoryCaseNote"]] if summary.get("regulatoryCaseNote") else [])]


def section_list(title: str, items: List[Dict[str, Any]], show_resolution: bool = False) -> str:
    if not items:
        return ""
    blocks = []
    for item in items:
        bullets = "".join(f"<li>{html_escape(b)}</li>" for b in item.get("bullets", []))
        metric = item.get("metric", "")
        metric_html = f" <span>({html_escape(metric)})</span>" if metric else ""
        action = item.get('suggestedResolution') if show_resolution else ''
        action_html = (f'<p class="topic-resolution"><b>Suggested resolution:</b> {html_escape(action)}</p>'
                       if action else '')
        blocks.append(f"""
          <div class="text-block">
            <b>{html_escape(item.get('title', ''))}</b>{metric_html}
            <ul>{bullets}</ul>
            {action_html}
          </div>
        """)
    return f"<h3>{html_escape(title)}</h3>{''.join(blocks)}"


def enhanced_metric_text(payload: Dict[str, Any], metric: Dict[str, Any] | None) -> str:
    if not metric:
        return ""
    current = int(metric.get("current_volume") or 0)
    previous = int(metric.get("previous_volume") or 0)
    mom = metric.get("mom_rate")
    mom_text = "N/A" if mom is None else fmt_pct(mom)
    month_label = payload.get("report_month_label") or payload.get("report_month") or "Current month"
    return f"{month_label}: {current:,}, {current - previous:+,}/{mom_text} vs prior month"


def enhanced_metric_lines(payload: Dict[str, Any], title: str, metric: Dict[str, Any] | None) -> List[str]:
    lines = [f"{title}:"]
    metric_text = enhanced_metric_text(payload, metric)
    if metric_text:
        lines.append(metric_text)
        for item in (metric or {}).get("category_breakdown", []):
            lines.append(f"- {item.get('category') or 'Unclassified'}: {int(item.get('volume') or 0):,}")
    return lines


def enhanced_right_panel_html(payload: Dict[str, Any]) -> str:
    figures = payload.get("enhancedCareNeedsFigures") or {}

    def block(title: str, metric: Dict[str, Any] | None) -> str:
        text = enhanced_metric_text(payload, metric)
        breakdown = "".join(
            f"<li>{html_escape(item.get('category') or 'Unclassified')}: {int(item.get('volume') or 0):,}</li>"
            for item in (metric or {}).get("category_breakdown", [])
        )
        detail = f"<div class='enhanced-metric'>{html_escape(text)}</div>" if text else ""
        bullets = f"<ul>{breakdown}</ul>" if breakdown else ""
        return f"<div class='enhanced-block'><h3>{html_escape(title)}:</h3>{detail}{bullets}</div>"

    return "".join([
        block("Mis-selling complaints", figures.get("mis_selling_complaints")),
        block("Non-misselling upheld complaint", figures.get("non_misselling_upheld_complaints")),
        # Deliberately title-only until the business rule is confirmed.
        block("Serious complaint | Senior executive cases", figures.get("serious_senior_executive_cases")),
    ])


def xml_escape(value: Any) -> str:
    return html_escape(value)


def pptx_text_box(shape_id: int, x: int, y: int, cx: int, cy: int, text: str, font_size: int = 1600, color: str = "111111", bold: bool = False) -> str:
    safe_lines = [line.strip() for line in str(text or "").splitlines() if line.strip()]
    if not safe_lines:
        safe_lines = [""]
    paragraphs = []
    for line in safe_lines:
        paragraphs.append(
            f"""<a:p><a:r><a:rPr lang="en-US" sz="{font_size}"{' b="1"' if bold else ''}><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:rPr><a:t>{xml_escape(line)}</a:t></a:r><a:endParaRPr lang="en-US" sz="{font_size}"/></a:p>"""
        )
    return f"""
    <p:sp>
      <p:nvSpPr><p:cNvPr id="{shape_id}" name="TextBox {shape_id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>
      <p:txBody><a:bodyPr wrap="square" anchor="t"/><a:lstStyle/>{''.join(paragraphs)}</p:txBody>
    </p:sp>
    """


def pptx_rect(shape_id: int, x: int, y: int, cx: int, cy: int, fill: str, line: str | None = None) -> str:
    line_xml = f"<a:ln><a:solidFill><a:srgbClr val=\"{line}\"/></a:solidFill></a:ln>" if line else "<a:ln><a:noFill/></a:ln>"
    return f"""
    <p:sp>
      <p:nvSpPr><p:cNvPr id="{shape_id}" name="Rect {shape_id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{fill}"/></a:solidFill>{line_xml}</p:spPr>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody>
    </p:sp>
    """


def pptx_table_cell(shape_id: int, x: int, y: int, cx: int, cy: int, text: str, fill: str, font_size: int = 520, color: str = "111111", bold: bool = False) -> str:
    return f"""
    <p:sp>
      <p:nvSpPr><p:cNvPr id="{shape_id}" name="TableCell {shape_id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="{fill}"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></p:spPr>
      <p:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="35000" rIns="35000" tIns="15000" bIns="15000"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="{font_size}"{' b="1"' if bold else ''}><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:rPr><a:t>{xml_escape(text)}</a:t></a:r></a:p></p:txBody>
    </p:sp>
    """


def pptx_section_lines(title: str, items: List[Dict[str, Any]]) -> List[str]:
    lines = []
    if not items:
        return lines
    lines.append(f"{title}:")
    for item in items:
        item_title = item.get("title", "")
        metric = item.get("metric", "")
        if item_title or metric:
            lines.append(f"{item_title} ({metric})" if metric else item_title)
        for bullet in item.get("bullets", []):
            lines.append(f"- {bullet}")
        if title == 'Major pain points' and item.get('suggestedResolution'):
            lines.append(f"Suggested resolution: {item['suggestedResolution']}")
    return lines


def pptx_slide_xml(page: Dict[str, Any], slide_number: int) -> str:
    payload = page["payload"]
    summary = summary_for_display(payload, page["summary"])
    # PPTX export is a companion download. It mirrors the report content in a
    # simple PowerPoint-native layout while the HTML remains the source format.
    shape_id = 2

    def next_id() -> int:
        nonlocal shape_id
        shape_id += 1
        return shape_id

    category_value = payload.get("pageTitle") or payload.get("category_value") or payload.get("product_channel") or "Selected category"
    is_continuation = page.get("kind") == "continuation"
    title = f"Complaint Analysis: {category_value}" + (" (continued)" if is_continuation else "")
    elements = [
        pptx_text_box(next_id(), 457200, 274320, 10972800, 548640, title, 2400, "880000", True),
        pptx_rect(next_id(), 457200, 914400, 11277600, 731520, "FFFFFF", "880000"),
        pptx_text_box(next_id(), 548640, 1005840, 11094720, 548640, summary["headerText"], 1050, "111111"),
    ]

    if is_continuation:
        text_parts = []
        if (payload.get("right_panel_mode") != "enhanced_care_needs" and payload.get("show_nrc_highlights", True) and payload.get("analysis_feature") != "nrc_flag"):
            nrc_items = summary.get("nrcHighlights", [])
            if nrc_items:
                text_parts.extend(pptx_section_lines("NRC Highlights", nrc_items))
            else:
                text_parts.extend(["NRC Highlights:", "- No NRC-specific complaint evidence is available under this selected category filter."])
        if payload.get("show_premier_highlights", True):
            premier_items = summary.get("premierHighlights", [])
            if premier_items:
                text_parts.extend(pptx_section_lines("Premier & Elite Highlights", premier_items))
            else:
                text_parts.extend(["Premier & Elite Highlights:", "- No Premier or Premier Elite complaint evidence is available under this selected category filter."])
        text_parts.extend(regulatory_section_lines(summary))
        elements.append(pptx_text_box(next_id(), 548640, 1830000, 11094720, 4389120, "\n".join(text_parts), 1000, "111111"))
        elements.append(pptx_text_box(next_id(), 5791200, 6583680, 914400, 182880, f"{slide_number}  INTERNAL", 750, "111111"))
        return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    {''.join(elements)}
  </p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>"""

    trend = payload["monthlyTrend"]
    bar_values = [x["volume"] for x in trend] + [payload["overall"]["prior_year_average"], payload["overall"]["ytd_average"]]
    max_v = max([1] + bar_values)
    chart_x, chart_y, chart_w, chart_h = 548640, 2011680, 4572000, 2194560
    bar_w, gap = 365760, 182880
    for idx, item in enumerate(trend):
        h = int((item["volume"] / max_v) * chart_h)
        x = chart_x + idx * (bar_w + gap)
        y = chart_y + chart_h - h
        elements.append(pptx_rect(next_id(), x, y, bar_w, h, "A81414"))
        elements.append(pptx_text_box(next_id(), x - 91440, y - 228600, bar_w + 182880, 182880, f"{item['volume']:,}", 900, "880000", True))
        elements.append(pptx_text_box(next_id(), x - 91440, chart_y + chart_h + 91440, bar_w + 182880, 182880, item["month_label"], 750, "111111"))
    for label, value, color in [
        ("Prior Year Avg", payload["overall"]["prior_year_average"], "050505"),
        ("YTD Avg", payload["overall"]["ytd_average"], "A81414"),
    ]:
        idx = len(trend) + (0 if label.startswith("Prior") else 1)
        h = int((value / max_v) * chart_h)
        x = chart_x + idx * (bar_w + gap)
        y = chart_y + chart_h - h
        elements.append(pptx_rect(next_id(), x, y, bar_w, h, color))
        elements.append(pptx_text_box(next_id(), x - 91440, y - 228600, bar_w + 182880, 182880, f"{value:,}", 900, color, True))
        elements.append(pptx_text_box(next_id(), x - 91440, chart_y + chart_h + 91440, bar_w + 274320, 274320, label, 650, "111111"))

    table_title = payload.get("tableTitle") or (
        "Monthly Top complaint area by Journey"
        if payload.get("tableGroupField") != "future_complaint_category"
        else "Monthly Top complaint area by Future Complaint Category"
    )
    table_rows = payload.get("tableRowsLast3Months") or payload.get("journeyLast3Months", [])
    months = [month_add(payload["report_month"], i) for i in range(-2, 1)]
    elements.append(pptx_text_box(next_id(), 731520, 4754880, 4389120, 274320, table_title, 1300, "111111", True))
    table_x, table_y = 548640, 5120640
    first_col_w, value_col_w, rate_col_w = 1645920, 457200, 457200
    row_h = 201168
    col_widths = [first_col_w] + [value_col_w, rate_col_w] * 3
    x_positions = [table_x]
    for w in col_widths[:-1]:
        x_positions.append(x_positions[-1] + w)
    group_label = payload.get("tableGroupLabel") or "Journey Grouping"
    header_labels = [group_label.upper()] + [item for m in months for item in (m, "MoM")]
    for col_idx, label in enumerate(header_labels):
        elements.append(pptx_table_cell(next_id(), x_positions[col_idx], table_y, col_widths[col_idx], row_h, label, "A81414", 520, "FFFFFF", True))
    for row_idx, row in enumerate(table_rows[:6], start=1):
        y = table_y + row_idx * row_h
        fill = "FFFFFF" if row_idx % 2 else "E7E7E7"
        group_value = row.get("group_value") or "Unclassified"
        row_values = [group_value]
        for m in months:
            item = row.get(m, {"volume": 0, "mom_rate": 0})
            row_values.extend([f"{item['volume']:,}", fmt_pct(item["mom_rate"])])
        for col_idx, value in enumerate(row_values):
            text_color = "111111"
            if col_idx and col_idx % 2 == 0:
                raw_rate = int(str(value).replace("%", "").replace("+", "") or 0)
                text_color = "880000" if raw_rate >= 20 else ("26753D" if raw_rate <= -20 else "111111")
            elements.append(pptx_table_cell(next_id(), x_positions[col_idx], y, col_widths[col_idx], row_h, value, fill, 500, text_color, col_idx == 0))

    right_x = 6126480
    if payload.get("right_panel_mode") == "enhanced_care_needs":
        figures = payload.get("enhancedCareNeedsFigures") or {}
        right_text_parts = []
        right_text_parts.extend(enhanced_metric_lines(payload, "Mis-selling complaints", figures.get("mis_selling_complaints")))
        right_text_parts.extend(enhanced_metric_lines(payload, "Non-misselling upheld complaint", figures.get("non_misselling_upheld_complaints")))
        right_text_parts.append("Serious complaint | Senior executive cases:")
    else:
        right_text_parts = pptx_section_lines("Major pain points", summary.get("majorPainPoints", []))
        emerging_items = summary.get("emergingIssues", [])
        if emerging_items:
            right_text_parts.extend(pptx_section_lines("Emerging / New Issues", emerging_items))
    right_text_parts.extend(regulatory_section_lines(summary))
    if summary["businessResolutionGroups"]:
        right_text_parts.append(RESOLUTION_TITLE)
        for status, items in summary["businessResolutionGroups"].items():
            right_text_parts.append(status)
            right_text_parts.extend(f"- {item['label']}{item['text']}" for item in items)
        if summary["businessResolutionNote"]:
            right_text_parts.append(summary["businessResolutionNote"])
    elements.append(pptx_text_box(next_id(), right_x, 2011680, 5486400, 4206240, "\n".join(right_text_parts), 900, "111111"))
    elements.append(pptx_text_box(next_id(), 5791200, 6583680, 914400, 182880, f"{slide_number}  INTERNAL", 750, "111111"))

    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    {''.join(elements)}
  </p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>"""


def pptx_slide_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>"""


def pptx_slide_layout_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank"><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
  </p:spTree></p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>"""


def pptx_slide_layout_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"""


def pptx_slide_master_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
  </p:spTree></p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
  <p:txStyles>
    <p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="2400"/></a:lvl1pPr></p:titleStyle>
    <p:bodyStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></p:bodyStyle>
    <p:otherStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"/></a:lvl1pPr></p:otherStyle>
  </p:txStyles>
</p:sldMaster>"""


def pptx_slide_master_rels_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>"""


def pptx_theme_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Complaint Report Theme">
  <a:themeElements>
    <a:clrScheme name="Complaint">
      <a:dk1><a:srgbClr val="111111"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="666666"/></a:dk2><a:lt2><a:srgbClr val="F2F2F2"/></a:lt2>
      <a:accent1><a:srgbClr val="A81414"/></a:accent1><a:accent2><a:srgbClr val="880000"/></a:accent2>
      <a:accent3><a:srgbClr val="D9D9D9"/></a:accent3><a:accent4><a:srgbClr val="050505"/></a:accent4>
      <a:accent5><a:srgbClr val="7F7F7F"/></a:accent5><a:accent6><a:srgbClr val="C00000"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Aptos"><a:majorFont><a:latin typeface="Arial"/></a:majorFont><a:minorFont><a:latin typeface="Arial"/></a:minorFont></a:fontScheme>
    <a:fmtScheme name="Complaint"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>
  </a:themeElements>
  <a:objectDefaults/><a:extraClrSchemeLst/>
</a:theme>"""


def write_pptx(slide_pages: List[Dict[str, Any]], out_pptx: Path) -> None:
    slide_ids = []
    rels = []
    content_overrides = []
    for idx in range(1, len(slide_pages) + 1):
        rel_id = f"rId{idx + 1}"
        slide_ids.append(f'<p:sldId id="{255 + idx}" r:id="{rel_id}"/>')
        rels.append(f'<Relationship Id="{rel_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{idx}.xml"/>')
        content_overrides.append(f'<Override PartName="/ppt/slides/slide{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')

    presentation_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>{''.join(slide_ids)}</p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>"""
    content_types = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  {''.join(content_overrides)}
</Types>"""
    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>"""
    pres_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
  {''.join(rels)}
</Relationships>"""
    app_props = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Complaint Report Generator</Application><PresentationFormat>On-screen Show (16:9)</PresentationFormat><Slides>{len(slide_pages)}</Slides>
</Properties>"""
    core_props = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
  <dc:title>Complaint Analysis Report</dc:title><dc:creator>Complaint Report Generator</dc:creator>
</cp:coreProperties>"""

    with zipfile.ZipFile(out_pptx, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("docProps/app.xml", app_props)
        z.writestr("docProps/core.xml", core_props)
        z.writestr("ppt/presentation.xml", presentation_xml)
        z.writestr("ppt/_rels/presentation.xml.rels", pres_rels)
        z.writestr("ppt/slideMasters/slideMaster1.xml", pptx_slide_master_xml())
        z.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", pptx_slide_master_rels_xml())
        z.writestr("ppt/slideLayouts/slideLayout1.xml", pptx_slide_layout_xml())
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", pptx_slide_layout_rels_xml())
        z.writestr("ppt/theme/theme1.xml", pptx_theme_xml())
        for idx, page in enumerate(slide_pages, start=1):
            z.writestr(f"ppt/slides/slide{idx}.xml", pptx_slide_xml(page, idx))
            z.writestr(f"ppt/slides/_rels/slide{idx}.xml.rels", pptx_slide_rels_xml())


def find_headless_browser() -> str | None:
    candidates = [
        shutil.which("msedge"),
        shutil.which("chrome"),
        shutil.which("chromium"),
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    ]
    for candidate in candidates:
        if candidate and Path(candidate).exists():
            return candidate
    return None


def slide_image_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld><p:spTree>
    <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
    <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    <p:pic>
      <p:nvPicPr><p:cNvPr id="2" name="HTML report page"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
      <p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
      <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
    </p:pic>
  </p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>"""


def write_image_pptx(image_paths: List[Path], out_pptx: Path) -> None:
    slide_ids = []
    rels = []
    content_overrides = []
    for idx in range(1, len(image_paths) + 1):
        rel_id = f"rId{idx}"
        slide_ids.append(f'<p:sldId id="{255 + idx}" r:id="{rel_id}"/>')
        rels.append(f'<Relationship Id="{rel_id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{idx}.xml"/>')
        content_overrides.append(f'<Override PartName="/ppt/slides/slide{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')

    presentation_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldIdLst>{''.join(slide_ids)}</p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>"""
    content_types = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  {''.join(content_overrides)}
</Types>"""
    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"""
    pres_rels = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{''.join(rels)}</Relationships>"""

    with zipfile.ZipFile(out_pptx, "w", compression=zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", content_types)
        z.writestr("_rels/.rels", root_rels)
        z.writestr("ppt/presentation.xml", presentation_xml)
        z.writestr("ppt/_rels/presentation.xml.rels", pres_rels)
        for idx, image_path in enumerate(image_paths, start=1):
            z.writestr(f"ppt/slides/slide{idx}.xml", slide_image_xml())
            z.writestr(
                f"ppt/slides/_rels/slide{idx}.xml.rels",
                """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
</Relationships>""".replace("image1.png", f"image{idx}.png"),
            )
            z.write(image_path, f"ppt/media/image{idx}.png")


def write_pptx_from_html_pages(page_sections: List[str], style_css: str, out_pptx: Path) -> None:
    browser = find_headless_browser()
    if not browser:
        raise RuntimeError("Cannot create PPTX export because no headless Edge/Chrome executable was found.")

    with tempfile.TemporaryDirectory(prefix="complaint_html_to_pptx_") as tmp:
        tmp_dir = Path(tmp)
        images = []
        for idx, section in enumerate(page_sections, start=1):
            page_path = tmp_dir / f"page_{idx}.html"
            image_path = tmp_dir / f"page_{idx}.png"
            page_path.write_text(f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><style>
{style_css}
body {{ margin: 0; background: #fff; }}
.page {{ margin: 0; box-shadow: none; page-break-after: auto; }}
.download-bar {{ display: none; }}
</style></head><body>{section}</body></html>""", encoding="utf-8")
            cmd = [
                browser,
                "--headless",
                "--disable-gpu",
                "--hide-scrollbars",
                "--window-size=1280,720",
                f"--screenshot={image_path}",
                page_path.as_uri(),
            ]
            subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            images.append(image_path)
        write_image_pptx(images, out_pptx)


def render_pages(pages: List[Tuple[Dict[str, Any], Dict[str, Any]]], out_html: Path, pptx_filename: str | None = None) -> None:
    # HTML rendering is intentionally template-driven: GPT/local summary can
    # change wording, but page structure, colors, chart/table positions, and
    # section ordering remain locked for repeatable monthly MI output.
    page_html = []
    report_pages = []
    for idx, (payload, summary) in enumerate(pages, start=1):
        summary = summary_for_display(payload, summary)
        category_value = payload.get("pageTitle") or payload.get("category_value") or payload.get("product_channel") or "Selected category"
        feature_label = payload.get("analysis_feature_label") or "Analysis Feature"
        note_text = (
            "Note: Enhanced Care Needs right-side figures apply this page filter first, then count distinct complaint item numbers within each final category."
            if payload.get("right_panel_mode") == "enhanced_care_needs" else
            "Note: The separate NRC Highlights section is disabled for this page."
            if not payload.get("show_nrc_highlights", True) else
            "Note: This page is already split by NRC status, so the separate NRC section is omitted."
            if payload.get("analysis_feature") == "nrc_flag"
            else f"Note: Full version includes NON_NRC + NRC within selected {feature_label}. NRC highlights are analysed separately using nrc_flag = NRC within the same selection."
        )
        # The browser export reads reportPages rather than the rendered DOM.
        # Embed only the visible narrative fields used by the PPTX exporter.
        export_summary = {"headerText": summary["headerText"]}
        for section in ("majorPainPoints", "emergingIssues", "nrcHighlights", "premierHighlights"):
            export_summary[section] = [
                {
                    field: item[field]
                    for field in ("title", "metric", "bullets", "suggestedResolution")
                    if field in item
                }
                for item in summary[section]
            ]
        export_summary["regulatoryCaseLines"] = summary["regulatoryCaseLines"]
        export_summary["regulatoryCaseNote"] = summary["regulatoryCaseNote"]
        if summary["businessResolutionGroups"]:
            export_summary["businessResolutionTitle"] = RESOLUTION_TITLE
            for field in ("businessResolutionGroups", "businessResolutionCount", "businessResolutionNote"):
                export_summary[field] = summary[field]
        # Raw individual case text and undisplayed references stay local, never
        # in the HTML's embedded PPT export data.
        export_payload = {key: value for key, value in payload.items()
                          if key not in {"regulatoryUpheldCaseTargets", "regulatoryUpheldCaseMissingEvidenceRefs"}}
        report_pages.append({"payload": {**export_payload, "pageNote": note_text}, "summary": export_summary})
        nrc_section = ""
        if (payload.get("show_nrc_highlights", True) and payload.get("analysis_feature") != "nrc_flag"):
            nrc_section = section_list("NRC Highlights:", summary.get("nrcHighlights", []))
        if (payload.get("show_nrc_highlights", True) and payload.get("analysis_feature") != "nrc_flag") and not nrc_section:
            nrc_section = (
                "<h3>NRC Highlights:</h3>"
                "<ul><li>No NRC-specific complaint evidence is available under this selected category filter.</li></ul>"
            )
        premier_section = ""
        if payload.get("show_premier_highlights", True):
            premier_section = section_list("Premier & Elite Highlights:", summary.get("premierHighlights", []))
            if not premier_section:
                premier_section = (
                    "<h3>Premier & Elite Highlights:</h3>"
                    "<ul><li>No Premier or Premier Elite complaint evidence is available under this selected category filter.</li></ul>"
                )
        emerging_section = ""
        if payload.get("right_panel_mode") != "enhanced_care_needs":
            emerging_section = section_list("Emerging / New Issues:", summary.get("emergingIssues", []))
        right_panel_html = (
            enhanced_right_panel_html(payload) + premier_section
            if payload.get("right_panel_mode") == "enhanced_care_needs"
            else f"""
              {section_list("Major pain points:", summary.get("majorPainPoints", []), show_resolution=True)}
              {emerging_section}
              {nrc_section}
              {premier_section}
            """
        )
        right_panel_html += regulatory_section_html(summary)
        right_panel_html += business_resolution_html(summary)
        page_html.append(f"""
        <section class="page">
          <h1>Complaint Analysis: {html_escape(category_value)}</h1>
          <div class="headline">{html_escape(summary['headerText']).replace(chr(10), '<br>')}</div>
          <div class="content-grid">
            <div class="left">
              {trend_svg(payload)}
              {journey_table_html(payload)}
              <p class="note">{html_escape(note_text)}</p>
            </div>
            <div class="right">
              {right_panel_html}
            </div>
          </div>
          <footer>{idx} &nbsp;&nbsp; INTERNAL</footer>
        </section>
        """)
    style_css = f"""
    * {{ box-sizing: border-box; }}
    body {{ margin: 0; background: #e9e9e9; font-family: Arial, Helvetica, sans-serif; color: #111; }}
    .download-bar {{ position: sticky; top: 0; z-index: 20; width: 1600px; margin: 0 auto; padding: 10px 0 0; text-align: right; }}
    .download-btn {{ appearance: none; border: 1px solid {DEEP_RED}; background: {DEEP_RED}; color: #fff; font-weight: 700; font-size: 14px; padding: 8px 14px; cursor: pointer; border-radius: 4px; }}
    .download-btn:hover {{ background: {RED}; }}
    .page {{ width: 1600px; min-height: 900px; margin: 24px auto; padding: 30px 52px 18px; background: #fff; box-shadow: 0 8px 24px rgba(0,0,0,.14); page-break-after: always; overflow: hidden; }}
    h1 {{ margin: 0 0 14px; color: {DEEP_RED}; font-size: 33px; line-height: 1.05; }}
    .headline {{ border: 2px solid {DEEP_RED}; padding: 9px 13px; font-size: 19px; line-height: 1.22; margin-bottom: 22px; }}
    .topic-resolution {{ margin: 4px 0 8px 0; font-size: 14px; line-height: 1.16; }}
    .business-resolutions .topic-resolution:empty {{ display: none; }}
    .business-resolutions li {{ overflow-wrap: anywhere; white-space: pre-line; }}
    .content-grid {{ display: grid; grid-template-columns: 52% 48%; gap: 28px; align-items: start; }}
    .trend-chart {{ width: 100%; height: 360px; display: block; }}
    .table-caption {{ font-size: 22px; text-align: center; margin: 8px 0 7px; color: #111; }}
    table {{ border-collapse: collapse; width: 100%; font-size: 11px; }}
    th {{ background: {RED}; color: #fff; border: 1px solid #7b1111; padding: 5px 6px; text-align: center; }}
    td {{ border: 1px solid #ccc; padding: 5px 6px; text-align: right; }}
    td:first-child {{ text-align: left; }}
    tbody tr:nth-child(even) td {{ background: #e7e7e7; }}
    /* Match the zebra-row selector's specificity so these later movement
       rules consistently override the grey background on both odd/even rows. */
    tbody tr td.bad {{ color: {DEEP_RED}; font-weight: 700; background: #f4d0d0; }}
    tbody tr td.good {{ color: #26753d; font-weight: 700; background: #dbeed7; }}
    h3 {{ color: {DEEP_RED}; margin: 0 0 3px; font-size: 18px; }}
    .text-block {{ margin: 0 0 10px; font-size: 15px; line-height: 1.17; }}
    .text-block ul, .right > ul {{ margin: 3px 0 10px 17px; padding: 0; font-size: 14px; line-height: 1.16; }}
    .enhanced-block {{ margin: 0 0 24px; }}
    .enhanced-metric {{ margin: 5px 0 4px; font-size: 15px; line-height: 1.2; }}
    .enhanced-block ul {{ margin: 4px 0 10px 19px; padding: 0; font-size: 14px; line-height: 1.2; }}
    .evidence {{ color: #555; font-size: 12px; }}
    .note {{ color: #444; font-size: 12px; margin-top: 14px; }}
    footer {{ text-align: center; font-size: 14px; margin-top: 10px; letter-spacing: .03em; }}
    @media print {{ body {{ background: #fff; }} .download-bar {{ display: none; }} .page {{ margin: 0; width: auto; min-height: auto; box-shadow: none; }} }}
    """

    # The browser builds the PPTX directly from the same report payload used by
    # the HTML. Add an export marker to the file name so users can easily tell
    # they are downloading the current browser-generated version, not an older
    # locally generated PPTX that may still be cached in Downloads.
    embedded_pptx_name = pptx_filename or f"{out_html.stem}_html_export.pptx"
    report_pages_json = json.dumps(report_pages, ensure_ascii=False).replace("<", "\\u003c")
    client_pptx_js = r"""
    const reportPages = __REPORT_PAGES_JSON__;
    const pptxFilename = __PPTX_FILENAME__;

    const RED = "A81414";
    const DEEP_RED = "880000";
    const BLACK = "050505";

    function xmlEscape(value) {
      return String(value ?? "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
    }

    function fmtPct(value) {
      const n = Number(value || 0);
      return `${n > 0 ? "+" : ""}${Math.round(n)}%`;
    }

    function monthAdd(yyyyMm, delta) {
      const [y, m] = yyyyMm.split("-").map(Number);
      const d = new Date(y, m - 1 + delta, 1);
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
    }

    function textBox(id, x, y, cx, cy, text, fontSize = 1200, color = "111111", bold = false) {
      const lines = String(text || "").split(/\n+/).map(x => x.trim()).filter(Boolean);
      const paragraphs = (lines.length ? lines : [""]).map(line =>
        `<a:p><a:r><a:rPr lang="en-US" sz="${fontSize}"${bold ? ' b="1"' : ""}><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:rPr><a:t>${xmlEscape(line)}</a:t></a:r><a:endParaRPr lang="en-US" sz="${fontSize}"/></a:p>`
      ).join("");
      return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TextBox ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="t"/><a:lstStyle/>${paragraphs}</p:txBody></p:sp>`;
    }

    function rect(id, x, y, cx, cy, fill, line = null) {
      const lineXml = line ? `<a:ln><a:solidFill><a:srgbClr val="${line}"/></a:solidFill></a:ln>` : `<a:ln><a:noFill/></a:ln>`;
      return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Rect ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>${lineXml}</p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>`;
    }

    function tableCell(id, x, y, cx, cy, text, fill, fontSize = 520, color = "111111", bold = false) {
      return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="TableCell ${id}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="${fill}"/></a:solidFill><a:ln w="6350"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="ctr" lIns="35000" rIns="35000" tIns="15000" bIns="15000"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="${fontSize}"${bold ? ' b="1"' : ""}><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:rPr><a:t>${xmlEscape(text)}</a:t></a:r></a:p></p:txBody></p:sp>`;
    }

    function sectionLines(title, items) {
      const lines = [];
      if (!items || !items.length) return lines;
      lines.push(`${title}:`);
      for (const item of items) {
        if (item.title || item.metric) lines.push(item.metric ? `${item.title || ""} (${item.metric})` : `${item.title || ""}`);
        for (const bullet of (item.bullets || [])) lines.push(`- ${bullet}`);
        if (title === "Major pain points" && item.suggestedResolution) lines.push(`Suggested resolution: ${item.suggestedResolution}`);
      }
      return lines;
    }

    function slideXml(page, slideNumber) {
      const payload = page.payload;
      const summary = page.summary;
      let shapeId = 2;
      const nextId = () => ++shapeId;
      const category = payload.pageTitle || payload.category_value || payload.product_channel || "Selected category";
      const elements = [];
      elements.push(textBox(nextId(), 457200, 210000, 11100000, 430000, `Complaint Analysis: ${category}`, 2300, DEEP_RED, true));
      elements.push(rect(nextId(), 457200, 770000, 11277600, 610000, "FFFFFF", DEEP_RED));
      elements.push(textBox(nextId(), 548640, 850000, 11094720, 470000, summary.headerText || summary.headline || "", 1050, "111111"));

      const trend = payload.monthlyTrend || [];
      const values = trend.map(x => Number(x.volume || 0)).concat([payload.overall.prior_year_average || 0, payload.overall.ytd_average || 0]);
      const maxV = Math.max(1, ...values);
      const chartX = 548640, chartY = 1660000, chartH = 2350000, barW = 365760, gap = 182880;
      trend.forEach((item, idx) => {
        const h = Math.round((Number(item.volume || 0) / maxV) * chartH);
        const x = chartX + idx * (barW + gap);
        const y = chartY + chartH - h;
        elements.push(rect(nextId(), x, y, barW, h, RED));
        elements.push(textBox(nextId(), x - 91440, y - 190000, barW + 182880, 170000, Number(item.volume || 0).toLocaleString(), 780, DEEP_RED, true));
        elements.push(textBox(nextId(), x - 91440, chartY + chartH + 65000, barW + 182880, 150000, item.month_label || "", 620, "111111"));
      });
      [["Prior Year Avg", payload.overall.prior_year_average || 0, BLACK], ["YTD Avg", payload.overall.ytd_average || 0, RED]].forEach(([label, value, color], extraIdx) => {
        const idx = trend.length + extraIdx;
        const h = Math.round((Number(value || 0) / maxV) * chartH);
        const x = chartX + idx * (barW + gap);
        const y = chartY + chartH - h;
        elements.push(rect(nextId(), x, y, barW, h, color));
        elements.push(textBox(nextId(), x - 91440, y - 190000, barW + 182880, 170000, Number(value || 0).toLocaleString(), 780, color, true));
        elements.push(textBox(nextId(), x - 91440, chartY + chartH + 65000, barW + 274320, 220000, label, 560, "111111"));
      });

      const tableTitle = payload.tableTitle || (payload.tableGroupField === "future_complaint_category" ? "Monthly Top complaint area by Future Complaint Category" : "Monthly Top complaint area by Journey");
      elements.push(textBox(nextId(), 731520, 4590000, 4389120, 250000, tableTitle, 1150, "111111", true));
      const tableRows = payload.tableRowsLast3Months || payload.journeyLast3Months || [];
      const months = [monthAdd(payload.report_month, -2), monthAdd(payload.report_month, -1), payload.report_month];
      const tableX = 548640, tableY = 4940000, firstColW = 1645920, valueColW = 457200, rateColW = 457200, rowH = 190000;
      const colWidths = [firstColW, valueColW, rateColW, valueColW, rateColW, valueColW, rateColW];
      const xPos = [tableX];
      for (let i = 0; i < colWidths.length - 1; i++) xPos.push(xPos[i] + colWidths[i]);
      const groupLabel = (payload.tableGroupLabel || "Journey Grouping").toUpperCase();
      const header = [groupLabel, months[0], "MoM", months[1], "MoM", months[2], "MoM"];
      header.forEach((label, i) => elements.push(tableCell(nextId(), xPos[i], tableY, colWidths[i], rowH, label, RED, 470, "FFFFFF", true)));
      tableRows.slice(0, 6).forEach((row, rowIdx) => {
        const y = tableY + (rowIdx + 1) * rowH;
        const fill = rowIdx % 2 ? "E7E7E7" : "FFFFFF";
        const values = [row.group_value || "Unclassified"];
        months.forEach(m => {
          const item = row[m] || {volume: 0, mom_rate: 0};
          values.push(Number(item.volume || 0).toLocaleString(), fmtPct(item.mom_rate));
        });
        values.forEach((value, i) => {
          let color = "111111";
          if (i && i % 2 === 0) {
            const raw = Number(String(value).replace("%", "").replace("+", "")) || 0;
            color = raw >= 20 ? DEEP_RED : (raw <= -20 ? "26753D" : "111111");
          }
          elements.push(tableCell(nextId(), xPos[i], y, colWidths[i], rowH, value, fill, 430, color, i === 0));
        });
      });

      const rightLines = [];
      if (payload.right_panel_mode === "enhanced_care_needs") {
        const figures = payload.enhancedCareNeedsFigures || {};
        const pushEnhanced = (title, metric) => {
          rightLines.push(`${title}:`);
          if (!metric) return;
          const current = Number(metric.current_volume || 0);
          const previous = Number(metric.previous_volume || 0);
          const mom = metric.mom_rate == null ? "N/A" : fmtPct(metric.mom_rate);
          rightLines.push(`${payload.report_month_label || payload.report_month}: ${current.toLocaleString()}, ${(current - previous) >= 0 ? "+" : ""}${(current - previous).toLocaleString()}/${mom} vs prior month`);
          (metric.category_breakdown || []).forEach(item => rightLines.push(`- ${item.category || "Unclassified"}: ${Number(item.volume || 0).toLocaleString()}`));
        };
        pushEnhanced("Mis-selling complaints", figures.mis_selling_complaints);
        pushEnhanced("Non-misselling upheld complaint", figures.non_misselling_upheld_complaints);
        rightLines.push("Serious complaint | Senior executive cases:");
      } else {
        rightLines.push(...sectionLines("Major pain points", summary.majorPainPoints || []));
        if ((summary.emergingIssues || []).length) rightLines.push(...sectionLines("Emerging / New Issues", summary.emergingIssues));
        if (payload.show_nrc_highlights !== false && (payload.analysis_feature || "") !== "nrc_flag") {
          if ((summary.nrcHighlights || []).length) rightLines.push(...sectionLines("NRC Highlights", summary.nrcHighlights));
          else rightLines.push("NRC Highlights:", "- No NRC-specific complaint evidence is available under this selected category filter.");
        }
        if (payload.show_premier_highlights !== false) {
          if ((summary.premierHighlights || []).length) rightLines.push(...sectionLines("Premier & Elite Highlights", summary.premierHighlights));
          else rightLines.push("Premier & Elite Highlights:", "- No Premier or Premier Elite complaint evidence is available under this selected category filter.");
        }
      }
      if (payload.right_panel_mode === "enhanced_care_needs" && payload.show_premier_highlights !== false) {
        if ((summary.premierHighlights || []).length) rightLines.push(...sectionLines("Premier & Elite Highlights", summary.premierHighlights));
        else rightLines.push("Premier & Elite Highlights:", "- No Premier or Premier Elite complaint evidence is available under this selected category filter.");
      }
      if ((summary.regulatoryCaseLines || []).length) {
        rightLines.push("Regulatory Upheld Case:", ...summary.regulatoryCaseLines.map(text => `- ${text}`));
        if (summary.regulatoryCaseNote) rightLines.push(summary.regulatoryCaseNote);
      }
      elements.push(textBox(nextId(), 6330000, 1600000, 5486400, 4550000, rightLines.join("\n"), 720, "111111"));
      elements.push(textBox(nextId(), 5791200, 6620000, 914400, 160000, `${slideNumber}  INTERNAL`, 700, "111111"));
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>${elements.join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
    }

    const encoder = new TextEncoder();
    function crc32(bytes) {
      let c = ~0;
      for (let i = 0; i < bytes.length; i++) {
        c ^= bytes[i];
        for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xEDB88320 & -(c & 1));
      }
      return ~c >>> 0;
    }
    function u16(n) { return [n & 255, (n >>> 8) & 255]; }
    function u32(n) { return [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]; }
    function makeZip(files) {
      const chunks = [];
      const central = [];
      let offset = 0;
      for (const file of files) {
        const name = encoder.encode(file.name);
        const data = encoder.encode(file.content);
        const crc = crc32(data);
        const local = new Uint8Array([...u32(0x04034b50), ...u16(20), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u32(crc), ...u32(data.length), ...u32(data.length), ...u16(name.length), ...u16(0), ...name, ...data]);
        chunks.push(local);
        central.push(new Uint8Array([...u32(0x02014b50), ...u16(20), ...u16(20), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u32(crc), ...u32(data.length), ...u32(data.length), ...u16(name.length), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(offset), ...name]));
        offset += local.length;
      }
      const centralOffset = offset;
      chunks.push(...central);
      const centralSize = central.reduce((sum, x) => sum + x.length, 0);
      chunks.push(new Uint8Array([...u32(0x06054b50), ...u16(0), ...u16(0), ...u16(files.length), ...u16(files.length), ...u32(centralSize), ...u32(centralOffset), ...u16(0)]));
      return new Blob(chunks, {type: "application/vnd.openxmlformats-officedocument.presentationml.presentation"});
    }

    function buildPptxBlob() {
      const slideOverrides = reportPages.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join("");
      const slideIds = reportPages.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join("");
      const slideRels = reportPages.map((_, i) => `<Relationship Id="rId${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`).join("");
      const files = [
        {name: "[Content_Types].xml", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>${slideOverrides}</Types>`},
        {name: "_rels/.rels", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`},
        {name: "docProps/app.xml", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Complaint Report HTML Export</Application><PresentationFormat>On-screen Show (16:9)</PresentationFormat><Slides>${reportPages.length}</Slides></Properties>`},
        {name: "docProps/core.xml", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>Complaint Analysis Report</dc:title><dc:creator>Complaint Report HTML Export</dc:creator></cp:coreProperties>`},
        {name: "ppt/presentation.xml", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${slideIds}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`},
        {name: "ppt/_rels/presentation.xml.rels", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>${slideRels}</Relationships>`},
        {name: "ppt/slideMasters/slideMaster1.xml", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>`},
        {name: "ppt/slideMasters/_rels/slideMaster1.xml.rels", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`},
        {name: "ppt/slideLayouts/slideLayout1.xml", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`},
        {name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`},
        {name: "ppt/theme/theme1.xml", content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Complaint Report Theme"><a:themeElements><a:clrScheme name="Complaint"><a:dk1><a:srgbClr val="111111"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="666666"/></a:dk2><a:lt2><a:srgbClr val="F2F2F2"/></a:lt2><a:accent1><a:srgbClr val="A81414"/></a:accent1><a:accent2><a:srgbClr val="880000"/></a:accent2><a:accent3><a:srgbClr val="D9D9D9"/></a:accent3><a:accent4><a:srgbClr val="050505"/></a:accent4><a:accent5><a:srgbClr val="7F7F7F"/></a:accent5><a:accent6><a:srgbClr val="C00000"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Arial"><a:majorFont><a:latin typeface="Arial"/></a:majorFont><a:minorFont><a:latin typeface="Arial"/></a:minorFont></a:fontScheme><a:fmtScheme name="Complaint"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`},
      ];
      reportPages.forEach((page, i) => {
        files.push({name: `ppt/slides/slide${i + 1}.xml`, content: slideXml(page, i + 1)});
        files.push({name: `ppt/slides/_rels/slide${i + 1}.xml.rels`, content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`});
      });
      return makeZip(files);
    }

    function downloadPptxFromHtml() {
      const blob = buildPptxBlob();
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = pptxFilename;
      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(url);
    }
    """.replace("__REPORT_PAGES_JSON__", report_pages_json).replace("__PPTX_FILENAME__", json.dumps(embedded_pptx_name))
    jszip_js = read_js_dependency(
        "JSZip",
        "JSZIP_MIN_JS_PATH",
        JSZIP_MIN_JS_CANDIDATES + node_path_candidates("jszip", "dist/jszip.min.js"),
    ).replace("</script", "<\\/script")
    pptxgen_js = read_js_dependency(
        "PptxGenJS",
        "PPTXGEN_MIN_JS_PATH",
        PPTXGEN_MIN_JS_CANDIDATES + node_path_candidates("pptxgenjs", "dist/pptxgen.min.js"),
    ).replace("</script", "<\\/script")
    client_pptx_js = jszip_js + "\n" + pptxgen_js + "\n" + r"""
    const reportPages = __REPORT_PAGES_JSON__;
    const pptxFilename = __PPTX_FILENAME__;
    const PptxCtor = window.pptxgenjs || window.pptxgen || window.PptxGenJS;
    const PPT_RED = "A81414";
    const PPT_DEEP_RED = "880000";
    const PPT_GREEN = "26753D";

    function fmtPct(value) {
      const n = Number(value || 0);
      return `${n > 0 ? "+" : ""}${Math.round(n)}%`;
    }

    function monthAdd(yyyyMm, delta) {
      const [y, m] = yyyyMm.split("-").map(Number);
      const d = new Date(y, m - 1 + delta, 1);
      return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`;
    }

    function buildSectionText(title, items) {
      const lines = [];
      if (!items || !items.length) return lines;
      lines.push(`${title}:`);
      for (const item of items) {
        if (item.title || item.metric) lines.push(item.metric ? `${item.title || ""} (${item.metric})` : `${item.title || ""}`);
        for (const bullet of (item.bullets || [])) lines.push(`- ${bullet}`);
        if (title === "Major pain points" && item.suggestedResolution) lines.push(`Suggested resolution: ${item.suggestedResolution}`);
      }
      return lines;
    }

    function addText(slide, text, x, y, w, h, opts = {}) {
      slide.addText(String(text || ""), {
        x, y, w, h,
        fontFace: "Arial",
        fontSize: opts.fontSize || 8,
        bold: Boolean(opts.bold),
        color: opts.color || "111111",
        margin: opts.margin ?? 0.02,
        breakLine: false,
        fit: "shrink",
        valign: opts.valign || "top",
        align: opts.align || "left",
      });
    }

    function addRect(slide, x, y, w, h, fill, line = fill) {
      slide.addShape("rect", {
        x, y, w, h,
        fill: { color: fill },
        line: { color: line, width: line ? 0.5 : 0 },
      });
    }

    function addBarChart(slide, payload) {
      const trend = payload.monthlyTrend || [];
      const values = trend.map(x => Number(x.volume || 0)).concat([payload.overall.prior_year_average || 0, payload.overall.ytd_average || 0]);
      const maxV = Math.max(1, ...values);
      const chartX = 0.6, chartY = 1.85, chartH = 2.65, barW = 0.42, gap = 0.18;
      const barLabel = (text, x, y, color) =>
        addText(slide, text, x - 0.1, Math.max(1.55, y - 0.23), barW + 0.2, 0.2,
                {fontSize: 9, color, bold: true, align: "center", margin: 0});
      trend.forEach((item, idx) => {
        const h = (Number(item.volume || 0) / maxV) * chartH;
        const x = chartX + idx * (barW + gap);
        const y = chartY + chartH - h;
        addRect(slide, x, y, barW, h, PPT_RED, PPT_RED);
        barLabel(Number(item.volume || 0).toLocaleString(), x, y, PPT_DEEP_RED);
        addText(slide, item.month_label || "", x - 0.08, chartY + chartH + 0.06, barW + 0.16, 0.2,
                {fontSize: 7.2, align: "center", margin: 0});
      });
      [["Prior Year Avg", payload.overall.prior_year_average || 0, "050505"], ["YTD Avg", payload.overall.ytd_average || 0, PPT_RED]].forEach(([label, value, color], extraIdx) => {
        const idx = trend.length + extraIdx;
        const h = (Number(value || 0) / maxV) * chartH;
        const x = chartX + idx * (barW + gap);
        const y = chartY + chartH - h;
        addRect(slide, x, y, barW, h, color, color);
        barLabel(Number(value || 0).toLocaleString(), x, y, color);
        addText(slide, label === "Prior Year Avg" ? "Prior Year\nAvg" : label,
                x - 0.18, chartY + chartH + 0.04, barW + 0.36, 0.34,
                {fontSize: 7.1, align: "center", margin: 0});
      });
    }

    function addJourneyTable(slide, payload) {
      const rows = payload.tableRowsLast3Months || payload.journeyLast3Months || [];
      const months = [monthAdd(payload.report_month, -2), monthAdd(payload.report_month, -1), payload.report_month];
      const tableTitle = payload.tableTitle || (payload.tableGroupField === "future_complaint_category" ? "Monthly Top complaint area by Future Complaint Category" : "Monthly Top complaint area by Journey");
      const tableX = 0.6, tableY = 5.36;
      const colW = [1.88, 0.58, 0.5, 0.58, 0.5, 0.58, 0.5];
      const rowH = Math.min(0.18, 1.5 / (rows.length + 2));
      const tableFont = Math.min(7.2, Math.max(3, rowH * 48));
      addText(slide, tableTitle, tableX, 5.04, 5.2, 0.28, {fontSize: 11.5, bold: true});
      const tableData = [];
      tableData.push([
        { text: "BANK FIRST RECD DT Month", options: { bold: true, color: "FFFFFF", fill: PPT_RED } },
        ...months.flatMap(m => [
          { text: m, options: { bold: true, color: "FFFFFF", fill: PPT_RED } },
          { text: m, options: { bold: true, color: "FFFFFF", fill: PPT_RED } },
        ]),
      ]);
      tableData.push([
        { text: (payload.tableGroupLabel || "Journey Grouping").toUpperCase(), options: { bold: true, color: "FFFFFF", fill: PPT_RED } },
        ...months.flatMap(() => [
          { text: "Volume", options: { bold: true, color: "FFFFFF", fill: PPT_RED } },
          { text: "MoM Rate", options: { bold: true, color: "FFFFFF", fill: PPT_RED } },
        ]),
      ]);
      rows.forEach((row, idx) => {
        const fill = idx % 2 ? "E7E7E7" : "FFFFFF";
        const line = [{ text: row.group_value || row.journey_grouping || row.future_complaint_category || "Unclassified", options: { bold: true, fill } }];
        months.forEach(m => {
          const item = row[m] || { volume: 0, mom_rate: 0 };
          const rate = Number(item.mom_rate || 0);
          line.push({ text: Number(item.volume || 0).toLocaleString(), options: { fill } });
          line.push({ text: fmtPct(rate), options: { fill, color: rate >= 20 ? PPT_DEEP_RED : (rate <= -20 ? PPT_GREEN : "111111"), bold: Math.abs(rate) >= 20 } });
        });
        tableData.push(line);
      });
      slide.addTable(tableData, {
        x: tableX, y: tableY, w: colW.reduce((total, width) => total + width, 0),
        rowH,
        colW,
        fontFace: "Arial",
        fontSize: tableFont,
        border: { type: "solid", color: "BFBFBF", pt: 0.4 },
        margin: 0.015,
        valign: "middle",
        align: "center",
      });
      return rows.length;
    }

    function addRichLine(slide, runs, x, y, w, h, opts = {}) {
      slide.addText(runs, {
        x, y, w, h,
        fontFace: "Arial",
        fontSize: opts.fontSize || 6.6,
        color: opts.color || "111111",
        margin: opts.margin || 0.01,
        fit: "shrink",
        valign: "top",
        breakLine: false,
      });
    }

    function addBullet(slide, text, x, y, w, h, opts = {}) {
      slide.addText([
        { text: "\u2022  ", options: { bold: true, color: opts.bulletColor || "111111" } },
        { text: String(text || ""), options: { color: opts.color || "111111" } },
      ], {
        x, y, w, h,
        fontFace: "Arial",
        fontSize: opts.fontSize || 6.4,
        margin: opts.margin || 0.01,
        fit: "shrink",
        valign: "top",
        breakLine: false,
      });
    }

    function addNarrativeSection(slide, title, items, x, y, w, opts = {}) {
      if (!items || !items.length) return y;
      addText(slide, `${title}:`, x, y, w, 0.16, {fontSize: opts.headerSize || 7.5, bold: true, color: PPT_DEEP_RED});
      y += 0.17;
      for (const item of items) {
        if (item.title || item.metric) {
          addRichLine(slide, [
            { text: item.title || "", options: { bold: true, color: "111111" } },
            { text: item.metric ? ` (${item.metric})` : "", options: { color: "111111" } },
          ], x, y, w, 0.18, {fontSize: opts.itemSize || 6.9});
          y += 0.18;
        }
        for (const bullet of (item.bullets || [])) {
          addBullet(slide, bullet, x + 0.08, y, w - 0.08, opts.bulletHeight || 0.28, {fontSize: opts.bulletSize || 6.35});
          y += opts.bulletStep || 0.25;
        }
        y += 0.05;
      }
      return y + 0.04;
    }

    function addAdaptiveNarrative(firstSlide, payload, summary) {
      // Keep the complete right panel in ONE editable shape. Paragraphs wrap
      // inside PowerPoint, rather than becoming a separate shape per line.
      const groups = [];
      const section = (title, items, fallback = null) => {
        if ((!items || !items.length) && fallback === null) return;
        const entries = [{kind: "section", text: `${title}:`}];
        if (!items || !items.length) entries.push({kind: "bullet", text: fallback});
        else for (const item of items) {
          if (item.title || item.metric) entries.push({kind: "item", text: item.metric ? `${item.title || ""} (${item.metric})` : item.title});
          for (const bullet of (item.bullets || [])) entries.push({kind: "bullet", text: bullet});
          if (title === "Major pain points" && item.suggestedResolution)
            entries.push({kind: "action", text: `Suggested resolution: ${item.suggestedResolution}`});
        }
        groups.push(entries);
      };
      if (payload.right_panel_mode === "enhanced_care_needs") {
        const figures = payload.enhancedCareNeedsFigures || {};
        const enhanced = (title, metric) => {
          const entries = [{kind: "section", text: `${title}:`}];
          if (metric) {
            const current = Number(metric.current_volume || 0);
            const previous = Number(metric.previous_volume || 0);
            const difference = current - previous;
            const mom = metric.mom_rate == null ? "N/A" : fmtPct(metric.mom_rate);
            entries.push({kind: "item", text: `${payload.report_month_label || payload.report_month}: ${current.toLocaleString()}, ${difference >= 0 ? "+" : ""}${difference.toLocaleString()}/${mom} vs prior month`});
            for (const item of (metric.category_breakdown || [])) entries.push({kind: "bullet", text: `${item.category || "Unclassified"}: ${Number(item.volume || 0).toLocaleString()}`});
          }
          groups.push(entries);
        };
        enhanced("Mis-selling complaints", figures.mis_selling_complaints);
        enhanced("Non-misselling upheld complaint", figures.non_misselling_upheld_complaints);
        enhanced("Serious complaint | Senior executive cases", figures.serious_senior_executive_cases);
      } else {
        section("Major pain points", summary.majorPainPoints || []);
        section("Emerging / New Issues", summary.emergingIssues || []);
        if (payload.show_nrc_highlights !== false && (payload.analysis_feature || "") !== "nrc_flag")
          section("NRC Highlights", summary.nrcHighlights || [], "No NRC-specific complaint evidence is available under this selected category filter.");
      }
      if (payload.show_premier_highlights !== false)
        section("Premier & Elite Highlights", summary.premierHighlights || [], "No Premier or Premier Elite complaint evidence is available under this selected category filter.");
      const cases = summary.regulatoryCaseLines || [];
      const measures = Object.entries(summary.businessResolutionGroups || {});
      const fixed = groups.flat();
      if (!fixed.length && !cases.length && !measures.length) return;
      const narrative = (caseCount, count) => {
        const rows = fixed.slice();
        if (caseCount) {
          rows.push({kind: "section", text: "Regulatory Upheld Case:"},
            ...cases.slice(0, caseCount).map(text => ({kind: "bullet", text})));
          summary.regulatoryCaseNote = caseCount < payload.regulatoryUpheldCaseCount
            ? `Showing ${caseCount} of ${payload.regulatoryUpheldCaseCount} cases.` : "";
          if (summary.regulatoryCaseNote) rows.push({kind: "note", text: summary.regulatoryCaseNote});
        }
        if (measures.length) {
          rows.push({kind: "section", text: summary.businessResolutionTitle});
          for (const [status, items] of measures) {
            const kept = items.filter(item => item.rank < count);
            if (kept.length) rows.push({kind: "item", text: status},
              ...kept.map(item => ({kind: "bullet", label: item.label, text: item.text})));
          }
          const total = summary.businessResolutionCount;
          summary.businessResolutionNote = count < total ? `Showing ${count} of ${total} measures.` : "";
          if (summary.businessResolutionNote) rows.push({kind: "note", text: summary.businessResolutionNote});
        }
        return rows;
      };
      // The left table ends at 5.72 inches; retain a gap while using the
      // available right edge of the 13.333-inch slide.
      const box = {x: 5.95, y: 1.63, w: 7.2, h: 5.35};
      const heightReserve = 20; // points for PowerPoint/browser wrapping differences
      const bulletIndent = 9; // points; wrapped bullet lines align with the text
      const layouts = [
        {size: 9, line: 10.5, sectionGap: 4, topicGap: 1.5},
        {size: 8.5, line: 10, sectionGap: 3, topicGap: 1},
        {size: 8, line: 9.2, sectionGap: 2, topicGap: 0.5},
        {size: 8, line: 8.6, sectionGap: 1, topicGap: 0},
      ];
      const spaceBefore = (entry, index, layout) => index === 0 ? 0
        : entry.kind === "section" ? layout.sectionGap
        : entry.kind === "item" ? layout.topicGap : 0;
      // Measure real Arial wrapping in the browser, with a small width/height
      // reserve for differences in PowerPoint's font metrics. Never split text
      // into manual lines or shrink below 8 pt. Keep at least one whole item
      // in each enabled section when possible, then prioritize regulatory cases.
      const probe = document.createElement("div");
      probe.style.cssText = `position:fixed;left:-10000px;top:0;visibility:hidden;width:${box.w * 72 - 6}pt;padding:0;border:0;`;
      document.body.appendChild(probe);
      let selected = layouts.at(-1);
      let measuredHeight = 0;
      const fits = paragraphs => {
        for (const layout of layouts) {
          probe.replaceChildren();
          paragraphs.forEach((entry, index) => {
            const paragraph = document.createElement("div");
            paragraph.style.cssText = `font:${entry.kind === "bullet" ? "normal" : "bold"} ${layout.size}pt Arial;line-height:${layout.line}pt;margin:0;border:0;white-space:pre-wrap;overflow-wrap:break-word;padding:${spaceBefore(entry, index, layout)}pt 0 0 ${entry.kind === "bullet" ? bulletIndent : 0}pt;`;
            if (entry.label) {
              const label = document.createElement("b");
              label.textContent = entry.label;
              paragraph.appendChild(label);
            }
            paragraph.append(entry.text);
            probe.appendChild(paragraph);
          });
          measuredHeight = probe.getBoundingClientRect().height * 72 / 96;
          if (measuredHeight <= box.h * 72 - heightReserve) { selected = layout; return true; }
        }
        selected = layouts.at(-1);
        return false;
      };
      let entries;
      try {
        let caseCount = cases.length;
        let count = summary.businessResolutionVisible ?? measures.reduce((n, [, items]) => n + items.length, 0);
        const reserve = count && fits(narrative(Math.min(1, caseCount), 1)) ? 1 : 0;
        while (caseCount > 1 && !fits(narrative(caseCount, reserve))) caseCount--;
        do {
          entries = narrative(caseCount, count);
          if (fits(entries) || count === 0) break;
          count--;
        } while (true);
        summary.regulatoryCaseLines = cases.slice(0, caseCount);
        summary.businessResolutionVisible = count;
      } finally {
        probe.remove();
      }
      if (measuredHeight > box.h * 72 - heightReserve)
        console.warn(`PPTX narrative for ${payload.page_id || payload.pageTitle || "page"} is unusually dense; review its layout at 8 pt.`);
      if (!firstSlide) return;
      const runs = [];
      entries.forEach((entry, index) => {
        const options = {
          fontSize: selected.size, bold: entry.kind !== "bullet",
          color: entry.kind === "section" ? PPT_DEEP_RED : "111111",
          bullet: entry.kind === "bullet" ? {indent: bulletIndent} : false,
          lineSpacing: selected.line, paraSpaceBefore: spaceBefore(entry, index, selected),
          paraSpaceAfter: 0, breakLine: true,
        };
        if (entry.kind === "action") {
          const label = "Suggested resolution: ";
          runs.push({text: label, options: {...options, breakLine: false}});
          runs.push({text: entry.text.slice(label.length), options: {...options, bold: false}});
        } else runs.push({text: (entry.label || "") + entry.text, options});
      });
      firstSlide.addText(runs, {
        ...box, objectName: "Complaint analysis narrative",
        fontFace: "Arial", fontSize: selected.size, color: "111111",
        margin: 0, valign: "top", align: "left", wrap: true,
        lineSpacing: selected.line, paraSpaceAfter: 0,
      });
    }

    // Apply the same limits to HTML on load and to PPT export.
    // No raw evidence or full audit summaries are changed by this layout step.
    reportPages.forEach((page, index) => {
      if (!(page.summary.regulatoryCaseLines || []).length && !page.summary.businessResolutionCount) return;
      addAdaptiveNarrative(null, page.payload, page.summary);
      const panel = document.querySelectorAll("section.page")[index];
      const measures = panel?.querySelector(".business-resolutions");
      if (measures) {
        measures.querySelectorAll("li").forEach(li => {
          if (Number(li.dataset.rank) >= page.summary.businessResolutionVisible) li.remove();
        });
        measures.querySelectorAll(".text-block").forEach(group => {
          if (!group.querySelector("li")) group.remove();
        });
        measures.querySelector(".topic-resolution").textContent = page.summary.businessResolutionNote;
      }
      const container = panel?.querySelector(".regulatory-cases");
      if (!container) return;
      container.replaceChildren();
      const title = document.createElement("h3"); title.textContent = "Regulatory Upheld Case:";
      const block = document.createElement("div"); block.className = "text-block";
      const list = document.createElement("ul");
      page.summary.regulatoryCaseLines.forEach(text => {
        const li = document.createElement("li"); li.textContent = text; list.appendChild(li);
      });
      block.appendChild(list);
      if (page.summary.regulatoryCaseNote) {
        const note = document.createElement("p"); note.className = "topic-resolution";
        note.textContent = page.summary.regulatoryCaseNote; block.appendChild(note);
      }
      container.append(title, block);
    });

    async function downloadPptxFromHtml() {
      if (!PptxCtor) {
        alert("PPTX export library was not loaded. Please regenerate the HTML report.");
        return;
      }
      const pptx = new PptxCtor();
      pptx.layout = "LAYOUT_WIDE";
      pptx.author = "Complaint Report Generator";
      pptx.subject = "Complaint Analysis Report";
      pptx.title = "Complaint Analysis Report";

      reportPages.forEach((page, idx) => {
        const payload = page.payload;
        const summary = page.summary;
        const category = payload.pageTitle || payload.category_value || payload.product_channel || "Selected category";
        const slide = pptx.addSlide();
        slide.background = { color: "FFFFFF" };
        addText(slide, `Complaint Analysis: ${category}`, 0.55, 0.25, 10.5, 0.35, {fontSize: 18, bold: true, color: PPT_DEEP_RED});
        slide.addShape("rect", { x: 0.55, y: 0.85, w: 12.25, h: 0.65, fill: {color: "FFFFFF", transparency: 100}, line: {color: PPT_DEEP_RED, width: 0.8} });
        addText(slide, summary.headerText || summary.headline || "", 0.68, 0.92, 11.95, 0.52,
                {fontSize: 9.5, margin: 0, valign: "mid", fit: "shrink"});
        addBarChart(slide, payload);
        addJourneyTable(slide, payload);
        if (payload.pageNote) addText(slide, payload.pageNote, 0.6, 7.1, 12.1, 0.17,
                                      {fontSize: 6.5, color: "444444", margin: 0});

        addText(slide, `${idx + 1}    INTERNAL`, 5.9, 7.32, 1.3, 0.14, {fontSize: 7.5});
        addAdaptiveNarrative(slide, payload, summary);
      });
      await pptx.writeFile({ fileName: pptxFilename });
    }
    """.replace("__REPORT_PAGES_JSON__", report_pages_json).replace("__PPTX_FILENAME__", json.dumps(embedded_pptx_name))
    html = f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Complaint Analysis Pages</title>
  <style>
{style_css}
  </style>
</head>
<body>
  <div class="download-bar">
    <button class="download-btn" type="button" onclick="downloadPptxFromHtml()">Download as PPTX</button>
  </div>
  {''.join(page_html)}
  <script>
{client_pptx_js}
  </script>
</body>
</html>"""
    out_html.write_text(html, encoding="utf-8")


def validate_summary(summary: Dict[str, Any], payload: Dict[str, Any]) -> Dict[str, Any]:
    # Lightweight guardrails to catch narrative drift before publishing. This is
    # especially important when --use-gpt is enabled.
    issues = []
    headline_digits = summary.get("headline", "").replace(",", "")
    if str(payload["overall"]["current_volume"]) not in headline_digits:
        issues.append("Headline does not include current selected-category volume.")
    if payload.get("painPointRanking") == "journey_v1":
        for section, key in (("majorPainPoints", "rankedTopJourneyPainPointTargets"),
                             ("emergingIssues", "rankedTopEmergingJourneyIssueTargets"),
                             ("nrcHighlights", "rankedTopNrcJourneyHighlightTargets"),
                             ("premierHighlights", "rankedTopPremierJourneyHighlightTargets")):
            expected = [t["journey_grouping"] for t in payload.get(key, [])]
            items = summary.get(section, [])
            if [i.get("title") for i in items] != expected:
                issues.append(f"{section}: Journey titles/order differ from Python targets.")
            for item, target in zip(items, payload.get(key, [])):
                if item.get("pageScopeExclusionReason"):
                    continue
                expected_count = len(target.get("bulletTargets") or [])
                actual_count = len(item.get("bullets", []))
                # Explicitly screened-out pairs retain internal provenance but
                # intentionally have no visible bullet or placeholder.
                suppressed = item.get("suppressedBullets") or []
                source_pairs = {(p.get("l1_value"), p.get("l2_value")) for p in target.get("bulletTargets") or []}
                suppressed_pairs = [(p.get("l1_value"), p.get("l2_value")) for p in suppressed if isinstance(p, dict)]
                if (len(suppressed_pairs) != len(suppressed) or len(set(suppressed_pairs)) != len(suppressed_pairs)
                        or any(pair not in source_pairs for pair in suppressed_pairs)
                        or any(not p.get("reason") for p in suppressed)):
                    issues.append(f"{section}: invalid suppressed Journey-mismatch metadata.")
                actual_count += len(suppressed_pairs)
                valid_count = (actual_count == expected_count if section == "majorPainPoints"
                               else min(1, expected_count) <= actual_count <= expected_count)
                if not valid_count:
                    issues.append(
                        f"{section}: expected "
                        f"{'exactly ' + str(expected_count) if section == 'majorPainPoints' else str(min(1, expected_count)) + ' to ' + str(expected_count)} "
                        f"bullet(s) for {target.get('journey_grouping')}."
                    )
        return {"passed": not issues, "issues": issues}
    section_specs = [
        ("majorPainPoints", "rankedTopL1PainPointTargets"),
        ("nrcHighlights", "rankedTopNrcL1HighlightTargets"),
    ]
    for section_name, target_name in section_specs:
        expected_l1 = [str(item.get("l1_value") or "") for item in payload.get(target_name, [])]
        section_items = summary.get(section_name, [])
        actual_l1 = [str(item.get("l1_value") or "") for item in section_items]
        if expected_l1 and actual_l1 != expected_l1:
            issues.append(
                f"{section_name} L1 sequence does not match {target_name}: "
                f"expected {expected_l1}, received {actual_l1}."
            )
        if not expected_l1:
            for item in section_items:
                if item.get("metric") != "No VoC L1 Available":
                    issues.append(f"{section_name} item without ranked L1 must show 'No VoC L1 Available'.")
    return {"passed": not issues, "issues": issues}


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--mock", action="store_true")
    parser.add_argument("--from-file", help="CSV/JSON file containing calc_complaint_multidim_monthly_agg rows.")
    parser.add_argument("--from-bigquery", action="store_true", help="Read calc_complaint_multidim_monthly_agg directly from BigQuery.")
    parser.add_argument("--refresh-bigquery", action="store_true", help="Run the SQL file first to refresh the BigQuery aggregated table.")
    parser.add_argument("--bq-project", default=os.getenv("PROJECT") or DEFAULT_BQ_PROJECT)
    parser.add_argument("--bq-dataset", default=os.getenv("BQ_DATASET") or DEFAULT_BQ_DATASET)
    parser.add_argument("--bq-agg-table", default=os.getenv("BQ_AGG_TABLE") or DEFAULT_BQ_AGG_TABLE)
    parser.add_argument("--bq-sql-path", default=str(DEFAULT_BQ_SQL_PATH))
    parser.add_argument("--credentials-path", default=os.getenv("GOOGLE_APPLICATION_CREDENTIALS") or DEFAULT_BQ_CREDENTIALS)
    parser.add_argument("--https-proxy", default=os.getenv("HTTPS_PROXY") or DEFAULT_BQ_HTTPS_PROXY)
    parser.add_argument("--no-proxy", default=os.getenv("NO_PROXY") or DEFAULT_BQ_NO_PROXY)
    parser.add_argument("--use-gpt", action="store_true")
    parser.add_argument("--report-month", default="2026-04")
    parser.add_argument(
        "--analysis-feature",
        default="product_channel",
        help="Feature used to generate one page per category, e.g. product_channel or CUST_SEG.",
    )
    parser.add_argument("--categories", nargs="*", help="Optional category values for the selected analysis feature.")
    parser.add_argument("--products", nargs="*", help="Backward-compatible alias for --categories when analysis feature is product_channel.")
    args = parser.parse_args()

    OUT_DIR.mkdir(parents=True, exist_ok=True)

    # Input selection:
    # --from-bigquery gives the full automated workflow,
    # --from-file supports downloaded CSV/JSON and Copilot runs,
    # default mock mode keeps the demo runnable without corporate data access.
    if args.from_bigquery:
        rows = run_bigquery_sql_and_fetch_rows(
            project=args.bq_project,
            dataset=args.bq_dataset,
            agg_table=args.bq_agg_table,
            report_month=args.report_month,
            sql_path=Path(args.bq_sql_path),
            credentials_path=args.credentials_path,
            https_proxy=args.https_proxy,
            no_proxy=args.no_proxy,
            refresh_bigquery=args.refresh_bigquery,
        )
    elif args.from_file:
        rows = read_rows(Path(args.from_file))
    else:
        rows = mock_multidim_rows(args.report_month)

    analysis_feature = normalise_analysis_feature(args.analysis_feature)
    if args.products and analysis_feature != "product_channel":
        print("--products can only be used with --analysis-feature product_channel. Use --categories for other features.", file=sys.stderr)
        return 2
    categories = args.categories or args.products or sorted({
        normalise_category(r.get(analysis_feature))
        for r in rows
        if r.get("report_month") == args.report_month
    })
    rendered_pages = []
    payloads = []
    summaries = []
    validations = []
    for category_value in categories:
        # One loop iteration equals one output page, for example one product
        # channel page or one customer segment page.
        payload = rollup_category_payload(rows, analysis_feature, category_value, args.report_month)
        if payload["overall"]["current_volume"] == 0:
            continue
        summary = call_gpt(payload) if args.use_gpt else local_product_summary(payload)
        validation = validate_summary(summary, payload)
        payloads.append(payload)
        summaries.append({"analysis_feature": analysis_feature, "category_value": category_value, **summary})
        validations.append({"analysis_feature": analysis_feature, "category_value": category_value, **validation})
        rendered_pages.append((payload, summary))

    stem = output_stem(analysis_feature)
    html_path = OUT_DIR / f"{stem}_analysis_{args.report_month}.html"
    render_pages(rendered_pages, html_path)
    (OUT_DIR / f"{stem}_payloads_{args.report_month}.json").write_text(json.dumps(payloads, indent=2, ensure_ascii=False), encoding="utf-8")
    (OUT_DIR / f"{stem}_summaries_{args.report_month}.json").write_text(json.dumps(summaries, indent=2, ensure_ascii=False), encoding="utf-8")
    (OUT_DIR / f"{stem}_validation_{args.report_month}.json").write_text(json.dumps(validations, indent=2, ensure_ascii=False), encoding="utf-8")

    print(f"HTML report: {html_path}")
    print(f"Analysis feature: {analysis_feature}")
    print(f"Pages: {len(rendered_pages)}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
