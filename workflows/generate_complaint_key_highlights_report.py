"""Generate the monthly complaint key-highlights and trend report.

Python owns every metric and ranking. Productivity Suite is used only to turn
the exact Python-selected Journey evidence into concise management wording.
The same payload drives the standalone HTML and its one-slide PPTX export.
"""

from __future__ import annotations

import argparse
import csv
import json
import math
import os
import re
from datetime import date
from decimal import Decimal, ROUND_CEILING
from pathlib import Path
from typing import Any, Dict, List, Sequence, Tuple

import generate_complaint_cpk_summary_report as cpk
import generate_product_channel_analysis_pages_v2 as renderer
import generate_raw_complaint_productivity_suite_report_v2 as complaint_v2


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_OUT_DIR = BASE_DIR / "product_channel_output"
DEFAULT_ACTIVE_TABLE = "CR_complaint_active_cust_count_monthly_first_snapshot"
AGENT_PROMPT_PATH = BASE_DIR / "COMPLAINT_KEY_HIGHLIGHTS_AGENT_PROMPT.md"
RED = "#a81414"
DEEP_RED = "#870000"
NRC_RED = "#b51816"
NON_NRC_GREY = "#b9b9b6"
GRID = "#d2d2cf"
DEFAULT_HIGHLIGHT_SELECTION = {
    "min_current_volume": 30,
    "min_current_share_pct": 1,
    "min_mom_delta": 10,
}
HIGHLIGHT_RANKING_RULE = (
    "JOURNEY_GROUPING; previous volume > 0; current volume >= "
    "max(min_current_volume, ceil(RBW current distinct volume * min_current_share_pct / 100)); "
    "MoM delta >= min_mom_delta; then signed MoM rate descending, "
    "current distinct complaint volume descending for ties, stable journey key; up to 3 targets"
)


def highlight_selection_rules(value=None) -> Dict[str, Any]:
    if value is None:
        value = {}
    if not isinstance(value, dict):
        raise ValueError("highlight_selection must be an object.")
    if set(value) - set(DEFAULT_HIGHLIGHT_SELECTION):
        raise ValueError("Unknown highlight_selection option.")
    rules = {**DEFAULT_HIGHLIGHT_SELECTION, **value}
    for key in ("min_current_volume", "min_mom_delta"):
        if isinstance(rules[key], bool) or not isinstance(rules[key], int) or rules[key] < 1:
            raise ValueError(f"highlight_selection.{key} must be a positive integer.")
    share = rules["min_current_share_pct"]
    if isinstance(share, bool) or not isinstance(share, (int, float)) or not math.isfinite(share) or not 0 <= share <= 100:
        raise ValueError("highlight_selection.min_current_share_pct must be between 0 and 100.")
    return rules


def read_csv(path: Path) -> List[Dict[str, Any]]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        return [dict(row) for row in csv.DictReader(handle)]


def load_config(path: Path) -> Dict[str, Any]:
    data = json.loads(path.read_text(encoding="utf-8-sig"))
    if not isinstance(data, dict) or data.get("schema_version") != 1:
        raise ValueError("Config must be a JSON object with schema_version = 1.")
    report = data.get("report") or {}
    if not isinstance(report, dict):
        raise ValueError("report must be an object.")
    for key, default in (
        ("rbw_active_customer_column", "Active_Cust"),
        ("nrc_active_customer_column", "Active_Cust_NRC"),
    ):
        value = str(report.get(key) or default).strip()
        if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", value):
            raise ValueError(f"Unsafe {key}: {value!r}")
        report[key] = value
    report["upload_classification"] = str(report.get("upload_classification") or "INTERNAL").strip().upper()
    if report["upload_classification"] not in complaint_v2.PS_ALLOWED_UPLOAD_CLASSIFICATIONS:
        raise ValueError("upload_classification is not supported.")
    data["report"] = report
    report["highlight_selection"] = highlight_selection_rules(report.get("highlight_selection"))
    return data


def month_range(start: str, end: str) -> List[str]:
    values: List[str] = []
    current = start
    while current <= end:
        values.append(current)
        current = cpk.month_add(current, 1)
    return values


def complaint_key(row, index):
    value = complaint_v2.complaint_item_identity(row)
    return ("id", value) if value is not None else ("missing", "")


def distinct_volume(rows):
    ids = {value for row in rows if (value := complaint_v2.complaint_item_identity(row)) is not None}
    return len(ids)


def pct_change(current: float | None, comparison: float | None) -> float | None:
    return cpk.pct_change(current, comparison)


def fmt_pct(value: float | None) -> str:
    return cpk.fmt_pct(value)


def valid_taxonomy(value: Any) -> bool:
    return str(value or "").strip().casefold() not in {"", "unclassified", "none", "null", "n/a", "na"}


def journey_key(journey: str) -> str:
    return re.sub(r"\s+", " ", journey.strip()).casefold()


def build_highlight_candidates(
    rows: Sequence[Dict[str, Any]], report_month: str,
) -> List[Dict[str, Any]]:
    previous_month = cpk.month_add(report_month, -1)
    grouped: Dict[str, Dict[str, Any]] = {}
    for row in rows:
        if row.get("report_month") not in {report_month, previous_month}:
            continue
        journey = re.sub(r"\s+", " ", str(row.get("journey_grouping") or "")).strip()
        if not valid_taxonomy(journey):
            continue
        key = journey_key(journey)
        item = grouped.setdefault(key, {
            "target_key": key, "journey_grouping": journey,
            "current_rows": [], "previous_rows": [], "evidence_rows": [],
        })
        target_rows = item["current_rows"] if row.get("report_month") == report_month else item["previous_rows"]
        target_rows.append(row)
        if row.get("report_month") != report_month:
            continue
        nrc_group = "NRC" if row.get("nrc_flag") == "NRC" else "Non NRC"
        keyword = re.sub(r"\s+", " ", str(row.get("keyword_text") or "")).strip()[:4000]
        pairs: List[Tuple[str, str]] = []
        pairs_seen: set[Tuple[str, str]] = set()
        for pair in row.get("l1_l2_list") or []:
            l1 = re.sub(r"\s+", " ", str(pair.get("L1") or "")).strip()
            l2 = re.sub(r"\s+", " ", str(pair.get("L2") or "")).strip()
            pair_key = (l1.casefold(), l2.casefold())
            if pair_key in pairs_seen or (not valid_taxonomy(l1) and not valid_taxonomy(l2)):
                continue
            pairs_seen.add(pair_key)
            pairs.append((l1 if valid_taxonomy(l1) else "", l2 if valid_taxonomy(l2) else ""))
        if not pairs:
            pairs = [("", "")]
        for l1, l2 in pairs:
            evidence = {
                "nrc_group": nrc_group, "l1_value": l1, "l2_value": l2,
                "keyword_field_text": keyword,
            }
            if evidence not in item["evidence_rows"]:
                item["evidence_rows"].append(evidence)
    candidates: List[Dict[str, Any]] = []
    for item in grouped.values():
        current = distinct_volume(item.pop("current_rows"))
        previous = distinct_volume(item.pop("previous_rows"))
        if current <= 0:
            continue
        item.update({
            "volume": current,
            "previous_volume": previous,
            "mom_delta": current - previous,
            "mom_rate": pct_change(current, previous),
        })
        candidates.append(item)
    candidates.sort(key=lambda item: (
        item["mom_rate"] is None,
        -float(item["mom_rate"] or 0),
        -int(item["volume"]),
        item["target_key"],
    ))
    for rank, item in enumerate(candidates, start=1):
        item["rank"] = rank
    return candidates


def select_highlight_candidates(candidates, rbw_current_volume, rules=None):
    """Apply materiality gates before selecting/reranking up to three Journeys."""
    rules = highlight_selection_rules(rules)
    share_floor = int((Decimal(rbw_current_volume) * Decimal(str(rules["min_current_share_pct"]))
                       / Decimal(100)).to_integral_value(rounding=ROUND_CEILING))
    volume_floor = max(rules["min_current_volume"], share_floor)
    eligible, audited = [], []
    for candidate in candidates:
        reasons = []
        if candidate["previous_volume"] <= 0:
            reasons.append("Previous month volume is zero; MoM is undefined")
        if candidate["volume"] < volume_floor:
            reasons.append(f"Current volume below threshold ({volume_floor})")
        if candidate["mom_delta"] < rules["min_mom_delta"]:
            reasons.append(f"MoM delta below threshold ({rules['min_mom_delta']})")
        item = dict(candidate, original_rank=candidate["rank"], rank=None,
                    eligible=not reasons, exclusion_reasons=reasons)
        audited.append(item)
        if not reasons:
            eligible.append(item)
    eligible.sort(key=lambda item: (-float(item["mom_rate"]), -item["volume"], item["target_key"]))
    for rank, item in enumerate(eligible, start=1):
        item["rank"] = rank
    selected = eligible[:3]
    warnings = []
    if len(selected) < 3:
        warnings.append(f"Only {len(selected)} journeys meet the MoM highlight thresholds; thresholds were not relaxed.")
    return selected, {
        "rules": rules, "rbw_current_volume": rbw_current_volume,
        "rbw_count_method": "COUNT(DISTINCT COMPLAINT_ITEM_NUMBER) across all report-month rows before Journey exclusions",
        "share_volume_threshold": share_floor, "effective_min_current_volume": volume_floor,
        "eligible_count": len(eligible), "selected_count": len(selected),
        "warnings": warnings,
        "candidates": [{key: value for key, value in item.items() if key != "evidence_rows"} for item in audited],
    }


def write_evidence_csv(candidates: Sequence[Dict[str, Any]], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    columns = [
        "rank", "is_top_3", "target_key", "journey_grouping", "nrc_group", "l1_value", "l2_value",
        "complaint_volume", "previous_volume", "mom_delta", "mom_rate", "keyword_field_text",
    ]
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.DictWriter(handle, fieldnames=columns)
        writer.writeheader()
        for item in candidates:
            evidence_rows = item.get("evidence_rows") or [{
                "nrc_group": "", "l1_value": "", "l2_value": "", "keyword_field_text": "",
            }]
            for evidence in evidence_rows:
                writer.writerow({
                    "rank": item["rank"], "is_top_3": item["rank"] <= 3,
                    "target_key": item["target_key"], "journey_grouping": item["journey_grouping"],
                    "nrc_group": evidence["nrc_group"],
                    "l1_value": evidence["l1_value"], "l2_value": evidence["l2_value"],
                    "complaint_volume": item["volume"], "previous_volume": item["previous_volume"],
                    "mom_delta": item["mom_delta"], "mom_rate": item["mom_rate"],
                    "keyword_field_text": evidence["keyword_field_text"],
                })


def clean_highlight_response(result: Dict[str, Any], targets: Sequence[Dict[str, Any]]) -> Dict[str, Any]:
    target_map = {item["target_key"]: item for item in targets}
    raw_items = result.get("highlights")
    if not isinstance(raw_items, list):
        raise ValueError("Productivity response must contain a highlights list.")
    returned: Dict[str, Dict[str, str]] = {}
    for item in raw_items:
        if not isinstance(item, dict):
            continue
        key = str(item.get("target_key") or "").strip().casefold()
        if key not in target_map or key in returned:
            continue
        title = complaint_v2.clean_summary_text(item.get("title"))
        summary = complaint_v2.clean_summary_text(item.get("summary"))
        if title and summary:
            returned[key] = {"title": title, "summary": summary}
    expected = [item["target_key"] for item in targets]
    if list(returned) != expected or len(returned) != len(expected):
        raise ValueError(f"Productivity response target contract failed. Expected {expected}; received {list(returned)}")
    return {
        "highlights": [
            {**target_map[key], **returned[key]}
            for key in expected
        ],
        "data_caveats": complaint_v2.clean_string_list(result.get("data_caveats")),
    }


def fallback_highlights(targets: Sequence[Dict[str, Any]]) -> Dict[str, Any]:
    items = []
    for target in targets:
        title = target["journey_grouping"]
        summary = "Customer wording is available in the evidence package for Productivity Suite summarisation."
        items.append({**target, "title": title, "summary": summary})
    return {"highlights": items, "data_caveats": ["Productivity Suite wording was not supplied."] if targets else []}


def read_active_customer_rows_bigquery(
    *, project: str, dataset: str, table: str, requested_columns: Sequence[str],
    requested_months: Sequence[str], credentials: str | None, https_proxy: str | None,
    no_proxy: str | None,
) -> List[Dict[str, Any]]:
    bigquery = cpk.setup_bigquery(credentials, https_proxy, no_proxy)
    client = bigquery.Client(project=project)
    table_id = f"{project}.{dataset}.{table}"
    schema = cpk.schema_map(client, table_id)
    bank_col = cpk.choose_schema_field(schema, ["bank_first_recd_dt", "BANK_FIRST_RECD_DT"], "active-customer date")
    actual_columns: List[str] = []
    for requested in requested_columns:
        actual = schema.get(requested.casefold())
        if not actual:
            raise ValueError(f"Active-customer column not found: {requested}")
        if actual not in actual_columns:
            actual_columns.append(actual)
    requested_dates = [date(*map(int, month.split("-")), 1) for month in sorted(set(requested_months))]
    query = f"""
    SELECT `{bank_col}`, {', '.join(f'`{column}`' for column in actual_columns)}
    FROM `{table_id}`
    WHERE DATE(`{bank_col}`) IN UNNEST(@requested_dates)
    """
    config = bigquery.QueryJobConfig(query_parameters=[
        bigquery.ArrayQueryParameter("requested_dates", "DATE", requested_dates)
    ])
    print(f"Reading active-customer table: {table_id}")
    return [dict(row) for row in client.query(query, job_config=config).result()]


def split_volume(rows: Sequence[Dict[str, Any]], month: str) -> Tuple[int, int]:
    month_rows = [row for row in rows if row.get("report_month") == month]
    nrc = distinct_volume([row for row in month_rows if row.get("nrc_flag") == "NRC"])
    non_nrc = distinct_volume([row for row in month_rows if row.get("nrc_flag") != "NRC"])
    return non_nrc, nrc


def average_split(rows: Sequence[Dict[str, Any]], months: Sequence[str]) -> Tuple[float, float]:
    values = [split_volume(rows, month) for month in months]
    divisor = len(months) or 1
    return sum(value[0] for value in values) / divisor, sum(value[1] for value in values) / divisor


def ytd_cpk_for_month(
    rows: Sequence[Dict[str, Any]], active_rows: Sequence[Dict[str, Any]], month: str,
    active_column: str, *, nrc_only: bool,
) -> Dict[str, Any]:
    year, elapsed = map(int, month.split("-"))
    months = [f"{year}-{number:02d}" for number in range(1, elapsed + 1)]
    scoped = [row for row in rows if not nrc_only or row.get("nrc_flag") == "NRC"]
    monthly: List[Dict[str, Any]] = []
    missing_months: List[str] = []
    for period_month in months:
        complaints = distinct_volume([
            row for row in scoped if row.get("report_month") == period_month
        ])
        base, base_date, fallback = cpk.select_active_base_for_month(
            active_rows, active_column, period_month
        )
        monthly_cpk = complaints / base * 1000 if base not in (None, 0) else None
        if monthly_cpk is None:
            missing_months.append(period_month)
        monthly.append({
            "month": period_month, "complaints": complaints,
            "active_customer_base": base, "active_customer_base_date": base_date,
            "fallback_used": fallback, "monthly_cpk": monthly_cpk,
        })
    valid_values = [float(item["monthly_cpk"]) for item in monthly if item["monthly_cpk"] is not None]
    value = sum(valid_values) / len(valid_values) if valid_values else None
    total = distinct_volume([row for row in scoped if row.get("report_month") in months])
    report_month_detail = monthly[-1] if monthly else {}
    return {
        "value": value, "ytd_total_complaints": total, "elapsed_months": elapsed,
        "active_customer_column": active_column,
        "active_customer_base": report_month_detail.get("active_customer_base"),
        "active_customer_base_date": report_month_detail.get("active_customer_base_date"),
        "fallback_used": report_month_detail.get("fallback_used", False),
        "monthly_cpk": monthly, "missing_active_base_months": missing_months,
        "included_month_count": len(valid_values),
    }


def build_metrics(
    rows: List[Dict[str, Any]], active_rows: List[Dict[str, Any]], report_month: str,
    rbw_column: str, nrc_column: str,
) -> Dict[str, Any]:
    year, elapsed = map(int, report_month.split("-"))
    trend_months = [cpk.month_add(report_month, offset) for offset in range(-5, 1)]
    prior_months = [f"{year - 1}-{number:02d}" for number in range(1, 13)]
    ytd_months = [f"{year}-{number:02d}" for number in range(1, elapsed + 1)]
    prior_non_nrc, prior_nrc = average_split(rows, prior_months)
    ytd_non_nrc, ytd_nrc = average_split(rows, ytd_months)
    # Complaint averages are rendered as whole numbers.  Use those displayed
    # values, rather than hidden fractions, for the corresponding YoY rates.
    prior_non_nrc = cpk.round_half_up(prior_non_nrc) or 0.0
    prior_nrc = cpk.round_half_up(prior_nrc) or 0.0
    ytd_non_nrc = cpk.round_half_up(ytd_non_nrc) or 0.0
    ytd_nrc = cpk.round_half_up(ytd_nrc) or 0.0
    periods = [
        {"period_id": "prior_year_avg", "label": f"FY{str(year - 1)[2:]} avg", "non_nrc": prior_non_nrc, "nrc": prior_nrc},
        {"period_id": "ytd_avg", "label": f"YTD{str(year)[2:]} avg", "non_nrc": ytd_non_nrc, "nrc": ytd_nrc},
    ]
    for month in trend_months:
        non_nrc, nrc = split_volume(rows, month)
        periods.append({"period_id": month, "label": cpk.month_label(month), "non_nrc": non_nrc, "nrc": nrc})
    for period in periods:
        period["total"] = period["non_nrc"] + period["nrc"]

    current_non, current_nrc = split_volume(rows, report_month)
    previous_non, previous_nrc = split_volume(rows, cpk.month_add(report_month, -1))
    current_total, previous_total = current_non + current_nrc, previous_non + previous_nrc
    overview = {
        "rbw": {
            "current_volume": current_total,
            "mom_pct": pct_change(current_total, previous_total),
            "yoy_pct": pct_change(ytd_non_nrc + ytd_nrc, prior_non_nrc + prior_nrc),
        },
        "nrc": {
            "current_volume": current_nrc,
            "mom_pct": pct_change(current_nrc, previous_nrc),
            "yoy_pct": pct_change(ytd_nrc, prior_nrc),
        },
    }
    cpk_periods: List[Dict[str, Any]] = []
    cpk_months = [f"{year - 1}-12", report_month] + trend_months
    for index, month in enumerate(cpk_months):
        period_id = "prior_year_avg" if index == 0 else "ytd_avg" if index == 1 else month
        label = periods[index]["label"] if index < 2 else cpk.month_label(month)
        rbw_detail = ytd_cpk_for_month(rows, active_rows, month, rbw_column, nrc_only=False)
        nrc_detail = ytd_cpk_for_month(rows, active_rows, month, nrc_column, nrc_only=True)
        # The Key Highlights CpK table displays two decimals, so its YoY is
        # calculated from those same final two-decimal values.
        rbw_detail["value"] = cpk.round_half_up(rbw_detail.get("value"), 2)
        nrc_detail["value"] = cpk.round_half_up(nrc_detail.get("value"), 2)
        cpk_periods.append({
            "period_id": period_id, "label": label,
            "rbw": rbw_detail,
            "nrc": nrc_detail,
        })
    cpk_warnings: List[str] = []
    for key, label in (("rbw", "RBW"), ("nrc", "NRC")):
        missing = sorted({
            missing_month
            for period in cpk_periods
            for missing_month in period[key].get("missing_active_base_months", [])
        })
        if missing:
            cpk_warnings.append(
                f"{label}: excluded Monthly CpK month(s) because the active customer base "
                f"is missing/invalid: {', '.join(missing)}"
            )
    return {
        "trend_months": trend_months, "periods": periods, "overview": overview,
        "cpk_periods": cpk_periods, "warnings": cpk_warnings,
        "cpk_yoy_pct": {
            "rbw": pct_change(cpk_periods[1]["rbw"]["value"], cpk_periods[0]["rbw"]["value"]),
            "nrc": pct_change(cpk_periods[1]["nrc"]["value"], cpk_periods[0]["nrc"]["value"]),
        },
    }


def metric_text(item: Dict[str, Any], month: str) -> str:
    delta = int(item["mom_delta"])
    delta_text = f"{delta:+d}"
    rate = item.get("mom_rate")
    rate_text = "N/A" if rate is None else fmt_pct(rate)
    return f"{cpk.month_label(month)}: {int(item['volume']):,}, {delta_text}/{rate_text} vs prior month"


def build_svg(periods: Sequence[Dict[str, Any]]) -> str:
    width, height = 1080, 285
    left, top, bottom = 42, 25, 42
    plot_h = height - top - bottom
    max_value = max((float(item["total"]) for item in periods), default=1) or 1
    gap = 24
    bar_w = (width - left - 20 - gap * (len(periods) - 1)) / len(periods)
    elements = [f'<svg viewBox="0 0 {width} {height}" role="img" aria-label="Complaint volume stacked by NRC status">']
    elements.append(f'<line x1="{left}" y1="{top + plot_h}" x2="{width - 10}" y2="{top + plot_h}" stroke="#555"/>')
    total_points: List[str] = []
    for index, item in enumerate(periods):
        x = left + index * (bar_w + gap)
        non_h = float(item["non_nrc"]) / max_value * plot_h
        nrc_h = float(item["nrc"]) / max_value * plot_h
        y_nrc = top + plot_h - nrc_h
        y_non = y_nrc - non_h
        center_x = x + bar_w / 2
        total_points.append(f"{center_x:.1f},{y_non:.1f}")
        # Required colour contract: NRC is the red bottom segment; Non-NRC is the grey top segment.
        elements.append(f'<rect x="{x:.1f}" y="{y_nrc:.1f}" width="{bar_w:.1f}" height="{nrc_h:.1f}" fill="{NRC_RED}"/>')
        elements.append(f'<rect x="{x:.1f}" y="{y_non:.1f}" width="{bar_w:.1f}" height="{non_h:.1f}" fill="{NON_NRC_GREY}"/>')
        if item["non_nrc"]:
            elements.append(f'<text x="{center_x:.1f}" y="{y_non + non_h/2 + 5:.1f}" text-anchor="middle" font-size="12" fill="#fff" font-weight="700">{int(round(item["non_nrc"])):,}</text>')
        if item["nrc"]:
            elements.append(f'<text x="{center_x:.1f}" y="{y_nrc + nrc_h/2 + 5:.1f}" text-anchor="middle" font-size="12" fill="#fff" font-weight="700">{int(round(item["nrc"])):,}</text>')
        elements.append(f'<text x="{center_x:.1f}" y="{height - 15}" text-anchor="middle" font-size="13">{renderer.html_escape(item["label"])}</text>')
        if index == 1:
            sep_x = x + bar_w + gap / 2
            elements.append(f'<line x1="{sep_x:.1f}" y1="{top}" x2="{sep_x:.1f}" y2="{top + plot_h}" stroke="#333" stroke-width="2" stroke-dasharray="7 6"/>')
    if len(total_points) > 1:
        elements.append(
            f'<polyline points="{" ".join(total_points)}" fill="none" stroke="{NRC_RED}" '
            'stroke-width="3" stroke-dasharray="11 8" stroke-linecap="round" stroke-linejoin="round"/>'
        )
    for index, item in enumerate(periods):
        x = left + index * (bar_w + gap)
        center_x = x + bar_w / 2
        total_y = top + plot_h - float(item["total"]) / max_value * plot_h
        elements.append(f'<text x="{center_x:.1f}" y="{max(15, total_y - 7):.1f}" text-anchor="middle" font-size="15" font-weight="700">{int(round(item["total"])):,}</text>')
    elements.append("</svg>")
    return "".join(elements)


def pptx_trend_chart_script() -> str:
    """Native editable stacked columns and total line, driven by HTML's periods."""
    return """
function addComplaintTrendChart(pptx, slide, periods, chartY = 3.10) {
  const labels = periods.map(p => p.label);
  const totals = periods.map(p => p.total);
  const bounds = {x:2.08, y:chartY, w:10.55, h:2.52};
  const plot = {x:.02, y:.08, w:.96, h:.80};
  slide.addChart([
    {type:pptx.ChartType.bar, data:[
      {name:'NRC', labels, values:periods.map(p => p.nrc)},
      {name:'Non-NRC', labels, values:periods.map(p => p.non_nrc)}
    ], options:{
      barDir:'col', barGrouping:'stacked', barOverlapPct:100, barGapWidthPct:35,
      chartColors:['B51816','B9B9B6'], showValue:true,
      dataLabelPosition:'ctr', dataLabelColor:'FFFFFF', dataLabelFormatCode:'#,##0'
    }},
    {type:pptx.ChartType.line, data:[{name:'Total', labels, values:totals}], options:{
      chartColors:['B51816'], lineSize:1.8, lineDash:'dash', lineDataSymbol:'none',
      showValue:true, dataLabelPosition:'t', dataLabelColor:'202020',
      dataLabelFormatCode:'#,##0', secondaryValAxis:false, secondaryCatAxis:false
    }}
  ], {
    ...bounds, layout:plot, showLegend:false, showTitle:false,
    catAxisLabelFontFace:'Arial', catAxisLabelFontSize:8,
    dataLabelFormatCode:'#,##0', dataLabelFontFace:'Arial', dataLabelFontSize:8,
    showCatName:false, showSerName:false, showBorder:false,
    catAxisLineShow:true, catAxisLineColor:'555555', catAxisMajorTickMark:'none',
    valAxisHidden:true, valAxisLineShow:false, valAxisMajorTickMark:'none',
    valAxisMinVal:0, valAxisMaxVal:Math.max(1, ...totals)*1.12,
    valGridLine:{style:'none'}, catGridLine:{style:'none'}
  });
  // Separate the two average columns from the six monthly columns, as in HTML.
  if (periods.length > 2) {
    const x = bounds.x + bounds.w*(plot.x + plot.w*2/periods.length);
    slide.addShape(pptx.ShapeType.line, {
      x, y:bounds.y+bounds.h*plot.y, w:0, h:bounds.h*plot.h,
      line:{color:'333333', width:1, dashType:'dash'}
    });
  }
}
"""


def render_html(payload: Dict[str, Any], output: Path) -> None:
    highlights_html = []
    for item in payload["highlights"]:
        highlights_html.append(
            f'<li><strong>{renderer.html_escape(item["title"])}</strong> '
            f'<span class="metric">({renderer.html_escape(metric_text(item, payload["report_month"]))})</span> '
            f'{renderer.html_escape(item["summary"])}</li>'
        )
    if not highlights_html:
        highlights_html.append("<li>No journeys meet the MoM highlight thresholds this month.</li>")
    metrics = payload["metrics"]
    svg = build_svg(metrics["periods"])
    cpk_headers = "".join(f'<th>{renderer.html_escape(item["label"])}</th>' for item in metrics["cpk_periods"])
    cpk_rows = []
    for key, label in (("rbw", "RBW"), ("nrc", "NRC")):
        cells = []
        for index, item in enumerate(metrics["cpk_periods"]):
            value = item[key]["value"]
            text = "-" if value is None else f"{value:.2f}"
            if index == 1:
                text += f" (YoY {fmt_pct(metrics['cpk_yoy_pct'][key])})"
            cells.append(f"<td>{renderer.html_escape(text)}</td>")
        cpk_rows.append(f'<tr><th>{label}</th>{"".join(cells)}</tr>')
    payload_json = json.dumps(payload, ensure_ascii=False).replace("</", "<\\/")
    pptx_js = renderer.read_js_dependency(
        "PptxGenJS", "PPTXGEN_MIN_JS_PATH",
        renderer.PPTXGEN_MIN_JS_CANDIDATES + renderer.node_path_candidates("pptxgenjs", "dist/pptxgen.min.js"),
    )
    jszip_js = renderer.read_js_dependency(
        "JSZip", "JSZIP_MIN_JS_PATH",
        renderer.JSZIP_MIN_JS_CANDIDATES + renderer.node_path_candidates("jszip", "dist/jszip.min.js"),
    )
    download_name = f"{payload['output_stem']}_{payload['report_month']}.pptx"
    page = f"""<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{renderer.html_escape(payload['title'])}</title><style>
*{{box-sizing:border-box}}body{{margin:0;background:#e9e9e9;font-family:Arial,Helvetica,sans-serif;color:#161616}}.toolbar{{width:1600px;margin:auto;padding:10px 0;text-align:right}}button{{border:0;border-radius:4px;background:{DEEP_RED};color:#fff;font-weight:700;padding:9px 15px;cursor:pointer}}
.page{{width:1600px;height:900px;margin:0 auto 22px;background:#fff;padding:24px 54px 18px;box-shadow:0 6px 20px #0002;overflow:hidden}}h1{{font-size:30px;color:{DEEP_RED};margin:0 0 8px}}.band{{height:31px;background:{RED};color:#fff;text-align:center;font-size:21px;font-weight:700;line-height:31px}}
.highlights{{height:318px;border:1px solid #888;padding:10px 24px 6px}}ol{{margin:0;padding-left:30px}}li{{font-size:18px;line-height:1.25;margin:0 0 15px;padding-left:5px}}li strong{{font-size:19px}}.metric{{font-weight:700}}.trend-area{{height:430px;border:1px solid #888;padding:8px 14px 6px;margin-bottom:9px}}.trend-grid{{display:grid;grid-template-columns:190px 1fr;gap:12px;align-items:start}}.kpi-title{{font-size:20px;font-weight:700;margin-bottom:9px}}.kpi-block{{margin:0 0 18px}}.kpi-label{{width:150px;height:39px;display:flex;align-items:center;justify-content:center;color:#fff;font-size:18px;font-weight:700}}.kpi-label.rbw{{background:linear-gradient(90deg,{NRC_RED} 0 52%,{NON_NRC_GREY} 52% 100%)}}.kpi-label.nrc{{background:{NRC_RED}}}.kpi-stats{{padding:5px 0 0 12px;font-size:17px;line-height:1.55}}.chart svg{{display:block;width:100%;height:285px}}table{{width:100%;border-collapse:collapse;font-size:12px;table-layout:fixed}}th,td{{border:1px solid #777;padding:4px 3px;text-align:center}}thead th{{background:#f2f2ef}}tbody th{{background:{RED};color:#fff;width:58px}}footer{{text-align:center;font-size:12px;font-weight:700;margin-top:5px}}@media(max-width:1600px){{.toolbar,.page{{width:100%}}}}@media print{{body{{background:#fff}}.toolbar{{display:none}}.page{{box-shadow:none;margin:0}}}}
</style></head><body><div class="toolbar"><button id="pptx-download">Download as PPTX</button></div><section class="page"><h1>{renderer.html_escape(payload['title'])}</h1><div class="band">Complaint Trend</div><div class="trend-area"><div class="trend-grid"><aside><div class="kpi-title">Complaint per month</div><div class="kpi-block"><div class="kpi-label rbw">RBW</div><div class="kpi-stats">MoM: {fmt_pct(metrics['overview']['rbw']['mom_pct'])}<br>YoY: {fmt_pct(metrics['overview']['rbw']['yoy_pct'])}</div></div><div class="kpi-block"><div class="kpi-label nrc">NRC</div><div class="kpi-stats">MoM: {fmt_pct(metrics['overview']['nrc']['mom_pct'])}<br>YoY: {fmt_pct(metrics['overview']['nrc']['yoy_pct'])}</div></div></aside><div class="chart">{svg}<table aria-label="YTD complaints per thousand customers"><thead><tr><th>YTD CpK</th>{cpk_headers}</tr></thead><tbody>{''.join(cpk_rows)}</tbody></table></div></div></div><div class="band">MoM Key Highlights</div><div class="highlights"><ol>{''.join(highlights_html)}</ol></div><footer>INTERNAL</footer></section>
<script>{jszip_js}</script><script>{pptx_js}</script><script>
{pptx_trend_chart_script()}
const payload={payload_json};const PptxCtor=window.pptxgenjs||window.pptxgen||window.PptxGenJS;const roundPct=v=>v<0?-Math.round(-v):Math.round(v);const fmtPct=v=>{{if(v==null)return 'N/A';const n=roundPct(Number(v));return `${{n>0?'+':''}}${{n}}%`;}};const metricText=i=>`${{payload.report_month_label}}: ${{Math.round(i.volume).toLocaleString('en-US')}}, ${{i.mom_delta>=0?'+':''}}${{i.mom_delta}}/${{fmtPct(i.mom_rate)}} vs prior month`;
function addTrendKpi(pptx,slide,key,label,y) {{
  // Match HTML's 150 x 39 px labels and fixed 52% red / 48% grey RBW split.
  const x=.53,w=1.25,h=.325,red='{NRC_RED.lstrip("#")}',grey='{NON_NRC_GREY.lstrip("#")}';
  const parts=key==='rbw'?[[0,w*.52,red],[w*.52,w*.48,grey]]:[[0,w,red]];
  parts.forEach(([offset,width,color],index)=>slide.addShape(pptx.ShapeType.rect,{{
    x:x+offset,y,w:width,h,fill:{{color}},line:{{color,transparency:100}},
    objectName:`${{label}} label background ${{index+1}}`
  }}));
  slide.addText(label,{{x,y,w,h,fontFace:'Arial',fontSize:10.8,bold:true,
    color:'FFFFFF',align:'center',valign:'mid',margin:0,objectName:`${{label}} label`}});
  const metrics=payload.metrics.overview[key];
  slide.addText(`MoM: ${{fmtPct(metrics.mom_pct)}}\nYoY: ${{fmtPct(metrics.yoy_pct)}}`,{{
    x:x+.10,y:y+h+5/120,w:1.40,h:.50,fontFace:'Arial',fontSize:10.2,
    color:'161616',lineSpacing:15.8,valign:'top',margin:0,objectName:`${{label}} MoM and YoY`
  }});
}}
document.getElementById('pptx-download').addEventListener('click',async()=>{{if(!PptxCtor){{alert('PPTX library unavailable');return}}const pptx=new PptxCtor();pptx.layout='LAYOUT_WIDE';pptx.author='Complaint MI workflow';const s=pptx.addSlide();s.background={{color:'FFFFFF'}};s.addText(payload.title,{{x:.42,y:.16,w:12.45,h:.32,fontFace:'Arial',fontSize:22,bold:true,color:'870000',margin:0}});const band=(y,t)=>{{s.addShape(pptx.ShapeType.rect,{{x:.42,y,w:12.45,h:.28,fill:{{color:'A81414'}},line:{{color:'A81414'}}}});s.addText(t,{{x:.45,y:y+.025,w:12.39,h:.22,fontFace:'Arial',fontSize:14,bold:true,color:'FFFFFF',align:'center',margin:0}})}};const trendY=.53,highlightsY=4.38;band(highlightsY,'MoM Key Highlights');let y=highlightsY+.35;payload.highlights.forEach((i,idx)=>{{s.addText(`${{idx+1}}.`,{{x:.70,y,w:.24,h:.22,fontFace:'Arial',fontSize:12,bold:true,margin:0}});s.addText([{{text:i.title,options:{{bold:true}}}},{{text:` (${{metricText(i)}}) `,options:{{bold:true}}}},{{text:i.summary,options:{{}}}}],{{x:.98,y:y-.01,w:11.72,h:.52,fontFace:'Arial',fontSize:11.5,color:'151515',margin:0,breakLine:false,valign:'top'}});y+=.61}});if(!payload.highlights.length)s.addText('No journeys meet the MoM highlight thresholds this month.',{{x:.98,y:highlightsY+.37,w:11.72,h:.5,fontFace:'Arial',fontSize:11.5,margin:0}});band(trendY,'Complaint Trend');s.addText('Complaint per month',{{x:.50,y:trendY+.36,w:1.55,h:.25,fontFace:'Arial',fontSize:13,bold:true,margin:0}});addTrendKpi(pptx,s,'rbw','RBW',trendY+.80);addTrendKpi(pptx,s,'nrc','NRC',trendY+1.73);addComplaintTrendChart(pptx,s,payload.metrics.periods,trendY+.35);const header=[{{text:'YTD CpK',options:{{fill:'A81414',color:'FFFFFF',bold:true}}}},...payload.metrics.cpk_periods.map(p=>({{text:p.label,options:{{fill:'F2F2EF',bold:true}}}}))];const rows=['rbw','nrc'].map(key=>[{{text:key==='rbw'?'RBW':'NRC',options:{{fill:'A81414',color:'FFFFFF',bold:true}}}},...payload.metrics.cpk_periods.map((p,idx)=>{{const v=p[key].value;let t=v==null?'-':Number(v).toFixed(2);if(idx===1)t+=` (YoY ${{fmtPct(payload.metrics.cpk_yoy_pct[key])}})`;return t}})]);s.addTable([header,...rows],{{x:2.08,y:trendY+2.97,w:10.55,h:.74,colW:[.8,...Array(payload.metrics.cpk_periods.length).fill(1.21875)],fontFace:'Arial',fontSize:7.5,margin:.025,align:'center',valign:'middle',border:{{color:'777777',pt:.5}},rowH:.23,autoFit:false}});s.addText('INTERNAL',{{x:5.75,y:7.18,w:1.8,h:.16,fontFace:'Arial',fontSize:8,bold:true,align:'center',margin:0}});await pptx.writeFile({{fileName:{json.dumps(download_name)}}})}});
</script></body></html>"""
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(page, encoding="utf-8")


def export_pptx(html_path: Path, pptx_path: Path, browser_channel: str) -> None:
    cpk.export_pptx_from_html(html_path, pptx_path, browser_channel)


def run_productivity_suite(package: Dict[str, Any], uploads: List[Path], args: argparse.Namespace) -> Dict[str, Any]:
    # Shared v2 client supports both input/listbox modal and legacy per-file classification.
    prompt = (
        "Analyse the attached complaint key-highlights package and evidence CSV. Return strict JSON only. "
        "Preserve every exact target_key and target order. Python owns all metrics and ranking. "
        "For each exact journey_grouping, use all matching keyword_field_text and cross-reference its L1/L2 values to write the title and summary."
    )
    client = complaint_v2.ProductivitySuitePlaywrightClient(
        url=args.productivity_url, browser_channel=args.browser_channel,
        user_data_dir=args.playwright_user_data_dir, file_input_selector=args.file_input_selector,
        upload_button_selector=args.upload_button_selector, chat_input_selector=args.chat_input_selector,
        send_selector=args.send_selector, response_selector=args.response_selector,
        wait_after_open=args.wait_after_open, response_timeout=args.response_timeout,
        keep_browser_open=args.keep_browser_open, upload_classification=args.upload_classification,
        classification_timeout=args.classification_timeout, upload_max_attempts=args.upload_max_attempts,
        upload_retry_delay=args.upload_retry_delay, diagnostic_dir=args.out_dir,
    )
    client.broker = getattr(args, "manager", None)
    response = client.ask(prompt, uploads)
    Path(args.out_dir, f"complaint_key_highlights_productivity_response_raw_{args.report_month}.txt").write_text(
        response or "", encoding="utf-8"
    )
    return complaint_v2.extract_json_object(response)


def main(argv=None, manager=None) -> int:
    parser = argparse.ArgumentParser(description="Generate complaint key highlights and trend report.")
    parser.add_argument("--config", required=True)
    parser.add_argument("--raw-file")
    parser.add_argument("--active-customer-file")
    parser.add_argument("--from-bigquery", action="store_true")
    parser.add_argument("--report-month", help="YYYY-MM; defaults to config or latest complaint month.")
    parser.add_argument("--image-mth-dt", help="Complaint raw-data snapshot; defaults to config/latest.")
    parser.add_argument("--data-dic", default=str(BASE_DIR / "DATA_DIC.csv"))
    parser.add_argument("--bq-project", default=os.environ.get("PROJECT", complaint_v2.DEFAULT_BQ_PROJECT))
    parser.add_argument("--bq-dataset", default=os.environ.get("BQ_DATASET", complaint_v2.DEFAULT_BQ_DATASET))
    parser.add_argument("--bq-raw-table", default=os.environ.get("BQ_RAW_TABLE", complaint_v2.DEFAULT_BQ_RAW_TABLE))
    parser.add_argument("--bq-active-customer-table", default=os.environ.get("BQ_ACTIVE_CUSTOMER_TABLE", DEFAULT_ACTIVE_TABLE))
    parser.add_argument("--bq-credentials", default=os.environ.get("GOOGLE_APPLICATION_CREDENTIALS", complaint_v2.DEFAULT_BQ_CREDENTIALS))
    parser.add_argument("--https-proxy", default=os.environ.get("HTTPS_PROXY", complaint_v2.DEFAULT_HTTPS_PROXY))
    parser.add_argument("--no-proxy", default=os.environ.get("NO_PROXY", complaint_v2.DEFAULT_NO_PROXY))
    parser.add_argument("--use-productivity-suite", action="store_true")
    parser.add_argument("--summary-json")
    parser.add_argument("--productivity-url", default="https://ai.global.hsbc/")
    parser.add_argument("--browser-channel", choices=["chrome", "msedge", "chromium"], default="chrome")
    parser.add_argument("--playwright-user-data-dir")
    parser.add_argument("--keep-browser-open", action="store_true")
    parser.add_argument("--file-input-selector")
    parser.add_argument("--upload-button-selector")
    parser.add_argument("--chat-input-selector")
    parser.add_argument("--send-selector")
    parser.add_argument("--response-selector")
    parser.add_argument("--wait-after-open", type=int, default=45)
    parser.add_argument("--response-timeout", type=int, default=240)
    parser.add_argument("--productivity-response-max-attempts", type=int, default=2)
    parser.add_argument("--upload-classification", choices=complaint_v2.PS_ALLOWED_UPLOAD_CLASSIFICATIONS)
    parser.add_argument("--classification-timeout", type=int, default=90)
    parser.add_argument("--upload-max-attempts", type=int, default=3)
    parser.add_argument("--upload-retry-delay", type=int, default=3)
    parser.add_argument("--out-dir", default=str(DEFAULT_OUT_DIR))
    parser.add_argument("--export-pptx", action="store_true")
    args = parser.parse_args(argv)
    args.manager = manager

    config = load_config(Path(args.config))
    report_cfg = config["report"]
    requested_month = args.report_month or cpk.parse_month(report_cfg.get("report_month"))
    requested_image = args.image_mth_dt or report_cfg.get("image_mth_dt")
    if args.from_bigquery:
        raw_source, report_month, image_month = (manager.complaints if manager else cpk.read_bigquery_complaints)(
            project=args.bq_project, dataset=args.bq_dataset, table=args.bq_raw_table,
            report_month=requested_month, image_mth_dt=requested_image,
            credentials=args.bq_credentials, https_proxy=args.https_proxy, no_proxy=args.no_proxy,
        )
    elif args.raw_file:
        raw_source = read_csv(Path(args.raw_file))
        image_month = requested_image or cpk.source_image_month(raw_source)
        if image_month and cpk.source_image_month(raw_source):
            selected = cpk.parse_month(image_month)
            raw_source = [row for row in raw_source if cpk.parse_month(complaint_v2.first_present(row, ["IMAGE_MTH_DT", "IMAGE_MTH"])) == selected]
        probe = complaint_v2.normalise_raw_rows(raw_source)
        report_month = requested_month or max((row["report_month"] for row in probe), default="")
        image_month = image_month or report_month
    else:
        raise ValueError("Use --from-bigquery or provide --raw-file.")
    if not report_month:
        raise ValueError("No report month could be resolved.")
    args.report_month = report_month
    normalised = complaint_v2.normalise_raw_rows(raw_source)
    rbw_column = report_cfg["rbw_active_customer_column"]
    nrc_column = report_cfg["nrc_active_customer_column"]
    trend_months = [cpk.month_add(report_month, offset) for offset in range(-5, 1)]
    year = int(report_month[:4])
    prior_year_months = [f"{year - 1}-{number:02d}" for number in range(1, 13)]
    current_ytd_months = [f"{year}-{number:02d}" for number in range(1, int(report_month[5:7]) + 1)]
    active_months = sorted(set(trend_months + prior_year_months + current_ytd_months))
    if args.from_bigquery:
        active_rows = read_active_customer_rows_bigquery(
            project=args.bq_project, dataset=args.bq_dataset, table=args.bq_active_customer_table,
            requested_columns=[rbw_column, nrc_column], requested_months=active_months,
            credentials=args.bq_credentials, https_proxy=args.https_proxy, no_proxy=args.no_proxy,
        )
    elif args.active_customer_file:
        active_rows = read_csv(Path(args.active_customer_file))
    else:
        raise ValueError("With --raw-file, also provide --active-customer-file.")

    candidates = build_highlight_candidates(normalised, report_month)
    rbw_current_volume = distinct_volume([row for row in normalised if row["report_month"] == report_month])
    ranked_candidates, selection_audit = select_highlight_candidates(
        candidates, rbw_current_volume, report_cfg["highlight_selection"]
    )
    targets = [
        {key: value for key, value in item.items() if key != "evidence_rows"}
        for item in ranked_candidates
    ]
    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = str(report_cfg.get("output_stem") or "complaint_key_highlights").strip()
    evidence_path = out_dir / f"{stem}_keyword_evidence_{report_month}.csv"
    package_json_path = out_dir / f"{stem}_productivity_prompt_package_{report_month}.json"
    package_docx_path = out_dir / f"{stem}_productivity_prompt_package_{report_month}.docx"
    # Upload every current-month keyword/L1/L2 evidence row for the selected
    # journeys in CSV, without duplicating the record-level evidence in DOCX/JSON.
    write_evidence_csv(ranked_candidates, evidence_path)
    package = {
        "schema_version": 1, "report_month": report_month,
        "nrc_definition": {"field": complaint_v2.NRC_SOURCE_FIELD, "operator": "eq", "value": complaint_v2.NRC_SOURCE_VALUES[0]},
        "agent_instructions": AGENT_PROMPT_PATH.read_text(encoding="utf-8"),
        "ranking_rule": HIGHLIGHT_RANKING_RULE,
        "highlight_selection": {key: value for key, value in selection_audit.items() if key != "candidates"},
        "ranked_top_targets": targets,
        "strict_output_schema": {"highlights": [{"target_key": "", "title": "", "summary": ""}], "data_caveats": []},
    }
    package_json_path.write_text(json.dumps(package, ensure_ascii=False, indent=2), encoding="utf-8")
    complaint_v2.write_prompt_package_docx(package, package_docx_path)

    if manager:
        args.summary_json = manager.wording_input(args.summary_json, package, evidence_path, targets)
    if args.summary_json:
        wording_result = complaint_v2.extract_json_object(Path(args.summary_json).read_text(encoding="utf-8-sig"))
        wording = clean_highlight_response(wording_result, targets)
    elif args.use_productivity_suite and targets:
        args.upload_classification = (
            args.upload_classification
            or os.environ.get("PS_UPLOAD_CLASSIFICATION", "").strip().upper()
            or report_cfg["upload_classification"]
        )
        uploads = [package_docx_path, evidence_path]
        data_dic = Path(args.data_dic) if args.data_dic else None
        if data_dic and data_dic.exists():
            uploads.append(data_dic)
        wording = None
        last_response_error: Exception | None = None
        for attempt in range(1, max(1, args.productivity_response_max_attempts) + 1):
            try:
                wording_result = run_productivity_suite(package, uploads, args)
                wording = clean_highlight_response(wording_result, targets)
                if manager:
                    manager.wording_done(wording_result)
                break
            except Exception as exc:
                last_response_error = exc
                print(
                    f"WARNING: Productivity response attempt {attempt}/"
                    f"{max(1, args.productivity_response_max_attempts)} failed validation: {exc}"
                )
        if wording is None:
            raise RuntimeError(
                f"Productivity Suite did not return the exact ranked-target contract: {last_response_error}"
            )
    else:
        wording = fallback_highlights(targets)
    metrics = build_metrics(normalised, active_rows, report_month, rbw_column, nrc_column)
    metrics["warnings"].extend(selection_audit["warnings"])
    for warning in metrics.get("warnings", []):
        print(f"WARNING: {warning}")
    payload = {
        "schema_version": 1,
        "title": str(report_cfg.get("title") or "Section 1 – Key Highlights of Customer Complaints"),
        "output_stem": stem, "report_month": report_month,
        "report_month_label": cpk.month_label(report_month),
        "complaint_image_month": cpk.parse_month(image_month) or str(image_month),
        "highlights": wording["highlights"], "data_caveats": wording["data_caveats"],
        "all_highlight_candidates": selection_audit["candidates"],
        "highlight_selection": {key: value for key, value in selection_audit.items() if key != "candidates"},
        "metrics": metrics,
        "formulae": {
            "highlight_ranking": HIGHLIGHT_RANKING_RULE,
            "prior_year_average": "sum of 12 prior-calendar-year monthly volumes / 12, rounded to a whole number before Complaint YoY",
            "ytd_average": "sum of current-year monthly volumes through report month / elapsed months, rounded to a whole number before Complaint YoY",
            "monthly_cpk": "monthly distinct complaints / same-month active customer base × 1000",
            "ytd_cpk": "arithmetic average of valid monthly CpK from January through the period month; months missing active base are excluded",
            "prior_year_cpk": "arithmetic average of valid prior-calendar-year monthly CpK values; months missing active base are excluded",
            "cpk_yoy": "current YTD average monthly CpK rounded to 2 decimals / prior-year average monthly CpK rounded to 2 decimals - 1",
        },
    }
    html_path = out_dir / f"{stem}_{report_month}.html"
    metrics_path = out_dir / f"{stem}_metrics_{report_month}.json"
    complaint_v2.render_locked(render_html, payload, html_path)
    metrics_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    pptx_path = out_dir / f"{stem}_{report_month}.pptx"
    if args.export_pptx:
        export_pptx(html_path, pptx_path, args.browser_channel)
    print(f"HTML report: {html_path}")
    if args.export_pptx:
        print(f"PPTX report: {pptx_path}")
    print(f"Metrics audit: {metrics_path}")
    print(f"Prompt package: {package_docx_path}")
    print(f"Keyword evidence: {evidence_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
