"""
Generate complaint management report HTML from BigQuery calculated tables.

Target production workflow:
  BigQuery scheduled tables/views
    -> Python pulls calculated tables
    -> optional GPT API creates management summary
    -> Python renders HTML report with charts/tables
    -> browser/Playwright/wkhtmltopdf converts HTML to PDF

Default offline demo:
  python generate_report_from_calculated_tables.py --mock

Optional GPT:
  set OPENAI_API_KEY=...
  set OPENAI_MODEL=gpt-5-mini
  python generate_report_from_calculated_tables.py --mock --use-gpt
"""

from __future__ import annotations

import argparse
import csv
import json
import os
import sys
import urllib.request
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List


OUT_DIR = Path(__file__).resolve().parent / "python_output"
PROMPT_PATH = Path(__file__).resolve().parent / "COMPLAINT_MI_AGENT_PROMPT.md"


@dataclass
class BigQueryConfig:
    project_id: str = "PROJECT_ID"
    dataset: str = "DS_AMH_WPB_DNA_CUS_CECR_PROD"
    overall_summary_table: str = "calc_complaint_overall_summary"
    monthly_trend_table: str = "calc_complaint_monthly_trend"
    product_channel_table: str = "calc_complaint_product_channel_summary"
    issue_highlight_table: str = "calc_complaint_issue_highlight"
    issue_evidence_table: str = "calc_complaint_issue_evidence"


def mock_calculated_tables(report_month: str) -> Dict[str, Any]:
    return {
        "overallSummaryTable": {
            "report_month": report_month,
            "report_month_label": "Apr 26",
            "curr_total": 5142,
            "prev_total": 5565,
            "mom_pct": -8,
            "rbw_curr": 4275,
            "nrc_curr": 867,
            "nrc_mom_pct": -11,
            "ytd_total": 5300,
            "py_ytd_total": 5325,
            "yoy_pct": 0,
            "ytd_cpk": 0.737,
            "fy25_cpk": 0.81,
            "cpk_vs_fy25_pct": -9,
        },
        "monthlyTrendTable": [
            {"month_label": "Nov 25", "rbw": 3803, "nrc": 709, "total": 4512, "cpk": 0.65},
            {"month_label": "Dec 25", "rbw": 4171, "nrc": 938, "total": 5109, "cpk": 0.73},
            {"month_label": "Jan 26", "rbw": 4749, "nrc": 946, "total": 5695, "cpk": 0.80},
            {"month_label": "Feb 26", "rbw": 4074, "nrc": 723, "total": 4797, "cpk": 0.67},
            {"month_label": "Mar 26", "rbw": 4588, "nrc": 977, "total": 5565, "cpk": 0.77},
            {"month_label": "Apr 26", "rbw": 4275, "nrc": 867, "total": 5142, "cpk": 0.71},
        ],
        "productChannelSummaryTable": [
            {"product_channel": "Credit Cards (exclude R+)", "month_volume": 909, "ytd_volume": 925, "mom_pct": -5, "yoy_pct": -20, "ytd_cpk": 0.225, "cpk_yoy_pct": -22, "key_area_of_issue": "-"},
            {"product_channel": "Payments", "month_volume": 583, "ytd_volume": 625, "mom_pct": -5, "yoy_pct": 25, "ytd_cpk": 0.087, "cpk_yoy_pct": 14, "key_area_of_issue": "-"},
            {"product_channel": "BFCR", "month_volume": 499, "ytd_volume": 545, "mom_pct": -17, "yoy_pct": 18, "ytd_cpk": 0.076, "cpk_yoy_pct": 9, "key_area_of_issue": "1 CSEM/CDD/RFI"},
            {"product_channel": "RWD", "month_volume": 421, "ytd_volume": 530, "mom_pct": -17, "yoy_pct": 3, "ytd_cpk": 0.073, "cpk_yoy_pct": -6, "key_area_of_issue": "-"},
            {"product_channel": "PayMe", "month_volume": 296, "ytd_volume": 267, "mom_pct": 22, "yoy_pct": 3, "ytd_cpk": 0.109, "cpk_yoy_pct": -3, "key_area_of_issue": "3 PayMe iOS security update"},
            {"product_channel": "Account / Savings - Premier", "month_volume": 250, "ytd_volume": 204, "mom_pct": 11, "yoy_pct": -10, "ytd_cpk": 0.214, "cpk_yoy_pct": -16, "key_area_of_issue": "2 Premier STU"},
            {"product_channel": "Investment", "month_volume": 160, "ytd_volume": 181, "mom_pct": -16, "yoy_pct": 5, "ytd_cpk": 0.075, "cpk_yoy_pct": -9, "key_area_of_issue": "-"},
            {"product_channel": "Account / Savings - Non-integrated account", "month_volume": 194, "ytd_volume": 153, "mom_pct": 8, "yoy_pct": 143, "ytd_cpk": 0.252, "cpk_yoy_pct": -3, "key_area_of_issue": "1 Passbook consolidation"},
            {"product_channel": "Contact Centre", "month_volume": 330, "ytd_volume": 333, "mom_pct": -8, "yoy_pct": -44, "ytd_cpk": 0.046, "cpk_yoy_pct": -49, "key_area_of_issue": "-"},
            {"product_channel": "Others", "month_volume": 457, "ytd_volume": 536, "mom_pct": -13, "yoy_pct": 37, "ytd_cpk": None, "cpk_yoy_pct": -22, "key_area_of_issue": "-"},
        ],
        "issueHighlightTable": [
            {"rank": 1, "theme": "Passbook consolidation", "product_channel": "Account / Savings - Non-integrated account", "month_volume": 159, "prev_month_volume": 118, "ytd_volume": 219, "py_ytd_volume": 0, "mom_pct": 35, "yoy_pct": 0, "summary_evidence": "May volume reduced to 60 following enhancements."},
            {"rank": 2, "theme": "Premier Straight-through upgrade", "product_channel": "Account / Savings - Premier", "month_volume": 39, "prev_month_volume": 67, "ytd_volume": 90, "py_ytd_volume": 593, "mom_pct": -42, "yoy_pct": -85, "summary_evidence": "Customer comms and process improvements reduced YTD complaints."},
            {"rank": 3, "theme": "PayMe iOS security update incident", "product_channel": "PayMe", "month_volume": 36, "prev_month_volume": 0, "ytd_volume": 36, "py_ytd_volume": 0, "mom_pct": 0, "yoy_pct": 0, "summary_evidence": "Users started reporting issues from 10 Apr; root cause identified on 12 Apr."},
        ],
        "issueEvidenceTable": [
            {"rank": 1, "theme": "Passbook consolidation", "evidence_type": "diagnosis", "text": "Customer were not aware that passbook account would be closed after consolidation"},
            {"rank": 1, "theme": "Passbook consolidation", "evidence_type": "diagnosis", "text": "Investment settlement account cannot currently be migrated to IA, which did not meet customer's expectation"},
            {"rank": 1, "theme": "Passbook consolidation", "evidence_type": "treatment", "text": "Updated customer messaging to clearly state the passbook account will be closed post-consolidation"},
            {"rank": 1, "theme": "Passbook consolidation", "evidence_type": "treatment", "text": "Outstanding investment dividends will be credited to IA; longer-term system enhancement to enable auto-consolidation"},
            {"rank": 2, "theme": "Premier Straight-through upgrade", "evidence_type": "diagnosis", "text": "Dissatisfaction with the negative-consent upgrade approach"},
            {"rank": 2, "theme": "Premier Straight-through upgrade", "evidence_type": "diagnosis", "text": "Some customers did not receive the auto-upgrade notification"},
            {"rank": 2, "theme": "Premier Straight-through upgrade", "evidence_type": "diagnosis", "text": "Downgrade process turnaround time is perceived as slow"},
            {"rank": 2, "theme": "Premier Straight-through upgrade", "evidence_type": "treatment", "text": "Expand communication to in-app, PN and SMS for upcoming upgrade batches"},
            {"rank": 2, "theme": "Premier Straight-through upgrade", "evidence_type": "treatment", "text": "Frontline reminded to follow up the downgrade process and explain BBF waiver criteria"},
            {"rank": 3, "theme": "PayMe iOS security update incident", "evidence_type": "diagnosis", "text": "Inadequate pre-release impact analysis; business alignment and proactive customer comms were not triggered"},
            {"rank": 3, "theme": "PayMe iOS security update incident", "evidence_type": "diagnosis", "text": "Testing gap: iOS cached proxy settings were still detected and blocked"},
            {"rank": 3, "theme": "PayMe iOS security update incident", "evidence_type": "treatment", "text": "Mandate robust impact analysis for all future releases including purely tech-driven initiatives"},
            {"rank": 3, "theme": "PayMe iOS security update incident", "evidence_type": "treatment", "text": "Regression test case review to ensure mobile app release coverage is complete"},
        ],
    }


def fetch_calculated_tables_from_bigquery(report_month: str, cfg: BigQueryConfig) -> Dict[str, Any]:
    """
    Production hook. Requires:
      pip install google-cloud-bigquery
      gcloud/auth or approved service account credential

    Keep all SQL here simple: SELECT * FROM calculated tables/views by report_month.
    BigQuery scheduled jobs own all calculation logic.
    """
    try:
      from google.cloud import bigquery
    except Exception as exc:
      raise RuntimeError("google-cloud-bigquery is not installed or unavailable.") from exc

    client = bigquery.Client(project=cfg.project_id)

    def table_ref(name: str) -> str:
        return f"`{cfg.project_id}.{cfg.dataset}.{name}`"

    def query_rows(table_name: str) -> List[Dict[str, Any]]:
        sql = f"SELECT * FROM {table_ref(table_name)} WHERE report_month = @report_month"
        job_config = bigquery.QueryJobConfig(
            query_parameters=[
                bigquery.ScalarQueryParameter("report_month", "STRING", report_month)
            ]
        )
        return [dict(row) for row in client.query(sql, job_config=job_config).result()]

    overall_rows = query_rows(cfg.overall_summary_table)
    if not overall_rows:
        raise RuntimeError(f"No overall summary row found for {report_month}.")

    return {
        "overallSummaryTable": overall_rows[0],
        "monthlyTrendTable": query_rows(cfg.monthly_trend_table),
        "productChannelSummaryTable": query_rows(cfg.product_channel_table),
        "issueHighlightTable": query_rows(cfg.issue_highlight_table),
        "issueEvidenceTable": query_rows(cfg.issue_evidence_table),
    }


def load_calculated_tables_from_files(folder: Path, report_month: str) -> Dict[str, Any]:
    """
    Local/GitHub workflow hook. Reads downloaded calculated tables from CSV/JSON.

    Expected logical file names:
      overall_summary
      monthly_trend
      product_channel_summary
      issue_highlight
      issue_evidence
    """
    file_map = {
        "overallSummaryTable": "overall_summary",
        "monthlyTrendTable": "monthly_trend",
        "productChannelSummaryTable": "product_channel_summary",
        "issueHighlightTable": "issue_highlight",
        "issueEvidenceTable": "issue_evidence",
    }

    def find_file(stem: str) -> Path:
        for suffix in (".csv", ".json"):
            candidate = folder / f"{stem}{suffix}"
            if candidate.exists():
                return candidate
        raise FileNotFoundError(f"Missing calculated table file: {stem}.csv or {stem}.json in {folder}")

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

    def read_table(path: Path) -> List[Dict[str, Any]]:
        if path.suffix.lower() == ".json":
            data = json.loads(path.read_text(encoding="utf-8"))
            rows = data if isinstance(data, list) else data.get("rows", [])
            return [{k: coerce(v) for k, v in row.items()} for row in rows]
        with path.open("r", encoding="utf-8-sig", newline="") as f:
            return [{k: coerce(v) for k, v in row.items()} for row in csv.DictReader(f)]

    loaded: Dict[str, Any] = {}
    source_files: Dict[str, str] = {}
    for target_name, stem in file_map.items():
        path = find_file(stem)
        rows = read_table(path)
        source_files[target_name] = str(path)
        if target_name == "overallSummaryTable":
            matching = [r for r in rows if str(r.get("report_month")) == report_month]
            loaded[target_name] = matching[0] if matching else rows[0]
        else:
            loaded[target_name] = [
                r for r in rows
                if not r.get("report_month") or str(r.get("report_month")) == report_month
            ]

    loaded["_sourceFiles"] = source_files
    return loaded


def build_genai_payload(tables: Dict[str, Any]) -> Dict[str, Any]:
    return {
        "report_month": tables["overallSummaryTable"]["report_month"],
        "overallSummaryTable": tables["overallSummaryTable"],
        "monthlyTrendTable": tables["monthlyTrendTable"],
        "productChannelSummaryTable": tables["productChannelSummaryTable"][:15],
        "issueHighlightTable": tables["issueHighlightTable"],
        "issueEvidenceTable": tables["issueEvidenceTable"],
        "instruction": (
            "Generate concise internal management-report style summary. "
            "Use only supplied calculated tables. Do not invent numbers, themes, root causes, or actions."
        ),
    }


def local_summary(tables: Dict[str, Any]) -> Dict[str, Any]:
    overall = tables["overallSummaryTable"]
    direction = "decreased" if overall["mom_pct"] < 0 else "increased"
    cpk_direction = "lower" if overall["cpk_vs_fy25_pct"] < 0 else "higher"
    headline = (
        f"Complaints {direction} {abs(overall['mom_pct'])}% MoM to {overall['curr_total']:,} "
        f"(NRC {overall['nrc_mom_pct']}% to {overall['nrc_curr']:,}). "
        f"YTD CpK down to {overall['ytd_cpk']:.2f}, "
        f"{abs(overall['cpk_vs_fy25_pct'])}% {cpk_direction} than FY25 CpK"
    )

    evidence_by_theme: Dict[str, Dict[str, List[str]]] = {}
    for row in tables["issueEvidenceTable"]:
        theme = row["theme"]
        evidence_by_theme.setdefault(theme, {"diagnosis": [], "treatment": []})
        evidence_by_theme[theme][row["evidence_type"]].append(row["text"])

    issue_cards = []
    for issue in tables["issueHighlightTable"]:
        theme = issue["theme"]
        evidence = evidence_by_theme.get(theme, {"diagnosis": [], "treatment": []})
        issue_cards.append({
            "rank": issue["rank"],
            "theme": theme,
            "summary": (
                f"Up to {overall['report_month_label']}, {issue['month_volume']} complaints were recorded. "
                f"{issue.get('summary_evidence', '')}"
            ).strip(),
            "diagnosis": evidence["diagnosis"][:4],
            "treatments": evidence["treatment"][:4],
        })

    return {
        "headline": headline,
        "managementMessage": "Draft generated from BigQuery calculated tables; business owner review required before publication.",
        "issueCards": issue_cards,
    }


def call_gpt(payload: Dict[str, Any]) -> Dict[str, Any]:
    api_key = os.getenv("OPENAI_API_KEY")
    if not api_key:
        raise RuntimeError("OPENAI_API_KEY is not set.")

    agent_prompt = PROMPT_PATH.read_text(encoding="utf-8")
    body = {
        "model": os.getenv("OPENAI_MODEL", "gpt-5-mini"),
        "input": [
            {"role": "system", "content": agent_prompt},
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
        text = "".join(
            c.get("text", "")
            for item in raw.get("output", [])
            for c in item.get("content", [])
        )
    return json.loads(text)


def validate_summary(summary: Dict[str, Any], tables: Dict[str, Any]) -> Dict[str, Any]:
    allowed_themes = {x["theme"] for x in tables["issueHighlightTable"]}
    issues = []
    if f"{tables['overallSummaryTable']['curr_total']:,}" not in summary.get("headline", ""):
        issues.append("Headline does not include source total complaint volume.")
    for card in summary.get("issueCards", []):
        if card.get("theme") not in allowed_themes:
            issues.append(f"Unknown issue theme: {card.get('theme')}")
    return {
        "passed": not issues,
        "issues": issues,
        "source_files": tables.get("_sourceFiles", {}),
    }


def pct_class(value: Any) -> str:
    value = value or 0
    if value >= 20:
        return "bad"
    if value <= -20:
        return "good"
    return ""


def fmt_pct(value: Any) -> str:
    value = value or 0
    return f"{'+' if value > 0 else ''}{value}%"


def html_escape(value: Any) -> str:
    return (
        str(value if value is not None else "-")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&#39;")
    )


def trend_svg(rows: List[Dict[str, Any]]) -> str:
    max_total = max([r["total"] for r in rows] or [1])
    parts = []
    for i, r in enumerate(rows):
        x = 48 + i * 92
        rbw_h = int(r["rbw"] / max_total * 145)
        nrc_h = int(r["nrc"] / max_total * 145)
        base = 178
        parts.append(f"""
          <rect x="{x}" y="{base-rbw_h}" width="52" height="{rbw_h}" fill="#b8b8b8"></rect>
          <rect x="{x}" y="{base-rbw_h-nrc_h}" width="52" height="{nrc_h}" fill="#a81414"></rect>
          <text x="{x+26}" y="{base-rbw_h-nrc_h-6}" text-anchor="middle" font-size="12" font-weight="700">{r['total']:,}</text>
          <text x="{x+26}" y="198" text-anchor="middle" font-size="10">{html_escape(r['month_label'])}</text>
        """)
    return f"""<svg class="trend" viewBox="0 0 660 220">
      <line x1="30" y1="178" x2="625" y2="178" stroke="#333"></line>
      {''.join(parts)}
    </svg>"""


def render_html(tables: Dict[str, Any], summary: Dict[str, Any]) -> str:
    overall = tables["overallSummaryTable"]
    issue_cards = []
    for card in summary["issueCards"]:
        issue_cards.append(f"""
          <section class="issue">
            <div class="rank">{card['rank']}</div>
            <h2>{html_escape(card['theme'])}:</h2>
            <p class="issue-summary">{html_escape(card['summary'])}</p>
            <div class="grid2">
              <div><div class="subhead">Diagnosis</div>
                {''.join(f'<p class="bullet x">⊗ {html_escape(x)}</p>' for x in card.get('diagnosis', [])[:4])}
              </div>
              <div><div class="subhead">Treatments</div>
                {''.join(f'<p class="bullet ok">☑ {html_escape(x)}</p>' for x in card.get('treatments', [])[:4])}
              </div>
            </div>
          </section>
        """)

    product_rows = []
    for row in tables["productChannelSummaryTable"]:
        product_rows.append(f"""
          <tr>
            <td>{html_escape(row['product_channel'])}</td>
            <td>{row['month_volume']:,}</td>
            <td>{row['ytd_volume']:,}</td>
            <td class="{pct_class(row['mom_pct'])}">{fmt_pct(row['mom_pct'])}</td>
            <td class="{pct_class(row['yoy_pct'])}">{fmt_pct(row['yoy_pct'])}</td>
            <td>{'-' if row['ytd_cpk'] is None else f"{row['ytd_cpk']:.3f}"}</td>
            <td class="{pct_class(row['cpk_yoy_pct'])}">{fmt_pct(row['cpk_yoy_pct'])}</td>
            <td>{html_escape(row['key_area_of_issue'])}</td>
          </tr>
        """)

    return f"""<!doctype html>
<html>
<head>
<meta charset="utf-8">
<title>Complaint Management Report</title>
<style>
  body {{ margin:0; background:#eee; font-family:Arial, Helvetica, sans-serif; color:#111; }}
  .page {{ width:930px; margin:24px auto; background:#fff; padding:30px 34px; box-shadow:0 8px 24px rgba(0,0,0,.12); }}
  .title {{ text-align:center; font-weight:800; font-size:20px; margin:8px 0 18px; }}
  .bluf {{ font-size:13px; line-height:1.45; }}
  .issue {{ border:1px solid #ccc; margin:10px 0; padding:12px 12px 12px 58px; position:relative; }}
  .rank {{ position:absolute; left:14px; top:14px; width:36px; height:36px; border-radius:50%; background:#cf0000; color:#fff; display:grid; place-items:center; font-weight:800; font-size:18px; }}
  h2 {{ font-size:17px; margin:0 0 4px; }}
  .issue-summary {{ font-size:13px; font-weight:700; line-height:1.45; margin:0 0 10px; }}
  .grid2 {{ display:grid; grid-template-columns:1fr 1fr; gap:14px; }}
  .subhead {{ background:#ddd; text-align:center; padding:5px; font-weight:800; font-size:12px; }}
  .bullet {{ font-size:12px; line-height:1.45; }}
  .x::first-letter {{ color:#c20000; }} .ok::first-letter {{ color:#188647; }}
  .bar-title {{ background:#a81414; color:#fff; text-align:center; font-weight:800; padding:6px; margin-top:14px; }}
  .trend {{ width:100%; height:230px; }}
  table {{ width:100%; border-collapse:collapse; font-size:11px; }}
  th {{ background:#a81414; color:#fff; border:1px solid #8c1a1a; padding:5px; }}
  td {{ border:1px solid #ccc; padding:5px; text-align:right; }}
  td:first-child {{ text-align:left; font-weight:700; }}
  .bad {{ background:#f4d0d0; }} .good {{ background:#dbeed7; }}
  .footer {{ text-align:center; font-size:10px; color:#666; margin-top:18px; }}
  @media print {{
    body {{ background:#fff; }}
    .page {{ width:auto; margin:0; box-shadow:none; page-break-after:always; }}
  }}
</style>
</head>
<body>
<article class="page">
  <div class="title">RBW HK Complaints : {html_escape(overall['report_month_label'])} stabilized and key actions</div>
  <p class="bluf"><b>BLUF ({html_escape(overall['report_month_label'])}) :</b> {html_escape(summary['headline'])}</p>
  {''.join(issue_cards)}
  <div class="bar-title">Complaint Trend</div>
  {trend_svg(tables['monthlyTrendTable'])}
  <div class="bar-title">Customer Complaint Volume & CpK by Product / Channels (overall RBW)</div>
  <table>
    <thead><tr><th>Product / Channel</th><th>{html_escape(overall['report_month_label'])}</th><th>YTD {html_escape(overall['report_month_label'])}</th><th>MoM</th><th>YoY</th><th>YTD CpK</th><th>YoY</th><th>Key Area of Issue</th></tr></thead>
    <tbody>
      {''.join(product_rows)}
      <tr><td>Total</td><td>{overall['curr_total']:,}</td><td>{overall['ytd_total']:,}</td><td>{fmt_pct(overall['mom_pct'])}</td><td>{fmt_pct(overall['yoy_pct'])}</td><td>{overall['ytd_cpk']:.3f}</td><td>{fmt_pct(overall['cpk_vs_fy25_pct'])}</td><td>-</td></tr>
    </tbody>
  </table>
  <div class="footer">INTERNAL | Generated from BigQuery calculated tables | Draft for business review</div>
</article>
</body>
</html>"""


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--mock", action="store_true", help="Use dummy calculated tables.")
    parser.add_argument("--from-files", help="Folder containing downloaded calculated tables as CSV/JSON.")
    parser.add_argument("--use-gpt", action="store_true", help="Use GPT API for summary.")
    parser.add_argument("--report-month", default="2026-04")
    args = parser.parse_args()

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    if args.from_files:
        tables = load_calculated_tables_from_files(Path(args.from_files), args.report_month)
    elif args.mock:
        tables = mock_calculated_tables(args.report_month)
    else:
        tables = fetch_calculated_tables_from_bigquery(args.report_month, BigQueryConfig())

    payload = build_genai_payload(tables)
    summary = call_gpt(payload) if args.use_gpt else local_summary(tables)
    validation = validate_summary(summary, tables)
    if not validation["passed"]:
        print(json.dumps(validation, indent=2, ensure_ascii=False))
        return 2

    html = render_html(tables, summary)
    html_path = OUT_DIR / f"complaint_management_report_{args.report_month}.html"
    html_path.write_text(html, encoding="utf-8")
    (OUT_DIR / f"genai_payload_{args.report_month}.json").write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    (OUT_DIR / f"summary_{args.report_month}.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    (OUT_DIR / f"validation_{args.report_month}.json").write_text(json.dumps(validation, indent=2, ensure_ascii=False), encoding="utf-8")

    print(f"HTML report: {html_path}")
    print(f"GenAI payload: {OUT_DIR / f'genai_payload_{args.report_month}.json'}")
    print(f"Validation: {OUT_DIR / f'validation_{args.report_month}.json'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
