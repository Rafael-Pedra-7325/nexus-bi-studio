import io
import json
import re
import zipfile
from typing import Any, Dict, List

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import AreaChart, BarChart, DoughnutChart, LineChart, PieChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

DASHBOARD_TEMPLATES: List[Dict[str, Any]] = [
    {
        "id": "cyber_neon",
        "name": "Neon Cyber Executive",
        "category": "Executive Command",
        "tagline": "High-contrast dark telemetry with electric cyan & ultraviolet KPI cards.",
        "bg_hex": "#0B0F19",
        "card_hex": "#131B2E",
        "text_hex": "#F8FAFC",
        "primary_hex": "#00F5D4",
        "secondary_hex": "#7B2CBF",
        "palette": ["#00F5D4", "#7B2CBF", "#00BBF9", "#F15BB5", "#FEE440", "#9B5DE5"],
        "primary_chart": "bar",
        "secondary_chart": "doughnut",
    },
    {
        "id": "obsidian_finance",
        "name": "Obsidian Financial Pulse",
        "category": "Finance & P&L",
        "tagline": "Wall-Street grade obsidian slate paired with sovereign gold & emerald variance.",
        "bg_hex": "#0F172A",
        "card_hex": "#1E293B",
        "text_hex": "#F8FAFC",
        "primary_hex": "#F59E0B",
        "secondary_hex": "#10B981",
        "palette": ["#F59E0B", "#10B981", "#38BDF8", "#FB7185", "#A78BFA", "#FBBF24"],
        "primary_chart": "bar",
        "secondary_chart": "line",
    },
    {
        "id": "aurora_velocity",
        "name": "Aurora Sales Velocity",
        "category": "Revenue & CRM",
        "tagline": "Nordic midnight canvas highlighting pipeline momentum in sky blue & rose.",
        "bg_hex": "#091526",
        "card_hex": "#10233F",
        "text_hex": "#F0F9FF",
        "primary_hex": "#38BDF8",
        "secondary_hex": "#F472B6",
        "palette": ["#38BDF8", "#F472B6", "#34D399", "#818CF8", "#FBBF24", "#FB923C"],
        "primary_chart": "area",
        "secondary_chart": "pie",
    },
    {
        "id": "quantum_ops",
        "name": "Quantum Operations Grid",
        "category": "Operations & SLA",
        "tagline": "Precision operational matrix with plasma violet & glacier cyan indicators.",
        "bg_hex": "#111827",
        "card_hex": "#1F2937",
        "text_hex": "#F9FAFB",
        "primary_hex": "#A855F7",
        "secondary_hex": "#22D3EE",
        "palette": ["#A855F7", "#22D3EE", "#4ADE80", "#F43F5E", "#FACC15", "#60A5FA"],
        "primary_chart": "line",
        "secondary_chart": "bar",
    },
    # --- Additional Unique Templates Revealed by the "More" Button ---
    {
        "id": "emerald_esg",
        "name": "Emerald Sustainability & ESG",
        "category": "Sustainability",
        "tagline": "Deep forest glassmorphism engineered for carbon, energy, and ESG scorecards.",
        "bg_hex": "#062019",
        "card_hex": "#0D3328",
        "text_hex": "#ECFDF5",
        "primary_hex": "#10B981",
        "secondary_hex": "#84CC16",
        "palette": ["#10B981", "#84CC16", "#2DD4BF", "#38BDF8", "#FACC15", "#A3E635"],
        "primary_chart": "area",
        "secondary_chart": "doughnut",
    },
    {
        "id": "crimson_risk",
        "name": "Crimson Risk & Audit Matrix",
        "category": "Security & Audit",
        "tagline": "Anomaly-first dark bordeaux theme tuned for fraud, risk, and compliance.",
        "bg_hex": "#1C0B10",
        "card_hex": "#2D121B",
        "text_hex": "#FFF1F2",
        "primary_hex": "#F43F5E",
        "secondary_hex": "#FB923C",
        "palette": ["#F43F5E", "#FB923C", "#FACC15", "#A855F7", "#38BDF8", "#FB7185"],
        "primary_chart": "bar",
        "secondary_chart": "pie",
    },
    {
        "id": "solaris_supply",
        "name": "Solaris Supply Chain Command",
        "category": "Logistics & Inventory",
        "tagline": "Warm amber telemetry built for fleet throughput, warehouse SKU & lead times.",
        "bg_hex": "#1A140B",
        "card_hex": "#292012",
        "text_hex": "#FEFCE8",
        "primary_hex": "#FB923C",
        "secondary_hex": "#FACC15",
        "palette": ["#FB923C", "#FACC15", "#38BDF8", "#4ADE80", "#F87171", "#C084FC"],
        "primary_chart": "line",
        "secondary_chart": "doughnut",
    },
    {
        "id": "cobalt_saas",
        "name": "Cobalt SaaS Telemetry",
        "category": "Product & ARR",
        "tagline": "Deep space cobalt palette crafted for MRR, churn cohorts, and cloud usage.",
        "bg_hex": "#0A1128",
        "card_hex": "#142147",
        "text_hex": "#EFF6FF",
        "primary_hex": "#3B82F6",
        "secondary_hex": "#6366F1",
        "palette": ["#3B82F6", "#6366F1", "#22D3EE", "#EC4899", "#10B981", "#F59E0B"],
        "primary_chart": "area",
        "secondary_chart": "bar",
    },
    {
        "id": "titanium_mfg",
        "name": "Titanium Manufacturing OEE",
        "category": "Industrial IoT",
        "tagline": "Brushed gunmetal industrial console for plant uptime, yield, and defect rates.",
        "bg_hex": "#18181B",
        "card_hex": "#27272A",
        "text_hex": "#FAFAFA",
        "primary_hex": "#06B6D4",
        "secondary_hex": "#E4E4E7",
        "palette": ["#06B6D4", "#A1A1AA", "#22C55E", "#F59E0B", "#EF4444", "#6366F1"],
        "primary_chart": "bar",
        "secondary_chart": "line",
    },
    {
        "id": "velvet_retail",
        "name": "Velvet Omnichannel Retail",
        "category": "E-Commerce & POS",
        "tagline": "Vibrant magenta & orchid luxury aesthetic for basket size and SKU rankings.",
        "bg_hex": "#1E1024",
        "card_hex": "#301A3B",
        "text_hex": "#FDF4FF",
        "primary_hex": "#EC4899",
        "secondary_hex": "#C084FC",
        "palette": ["#EC4899", "#C084FC", "#38BDF8", "#FBBF24", "#34D399", "#FB7185"],
        "primary_chart": "bar",
        "secondary_chart": "doughnut",
    },
    {
        "id": "biometric_health",
        "name": "BioMetric Clinical Analytics",
        "category": "Healthcare & Lab",
        "tagline": "Clean surgical teal & cryo-blue layout for patient flow and lab diagnostics.",
        "bg_hex": "#081C24",
        "card_hex": "#0F2E3A",
        "text_hex": "#F0FDFA",
        "primary_hex": "#14B8A6",
        "secondary_hex": "#60A5FA",
        "palette": ["#14B8A6", "#60A5FA", "#34D399", "#F472B6", "#FBBF24", "#A78BFA"],
        "primary_chart": "line",
        "secondary_chart": "pie",
    },
    {
        "id": "astral_funnel",
        "name": "Astral Growth & Funnel Studio",
        "category": "Marketing Attribution",
        "tagline": "Cosmic indigo & coral conversion studio for ROAS, CAC, and campaign funnels.",
        "bg_hex": "#0D0B21",
        "card_hex": "#1A163A",
        "text_hex": "#F5F3FF",
        "primary_hex": "#8B5CF6",
        "secondary_hex": "#F43F5E",
        "palette": ["#8B5CF6", "#F43F5E", "#06B6D4", "#10B981", "#F59E0B", "#EC4899"],
        "primary_chart": "area",
        "secondary_chart": "doughnut",
    },
]


def get_template_by_id(template_id: str | None) -> Dict[str, Any]:
    if template_id:
        for t in DASHBOARD_TEMPLATES:
            if t["id"] == template_id:
                return t
    return DASHBOARD_TEMPLATES[0]


def _hex(color: str) -> str:
    return color.lstrip("#").upper()


def _slugify(text_val: str) -> str:
    s = re.sub(r"[^a-zA-Z0-9]+", "_", text_val).strip("_")
    return s[:36] or "Dataset"


def _write_dataframe_sheet(ws, df: pd.DataFrame, accent_hex: str = "00F5D4", table_name: str = "NexusSQLTable") -> None:
    safe_df = df.copy()
    if safe_df.empty:
        safe_df = pd.DataFrame([{"Status": "No Rows"}])

    headers = [str(c) for c in safe_df.columns]
    ws.append(headers)

    header_fill = PatternFill(start_color="111827", end_color="111827", fill_type="solid")
    header_font = Font(color=_hex(accent_hex), bold=True, size=11)

    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")

    for _, row in safe_df.iterrows():
        cleaned_vals = []
        for val in row:
            if pd.isna(val):
                cleaned_vals.append(None)
            elif hasattr(val, "item"):
                cleaned_vals.append(val.item())
            else:
                cleaned_vals.append(val)
        ws.append(cleaned_vals)

    max_row = ws.max_row
    max_col = ws.max_column
    ref = f"A1:{get_column_letter(max_col)}{max_row}"

    excel_table = Table(displayName=table_name, ref=ref)
    style = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    excel_table.tableStyleInfo = style
    ws.add_table(excel_table)

    for col_idx, col_name in enumerate(headers, start=1):
        col_letter = get_column_letter(col_idx)
        sample_max = max([len(col_name)] + [len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(2, min(max_row + 1, 60))])
        ws.column_dimensions[col_letter].width = min(max(sample_max + 4, 14), 42)


def generate_excel_table(df: pd.DataFrame, analytics: Dict[str, Any], meta: Dict[str, Any]) -> bytes:
    wb = Workbook()
    ws_data = wb.active
    ws_data.title = "SQL_Table"
    _write_dataframe_sheet(ws_data, df, accent_hex="#00F5D4", table_name="NexusExportTable")

    ws_sql = wb.create_sheet(title="SQL_Lineage")
    ws_sql.append(["Property", "Value"])
    ws_sql.append(["Dataset Name", meta["name"]])
    ws_sql.append(["Ingestion Source", meta["source_type"].upper()])
    ws_sql.append(["SQL Table Name", meta["table_name"]])
    ws_sql.append(["Total Rows", meta["row_count"]])
    ws_sql.append(["Total Columns", meta["col_count"]])
    ws_sql.append(["Generated UTC", meta["created_at"]])
    ws_sql.append([])
    ws_sql.append(["Executed SQL Queries", ""])
    for q in analytics.get("executed_sql", []):
        ws_sql.append([q, ""])
    ws_sql.column_dimensions["A"].width = 48
    ws_sql.column_dimensions["B"].width = 48

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def generate_excel_dashboard(
    df: pd.DataFrame,
    analytics: Dict[str, Any],
    meta: Dict[str, Any],
    template: Dict[str, Any],
) -> bytes:
    wb = Workbook()
    ws_dash = wb.active
    ws_dash.title = "Dashboard"
    ws_dash.views.sheetView[0].showGridLines = False

    bg_fill = PatternFill(start_color=_hex(template["bg_hex"]), end_color=_hex(template["bg_hex"]), fill_type="solid")
    card_fill = PatternFill(start_color=_hex(template["card_hex"]), end_color=_hex(template["card_hex"]), fill_type="solid")
    accent_side = Side(border_style="medium", color=_hex(template["primary_hex"]))
    subtle_side = Side(border_style="thin", color=_hex(template["secondary_hex"]))
    card_border = Border(top=accent_side, left=subtle_side, right=subtle_side, bottom=subtle_side)

    for r in range(1, 38):
        ws_dash.row_dimensions[r].height = 20
        for c in range(1, 16):
            ws_dash.cell(row=r, column=c).fill = bg_fill

    for c in range(2, 14):
        ws_dash.column_dimensions[get_column_letter(c)].width = 14
    ws_dash.column_dimensions["A"].width = 3

    # Header Banner
    ws_dash.merge_cells("B2:M2")
    title_cell = ws_dash["B2"]
    title_cell.value = f"{meta['name'].upper()} — {template['name'].upper()}"
    title_cell.font = Font(color=_hex(template["primary_hex"]), bold=True, size=16)
    title_cell.alignment = Alignment(horizontal="left", vertical="center")
    ws_dash.row_dimensions[2].height = 28

    ws_dash.merge_cells("B3:M3")
    sub_cell = ws_dash["B3"]
    sub_cell.value = f"SQL Source: {meta['table_name']} ({meta['source_type'].upper()}) | Theme: {template['tagline']}"
    sub_cell.font = Font(color=_hex(template["text_hex"]), italic=True, size=10)
    sub_cell.alignment = Alignment(horizontal="left", vertical="center")

    # 4 KPI Cards
    kpi_slots = [("B", "D"), ("E", "G"), ("H", "J"), ("K", "M")]
    kpis = analytics.get("kpis", [])
    for idx, (col_start, col_end) in enumerate(kpi_slots):
        kpi = kpis[idx] if idx < len(kpis) else {"label": "Metric", "value": 0}
        ws_dash.merge_cells(f"{col_start}5:{col_end}5")
        ws_dash.merge_cells(f"{col_start}6:{col_end}7")

        lbl = ws_dash[f"{col_start}5"]
        lbl.value = str(kpi["label"]).upper()
        lbl.font = Font(color=_hex(template["secondary_hex"]), bold=True, size=9)
        lbl.alignment = Alignment(horizontal="center", vertical="center")

        val = ws_dash[f"{col_start}6"]
        val.value = kpi["value"]
        val.font = Font(color=_hex(template["text_hex"]), bold=True, size=18)
        val.alignment = Alignment(horizontal="center", vertical="center")

        c_start_i = ws_dash[f"{col_start}5"].column
        c_end_i = ws_dash[f"{col_end}5"].column
        for r_i in range(5, 8):
            for c_i in range(c_start_i, c_end_i + 1):
                cell = ws_dash.cell(row=r_i, column=c_i)
                cell.fill = card_fill
                cell.border = card_border

    # Populate SQL_Aggregations sheet for Excel Charts
    ws_engine = wb.create_sheet(title="SQL_Aggregations")
    cat_label = analytics.get("primary_category", "Category")
    m1_label = analytics.get("primary_metric", "Primary_Value")
    m2_label = analytics.get("secondary_metric", "Average_Value")
    ws_engine.append([cat_label, f"Total_{m1_label}", f"Avg_{m2_label}", "Record_Count"])

    series = analytics.get("chart_series", [])
    if not series:
        series = [{"category": "All Records", "metric_primary": float(len(df)), "metric_secondary": 1.0, "record_count": len(df)}]

    for item in series:
        ws_engine.append([item["category"], item["metric_primary"], item["metric_secondary"], item["record_count"]])

    end_row = 1 + len(series)
    cats_ref = Reference(ws_engine, min_col=1, min_row=2, max_row=end_row)
    vals_ref = Reference(ws_engine, min_col=2, min_row=1, max_row=end_row)

    # Primary Chart on Dashboard
    p_type = template.get("primary_chart", "bar")
    if p_type == "line":
        chart1 = LineChart()
    elif p_type == "area":
        chart1 = AreaChart()
    else:
        chart1 = BarChart()
        chart1.type = "col"

    chart1.title = f"{m1_label} by {cat_label}"
    chart1.style = 10
    chart1.add_data(vals_ref, titles_from_data=True)
    chart1.set_categories(cats_ref)
    chart1.width = 16
    chart1.height = 11
    ws_dash.add_chart(chart1, "B9")

    # Secondary Chart on Dashboard
    s_type = template.get("secondary_chart", "doughnut")
    if s_type == "pie":
        chart2 = PieChart()
        chart2.add_data(vals_ref, titles_from_data=True)
        chart2.set_categories(cats_ref)
    elif s_type == "doughnut":
        chart2 = DoughnutChart()
        chart2.add_data(vals_ref, titles_from_data=True)
        chart2.set_categories(cats_ref)
    elif s_type == "line":
        chart2 = LineChart()
        vals2_ref = Reference(ws_engine, min_col=3, min_row=1, max_row=end_row)
        chart2.add_data(vals2_ref, titles_from_data=True)
        chart2.set_categories(cats_ref)
    else:
        chart2 = BarChart()
        chart2.type = "bar"
        chart2.add_data(vals_ref, titles_from_data=True)
        chart2.set_categories(cats_ref)

    chart2.title = f"Distribution Share ({cat_label})"
    chart2.style = 11
    chart2.width = 15
    chart2.height = 11
    ws_dash.add_chart(chart2, "H9")

    # Full SQL Data sheet
    ws_raw = wb.create_sheet(title="SQL_Raw_Data")
    _write_dataframe_sheet(ws_raw, df, accent_hex=template["primary_hex"], table_name="NexusDashboardData")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _build_pbids_json(csv_url: str) -> str:
    pbids = {
        "version": "0.1",
        "connections": [
            {
                "details": {
                    "protocol": "http",
                    "address": {"url": csv_url},
                    "authentication": None,
                    "query": None,
                },
                "options": {},
                "mode": None,
            }
        ],
    }
    return json.dumps(pbids, indent=2)


def _build_powerbi_theme_json(template: Dict[str, Any]) -> str:
    theme = {
        "name": template["name"],
        "dataColors": template["palette"],
        "background": template["bg_hex"],
        "foreground": template["text_hex"],
        "tableAccent": template["primary_hex"],
        "visualStyles": {
            "*": {
                "*": {
                    "background": [{"color": {"solid": {"color": template["card_hex"]}}, "transparency": 8}],
                    "border": [{"color": {"solid": {"color": template["primary_hex"]}}, "show": True, "radius": 8}],
                    "title": [{"fontColor": {"solid": {"color": template["text_hex"]}}, "fontSize": 12}],
                }
            },
            "page": {
                "*": {
                    "background": [{"color": {"solid": {"color": template["bg_hex"]}}, "transparency": 0}]
                }
            },
        },
    }
    return json.dumps(theme, indent=2)


def _build_dax_measures(meta: Dict[str, Any], analytics: Dict[str, Any]) -> str:
    t_name = _slugify(meta["name"])
    m_col = analytics.get("primary_metric", "Value")
    c_col = analytics.get("primary_category", "Category")
    return f"""// =========================================================================
// Auto-Generated Power BI DAX Measures for '{meta["name"]}'
// SQL Source Table: {meta["table_name"]}
// =========================================================================

Total {m_col} = SUM('{t_name}'[{m_col}])

Average {m_col} = AVERAGE('{t_name}'[{m_col}])

Peak {m_col} = MAX('{t_name}'[{m_col}])

Total SQL Records = COUNTROWS('{t_name}')

Distinct {c_col} Count = DISTINCTCOUNT('{t_name}'[{c_col}])

Share of Total % =
DIVIDE(
    SUM('{t_name}'[{m_col}]),
    CALCULATE(SUM('{t_name}'[{m_col}]), ALL('{t_name}')),
    0
)
"""


def generate_powerbi_table_pack(
    df: pd.DataFrame,
    analytics: Dict[str, Any],
    meta: Dict[str, Any],
    base_url: str,
) -> bytes:
    slug = _slugify(meta["name"])
    csv_url = f"{base_url.rstrip('/')}/api/datasets/{meta['id']}/csv"

    excel_bytes = generate_excel_table(df, analytics, meta)
    csv_bytes = df.to_csv(index=False).encode("utf-8-sig")
    pbids_str = _build_pbids_json(csv_url)
    sql_log = "\n\n".join(analytics.get("executed_sql", []))

    pq_script = f"""let
    Source = Csv.Document(Web.Contents("{csv_url}"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.None]),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    PromotedHeaders
"""

    mem_zip = io.BytesIO()
    with zipfile.ZipFile(mem_zip, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"{slug}_Clean_Table.xlsx", excel_bytes)
        zf.writestr(f"{slug}_Clean_Table.csv", csv_bytes)
        zf.writestr(f"{slug}_OpenInPowerBI.pbids", pbids_str)
        zf.writestr("PowerQuery_Live_Import.pq", pq_script)
        zf.writestr("SQL_Executed_Queries.sql", sql_log)

    return mem_zip.getvalue()


def generate_powerbi_dashboard_pack(
    df: pd.DataFrame,
    analytics: Dict[str, Any],
    meta: Dict[str, Any],
    template: Dict[str, Any],
    base_url: str,
) -> bytes:
    slug = _slugify(meta["name"])
    csv_url = f"{base_url.rstrip('/')}/api/datasets/{meta['id']}/csv"

    theme_json = _build_powerbi_theme_json(template)
    pbids_str = _build_pbids_json(csv_url)
    dax_str = _build_dax_measures(meta, analytics)
    excel_model = generate_excel_dashboard(df, analytics, meta, template)

    kpi_cards_html = "".join(
        f"""<div class="kpi"><div class="lbl">{k['label']}</div><div class="val">{k['value']}</div></div>"""
        for k in analytics.get("kpis", [])
    )
    labels_json = json.dumps([s["category"] for s in analytics.get("chart_series", [])])
    values_json = json.dumps([s["metric_primary"] for s in analytics.get("chart_series", [])])
    palette_json = json.dumps(template["palette"])

    preview_html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<title>{meta['name']} — Power BI Theme Preview ({template['name']})</title>
<script src="https://cdn.jsdelivr.net/npm/chart.js"></script>
<style>
  body {{ margin: 0; font-family: 'Segoe UI', system-ui, sans-serif; background: {template['bg_hex']}; color: {template['text_hex']}; padding: 32px; }}
  .header {{ border-left: 4px solid {template['primary_hex']}; padding-left: 16px; margin-bottom: 24px; }}
  .kpis {{ display: grid; grid-template-columns: repeat(4, 1fr); gap: 16px; margin-bottom: 24px; }}
  .kpi {{ background: {template['card_hex']}; border-top: 3px solid {template['primary_hex']}; border-radius: 10px; padding: 18px; }}
  .lbl {{ font-size: 12px; text-transform: uppercase; opacity: 0.75; letter-spacing: 0.06em; }}
  .val {{ font-size: 28px; font-weight: 700; margin-top: 8px; color: {template['primary_hex']}; }}
  .charts {{ display: grid; grid-template-columns: 2fr 1fr; gap: 20px; }}
  .panel {{ background: {template['card_hex']}; border-radius: 12px; padding: 20px; border: 1px solid rgba(255,255,255,0.08); }}
  .guide {{ margin-top: 24px; background: {template['card_hex']}; padding: 20px; border-radius: 12px; line-height: 1.6; }}
  code {{ color: {template['primary_hex']}; }}
</style>
</head>
<body>
  <div class="header">
    <h1 style="margin:0">{meta['name']} — {template['name']}</h1>
    <p style="margin:6px 0 0;opacity:.8">{template['tagline']} | SQL Table: <code>{meta['table_name']}</code></p>
  </div>
  <div class="kpis">{kpi_cards_html}</div>
  <div class="charts">
    <div class="panel"><canvas id="c1" height="130"></canvas></div>
    <div class="panel"><canvas id="c2" height="130"></canvas></div>
  </div>
  <div class="guide">
    <h3 style="margin-top:0;color:{template['primary_hex']}">3-Step Power BI Desktop Import Guide</h3>
    <ol>
      <li>Double-click <code>{slug}_OpenInPowerBI.pbids</code> (connects live to Render SQL) OR load <code>{slug}_DataModel.xlsx</code> in Power BI Desktop.</li>
      <li>In Power BI Desktop, go to <strong>View &rarr; Themes &rarr; Browse for themes</strong> and select <code>Theme_{template['id']}.json</code>.</li>
      <li>Paste formulas from <code>Measures_{slug}.dax</code> into your Modeling bar to activate instant KPI cards and visuals.</li>
    </ol>
  </div>
  <script>
    const labels = {labels_json};
    const values = {values_json};
    const palette = {palette_json};
    new Chart(document.getElementById('c1'), {{
      type: '{ "bar" if template["primary_chart"] in ("bar", "area") else "line" }',
      data: {{ labels, datasets: [{{ label: '{analytics.get("primary_metric", "Value")}', data: values, backgroundColor: palette[0], borderColor: palette[0] }}] }},
      options: {{ plugins: {{ legend: {{ labels: {{ color: '{template["text_hex"]}' }} }} }}, scales: {{ x: {{ ticks: {{ color: '{template["text_hex"]}' }} }}, y: {{ ticks: {{ color: '{template["text_hex"]}' }} }} }} }}
    }});
    new Chart(document.getElementById('c2'), {{
      type: 'doughnut',
      data: {{ labels, datasets: [{{ data: values, backgroundColor: palette }}] }},
      options: {{ plugins: {{ legend: {{ labels: {{ color: '{template["text_hex"]}' }} }} }} }}
    }});
  </script>
</body>
</html>"""

    mem_zip = io.BytesIO()
    with zipfile.ZipFile(mem_zip, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(f"Theme_{template['id']}.json", theme_json)
        zf.writestr(f"{slug}_OpenInPowerBI.pbids", pbids_str)
        zf.writestr(f"{slug}_DataModel.xlsx", excel_model)
        zf.writestr(f"Measures_{slug}.dax", dax_str)
        zf.writestr("Interactive_Dashboard_Preview.html", preview_html)

    return mem_zip.getvalue()
