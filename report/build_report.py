"""
Build the 3-page Week 3 Internship Report in both Word (.docx) and PDF (.pdf) formats.
Uses validated metrics, 300 DPI charts, and the executive dashboard screenshot.
"""

from pathlib import Path
import subprocess
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

BASE_DIR = Path(__file__).resolve().parent.parent
CHARTS_DIR = BASE_DIR / "charts"
DASH_IMG = BASE_DIR / "dashboard" / "dashboard_screenshot.png"
REPORT_DIR = BASE_DIR / "report"
OUT_DOCX = REPORT_DIR / "Week3_Visualise_The_Data_Report.docx"
OUT_PDF = REPORT_DIR / "Week3_Visualise_The_Data_Report.pdf"
TMP_HTML = REPORT_DIR / "_report_print.html"

NAVY = RGBColor(15, 23, 42)
BLUE = RGBColor(37, 99, 235)
SLATE = RGBColor(71, 85, 105)
MUTED = RGBColor(100, 116, 139)

ARTICLE_URL = "https://www.atlassian.com/data/charts/how-to-choose-data-visualization"
DATASET_URL = "https://www.kaggle.com/datasets/leonism/sample-superstore"


def add_hyperlink(paragraph, text: str, url: str, color_hex: str = "2563EB", font_size: int = 9):
    """Add a clickable hyperlink to a python-docx paragraph."""
    part = paragraph.part
    r_id = part.relate_to(url, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color_hex)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(font_size * 2))
    rPr.append(c)
    rPr.append(u)
    rPr.append(sz)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def shade_cell(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def add_heading_bar(doc: Document, title: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    run = p.add_run(title)
    run.bold = True
    run.font.size = Pt(11.5)
    run.font.color.rgb = NAVY
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="2" w:color="2563EB"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_body(doc: Document, text: str, bold_prefix: str = "", size: float = 9.5, space_after: float = 4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.bold = True
        r0.font.size = Pt(size)
        r0.font.color.rgb = NAVY
    r1 = p.add_run(text)
    r1.font.size = Pt(size)
    r1.font.color.rgb = SLATE
    return p


def build_docx() -> None:
    doc = Document()

    # Margins: 0.55 in all around for clean 3-page layout
    for sec in doc.sections:
        sec.top_margin = Inches(0.5)
        sec.bottom_margin = Inches(0.5)
        sec.left_margin = Inches(0.55)
        sec.right_margin = Inches(0.55)

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(9.5)

    # =========================================================================
    # PAGE 1 — INTRODUCTION & VISUALIZATION RESEARCH
    # =========================================================================
    title_p = doc.add_paragraph()
    title_p.paragraph_format.space_after = Pt(2)
    r_t = title_p.add_run("WEEK 3: VISUALISE THE DATA")
    r_t.bold = True
    r_t.font.size = Pt(18)
    r_t.font.color.rgb = NAVY

    sub_p = doc.add_paragraph()
    sub_p.paragraph_format.space_after = Pt(8)
    r_s = sub_p.add_run("Retail Sales Analytics — Yuva Intern Data Analytics Winter Internship")
    r_s.bold = True
    r_s.font.size = Pt(11)
    r_s.font.color.rgb = BLUE

    add_heading_bar(doc, "1. Introduction & Project Objective")
    add_body(
        doc,
        "Following Week 1 data cleaning and Week 2 spreadsheet formula analysis, Week 3 translates raw retail transaction records into executive-ready visual intelligence. "
        "The objective of this phase is to select appropriate chart types based on visualization best practices, generate five high-resolution analytical charts in Python, "
        "build an interactive single-page executive dashboard, and synthesize actionable business recommendations backed by validated data."
    )

    add_heading_bar(doc, "2. Dataset Overview & Validation Summary")
    add_body(
        doc,
        "The analysis uses the cleaned Sample Superstore dataset (2015–2018) covering US retail orders across three product categories, three customer segments, and four regions. "
        "Before plotting, all records and Week 2 KPIs were independently recalculated and verified in Python:"
    )

    val_table = doc.add_table(rows=2, cols=4)
    val_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["Validated Records & Orders", "Date Range & Schema", "Revenue & Profit KPIs", "Data Quality Check"]
    values = [
        "9,993 rows | 5,009 unique orders | 793 customers",
        "Jan 3, 2015 – Dec 30, 2018 | 21 columns",
        "Sales: $2,296,919.49 | Profit: $286,409.08 (12.47%)",
        "0 missing values | 0 duplicates | 1,870 loss lines (18.7%)",
    ]
    for idx, (h, v) in enumerate(zip(headers, values)):
        c0 = val_table.rows[0].cells[idx]
        c1 = val_table.rows[1].cells[idx]
        shade_cell(c0, "0F172A")
        shade_cell(c1, "F8FAFC")
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_after = Pt(2)
        r0 = p0.add_run(h)
        r0.bold = True
        r0.font.size = Pt(8.5)
        r0.font.color.rgb = RGBColor(255, 255, 255)
        p1 = c1.paragraphs[0]
        p1.paragraph_format.space_after = Pt(2)
        r1 = p1.add_run(v)
        r1.font.size = Pt(8.5)
        r1.font.color.rgb = NAVY

    add_body(
        doc,
        "All recalculated totals match Week 2 Excel benchmarks exactly ($2,296,919.49 Sales, $286,409.08 Profit, 12.47% Margin, and 1,870 loss-making lines), confirming zero discrepancies.",
        bold_prefix="Reconciliation: ",
        space_after=6,
    )

    add_heading_bar(doc, "3. Chart Selection Research")
    p_art = doc.add_paragraph()
    p_art.paragraph_format.space_after = Pt(4)
    r_a1 = p_art.add_run("Reference Article: ")
    r_a1.bold = True
    r_a1.font.size = Pt(9.5)
    r_a1.font.color.rgb = NAVY
    r_a2 = p_art.add_run("How to Choose the Right Data Visualization — Publisher: Atlassian | URL: ")
    r_a2.font.size = Pt(9.5)
    r_a2.font.color.rgb = SLATE
    add_hyperlink(p_art, ARTICLE_URL, ARTICLE_URL, font_size=9.5)

    add_body(
        doc,
        "Selecting the right chart depends on the analytical question you want to answer. "
        "Bar charts are ideal for comparing discrete categories against a zero baseline because the human eye judges bar lengths accurately—for example, comparing total revenue across Technology, Furniture, and Office Supplies. "
        "Line charts are built for continuous time-series data, where slopes immediately reveal growth trajectories, seasonality, and turning points—such as tracking monthly retail sales from 2015 to 2018. "
        "Pie (or donut) charts show part-to-whole composition summing to 100%, but should be limited to 2–5 categories—such as illustrating how Consumer, Corporate, and Home Office segments share total revenue.",
        space_after=4,
    )

    doc.add_page_break()

    # =========================================================================
    # PAGE 2 — DATA VISUALIZATION & DASHBOARD
    # =========================================================================
    add_heading_bar(doc, "4. Executive KPIs & Five Analytical Visualizations")

    kpi_tbl = doc.add_table(rows=1, cols=3)
    kpi_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    kpis = [
        ("TOTAL SALES", "$2,296,919.49"),
        ("TOTAL PROFIT", "$286,409.08"),
        ("PROFIT MARGIN", "12.47%"),
    ]
    for idx, (lbl, val) in enumerate(kpis):
        cell = kpi_tbl.rows[0].cells[idx]
        shade_cell(cell, "F1F5F9")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(1)
        r_l = p.add_run(f"{lbl}\n")
        r_l.bold = True
        r_l.font.size = Pt(8)
        r_l.font.color.rgb = MUTED
        r_v = p.add_run(val)
        r_v.bold = True
        r_v.font.size = Pt(13)
        r_v.font.color.rgb = NAVY

    # 2x3 compact grid for 5 charts + 1 summary cell
    grid = doc.add_table(rows=3, cols=2)
    grid.alignment = WD_TABLE_ALIGNMENT.CENTER
    chart_items = [
        (CHARTS_DIR / "01_sales_by_category.png", "Chart 1: Sales by Product Category — Technology leads at $836,154 (36.4%)."),
        (CHARTS_DIR / "02_monthly_sales_trend.png", "Chart 2: Monthly Sales Trend — +51.5% growth (2015–2018); Nov 2018 peak ($118,448)."),
        (CHARTS_DIR / "03_segment_contribution.png", "Chart 3: Customer Segment Share — Consumer drives 50.6% ($1,161,401) of revenue."),
        (CHARTS_DIR / "04_regional_profitability.png", "Chart 4: Regional Profitability — West leads ($108,418); Central lags at 7.9% margin."),
        (CHARTS_DIR / "05_discount_vs_profit.png", "Chart 5: Discount vs. Profit — Discounts >20% align with losses (r = -0.22)."),
    ]
    for i, (img_path, caption) in enumerate(chart_items):
        r_idx, c_idx = divmod(i, 2)
        cell = grid.rows[r_idx].cells[c_idx]
        p_img = cell.paragraphs[0]
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_after = Pt(1)
        p_img.add_run().add_picture(str(img_path), width=Inches(3.15))
        p_cap = cell.add_paragraph()
        p_cap.paragraph_format.space_after = Pt(2)
        rc = p_cap.add_run(caption)
        rc.font.size = Pt(7.8)
        rc.font.color.rgb = SLATE

    # 6th cell: Dashboard callout
    last_cell = grid.rows[2].cells[1]
    shade_cell(last_cell, "F8FAFC")
    p_note = last_cell.paragraphs[0]
    p_note.paragraph_format.space_before = Pt(8)
    rn1 = p_note.add_run("Interactive Executive Dashboard\n")
    rn1.bold = True
    rn1.font.size = Pt(9.5)
    rn1.font.color.rgb = NAVY
    rn2 = p_note.add_run(
        "All five charts and three KPI cards are unified below in a single-page Power BI–inspired HTML dashboard (dashboard/index.html) "
        "with interactive hover tooltips and responsive layout."
    )
    rn2.font.size = Pt(8.5)
    rn2.font.color.rgb = SLATE

    p_dash_hdr = doc.add_paragraph()
    p_dash_hdr.paragraph_format.space_before = Pt(4)
    p_dash_hdr.paragraph_format.space_after = Pt(2)
    rdh = p_dash_hdr.add_run("Executive Dashboard Snapshot (RETAIL SALES INTELLIGENCE — EXECUTIVE DASHBOARD)")
    rdh.bold = True
    rdh.font.size = Pt(9.5)
    rdh.font.color.rgb = NAVY

    p_dash = doc.add_paragraph()
    p_dash.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dash.paragraph_format.space_after = Pt(0)
    p_dash.add_run().add_picture(str(DASH_IMG), width=Inches(5.4))

    doc.add_page_break()

    # =========================================================================
    # PAGE 3 — BUSINESS INSIGHTS & CONCLUSION
    # =========================================================================
    add_heading_bar(doc, "5. Five Analytical Findings & Actionable Recommendations")

    findings = [
        (
            "1. Heavy Discounting (>20%) Erodes Profitability (Correlation vs. Causation): ",
            "Zero-discount orders (n=4,798) average +$66.90 profit, whereas orders discounted >20% (n=1,392) average -$97.24 loss (r = -0.22). "
            "While discounting strongly correlates with losses, product cost structure and category mix (e.g., low-margin Furniture) also contribute rather than discount alone. "
            "Recommendation: Cap standard promotional discounts at 20% and require manager approval for deeper markdowns."
        ),
        (
            "2. Central Region Underperforms on Margin Despite Solid Volume: ",
            "Central generates $501,240 in sales (28% higher than South's $391,722) yet delivers only $39,706 profit (7.9% margin vs. West's 14.9% and East's 13.5%). "
            "Recommendation: Audit Central region discount policies and freight/fulfillment costs to lift operating margin toward the 12.5% company average."
        ),
        (
            "3. Technology Drives Highest Revenue and Profit Efficiency: ",
            "Technology leads with $836,154 in sales (36.4% share) and $145,455 in profit (17.4% margin), whereas Furniture yields only $18,463 profit (2.5% margin) on $741,718 sales. "
            "Recommendation: Prioritize Technology cross-selling and bundle high-margin Office Supplies with Furniture to offset Furniture's thin margins."
        ),
        (
            "4. Consumer Segment Anchors Revenue Base: ",
            "Consumer accounts for 50.6% ($1,161,401) of total sales and $134,119 in profit, outperforming Corporate ($706,146; 30.7%) and Home Office ($429,372; 18.7%). "
            "Recommendation: Protect Consumer retention via loyalty perks while expanding B2B account outreach to grow the higher-margin Corporate/Home Office segments."
        ),
        (
            "5. Strong Multi-Year Growth with Predictable Q4 Holiday Peaks: ",
            "Annual sales grew +51.5% from 2015 ($483,966) to 2018 ($733,215), with November–December consistently peaking (Nov 2018 reached $118,448) and January–February dipping. "
            "Recommendation: Pre-position Technology and Office Supplies inventory ahead of Q4 and run targeted Q1 clearance bundles (<=20% discount) to smooth off-peak cash flow."
        ),
    ]
    for title_prefix, body_txt in findings:
        add_body(doc, body_txt, bold_prefix=title_prefix, size=9.2, space_after=4)

    add_heading_bar(doc, "6. Key Learning Outcomes")
    add_body(
        doc,
        "• Matched chart encodings (bar length, line slope, donut share, scatter baseline) to specific business questions.\n"
        "• Built reproducible Python pipelines (Pandas + Matplotlib) exporting 300 DPI publication-grade visuals.\n"
        "• Designed a self-contained executive HTML dashboard with interactive tooltips and verified KPI reconciliation.\n"
        "• Applied rigorous analytical discipline by distinguishing correlation from causation in discount-profit analysis.",
        size=9.2,
        space_after=4,
    )

    add_heading_bar(doc, "7. Conclusion & References")
    add_body(
        doc,
        "The Week 3 visualization and dashboard suite confirms healthy top-line growth (+51.5% over four years) alongside clear margin-optimization levers in discount governance, Central region operations, and Furniture pricing.",
        size=9.2,
        space_after=4,
    )

    p_ref1 = doc.add_paragraph()
    p_ref1.paragraph_format.space_after = Pt(2)
    r_d = p_ref1.add_run("Dataset Source: Sample Superstore Dataset (Kaggle) — ")
    r_d.font.size = Pt(8.8)
    r_d.font.color.rgb = SLATE
    add_hyperlink(p_ref1, DATASET_URL, DATASET_URL, font_size=8.8)

    p_ref2 = doc.add_paragraph()
    p_ref2.paragraph_format.space_after = Pt(0)
    r_v = p_ref2.add_run("Visualization Research: How to Choose the Right Data Visualization (Atlassian) — ")
    r_v.font.size = Pt(8.8)
    r_v.font.color.rgb = SLATE
    add_hyperlink(p_ref2, ARTICLE_URL, ARTICLE_URL, font_size=8.8)

    doc.save(OUT_DOCX)
    print(f"Saved Word report: {OUT_DOCX}")


def build_pdf() -> None:
    """Render an identical 3-page print HTML and export to PDF via headless Chrome."""
    c1 = (CHARTS_DIR / "01_sales_by_category.png").as_uri()
    c2 = (CHARTS_DIR / "02_monthly_sales_trend.png").as_uri()
    c3 = (CHARTS_DIR / "03_segment_contribution.png").as_uri()
    c4 = (CHARTS_DIR / "04_regional_profitability.png").as_uri()
    c5 = (CHARTS_DIR / "05_discount_vs_profit.png").as_uri()
    dash = DASH_IMG.as_uri()

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<style>
  @page {{ size: letter portrait; margin: 0.48in 0.52in; }}
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: "Segoe UI", Calibri, Arial, sans-serif; color: #334155; font-size: 9.6pt; line-height: 1.42; }}
  .page {{ page-break-after: always; }}
  .page:last-child {{ page-break-after: auto; }}
  h1 {{ font-size: 19pt; color: #0F172A; font-weight: 800; margin-bottom: 2px; }}
  .sub {{ font-size: 11pt; color: #2563EB; font-weight: 700; margin-bottom: 12px; }}
  h2 {{ font-size: 11.2pt; color: #0F172A; font-weight: 700; border-bottom: 2px solid #2563EB; padding-bottom: 3px; margin: 12px 0 6px; }}
  p {{ margin-bottom: 6px; }}
  table.val {{ width: 100%; border-collapse: collapse; margin: 6px 0 8px; font-size: 8.6pt; }}
  table.val th {{ background: #0F172A; color: #FFF; text-align: left; padding: 6px 8px; border: 1px solid #CBD5E1; }}
  table.val td {{ background: #F8FAFC; color: #0F172A; padding: 6px 8px; border: 1px solid #CBD5E1; }}
  .kpi-row {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; margin: 6px 0 8px; }}
  .kpi {{ background: #F1F5F9; border-radius: 6px; padding: 6px 10px; text-align: center; border-top: 3px solid #2563EB; }}
  .kpi .lbl {{ font-size: 7.5pt; font-weight: 700; color: #64748B; text-transform: uppercase; }}
  .kpi .val {{ font-size: 13pt; font-weight: 800; color: #0F172A; }}
  .chart-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 6px; margin-bottom: 6px; }}
  .chart-box {{ border: 1px solid #E2E8F0; border-radius: 6px; padding: 4px; background: #FFF; }}
  .chart-box img {{ width: 100%; max-height: 126px; object-fit: contain; display: block; }}
  .cap {{ font-size: 7.4pt; color: #475569; margin-top: 2px; }}
  .dash-box {{ border: 1px solid #CBD5E1; border-radius: 6px; padding: 3px; background: #FFF; text-align: center; }}
  .dash-box img {{ width: 78%; max-height: 330px; object-fit: contain; display: block; margin: 0 auto; }}
  .finding {{ margin-bottom: 7px; }}
  .finding strong {{ color: #0F172A; }}
  ul {{ margin-left: 16px; margin-bottom: 6px; }}
  li {{ margin-bottom: 3px; }}
  a {{ color: #2563EB; text-decoration: underline; }}
</style>
</head>
<body>
  <div class="page">
    <h1>WEEK 3: VISUALISE THE DATA</h1>
    <div class="sub">Retail Sales Analytics — Yuva Intern Data Analytics Winter Internship</div>

    <h2>1. Introduction &amp; Project Objective</h2>
    <p>Following Week 1 data cleaning and Week 2 spreadsheet formula analysis, Week 3 translates raw retail transaction records into executive-ready visual intelligence. The objective of this phase is to select appropriate chart types based on visualization best practices, generate five high-resolution analytical charts in Python, build an interactive single-page executive dashboard, and synthesize actionable business recommendations backed by validated data.</p>

    <h2>2. Dataset Overview &amp; Validation Summary</h2>
    <p>The analysis uses the cleaned Sample Superstore dataset (2015–2018) covering US retail orders across three product categories, three customer segments, and four regions. Before plotting, all records and Week 2 KPIs were independently recalculated and verified in Python:</p>
    <table class="val">
      <tr>
        <th>Validated Records &amp; Orders</th>
        <th>Date Range &amp; Schema</th>
        <th>Revenue &amp; Profit KPIs</th>
        <th>Data Quality Check</th>
      </tr>
      <tr>
        <td>9,993 rows | 5,009 unique orders | 793 customers</td>
        <td>Jan 3, 2015 – Dec 30, 2018 | 21 columns</td>
        <td>Sales: $2,296,919.49 | Profit: $286,409.08 (12.47%)</td>
        <td>0 missing values | 0 duplicates | 1,870 loss lines (18.7%)</td>
      </tr>
    </table>
    <p><strong>Reconciliation:</strong> All recalculated totals match Week 2 Excel benchmarks exactly ($2,296,919.49 Sales, $286,409.08 Profit, 12.47% Margin, and 1,870 loss-making lines), confirming zero discrepancies.</p>

    <h2>3. Chart Selection Research</h2>
    <p><strong>Reference Article:</strong> How to Choose the Right Data Visualization — Publisher: Atlassian | URL: <a href="{ARTICLE_URL}">{ARTICLE_URL}</a></p>
    <p>Selecting the right chart depends on the analytical question you want to answer. Bar charts are ideal for comparing discrete categories against a zero baseline because the human eye judges bar lengths accurately—for example, comparing total revenue across Technology, Furniture, and Office Supplies. Line charts are built for continuous time-series data, where slopes immediately reveal growth trajectories, seasonality, and turning points—such as tracking monthly retail sales from 2015 to 2018. Pie (or donut) charts show part-to-whole composition summing to 100%, but should be limited to 2–5 categories—such as illustrating how Consumer, Corporate, and Home Office segments share total revenue.</p>
  </div>

  <div class="page">
    <h2>4. Executive KPIs &amp; Five Analytical Visualizations</h2>
    <div class="kpi-row">
      <div class="kpi"><div class="lbl">Total Sales</div><div class="val">$2,296,919.49</div></div>
      <div class="kpi" style="border-top-color:#0D9488;"><div class="lbl">Total Profit</div><div class="val">$286,409.08</div></div>
      <div class="kpi" style="border-top-color:#4F46E5;"><div class="lbl">Profit Margin</div><div class="val">12.47%</div></div>
    </div>

    <div class="chart-grid">
      <div class="chart-box"><img src="{c1}" /><div class="cap"><strong>Chart 1:</strong> Technology leads category revenue at $836,154 (36.4%).</div></div>
      <div class="chart-box"><img src="{c2}" /><div class="cap"><strong>Chart 2:</strong> +51.5% growth (2015–2018); Nov 2018 peak ($118,448).</div></div>
      <div class="chart-box"><img src="{c3}" /><div class="cap"><strong>Chart 3:</strong> Consumer segment drives 50.6% ($1,161,401) of revenue.</div></div>
      <div class="chart-box"><img src="{c4}" /><div class="cap"><strong>Chart 4:</strong> West leads profit ($108,418); Central lags at 7.9% margin.</div></div>
      <div class="chart-box"><img src="{c5}" /><div class="cap"><strong>Chart 5:</strong> Discounts &gt;20% align with negative profit (r = -0.22).</div></div>
      <div class="chart-box" style="background:#F8FAFC; padding:10px; display:flex; flex-direction:column; justify-content:center;">
        <div style="font-weight:700; color:#0F172A; margin-bottom:4px;">Interactive Executive Dashboard</div>
        <div style="font-size:8.4pt; color:#475569;">All five charts and three KPI cards are unified below in a single-page Power BI–inspired HTML dashboard (<code>dashboard/index.html</code>) with interactive hover tooltips and responsive layout.</div>
      </div>
    </div>

    <div style="font-size:9pt; font-weight:700; color:#0F172A; margin-bottom:3px;">Executive Dashboard Snapshot (RETAIL SALES INTELLIGENCE — EXECUTIVE DASHBOARD)</div>
    <div class="dash-box"><img src="{dash}" /></div>
  </div>

  <div class="page">
    <h2>5. Five Analytical Findings &amp; Actionable Recommendations</h2>
    <div class="finding"><strong>1. Heavy Discounting (&gt;20%) Erodes Profitability (Correlation vs. Causation):</strong> Zero-discount orders (n=4,798) average +$66.90 profit, whereas orders discounted &gt;20% (n=1,392) average -$97.24 loss (r = -0.22). While discounting strongly correlates with losses, product cost structure and category mix (e.g., low-margin Furniture) also contribute rather than discount alone. <em>Recommendation:</em> Cap standard promotional discounts at 20% and require manager approval for deeper markdowns.</div>
    <div class="finding"><strong>2. Central Region Underperforms on Margin Despite Solid Volume:</strong> Central generates $501,240 in sales (28% higher than South's $391,722) yet delivers only $39,706 profit (7.9% margin vs. West's 14.9% and East's 13.5%). <em>Recommendation:</em> Audit Central region discount policies and freight/fulfillment costs to lift operating margin toward the 12.5% company average.</div>
    <div class="finding"><strong>3. Technology Drives Highest Revenue and Profit Efficiency:</strong> Technology leads with $836,154 in sales (36.4% share) and $145,455 in profit (17.4% margin), whereas Furniture yields only $18,463 profit (2.5% margin) on $741,718 sales. <em>Recommendation:</em> Prioritize Technology cross-selling and bundle high-margin Office Supplies with Furniture to offset Furniture's thin margins.</div>
    <div class="finding"><strong>4. Consumer Segment Anchors Revenue Base:</strong> Consumer accounts for 50.6% ($1,161,401) of total sales and $134,119 in profit, outperforming Corporate ($706,146; 30.7%) and Home Office ($429,372; 18.7%). <em>Recommendation:</em> Protect Consumer retention via loyalty perks while expanding B2B account outreach to grow higher-margin Corporate/Home Office segments.</div>
    <div class="finding"><strong>5. Strong Multi-Year Growth with Predictable Q4 Holiday Peaks:</strong> Annual sales grew +51.5% from 2015 ($483,966) to 2018 ($733,215), with November–December consistently peaking (Nov 2018 reached $118,448) and January–February dipping. <em>Recommendation:</em> Pre-position Technology and Office Supplies inventory ahead of Q4 and run targeted Q1 clearance bundles (&le;20% discount) to smooth off-peak cash flow.</div>

    <h2>6. Key Learning Outcomes</h2>
    <ul>
      <li>Matched chart encodings (bar length, line slope, donut share, scatter baseline) to specific business questions.</li>
      <li>Built reproducible Python pipelines (Pandas + Matplotlib) exporting 300 DPI publication-grade visuals.</li>
      <li>Designed a self-contained executive HTML dashboard with interactive tooltips and verified KPI reconciliation.</li>
      <li>Applied rigorous analytical discipline by distinguishing correlation from causation in discount-profit analysis.</li>
    </ul>

    <h2>7. Conclusion &amp; References</h2>
    <p>The Week 3 visualization and dashboard suite confirms healthy top-line growth (+51.5% over four years) alongside clear margin-optimization levers in discount governance, Central region operations, and Furniture pricing.</p>
    <p><strong>Dataset Source:</strong> Sample Superstore Dataset (Kaggle) — <a href="{DATASET_URL}">{DATASET_URL}</a></p>
    <p><strong>Visualization Research:</strong> How to Choose the Right Data Visualization (Atlassian) — <a href="{ARTICLE_URL}">{ARTICLE_URL}</a></p>
  </div>
</body>
</html>"""

    TMP_HTML.write_text(html, encoding="utf-8")
    chrome = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    subprocess.run(
        [
            chrome,
            "--headless=new",
            "--disable-gpu",
            "--no-pdf-header-footer",
            f"--print-to-pdf={OUT_PDF}",
            TMP_HTML.as_uri(),
        ],
        check=True,
    )
    TMP_HTML.unlink(missing_ok=True)
    print(f"Saved PDF report: {OUT_PDF}")


if __name__ == "__main__":
    build_docx()
    build_pdf()
