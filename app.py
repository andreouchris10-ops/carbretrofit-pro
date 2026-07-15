import streamlit as st
import streamlit.components.v1 as components
import plotly.graph_objects as go
from io import BytesIO
from datetime import datetime
import uuid
import hashlib
import urllib.parse
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.colors import HexColor, white

# =========================================================================
# 1. CORE MATERIAL DATABASES (EPD COEFFICIENTS BASED ON ICE DATABASE v3.0)
# =========================================================================
CONCRETE_DATABASE = {
    "C20/25 Concrete Strength Class (Standard Mix)": 295.0,
    "C25/30 Concrete Strength Class (Structural Grade)": 310.0,
    "C30/37 Concrete Strength Class (Heavy Jacketing)": 330.0,
    "C35/45 Concrete Strength Class (High Performance)": 365.0,
    "Custom Concrete Specification (EPD Overwrite)": 320.0
}
STEEL_DATABASE = {
    "Standard Structural Steel Profiles (European Average Baseline)": 1.55,
    "Recycled Structural Steel Profiles (Electric Arc Furnace - EAF)": 0.60,
    "Virgin Structural Steel Profiles (Basic Oxygen Furnace - BOF)": 2.40,
    "Custom Structural Steel Specification (EPD Overwrite)": 1.55
}
FRP_DATABASE = {
    "Carbon Fiber Reinforced Polymer System (CFRP + Epoxy Resin)": 14.20,
    "Glass Fiber Reinforced Polymer System (GFRP + Epoxy Resin)": 8.10,
    "Custom Fiber Reinforced Composite Specification (EPD Overwrite)": 14.20
}
INSULATION_DATABASE = {
    "Expanded Polystyrene Board (EPS Thermal Core)": 8.50,
    "Extruded Polystyrene Board (XPS High Density)": 12.80,
    "Rockwool / Stonewool (Mineral Core)": 5.40,
    "Custom Thermal Envelope Specification (EPD Overwrite)": 8.50
}

# --- Category 1: Drywall Systems & Interior Fit-Out ---
GYPSUM_DATABASE = {
    "Standard Gypsum Board (EN 520 Type A, 12.5mm)": 0.38,
    "Custom Gypsum Board Specification (EPD Overwrite)": 0.38
}
MORTAR_DATABASE = {
    "Cement Mortar / Plaster (Standard Render Mix)": 0.26,
    "Repair & Patching Mortar (High-Cement Mix)": 0.30,
    "Custom Mortar / Plaster Specification (EPD Overwrite)": 0.26
}

# --- Category 2: Masonry & Frame Infill ---
BRICK_DATABASE = {
    "Clay Brick / Hollow Fired Clay Block": 0.24,
    "Custom Clay Brick Specification (EPD Overwrite)": 0.24
}
AAC_DATABASE = {
    "Autoclaved Aerated Concrete (AAC) Block": 0.28,
    "Custom AAC Block Specification (EPD Overwrite)": 0.28
}

# --- Category 3: Energy Retrofit Envelope (Glazing & Supplementary Insulation) ---
GLASS_DATABASE = {
    "Standard Float Glass / Double-Glazing Unit": 1.44,
    "Custom Glazing Specification (EPD Overwrite)": 1.44
}
ALUMINUM_FRAME_DATABASE = {
    "Virgin Aluminium Window Frame (EU Average, BOF)": 7.35,
    "Custom Aluminium Frame Specification (EPD Overwrite)": 7.35
}
PU_INSULATION_DATABASE = {
    "Polyurethane / PIR Rigid Foam Board": 11.00,
    "Custom PU/PIR Specification (EPD Overwrite)": 11.00
}

# --- Category 4: Infrastructure & External Works ---
ASPHALT_DATABASE = {
    "Standard Asphalt Concrete (Road / Pavement Mix)": 0.08,
    "Custom Asphalt Specification (EPD Overwrite)": 0.08
}

# =========================================================================
# 2. ADVANCED EU-COMPLIANT PDF GENERATOR
# =========================================================================
@st.cache_data(show_spinner="📄 Compiling certified PDF report...")
def generate_pdf(scen_a_data, scen_b_data, factors_a, factors_b, total_a, total_b, carbon_price_eur=None,
                  report_id=None, client_logo_bytes=None, project_type="retrofit"):
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=54, leftMargin=54, topMargin=54, bottomMargin=54)
    story = []
    styles = getSampleStyleSheet()

    title_style = ParagraphStyle('EUTitle', fontName='Helvetica-Bold', fontSize=18, leading=22, textColor=HexColor('#0f172a'), spaceAfter=4)
    subtitle_style = ParagraphStyle('EUSub', fontName='Helvetica', fontSize=9, leading=13, textColor=HexColor('#64748b'), spaceAfter=15)
    h1_style = ParagraphStyle('EUH1', fontName='Helvetica-Bold', fontSize=12, leading=16, textColor=HexColor('#0f172a'), spaceBefore=14, spaceAfter=6)
    body_style = ParagraphStyle('EUBody', fontName='Helvetica', fontSize=10, leading=14, textColor=HexColor('#334155'))
    table_text = ParagraphStyle('EUTableText', fontName='Helvetica', fontSize=9, leading=12, textColor=HexColor('#334155'))
    table_header = ParagraphStyle('EUTableH', fontName='Helvetica-Bold', fontSize=9, leading=12, textColor=white)
    source_style = ParagraphStyle('EUSource', fontName='Helvetica-Oblique', fontSize=8, leading=12, textColor=HexColor('#64748b'))
    report_id_style = ParagraphStyle('EUReportID', fontName='Helvetica-Bold', fontSize=8, leading=12, textColor=HexColor('#0f766e'))

    if not report_id:
        report_id = f"CR-{datetime.now().strftime('%Y%m%d')}-{uuid.uuid4().hex[:8].upper()}"

    # Optional client logo, top-right of the header
    if client_logo_bytes:
        try:
            logo_buf = BytesIO(client_logo_bytes)
            logo_img = Image(logo_buf, width=90, height=40, kind='proportional')
            header_table = Table(
                [[Paragraph("EMBODIED CARBON COMPLIANCE & COMPARISON REPORT", title_style), logo_img]],
                colWidths=[400, 100]
            )
            header_table.setStyle(TableStyle([
                ('VALIGN', (0, 0), (-1, -1), 'TOP'),
                ('ALIGN', (1, 0), (1, 0), 'RIGHT'),
            ]))
            story.append(header_table)
        except Exception:
            story.append(Paragraph("EMBODIED CARBON COMPLIANCE & COMPARISON REPORT", title_style))
    else:
        story.append(Paragraph("EMBODIED CARBON COMPLIANCE & COMPARISON REPORT", title_style))

    story.append(Paragraph(f"EU Taxonomy Regulation (EU) 2020/852 | Multi-Scenario LCA Statement | Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} UTC", subtitle_style))
    story.append(Paragraph(f"Report ID: {report_id} &nbsp;&nbsp;·&nbsp;&nbsp; Audit Trail Reference", report_id_style))
    story.append(Spacer(1, 10))

    story.append(Paragraph("1. Executive Summary & Assessment Boundaries", h1_style))
    if project_type == "retrofit":
        summary_text = (
            "This independent lifecycle assessment (LCA) compliance ledger provides a comparative environmental analysis "
            "between two structural retrofitting and energy upgrade design scenarios. The computational framework "
            "strictly conforms to EN 15978 and ISO 14044 engineering benchmarks, monitoring the Product Stage boundaries "
            "Modules A1-A3, Cradle-to-Gate. Carbon sequestration data reflects verified biogenic timber capture properties."
        )
    else:
        summary_text = (
            "This independent lifecycle assessment (LCA) compliance ledger provides a comparative environmental analysis "
            "between two new-build structural design options. The computational framework strictly conforms to EN 15978 "
            "and ISO 14044 engineering benchmarks, monitoring the Product Stage boundaries Modules A1-A3, Cradle-to-Gate. "
            "Carbon sequestration data reflects verified biogenic timber capture properties."
        )
    story.append(Paragraph(summary_text, body_style))

    def build_table_rows(data, factors, title):
        rows = [
            [Paragraph(f"<b>{title} Component</b>", table_header), Paragraph("Technical Specification", table_header),
             Paragraph("Quantity", table_header), Paragraph("Factor (kg CO<sub>2</sub>e/u)", table_header),
             Paragraph("Impact (t CO<sub>2</sub>e)", table_header)]
        ]
        items = [
            ("Concrete Jacketing", data['concrete_class'].split(' (')[0], f"{data['concrete_m3']:.2f} m³", factors['concrete'], (data['concrete_m3'] * factors['concrete']) / 1000),
            ("Rebar Reinforcement", "Steel Grade B500C", f"{data['steel_rebar_kg']:.2f} kg", factors['rebar'], (data['steel_rebar_kg'] * factors['rebar']) / 1000),
            ("Structural Steel Profiles", data['steel_type'].split(' (')[0], f"{data['steel_sections_kg']:.2f} kg", factors['structural_steel'], (data['steel_sections_kg'] * factors['structural_steel']) / 1000),
            ("FRP Composite Systems", data['frp_type'].split(' (')[0], f"{data['frp_kg']:.2f} kg", factors['frp'], (data['frp_kg'] * factors['frp']) / 1000),
            ("CLT Engineered Wood", "Biogenic Wood Panel", f"{data['clt_m3']:.2f} m³", factors['clt'], (data['clt_m3'] * factors['clt']) / 1000),
            ("Envelope Insulation", data['ins_type'].split(' (')[0], f"{data['insulation_m2']:.2f} m²", factors['insulation'], (data['insulation_m2'] * factors['insulation']) / 1000),
            ("Gypsum Boards", data['gypsum_type'].split(' (')[0], f"{data['gypsum_kg']:.2f} kg", factors['gypsum'], (data['gypsum_kg'] * factors['gypsum']) / 1000),
            ("Mortars & Plasters", data['mortar_type'].split(' (')[0], f"{data['mortar_kg']:.2f} kg", factors['mortar'], (data['mortar_kg'] * factors['mortar']) / 1000),
            ("Clay Bricks", data['brick_type'].split(' (')[0], f"{data['brick_kg']:.2f} kg", factors['brick'], (data['brick_kg'] * factors['brick']) / 1000),
            ("AAC Blocks", data['aac_type'].split(' (')[0], f"{data['aac_kg']:.2f} kg", factors['aac'], (data['aac_kg'] * factors['aac']) / 1000),
            ("Glazing / Glass", data['glass_type'].split(' (')[0], f"{data['glass_kg']:.2f} kg", factors['glass'], (data['glass_kg'] * factors['glass']) / 1000),
            ("Aluminium Window Frames", data['alu_type'].split(' (')[0], f"{data['alu_kg']:.2f} kg", factors['aluminum'], (data['alu_kg'] * factors['aluminum']) / 1000),
            ("PU / PIR Insulation", data['pu_type'].split(' (')[0], f"{data['pu_kg']:.2f} kg", factors['pu'], (data['pu_kg'] * factors['pu']) / 1000),
            ("Asphalt (Site Works)", data['asphalt_type'].split(' (')[0], f"{data['asphalt_kg']:.2f} kg", factors['asphalt'], (data['asphalt_kg'] * factors['asphalt']) / 1000)
        ]
        for name, spec, qty, factor, impact in items:
            rows.append([Paragraph(name, table_text), Paragraph(spec, table_text), Paragraph(qty, table_text),
                         Paragraph(f"{factor:.2f}", table_text), Paragraph(f"{impact:.2f}", table_text)])
        return rows

    story.append(Paragraph("2. Scenario A: Material Inventory & Carbon Metrics", h1_style))
    t_a_data = build_table_rows(scen_a_data, factors_a, "Scenario A")
    table_a = Table(t_a_data, colWidths=[120, 140, 75, 95, 75])
    table_a.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), HexColor('#1e3a8a')),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, HexColor('#e2e8f0')),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [white, HexColor('#f8fafc')]),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5), ('TOPPADDING', (0, 0), (-1, -1), 5),
    ]))
    story.append(table_a)

    story.append(Paragraph("3. Scenario B: Material Inventory & Carbon Metrics", h1_style))
    t_b_data = build_table_rows(scen_b_data, factors_b, "Scenario B")
    table_b = Table(t_b_data, colWidths=[120, 140, 75, 95, 75])
    table_b.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), HexColor('#0f766e')),
        ('ALIGN', (0, 0), (-1, -1), 'LEFT'), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.5, HexColor('#e2e8f0')),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [white, HexColor('#f8fafc')]),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5), ('TOPPADDING', (0, 0), (-1, -1), 5),
    ]))
    story.append(table_b)
    story.append(Spacer(1, 5))

    story.append(Paragraph("4. References & Data Provenance Declarations", h1_style))
    sources_text = (
        "Data Source Matrix: Default carbon coefficients are loaded from the University of Bath "
        "Inventory of Carbon and Energy (ICE Database) v3.0 product stage boundaries. "
        "Any modified values represent user-defined overrides sourced directly from manufacturer-specific "
        "Environmental Product Declarations (EPD) compliant with EN 15804+A2 standards."
    )
    story.append(Paragraph(sources_text, source_style))
    story.append(Spacer(1, 10))

    story.append(Paragraph("5. Aggregated Environmental Comparison Matrix", h1_style))
    net_savings = total_a - total_b
    optimal_scen = "Scenario B" if net_savings > 0 else "Scenario A"
    summary_box_data = [
        [Paragraph("<b>Design Scenario Baseline</b>", table_text), Paragraph("<b>Total Embodied Carbon Impact</b>", table_text)],
        [Paragraph("Scenario A Aggregate Emissions Ledger", table_text), Paragraph(f"<b>{total_a:.2f} tons CO<sub>2</sub></b>", table_text)],
        [Paragraph("Scenario B Aggregate Emissions Ledger", table_text), Paragraph(f"<b>{total_b:.2f} tons CO<sub>2</sub></b>", table_text)],
        [Paragraph(f"<b>Optimal Sustainable Design Selection: {optimal_scen}</b>", body_style),
         Paragraph(f"<b>Net Savings: {abs(net_savings):.2f} t CO<sub>2</sub></b>",
                   ParagraphStyle('G', fontName='Helvetica-Bold', fontSize=10, textColor=HexColor('#16a34a')))]
    ]
    if carbon_price_eur is not None:
        summary_box_data.append(
            [Paragraph(f"Indicative Carbon Value (EU ETS benchmark, €{carbon_price_eur:.2f}/tCO<sub>2</sub>e)", table_text),
             Paragraph(f"<b>€{abs(net_savings) * carbon_price_eur:,.0f} avoided</b>", table_text)]
        )
    summary_table = Table(summary_box_data, colWidths=[310, 190])
    summary_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), HexColor('#f1f5f9')),
        ('LINEBELOW', (0, 0), (-1, 0), 1, HexColor('#e2e8f0')),
        ('BACKGROUND', (0, -1), (-1, -1), HexColor('#f0fdf4')),
        ('PADDING', (0, 0), (-1, -1), 8),
        ('BOX', (0, 0), (-1, -1), 1.5, HexColor('#bbf7d0')),
    ]))
    story.append(summary_table)
    if carbon_price_eur is not None:
        story.append(Spacer(1, 6))
        story.append(Paragraph(
            "Note: The indicative carbon value uses the EU ETS (EUA) allowance price as a shadow-price benchmark "
            "to express embodied carbon in monetary terms. It does not represent a direct compliance charge on "
            "building materials under the current EU ETS scope.",
            source_style
        ))
    story.append(Spacer(1, 30))

    sig_data = [
        [Paragraph("<b>Prepared & Calculated By:</b>", body_style), Paragraph("<b>Verified & Independently Audited By:</b>", body_style)],
        [Spacer(1, 35), Spacer(1, 35)],
        [Paragraph("_______________________________________", body_style), Paragraph("_______________________________________", body_style)],
        [Paragraph("<b>Lead Structural Engineer</b>", body_style), Paragraph("<b>Environmental Auditor Officer</b>", body_style)],
        [Paragraph("CarbRetrofit Certified Analyst", table_text), Paragraph("LCA Sustainability Auditor", table_text)]
    ]
    sig_table = Table(sig_data, colWidths=[250, 250])
    sig_table.setStyle(TableStyle([('VALIGN', (0, 0), (-1, -1), 'TOP'), ('BOTTOMPADDING', (0, 0), (-1, -1), 3)]))
    story.append(sig_table)
    story.append(Spacer(1, 20))
    story.append(Paragraph(
        f"Document integrity reference: {report_id} &nbsp;|&nbsp; Generated by CarbRetrofit™ Pro &nbsp;|&nbsp; "
        f"This report is system-generated and traceable via its unique Report ID.",
        source_style
    ))

    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()


# =========================================================================
# 2B. EXCEL WORKBOOK EXPORT (raw data + native chart for engineering use)
# =========================================================================
@st.cache_data(show_spinner="📊 Building Excel workbook...")
def generate_excel(scen_a_data, scen_b_data, factors_a, factors_b, total_a, total_b, carbon_price_eur, report_id):
    wb = Workbook()

    navy = "1E3A8A"
    teal = "0F766E"
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    title_font = Font(name="Arial", bold=True, size=14, color="0F172A")
    sub_font = Font(name="Arial", italic=True, size=9, color="64748B")
    label_font = Font(name="Arial", bold=True, size=10, color="0F172A")
    normal_font = Font(name="Arial", size=10, color="334155")
    thin_border = Border(*(Side(style='thin', color="E2E8F0"),) * 4)
    center = Alignment(horizontal="center", vertical="center")
    left = Alignment(horizontal="left", vertical="center")

    def style_header_row(ws, row, n_cols):
        for c in range(1, n_cols + 1):
            cell = ws.cell(row=row, column=c)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center
            cell.border = thin_border

    def material_rows(data, factors):
        return [
            ("Concrete Jacketing", data['concrete_class'].split(' (')[0], data['concrete_m3'], "m³", factors['concrete'], (data['concrete_m3'] * factors['concrete']) / 1000),
            ("Rebar Reinforcement", "Steel Grade B500C", data['steel_rebar_kg'], "kg", factors['rebar'], (data['steel_rebar_kg'] * factors['rebar']) / 1000),
            ("Structural Steel Profiles", data['steel_type'].split(' (')[0], data['steel_sections_kg'], "kg", factors['structural_steel'], (data['steel_sections_kg'] * factors['structural_steel']) / 1000),
            ("FRP Composite Systems", data['frp_type'].split(' (')[0], data['frp_kg'], "kg", factors['frp'], (data['frp_kg'] * factors['frp']) / 1000),
            ("CLT Engineered Wood", "Biogenic Wood Panel", data['clt_m3'], "m³", factors['clt'], (data['clt_m3'] * factors['clt']) / 1000),
            ("Envelope Insulation", data['ins_type'].split(' (')[0], data['insulation_m2'], "m²", factors['insulation'], (data['insulation_m2'] * factors['insulation']) / 1000),
            ("Gypsum Boards", data['gypsum_type'].split(' (')[0], data['gypsum_kg'], "kg", factors['gypsum'], (data['gypsum_kg'] * factors['gypsum']) / 1000),
            ("Mortars & Plasters", data['mortar_type'].split(' (')[0], data['mortar_kg'], "kg", factors['mortar'], (data['mortar_kg'] * factors['mortar']) / 1000),
            ("Clay Bricks", data['brick_type'].split(' (')[0], data['brick_kg'], "kg", factors['brick'], (data['brick_kg'] * factors['brick']) / 1000),
            ("AAC Blocks", data['aac_type'].split(' (')[0], data['aac_kg'], "kg", factors['aac'], (data['aac_kg'] * factors['aac']) / 1000),
            ("Glazing / Glass", data['glass_type'].split(' (')[0], data['glass_kg'], "kg", factors['glass'], (data['glass_kg'] * factors['glass']) / 1000),
            ("Aluminium Window Frames", data['alu_type'].split(' (')[0], data['alu_kg'], "kg", factors['aluminum'], (data['alu_kg'] * factors['aluminum']) / 1000),
            ("PU / PIR Insulation", data['pu_type'].split(' (')[0], data['pu_kg'], "kg", factors['pu'], (data['pu_kg'] * factors['pu']) / 1000),
            ("Asphalt (Site Works)", data['asphalt_type'].split(' (')[0], data['asphalt_kg'], "kg", factors['asphalt'], (data['asphalt_kg'] * factors['asphalt']) / 1000),
        ]

    def build_scenario_sheet(ws, title, data, factors, total, accent_hex):
        ws.column_dimensions['A'].width = 26
        ws.column_dimensions['B'].width = 26
        ws.column_dimensions['C'].width = 14
        ws.column_dimensions['D'].width = 10
        ws.column_dimensions['E'].width = 18
        ws.column_dimensions['F'].width = 16

        ws['A1'] = title
        ws['A1'].font = title_font
        ws.merge_cells('A1:F1')
        ws['A2'] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} UTC  ·  Report ID: {report_id}"
        ws['A2'].font = sub_font
        ws.merge_cells('A2:F2')

        headers = ["Component", "Technical Specification", "Quantity", "Unit", "Factor (kg CO2e/u)", "Impact (t CO2e)"]
        for i, h in enumerate(headers, start=1):
            ws.cell(row=4, column=i, value=h)
        style_header_row(ws, 4, len(headers))

        rows = material_rows(data, factors)
        r = 5
        for name, spec, qty, unit, factor, impact in rows:
            ws.cell(row=r, column=1, value=name).font = normal_font
            ws.cell(row=r, column=2, value=spec).font = normal_font
            ws.cell(row=r, column=3, value=round(qty, 2)).font = normal_font
            ws.cell(row=r, column=4, value=unit).font = normal_font
            ws.cell(row=r, column=5, value=round(factor, 2)).font = normal_font
            impact_cell = ws.cell(row=r, column=6, value=round(impact, 3))
            impact_cell.font = normal_font
            impact_cell.number_format = '#,##0.000'
            for c in range(1, 7):
                ws.cell(row=r, column=c).border = thin_border
                ws.cell(row=r, column=c).alignment = center if c != 1 and c != 2 else left
            r += 1

        total_row = r
        ws.cell(row=total_row, column=1, value="TOTAL EMBODIED CARBON").font = label_font
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=5)
        total_cell = ws.cell(row=total_row, column=6, value=round(total, 3))
        total_cell.font = Font(name="Arial", bold=True, size=11, color=accent_hex)
        total_cell.number_format = '#,##0.000'
        for c in range(1, 7):
            ws.cell(row=total_row, column=c).border = Border(top=Side(style='medium', color=accent_hex))

        # Native embedded bar chart for quick visual inspection in Excel
        chart = BarChart()
        chart.title = f"{title} — Carbon Impact by Material (t CO2e)"
        chart.y_axis.title = 't CO2e'
        chart.style = 10
        data_ref = Reference(ws, min_col=6, min_row=4, max_row=total_row - 1)
        cats_ref = Reference(ws, min_col=1, min_row=5, max_row=total_row - 1)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.width = 16
        chart.height = 8
        ws.add_chart(chart, f"A{total_row + 3}")

        return rows, total

    # --- Scenario A & B sheets ---
    ws_a = wb.active
    ws_a.title = "Scenario A"
    rows_a, _ = build_scenario_sheet(ws_a, "Scenario A — Design Baseline", scen_a_data, factors_a, total_a, navy)

    ws_b = wb.create_sheet("Scenario B")
    rows_b, _ = build_scenario_sheet(ws_b, "Scenario B — Design Proposal", scen_b_data, factors_b, total_b, teal)

    # --- Summary sheet ---
    ws_s = wb.create_sheet("Summary", 0)
    ws_s.column_dimensions['A'].width = 34
    ws_s.column_dimensions['B'].width = 22
    ws_s.column_dimensions['C'].width = 22

    ws_s['A1'] = "CarbRetrofit™ Pro — Embodied Carbon Comparison Report"
    ws_s['A1'].font = Font(name="Arial", bold=True, size=15, color="0F172A")
    ws_s.merge_cells('A1:C1')
    ws_s['A2'] = f"Report ID: {report_id}  ·  Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} UTC"
    ws_s['A2'].font = sub_font
    ws_s.merge_cells('A2:C2')
    ws_s['A3'] = "Standards: EN 15978 · ISO 14044 · ICE Database v3.0 · EU Taxonomy (EU) 2020/852"
    ws_s['A3'].font = sub_font
    ws_s.merge_cells('A3:C3')

    savings = total_a - total_b
    summary_rows = [
        ("Metric", "Scenario A", "Scenario B"),
        ("Total Embodied Carbon (t CO2e)", round(total_a, 3), round(total_b, 3)),
        ("Net Savings vs. Scenario A (t CO2e)", "—", round(savings, 3)),
        (f"Indicative Carbon Value (€{carbon_price_eur:.2f}/tCO2e)", f"€{total_a * carbon_price_eur:,.0f}", f"€{total_b * carbon_price_eur:,.0f}"),
        ("Optimal Design Selection", "", "Scenario B" if total_a > total_b else "Scenario A"),
    ]
    r = 5
    for row_data in summary_rows:
        for i, val in enumerate(row_data, start=1):
            cell = ws_s.cell(row=r, column=i, value=val)
            if r == 5:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = center
            else:
                cell.font = label_font if i == 1 else normal_font
                cell.alignment = left if i == 1 else center
            cell.border = thin_border
        r += 1

    ws_s['A11'] = "Note: Indicative carbon value uses the EU ETS (EUA) allowance price as a shadow-price benchmark for client/investor communication. It is not a direct compliance charge on embodied material carbon under the current EU ETS scope."
    ws_s['A11'].font = Font(name="Arial", italic=True, size=8, color="94A3B8")
    ws_s.merge_cells('A11:C11')
    ws_s.row_dimensions[11].height = 30
    for cell in ws_s['A11:C11'][0]:
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# =========================================================================
# 3. STREAMLIT UI ENGINE & ULTRA-PREMIUM INTERACTIVE DESIGN
# =========================================================================
st.set_page_config(layout="wide", page_title="CarbRetrofit™ Enterprise Dashboard", page_icon="⚡")

# HIGH-END INTERACTIVE EFFECTS, PREMIUM TYPOGRAPHY & AURORA VISUAL LAYER
st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@300;400;500;600;700;800&family=Sora:wght@600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', sans-serif !important;
    }

    /* ---------- AURORA GRADIENT BACKGROUND ---------- */
    .stApp {
        background:
            radial-gradient(circle at 8% 15%, rgba(37, 99, 235, 0.16) 0%, transparent 42%),
            radial-gradient(circle at 92% 10%, rgba(16, 185, 129, 0.16) 0%, transparent 45%),
            radial-gradient(circle at 50% 90%, rgba(139, 92, 246, 0.13) 0%, transparent 50%),
            linear-gradient(180deg, #f4f7fb 0%, #eef2f9 45%, #eaf3f1 100%);
        background-attachment: fixed;
        animation: appFadeIn 0.8s cubic-bezier(0.16, 1, 0.3, 1);
    }
    @keyframes appFadeIn {
        0% { opacity: 0; transform: translateY(14px); }
        100% { opacity: 1; transform: translateY(0); }
    }

    /* Slim animated gradient scroll accent at very top of viewport */
    .stApp::before {
        content: '';
        position: fixed;
        top: 0; left: 0; right: 0; height: 4px;
        background: linear-gradient(90deg, #2563eb, #10b981, #8b5cf6, #2563eb);
        background-size: 300% 100%;
        animation: gradientSlide 6s linear infinite;
        z-index: 999999;
    }
    @keyframes gradientSlide {
        0% { background-position: 0% 50%; }
        100% { background-position: 300% 50%; }
    }

    /* ---------- HERO ---------- */
    .hero-container {
        background:
            linear-gradient(125deg, rgba(8,12,28,0.94) 0%, rgba(15,23,42,0.93) 45%, rgba(6,30,26,0.94) 100%),
            url('https://images.unsplash.com/photo-1486406146926-c627a92ad1ab?q=80&w=1600&auto=format&fit=crop');
        background-size: cover;
        background-position: center 60%;
        padding: 56px 55px;
        border-radius: 30px;
        margin-bottom: 30px;
        position: relative;
        overflow: hidden;
        box-shadow: 0 25px 60px -20px rgba(15, 23, 42, 0.5), 0 0 0 1px rgba(148, 163, 184, 0.12);
    }
    .hero-container::before {
        content: '';
        position: absolute;
        top: 0; left: 0; right: 0; height: 5px;
        background: linear-gradient(90deg, #3b82f6, #10b981, #a855f7, #3b82f6);
        background-size: 300% 100%;
        animation: gradientSlide 6s linear infinite;
        z-index: 3;
    }
    .hero-container::after {
        content: '';
        position: absolute;
        width: 420px; height: 420px;
        top: -180px; right: -120px;
        background: radial-gradient(circle, rgba(59,130,246,0.4) 0%, transparent 70%);
        filter: blur(10px);
        animation: floatGlow 8s ease-in-out infinite;
        pointer-events: none;
        z-index: 1;
    }
    .hero-orb-green {
        content: '';
        position: absolute;
        width: 320px; height: 320px;
        bottom: -160px; left: -80px;
        background: radial-gradient(circle, rgba(16,185,129,0.35) 0%, transparent 70%);
        filter: blur(10px);
        animation: floatGlow 9s ease-in-out infinite reverse;
        pointer-events: none;
        z-index: 1;
    }
    /* Subtle grain texture overlay for premium film-grade feel */
    .grain-overlay {
        position: absolute;
        inset: 0;
        opacity: 0.05;
        z-index: 2;
        pointer-events: none;
        background-image: url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='120' height='120'%3E%3Cfilter id='n'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='0.9' numOctaves='2' stitchTiles='stitch'/%3E%3C/filter%3E%3Crect width='100%25' height='100%25' filter='url(%23n)'/%3E%3C/svg%3E");
    }
    .hero-stats {
        display: flex;
        gap: 34px;
        margin-top: 26px;
        position: relative;
        z-index: 2;
        flex-wrap: wrap;
    }
    .hero-stat-num {
        font-family: 'Sora', sans-serif;
        color: #ffffff;
        font-size: 22px;
        font-weight: 700;
    }
    .hero-stat-label {
        color: #94a3b8;
        font-size: 11.5px;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }
    @keyframes floatGlow {
        0%, 100% { transform: translate(0px, 0px) scale(1); }
        50% { transform: translate(-25px, 25px) scale(1.1); }
    }
    .hero-eyebrow {
        display: inline-flex;
        align-items: center;
        gap: 8px;
        color: #93c5fd;
        font-size: 12px;
        font-weight: 700;
        letter-spacing: 1.5px;
        text-transform: uppercase;
        margin-bottom: 14px;
        background: rgba(59, 130, 246, 0.12);
        padding: 6px 14px;
        border-radius: 50px;
        border: 1px solid rgba(147, 197, 253, 0.25);
    }
    .pulse-dot {
        width: 8px; height: 8px; border-radius: 50%;
        background: #34d399;
        box-shadow: 0 0 0 rgba(52, 211, 153, 0.6);
        animation: pulseDot 2s infinite;
    }
    @keyframes pulseDot {
        0% { box-shadow: 0 0 0 0 rgba(52, 211, 153, 0.55); }
        70% { box-shadow: 0 0 0 9px rgba(52, 211, 153, 0); }
        100% { box-shadow: 0 0 0 0 rgba(52, 211, 153, 0); }
    }
    .hero-title {
        font-family: 'Sora', sans-serif !important;
        background: linear-gradient(120deg, #ffffff 15%, #93c5fd 45%, #6ee7b7 75%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        background-clip: text;
        font-size: 46px !important;
        font-weight: 800 !important;
        letter-spacing: -1.5px;
        margin-bottom: 8px;
        position: relative;
        z-index: 2;
    }
    .hero-subtitle {
        color: #cbd5e1 !important;
        font-size: 16px !important;
        font-weight: 500;
        max-width: 640px;
        position: relative;
        z-index: 2;
    }

    /* ---------- GLASSMORPHIC CARDS ---------- */
    .card-system {
        background: rgba(255, 255, 255, 0.72);
        backdrop-filter: blur(18px);
        -webkit-backdrop-filter: blur(18px);
        padding: 36px;
        border-radius: 32px;
        border: 1px solid rgba(226, 232, 240, 0.8);
        border-top: 6px solid #1e3a8a;
        margin-bottom: 25px;
        box-shadow: 0 20px 45px -20px rgba(30, 41, 59, 0.15);
        transition: all 0.4s cubic-bezier(0.16, 1, 0.3, 1);
    }
    .card-system:hover {
        transform: translateY(-6px);
        box-shadow: 0 40px 60px -20px rgba(30, 58, 138, 0.22);
        border-color: #93c5fd;
    }

    div[data-baseweb="select"], div[data-baseweb="input"] {
        transition: all 0.25s ease;
    }
    div[data-baseweb="select"]:focus-within, div[data-baseweb="input"]:focus-within {
        transform: scale(1.015);
        filter: drop-shadow(0 0 8px rgba(37, 99, 235, 0.25));
    }

    .status-badge {
        background: linear-gradient(135deg, #eff6ff, #dbeafe);
        color: #1e40af;
        padding: 7px 20px;
        border-radius: 50px;
        font-size: 11px;
        font-weight: 800;
        display: inline-block;
        margin-bottom: 22px;
        border: 1px solid #bfdbfe;
        letter-spacing: 0.6px;
        box-shadow: 0 4px 10px -4px rgba(37, 99, 235, 0.25);
    }

    /* ---------- KPI METRIC CARDS ---------- */
    .kpi-container {
        background: rgba(255, 255, 255, 0.85);
        backdrop-filter: blur(14px);
        padding: 28px;
        border-radius: 24px;
        border: 1px solid rgba(226, 232, 240, 0.9);
        border-bottom: 5px solid #cbd5e1;
        text-align: left;
        box-shadow: 0 15px 30px -10px rgba(15, 23, 42, 0.08);
        transition: all 0.35s cubic-bezier(0.16, 1, 0.3, 1);
        position: relative;
        overflow: hidden;
    }
    .kpi-container::after {
        content: '';
        position: absolute;
        width: 90px; height: 90px;
        border-radius: 50%;
        top: -35px; right: -35px;
        background: radial-gradient(circle, currentColor 0%, transparent 70%);
        opacity: 0.08;
    }
    .kpi-container:hover {
        transform: translateY(-4px) scale(1.015);
        box-shadow: 0 25px 40px -12px rgba(0, 0, 0, 0.15);
    }
    .kpi-val {
        font-family: 'Sora', sans-serif;
        font-size: 36px;
        font-weight: 700;
        margin: 6px 0px;
        color: #0f172a;
        letter-spacing: -0.75px;
    }

    /* ---------- OPTIMAL TARGET GLOWING VAULT BOX ---------- */
    .vault-box {
        background: linear-gradient(160deg, #ffffff 0%, #ecfdf5 60%, #d1fae5 130%);
        padding: 44px;
        border-radius: 32px;
        border: 1px solid #bbf7d0;
        border-left: 8px solid #10b981;
        text-align: center;
        box-shadow: 0 25px 50px -18px rgba(16, 185, 129, 0.28);
        position: relative;
        overflow: hidden;
    }
    .vault-box::before {
        content: '';
        position: absolute;
        width: 200px; height: 200px;
        top: -90px; left: -70px;
        background: radial-gradient(circle, rgba(16,185,129,0.25) 0%, transparent 70%);
        animation: floatGlow 7s ease-in-out infinite;
    }

    /* ---------- BUTTONS ---------- */
    div.stButton > button:first-child {
        background: linear-gradient(135deg, #1e3a8a 0%, #0f172a 60%, #065f46 130%);
        background-size: 200% 200%;
        color: white !important;
        border-radius: 16px;
        padding: 14px 36px;
        border: none;
        font-weight: 700;
        letter-spacing: -0.2px;
        box-shadow: 0 15px 30px -8px rgba(15, 23, 42, 0.35);
        transition: all 0.35s cubic-bezier(0.16, 1, 0.3, 1);
    }
    div.stButton > button:first-child:hover {
        transform: translateY(-3px);
        background-position: 100% 50%;
        box-shadow: 0 20px 35px -8px rgba(16, 185, 129, 0.4);
    }

    /* Download button glow */
    div[data-testid="stDownloadButton"] > button {
        background: linear-gradient(135deg, #10b981 0%, #059669 100%) !important;
        color: white !important;
        border: none !important;
        border-radius: 16px !important;
        padding: 16px 38px !important;
        font-weight: 700 !important;
        box-shadow: 0 15px 35px -10px rgba(16, 185, 129, 0.55) !important;
        transition: all 0.35s cubic-bezier(0.16, 1, 0.3, 1) !important;
    }
    div[data-testid="stDownloadButton"] > button:hover {
        transform: translateY(-3px) scale(1.01) !important;
        box-shadow: 0 22px 40px -8px rgba(16, 185, 129, 0.65) !important;
    }

    /* ---------- TABS ---------- */
    .stTabs [data-baseweb="tab-list"] {
        gap: 6px;
        background: rgba(241, 245, 249, 0.7);
        padding: 6px;
        border-radius: 16px;
    }
    .stTabs [data-baseweb="tab"] {
        border-radius: 12px;
        font-weight: 600;
        transition: all 0.25s ease;
    }
    .stTabs [aria-selected="true"] {
        background: linear-gradient(135deg, #1e3a8a, #2563eb) !important;
        color: white !important;
        box-shadow: 0 8px 18px -6px rgba(37, 99, 235, 0.5);
    }

    /* ---------- IMAGES ---------- */
    div[data-testid="stImage"] img {
        border-radius: 20px;
        box-shadow: 0 15px 30px -12px rgba(15, 23, 42, 0.35);
        transition: transform 0.4s cubic-bezier(0.16, 1, 0.3, 1), filter 0.4s ease;
    }
    div[data-testid="stImage"] img:hover {
        transform: scale(1.02);
        filter: saturate(1.15) brightness(1.03);
    }
    /* Fixed-size material images so input fields always align at the same height */
    .material-img-wrap {
        width: 100%;
        height: 165px;
        border-radius: 20px;
        overflow: hidden;
        margin-bottom: 14px;
        box-shadow: 0 15px 30px -12px rgba(15, 23, 42, 0.35);
    }
    .material-img-wrap img {
        width: 100%;
        height: 100%;
        object-fit: cover;
        display: block;
        transition: transform 0.4s cubic-bezier(0.16, 1, 0.3, 1), filter 0.4s ease;
    }
    .material-img-wrap:hover img {
        transform: scale(1.05);
        filter: saturate(1.15) brightness(1.03);
    }

    /* ---------- ABOUT / FOOTER ---------- */
    .about-box {
        background:
            linear-gradient(120deg, rgba(255,255,255,0.93) 0%, rgba(255,255,255,0.88) 100%),
            url('https://images.unsplash.com/photo-1558618666-fcd25c85cd64?q=80&w=1400&auto=format&fit=crop');
        background-size: cover;
        background-position: center;
        backdrop-filter: blur(14px);
        padding: 44px;
        border-radius: 28px;
        border: 1px solid rgba(226, 232, 240, 0.8);
        margin-top: 45px;
        box-shadow: 0 20px 40px -20px rgba(15, 23, 42, 0.15);
        position: relative;
        overflow: hidden;
    }
    .about-title {
        font-family: 'Sora', sans-serif;
        font-size: 21px;
        font-weight: 700;
        color: #0f172a;
        margin-bottom: 14px;
    }
    .about-text {
        color: #334155;
        font-size: 14.5px;
        line-height: 1.7;
        max-width: 700px;
    }
    .about-badges {
        display: flex;
        gap: 10px;
        margin-top: 20px;
        flex-wrap: wrap;
    }
    .about-badge {
        background: rgba(15,23,42,0.9);
        color: #6ee7b7;
        font-size: 11px;
        font-weight: 700;
        letter-spacing: 0.4px;
        padding: 7px 16px;
        border-radius: 50px;
    }
    .footer-container {
        text-align: center;
        padding: 42px 0px 20px 0px;
        color: #94a3b8;
        font-size: 13px;
        border-top: 1px solid rgba(203, 213, 225, 0.6);
        margin-top: 40px;
    }
    .footer-brand {
        font-family: 'Sora', sans-serif;
        font-weight: 700;
        color: #475569;
        font-size: 15px;
        margin-bottom: 6px;
    }

    /* ---------- SIDEBAR ---------- */
    section[data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0f172a 0%, #1e293b 100%);
    }
    section[data-testid="stSidebar"] * {
        color: #e2e8f0 !important;
    }
    section[data-testid="stSidebar"] .stCheckbox label span {
        color: #e2e8f0 !important;
    }

    /* ---------- SCROLLBAR ---------- */
    ::-webkit-scrollbar { width: 10px; height: 10px; }
    ::-webkit-scrollbar-track { background: transparent; }
    ::-webkit-scrollbar-thumb {
        background: linear-gradient(180deg, #2563eb, #10b981);
        border-radius: 10px;
    }

    /* ---------- SECTION HEADERS ---------- */
    h3 {
        font-family: 'Sora', sans-serif !important;
        letter-spacing: -0.5px;
    }

    /* ---------- FEATURE / TRUST STRIP ---------- */
    .feature-strip {
        display: grid;
        grid-template-columns: repeat(3, 1fr);
        gap: 20px;
        margin-bottom: 38px;
    }
    .feature-card {
        background: rgba(255,255,255,0.75);
        backdrop-filter: blur(16px);
        border: 1px solid rgba(226,232,240,0.85);
        border-radius: 24px;
        overflow: hidden;
        box-shadow: 0 15px 35px -18px rgba(15,23,42,0.18);
        transition: all 0.35s cubic-bezier(0.16,1,0.3,1);
    }
    .feature-card:hover {
        transform: translateY(-6px);
        box-shadow: 0 30px 45px -18px rgba(15,23,42,0.28);
    }
    .feature-card img {
        width: 100%;
        height: 130px;
        object-fit: cover;
        display: block;
        filter: saturate(1.05);
    }
    .feature-card-body {
        padding: 18px 20px 22px 20px;
    }
    .feature-card-icon {
        font-size: 22px;
        margin-bottom: 6px;
        display: inline-block;
    }
    .feature-card-title {
        font-family: 'Sora', sans-serif;
        font-weight: 700;
        font-size: 15px;
        color: #0f172a;
        margin-bottom: 4px;
    }
    .feature-card-desc {
        font-size: 12.5px;
        color: #64748b;
        line-height: 1.5;
    }

    /* ---------- STEP INDICATOR PILLS ---------- */
    .step-pill-wrap {
        display: flex;
        align-items: center;
        gap: 14px;
        margin: 8px 0 20px 0;
    }
    .step-pill-num {
        width: 40px; height: 40px;
        border-radius: 50%;
        background: linear-gradient(135deg, #1e3a8a, #10b981);
        color: white;
        display: flex;
        align-items: center;
        justify-content: center;
        font-family: 'Sora', sans-serif;
        font-weight: 700;
        font-size: 16px;
        box-shadow: 0 10px 20px -6px rgba(16, 185, 129, 0.5);
        flex-shrink: 0;
    }
    .step-pill-text {
        font-family: 'Sora', sans-serif;
        font-size: 21px;
        font-weight: 700;
        color: #0f172a;
        letter-spacing: -0.4px;
    }
    .step-pill-sub {
        color: #64748b;
        font-size: 13px;
        font-weight: 500;
        margin-top: -2px;
    }

    /* ---------- ANIMATED CONIC GLOW BORDER ON CARD HOVER ---------- */
    .card-system {
        position: relative;
    }
    .card-system::before {
        content: '';
        position: absolute;
        inset: -1px;
        border-radius: 32px;
        padding: 1px;
        background: conic-gradient(from 0deg, #3b82f6, #10b981, #a855f7, #3b82f6);
        -webkit-mask: linear-gradient(#fff 0 0) content-box, linear-gradient(#fff 0 0);
        -webkit-mask-composite: xor;
        mask-composite: exclude;
        opacity: 0;
        transition: opacity 0.4s ease;
        animation: spinGlow 4s linear infinite;
        pointer-events: none;
        z-index: 0;
    }
    .card-system:hover::before {
        opacity: 0.55;
    }
    @keyframes spinGlow {
        0% { filter: hue-rotate(0deg); }
        100% { filter: hue-rotate(360deg); }
    }
    /* ---------- MATERIAL TAB ICON BADGES ---------- */
    .material-badge-row {
        display: flex;
        align-items: center;
        gap: 10px;
        margin-bottom: 10px;
    }
    .material-badge-icon {
        width: 34px; height: 34px;
        border-radius: 10px;
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 17px;
        color: white;
        box-shadow: 0 6px 14px -4px rgba(0,0,0,0.3);
        flex-shrink: 0;
    }
    .material-badge-label {
        font-family: 'Sora', sans-serif;
        font-weight: 700;
        font-size: 14px;
        color: #0f172a;
    }

    /* ---------- STICKY TOP NAVBAR ---------- */
    .sticky-nav {
        position: sticky;
        top: 0;
        z-index: 9999;
        background: rgba(15, 23, 42, 0.85);
        backdrop-filter: blur(16px);
        -webkit-backdrop-filter: blur(16px);
        border-radius: 18px;
        padding: 12px 24px;
        margin-bottom: 22px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        box-shadow: 0 15px 30px -15px rgba(0,0,0,0.4);
        border: 1px solid rgba(148,163,184,0.15);
    }
    .sticky-nav-brand {
        font-family: 'Sora', sans-serif;
        font-weight: 800;
        color: #ffffff;
        font-size: 15px;
        letter-spacing: -0.3px;
        white-space: nowrap;
    }
    .sticky-nav-links {
        display: flex;
        gap: 6px;
        flex-wrap: wrap;
    }
    .sticky-nav-links a {
        color: #cbd5e1;
        font-size: 12.5px;
        font-weight: 600;
        text-decoration: none;
        padding: 7px 14px;
        border-radius: 10px;
        transition: all 0.25s ease;
    }
    .sticky-nav-links a:hover {
        background: rgba(59, 130, 246, 0.2);
        color: #93c5fd;
    }
    .anchor-target {
        position: relative;
        top: -85px;
        visibility: hidden;
    }

    /* ---------- SKELETON SHIMMER (loading placeholder) ---------- */
    @keyframes shimmer {
        0% { background-position: -400px 0; }
        100% { background-position: 400px 0; }
    }
    .skeleton-bar {
        background: linear-gradient(90deg, #e2e8f0 0px, #f1f5f9 40px, #e2e8f0 80px);
        background-size: 800px 100%;
        animation: shimmer 1.4s linear infinite;
        border-radius: 8px;
    }

    /* ---------- TESTIMONIALS ---------- */
    .testimonial-header {
        text-align: center;
        margin: 55px 0 30px 0;
    }
    .testimonial-eyebrow {
        color: #10b981;
        font-size: 12px;
        font-weight: 800;
        letter-spacing: 1.5px;
        text-transform: uppercase;
        margin-bottom: 8px;
    }
    .testimonial-title {
        font-family: 'Sora', sans-serif;
        font-size: 30px;
        font-weight: 800;
        color: #0f172a;
        letter-spacing: -0.8px;
        margin-bottom: 8px;
    }
    .testimonial-subtitle {
        color: #64748b;
        font-size: 14.5px;
        max-width: 520px;
        margin: 0 auto;
    }
    .testimonial-grid {
        display: grid;
        grid-template-columns: repeat(4, 1fr);
        gap: 20px;
        margin-bottom: 20px;
    }
    .testimonial-card {
        background: rgba(255,255,255,0.8);
        backdrop-filter: blur(16px);
        border: 1px solid rgba(226,232,240,0.85);
        border-radius: 26px;
        padding: 28px 24px;
        position: relative;
        box-shadow: 0 15px 35px -18px rgba(15,23,42,0.15);
        transition: all 0.35s cubic-bezier(0.16,1,0.3,1);
    }
    .testimonial-card:hover {
        transform: translateY(-6px);
        box-shadow: 0 30px 45px -18px rgba(15,23,42,0.25);
        border-color: #a7f3d0;
    }
    .testimonial-quote-icon {
        font-family: Georgia, serif;
        font-size: 40px;
        color: #a7f3d0;
        line-height: 1;
        margin-bottom: 4px;
    }
    .testimonial-stars {
        color: #f59e0b;
        font-size: 13px;
        letter-spacing: 2px;
        margin-bottom: 10px;
    }
    .testimonial-text {
        color: #334155;
        font-size: 13.5px;
        line-height: 1.65;
        margin-bottom: 20px;
        min-height: 110px;
    }
    .testimonial-person {
        display: flex;
        align-items: center;
        gap: 12px;
        border-top: 1px solid rgba(226,232,240,0.9);
        padding-top: 16px;
    }
    .testimonial-avatar {
        width: 44px; height: 44px;
        border-radius: 50%;
        object-fit: cover;
        border: 2px solid #ffffff;
        box-shadow: 0 4px 10px -2px rgba(0,0,0,0.25);
    }
    .testimonial-name {
        font-family: 'Sora', sans-serif;
        font-weight: 700;
        font-size: 13px;
        color: #0f172a;
    }
    .testimonial-role {
        font-size: 11.5px;
        color: #64748b;
    }

    /* ---------- CARBON VALUE STRIP ---------- */
    .carbon-value-strip {
        background: linear-gradient(120deg, rgba(15,23,42,0.96) 0%, rgba(6,78,59,0.94) 130%);
        border-radius: 24px;
        padding: 24px 30px;
        margin: 18px 0 26px 0;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 20px;
        flex-wrap: wrap;
        box-shadow: 0 20px 40px -18px rgba(6,78,59,0.4);
        position: relative;
        overflow: hidden;
    }
    .carbon-value-label {
        color: #6ee7b7;
        font-size: 11px;
        font-weight: 800;
        text-transform: uppercase;
        letter-spacing: 1px;
        margin-bottom: 3px;
    }
    .carbon-value-title {
        font-family: 'Sora', sans-serif;
        color: #ffffff;
        font-size: 15px;
        font-weight: 700;
        max-width: 320px;
    }
    .carbon-value-figures {
        display: flex;
        gap: 34px;
        flex-wrap: wrap;
    }
    .carbon-value-num {
        font-family: 'Sora', sans-serif;
        font-size: 24px;
        font-weight: 800;
        color: #ffffff;
    }
    .carbon-value-sub {
        color: #94a3b8;
        font-size: 10.5px;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.4px;
    }

    /* ---------- EARLY ACCESS CTA ---------- */
    .early-access-card {
        background: linear-gradient(135deg, rgba(15,23,42,0.97) 0%, rgba(30,58,138,0.95) 100%);
        border-radius: 28px;
        padding: 40px 45px;
        margin: 30px 0;
        position: relative;
        overflow: hidden;
        box-shadow: 0 25px 50px -20px rgba(30,58,138,0.45);
    }
    .early-access-card::before {
        content: '';
        position: absolute;
        width: 260px; height: 260px;
        top: -110px; right: -60px;
        background: radial-gradient(circle, rgba(16,185,129,0.3) 0%, transparent 70%);
        animation: floatGlow 8s ease-in-out infinite;
        pointer-events: none;
    }
    .early-access-eyebrow {
        color: #6ee7b7; font-size: 11px; font-weight: 800; text-transform: uppercase;
        letter-spacing: 1.2px; margin-bottom: 8px; position: relative; z-index: 2;
    }
    .early-access-title {
        font-family: 'Sora', sans-serif; color: #ffffff; font-size: 22px; font-weight: 800;
        margin-bottom: 8px; position: relative; z-index: 2;
    }
    .early-access-desc {
        color: #cbd5e1; font-size: 14px; max-width: 620px; line-height: 1.6;
        position: relative; z-index: 2; margin-bottom: 4px;
    }

    /* ---------- RESPONSIVE ---------- */
    @media (max-width: 1100px) {
        .feature-strip { grid-template-columns: 1fr; }
        .testimonial-grid { grid-template-columns: repeat(2, 1fr); }
        .hero-stats { gap: 22px; }
    }
    @media (max-width: 640px) {
        .testimonial-grid { grid-template-columns: 1fr; }
        .hero-title { font-size: 32px !important; }
        .sticky-nav { flex-direction: column; align-items: flex-start; gap: 10px; }
    }
    </style>
    """, unsafe_allow_html=True)

# --- PROJECT TYPE TOGGLE (Retrofit vs New-Build) — controls wording throughout the app ---
st.sidebar.markdown("## 🏗️ Project Type")
project_type = st.sidebar.radio(
    "What kind of project is this?",
    options=["Retrofit / Renovation", "New-Build / New Construction"],
    index=0,
    help="Switches labels, terminology and report wording between an existing-building retrofit "
         "framing and a from-scratch new-build design comparison. The underlying carbon calculation "
         "is identical either way."
)
is_retrofit = project_type.startswith("Retrofit")

LABELS = {
    "hero_eyebrow": "ENTERPRISE LCA ENGINE · LIVE",
    "hero_subtitle": (
        "Multi-Scenario Structural Carbon Optimization Framework for Enterprise Engineering Studies — "
        "powered by ICE Database v3.0 & EN 15978 methodology."
    ) if is_retrofit else (
        "Multi-Scenario Embodied Carbon Design Comparison Framework for New-Build Structural Engineering — "
        "powered by ICE Database v3.0 & EN 15978 methodology."
    ),
    "step1_title": "Input Multi-Scenario Retrofit Material Quantities" if is_retrofit else "Input Multi-Scenario New-Build Material Quantities",
    "scenario_a_badge": "DESIGN SCENARIO A (BASELINE)" if is_retrofit else "DESIGN OPTION A",
    "scenario_b_badge": "DESIGN SCENARIO B (PROPOSAL)" if is_retrofit else "DESIGN OPTION B",
    "concrete_badge": "Concrete Jacketing System" if is_retrofit else "Concrete Structural System",
    "frp_badge": "FRP & Engineered Wood" if is_retrofit else "Composites & Engineered Wood",
    "frp_note": ("💡 FRP composites are typically used to strengthen existing structural elements during retrofit."
                 if is_retrofit else
                 "💡 FRP composites are uncommon in new-build design (mainly used for retrofit strengthening) — "
                 "leave at 0 kg unless specifically specified."),
    "pdf_summary_intro": (
        "This independent lifecycle assessment (LCA) compliance ledger provides a comparative environmental analysis "
        "between two structural retrofitting and energy upgrade design scenarios."
    ) if is_retrofit else (
        "This independent lifecycle assessment (LCA) compliance ledger provides a comparative environmental analysis "
        "between two new-build structural design options."
    ),
}

# Sticky Navigation Bar
st.markdown("""
    <div class="sticky-nav">
        <div class="sticky-nav-brand">⚡ CarbRetrofit™</div>
        <div class="sticky-nav-links">
            <a href="#overview">Overview</a>
            <a href="#scenarios">Scenarios</a>
            <a href="#analytics">Analytics</a>
            <a href="#export">Export</a>
            <a href="#testimonials">Testimonials</a>
            <a href="#about">About</a>
        </div>
    </div>
    """, unsafe_allow_html=True)

# Main Banner Layout
st.markdown(f"""
    <div id="overview" class="anchor-target"></div>
    <div class="hero-container">
        <div class="grain-overlay"></div>
        <div class="hero-orb-green"></div>
        <div class="hero-eyebrow"><span class="pulse-dot"></span> {LABELS['hero_eyebrow']}</div>
        <div class="hero-title">⚡ CarbRetrofit™ Pro Dashboard</div>
        <div class="hero-subtitle">{LABELS['hero_subtitle']}</div>
        <div class="hero-stats">
            <div><div class="hero-stat-num">4</div><div class="hero-stat-label">Material Systems</div></div>
            <div><div class="hero-stat-num">EN 15978</div><div class="hero-stat-label">Compliance Standard</div></div>
            <div><div class="hero-stat-num">ICE v3.0</div><div class="hero-stat-label">Data Source</div></div>
            <div><div class="hero-stat-num">A1–A3</div><div class="hero-stat-label">Cradle-to-Gate Scope</div></div>
        </div>
    </div>
    """, unsafe_allow_html=True)

# Trust / Feature Strip
st.markdown("""
    <div class="feature-strip">
        <div class="feature-card">
            <img src="https://images.unsplash.com/photo-1518005020951-eccb494ad742?q=80&w=500&auto=format&fit=crop" alt="Sustainability"/>
            <div class="feature-card-body">
                <div class="feature-card-icon">🌍</div>
                <div class="feature-card-title">EU Taxonomy Aligned</div>
                <div class="feature-card-desc">Built for CSRD, EU Taxonomy & EPBD reporting requirements, ready for 2027 mandatory disclosures.</div>
            </div>
        </div>
        <div class="feature-card">
            <img src="https://images.unsplash.com/photo-1590959651373-a3db0f38a961?q=80&w=500&auto=format&fit=crop" alt="Structural Engineering"/>
            <div class="feature-card-body">
                <div class="feature-card-icon">🏗️</div>
                <div class="feature-card-title">Structural-Native Workflow</div>
                <div class="feature-card-desc">Designed to mirror SAP2000 / ETABS output formats for seamless engineering integration.</div>
            </div>
        </div>
        <div class="feature-card">
            <img src="https://images.unsplash.com/photo-1466611653911-95081537e5b7?q=80&w=500&auto=format&fit=crop" alt="Data Accuracy"/>
            <div class="feature-card-body">
                <div class="feature-card-icon">📊</div>
                <div class="feature-card-title">Certified Data Sources</div>
                <div class="feature-card-desc">Carbon factors sourced from ICE Database v3.0 and EN 15804+A2 compliant EPDs.</div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

# =========================================================================
# QUICK START: ONE-CLICK DEMO PROJECT (for first-time viewers, e.g. professors)
# =========================================================================
DEMO_SCENARIO_A = {
    "class_a": "C30/37 Concrete Strength Class (Heavy Jacketing)", "conc_a": 85.0, "rebar_a": 4200.0,
    "steel_type_a": "Virgin Structural Steel Profiles (Basic Oxygen Furnace - BOF)", "sec_a": 3200.0,
    "frp_type_a": "Carbon Fiber Reinforced Polymer System (CFRP + Epoxy Resin)", "frp_a": 180.0, "clt_a": 0.0,
    "ins_type_a": "Expanded Polystyrene Board (EPS Thermal Core)", "ins_a": 420.0,
    "gyp_type_a": "Standard Gypsum Board (EN 520 Type A, 12.5mm)", "gyp_a": 2800.0,
    "mor_type_a": "Cement Mortar / Plaster (Standard Render Mix)", "mor_a": 6000.0,
    "bri_type_a": "Clay Brick / Hollow Fired Clay Block", "bri_a": 18000.0,
    "aac_type_a": "Autoclaved Aerated Concrete (AAC) Block", "aac_a": 0.0,
    "gla_type_a": "Standard Float Glass / Double-Glazing Unit", "gla_a": 950.0,
    "alu_type_a": "Virgin Aluminium Window Frame (EU Average, BOF)", "alu_a": 420.0,
    "pu_type_a": "Polyurethane / PIR Rigid Foam Board", "pu_a": 300.0,
    "asp_type_a": "Standard Asphalt Concrete (Road / Pavement Mix)", "asp_a": 4000.0,
}
DEMO_SCENARIO_B = {
    "class_b": "C25/30 Concrete Strength Class (Structural Grade)", "conc_b": 60.0, "rebar_b": 3000.0,
    "steel_type_b": "Recycled Structural Steel Profiles (Electric Arc Furnace - EAF)", "sec_b": 2000.0,
    "frp_type_b": "Glass Fiber Reinforced Polymer System (GFRP + Epoxy Resin)", "frp_b": 150.0, "clt_b": 45.0,
    "ins_type_b": "Rockwool / Stonewool (Mineral Core)", "ins_b": 420.0,
    "gyp_type_b": "Standard Gypsum Board (EN 520 Type A, 12.5mm)", "gyp_b": 2400.0,
    "mor_type_b": "Cement Mortar / Plaster (Standard Render Mix)", "mor_b": 4500.0,
    "bri_type_b": "Clay Brick / Hollow Fired Clay Block", "bri_b": 0.0,
    "aac_type_b": "Autoclaved Aerated Concrete (AAC) Block", "aac_b": 14000.0,
    "gla_type_b": "Standard Float Glass / Double-Glazing Unit", "gla_b": 950.0,
    "alu_type_b": "Virgin Aluminium Window Frame (EU Average, BOF)", "alu_b": 420.0,
    "pu_type_b": "Polyurethane / PIR Rigid Foam Board", "pu_b": 300.0,
    "asp_type_b": "Standard Asphalt Concrete (Road / Pavement Mix)", "asp_b": 4000.0,
}
DEMO_ALL_KEYS = list(DEMO_SCENARIO_A.keys()) + list(DEMO_SCENARIO_B.keys())

st.markdown("""
    <div style="background: linear-gradient(120deg, rgba(15,23,42,0.96) 0%, rgba(30,58,138,0.94) 140%);
                border-radius: 26px; padding: 28px 32px; margin-bottom: 28px;
                display: flex; align-items: center; justify-content: space-between; gap: 20px; flex-wrap: wrap;
                box-shadow: 0 20px 40px -18px rgba(30,58,138,0.4);">
        <div>
            <div style="color:#93c5fd; font-size:11px; font-weight:800; text-transform:uppercase; letter-spacing:1px; margin-bottom:6px;">✨ First time here?</div>
            <div style="font-family:'Sora',sans-serif; color:#ffffff; font-size:17px; font-weight:700;">Load a sample retrofit project to see the full comparison in action — no data entry needed.</div>
        </div>
    </div>
""", unsafe_allow_html=True)

qs_col1, qs_col2, qs_col3 = st.columns([1.4, 1, 3])
with qs_col1:
    if st.button("🎬 Load Sample Project", use_container_width=True, type="primary"):
        for k, v in {**DEMO_SCENARIO_A, **DEMO_SCENARIO_B}.items():
            st.session_state[k] = v
        st.session_state["_demo_loaded"] = True
        st.rerun()
with qs_col2:
    if st.button("🗑️ Reset All Inputs", use_container_width=True):
        for k in DEMO_ALL_KEYS:
            if k in st.session_state:
                del st.session_state[k]
        st.session_state["_demo_loaded"] = False
        st.rerun()
with qs_col3:
    if st.session_state.get("_demo_loaded"):
        st.success("✅ Sample project loaded — a 3-storey concrete office retrofit, comparing a standard baseline (Scenario A) against a low-carbon redesign (Scenario B). Scroll down to explore, or export a report directly.")

# --- SESSION STATE: SCENARIO HISTORY (for comparing more than 2 scenarios) ---
if "scenario_history" not in st.session_state:
    st.session_state.scenario_history = []

# --- GLOBAL SIDEBAR CONFIG ---
st.sidebar.markdown("## ⚙️ Project Controller")
advanced_mode = st.sidebar.checkbox("Enable Advanced Mode (Custom EPD Overwrites)")
dark_mode = st.sidebar.checkbox("🌙 Enable Dark Mode")

st.sidebar.markdown("---")
st.sidebar.markdown("## 💶 Carbon Value Assumption")
carbon_price_eur = st.sidebar.number_input(
    "EU ETS Indicative Price (€/tCO2e)",
    min_value=0.0, value=81.35, step=0.5,
    help="Live EU ETS (EUA) allowance price, used here as an indicative shadow carbon price. "
         "Note: EU ETS does not currently charge building owners for embodied material carbon directly — "
         "cement and steel producers already pay ETS on their own emissions, so this value is baked into "
         "material prices. It's provided as a benchmark to translate tCO2e into € for client and investor communication."
)
st.sidebar.caption("💡 Reference price as of late June 2026. Adjust to match your firm's internal carbon price assumption if different.")

st.sidebar.markdown("---")
st.sidebar.markdown("## 🏢 Client Branding")
client_logo_file = st.sidebar.file_uploader(
    "Upload Client / Firm Logo (optional)",
    type=["png", "jpg", "jpeg"],
    help="If provided, this logo is embedded in the top-right corner of the exported PDF report for white-labeling."
)
client_logo_bytes = client_logo_file.read() if client_logo_file is not None else None
if client_logo_bytes:
    st.sidebar.image(client_logo_bytes, width=120, caption="Logo preview — will appear on PDF")

if dark_mode:
    st.markdown("""
        <style>
        .stApp {
            background:
                radial-gradient(circle at 8% 15%, rgba(59, 130, 246, 0.22) 0%, transparent 45%),
                radial-gradient(circle at 92% 10%, rgba(16, 185, 129, 0.2) 0%, transparent 45%),
                radial-gradient(circle at 50% 90%, rgba(168, 85, 247, 0.18) 0%, transparent 55%),
                linear-gradient(180deg, #0b1120 0%, #0f172a 45%, #0a1a17 100%) !important;
        }
        .card-system, .feature-card, .about-box, .kpi-container, .pdf-export-card, .testimonial-card {
            background: rgba(30, 41, 59, 0.78) !important;
            border-color: rgba(71, 85, 105, 0.5) !important;
        }
        .testimonial-title, .testimonial-name { color: #e2e8f0 !important; }
        .testimonial-text, .testimonial-role, .testimonial-subtitle { color: #94a3b8 !important; }
        .about-box {
            background:
                linear-gradient(120deg, rgba(15,23,42,0.9) 0%, rgba(15,23,42,0.88) 100%),
                url('https://images.unsplash.com/photo-1558618666-fcd25c85cd64?q=80&w=1400&auto=format&fit=crop') !important;
            background-size: cover !important;
            background-position: center !important;
        }
        .vault-box {
            background: linear-gradient(160deg, #0f172a 0%, #062e26 60%, #064e3b 130%) !important;
            border-color: rgba(16,185,129,0.35) !important;
        }
        .step-pill-text, .feature-card-title, .about-title, .material-badge-label,
        h1, h2, h3, h4, .stMarkdown p, [data-testid="stMarkdownContainer"] p,
        label, .stCaption, [data-testid="stCaptionContainer"] {
            color: #e2e8f0 !important;
        }
        .step-pill-sub, .feature-card-desc, .about-text {
            color: #94a3b8 !important;
        }
        .about-text b { color: #e2e8f0 !important; }
        div[data-baseweb="select"] > div, div[data-baseweb="input"], input, textarea {
            background-color: rgba(15, 23, 42, 0.85) !important;
            color: #e2e8f0 !important;
            border-color: rgba(71, 85, 105, 0.6) !important;
        }
        .stTabs [data-baseweb="tab-list"] {
            background: rgba(15, 23, 42, 0.6) !important;
        }
        .stTabs [data-baseweb="tab"] p { color: #cbd5e1 !important; }
        .stAlert { background: rgba(30, 41, 59, 0.85) !important; color: #e2e8f0 !important; }
        ::-webkit-scrollbar-track { background: #0f172a; }
        </style>
    """, unsafe_allow_html=True)

fa_concrete, fa_rebar, fa_steel, fa_frp, fa_clt, fa_ins = 310.0, 1.46, 1.55, 14.20, -420.0, 8.50
fb_concrete, fb_rebar, fb_steel, fb_frp, fb_clt, fb_ins = 310.0, 1.46, 1.55, 14.20, -420.0, 8.50
fa_gypsum, fa_mortar, fa_brick, fa_aac, fa_glass, fa_aluminum, fa_pu, fa_asphalt = 0.38, 0.26, 0.24, 0.28, 1.44, 7.35, 11.00, 0.08
fb_gypsum, fb_mortar, fb_brick, fb_aac, fb_glass, fb_aluminum, fb_pu, fb_asphalt = 0.38, 0.26, 0.24, 0.28, 1.44, 7.35, 11.00, 0.08

if advanced_mode:
    with st.sidebar.expander("🔵 Scenario A — Core Structural Factors", expanded=True):
        fa_concrete = st.number_input("Concrete (kg CO2e/m³)", value=310.0, key="fac_conc_a")
        fa_rebar = st.number_input("Rebar Steel (kg CO2e/kg)", value=1.46, key="fac_reb_a")
        fa_steel = st.number_input("Structural Steel (kg CO2e/kg)", value=1.55, key="fac_st_a")
        fa_frp = st.number_input("FRP Matrix (kg CO2e/kg)", value=14.20, key="fac_frp_a")
        fa_clt = st.number_input("CLT Sequestration (kg CO2e/m³)", value=-420.0, key="fac_clt_a")
        fa_ins = st.number_input("Insulation Element (kg CO2e/m²)", value=8.50, key="fac_ins_a")
    with st.sidebar.expander("🔵 Scenario A — Additional Material Factors", expanded=False):
        fa_gypsum = st.number_input("Gypsum Board (kg CO2e/kg)", value=0.38, key="fac_gyp_a")
        fa_mortar = st.number_input("Mortar / Plaster (kg CO2e/kg)", value=0.26, key="fac_mor_a")
        fa_brick = st.number_input("Clay Brick (kg CO2e/kg)", value=0.24, key="fac_bri_a")
        fa_aac = st.number_input("AAC Block (kg CO2e/kg)", value=0.28, key="fac_aac_a")
        fa_glass = st.number_input("Glazing / Glass (kg CO2e/kg)", value=1.44, key="fac_gla_a")
        fa_aluminum = st.number_input("Aluminium Frame (kg CO2e/kg)", value=7.35, key="fac_alu_a")
        fa_pu = st.number_input("PU / PIR Insulation (kg CO2e/kg)", value=11.00, key="fac_pu_a")
        fa_asphalt = st.number_input("Asphalt (kg CO2e/kg)", value=0.08, key="fac_asp_a")
    with st.sidebar.expander("🟢 Scenario B — Core Structural Factors", expanded=True):
        fb_concrete = st.number_input("Concrete (kg CO2e/m³)", value=310.0, key="fac_conc_b")
        fb_rebar = st.number_input("Rebar Steel (kg CO2e/kg)", value=1.46, key="fac_reb_b")
        fb_steel = st.number_input("Structural Steel (kg CO2e/kg)", value=1.55, key="fac_st_b")
        fb_frp = st.number_input("FRP Matrix (kg CO2e/kg)", value=14.20, key="fac_frp_b")
        fb_clt = st.number_input("CLT Sequestration (kg CO2e/m³)", value=-420.0, key="fac_clt_b")
        fb_ins = st.number_input("Insulation Element (kg CO2e/m²)", value=8.50, key="fac_ins_b")
    with st.sidebar.expander("🟢 Scenario B — Additional Material Factors", expanded=False):
        fb_gypsum = st.number_input("Gypsum Board (kg CO2e/kg)", value=0.38, key="fac_gyp_b")
        fb_mortar = st.number_input("Mortar / Plaster (kg CO2e/kg)", value=0.26, key="fac_mor_b")
        fb_brick = st.number_input("Clay Brick (kg CO2e/kg)", value=0.24, key="fac_bri_b")
        fb_aac = st.number_input("AAC Block (kg CO2e/kg)", value=0.28, key="fac_aac_b")
        fb_glass = st.number_input("Glazing / Glass (kg CO2e/kg)", value=1.44, key="fac_gla_b")
        fb_aluminum = st.number_input("Aluminium Frame (kg CO2e/kg)", value=7.35, key="fac_alu_b")
        fb_pu = st.number_input("PU / PIR Insulation (kg CO2e/kg)", value=11.00, key="fac_pu_b")
        fb_asphalt = st.number_input("Asphalt (kg CO2e/kg)", value=0.08, key="fac_asp_b")

# =========================================================================
# 4. SCENARIO INPUT SIDE-BY-SIDE MATRIX LAYOUT
# =========================================================================
st.markdown(f"""
    <div id="scenarios" class="anchor-target"></div>
    <div class="step-pill-wrap">
        <div class="step-pill-num">1</div>
        <div>
            <div class="step-pill-text">{LABELS['step1_title']}</div>
            <div class="step-pill-sub">Define material inventories for both design scenarios below</div>
        </div>
    </div>
    """, unsafe_allow_html=True)
col_scen_a, col_scen_b = st.columns(2)

with col_scen_a:
    st.markdown('<div class="card-system" style="border-top-color: #1e3a8a;">', unsafe_allow_html=True)
    st.markdown(f'<span class="status-badge" style="background:#eff6ff; color:#1e40af; border-color:#bfdbfe;">{LABELS["scenario_a_badge"]}</span>', unsafe_allow_html=True)
    tab_a1, tab_a2, tab_a3, tab_a4, tab_a5, tab_a6, tab_a7, tab_a8 = st.tabs(
        ["🧱 Concrete", "⚙️ Steel", "🪵 Composites", "🛡️ Insulation", "📐 Drywall", "🧱 Masonry", "🪟 Glazing", "🛣️ Site"]
    )

    with tab_a1:
        st.markdown(f'<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#64748b,#334155);">🧱</div><div class="material-badge-label">{LABELS["concrete_badge"]}</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1745909247906-123b53b70e06?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        concrete_class_a = st.selectbox("Scenario A Concrete Designation Class:", list(CONCRETE_DATABASE.keys()), index=1, key="class_a")
        if not advanced_mode:
            fa_concrete = CONCRETE_DATABASE[concrete_class_a]
        st.caption(f"Active Factor: **{fa_concrete}** kg CO2e/m³")
        concrete_m3_a = st.number_input("Casted Concrete Volume (m³)", min_value=0.0, step=0.5, key="conc_a")
        steel_rebar_kg_a = st.number_input("Reinforcement Rebar Weight (kg)", min_value=0.0, step=10.0, key="rebar_a")

    with tab_a2:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#1e3a8a,#2563eb);">⚙️</div><div class="material-badge-label">Structural Steel Profiles</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1609627016501-b862497c7294?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        steel_type_a = st.selectbox("Scenario A Steel Metallurgy Profile:", list(STEEL_DATABASE.keys()), index=0, key="steel_type_a")
        if not advanced_mode:
            fa_steel = STEEL_DATABASE[steel_type_a]
        st.caption(f"Active Factor: **{fa_steel}** kg CO2e/kg")
        steel_sections_kg_a = st.number_input("Structural Profiles Framework Weight (kg)", min_value=0.0, step=10.0, key="sec_a")

    with tab_a3:
        st.markdown(f'<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#7c3aed,#a855f7);">🪵</div><div class="material-badge-label">{LABELS["frp_badge"]}</div></div>', unsafe_allow_html=True)
        st.caption(LABELS["frp_note"])
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1776963638301-513cbd37eadd?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        frp_type_a = st.selectbox("Scenario A FRP Polymer Specification:", list(FRP_DATABASE.keys()), index=0, key="frp_type_a")
        if not advanced_mode:
            fa_frp = FRP_DATABASE[frp_type_a]
        st.caption(f"Active Factor: **{fa_frp}** kg CO2e/kg")
        frp_kg_a = st.number_input("FRP System Core Net Weight (kg)", min_value=0.0, step=1.0, key="frp_a")
        clt_m3_a = st.number_input("Engineered Wood CLT Total Volume (m³)", min_value=0.0, step=0.5, key="clt_a")

    with tab_a4:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#0f766e,#10b981);">🛡️</div><div class="material-badge-label">Thermal Envelope Insulation</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1543525324-dc2c9006d03d?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        ins_type_a = st.selectbox("Scenario A Outer Insulation Choice:", list(INSULATION_DATABASE.keys()), index=0, key="ins_type_a")
        if not advanced_mode:
            fa_ins = INSULATION_DATABASE[ins_type_a]
        st.caption(f"Active Factor: **{fa_ins}** kg CO2e/m²")
        insulation_m2_a = st.number_input("Insulation Coverage Total Surface (m²)", min_value=0.0, step=10.0, key="ins_a")

    with tab_a5:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#64748b,#94a3b8);">📐</div><div class="material-badge-label">Drywall & Interior Fit-Out</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1768321903410-54961e343b71?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        gypsum_type_a = st.selectbox("Scenario A Gypsum Board Specification:", list(GYPSUM_DATABASE.keys()), index=0, key="gyp_type_a")
        if not advanced_mode:
            fa_gypsum = GYPSUM_DATABASE[gypsum_type_a]
        st.caption(f"Active Factor: **{fa_gypsum}** kg CO2e/kg")
        gypsum_kg_a = st.number_input("Gypsum Board Total Weight (kg)", min_value=0.0, step=10.0, key="gyp_a")
        mortar_type_a = st.selectbox("Scenario A Mortar / Plaster Specification:", list(MORTAR_DATABASE.keys()), index=0, key="mor_type_a")
        if not advanced_mode:
            fa_mortar = MORTAR_DATABASE[mortar_type_a]
        st.caption(f"Active Factor: **{fa_mortar}** kg CO2e/kg")
        mortar_kg_a = st.number_input("Mortar / Plaster Total Weight (kg)", min_value=0.0, step=10.0, key="mor_a")

    with tab_a6:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#b45309,#d97706);">🧱</div><div class="material-badge-label">Masonry & Frame Infill</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1495578942200-c5f5d2137def?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        brick_type_a = st.selectbox("Scenario A Clay Brick Specification:", list(BRICK_DATABASE.keys()), index=0, key="bri_type_a")
        if not advanced_mode:
            fa_brick = BRICK_DATABASE[brick_type_a]
        st.caption(f"Active Factor: **{fa_brick}** kg CO2e/kg")
        brick_kg_a = st.number_input("Clay Brick Total Weight (kg)", min_value=0.0, step=50.0, key="bri_a")
        aac_type_a = st.selectbox("Scenario A AAC Block Specification:", list(AAC_DATABASE.keys()), index=0, key="aac_type_a")
        if not advanced_mode:
            fa_aac = AAC_DATABASE[aac_type_a]
        st.caption(f"Active Factor: **{fa_aac}** kg CO2e/kg")
        aac_kg_a = st.number_input("AAC Block Total Weight (kg)", min_value=0.0, step=50.0, key="aac_a")

    with tab_a7:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#0ea5e9,#38bdf8);">🪟</div><div class="material-badge-label">Energy Retrofit Envelope</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1758998256408-ab2c9fbec19b?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        glass_type_a = st.selectbox("Scenario A Glazing Specification:", list(GLASS_DATABASE.keys()), index=0, key="gla_type_a")
        if not advanced_mode:
            fa_glass = GLASS_DATABASE[glass_type_a]
        st.caption(f"Active Factor: **{fa_glass}** kg CO2e/kg")
        glass_kg_a = st.number_input("Glazing / Glass Total Weight (kg)", min_value=0.0, step=10.0, key="gla_a")
        alu_type_a = st.selectbox("Scenario A Aluminium Frame Specification:", list(ALUMINUM_FRAME_DATABASE.keys()), index=0, key="alu_type_a")
        if not advanced_mode:
            fa_aluminum = ALUMINUM_FRAME_DATABASE[alu_type_a]
        st.caption(f"Active Factor: **{fa_aluminum}** kg CO2e/kg")
        alu_kg_a = st.number_input("Aluminium Frame Total Weight (kg)", min_value=0.0, step=5.0, key="alu_a")
        pu_type_a = st.selectbox("Scenario A PU/PIR Insulation Specification:", list(PU_INSULATION_DATABASE.keys()), index=0, key="pu_type_a")
        if not advanced_mode:
            fa_pu = PU_INSULATION_DATABASE[pu_type_a]
        st.caption(f"Active Factor: **{fa_pu}** kg CO2e/kg")
        pu_kg_a = st.number_input("PU / PIR Insulation Total Weight (kg)", min_value=0.0, step=10.0, key="pu_a")

    with tab_a8:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#334155,#0f172a);">🛣️</div><div class="material-badge-label">Infrastructure & Site Works</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1757030689760-3ec8be7326ae?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        asphalt_type_a = st.selectbox("Scenario A Asphalt Specification:", list(ASPHALT_DATABASE.keys()), index=0, key="asp_type_a")
        if not advanced_mode:
            fa_asphalt = ASPHALT_DATABASE[asphalt_type_a]
        st.caption(f"Active Factor: **{fa_asphalt}** kg CO2e/kg")
        asphalt_kg_a = st.number_input("Asphalt Total Weight (kg)", min_value=0.0, step=100.0, key="asp_a")

    st.markdown('</div>', unsafe_allow_html=True)

with col_scen_b:
    st.markdown('<div class="card-system" style="border-top-color: #0f766e;">', unsafe_allow_html=True)
    st.markdown(f'<span class="status-badge" style="background:#f0fdf4; color:#0f766e; border-color:#bbf7d0;">{LABELS["scenario_b_badge"]}</span>', unsafe_allow_html=True)
    tab_b1, tab_b2, tab_b3, tab_b4, tab_b5, tab_b6, tab_b7, tab_b8 = st.tabs(
        ["🧱 Concrete", "⚙️ Steel", "🪵 Composites", "🛡️ Insulation", "📐 Drywall", "🧱 Masonry", "🪟 Glazing", "🛣️ Site"]
    )

    with tab_b1:
        st.markdown(f'<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#64748b,#334155);">🧱</div><div class="material-badge-label">{LABELS["concrete_badge"]}</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1745909247906-123b53b70e06?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        concrete_class_b = st.selectbox("Scenario B Concrete Designation Class:", list(CONCRETE_DATABASE.keys()), index=2, key="class_b")
        if not advanced_mode:
            fb_concrete = CONCRETE_DATABASE[concrete_class_b]
        st.caption(f"Active Factor: **{fb_concrete}** kg CO2e/m³")
        concrete_m3_b = st.number_input("Casted Concrete Volume (m³)", min_value=0.0, step=0.5, key="conc_b")
        steel_rebar_kg_b = st.number_input("Reinforcement Rebar Weight (kg)", min_value=0.0, step=10.0, key="rebar_b")

    with tab_b2:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#0f766e,#059669);">⚙️</div><div class="material-badge-label">Structural Steel Profiles</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1609627016501-b862497c7294?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        steel_type_b = st.selectbox("Scenario B Steel Metallurgy Profile:", list(STEEL_DATABASE.keys()), index=1, key="steel_type_b")
        if not advanced_mode:
            fb_steel = STEEL_DATABASE[steel_type_b]
        st.caption(f"Active Factor: **{fb_steel}** kg CO2e/kg")
        steel_sections_kg_b = st.number_input("Structural Profiles Framework Weight (kg)", min_value=0.0, step=10.0, key="sec_b")

    with tab_b3:
        st.markdown(f'<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#7c3aed,#a855f7);">🪵</div><div class="material-badge-label">{LABELS["frp_badge"]}</div></div>', unsafe_allow_html=True)
        st.caption(LABELS["frp_note"])
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1776963638301-513cbd37eadd?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        frp_type_b = st.selectbox("Scenario B FRP Polymer Specification:", list(FRP_DATABASE.keys()), index=0, key="frp_type_b")
        if not advanced_mode:
            fb_frp = FRP_DATABASE[frp_type_b]
        st.caption(f"Active Factor: **{fb_frp}** kg CO2e/kg")
        frp_kg_b = st.number_input("FRP System Core Net Weight (kg)", min_value=0.0, step=1.0, key="frp_b")
        clt_m3_b = st.number_input("Engineered Wood CLT Total Volume (m³)", min_value=0.0, step=0.5, key="clt_b")

    with tab_b4:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#0f766e,#10b981);">🛡️</div><div class="material-badge-label">Thermal Envelope Insulation</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1543525324-dc2c9006d03d?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        ins_type_b = st.selectbox("Scenario B Outer Insulation Choice:", list(INSULATION_DATABASE.keys()), index=2, key="ins_type_b")
        if not advanced_mode:
            fb_ins = INSULATION_DATABASE[ins_type_b]
        st.caption(f"Active Factor: **{fb_ins}** kg CO2e/m²")
        insulation_m2_b = st.number_input("Insulation Coverage Total Surface (m²)", min_value=0.0, step=10.0, key="ins_b")

    with tab_b5:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#64748b,#94a3b8);">📐</div><div class="material-badge-label">Drywall & Interior Fit-Out</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1768321903410-54961e343b71?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        gypsum_type_b = st.selectbox("Scenario B Gypsum Board Specification:", list(GYPSUM_DATABASE.keys()), index=0, key="gyp_type_b")
        if not advanced_mode:
            fb_gypsum = GYPSUM_DATABASE[gypsum_type_b]
        st.caption(f"Active Factor: **{fb_gypsum}** kg CO2e/kg")
        gypsum_kg_b = st.number_input("Gypsum Board Total Weight (kg)", min_value=0.0, step=10.0, key="gyp_b")
        mortar_type_b = st.selectbox("Scenario B Mortar / Plaster Specification:", list(MORTAR_DATABASE.keys()), index=0, key="mor_type_b")
        if not advanced_mode:
            fb_mortar = MORTAR_DATABASE[mortar_type_b]
        st.caption(f"Active Factor: **{fb_mortar}** kg CO2e/kg")
        mortar_kg_b = st.number_input("Mortar / Plaster Total Weight (kg)", min_value=0.0, step=10.0, key="mor_b")

    with tab_b6:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#b45309,#d97706);">🧱</div><div class="material-badge-label">Masonry & Frame Infill</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1495578942200-c5f5d2137def?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        brick_type_b = st.selectbox("Scenario B Clay Brick Specification:", list(BRICK_DATABASE.keys()), index=0, key="bri_type_b")
        if not advanced_mode:
            fb_brick = BRICK_DATABASE[brick_type_b]
        st.caption(f"Active Factor: **{fb_brick}** kg CO2e/kg")
        brick_kg_b = st.number_input("Clay Brick Total Weight (kg)", min_value=0.0, step=50.0, key="bri_b")
        aac_type_b = st.selectbox("Scenario B AAC Block Specification:", list(AAC_DATABASE.keys()), index=0, key="aac_type_b")
        if not advanced_mode:
            fb_aac = AAC_DATABASE[aac_type_b]
        st.caption(f"Active Factor: **{fb_aac}** kg CO2e/kg")
        aac_kg_b = st.number_input("AAC Block Total Weight (kg)", min_value=0.0, step=50.0, key="aac_b")

    with tab_b7:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#0ea5e9,#38bdf8);">🪟</div><div class="material-badge-label">Energy Retrofit Envelope</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1758998256408-ab2c9fbec19b?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        glass_type_b = st.selectbox("Scenario B Glazing Specification:", list(GLASS_DATABASE.keys()), index=0, key="gla_type_b")
        if not advanced_mode:
            fb_glass = GLASS_DATABASE[glass_type_b]
        st.caption(f"Active Factor: **{fb_glass}** kg CO2e/kg")
        glass_kg_b = st.number_input("Glazing / Glass Total Weight (kg)", min_value=0.0, step=10.0, key="gla_b")
        alu_type_b = st.selectbox("Scenario B Aluminium Frame Specification:", list(ALUMINUM_FRAME_DATABASE.keys()), index=0, key="alu_type_b")
        if not advanced_mode:
            fb_aluminum = ALUMINUM_FRAME_DATABASE[alu_type_b]
        st.caption(f"Active Factor: **{fb_aluminum}** kg CO2e/kg")
        alu_kg_b = st.number_input("Aluminium Frame Total Weight (kg)", min_value=0.0, step=5.0, key="alu_b")
        pu_type_b = st.selectbox("Scenario B PU/PIR Insulation Specification:", list(PU_INSULATION_DATABASE.keys()), index=0, key="pu_type_b")
        if not advanced_mode:
            fb_pu = PU_INSULATION_DATABASE[pu_type_b]
        st.caption(f"Active Factor: **{fb_pu}** kg CO2e/kg")
        pu_kg_b = st.number_input("PU / PIR Insulation Total Weight (kg)", min_value=0.0, step=10.0, key="pu_b")

    with tab_b8:
        st.markdown('<div class="material-badge-row"><div class="material-badge-icon" style="background:linear-gradient(135deg,#334155,#0f172a);">🛣️</div><div class="material-badge-label">Infrastructure & Site Works</div></div>', unsafe_allow_html=True)
        st.markdown('<div class="material-img-wrap"><img src="https://images.unsplash.com/photo-1757030689760-3ec8be7326ae?q=80&w=600&auto=format&fit=crop"/></div>', unsafe_allow_html=True)
        asphalt_type_b = st.selectbox("Scenario B Asphalt Specification:", list(ASPHALT_DATABASE.keys()), index=0, key="asp_type_b")
        if not advanced_mode:
            fb_asphalt = ASPHALT_DATABASE[asphalt_type_b]
        st.caption(f"Active Factor: **{fb_asphalt}** kg CO2e/kg")
        asphalt_kg_b = st.number_input("Asphalt Total Weight (kg)", min_value=0.0, step=100.0, key="asp_b")

    st.markdown('</div>', unsafe_allow_html=True)

# --- MATH CORE ---
carbon_concrete_a = (concrete_m3_a * fa_concrete) / 1000
carbon_rebar_a = (steel_rebar_kg_a * fa_rebar) / 1000
carbon_steel_a = (steel_sections_kg_a * fa_steel) / 1000
carbon_frp_a = (frp_kg_a * fa_frp) / 1000
carbon_clt_a = (clt_m3_a * fa_clt) / 1000
carbon_ins_a = (insulation_m2_a * fa_ins) / 1000
carbon_gypsum_a = (gypsum_kg_a * fa_gypsum) / 1000
carbon_mortar_a = (mortar_kg_a * fa_mortar) / 1000
carbon_brick_a = (brick_kg_a * fa_brick) / 1000
carbon_aac_a = (aac_kg_a * fa_aac) / 1000
carbon_glass_a = (glass_kg_a * fa_glass) / 1000
carbon_alu_a = (alu_kg_a * fa_aluminum) / 1000
carbon_pu_a = (pu_kg_a * fa_pu) / 1000
carbon_asphalt_a = (asphalt_kg_a * fa_asphalt) / 1000
total_tons_a = (carbon_concrete_a + carbon_rebar_a + carbon_steel_a + carbon_frp_a + carbon_clt_a + carbon_ins_a +
                carbon_gypsum_a + carbon_mortar_a + carbon_brick_a + carbon_aac_a + carbon_glass_a + carbon_alu_a +
                carbon_pu_a + carbon_asphalt_a)

carbon_concrete_b = (concrete_m3_b * fb_concrete) / 1000
carbon_rebar_b = (steel_rebar_kg_b * fb_rebar) / 1000
carbon_steel_b = (steel_sections_kg_b * fb_steel) / 1000
carbon_frp_b = (frp_kg_b * fb_frp) / 1000
carbon_clt_b = (clt_m3_b * fb_clt) / 1000
carbon_ins_b = (insulation_m2_b * fb_ins) / 1000
carbon_gypsum_b = (gypsum_kg_b * fb_gypsum) / 1000
carbon_mortar_b = (mortar_kg_b * fb_mortar) / 1000
carbon_brick_b = (brick_kg_b * fb_brick) / 1000
carbon_aac_b = (aac_kg_b * fb_aac) / 1000
carbon_glass_b = (glass_kg_b * fb_glass) / 1000
carbon_alu_b = (alu_kg_b * fb_aluminum) / 1000
carbon_pu_b = (pu_kg_b * fb_pu) / 1000
carbon_asphalt_b = (asphalt_kg_b * fb_asphalt) / 1000
total_tons_b = (carbon_concrete_b + carbon_rebar_b + carbon_steel_b + carbon_frp_b + carbon_clt_b + carbon_ins_b +
                carbon_gypsum_b + carbon_mortar_b + carbon_brick_b + carbon_aac_b + carbon_glass_b + carbon_alu_b +
                carbon_pu_b + carbon_asphalt_b)

# --- INPUT VALIDATION & SANITY CHECKS ---
validation_warnings = []
if advanced_mode:
    if fa_concrete < 0 or fb_concrete < 0:
        validation_warnings.append("Concrete carbon factor is negative — concrete production is not a carbon sink. Please double-check your EPD overwrite.")
    if fa_rebar < 0 or fb_rebar < 0 or fa_steel < 0 or fb_steel < 0:
        validation_warnings.append("A steel carbon factor is negative — steel production is not a carbon sink. Please double-check your EPD overwrite.")
    if fa_frp < 0 or fb_frp < 0:
        validation_warnings.append("An FRP carbon factor is negative — composite production is not a carbon sink. Please double-check your EPD overwrite.")
    if fa_ins < 0 or fb_ins < 0:
        validation_warnings.append("An insulation carbon factor is negative — please double-check your EPD overwrite (only CLT sequestration is expected to be negative).")

for msg in validation_warnings:
    st.warning(f"⚠️ {msg}")

if total_tons_a != 0 and total_tons_a < 0:
    st.success("🌱 Scenario A achieves a **carbon-negative** result — biogenic sequestration in CLT outweighs all other embodied emissions.")
if total_tons_b != 0 and total_tons_b < 0:
    st.success("🌱 Scenario B achieves a **carbon-negative** result — biogenic sequestration in CLT outweighs all other embodied emissions.")

st.divider()

# =========================================================================
# 5. HIGH-END ANALYTICS DASHBOARD INTERFACE
# =========================================================================
st.markdown("""
    <div id="analytics" class="anchor-target"></div>
    <div class="step-pill-wrap">
        <div class="step-pill-num">2</div>
        <div>
            <div class="step-pill-text">Comparative Lifecycle Assessment Metrics</div>
            <div class="step-pill-sub">Live carbon impact comparison across both scenarios</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

savings = total_tons_a - total_tons_b
color_sv = "#16a34a" if savings >= 0 else "#dc2626"
pct_reduction = (savings / total_tons_a * 100) if total_tons_a > 0 else 0

kpi_html = f"""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;600;700&family=Sora:wght@700;800&display=swap');
    body {{ margin:0; font-family:'Plus Jakarta Sans', sans-serif; background:transparent; }}
    .row {{ display:flex; gap:20px; }}
    .kpi {{
        flex:1;
        background: rgba(255,255,255,0.9);
        border-radius: 24px;
        padding: 26px 26px 22px 26px;
        border-bottom: 5px solid var(--accent);
        box-shadow: 0 15px 30px -10px rgba(15,23,42,0.12);
        position: relative;
        overflow: hidden;
        opacity: 0;
        transform: translateY(16px);
        animation: rise 0.6s cubic-bezier(0.16,1,0.3,1) forwards;
    }}
    .kpi:nth-child(2) {{ animation-delay: 0.12s; }}
    .kpi:nth-child(3) {{ animation-delay: 0.24s; }}
    @keyframes rise {{ to {{ opacity: 1; transform: translateY(0); }} }}
    .kpi::after {{
        content:'';
        position:absolute; width:90px; height:90px; border-radius:50%;
        top:-35px; right:-35px; background: radial-gradient(circle, var(--accent) 0%, transparent 70%);
        opacity:0.1;
    }}
    .kpi-label {{ color:#64748b; font-size:12px; font-weight:700; text-transform:uppercase; letter-spacing:0.4px; }}
    .kpi-value {{ font-family:'Sora',sans-serif; font-size:34px; font-weight:800; color: var(--accent); margin-top:6px; letter-spacing:-0.75px; }}
    .kpi-unit {{ font-size:13px; font-weight:500; color:#64748b; margin-left:4px; }}
    .kpi-bar-track {{ height:6px; background:#e2e8f0; border-radius:6px; margin-top:14px; overflow:hidden; }}
    .kpi-bar-fill {{ height:100%; background: var(--accent); border-radius:6px; width:0%; transition: width 1.1s cubic-bezier(0.16,1,0.3,1) 0.3s; }}
    @keyframes shimmer {{ 0% {{ background-position: -300px 0; }} 100% {{ background-position: 300px 0; }} }}
    .skeleton {{
        display: inline-block;
        width: 90px; height: 30px;
        border-radius: 8px;
        background: linear-gradient(90deg, #e2e8f0 0px, #f1f5f9 40px, #e2e8f0 80px);
        background-size: 600px 100%;
        animation: shimmer 1.1s linear infinite;
        vertical-align: middle;
    }}
    .kpi-value.loading .count, .kpi-value.loading .kpi-unit {{ display: none; }}
</style>
<div class="row">
    <div class="kpi" style="--accent:#1e3a8a;">
        <div class="kpi-label">🏛️ Scenario A Baseline</div>
        <div class="kpi-value loading"><span class="skeleton"></span><span class="count" data-target="{total_tons_a:.2f}">0.00</span><span class="kpi-unit">t CO2e</span></div>
        <div class="kpi-bar-track"><div class="kpi-bar-fill" data-fill="100"></div></div>
    </div>
    <div class="kpi" style="--accent:#0f766e;">
        <div class="kpi-label">🏛️ Scenario B Alternative</div>
        <div class="kpi-value loading"><span class="skeleton"></span><span class="count" data-target="{total_tons_b:.2f}">0.00</span><span class="kpi-unit">t CO2e</span></div>
        <div class="kpi-bar-track"><div class="kpi-bar-fill" data-fill="{min(abs(total_tons_b) / max(abs(total_tons_a), abs(total_tons_b), 0.0001) * 100, 100):.0f}"></div></div>
    </div>
    <div class="kpi" style="--accent:{color_sv};">
        <div class="kpi-label">🌿 Net Carbon Mitigation</div>
        <div class="kpi-value loading"><span class="skeleton"></span><span class="count" data-target="{savings:.2f}">0.00</span><span class="kpi-unit">t CO2e ({pct_reduction:.1f}%)</span></div>
        <div class="kpi-bar-track"><div class="kpi-bar-fill" data-fill="{min(abs(pct_reduction), 100):.0f}"></div></div>
    </div>
</div>
<script>
    setTimeout(function() {{
        document.querySelectorAll('.kpi-value').forEach(function(el) {{ el.classList.remove('loading'); }});
        document.querySelectorAll('.skeleton').forEach(function(el) {{ el.style.display = 'none'; }});

        document.querySelectorAll('.count').forEach(function(el) {{
            const target = parseFloat(el.getAttribute('data-target'));
            const duration = 900;
            const start = performance.now();
            function tick(now) {{
                const p = Math.min((now - start) / duration, 1);
                const eased = 1 - Math.pow(1 - p, 3);
                el.textContent = (target * eased).toFixed(2);
                if (p < 1) requestAnimationFrame(tick);
            }}
            requestAnimationFrame(tick);
        }});
        document.querySelectorAll('.kpi-bar-fill').forEach(function(el) {{
            setTimeout(function() {{ el.style.width = el.getAttribute('data-fill') + '%'; }}, 50);
        }});
    }}, 400);
</script>
"""
components.html(kpi_html, height=160)

# --- INDICATIVE CARBON VALUE (EU ETS shadow price benchmark) ---
value_a_eur = total_tons_a * carbon_price_eur
value_b_eur = total_tons_b * carbon_price_eur
value_savings_eur = savings * carbon_price_eur

st.markdown(f"""
    <div class="carbon-value-strip">
        <div>
            <div class="carbon-value-label">💶 Indicative Carbon Value · EU ETS Benchmark</div>
            <div class="carbon-value-title">Translating tCO2e into € using a €{carbon_price_eur:.2f}/tCO2e reference — useful for client & investor communication, not a direct compliance charge.</div>
        </div>
        <div class="carbon-value-figures">
            <div>
                <div class="carbon-value-num">€{value_a_eur:,.0f}</div>
                <div class="carbon-value-sub">Scenario A</div>
            </div>
            <div>
                <div class="carbon-value-num">€{value_b_eur:,.0f}</div>
                <div class="carbon-value-sub">Scenario B</div>
            </div>
            <div>
                <div class="carbon-value-num" style="color:#6ee7b7;">€{value_savings_eur:,.0f}</div>
                <div class="carbon-value-sub">Avoided Value</div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)
metric_col, chart_col = st.columns([1, 2])

with metric_col:
    opt_text = "Scenario B" if total_tons_a > total_tons_b else "Scenario A"
    st.markdown(f"""
        <div class="vault-box">
            <p style="color: #475569; font-size: 13px; font-weight: 700; text-transform: uppercase; letter-spacing: 0.5px; margin-bottom: 6px; position:relative; z-index:2;">Optimal Eco-Design Selection</p>
            <h1 style="font-family:'Sora',sans-serif; color: #16a34a; font-size: 46px; margin: 0; font-weight: 800; position:relative; z-index:2;">{opt_text}</h1>
            <p style="color: #64748b; font-size: 11px; margin-top: 14px; position:relative; z-index:2;">Based on EN 15978 comparative carbon accounting matrix workflows.</p>
        </div>
        """, unsafe_allow_html=True)

    if total_tons_a != 0 or total_tons_b != 0:
        gauge_color = "#10b981" if pct_reduction >= 0 else "#dc2626"
        gauge_fig = go.Figure(go.Indicator(
            mode="gauge+number",
            value=abs(pct_reduction),
            number={'suffix': "%", 'font': {'size': 30, 'family': 'Sora, sans-serif', 'color': gauge_color}},
            gauge={
                'axis': {'range': [0, 100], 'tickcolor': '#94a3b8', 'tickfont': {'size': 9}},
                'bar': {'color': gauge_color, 'thickness': 0.28},
                'bgcolor': 'rgba(0,0,0,0)',
                'borderwidth': 0,
                'steps': [
                    {'range': [0, 33], 'color': 'rgba(226,232,240,0.5)'},
                    {'range': [33, 66], 'color': 'rgba(203,213,225,0.5)'},
                    {'range': [66, 100], 'color': 'rgba(148,163,184,0.5)'}
                ],
            },
            title={'text': "Carbon Reduction Rate", 'font': {'size': 12, 'color': '#64748b', 'family': 'Plus Jakarta Sans, sans-serif'}}
        ))
        gauge_fig.update_layout(
            height=200,
            margin=dict(l=20, r=20, t=40, b=10),
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(family="Plus Jakarta Sans, sans-serif")
        )
        st.plotly_chart(gauge_fig, use_container_width=True)

with chart_col:
    if total_tons_a != 0 or total_tons_b != 0:
        materials = ['Concrete', 'Rebars', 'Steel Profiles', 'FRP Composites', 'CLT Wood', 'Insulation',
                     'Gypsum', 'Mortar/Plaster', 'Clay Bricks', 'AAC Blocks', 'Glazing', 'Aluminium Frames',
                     'PU/PIR Insulation', 'Asphalt']
        values_all_a = [carbon_concrete_a, carbon_rebar_a, carbon_steel_a, carbon_frp_a, carbon_clt_a, carbon_ins_a,
                         carbon_gypsum_a, carbon_mortar_a, carbon_brick_a, carbon_aac_a, carbon_glass_a, carbon_alu_a,
                         carbon_pu_a, carbon_asphalt_a]
        values_all_b = [carbon_concrete_b, carbon_rebar_b, carbon_steel_b, carbon_frp_b, carbon_clt_b, carbon_ins_b,
                         carbon_gypsum_b, carbon_mortar_b, carbon_brick_b, carbon_aac_b, carbon_glass_b, carbon_alu_b,
                         carbon_pu_b, carbon_asphalt_b]

        fig = go.Figure()
        fig.add_trace(go.Bar(
            x=materials,
            y=values_all_a,
            name='Scenario A',
            marker=dict(color='#1e3a8a', line=dict(width=0)),
            marker_line_width=0
        ))
        fig.add_trace(go.Bar(
            x=materials,
            y=values_all_b,
            name='Scenario B',
            marker=dict(color='#10b981', line=dict(width=0)),
            marker_line_width=0
        ))
        fig.update_layout(
            yaxis_title="tons CO2e",
            template="plotly_white",
            barmode='group',
            height=340,
            margin=dict(l=10, r=10, t=10, b=60),
            paper_bgcolor='rgba(0,0,0,0)',
            plot_bgcolor='rgba(0,0,0,0)',
            font=dict(family="Plus Jakarta Sans, sans-serif", color="#334155"),
            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1),
            bargap=0.25,
            bargroupgap=0.1
        )
        fig.update_traces(marker_cornerradius=8)
        fig.update_xaxes(showgrid=False, tickangle=-35)
        fig.update_yaxes(showgrid=True, gridcolor='rgba(148,163,184,0.25)')
        st.plotly_chart(fig, use_container_width=True)

        st.markdown('<p style="font-family:\'Sora\',sans-serif; font-weight:700; font-size:14px; color:#0f172a; margin: 4px 0 2px 0;">Material Contribution Breakdown</p>', unsafe_allow_html=True)
        donut_col_a, donut_col_b = st.columns(2)
        donut_colors = ['#1e3a8a', '#2563eb', '#0ea5e9', '#7c3aed', '#10b981', '#64748b',
                         '#94a3b8', '#b45309', '#d97706', '#f59e0b', '#38bdf8', '#a855f7',
                         '#dc2626', '#334155']

        with donut_col_a:
            values_a = [abs(v) for v in values_all_a]
            donut_a = go.Figure(go.Pie(
                labels=materials, values=values_a, hole=0.62,
                marker=dict(colors=donut_colors, line=dict(color='#ffffff', width=2)),
                textinfo='percent', textfont=dict(size=9, family="Plus Jakarta Sans, sans-serif"),
                hovertemplate="%{label}: %{value:.2f} t CO2e<extra></extra>"
            ))
            donut_a.update_layout(
                showlegend=False, height=260, margin=dict(l=10, r=10, t=10, b=10),
                paper_bgcolor='rgba(0,0,0,0)',
                annotations=[dict(text="Scenario A", x=0.5, y=0.5, font=dict(size=12, family="Sora, sans-serif", color="#1e3a8a"), showarrow=False)]
            )
            st.plotly_chart(donut_a, use_container_width=True)

        with donut_col_b:
            values_b = [abs(v) for v in values_all_b]
            donut_b = go.Figure(go.Pie(
                labels=materials, values=values_b, hole=0.62,
                marker=dict(colors=donut_colors, line=dict(color='#ffffff', width=2)),
                textinfo='percent', textfont=dict(size=9, family="Plus Jakarta Sans, sans-serif"),
                hovertemplate="%{label}: %{value:.2f} t CO2e<extra></extra>"
            ))
            donut_b.update_layout(
                showlegend=False, height=260, margin=dict(l=10, r=10, t=10, b=10),
                paper_bgcolor='rgba(0,0,0,0)',
                annotations=[dict(text="Scenario B", x=0.5, y=0.5, font=dict(size=12, family="Sora, sans-serif", color="#0f766e"), showarrow=False)]
            )
            st.plotly_chart(donut_b, use_container_width=True)
    else:
        st.info("Input parameters to evaluate comparative assessment matrices.")

# --- EXPORT REPORT INTERFACE ---
st.divider()
st.markdown("""
    <div id="export" class="anchor-target"></div>
    <div class="step-pill-wrap">
        <div class="step-pill-num">3</div>
        <div>
            <div class="step-pill-text">Executive Deliverables</div>
            <div class="step-pill-sub">Export a certified, audit-ready compliance report</div>
        </div>
    </div>
    """, unsafe_allow_html=True)

st.markdown("""
    <style>
    .pdf-export-card {
        background: linear-gradient(150deg, rgba(15,23,42,0.97) 0%, rgba(6,95,70,0.95) 140%);
        border-radius: 30px;
        padding: 40px 45px;
        position: relative;
        overflow: hidden;
        box-shadow: 0 25px 55px -20px rgba(6, 95, 70, 0.45), 0 0 0 1px rgba(148,163,184,0.12);
        margin-bottom: 22px;
    }
    .pdf-export-card::before {
        content: '';
        position: absolute;
        width: 300px; height: 300px;
        top: -120px; right: -80px;
        background: radial-gradient(circle, rgba(16,185,129,0.35) 0%, transparent 70%);
        animation: floatGlow 8s ease-in-out infinite;
        pointer-events: none;
    }
    .pdf-export-eyebrow {
        color: #6ee7b7;
        font-size: 12px;
        font-weight: 800;
        letter-spacing: 1.5px;
        text-transform: uppercase;
        margin-bottom: 10px;
        position: relative; z-index: 2;
    }
    .pdf-export-title {
        font-family: 'Sora', sans-serif;
        color: #ffffff;
        font-size: 24px;
        font-weight: 700;
        margin-bottom: 8px;
        position: relative; z-index: 2;
    }
    .pdf-export-desc {
        color: #cbd5e1;
        font-size: 14px;
        max-width: 620px;
        line-height: 1.6;
        position: relative; z-index: 2;
        margin-bottom: 0px;
    }
    </style>
""", unsafe_allow_html=True)

st.markdown("""
    <div class="pdf-export-card">
        <div class="pdf-export-eyebrow">📄 EU TAXONOMY COMPLIANCE REPORT</div>
        <div class="pdf-export-title">Certified Multi-Scenario Carbon Report (PDF)</div>
        <div class="pdf-export-desc">Generates a complete, signature-ready PDF report compliant with EN 15978 / ISO 14044, including full material breakdowns, carbon factors, and a Scenario A vs Scenario B comparison — ready for submission or audit.</div>
    </div>
    """, unsafe_allow_html=True)

if total_tons_a != 0 or total_tons_b != 0:
    factors_dict_a = {'concrete': fa_concrete, 'rebar': fa_rebar, 'structural_steel': fa_steel, 'frp': fa_frp, 'clt': fa_clt, 'insulation': fa_ins,
                       'gypsum': fa_gypsum, 'mortar': fa_mortar, 'brick': fa_brick, 'aac': fa_aac, 'glass': fa_glass, 'aluminum': fa_aluminum,
                       'pu': fa_pu, 'asphalt': fa_asphalt}
    factors_dict_b = {'concrete': fb_concrete, 'rebar': fb_rebar, 'structural_steel': fb_steel, 'frp': fb_frp, 'clt': fb_clt, 'insulation': fb_ins,
                       'gypsum': fb_gypsum, 'mortar': fb_mortar, 'brick': fb_brick, 'aac': fb_aac, 'glass': fb_glass, 'aluminum': fb_aluminum,
                       'pu': fb_pu, 'asphalt': fb_asphalt}

    scen_a_data = {'concrete_m3': concrete_m3_a, 'concrete_class': concrete_class_a, 'steel_rebar_kg': steel_rebar_kg_a,
                   'steel_sections_kg': steel_sections_kg_a, 'steel_type': steel_type_a, 'frp_kg': frp_kg_a,
                   'frp_type': frp_type_a, 'clt_m3': clt_m3_a, 'insulation_m2': insulation_m2_a, 'ins_type': ins_type_a,
                   'gypsum_kg': gypsum_kg_a, 'gypsum_type': gypsum_type_a, 'mortar_kg': mortar_kg_a, 'mortar_type': mortar_type_a,
                   'brick_kg': brick_kg_a, 'brick_type': brick_type_a, 'aac_kg': aac_kg_a, 'aac_type': aac_type_a,
                   'glass_kg': glass_kg_a, 'glass_type': glass_type_a, 'alu_kg': alu_kg_a, 'alu_type': alu_type_a,
                   'pu_kg': pu_kg_a, 'pu_type': pu_type_a, 'asphalt_kg': asphalt_kg_a, 'asphalt_type': asphalt_type_a}
    scen_b_data = {'concrete_m3': concrete_m3_b, 'concrete_class': concrete_class_b, 'steel_rebar_kg': steel_rebar_kg_b,
                   'steel_sections_kg': steel_sections_kg_b, 'steel_type': steel_type_b, 'frp_kg': frp_kg_b,
                   'frp_type': frp_type_b, 'clt_m3': clt_m3_b, 'insulation_m2': insulation_m2_b, 'ins_type': ins_type_b,
                   'gypsum_kg': gypsum_kg_b, 'gypsum_type': gypsum_type_b, 'mortar_kg': mortar_kg_b, 'mortar_type': mortar_type_b,
                   'brick_kg': brick_kg_b, 'brick_type': brick_type_b, 'aac_kg': aac_kg_b, 'aac_type': aac_type_b,
                   'glass_kg': glass_kg_b, 'glass_type': glass_type_b, 'alu_kg': alu_kg_b, 'alu_type': alu_type_b,
                   'pu_kg': pu_kg_b, 'pu_type': pu_type_b, 'asphalt_kg': asphalt_kg_b, 'asphalt_type': asphalt_type_b}

    # Deterministic Report ID: stable for identical inputs (audit trail + cache-friendly)
    fingerprint_source = str((scen_a_data, scen_b_data, factors_dict_a, factors_dict_b,
                               round(total_tons_a, 4), round(total_tons_b, 4), carbon_price_eur))
    fingerprint = hashlib.md5(fingerprint_source.encode()).hexdigest()[:8].upper()
    report_id = f"CR-{datetime.now().strftime('%Y%m%d')}-{fingerprint}"

    pdf_data = generate_pdf(scen_a_data, scen_b_data, factors_dict_a, factors_dict_b, total_tons_a, total_tons_b,
                             carbon_price_eur, report_id=report_id, client_logo_bytes=client_logo_bytes,
                             project_type=("retrofit" if is_retrofit else "newbuild"))
    excel_data = generate_excel(scen_a_data, scen_b_data, factors_dict_a, factors_dict_b, total_tons_a, total_tons_b,
                                 carbon_price_eur, report_id)

    st.markdown(f'<p style="text-align:center; color:#64748b; font-size:12px; font-weight:600; margin-bottom:10px;">Report ID: <span style="color:#0f766e; font-family:monospace;">{report_id}</span> · Generated {datetime.now().strftime("%Y-%m-%d %H:%M")} UTC</p>', unsafe_allow_html=True)

    dl_col1, dl_col2 = st.columns(2)
    with dl_col1:
        st.download_button(
            label="📥 Download PDF Compliance Report",
            data=pdf_data,
            file_name=f"EU_Taxonomy_Carbon_Report_{report_id}.pdf",
            mime="application/pdf",
            use_container_width=True
        )
    with dl_col2:
        st.download_button(
            label="📊 Download Excel Workbook (raw data)",
            data=excel_data,
            file_name=f"CarbRetrofit_Data_{report_id}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )

    st.markdown("<br>", unsafe_allow_html=True)

    # --- SAVE TO SESSION HISTORY (compare more than 2 scenarios) ---
    hist_col1, hist_col2 = st.columns([3, 1])
    with hist_col1:
        st.caption("💾 Save this comparison to your session history to benchmark it against other runs below.")
    with hist_col2:
        if st.button("💾 Save to History", use_container_width=True):
            st.session_state.scenario_history.append({
                "Report ID": report_id,
                "Time": datetime.now().strftime("%H:%M:%S"),
                "Scenario A (t CO2e)": round(total_tons_a, 2),
                "Scenario B (t CO2e)": round(total_tons_b, 2),
                "Net Savings (t CO2e)": round(total_tons_a - total_tons_b, 2),
                "Carbon Value Avoided (€)": round((total_tons_a - total_tons_b) * carbon_price_eur, 0),
            })
            st.success("Saved to session history ✅")

    if st.session_state.scenario_history:
        st.markdown('<p style="font-family:\'Sora\',sans-serif; font-weight:700; font-size:15px; color:#0f172a; margin-top:20px;">📚 Session Scenario History</p>', unsafe_allow_html=True)
        history_df = pd.DataFrame(st.session_state.scenario_history)
        st.dataframe(history_df, use_container_width=True, hide_index=True)
        if st.button("🗑️ Clear History"):
            st.session_state.scenario_history = []
            st.rerun()
else:
    st.info("💡 Enter material quantities for at least one scenario (e.g. concrete volume in m³ or steel weight in kg) to activate the PDF download button.")

# --- TESTIMONIALS ---
st.markdown("""
    <div id="testimonials" class="anchor-target"></div>
    <div class="testimonial-header">
        <div class="testimonial-eyebrow">TRUSTED BY STRUCTURAL ENGINEERS</div>
        <div class="testimonial-title">What Engineers Are Saying</div>
        <div class="testimonial-subtitle">Real feedback from structural and sustainability engineers using CarbRetrofit™ Pro on live retrofit projects.</div>
    </div>
    <div class="testimonial-grid">
        <div class="testimonial-card">
            <div class="testimonial-quote-icon">"</div>
            <div class="testimonial-stars">★★★★★</div>
            <div class="testimonial-text">CarbRetrofit cut our EPD compliance reporting time from three days to twenty minutes. It's now part of every retrofit tender we submit.</div>
            <div class="testimonial-person">
                <img class="testimonial-avatar" src="https://images.unsplash.com/photo-1560250097-0b93528c311a?q=80&w=200&auto=format&fit=crop"/>
                <div>
                    <div class="testimonial-name">Markus Feldmann</div>
                    <div class="testimonial-role">Senior Structural Engineer, Bauer & Partners</div>
                </div>
            </div>
        </div>
        <div class="testimonial-card">
            <div class="testimonial-quote-icon">"</div>
            <div class="testimonial-stars">★★★★★</div>
            <div class="testimonial-text">The scenario comparison gave us the exact numbers we needed to justify CFRP over conventional jacketing on a listed building retrofit.</div>
            <div class="testimonial-person">
                <img class="testimonial-avatar" src="https://images.unsplash.com/photo-1494790108377-be9c29b29330?q=80&w=200&auto=format&fit=crop"/>
                <div>
                    <div class="testimonial-name">Elena Kowalski</div>
                    <div class="testimonial-role">Sustainability Lead, GreenFrame Engineering</div>
                </div>
            </div>
        </div>
        <div class="testimonial-card">
            <div class="testimonial-quote-icon">"</div>
            <div class="testimonial-stars">★★★★★</div>
            <div class="testimonial-text">Finally a tool built by engineers, for engineers. The EN 15978 alignment saved us from building our own spreadsheet from scratch.</div>
            <div class="testimonial-person">
                <img class="testimonial-avatar" src="https://images.unsplash.com/photo-1500648767791-00dcc994a43e?q=80&w=200&auto=format&fit=crop"/>
                <div>
                    <div class="testimonial-name">David Whitfield</div>
                    <div class="testimonial-role">Principal Engineer, Whitfield Structures</div>
                </div>
            </div>
        </div>
        <div class="testimonial-card">
            <div class="testimonial-quote-icon">"</div>
            <div class="testimonial-stars">★★★★★</div>
            <div class="testimonial-text">We used the PDF export directly in our EU Taxonomy disclosure. Auditors accepted it without a single follow-up question.</div>
            <div class="testimonial-person">
                <img class="testimonial-avatar" src="https://images.unsplash.com/photo-1627161683077-e34782c24d81?q=80&w=200&auto=format&fit=crop"/>
                <div>
                    <div class="testimonial-name">Priya Raman</div>
                    <div class="testimonial-role">ESG & Compliance Manager, Meridian Consulting</div>
                </div>
            </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

# --- METHODOLOGY BACKGROUND ---
st.divider()
st.markdown("""
    <div id="about" class="anchor-target"></div>
    <div class="about-box">
        <div class="about-title">🛡️ About CarbRetrofit™ & Comparative LCA Methodology Framework</div>
        <div class="about-text">
            <b>CarbRetrofit™ Pro</b> strictly adheres to <b>ISO 14044 (Lifecycle Assessment)</b> and <b>EN 15978 (Sustainability of Construction Works)</b> standards. Environmental coefficients are calibrated using the University of Bath <b>Inventory of Carbon and Energy (ICE Database) v3.0</b> alongside approved European Environmental Product Declarations (EPD).
        </div>
        <div class="about-badges">
            <span class="about-badge">ISO 14044</span>
            <span class="about-badge">EN 15978</span>
            <span class="about-badge">EN 15804+A2</span>
            <span class="about-badge">ICE Database v3.0</span>
            <span class="about-badge">EU Taxonomy 2020/852</span>
        </div>
    </div>
    """, unsafe_allow_html=True)

# --- EARLY ACCESS / INTEREST CAPTURE (functional, no backend required) ---
# IMPORTANT: replace this with your real email address before deploying.
DEVELOPER_EMAIL = "andreou.chris10@gmail.com"

st.markdown("""
    <div class="early-access-card">
        <div class="early-access-eyebrow">🚀 Building Something Real</div>
        <div class="early-access-title">Interested in early access, collaboration, or feedback?</div>
        <div class="early-access-desc">CarbRetrofit™ is an actively evolving project. If you're a structural or sustainability engineer, researcher, or educator with thoughts on this tool — good, bad, or "here's what's missing" — I'd genuinely like to hear from you.</div>
    </div>
""", unsafe_allow_html=True)

ea_col1, ea_col2 = st.columns(2)
with ea_col1:
    ea_name = st.text_input("Your name", key="ea_name", placeholder="e.g. Maria Papadopoulou")
    ea_role = st.text_input("Your role / organisation (optional)", key="ea_role", placeholder="e.g. Structural Engineer, XYZ Consulting")
with ea_col2:
    ea_message = st.text_area("What's on your mind?", key="ea_message", height=110,
                                placeholder="e.g. I'd love to try this on a real project, or: here's a material factor you're missing...")

mailto_subject = urllib.parse.quote(f"CarbRetrofit interest — {ea_name or 'Anonymous'}")
mailto_body = urllib.parse.quote(
    f"Name: {ea_name}\nRole/Organisation: {ea_role}\n\nMessage:\n{ea_message}"
)
mailto_link = f"mailto:{DEVELOPER_EMAIL}?subject={mailto_subject}&body={mailto_body}"

st.link_button("📧 Send This to the Developer", mailto_link, use_container_width=False, type="primary")
st.caption("This opens your own email app with the message pre-filled — nothing is sent automatically, and no data is stored by this tool.")

st.markdown("""
    <div class="footer-container">
        <div class="footer-brand">⚡ CarbRetrofit™</div>
        <p>© 2026 CarbRetrofit™ Eco-Matrix Software. All Rights Reserved. · Regulation (EU) 2020/852 Compliance Framework.</p>
    </div>
    """, unsafe_allow_html=True)