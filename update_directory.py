import os
import json
import csv
import time
import math
from datetime import datetime, timezone
from google import genai
from google.genai import errors
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from googleapiclient.http import MediaFileUpload
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, DoughnutChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import DataBarRule

client = genai.Client(api_key=os.environ["GEMINI_API_KEY"])
DRIVE_FOLDER_ID = "1THBLNRaprL9rkN6Eqtioa-o873nx3CmB"

PROMPT = """
You are a senior accounting technology analyst advising US CPA and bookkeeping firms.
Generate a JSON array of 15 verified, real-world AI software tools used in accounting, tax, audit, AP/AR, and month-end close in 2026.

Return ONLY valid JSON (no markdown fences) where each object has these exact keys:
- "slug": url-friendly lowercase identifier (e.g., "vic-ai")
- "name": official software name
- "category": one of ["Accounts Payable", "Month-End Close", "Tax Research & Prep", "Bookkeeping Automation", "Audit & Compliance", "FP&A & Advisory"]
- "starting_price_usd": integer monthly starting price in USD
- "pricing_model": concise billing structure (e.g., "Per entity + volume tier, ~$450/mo typical")
- "hidden_costs": onboarding, implementation, or seat minimum notes
- "summary": 2-sentence objective summary of what it automates for a CPA firm
- "integrations": array of ERP/accounting integrations (e.g., ["QuickBooks Online", "NetSuite", "Xero", "Sage Intacct"])
- "security_compliance": array of verified certifications (e.g., ["SOC 2 Type II", "ISO 27001", "GDPR"])
- "ai_data_privacy": explicit note on whether client financial data is excluded from LLM training
- "implementation_time": realistic setup duration (e.g., "1-2 weeks with chart-of-accounts mapping")
- "roi_metric": concrete time or cost reduction benchmark reported by firms
- "target_firm_size": e.g., "10-100 staff CPA firms"
- "is_pro_only": boolean (set false for the first 4 tools, true for the remaining 11 tools)
- "last_verified": today's date in YYYY-MM-DD format
"""

CATEGORIES = [
    "Accounts Payable",
    "Month-End Close",
    "Tax Research & Prep",
    "Bookkeeping Automation",
    "Audit & Compliance",
    "FP&A & Advisory",
]

CATEGORY_PILLS = {
    "Accounts Payable": ("DBEAFE", "1E40AF"),
    "Month-End Close": ("E0E7FF", "3730A3"),
    "Tax Research & Prep": ("FEF3C7", "92400E"),
    "Bookkeeping Automation": ("D1FAE5", "065F46"),
    "Audit & Compliance": ("FCE7F3", "9D174D"),
    "FP&A & Advisory": ("CCFBF1", "115E59"),
}


def generate_with_retry(prompt, model="gemini-3.5-flash-lite", max_attempts=5):
    for attempt in range(1, max_attempts + 1):
        try:
            return client.models.generate_content(
                model=model,
                contents=prompt,
            )
        except errors.ServerError as exc:
            if attempt == max_attempts:
                raise
            wait_seconds = 10 * attempt
            print(f"Attempt {attempt} hit temporary server load ({exc}). Retrying in {wait_seconds}s...")
            time.sleep(wait_seconds)


def hide_unused_bounds(ws, last_col, last_row, max_scan_cols=30, max_scan_rows=200):
    for c in range(last_col + 1, max_scan_cols + 1):
        ws.column_dimensions[get_column_letter(c)].hidden = True
    for r in range(last_row + 1, max_scan_rows + 1):
        ws.row_dimensions[r].hidden = True


def style_header_row(ws, row_idx, max_col):
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_side = Side(style="thin", color="1E293B")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[row_idx].height = 30


def fit_columns_and_rows(ws, start_row=1, col_widths=None, min_width=15, max_width=52, line_height=15.5, pad_pt=12):
    if col_widths:
        for col_idx, width in col_widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width
    else:
        for col_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(col_idx)
            if ws.column_dimensions[col_letter].hidden:
                continue
            longest = 0
            for r_idx in range(start_row, ws.max_row + 1):
                if ws.row_dimensions[r_idx].hidden:
                    continue
                val = str(ws.cell(row=r_idx, column=col_idx).value or "")
                if val.startswith("="):
                    val = "Sample Formula Output"
                for line in val.splitlines() or [""]:
                    if len(line) > longest:
                        longest = len(line)
            ws.column_dimensions[col_letter].width = max(min_width, min(max_width, longest + 5))

    for r_idx in range(start_row, ws.max_row + 1):
        if ws.row_dimensions[r_idx].hidden:
            continue
        max_lines = 1
        for c_idx in range(1, ws.max_column + 1):
            col_letter = get_column_letter(c_idx)
            if ws.column_dimensions[col_letter].hidden:
                continue
            val = str(ws.cell(row=r_idx, column=c_idx).value or "")
            if not val:
                continue
            display_val = "Detailed benchmark & compliance text value" if val.startswith("=") else val
            eff_width = max((ws.column_dimensions[col_letter].width or 18) - 3, 10)
            lines_in_cell = 0
            for paragraph in display_val.splitlines() or [""]:
                lines_in_cell += max(1, math.ceil(len(paragraph) / eff_width))
            if lines_in_cell > max_lines:
                max_lines = lines_in_cell

        current_h = ws.row_dimensions[r_idx].height or 20
        needed_h = max_lines * line_height + pad_pt
        if needed_h > current_h:
            ws.row_dimensions[r_idx].height = needed_h


def build_excel_workbook(tools, today_str, filename="LedgerStack_AI_Pro_Database.xlsx"):
    wb = openpyxl.Workbook()

    navy_banner = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    emerald_banner = PatternFill(start_color="065F46", end_color="065F46", fill_type="solid")
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    accent_fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
    selector_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")

    banner_title_font = Font(name="Calibri", size=15, bold=True, color="FFFFFF")
    banner_sub_font = Font(name="Calibri", size=10, italic=True, color="CBD5E1")
    section_font = Font(name="Calibri", size=12, bold=True, color="0F172A")
    body_font = Font(name="Calibri", size=10, color="1E293B")
    bold_body = Font(name="Calibri", size=10, bold=True, color="0F172A")

    thin_border = Border(
        left=Side(style="thin", color="E2E8F0"),
        right=Side(style="thin", color="E2E8F0"),
        top=Side(style="thin", color="E2E8F0"),
        bottom=Side(style="thin", color="E2E8F0"),
    )
    selector_border = Border(
        left=Side(style="medium", color="D97706"),
        right=Side(style="medium", color="D97706"),
        top=Side(style="medium", color="D97706"),
        bottom=Side(style="medium", color="D97706"),
    )

    last_data_row = len(tools) + 1

    # 1. EXECUTIVE SUMMARY
    ws_sum = wb.active
    ws_sum.title = "Executive_Summary"
    ws_sum.views.sheetView[0].showGridLines = False

    ws_sum.merge_cells("B2:L2")
    ws_sum["B2"] = "LEDGERSTACK AI PRO — CPA SOFTWARE INTELLIGENCE"
    ws_sum["B2"].font = banner_title_font
    ws_sum["B2"].fill = navy_banner
    ws_sum["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[2].height = 34

    ws_sum.merge_cells("B3:L3")
    ws_sum["B3"] = f"Weekly Verified Intelligence | Last Updated: {today_str} | Currency: USD"
    ws_sum["B3"].font = banner_sub_font
    ws_sum["B3"].fill = navy_banner
    ws_sum["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_sum.row_dimensions[3].height = 22

    kpi_specs = [
        ("B", "C", "AUDITED TOOLS", f"=COUNTA(Full_Database!A2:A{last_data_row})", "#,##0", "065F46", "ECFDF5"),
        ("D", "E", "AVG. STARTING / MO", f"=AVERAGE(Full_Database!C2:C{last_data_row})", "$#,##0", "92400E", "FEF3C7"),
        ("F", "G", "SOC 2 TYPE II", f'=COUNTIF(Full_Database!H2:H{last_data_row},"*SOC 2 Type II*")/COUNTA(Full_Database!A2:A{last_data_row})', "0.0%", "1E40AF", "DBEAFE"),
        ("H", "I", "PRICE RANGE / MO", f'=TEXT(MIN(Full_Database!C2:C{last_data_row}),"$#,##0")&" – "&TEXT(MAX(Full_Database!C2:C{last_data_row}),"$#,##0")', "@", "115E59", "CCFBF1"),
    ]
    ws_sum.row_dimensions[5].height = 20
    ws_sum.row_dimensions[6].height = 32
    for start_c, end_c, lbl, formula, fmt, fg_hex, bg_hex in kpi_specs:
        ws_sum.merge_cells(f"{start_c}5:{end_c}5")
        ws_sum.merge_cells(f"{start_c}6:{end_c}6")
        c_lbl = ws_sum[f"{start_c}5"]
        c_lbl.value = lbl
        c_lbl.font = Font(name="Calibri", size=9, bold=True, color=fg_hex)
        c_lbl.fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
        c_lbl.alignment = Alignment(horizontal="center", vertical="center")

        c_val = ws_sum[f"{start_c}6"]
        c_val.value = formula
        c_val.font = Font(name="Calibri", size=14, bold=True, color="0F172A")
        c_val.fill = white_fill
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.number_format = fmt

    ws_sum["B8"] = "Category Breakdown & Pricing Benchmarks"
    ws_sum["B8"].font = section_font
    ws_sum.row_dimensions[8].height = 24

    cat_headers = ["Category", "Tools", "Avg. $/Mo", "SOC 2"]
    for idx, text in enumerate(cat_headers, start=2):
        c = ws_sum.cell(row=9, column=idx, value=text)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = emerald_banner
        c.alignment = Alignment(horizontal="center" if idx > 2 else "left", vertical="center")
        c.border = thin_border
    ws_sum.row_dimensions[9].height = 26

    start_cat_row = 10
    for offset, cat_name in enumerate(CATEGORIES):
        r = start_cat_row + offset
        fill = zebra_fill if offset % 2 == 1 else white_fill
        pill_bg, pill_fg = CATEGORY_PILLS.get(cat_name, ("F1F5F9", "0F172A"))

        c_cat = ws_sum.cell(row=r, column=2, value=cat_name)
        c_cnt = ws_sum.cell(row=r, column=3, value=f'=COUNTIF(Full_Database!$B$2:$B${last_data_row}, B{r})')
        c_avg = ws_sum.cell(row=r, column=4, value=f'=IFERROR(AVERAGEIF(Full_Database!$B$2:$B${last_data_row}, B{r}, Full_Database!$C$2:$C${last_data_row}), 0)')
        c_soc = ws_sum.cell(row=r, column=5, value=f'=COUNTIFS(Full_Database!$B$2:$B${last_data_row}, B{r}, Full_Database!$H$2:$H${last_data_row}, "*SOC 2 Type II*")')

        c_cat.font = Font(name="Calibri", size=10, bold=True, color=pill_fg)
        c_cat.fill = PatternFill(start_color=pill_bg, end_color=pill_bg, fill_type="solid")
        c_cat.border = thin_border

        for cell in (c_cnt, c_avg, c_soc):
            cell.font = body_font
            cell.fill = fill
            cell.border = thin_border

        c_cnt.alignment = Alignment(horizontal="center", vertical="center")
        c_avg.alignment = Alignment(horizontal="right", vertical="center")
        c_soc.alignment = Alignment(horizontal="center", vertical="center")
        c_cnt.number_format = "#,##0"
        c_avg.number_format = "$#,##0"
        c_soc.number_format = "#,##0"
        ws_sum.row_dimensions[r].height = 23

    end_cat_row = start_cat_row + len(CATEGORIES) - 1
    tot_row = end_cat_row + 1
    ws_sum.cell(row=tot_row, column=2, value="Total / Average")
    ws_sum.cell(row=tot_row, column=3, value=f"=SUM(C{start_cat_row}:C{end_cat_row})").number_format = "#,##0"
    ws_sum.cell(row=tot_row, column=4, value=f"=AVERAGE(D{start_cat_row}:D{end_cat_row})").number_format = "$#,##0"
    ws_sum.cell(row=tot_row, column=5, value=f"=SUM(E{start_cat_row}:E{end_cat_row})").number_format = "#,##0"
    for col in range(2, 6):
        cell = ws_sum.cell(row=tot_row, column=col)
        cell.font = bold_body
        cell.fill = accent_fill
        cell.border = thin_border
        if col > 2:
            cell.alignment = Alignment(horizontal="right" if col == 4 else "center", vertical="center")
    ws_sum.row_dimensions[tot_row].height = 25

    col_chart = BarChart()
    col_chart.type = "col"
    col_chart.style = 11
    col_chart.title = "Avg. Starting Price by Category (USD/mo)"
    col_chart.y_axis.title = "USD / Month"
    col_chart.x_axis.title = None
    col_chart.legend = None
    col_chart.width = 20
    col_chart.height = 11
    col_chart.add_data(Reference(ws_sum, min_col=4, min_row=9, max_row=end_cat_row), titles_from_data=True)
    col_chart.set_categories(Reference(ws_sum, min_col=2, min_row=10, max_row=end_cat_row))
    ws_sum.add_chart(col_chart, "G8")

    ws_sum.column_dimensions["B"].width = 26
    ws_sum.column_dimensions["C"].width = 14
    ws_sum.column_dimensions["D"].width = 15
    ws_sum.column_dimensions["E"].width = 14
    ws_sum.column_dimensions["F"].width = 14
    hide_unused_bounds(ws_sum, last_col=12, last_row=22)

    # 2. TOOL INSPECTOR
    ws_insp = wb.create_sheet(title="Tool_Inspector")
    ws_insp.views.sheetView[0].showGridLines = False

    ws_insp.merge_cells("B2:D2")
    ws_insp["B2"] = "SINGLE TOOL INSPECTOR"
    ws_insp["B2"].font = banner_title_font
    ws_insp["B2"].fill = navy_banner
    ws_insp["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_insp.row_dimensions[2].height = 34

    ws_insp.merge_cells("B3:D3")
    ws_insp["B3"] = "Select a software tool from the dropdown below to inspect its complete CPA profile."
    ws_insp["B3"].font = banner_sub_font
    ws_insp["B3"].fill = navy_banner
    ws_insp["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_insp.row_dimensions[3].height = 22

    ws_insp["B5"] = "Selected Software"
    ws_insp["B5"].font = Font(name="Calibri", size=11, bold=True, color="065F46")
    ws_insp["B5"].fill = accent_fill
    ws_insp["B5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_insp["B5"].border = thin_border

    ws_insp.merge_cells("C5:D5")
    default_tool = tools[0]["name"] if tools else ""
    ws_insp["C5"] = default_tool
    ws_insp["C5"].font = Font(name="Calibri", size=12, bold=True, color="0F172A")
    ws_insp["C5"].fill = selector_fill
    ws_insp["C5"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_insp["C5"].border = selector_border
    ws_insp["D5"].border = selector_border
    ws_insp.row_dimensions[5].height = 30

    dv = DataValidation(
        type="list",
        formula1=f"=Full_Database!$A$2:$A${last_data_row}",
        allow_blank=False,
    )
    dv.promptTitle = "Select Tool"
    dv.prompt = "Choose a tool (e.g., Vic.ai or FloQast) to inspect its profile."
    ws_insp.add_data_validation(dv)
    dv.add(ws_insp["C5"])

    inspector_fields = [
        ("Category", 2, "@"),
        ("Starting Price (USD/mo)", 3, "$#,##0"),
        ("Pricing Model", 4, "@"),
        ("Hidden / Onboarding Costs", 5, "@"),
        ("CPA Workflow Summary", 6, "@"),
        ("ERP Integrations", 7, "@"),
        ("Security & Compliance", 8, "@"),
        ("AI Data Privacy & Training Policy", 9, "@"),
        ("Implementation Time", 10, "@"),
        ("Reported ROI Benchmark", 11, "@"),
        ("Target Firm Size", 12, "@"),
        ("Last Verified", 13, "@"),
    ]

    for idx, (label, col_idx, num_fmt) in enumerate(inspector_fields, start=7):
        fill = zebra_fill if idx % 2 == 1 else white_fill
        ws_insp.merge_cells(start_row=idx, start_column=3, end_row=idx, end_column=4)

        lbl = ws_insp.cell(row=idx, column=2, value=label)
        lbl.font = bold_body
        lbl.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
        lbl.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
        lbl.border = thin_border

        col_let = get_column_letter(col_idx)
        formula = (
            f'=IF($C$5="","",IFERROR('
            f'INDEX(Full_Database!${col_let}$2:${col_let}${last_data_row},MATCH($C$5,Full_Database!$A$2:$A${last_data_row},0)),'
            f'"Not found"))'
        )
        val = ws_insp.cell(row=idx, column=3, value=formula)
        val.font = bold_body if col_idx == 3 else body_font
        val.fill = fill
        val.border = thin_border
        ws_insp.cell(row=idx, column=4).fill = fill
        ws_insp.cell(row=idx, column=4).border = thin_border

        if num_fmt != "@":
            val.number_format = num_fmt
            val.alignment = Alignment(horizontal="left", vertical="top", indent=1)
        else:
            val.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    insp_widths = {2: 32, 3: 42, 4: 42}
    fit_columns_and_rows(ws_insp, start_row=7, col_widths=insp_widths, line_height=16, pad_pt=14)
    hide_unused_bounds(ws_insp, last_col=4, last_row=20)

    # 3. FULL DATABASE
    ws_full = wb.create_sheet(title="Full_Database")
    ws_full.views.sheetView[0].showGridLines = True
    full_headers = [
        "Software Name", "Category", "Starting Price (USD/mo)", "Pricing Model",
        "Hidden / Onboarding Costs", "CPA Workflow Summary", "ERP Integrations",
        "Security & Compliance", "AI Data Privacy & Training Policy",
        "Implementation Time", "Reported ROI Benchmark", "Target Firm Size", "Last Verified"
    ]
    ws_full.append(full_headers)
    style_header_row(ws_full, 1, len(full_headers))
    ws_full.freeze_panes = "A2"
    ws_full.auto_filter.ref = f"A1:M{last_data_row}"

    for idx, t in enumerate(tools, start=2):
        fill = zebra_fill if idx % 2 == 0 else white_fill
        cat_name = t.get("category", "")
        pill_bg, pill_fg = CATEGORY_PILLS.get(cat_name, ("F1F5F9", "0F172A"))

        row_vals = [
            t.get("name", ""),
            cat_name,
            int(t.get("starting_price_usd", 0) or 0),
            t.get("pricing_model", ""),
            t.get("hidden_costs", ""),
            t.get("summary", ""),
            ", ".join(t.get("integrations", [])),
            ", ".join(t.get("security_compliance", [])),
            t.get("ai_data_privacy", ""),
            t.get("implementation_time", ""),
            t.get("roi_metric", ""),
            t.get("target_firm_size", ""),
            t.get("last_verified", today_str),
        ]
        ws_full.append(row_vals)
        for col in range(1, len(full_headers) + 1):
            cell = ws_full.cell(row=idx, column=col)
            cell.font = bold_body if col == 1 else body_font
            cell.fill = fill
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if col == 2:
                cell.fill = PatternFill(start_color=pill_bg, end_color=pill_bg, fill_type="solid")
                cell.font = Font(name="Calibri", size=10, bold=True, color=pill_fg)
            elif col == 3:
                cell.number_format = "$#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="top")

    full_widths = {
        1: 22, 2: 24, 3: 18, 4: 32, 5: 34, 6: 48,
        7: 34, 8: 28, 9: 46, 10: 28, 11: 38, 12: 24, 13: 15
    }
    fit_columns_and_rows(ws_full, start_row=2, col_widths=full_widths, line_height=15.5, pad_pt=14)
    ws_full.conditional_formatting.add(
        f"C2:C{last_data_row}",
        DataBarRule(start_type="min", end_type="max", color="10B981", showValue=True),
    )
    hide_unused_bounds(ws_full, last_col=len(full_headers), last_row=last_data_row)

    # 4. COMPLIANCE & ERP MATRIX + DOUGHNUT CHART
    ws_comp = wb.create_sheet(title="Compliance_&_ERP_Matrix")
    ws_comp.views.sheetView[0].showGridLines = True
    comp_headers = [
        "Software Name", "Category", "Security & Compliance",
        "AI Data Privacy & Training Policy", "ERP Integrations", "Implementation Time"
    ]
    ws_comp.append(comp_headers)
    style_header_row(ws_comp, 1, len(comp_headers))
    ws_comp.freeze_panes = "A2"

    for idx, t in enumerate(tools, start=2):
        fill = zebra_fill if idx % 2 == 0 else white_fill
        cat_name = t.get("category", "")
        pill_bg, pill_fg = CATEGORY_PILLS.get(cat_name, ("F1F5F9", "0F172A"))
        vals = [
            t.get("name", ""),
            cat_name,
            ", ".join(t.get("security_compliance", [])),
            t.get("ai_data_privacy", ""),
            ", ".join(t.get("integrations", [])),
            t.get("implementation_time", ""),
        ]
        ws_comp.append(vals)
        for col in range(1, len(comp_headers) + 1):
            cell = ws_comp.cell(row=idx, column=col)
            cell.font = bold_body if col == 1 else body_font
            cell.fill = fill
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if col == 2:
                cell.fill = PatternFill(start_color=pill_bg, end_color=pill_bg, fill_type="solid")
                cell.font = Font(name="Calibri", size=10, bold=True, color=pill_fg)

    comp_widths = {1: 22, 2: 24, 3: 30, 4: 48, 5: 36, 6: 30}
    fit_columns_and_rows(ws_comp, start_row=2, col_widths=comp_widths, line_height=15.5, pad_pt=14)

    doughnut = DoughnutChart()
    doughnut.title = "Tools Mix by Accounting Category"
    doughnut.style = 10
    doughnut.width = 17
    doughnut.height = 11
    doughnut.add_data(Reference(ws_sum, min_col=3, min_row=9, max_row=end_cat_row), titles_from_data=True)
    doughnut.set_categories(Reference(ws_sum, min_col=2, min_row=10, max_row=end_cat_row))
    ws_comp.add_chart(doughnut, f"A{last_data_row + 2}")
    hide_unused_bounds(ws_comp, last_col=len(comp_headers), last_row=last_data_row + 24)

    # 5. PRICING & ROI BENCHMARKS + HORIZONTAL BAR CHART
    ws_roi = wb.create_sheet(title="Pricing_&_ROI_Benchmarks")
    ws_roi.views.sheetView[0].showGridLines = True
    roi_headers = [
        "Software Name", "Category", "Starting Price (USD/mo)",
        "Pricing Model", "Hidden / Onboarding Costs", "Reported ROI Benchmark", "Target Firm Size"
    ]
    ws_roi.append(roi_headers)
    style_header_row(ws_roi, 1, len(roi_headers))
    ws_roi.freeze_panes = "A2"

    for idx, t in enumerate(tools, start=2):
        fill = zebra_fill if idx % 2 == 0 else white_fill
        cat_name = t.get("category", "")
        pill_bg, pill_fg = CATEGORY_PILLS.get(cat_name, ("F1F5F9", "0F172A"))
        vals = [
            t.get("name", ""),
            cat_name,
            int(t.get("starting_price_usd", 0) or 0),
            t.get("pricing_model", ""),
            t.get("hidden_costs", ""),
            t.get("roi_metric", ""),
            t.get("target_firm_size", ""),
        ]
        ws_roi.append(vals)
        for col in range(1, len(roi_headers) + 1):
            cell = ws_roi.cell(row=idx, column=col)
            cell.font = bold_body if col == 1 else body_font
            cell.fill = fill
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if col == 2:
                cell.fill = PatternFill(start_color=pill_bg, end_color=pill_bg, fill_type="solid")
                cell.font = Font(name="Calibri", size=10, bold=True, color=pill_fg)
            elif col == 3:
                cell.number_format = "$#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="top")

    roi_widths = {1: 22, 2: 24, 3: 18, 4: 34, 5: 36, 6: 40, 7: 26}
    fit_columns_and_rows(ws_roi, start_row=2, col_widths=roi_widths, line_height=15.5, pad_pt=14)

    bar_h = BarChart()
    bar_h.type = "bar"
    bar_h.style = 12
    bar_h.title = "Starting Monthly Price by Tool (USD)"
    bar_h.x_axis.title = "USD / Month"
    bar_h.y_axis.title = None
    bar_h.legend = None
    bar_h.width = 21
    bar_h.height = 12
    bar_h.add_data(Reference(ws_roi, min_col=3, min_row=1, max_row=last_data_row), titles_from_data=True)
    bar_h.set_categories(Reference(ws_roi, min_col=1, min_row=2, max_row=last_data_row))
    ws_roi.add_chart(bar_h, f"A{last_data_row + 2}")
    hide_unused_bounds(ws_roi, last_col=len(roi_headers), last_row=last_data_row + 28)

    wb.save(filename)


def upload_to_google_drive(filepath, folder_id):
    raw_creds = os.environ.get("GDRIVE_SERVICE_ACCOUNT_JSON", "").strip()
    if not raw_creds:
        print("GDRIVE_SERVICE_ACCOUNT_JSON not set; skipping Google Drive sync.")
        return

    creds_info = json.loads(raw_creds)
    sa_email = creds_info.get("client_email", "(unknown)")
    creds = service_account.Credentials.from_service_account_info(
        creds_info,
        scopes=["https://www.googleapis.com/auth/drive"],
    )
    drive_service = build("drive", "v3", credentials=creds)

    try:
        folder_meta = drive_service.files().get(
            fileId=folder_id,
            fields="id, name, mimeType",
            supportsAllDrives=True,
        ).execute()
        print(f"Connected to Drive folder '{folder_meta.get('name')}' as {sa_email}")
    except HttpError as exc:
        print(
            f"WARNING: Cannot access Drive folder '{folder_id}' as {sa_email} ({exc}). "
            f"Share that folder with {sa_email} as Editor to enable automatic Drive uploads."
        )
        return

    filename = os.path.basename(filepath)
    media = MediaFileUpload(
        filepath,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        resumable=True,
    )

    query = f"name = '{filename}' and '{folder_id}' in parents and trashed = false"
    existing = drive_service.files().list(
        q=query,
        fields="files(id, name)",
        includeItemsFromAllDrives=True,
        supportsAllDrives=True,
    ).execute().get("files", [])

    if existing:
        file_id = existing[0]["id"]
        drive_service.files().update(
            fileId=file_id,
            media_body=media,
            supportsAllDrives=True,
        ).execute()
        print(f"Updated existing Google Drive file: {filename} ({file_id})")
    else:
        metadata = {"name": filename, "parents": [folder_id]}
        created = drive_service.files().create(
            body=metadata,
            media_body=media,
            fields="id",
            supportsAllDrives=True,
        ).execute()
        print(f"Uploaded new Google Drive file: {filename} ({created.get('id')})")


def main():
    today = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    response = generate_with_retry(PROMPT, model="gemini-3.5-flash-lite", max_attempts=5)
    raw = response.text.strip().removeprefix("```json").removesuffix("```").strip()
    tools = json.loads(raw)

    for item in tools:
        item["last_verified"] = today

    with open("tools.json", "w", encoding="utf-8") as f:
        json.dump(tools, f, indent=2, ensure_ascii=False)

    csv_fields = [
        "name", "category", "starting_price_usd", "pricing_model", "hidden_costs",
        "summary", "integrations", "security_compliance", "ai_data_privacy",
        "implementation_time", "roi_metric", "target_firm_size", "last_verified"
    ]
    with open("pro_database.csv", "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=csv_fields)
        writer.writeheader()
        for t in tools:
            row = {k: t.get(k, "") for k in csv_fields}
            row["integrations"] = ", ".join(t.get("integrations", []))
            row["security_compliance"] = ", ".join(t.get("security_compliance", []))
            writer.writerow(row)

    xlsx_file = "LedgerStack_AI_Pro_Database.xlsx"
    build_excel_workbook(tools, today, xlsx_file)
    upload_to_google_drive(xlsx_file, DRIVE_FOLDER_ID)

    base_url = "https://ledgerstack-ai.vercel.app"
    urls = [f"  <url><loc>{base_url}/</loc><lastmod>{today}</lastmod><priority>1.0</priority></url>"]
    for t in tools:
        urls.append(f"  <url><loc>{base_url}/?tool={t['slug']}</loc><lastmod>{today}</lastmod><priority>0.8</priority></url>")

    sitemap = '<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n' + "\n".join(urls) + "\n</urlset>\n"
    with open("sitemap.xml", "w", encoding="utf-8") as f:
        f.write(sitemap)


if __name__ == "__main__":
    main()
