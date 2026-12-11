import os
import json
import csv
import time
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
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation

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


def style_header_row(ws, row_idx, max_col):
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    thin_side = Side(style="thin", color="334155")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[row_idx].height = 26


def auto_fit_columns(ws, min_width=14, max_width=48):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = 0
        for cell in col:
            val = str(cell.value or "")
            if val.startswith("="):
                val = "123456789012"
            first_line = max((len(line) for line in val.splitlines()), default=0)
            if first_line > max_len:
                max_len = first_line
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, max_len + 4))


def build_excel_workbook(tools, today_str, filename="LedgerStack_AI_Pro_Database.xlsx"):
    wb = openpyxl.Workbook()

    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    accent_fill = PatternFill(start_color="ECFDF5", end_color="ECFDF5", fill_type="solid")
    selector_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    title_font = Font(name="Calibri", size=16, bold=True, color="0F172A")
    subtitle_font = Font(name="Calibri", size=10, italic=True, color="475569")
    section_font = Font(name="Calibri", size=12, bold=True, color="065F46")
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

    ws_sum = wb.active
    ws_sum.title = "Executive_Summary"
    ws_sum.views.sheetView[0].showGridLines = True

    ws_sum["B2"] = "LEDGERSTACK AI PRO — CPA SOFTWARE INTELLIGENCE"
    ws_sum["B2"].font = title_font
    ws_sum["B3"] = f"Verified Intelligence Workbook | Last Updated: {today_str} | Currency: USD"
    ws_sum["B3"].font = subtitle_font

    kpi_headers = ["Total Audited Tools", "Avg. Starting Price / Mo", "SOC 2 Type II Coverage"]
    kpi_formulas = [
        "=COUNTA(Full_Database!A2:A100)",
        "=AVERAGE(Full_Database!C2:C100)",
        '=COUNTIF(Full_Database!H2:H100,"*SOC 2 Type II*")/COUNTA(Full_Database!A2:A100)',
    ]
    kpi_formats = ["#,##0", "$#,##0", "0.0%"]

    for idx, (label, formula, num_fmt) in enumerate(zip(kpi_headers, kpi_formulas, kpi_formats), start=2):
        lbl_cell = ws_sum.cell(row=5, column=idx, value=label)
        lbl_cell.font = Font(name="Calibri", size=9, bold=True, color="065F46")
        lbl_cell.fill = accent_fill
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center")
        lbl_cell.border = thin_border

        val_cell = ws_sum.cell(row=6, column=idx, value=formula)
        val_cell.font = Font(name="Calibri", size=14, bold=True, color="0F172A")
        val_cell.fill = white_fill
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        val_cell.number_format = num_fmt
        val_cell.border = thin_border

    ws_sum.row_dimensions[5].height = 20
    ws_sum.row_dimensions[6].height = 28

    ws_sum["B8"] = "Category Breakdown & Pricing Benchmarks"
    ws_sum["B8"].font = section_font

    cat_headers = ["Category", "Tools Count", "Avg. Starting Price ($/mo)", "SOC 2 Type II Count"]
    for idx, text in enumerate(cat_headers, start=2):
        c = ws_sum.cell(row=9, column=idx, value=text)
        c.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        c.alignment = Alignment(horizontal="center" if idx > 2 else "left", vertical="center")
        c.border = thin_border
    ws_sum.row_dimensions[9].height = 24

    start_cat_row = 10
    for offset, cat_name in enumerate(CATEGORIES):
        r = start_cat_row + offset
        fill = zebra_fill if offset % 2 == 1 else white_fill

        c_cat = ws_sum.cell(row=r, column=2, value=cat_name)
        c_cnt = ws_sum.cell(row=r, column=3, value=f'=COUNTIF(Full_Database!$B$2:$B$100, B{r})')
        c_avg = ws_sum.cell(row=r, column=4, value=f'=IFERROR(AVERAGEIF(Full_Database!$B$2:$B$100, B{r}, Full_Database!$C$2:$C$100), 0)')
        c_soc = ws_sum.cell(row=r, column=5, value=f'=COUNTIFS(Full_Database!$B$2:$B$100, B{r}, Full_Database!$H$2:$H$100, "*SOC 2 Type II*")')

        c_cat.font = bold_body
        c_cnt.font = body_font
        c_avg.font = body_font
        c_soc.font = body_font

        c_cnt.alignment = Alignment(horizontal="center")
        c_avg.alignment = Alignment(horizontal="right")
        c_soc.alignment = Alignment(horizontal="center")

        c_cnt.number_format = "#,##0"
        c_avg.number_format = "$#,##0"
        c_soc.number_format = "#,##0"

        for cell in (c_cat, c_cnt, c_avg, c_soc):
            cell.fill = fill
            cell.border = thin_border
        ws_sum.row_dimensions[r].height = 20

    end_cat_row = start_cat_row + len(CATEGORIES) - 1
    tot_row = end_cat_row + 1
    ws_sum.cell(row=tot_row, column=2, value="Total / Overall Average").font = bold_body
    ws_sum.cell(row=tot_row, column=3, value=f"=SUM(C{start_cat_row}:C{end_cat_row})").number_format = "#,##0"
    ws_sum.cell(row=tot_row, column=4, value=f"=AVERAGE(D{start_cat_row}:D{end_cat_row})").number_format = "$#,##0"
    ws_sum.cell(row=tot_row, column=5, value=f"=SUM(E{start_cat_row}:E{end_cat_row})").number_format = "#,##0"
    for col in range(2, 6):
        cell = ws_sum.cell(row=tot_row, column=col)
        cell.font = bold_body
        cell.fill = accent_fill
        cell.border = thin_border
        if col > 2:
            cell.alignment = Alignment(horizontal="right" if col == 4 else "center")
    ws_sum.row_dimensions[tot_row].height = 22

    chart = BarChart()
    chart.type = "col"
    chart.style = 10
    chart.title = "Avg. Starting Monthly Price by Category (USD)"
    chart.y_axis.title = "USD / Month"
    chart.x_axis.title = "Category"
    chart.legend = None
    chart.width = 18
    chart.height = 10

    data_ref = Reference(ws_sum, min_col=4, min_row=9, max_row=end_cat_row)
    cats_ref = Reference(ws_sum, min_col=2, min_row=10, max_row=end_cat_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)
    ws_sum.add_chart(chart, "G5")

    ws_insp = wb.create_sheet(title="Tool_Inspector")
    ws_insp.views.sheetView[0].showGridLines = True

    ws_insp["B2"] = "SINGLE TOOL DEEP-DIVE INSPECTOR"
    ws_insp["B2"].font = title_font
    ws_insp["B3"] = "Select a software tool from the dropdown below to inspect its full CPA brief."
    ws_insp["B3"].font = subtitle_font

    ws_insp["B5"] = "Selected Tool:"
    ws_insp["B5"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws_insp["B5"].fill = accent_fill
    ws_insp["B5"].alignment = Alignment(horizontal="left", vertical="center")
    ws_insp["B5"].border = thin_border

    default_tool = tools[0]["name"] if tools else ""
    ws_insp["C5"] = default_tool
    ws_insp["C5"].font = Font(name="Calibri", size=11, bold=True, color="0F172A")
    ws_insp["C5"].fill = selector_fill
    ws_insp["C5"].alignment = Alignment(horizontal="left", vertical="center")
    ws_insp["C5"].border = selector_border
    ws_insp.row_dimensions[5].height = 26

    dv = DataValidation(
        type="list",
        formula1="=Full_Database!$A$2:$A$100",
        allow_blank=False,
    )
    dv.promptTitle = "Select Tool"
    dv.prompt = "Choose a software tool (e.g., Vic.ai or FloQast) to load its profile."
    ws_insp.add_data_validation(dv)
    dv.add(ws_insp["C5"])

    inspector_fields = [
        ("Category", 2, "@", 24),
        ("Starting Price (USD/mo)", 3, "$#,##0", 24),
        ("Pricing Model", 4, "@", 34),
        ("Hidden / Onboarding Costs", 5, "@", 36),
        ("CPA Workflow Summary", 6, "@", 54),
        ("ERP Integrations", 7, "@", 36),
        ("Security & Compliance", 8, "@", 36),
        ("AI Data Privacy & Training Policy", 9, "@", 54),
        ("Implementation Time", 10, "@", 34),
        ("Reported ROI Benchmark", 11, "@", 44),
        ("Target Firm Size", 12, "@", 30),
        ("Last Verified", 13, "@", 22),
    ]

    for idx, (label, col_idx, num_fmt, row_h) in enumerate(inspector_fields, start=7):
        fill = zebra_fill if idx % 2 == 1 else white_fill
        lbl = ws_insp.cell(row=idx, column=2, value=label)
        lbl.font = bold_body
        lbl.fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
        lbl.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        lbl.border = thin_border

        col_let = get_column_letter(col_idx)
        formula = (
            f'=IF($C$5="","",IFERROR('
            f'INDEX(Full_Database!${col_let}$2:${col_let}$100,MATCH($C$5,Full_Database!$A$2:$A$100,0)),'
            f'"Not found"))'
        )
        val = ws_insp.cell(row=idx, column=3, value=formula)
        val.font = body_font
        val.fill = fill
        val.border = thin_border
        if num_fmt != "@":
            val.number_format = num_fmt
            val.alignment = Alignment(horizontal="left", vertical="top")
        else:
            val.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws_insp.row_dimensions[idx].height = row_h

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
    ws_full.auto_filter.ref = f"A1:M{len(tools) + 1}"

    for idx, t in enumerate(tools, start=2):
        fill = zebra_fill if idx % 2 == 0 else white_fill
        row_vals = [
            t.get("name", ""),
            t.get("category", ""),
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
        ws_full.row_dimensions[idx].height = 34
        for col in range(1, len(full_headers) + 1):
            cell = ws_full.cell(row=idx, column=col)
            cell.font = bold_body if col == 1 else body_font
            cell.fill = fill
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if col == 3:
                cell.number_format = "$#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="top")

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
        vals = [
            t.get("name", ""),
            t.get("category", ""),
            ", ".join(t.get("security_compliance", [])),
            t.get("ai_data_privacy", ""),
            ", ".join(t.get("integrations", [])),
            t.get("implementation_time", ""),
        ]
        ws_comp.append(vals)
        ws_comp.row_dimensions[idx].height = 32
        for col in range(1, len(comp_headers) + 1):
            cell = ws_comp.cell(row=idx, column=col)
            cell.font = bold_body if col == 1 else body_font
            cell.fill = fill
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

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
        vals = [
            t.get("name", ""),
            t.get("category", ""),
            int(t.get("starting_price_usd", 0) or 0),
            t.get("pricing_model", ""),
            t.get("hidden_costs", ""),
            t.get("roi_metric", ""),
            t.get("target_firm_size", ""),
        ]
        ws_roi.append(vals)
        ws_roi.row_dimensions[idx].height = 30
        for col in range(1, len(roi_headers) + 1):
            cell = ws_roi.cell(row=idx, column=col)
            cell.font = bold_body if col == 1 else body_font
            cell.fill = fill
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if col == 3:
                cell.number_format = "$#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="top")

    for sheet in wb.worksheets:
        auto_fit_columns(sheet)

    ws_insp.column_dimensions["B"].width = 34
    ws_insp.column_dimensions["C"].width = 62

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
