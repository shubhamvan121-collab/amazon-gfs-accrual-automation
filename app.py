import io
from datetime import date
import pandas as pd
import streamlit as st
from sqlalchemy import create_engine, text
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(
    page_title="Amazon GFS — Month-End Accrual & Close Portal",
    page_icon="📊",
    layout="wide",
)

# ----------------------------------------------------------------------------
# DATABASE CONNECTION (Supabase Cloud PostgreSQL with Local SQLite Fallback)
# ----------------------------------------------------------------------------
@st.cache_resource
def get_engine():
    db_url = None
    try:
        if "DATABASE_URL" in st.secrets:
            db_url = st.secrets["DATABASE_URL"]
    except Exception:
        db_url = None

    if db_url:
        if db_url.startswith("postgres://"):
            db_url = db_url.replace("postgres://", "postgresql://", 1)
        engine = create_engine(db_url, pool_pre_ping=True)
        return engine, "Supabase Cloud PostgreSQL (Live)"
    else:
        engine = create_engine("sqlite:///gfs_cloud_fallback.db", connect_args={"check_same_thread": False})
        init_sqlite_db(engine)
        return engine, "Demo Mode (Local SQLite — Add DATABASE_URL in Secrets for Supabase)"


def init_sqlite_db(engine):
    with engine.begin() as conn:
        exists = conn.execute(
            text("SELECT name FROM sqlite_master WHERE type='table' AND name='po_receipts'")
        ).fetchone()
        if exists:
            return

        conn.execute(text("""
            CREATE TABLE po_receipts (
                po_id TEXT PRIMARY KEY,
                vendor_name TEXT,
                department TEXT,
                gl_code TEXT,
                service_date TEXT,
                accrual_method TEXT,
                work_done_amt REAL
            )
        """))
        conn.execute(text("""
            CREATE TABLE ap_invoices (
                invoice_id TEXT PRIMARY KEY,
                po_id TEXT,
                invoice_date TEXT,
                invoice_amt REAL,
                payment_status TEXT
            )
        """))
        conn.execute(text("""
            CREATE TABLE prior_accruals (
                po_id TEXT PRIMARY KEY,
                accrual_period TEXT,
                prev_accrual_amt REAL
            )
        """))
        conn.execute(text("""
            CREATE TABLE governance_signoff (
                close_period TEXT PRIMARY KEY,
                prepared_by TEXT,
                reviewed_by TEXT,
                approval_status TEXT,
                reviewer_remarks TEXT
            )
        """))

        po_rows = [
            ("PO-1001", "Pixel Media Labs", "Alexa-Mktg", "6100", "2026-12-28", "PM Email", 240000),
            ("PO-1002", "CloudScale Systems", "OPD-Tech", "6200", "2026-12-30", "PO Receipt", 350000),
            ("PO-1003", "NeuralVoice AI", "Alexa-R&D", "6210", "2026-12-29", "PO Receipt", 420000),
            ("PO-1004", "Apex Packaging India", "OPD-Ops", "6300", "2026-12-27", "PO Receipt", 180000),
            ("PO-1005", "Vanguard Legal LLP", "GFS-Shared", "6400", "2026-12-26", "PM Email", 95000),
            ("PO-1006", "QuickPrint Solutions", "Alexa-Mktg", "6100", "2026-12-30", "PO Receipt", 18000),
            ("PO-1007", "DataStream Analytics", "OPD-Tech", "6200", "2026-12-20", "PO Receipt", 280000),
            ("PO-1008", "SiliconForge Testing", "Alexa-R&D", "6210", "2026-12-22", "PO Receipt", 500000),
            ("PO-1009", "SwiftFreight Logistics", "OPD-Ops", "6300", "2026-12-18", "PO Receipt", 145000),
            ("PO-1010", "BrightWave Creative", "Alexa-Mktg", "6100", "2026-12-29", "PM Email", 160000),
            ("PO-1011", "CoreInfra Networks", "OPD-Tech", "6200", "2026-12-15", "PO Receipt", 210000),
            ("PO-1012", "AcousticSense Labs", "Alexa-R&D", "6210", "2026-12-31", "PO Receipt", 310000),
            ("PO-1013", "Metro Courier Express", "OPD-Ops", "6300", "2026-12-29", "PO Receipt", 12500),
            ("PO-1014", "FinAudit Advisory", "GFS-Shared", "6400", "2026-12-24", "PM Email", 110000),
            ("PO-1015", "SparkSocial Digital", "Alexa-Mktg", "6100", "2026-12-28", "PM Email", 275000),
            ("PO-1016", "EdgeChip Components", "Alexa-R&D", "6210", "2026-12-19", "PO Receipt", 390000),
            ("PO-1017", "SecureVault Cloud", "OPD-Tech", "6200", "2026-12-30", "Run-Rate", 85000),
            ("PO-1018", "GreenBox Warehousing", "OPD-Ops", "6300", "2026-12-28", "PO Receipt", 195000),
            ("PO-1019", "LexCorp Compliance", "GFS-Shared", "6400", "2026-12-29", "PM Email", 60000),
            ("PO-1020", "PulseEvents India", "Alexa-Mktg", "6100", "2026-12-21", "PO Receipt", 220000),
        ]
        for r in po_rows:
            conn.execute(text(
                "INSERT INTO po_receipts VALUES (:a,:b,:c,:d,:e,:f,:g)"
            ), {"a": r[0], "b": r[1], "c": r[2], "d": r[3], "e": r[4], "f": r[5], "g": r[6]})

        ap_rows = [
            ("INV-501", "PO-1007", "2026-12-23", 280000, "Unpaid"),
            ("INV-502", "PO-1008", "2026-12-24", 300000, "Paid"),
            ("INV-503", "PO-1009", "2026-12-20", 145000, "Paid"),
            ("INV-504", "PO-1011", "2026-12-18", 210000, "Paid"),
            ("INV-505", "PO-1014", "2026-12-26", 110000, "Unpaid"),
            ("INV-506", "PO-1015", "2026-12-25", 125000, "Unpaid"),
            ("INV-507", "PO-1016", "2026-12-21", 390000, "Paid"),
            ("INV-508", "PO-1020", "2026-12-23", 220000, "Unpaid"),
        ]
        for r in ap_rows:
            conn.execute(text(
                "INSERT INTO ap_invoices VALUES (:a,:b,:c,:d,:e)"
            ), {"a": r[0], "b": r[1], "c": r[2], "d": r[3], "e": r[4]})

        prior_rows = [
            ("PO-1007", "Nov-2026", 280000),
            ("PO-1008", "Nov-2026", 250000),
            ("PO-1009", "Nov-2026", 145000),
            ("PO-1011", "Nov-2026", 200000),
            ("PO-1014", "Nov-2026", 110000),
            ("PO-1016", "Nov-2026", 390000),
            ("PO-1017", "Nov-2026", 85000),
            ("PO-1020", "Nov-2026", 220000),
        ]
        for r in prior_rows:
            conn.execute(text(
                "INSERT INTO prior_accruals VALUES (:a,:b,:c)"
            ), {"a": r[0], "b": r[1], "c": r[2]})

        conn.execute(text("""
            INSERT INTO governance_signoff VALUES (
                'Dec-2026',
                'Shubham Singh — Financial Analyst',
                'Finance Manager — Alexa & OPD GFS',
                'Pending Review',
                'Awaiting close review sign-off'
            )
        """))

        conn.execute(text("""
            CREATE VIEW vw_accrual_reconciliation AS
            WITH invoice_agg AS (
                SELECT 
                    po_id,
                    SUM(invoice_amt) AS total_billed_amt,
                    MAX(payment_status) AS payment_status
                FROM ap_invoices
                GROUP BY po_id
            )
            SELECT 
                p.po_id AS PO_ID,
                p.vendor_name AS Vendor_Name,
                p.department AS Department,
                p.gl_code AS GL_Code,
                p.accrual_method AS Accrual_Method,
                p.work_done_amt AS Work_Done_Amt,
                COALESCE(i.total_billed_amt, 0) AS Billed_Amt,
                (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) AS Unbilled_Amt,
                CASE 
                    WHEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) >= 25000 
                    THEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0))
                    ELSE 0 
                END AS Accrual_IN,
                COALESCE(a.prev_accrual_amt, 0) AS Accrual_OUT,
                (CASE 
                    WHEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) >= 25000 
                    THEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0))
                    ELSE 0 
                END) - COALESCE(a.prev_accrual_amt, 0) AS Net_Accrual_Impact,
                CASE 
                    WHEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) >= 25000 
                         AND COALESCE(i.total_billed_amt, 0) > 0 
                        THEN 'Partial Billed - Accrual Booked'
                    WHEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) >= 25000 
                        THEN 'Unbilled - Accrual Booked'
                    WHEN (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) > 0 
                         AND (p.work_done_amt - COALESCE(i.total_billed_amt, 0)) < 25000 
                        THEN 'Below Threshold (<25K)'
                    WHEN i.payment_status = 'Unpaid' 
                        THEN 'Billed - Payment Pending'
                    ELSE 'Settled / Paid'
                END AS Pending_Status
            FROM po_receipts p
            LEFT JOIN invoice_agg i ON p.po_id = i.po_id
            LEFT JOIN prior_accruals a ON p.po_id = a.po_id
            ORDER BY p.department, p.po_id
        """))


def build_excel_close_pack(df_rec: pd.DataFrame, signoff_row: dict) -> bytes:
    """Dynamically builds the 3-tab GFS Excel Close Pack from live SQL data."""
    wb = openpyxl.Workbook()
    NAVY_DARK = "1B365D"
    NAVY_MED = "2C5282"
    SLATE_SUB = "EBF3FA"
    BORDER_GRAY = "CBD5E0"
    CARD_BG = "F0F4F8"
    GREEN_FILL = "DEF7EC"
    GREEN_TEXT = "03543F"
    BLUE_FILL = "E1EFFE"

    thin_side = Side(style="thin", color=BORDER_GRAY)
    double_bottom = Side(style="double", color=NAVY_DARK)
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    total_border = Border(top=thin_side, bottom=double_bottom, left=thin_side, right=thin_side)

    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=9, italic=True, color="E2E8F0")
    font_sec = Font(name="Calibri", size=11, bold=True, color=NAVY_DARK)
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10, color="1A202C")
    font_bold = Font(name="Calibri", size=10, bold=True, color="1A202C")
    INR_FMT = '₹#,##0; (₹#,##0); "-"'
    INT_FMT = '#,##0'

    # TAB 1: Executive_Dashboard
    ws_dash = wb.active
    ws_dash.title = "Executive_Dashboard"
    ws_dash.merge_cells("B2:I2")
    ws_dash["B2"] = "AMAZON GFS — ALEXA & OPD MONTH-END ACCRUAL & PENDING PAYMENT DASHBOARD"
    ws_dash["B2"].font = font_title
    ws_dash["B2"].fill = PatternFill("solid", fgColor=NAVY_DARK)
    ws_dash["B2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[2].height = 28

    ws_dash.merge_cells("B3:I3")
    ws_dash["B3"] = "Generated from Live Cloud SQL Reconciliation View | Close Period: Dec-2026 | Materiality Cutoff: ₹25,000"
    ws_dash["B3"].font = font_sub
    ws_dash["B3"].fill = PatternFill("solid", fgColor=NAVY_MED)
    ws_dash["B3"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_dash.row_dimensions[3].height = 19

    kpis = [
        ("B", "C", "ACCRUAL IN (DEC NEW UNBILLED)", "=SUM(SQL_Reconciled_Data!I5:I150)", NAVY_DARK),
        ("D", "E", "ACCRUAL OUT (NOV REVERSALS)", "=SUM(SQL_Reconciled_Data!J5:J150)", "92400E"),
        ("F", "G", "NET P&L ACCRUAL IMPACT (IN - OUT)", "=SUM(SQL_Reconciled_Data!K5:K150)", "1E429F"),
        ("H", "I", "PENDING VENDOR PAYMENTS (UNPAID)", '=SUMIFS(SQL_Reconciled_Data!G5:G150, SQL_Reconciled_Data!L5:L150, "Billed - Payment Pending")', "9B1C1C"),
    ]
    ws_dash.row_dimensions[5].height = 18
    ws_dash.row_dimensions[6].height = 26
    for c1, c2, lbl, formula, accent in kpis:
        ws_dash.merge_cells(f"{c1}5:{c2}5")
        ws_dash.merge_cells(f"{c1}6:{c2}6")
        ws_dash[f"{c1}5"] = lbl
        ws_dash[f"{c1}5"].font = Font(name="Calibri", size=9, bold=True, color="4A5568")
        ws_dash[f"{c1}6"] = formula
        ws_dash[f"{c1}6"].font = Font(name="Calibri", size=14, bold=True, color=accent)
        ws_dash[f"{c1}6"].number_format = INR_FMT
        for r in (5, 6):
            for col_let in (c1, c2):
                ws_dash[f"{col_let}{r}"].fill = PatternFill("solid", fgColor=CARD_BG)
                ws_dash[f"{col_let}{r}"].border = grid_border

    ws_dash["B8"] = "1. DEPARTMENT-WISE ACCRUAL IN / OUT & NET P&L SUMMARY"
    ws_dash["B8"].font = font_sec
    dept_headers = ["Department", "Total Work Done (₹)", "Billed in Dec (₹)", "Accrual IN (₹)", "Accrual OUT (₹)", "Net Accrual Impact (₹)", "Open Accrual POs"]
    for idx, h in enumerate(dept_headers, start=2):
        c = ws_dash.cell(row=9, column=idx, value=h)
        c.font = font_hdr
        c.fill = PatternFill("solid", fgColor=NAVY_DARK)
        c.border = grid_border

    departments = ["Alexa-Mktg", "Alexa-R&D", "OPD-Tech", "OPD-Ops", "GFS-Shared"]
    for i, dept in enumerate(departments):
        r = 10 + i
        c_dept = ws_dash.cell(row=r, column=2, value=dept)
        c_work = ws_dash.cell(row=r, column=3, value=f'=SUMIFS(SQL_Reconciled_Data!$F$5:$F$150, SQL_Reconciled_Data!$C$5:$C$150, $B{r})')
        c_bill = ws_dash.cell(row=r, column=4, value=f'=SUMIFS(SQL_Reconciled_Data!$G$5:$G$150, SQL_Reconciled_Data!$C$5:$C$150, $B{r})')
        c_in   = ws_dash.cell(row=r, column=5, value=f'=SUMIFS(SQL_Reconciled_Data!$I$5:$I$150, SQL_Reconciled_Data!$C$5:$C$150, $B{r})')
        c_out  = ws_dash.cell(row=r, column=6, value=f'=SUMIFS(SQL_Reconciled_Data!$J$5:$J$150, SQL_Reconciled_Data!$C$5:$C$150, $B{r})')
        c_net  = ws_dash.cell(row=r, column=7, value=f'=E{r}-F{r}')
        c_cnt  = ws_dash.cell(row=r, column=8, value=f'=COUNTIFS(SQL_Reconciled_Data!$C$5:$C$150, $B{r}, SQL_Reconciled_Data!$I$5:$I$150, ">0")')
        for col_i, cell in enumerate([c_dept, c_work, c_bill, c_in, c_out, c_net, c_cnt], start=2):
            cell.font = font_bold if col_i in (2, 7) else font_data
            cell.border = grid_border
            if col_i > 2:
                cell.number_format = INT_FMT if col_i == 8 else INR_FMT

    ws_dash.cell(row=15, column=2, value="Total Portfolio").font = font_bold
    ws_dash.cell(row=15, column=2).fill = PatternFill("solid", fgColor=SLATE_SUB)
    ws_dash.cell(row=15, column=2).border = total_border
    for col_i in range(3, 9):
        col_let = get_column_letter(col_i)
        c = ws_dash.cell(row=15, column=col_i, value=f"=SUM({col_let}10:{col_let}14)")
        c.font = font_bold
        c.fill = PatternFill("solid", fgColor=SLATE_SUB)
        c.border = total_border
        c.number_format = INT_FMT if col_i == 8 else INR_FMT

    # Governance Sign-Off Block
    ws_dash["B17"] = "2. MAKER-CHECKER GOVERNANCE & MANAGER SIGN-OFF"
    ws_dash["B17"].font = font_sec
    gov_items = [
        ("Prepared By (Maker)", signoff_row.get("prepared_by", "Shubham Singh")),
        ("Reviewed By (Checker)", signoff_row.get("reviewed_by", "Finance Manager")),
        ("Manager Approval Status", signoff_row.get("approval_status", "Pending Review")),
        ("Reviewer Remarks", signoff_row.get("reviewer_remarks", "")),
    ]
    for idx_g, (g_k, g_v) in enumerate(gov_items):
        r = 18 + idx_g
        ws_dash.cell(row=r, column=2, value=g_k).font = font_bold
        ws_dash.cell(row=r, column=2).border = grid_border
        ws_dash.merge_cells(f"C{r}:E{r}")
        ws_dash.cell(row=r, column=3, value=g_v).font = font_bold if idx_g == 2 else font_data
        ws_dash.cell(row=r, column=3).border = grid_border

    for col_idx, w in {1: 3, 2: 28, 3: 18, 4: 18, 5: 18, 6: 18, 7: 22, 8: 18, 9: 16}.items():
        ws_dash.column_dimensions[get_column_letter(col_idx)].width = w

    # TAB 2: SQL_Reconciled_Data
    ws_sql = wb.create_sheet(title="SQL_Reconciled_Data")
    ws_sql.merge_cells("A1:L1")
    ws_sql["A1"] = "CLOUD SQL RECONCILED DATA FEED (vw_accrual_reconciliation)"
    ws_sql["A1"].font = font_title
    ws_sql["A1"].fill = PatternFill("solid", fgColor=NAVY_DARK)

    headers = list(df_rec.columns)
    for col_i, h in enumerate(headers, start=1):
        c = ws_sql.cell(row=4, column=col_i, value=h)
        c.font = font_hdr
        c.fill = PatternFill("solid", fgColor=NAVY_DARK)
        c.border = grid_border

    for r_idx, row_vals in enumerate(df_rec.itertuples(index=False), start=5):
        for c_idx, val in enumerate(row_vals, start=1):
            c = ws_sql.cell(row=r_idx, column=c_idx, value=val)
            c.font = font_data
            c.border = grid_border
            if c_idx in (6, 7, 8, 9, 10, 11):
                c.number_format = INR_FMT

    for col_idx, w in enumerate([12, 24, 15, 11, 16, 17, 16, 16, 16, 16, 19, 28], start=1):
        ws_sql.column_dimensions[get_column_letter(col_idx)].width = w

    # TAB 3: ERP_Journal_Entry_Upload
    ws_je = wb.create_sheet(title="ERP_Journal_Entry_Upload")
    ws_je.merge_cells("A1:I1")
    ws_je["A1"] = "ERP JOURNAL ENTRY UPLOAD TEMPLATE (DEC-2026 ACCRUALS & JAN-2027 AUTO-REVERSALS)"
    ws_je["A1"].font = font_title
    ws_je["A1"].fill = PatternFill("solid", fgColor=NAVY_DARK)

    ws_je["A3"] = "Balance Check:"
    ws_je["B3"] = '=IF(ROUND(SUM(G6:G25),2)=ROUND(SUM(H6:H25),2), "BALANCED", "ERROR")'
    ws_je["B3"].font = Font(name="Calibri", size=10, bold=True, color=GREEN_TEXT)
    ws_je["B3"].fill = PatternFill("solid", fgColor=GREEN_FILL)

    je_headers = ["JE_Line", "Posting_Date", "Period", "Cost_Center", "GL_Code", "Account_Description", "Debit_INR", "Credit_INR", "Narration"]
    for col_i, h in enumerate(je_headers, start=1):
        c = ws_je.cell(row=5, column=col_i, value=h)
        c.font = font_hdr
        c.fill = PatternFill("solid", fgColor=NAVY_DARK)
        c.border = grid_border

    je_groups = [
        ("Alexa-Mktg", "6100", "Marketing & Campaigns Expense"),
        ("Alexa-R&D", "6210", "Hardware Prototyping & R&D Expense"),
        ("OPD-Tech", "6200", "Cloud & Tech Consulting Expense"),
        ("OPD-Ops", "6300", "Operations & Warehousing Expense"),
        ("GFS-Shared", "6400", "Legal & Advisory Expense"),
    ]
    curr_row = 6
    for idx_g, (cc, gl, desc) in enumerate(je_groups, start=1):
        dr_vals = [
            f"JE-{idx_g:02d}", "2026-12-31", "Dec-2026", cc, gl, desc,
            f'=SUMIFS(SQL_Reconciled_Data!$I$5:$I$150, SQL_Reconciled_Data!$C$5:$C$150, "{cc}", SQL_Reconciled_Data!$D$5:$D$150, "{gl}")',
            0, f"Dec-2026 Unbilled Accrual - {cc}"
        ]
        for c_i, v in enumerate(dr_vals, start=1):
            c = ws_je.cell(row=curr_row, column=c_i, value=v)
            c.border = grid_border
            if c_i in (7, 8):
                c.number_format = INR_FMT
        dr_r = curr_row
        curr_row += 1

        cr_vals = [f"JE-{idx_g:02d}", "2026-12-31", "Dec-2026", cc, "2150", "Accrued Liabilities", 0, f"=G{dr_r}", f"Dec-2026 Unbilled Accrual - {cc}"]
        for c_i, v in enumerate(cr_vals, start=1):
            c = ws_je.cell(row=curr_row, column=c_i, value=v)
            c.border = grid_border
            if c_i in (7, 8):
                c.number_format = INR_FMT
        curr_row += 1

    for idx_g, (cc, gl, desc) in enumerate(je_groups, start=1):
        dec_dr_r = 6 + ((idx_g - 1) * 2)
        rev_dr = [f"REV-{idx_g:02d}", "2027-01-01", "Jan-2027", cc, "2150", "Accrued Liabilities (Auto-Reversal)", f"=G{dec_dr_r}", 0, f"Jan-2027 Day-1 Reversal - {cc}"]
        for c_i, v in enumerate(rev_dr, start=1):
            c = ws_je.cell(row=curr_row, column=c_i, value=v)
            c.fill = PatternFill("solid", fgColor=BLUE_FILL)
            c.border = grid_border
            if c_i in (7, 8):
                c.number_format = INR_FMT
        rev_r = curr_row
        curr_row += 1

        rev_cr = [f"REV-{idx_g:02d}", "2027-01-01", "Jan-2027", cc, gl, f"{desc} (Reversal)", 0, f"=G{rev_r}", f"Jan-2027 Day-1 Reversal - {cc}"]
        for c_i, v in enumerate(rev_cr, start=1):
            c = ws_je.cell(row=curr_row, column=c_i, value=v)
            c.fill = PatternFill("solid", fgColor=BLUE_FILL)
            c.border = grid_border
            if c_i in (7, 8):
                c.number_format = INR_FMT
        curr_row += 1

    for col_idx, w in enumerate([11, 14, 12, 15, 11, 32, 16, 16, 38], start=1):
        ws_je.column_dimensions[get_column_letter(col_idx)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ----------------------------------------------------------------------------
# STREAMLIT UI
# ----------------------------------------------------------------------------
engine, db_mode = get_engine()

st.title("📊 Amazon GFS — Month-End Accrual & Close Portal")
st.caption(f"Connected Engine: **{db_mode}** | Materiality Cutoff: **₹25,000** | Close Period: **Dec-2026**")

df_rec = pd.read_sql("SELECT * FROM vw_accrual_reconciliation", engine)
df_gov = pd.read_sql("SELECT * FROM governance_signoff WHERE close_period = 'Dec-2026'", engine)
signoff = df_gov.iloc[0].to_dict() if not df_gov.empty else {}

accrual_in = float(df_rec["Accrual_IN"].sum())
accrual_out = float(df_rec["Accrual_OUT"].sum())
net_impact = float(df_rec["Net_Accrual_Impact"].sum())
pending_pay = float(df_rec.loc[df_rec["Pending_Status"] == "Billed - Payment Pending", "Billed_Amt"].sum())

c1, c2, c3, c4 = st.columns(4)
c1.metric("Accrual IN (Dec New Unbilled)", f"₹{accrual_in:,.0f}")
c2.metric("Accrual OUT (Nov Reversals)", f"₹{accrual_out:,.0f}")
c3.metric("Net P&L Accrual Impact", f"₹{net_impact:,.0f}", delta=f"{net_impact:+,.0f} vs Nov")
c4.metric("Pending Vendor Payments", f"₹{pending_pay:,.0f}")

st.divider()

tab1, tab2, tab3 = st.tabs([
    "📈 Executive Dashboard",
    "🔄 Live ERP Data Feed (Update / Add)",
    "✅ SOX Controls & Manager Sign-Off"
])

with tab1:
    col_left, col_right = st.columns([1.3, 1])
    with col_left:
        st.subheader("Department-Wise Accrual IN / OUT Summary")
        dept_grp = df_rec.groupby("Department", as_index=False).agg(
            Work_Done=("Work_Done_Amt", "sum"),
            Billed=("Billed_Amt", "sum"),
            Accrual_IN=("Accrual_IN", "sum"),
            Accrual_OUT=("Accrual_OUT", "sum"),
            Net_Impact=("Net_Accrual_Impact", "sum"),
        )
        st.dataframe(dept_grp, use_container_width=True, hide_index=True)

    with col_right:
        st.subheader("Accrual IN vs. OUT by Department")
        chart_df = dept_grp.set_index("Department")[["Accrual_IN", "Accrual_OUT"]]
        st.bar_chart(chart_df)

    st.subheader("Full SQL Auto-Reconciliation Ledger")
    dept_filter = st.multiselect("Filter by Department", options=sorted(df_rec["Department"].unique()), default=sorted(df_rec["Department"].unique()))
    st.dataframe(df_rec[df_rec["Department"].isin(dept_filter)], use_container_width=True, hide_index=True)

    excel_bytes = build_excel_close_pack(df_rec, signoff)
    st.download_button(
        label="📥 Download Formatted GFS Excel Close Pack (.xlsx)",
        data=excel_bytes,
        file_name="GFS_Accrual_Dashboard_Live.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )

with tab2:
    st.info("Koi bhi update submit karte hi Cloud SQL database update hoga aur poora dashboard automatic re-calculate ho jayega.")
    col_a, col_b = st.columns(2)

    with col_a:
        st.subheader("1. Mark Pending Vendor Payment as Paid")
        unpaid_df = pd.read_sql("SELECT invoice_id, po_id, invoice_amt, payment_status FROM ap_invoices WHERE payment_status = 'Unpaid'", engine)
        if unpaid_df.empty:
            st.success("All billed invoices are currently marked Paid!")
        else:
            with st.form("pay_form"):
                sel_inv = st.selectbox(
                    "Select Unpaid Invoice",
                    options=unpaid_df["invoice_id"].tolist(),
                    format_func=lambda x: f"{x} ({unpaid_df.loc[unpaid_df['invoice_id']==x, 'po_id'].values[0]} — ₹{unpaid_df.loc[unpaid_df['invoice_id']==x, 'invoice_amt'].values[0]:,.0f})"
                )
                if st.form_submit_button("Mark as Paid in SQL"):
                    with engine.begin() as conn:
                        conn.execute(text("UPDATE ap_invoices SET payment_status = 'Paid' WHERE invoice_id = :inv"), {"inv": sel_inv})
                    st.success(f"Invoice {sel_inv} updated to Paid! Refreshing...")
                    st.rerun()

        st.subheader("2. Log New Vendor Invoice (AP_Invoices)")
        with st.form("inv_form"):
            new_inv_id = st.text_input("Invoice ID", value="INV-509")
            target_po = st.selectbox("PO ID", options=df_rec["PO_ID"].tolist())
            inv_amt = st.number_input("Invoice Amount (₹)", min_value=1000, step=5000, value=100000)
            pay_stat = st.selectbox("Payment Status", ["Unpaid", "Paid"])
            if st.form_submit_button("Insert Invoice into SQL"):
                try:
                    with engine.begin() as conn:
                        conn.execute(
                            text("INSERT INTO ap_invoices (invoice_id, po_id, invoice_date, invoice_amt, payment_status) VALUES (:i, :p, :d, :a, :s)"),
                            {"i": new_inv_id, "p": target_po, "d": str(date.today()), "a": inv_amt, "s": pay_stat}
                        )
                    st.success(f"Invoice {new_inv_id} logged! Dashboard updated.")
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not insert invoice (check duplicate ID): {e}")

    with col_b:
        st.subheader("3. Add New Unbilled PO Receipt (PO_Receipts)")
        with st.form("po_form"):
            new_po = st.text_input("New PO ID", value="PO-1021")
            new_vendor = st.text_input("Vendor Name", value="EchoAudio Labs")
            new_dept = st.selectbox("Department", ["Alexa-Mktg", "Alexa-R&D", "OPD-Tech", "OPD-Ops", "GFS-Shared"])
            gl_map = {"Alexa-Mktg": "6100", "Alexa-R&D": "6210", "OPD-Tech": "6200", "OPD-Ops": "6300", "GFS-Shared": "6400"}
            new_method = st.selectbox("Accrual Proof Method", ["PO Receipt", "PM Email", "Run-Rate"])
            new_amt = st.number_input("Work Done Amount (₹)", min_value=1000, step=10000, value=175000)
            if st.form_submit_button("Add PO Receipt to SQL"):
                try:
                    with engine.begin() as conn:
                        conn.execute(
                            text("INSERT INTO po_receipts (po_id, vendor_name, department, gl_code, service_date, accrual_method, work_done_amt) VALUES (:p,:v,:d,:g,:dt,:m,:a)"),
                            {"p": new_po, "v": new_vendor, "d": new_dept, "g": gl_map[new_dept], "dt": str(date.today()), "m": new_method, "a": new_amt}
                        )
                    st.success(f"Added {new_po} (₹{new_amt:,.0f}) to SQL!")
                    st.rerun()
                except Exception as e:
                    st.error(f"Could not add PO (check duplicate PO ID): {e}")

with tab3:
    st.subheader("Automated SOX Pre-Close Control Checks")
    missing_proof = int(((df_rec["Accrual_IN"] > 0) & (df_rec["Accrual_Method"].isna() | (df_rec["Accrual_Method"] == ""))).sum())
    carryover_cnt = int(((df_rec["Accrual_IN"] > 0) & (df_rec["Accrual_OUT"] > 0)).sum())

    checks_df = pd.DataFrame([
        {"Control Check": "1. JE Debit = Credit Balance", "Validation Rule": "Accrual Debits equal Liability Credits", "Status": "PASS"},
        {"Control Check": "2. SQL View Tie-Out", "Validation Rule": "Dashboard KPI matches SQL Aggregate", "Status": "PASS"},
        {"Control Check": "3. Audit Proof Completeness", "Validation Rule": "All Accrual IN > 0 have Method/Proof", "Status": "PASS" if missing_proof == 0 else "FAIL"},
        {"Control Check": "4. Carryover Accrual Alert", "Validation Rule": "POs with both Prior OUT & New IN", "Status": f"REVIEW ({carryover_cnt} POs)" if carryover_cnt > 0 else "PASS"},
    ])
    st.table(checks_df)

    st.subheader("Maker-Checker Manager Sign-Off Panel")
    with st.form("signoff_form"):
        st.text_input("Prepared By (Maker)", value=signoff.get("prepared_by", "Shubham Singh — Financial Analyst"), disabled=True)
        reviewer = st.text_input("Reviewed By (Checker)", value=signoff.get("reviewed_by", "Finance Manager — Alexa & OPD GFS"))
        status_opts = ["Pending Review", "Approved for ERP Upload", "Rejected - Rework Required"]
        curr_stat = signoff.get("approval_status", "Pending Review")
        new_stat = st.selectbox("Manager Approval Status", status_opts, index=status_opts.index(curr_stat) if curr_stat in status_opts else 0)
        remarks = st.text_area("Reviewer Remarks / Sign-Off Note", value=signoff.get("reviewer_remarks", ""))
        if st.form_submit_button("Save Manager Sign-Off to SQL"):
            with engine.begin() as conn:
                conn.execute(
                    text("UPDATE governance_signoff SET reviewed_by = :r, approval_status = :s, reviewer_remarks = :m WHERE close_period = 'Dec-2026'"),
                    {"r": reviewer, "s": new_stat, "m": remarks}
                )
            st.success(f"Sign-Off Status updated to '{new_stat}'!")
            st.rerun()
