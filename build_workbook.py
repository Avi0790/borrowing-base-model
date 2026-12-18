"""Build Borrowing_Base_Model.xlsx from mock_data.json. Every calculated cell is an Excel formula."""
import json, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

D = json.load(open("mock_data.json"))
AS_OF = dt.date(2026, 11, 30)
F = "Arial"
BLUE, GREEN, BLACK = "0000FF", "008000", "000000"
f_in = Font(name=F, size=10, color=BLUE)
f_link = Font(name=F, size=10, color=GREEN)
f_calc = Font(name=F, size=10, color=BLACK)
f_bold = Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=14, bold=True, color="1F3864")
f_sub = Font(name=F, size=10, italic=True, color="595959")
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
fill_hdr = PatternFill("solid", fgColor="1F3864")
fill_key = PatternFill("solid", fgColor="FFFF00")
fill_tot = PatternFill("solid", fgColor="D9E1F2")
fill_sec = PatternFill("solid", fgColor="EDEDED")
thin = Side(style="thin", color="808080")
top_border = Border(top=thin)
dbl = Border(top=thin, bottom=Side(style="double", color="000000"))
USD = '$#,##0;($#,##0);"-"'
USD2 = '$#,##0.00;($#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
DATE = 'mm/dd/yyyy'
NUM = '#,##0;(#,##0);"-"'

wb = Workbook()

def title(ws, t, sub):
    ws["A1"] = t; ws["A1"].font = f_title
    ws["A2"] = sub; ws["A2"].font = f_sub
    ws.sheet_view.showGridLines = False

def headers(ws, row, hdrs, widths):
    for i, (h, w) in enumerate(zip(hdrs, widths), start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = f_hdr; c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[c.column_letter].width = w
    ws.row_dimensions[row].height = 30

def put(ws, ref, val, font=f_calc, fmt=None, fill=None, bold=False, border=None):
    c = ws[ref]; c.value = val
    c.font = Font(name=F, size=10, color=font.color, bold=bold or font.bold, italic=font.italic)
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if border: c.border = border
    return c

A = "Assumptions"
# ---------------- README ----------------
ws = wb.active; ws.title = "README"
title(ws, "Borrowing Base Model - Riverbend Industrial Supply, Inc. (fictional)",
      "Asset-based revolving line of credit | Borrowing base certificate as of 11/30/2026 | All data is made up for a portfolio project")
ws.column_dimensions["A"].width = 26; ws.column_dimensions["B"].width = 100
rows = [
 ("Purpose", "Shows how much a borrower can draw on an asset-based revolver: AR and inventory are tested for eligibility, advance rates are applied, reserves and loans are deducted, and the collateral and loan balances are reconciled to the general ledger."),
 ("", ""),
 ("Sheet", "What it does"),
 ("Assumptions", "Facility terms and eligibility rules (advance rates, 90-day cutoff, 50% cross-aging, 25% concentration cap, inventory sublimit, reserves). Change the blue inputs here."),
 ("AR_Aging", "Invoice-level AR aging (169 invoices). Calculates days past invoice, aging bucket, the first ineligibility reason that applies, and eligible amount."),
 ("Customers", "Customer master plus aging by customer. Tests cross-aging, contra (customer is also a vendor), and concentration excess over the cap."),
 ("Inventory", "Perpetual inventory by SKU (48 SKUs). Excludes WIP, consigned, in-transit and slow-moving (no movement in 180+ days) stock."),
 ("GL_Trial_Balance", "Mock general ledger trial balance as of the same date."),
 ("GL_Reconciliation", "Ties AR subledger, inventory perpetual and the revolver balance to the GL, with documented reconciling items."),
 ("Borrowing_Base", "The borrowing base certificate: gross collateral, ineligibles by category, advance rates, sublimit, reserves, facility cap, loans outstanding, excess availability."),
 ("Checks", "Control totals that must all show OK before the certificate is relied on."),
 ("", ""),
 ("Color legend", "Blue text = hardcoded input or source data | Black = formula | Green = formula pulling from another sheet | Yellow fill = key assumption"),
 ("Eligibility order", "Each invoice gets the FIRST reason that applies: Over 90 days > Cross-aging > Foreign (uninsured) > Affiliate > Government. Contra and concentration are then applied at the customer level, so no dollar is excluded twice."),
 ("How to use", "Edit inputs on Assumptions, or edit/add rows in AR_Aging and Inventory (extend the formulas down). Everything else recalculates. If a GL_Reconciliation status shows INVESTIGATE, the subledger and GL no longer agree."),
]
for i, (a, b) in enumerate(rows, start=4):
    ws.cell(row=i, column=1, value=a).font = f_bold
    c = ws.cell(row=i, column=2, value=b); c.font = f_calc; c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.cell(row=i, column=1).alignment = Alignment(vertical="top")
for r in (6,):
    for col in (1, 2):
        ws.cell(row=r, column=col).font = f_hdr; ws.cell(row=r, column=col).fill = fill_hdr

# ---------------- Assumptions ----------------
ws = wb.create_sheet(A)
title(ws, "Facility Terms & Eligibility Assumptions", "Blue = input. Terms are typical for a middle-market ABL revolver; all values are illustrative.")
ws.column_dimensions["A"].width = 44; ws.column_dimensions["B"].width = 16; ws.column_dimensions["C"].width = 70
headers(ws, 3, ["Assumption", "Value", "Note"], [44, 16, 70])
assum = [
 ("Borrowing base as-of date", AS_OF, DATE, "Certificate date; drives all aging calculations"),          # B4
 ("AR ineligible if days past invoice >", 90, NUM, "Standard ABL cutoff: invoices over 90 days from invoice date"),  # B5
 ("Cross-aging threshold (% of customer AR over 90)", 0.5, PCT, "If a customer's over-90 share reaches this, ALL of that customer's AR is ineligible"),  # B6
 ("Concentration limit (% of total eligible AR)", 0.25, PCT, "Eligible AR from any one customer above this share is excluded"),  # B7
 ("AR advance rate", 0.85, PCT, "Lender advances this % of eligible AR"),  # B8
 ("Inventory advance rate (on cost)", 0.50, PCT, "Lender advances this % of eligible inventory at cost"),  # B9
 ("Inventory sublimit ($)", 1000000, USD, "Cap on availability from inventory"),  # B10
 ("Slow-moving inventory cutoff (days since last movement)", 180, NUM, "SKUs with no movement beyond this are ineligible"),  # B11
 ("Revolving facility limit ($)", 6000000, USD, "Maximum commitment; availability is the lesser of this and the borrowing base"),  # B12
 ("Rent reserve - 3PL Memphis ($)", 75000, USD, "3 months rent at $25,000/month; no landlord waiver on file for the 3PL location"),  # B13
 ("Revolver loan outstanding ($)", 3000000, USD, "Per lender loan system as of as-of date (reconciled to GL 2500)"),  # B14
 ("Letters of credit outstanding ($)", 150000, USD, "Standby LCs issued under the facility; reduce availability"),  # B15
 ("Reconciliation tolerance ($)", 1, USD, "Differences within this amount are treated as rounding"),  # B16
]
for i, (lab, val, fmt, note) in enumerate(assum, start=4):
    put(ws, f"A{i}", lab)
    c = put(ws, f"B{i}", val, f_in, fmt)
    if i in (5, 6, 7, 8, 9, 10): c.fill = fill_key
    put(ws, f"C{i}", note, Font(name=F, size=10, italic=True, color="595959"))

# ---------------- Customers (built before AR because AR looks up into it) ----------------
cust = D["customers"]; nC = len(cust); c0 = 5; cL = c0 + nC - 1
inv = D["invoices"]; nI = len(inv); a0 = 5; aL = a0 + nI - 1
AR = "AR_Aging"
def arr(col): return f"{AR}!${col}${a0}:${col}${aL}"

wsC = wb.create_sheet("Customers")
title(wsC, "Customer Master & AR Eligibility by Customer", "Columns A-F are customer master inputs; G onward are formulas. Aging buckets are by days past invoice date.")
hc = ["Cust ID", "Customer Name", "Country", "Type", "Credit Insured?", "Contra: AP Owed to Customer ($)",
      "Total AR ($)", "0-30 ($)", "31-60 ($)", "61-90 ($)", "Over 90 ($)", "% Over 90", "Cross-Aged?",
      "Eligible Before Contra/Conc. ($)", "Contra Ineligible ($)", "Eligible After Contra ($)", "% of Total Eligible",
      "Concentration Excess ($)", "Net Eligible AR ($)"]
headers(wsC, 4, hc, [9, 32, 10, 12, 10, 14, 13, 12, 12, 12, 12, 9, 9, 15, 13, 15, 11, 14, 14])
for k, (cid, name, country, ctype, ins, contra, _) in enumerate(cust):
    r = c0 + k
    for col, v in zip("ABCDE", (cid, name, country, ctype, ins)): put(wsC, f"{col}{r}", v, f_in)
    put(wsC, f"F{r}", contra, f_in, USD)
    put(wsC, f"G{r}", f"=SUMIFS({arr('G')},{arr('B')},$A{r})", f_link, USD)
    for col, b in zip("HIJ", ("0-30", "31-60", "61-90")):
        put(wsC, f"{col}{r}", f'=SUMIFS({arr("G")},{arr("B")},$A{r},{arr("I")},"{b}")', f_link, USD)
    put(wsC, f"K{r}", f'=SUMIFS({arr("G")},{arr("B")},$A{r},{arr("H")},">"&{A}!$B$5)', f_link, USD)
    put(wsC, f"L{r}", f"=IF(G{r}=0,0,K{r}/G{r})", f_calc, PCT)
    put(wsC, f"M{r}", f'=IF(L{r}>={A}!$B$6,"Yes","No")', f_link)
    put(wsC, f"N{r}", f"=SUMIFS({arr('L')},{arr('B')},$A{r})", f_link, USD)
    put(wsC, f"O{r}", f"=MIN(F{r},N{r})", f_calc, USD)
    put(wsC, f"P{r}", f"=N{r}-O{r}", f_calc, USD)
    put(wsC, f"Q{r}", f"=IF($P${cL+1}=0,0,P{r}/$P${cL+1})", f_calc, PCT)
    put(wsC, f"R{r}", f"=MAX(0,P{r}-{A}!$B$7*$P${cL+1})", f_link, USD)
    put(wsC, f"S{r}", f"=P{r}-R{r}", f_calc, USD)
tr = cL + 1
put(wsC, f"A{tr}", "Total", bold=True, fill=fill_tot, border=dbl)
put(wsC, f"B{tr}", None, fill=fill_tot, border=dbl)
for col in "CDE": put(wsC, f"{col}{tr}", None, fill=fill_tot, border=dbl)
for col in "FGHIJKNOPRS":
    put(wsC, f"{col}{tr}", f"=SUM({col}{c0}:{col}{cL})", f_calc, USD, fill_tot, True, dbl)
put(wsC, f"L{tr}", f"=IF(G{tr}=0,0,K{tr}/G{tr})", f_calc, PCT, fill_tot, True, dbl)
put(wsC, f"M{tr}", None, fill=fill_tot, border=dbl)
put(wsC, f"Q{tr}", f"=SUM(Q{c0}:Q{cL})", f_calc, PCT, fill_tot, True, dbl)
put(wsC, f"A{tr+2}", "Note: concentration is measured against total eligible AR after contra (cell P%d), in a single pass." % tr, Font(name=F, size=9, italic=True, color="595959"))
put(wsC, f"A{tr+3}", "Contra: the customer is also a vendor; AR up to the amount we owe them could be offset, so that portion is excluded.", Font(name=F, size=9, italic=True, color="595959"))
wsC.freeze_panes = "C5"
wsC.conditional_formatting.add(f"M{c0}:M{cL}", FormulaRule(formula=[f'$M{c0}="Yes"'], fill=PatternFill("solid", fgColor="F8CBAD")))
wsC.conditional_formatting.add(f"R{c0}:R{cL}", FormulaRule(formula=[f'$R{c0}>0'], fill=PatternFill("solid", fgColor="F8CBAD")))
dv = DataValidation(type="list", formula1='"Commercial,Affiliate,Government"', allow_blank=False); wsC.add_data_validation(dv); dv.add(f"D{c0}:D{cL}")
dv2 = DataValidation(type="list", formula1='"Yes,No"'); wsC.add_data_validation(dv2); dv2.add(f"E{c0}:E{cL}")

# ---------------- AR_Aging ----------------
ws = wb.create_sheet(AR, 2)
title(ws, "Accounts Receivable Aging - Invoice Detail", "Columns A-B, D-E, G are source data from the client's AR subledger; others are formulas.")
ha = ["Invoice #", "Cust ID", "Customer Name", "Invoice Date", "Terms (days)", "Due Date", "Invoice Amount ($)",
      "Days Past Invoice", "Aging Bucket", "Ineligible Reason", "Ineligible Amount ($)", "Eligible Before Contra/Conc. ($)"]
headers(ws, 4, ha, [12, 9, 32, 12, 9, 12, 15, 10, 10, 14, 14, 16])
def lk(col, r): return f"INDEX(Customers!${col}${c0}:${col}${cL},MATCH($B{r},Customers!$A${c0}:$A${cL},0))"
for k, x in enumerate(inv):
    r = a0 + k
    put(ws, f"A{r}", x["invoice"], f_in); put(ws, f"B{r}", x["cust"], f_in)
    put(ws, f"C{r}", f"={lk('B', r)}", f_link)
    put(ws, f"D{r}", dt.date.fromisoformat(x["date"]), f_in, DATE)
    put(ws, f"E{r}", x["terms"], f_in, NUM)
    put(ws, f"F{r}", f"=D{r}+E{r}", f_calc, DATE)
    put(ws, f"G{r}", x["amount"], f_in, USD2)
    put(ws, f"H{r}", f"={A}!$B$4-D{r}", f_link, NUM)
    put(ws, f"I{r}", f'=IF(H{r}<=30,"0-30",IF(H{r}<=60,"31-60",IF(H{r}<=90,"61-90",IF(H{r}<=120,"91-120","Over 120"))))')
    put(ws, f"J{r}", (f'=IF(H{r}>{A}!$B$5,"Over 90",IF({lk("M", r)}="Yes","Cross-aging",'
                      f'IF(AND({lk("C", r)}<>"USA",{lk("E", r)}<>"Yes"),"Foreign",'
                      f'IF({lk("D", r)}="Affiliate","Affiliate",IF({lk("D", r)}="Government","Government","")))))'), f_link)
    put(ws, f"K{r}", f'=IF(J{r}<>"",G{r},0)', f_calc, USD2)
    put(ws, f"L{r}", f"=G{r}-K{r}", f_calc, USD2)
tr = aL + 1
for col in "ABCDEFHIJ": put(ws, f"{col}{tr}", None, fill=fill_tot, border=dbl)
put(ws, f"A{tr}", "Total", bold=True, fill=fill_tot, border=dbl)
put(ws, f"B{tr}", f'=COUNTA(A{a0}:A{aL})&" invoices"', bold=True, fill=fill_tot, border=dbl)
for col in "GKL": put(ws, f"{col}{tr}", f"=SUM({col}{a0}:{col}{aL})", f_calc, USD2, fill_tot, True, dbl)
ws.freeze_panes = "D5"; ws.auto_filter.ref = f"A4:L{aL}"
ws.conditional_formatting.add(f"J{a0}:J{aL}", FormulaRule(formula=[f'$J{a0}<>""'], fill=PatternFill("solid", fgColor="F8CBAD")))

# ---------------- Inventory ----------------
ws = wb.create_sheet("Inventory")
title(ws, "Perpetual Inventory Listing (at Cost)", "Columns A-F and H are source data from the client's perpetual inventory; others are formulas.")
hi = ["SKU", "Description", "Category", "Location", "Qty on Hand", "Unit Cost ($)", "Extended Cost ($)",
      "Last Movement Date", "Days Since Movement", "Ineligible Reason", "Ineligible ($)", "Eligible ($)"]
headers(ws, 4, hi, [11, 30, 16, 26, 10, 12, 15, 13, 11, 14, 14, 14])
invy = D["inventory"]; i0 = 5; iL = i0 + len(invy) - 1
for k, x in enumerate(invy):
    r = i0 + k
    for col, v in zip("ABCD", (x["sku"], x["desc"], x["cat"], x["loc"])): put(ws, f"{col}{r}", v, f_in)
    put(ws, f"E{r}", x["qty"], f_in, NUM); put(ws, f"F{r}", x["cost"], f_in, USD2)
    put(ws, f"G{r}", f"=E{r}*F{r}", f_calc, USD2)
    put(ws, f"H{r}", dt.date.fromisoformat(x["last_move"]), f_in, DATE)
    put(ws, f"I{r}", f"={A}!$B$4-H{r}", f_link, NUM)
    put(ws, f"J{r}", (f'=IF(C{r}="Work in Process","WIP",IF(D{r}="Consignment (customer site)","Consigned",'
                      f'IF(D{r}="In-Transit","In-transit",IF(I{r}>{A}!$B$11,"Slow-moving",""))))'), f_link)
    put(ws, f"K{r}", f'=IF(J{r}<>"",G{r},0)', f_calc, USD2)
    put(ws, f"L{r}", f"=G{r}-K{r}", f_calc, USD2)
tr = iL + 1
for col in "ABCDEFHIJ": put(ws, f"{col}{tr}", None, fill=fill_tot, border=dbl)
put(ws, f"A{tr}", "Total", bold=True, fill=fill_tot, border=dbl)
for col in "GKL": put(ws, f"{col}{tr}", f"=SUM({col}{i0}:{col}{iL})", f_calc, USD2, fill_tot, True, dbl)
put(ws, f"A{tr+2}", "Ineligibility order: WIP > Consigned > In-transit > Slow-moving. 3PL stock stays eligible but carries a rent reserve (Assumptions B13).", Font(name=F, size=9, italic=True, color="595959"))
ws.freeze_panes = "C5"; ws.auto_filter.ref = f"A4:L{iL}"
ws.conditional_formatting.add(f"J{i0}:J{iL}", FormulaRule(formula=[f'$J{i0}<>""'], fill=PatternFill("solid", fgColor="F8CBAD")))

# ---------------- GL Trial Balance ----------------
ar_sub = round(sum(x["amount"] for x in inv), 2)
inv_sub = round(sum(round(x["qty"] * x["cost"], 2) for x in invy), 2)
UNAPPLIED, CM_UNPOSTED, FREIGHT, SHRINK = 42500.00, 6800.00, 18750.00, 9420.00
gl_ar = round(ar_sub - UNAPPLIED + CM_UNPOSTED, 2)
gl_inv = round(inv_sub + FREIGHT - SHRINK, 2)
tb = [  # acct, name, debit, credit
 (1000, "Cash - operating", 185400, 0), (1200, "Accounts receivable - trade", gl_ar, 0),
 (1210, "Allowance for doubtful accounts", 0, 65000), (1400, "Inventory", gl_inv, 0),
 (1410, "Inventory obsolescence reserve", 0, 120000), (1500, "Prepaid expenses", 38000, 0),
 (1600, "Property & equipment, net", 1450000, 0), (2000, "Accounts payable", 0, 980000),
 (2100, "Accrued liabilities", 0, 210000), (2500, "Revolving line of credit", 0, 3000000),
 (2600, "Term loan", 0, 600000), (3000, "Common stock", 0, 500000),
]
dr = sum(t[2] for t in tb); cr = sum(t[3] for t in tb)
tb.append((3100, "Retained earnings", 0, round(dr - cr, 2)))
ws = wb.create_sheet("GL_Trial_Balance")
title(ws, "General Ledger Trial Balance as of 11/30/2026 (mock)", "Source data: client's GL. Debits must equal credits.")
headers(ws, 4, ["Account", "Account Name", "Debit ($)", "Credit ($)", "Net Balance ($)"], [10, 36, 16, 16, 16])
g0 = 5
for k, (acct, nm, d, c) in enumerate(tb):
    r = g0 + k
    put(ws, f"A{r}", acct, f_in); put(ws, f"B{r}", nm, f_in)
    put(ws, f"C{r}", d, f_in, USD2); put(ws, f"D{r}", c, f_in, USD2)
    put(ws, f"E{r}", f"=C{r}-D{r}", f_calc, USD2)
gL = g0 + len(tb) - 1; tr = gL + 1
put(ws, f"A{tr}", "Total", bold=True, fill=fill_tot, border=dbl); put(ws, f"B{tr}", None, fill=fill_tot, border=dbl)
for col in "CDE": put(ws, f"{col}{tr}", f"=SUM({col}{g0}:{col}{gL})", f_calc, USD2, fill_tot, True, dbl)
ws.freeze_panes = "A5"
def gl(acct):  # net balance lookup by account number
    return f"INDEX(GL_Trial_Balance!$E${g0}:$E${gL},MATCH({acct},GL_Trial_Balance!$A${g0}:$A${gL},0))"
TB_TOTAL_ROW = tr

# ---------------- GL Reconciliation ----------------
ws = wb.create_sheet("GL_Reconciliation")
title(ws, "Subledger-to-GL Reconciliation as of 11/30/2026", "Reconciling items are blue inputs with an explanation. Unexplained difference must be within tolerance.")
ws.column_dimensions["A"].width = 62; ws.column_dimensions["B"].width = 18; ws.column_dimensions["C"].width = 60
def sec(r, t):
    for col in "ABC": ws[f"{col}{r}"].fill = fill_hdr
    put(ws, f"A{r}", t, f_hdr); ws[f"A{r}"].fill = fill_hdr
# AR
sec(4, "1. Accounts Receivable (GL 1200)")
put(ws, "A5", "AR aging subledger total"); put(ws, "B5", f"=AR_Aging!G{aL+1}", f_link, USD2)
put(ws, "A6", "Add/(less) reconciling items:", Font(name=F, size=10, italic=True))
put(ws, "A7", "  Unapplied cash - receipt in GL, not yet applied to invoices"); put(ws, "B7", -UNAPPLIED, f_in, USD2)
put(ws, "C7", "Customer wire 11/29 received and posted to GL; not matched to invoices", f_sub)
put(ws, "A8", "  Credit memo CM-1188 in aging, not yet posted to GL"); put(ws, "B8", CM_UNPOSTED, f_in, USD2)
put(ws, "C8", "Issued 11/30 in AR module; GL batch posts 12/01", f_sub)
put(ws, "A9", "Adjusted subledger balance", bold=True); put(ws, "B9", "=B5+SUM(B7:B8)", f_calc, USD2, border=top_border, bold=True)
put(ws, "A10", "GL balance - account 1200"); put(ws, "B10", f"={gl(1200)}", f_link, USD2)
put(ws, "A11", "Unexplained difference", bold=True); put(ws, "B11", "=B10-B9", f_calc, USD2, fill_tot, True, dbl)
put(ws, "A12", "Status"); put(ws, "B12", f'=IF(ABS(B11)<={A}!$B$16,"Reconciled","INVESTIGATE")', f_link, bold=True)
# Inventory
sec(14, "2. Inventory (GL 1400)")
put(ws, "A15", "Perpetual inventory subledger total"); put(ws, "B15", f"=Inventory!G{iL+1}", f_link, USD2)
put(ws, "A16", "Add/(less) reconciling items:", Font(name=F, size=10, italic=True))
put(ws, "A17", "  Capitalized inbound freight - in GL, not in perpetual"); put(ws, "B17", FREIGHT, f_in, USD2)
put(ws, "C17", "Freight capitalized to GL 1400 at month-end; not allocated to SKUs. Excluded from borrowing base.", f_sub)
put(ws, "A18", "  Cycle count shrink - posted to GL, not yet in perpetual"); put(ws, "B18", -SHRINK, f_in, USD2)
put(ws, "C18", "11/28 cycle count loss booked to GL; perpetual quantities not yet adjusted. Deducted in borrowing base.", f_sub)
put(ws, "A19", "Adjusted subledger balance", bold=True); put(ws, "B19", "=B15+SUM(B17:B18)", f_calc, USD2, border=top_border, bold=True)
put(ws, "A20", "GL balance - account 1400"); put(ws, "B20", f"={gl(1400)}", f_link, USD2)
put(ws, "A21", "Unexplained difference", bold=True); put(ws, "B21", "=B20-B19", f_calc, USD2, fill_tot, True, dbl)
put(ws, "A22", "Status"); put(ws, "B22", f'=IF(ABS(B21)<={A}!$B$16,"Reconciled","INVESTIGATE")', f_link, bold=True)
# Revolver
sec(24, "3. Revolver Loan Balance (GL 2500 vs lender loan system)")
put(ws, "A25", "Loan balance per lender (Assumptions)"); put(ws, "B25", f"={A}!B14", f_link, USD2)
put(ws, "A26", "GL balance - account 2500 (shown as positive)"); put(ws, "B26", f"=-{gl(2500)}", f_link, USD2)
put(ws, "A27", "Unexplained difference", bold=True); put(ws, "B27", "=B26-B25", f_calc, USD2, fill_tot, True, dbl)
put(ws, "A28", "Status"); put(ws, "B28", f'=IF(ABS(B27)<={A}!$B$16,"Reconciled","INVESTIGATE")', f_link, bold=True)
for ref in ("B12", "B22", "B28"):
    ws.conditional_formatting.add(ref, FormulaRule(formula=[f'{ref}="INVESTIGATE"'], fill=PatternFill("solid", fgColor="FF9999")))
    ws.conditional_formatting.add(ref, FormulaRule(formula=[f'{ref}="Reconciled"'], fill=PatternFill("solid", fgColor="C6EFCE")))

# ---------------- Borrowing Base Certificate ----------------
ws = wb.create_sheet("Borrowing_Base")
title(ws, "Borrowing Base Certificate - Riverbend Industrial Supply, Inc. (fictional)", "As of 11/30/2026 | All amounts in USD | Every figure below is a formula linked to the supporting sheets")
ws.column_dimensions["A"].width = 58; ws.column_dimensions["B"].width = 18; ws.column_dimensions["C"].width = 12; ws.column_dimensions["D"].width = 52
put(ws, "A3", "As-of date:", bold=True); put(ws, "B3", f"={A}!B4", f_link, DATE)
def secb(r, t):
    for col in "ABCD": ws[f"{col}{r}"].fill = fill_hdr
    put(ws, f"A{r}", t, f_hdr); ws[f"A{r}"].fill = fill_hdr
    put(ws, f"B{r}", "Amount ($)", f_hdr); ws[f"B{r}"].fill = fill_hdr
    put(ws, f"C{r}", "% of Gross", f_hdr); ws[f"C{r}"].fill = fill_hdr
    put(ws, f"D{r}", "Source / basis", f_hdr); ws[f"D{r}"].fill = fill_hdr
def line(r, lab, f, src="", font=f_link, bold=False, border=None, fill=None, pct_of=None):
    put(ws, f"A{r}", lab, bold=bold, fill=fill, border=border)
    put(ws, f"B{r}", f, font, USD, fill, bold, border)
    if pct_of: put(ws, f"C{r}", f"=IF({pct_of}=0,0,B{r}/{pct_of})", f_calc, PCT, fill, False, border)
    elif fill or border: put(ws, f"C{r}", None, fill=fill, border=border)
    put(ws, f"D{r}", src, f_sub, fill=fill, border=border)
def arsum(reason): return f'=SUMIFS({arr("K")},{arr("J")},"{reason}")'
secb(5, "ACCOUNTS RECEIVABLE")
line(6, "Gross accounts receivable (aging)", f"=AR_Aging!G{aL+1}", "AR_Aging total", bold=True)
put(ws, "A7", "Less ineligibles:", Font(name=F, size=10, italic=True))
for r, (lab, reason, src) in enumerate([
    ("=\"  Over \"&Assumptions!B5&\" days past invoice\"", "Over 90", "Invoice-level, AR_Aging col J"),
    ("=\"  Cross-aging (customer >= \"&TEXT(Assumptions!B6,\"0%\")&\" over 90)\"", "Cross-aging", "Customers col M"),
    ("  Foreign, not credit-insured", "Foreign", "Customers col C, E"),
    ("  Affiliate / intercompany", "Affiliate", "Customers col D"),
    ("  Government (no assignment of claims)", "Government", "Customers col D")], start=8):
    line(r, lab, f"=-({arsum(reason)[1:]})", src, pct_of="$B$6")
line(13, "  Contra (AR offset by AP owed to customer)", f"=-Customers!O{cL+1}", "Customers col O", pct_of="$B$6")
line(14, "=\"  Concentration excess (over \"&TEXT(Assumptions!B7,\"0%\")&\" of eligible)\"", f"=-Customers!R{cL+1}", "Customers col R", pct_of="$B$6")
line(15, "  Unapplied cash", "=GL_Reconciliation!B7", "GL_Reconciliation - cash received but not applied", pct_of="$B$6")
line(16, "Total AR ineligibles", "=SUM(B8:B15)", "", f_calc, True, top_border, pct_of="$B$6")
line(17, "Eligible accounts receivable", "=B6+B16", "", f_calc, True, None, fill_tot, pct_of="$B$6")
line(18, "AR advance rate", None, "Assumptions B8")
put(ws, "B18", f"={A}!B8", f_link, PCT)
line(19, "AR availability", "=B17*B18", "", f_calc, True, dbl)

secb(21, "INVENTORY (AT COST)")
def invsum(reason): return f'SUMIFS(Inventory!$K${i0}:$K${iL},Inventory!$J${i0}:$J${iL},"{reason}")'
line(22, "Gross inventory (perpetual)", f"=Inventory!G{iL+1}", "Inventory total", bold=True)
put(ws, "A23", "Less ineligibles:", Font(name=F, size=10, italic=True))
for r, (lab, reason) in enumerate([("  Work in process", "WIP"), ("  Consigned at customer sites", "Consigned"),
                                   ("  In-transit", "In-transit"), ("=\"  Slow-moving (no movement > \"&Assumptions!B11&\" days)\"", "Slow-moving")], start=24):
    line(r, lab, f"=-{invsum(reason)}", "Inventory col J", pct_of="$B$22")
line(28, "  Unposted cycle count shrink", "=GL_Reconciliation!B18", "GL_Reconciliation - loss not yet in perpetual", pct_of="$B$22")
line(29, "Total inventory ineligibles", "=SUM(B24:B28)", "", f_calc, True, top_border, pct_of="$B$22")
line(30, "Eligible inventory", "=B22+B29", "", f_calc, True, None, fill_tot, pct_of="$B$22")
line(31, "Inventory advance rate", None, "Assumptions B9"); put(ws, "B31", f"={A}!B9", f_link, PCT)
line(32, "Inventory availability before sublimit", "=B30*B31", "", f_calc)
line(33, "Inventory sublimit", f"={A}!B10", "Assumptions B10")
line(34, "Inventory availability (lesser of)", "=MIN(B32,B33)", "", f_calc, True, dbl)

secb(36, "BORROWING BASE & AVAILABILITY")
line(37, "Gross availability (AR + inventory)", "=B19+B34", "", f_calc, True)
line(38, "Less: rent reserve (3PL, no landlord waiver)", f"=-{A}!B13", "Assumptions B13")
line(39, "Borrowing base", "=B37+B38", "", f_calc, True, top_border, fill_tot)
line(40, "Revolving facility limit", f"={A}!B12", "Assumptions B12")
line(41, "Maximum borrowing (lesser of borrowing base and limit)", "=MIN(B39,B40)", "", f_calc, True)
line(42, "Less: revolver loan outstanding", f"=-{A}!B14", "Assumptions B14; reconciled to GL 2500")
line(43, "Less: letters of credit outstanding", f"=-{A}!B15", "Assumptions B15")
line(44, "Excess availability / (overadvance)", "=B41+B42+B43", "", f_calc, True, dbl, fill_key)
put(ws, "A45", "Status")
put(ws, "B45", '=IF(B44>=0,"Within borrowing base","OVERADVANCE")', bold=True)
ws.conditional_formatting.add("B45", FormulaRule(formula=['B45="OVERADVANCE"'], fill=PatternFill("solid", fgColor="FF9999")))
ws.conditional_formatting.add("B45", FormulaRule(formula=['B45="Within borrowing base"'], fill=PatternFill("solid", fgColor="C6EFCE")))
put(ws, "A46", "Borrowing base as % of gross collateral")
put(ws, "B46", "=IF((B6+B22)=0,0,B39/(B6+B22))", f_calc, PCT)
put(ws, "A47", "Checks status (see Checks sheet)"); put(ws, "B47", '=Checks!B3', f_link, bold=True)
ws.freeze_panes = "A5"

# ---------------- Checks ----------------
ws = wb.create_sheet("Checks")
title(ws, "Control Checks", "Every check must show OK before the borrowing base certificate is relied on.")
ws.column_dimensions["A"].width = 70; ws.column_dimensions["B"].width = 18; ws.column_dimensions["C"].width = 10
put(ws, "A3", "Overall status", bold=True)
headers(ws, 5, ["Check", "Difference ($)", "Result"], [70, 18, 10])
checks = [
 ("Trial balance: debits = credits", f"=GL_Trial_Balance!C{TB_TOTAL_ROW}-GL_Trial_Balance!D{TB_TOTAL_ROW}"),
 ("AR aging total = sum of customer totals", f"=AR_Aging!G{aL+1}-Customers!G{cL+1}"),
 ("Customer aging buckets add up to total AR", f"=Customers!H{cL+1}+Customers!I{cL+1}+Customers!J{cL+1}+Customers!K{cL+1}-Customers!G{cL+1}"),
 ("AR: ineligible + eligible = gross (invoice level)", f"=AR_Aging!K{aL+1}+AR_Aging!L{aL+1}-AR_Aging!G{aL+1}"),
 ("BBC eligible AR = customer net eligible less unapplied cash", f"=Borrowing_Base!B17-(Customers!S{cL+1}+GL_Reconciliation!B7)"),
 ("Inventory: ineligible + eligible = gross", f"=Inventory!K{iL+1}+Inventory!L{iL+1}-Inventory!G{iL+1}"),
 ("AR subledger reconciles to GL 1200", "=GL_Reconciliation!B11"),
 ("Inventory perpetual reconciles to GL 1400", "=GL_Reconciliation!B21"),
 ("Revolver per lender reconciles to GL 2500", "=GL_Reconciliation!B27"),
]
for k, (lab, f) in enumerate(checks):
    r = 6 + k
    put(ws, f"A{r}", lab); put(ws, f"B{r}", f, f_link, USD2)
    put(ws, f"C{r}", f'=IF(ABS(B{r})<={A}!$B$16,"OK","ERROR")', f_link, bold=True)
r = 6 + len(checks)
put(ws, f"A{r}", "Excess availability is not negative (no overadvance)")
put(ws, f"B{r}", "=Borrowing_Base!B44", f_link, USD2)
put(ws, f"C{r}", f'=IF(B{r}>=0,"OK","ERROR")', f_calc, bold=True)
put(ws, "B3", f'=IF(COUNTIF(C6:C{r},"OK")={r-5},"ALL CHECKS OK","ERRORS - REVIEW")', bold=True)
for rng in (f"C6:C{r}", "B3"):
    first = rng.split(":")[0]
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("OK",{first}))'], fill=PatternFill("solid", fgColor="C6EFCE")))
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("ERROR",{first}))'], fill=PatternFill("solid", fgColor="FF9999")))

# order sheets
order = ["README", "Borrowing_Base", A, AR, "Customers", "Inventory", "GL_Trial_Balance", "GL_Reconciliation", "Checks"]
wb._sheets = [wb[n] for n in order]
wb.active = 1
from openpyxl.worksheet.properties import PageSetupProperties
for s in wb.worksheets:
    s.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    s.page_setup.fitToWidth = 1; s.page_setup.fitToHeight = 0
    s.page_setup.orientation = "portrait" if s.title in ("Borrowing_Base", "Assumptions", "GL_Trial_Balance", "Checks") else "landscape"
bbs = wb["Borrowing_Base"]
for r in range(1, 48):
    bbs[f"A{r}"].alignment = Alignment(horizontal="left")
wb["Borrowing_Base"].sheet_properties.tabColor = "FFC000"
wb.save("Borrowing_Base_Model.xlsx")
print("saved")
