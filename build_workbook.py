#!/usr/bin/env python3
"""Build clinic-pharmacy-finance.xlsx — MedLedger v4 clinic & pharmacy finance workbook (SAMPLE seed).
Yellow = input, blue = formula. English sheet names/titles, Home first, Guide last, back-to-Home links, RTL layout, 13 sheets, no macros, no external links.
Usage: python3 build_workbook.py [output.xlsx]
"""
import sys
from datetime import date, timedelta
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink

AS_OF = date(2026, 12, 26)
def d(off): return AS_OF + timedelta(days=off)

B1, B2, B3 = "فرع النيل SAMPLE", "فرع الجامعة SAMPLE", "فرع الساحل SAMPLE"
P1, P2 = "طبيب باطنة أ SAMPLE", "طبيب أسنان ب SAMPLE"
P3, P4 = "أخصائي أشعة وتحاليل ج SAMPLE", "صيدلي مسؤول د SAMPLE"
IA, IB, IC = "شركة تأمين أ SAMPLE", "شركة تأمين ب SAMPLE", "شركة تأمين ج SAMPLE"

SERVICES = [
 ("S1",B1,"كشف باطنة SAMPLE","كشف",P1,420,350,5,60),("S2",B1,"متابعة باطنة SAMPLE","متابعة",P1,260,200,5,35),
 ("S3",B1,"أشعة تشخيصية SAMPLE","أشعة",P3,180,650,10,210),("S4",B1,"إجراء أسنان SAMPLE","أسنان",P2,95,1200,8,430),
 ("S5",B2,"كشف باطنة SAMPLE","كشف",P1,360,320,5,55),("S6",B2,"تحاليل معملية SAMPLE","تحاليل",P3,540,240,12,95),
 ("S7",B2,"إجراء أسنان SAMPLE","أسنان",P2,80,1100,8,400),("S8",B2,"استشارة صيدلية SAMPLE","صيدلية",P4,300,50,0,10),
 ("S9",B3,"كشف باطنة SAMPLE","كشف",P1,290,300,5,50),("S10",B3,"أشعة تشخيصية SAMPLE","أشعة",P3,130,600,10,200),
 ("S11",B3,"إجراء أسنان SAMPLE","أسنان",P2,64,1050,5,380),("S12",B1,"استشارة صيدلية SAMPLE","صيدلية",P4,380,50,0,10),
 ("S13",B3,"استشارة صيدلية SAMPLE","صيدلية",P4,240,50,0,10),("S14",B2,"متابعة باطنة SAMPLE","متابعة",P1,210,180,5,30)]
CLAIMS = [
 ("C1",B1,IA,-100,-70,48000,45600,45600,"محصلة"),("C2",B1,IA,-78,-48,62000,58900,30000,"محصلة جزئيًا"),
 ("C3",B1,IB,-42,-12,38500,0,0,"قيد المراجعة"),("C4",B2,IB,-65,-35,54000,51300,51300,"محصلة"),
 ("C5",B2,IC,-48,-18,29750,26775,12000,"محصلة جزئيًا"),("C6",B2,IA,-24,6,71500,67925,0,"معتمدة"),
 ("C7",B3,IC,-110,-80,41200,37080,37080,"محصلة"),("C8",B3,IB,-125,-95,33800,30420,10000,"محصلة جزئيًا"),
 ("C9",B3,IA,-34,-4,52600,0,0,"قيد المراجعة"),("C10",B1,IC,-93,-63,27400,21920,0,"معتمدة"),
 ("C11",B2,IB,-58,-28,18900,0,0,"مرفوضة"),("C12",B1,IA,-16,14,44900,42655,20000,"محصلة جزئيًا")]
INVENTORY = [
 ("I1",B1,"صنف صيدلي أ SAMPLE","أدوية",420,85,120,210,120,14),("I2",B1,"صنف صيدلي ب SAMPLE","أدوية",95,240,330,24,60,5),
 ("I3",B1,"صنف صيدلي ج SAMPLE","أدوية",38,610,820,68,45,1.6),("I4",B1,"مستلزم طبي أ SAMPLE","مستلزمات",12,45,70,-6,40,3),
 ("I5",B2,"صنف صيدلي د SAMPLE","أدوية",560,62,95,320,150,18),("I6",B2,"صنف صيدلي هـ SAMPLE","أدوية",74,180,250,15,80,6),
 ("I7",B2,"منتج عناية أ SAMPLE","عناية",210,130,185,95,70,7),("I8",B2,"صنف صيدلي و SAMPLE","أدوية",26,920,1250,150,20,0.8),
 ("I9",B3,"صنف صيدلي ز SAMPLE","أدوية",340,78,115,260,100,11),("I10",B3,"صنف صيدلي ح SAMPLE","أدوية",52,310,430,42,55,3),
 ("I11",B3,"مستلزم طبي ب SAMPLE","مستلزمات",18,540,720,-12,30,1.2),("I12",B3,"منتج عناية ب SAMPLE","عناية",480,38,60,400,160,16),
 ("I13",B1,"صنف صيدلي ط SAMPLE","أدوية",150,210,290,88,60,4.5),("I14",B2,"صنف صيدلي ي SAMPLE","أدوية",88,150,210,28,50,3.2)]
COLLECTIONS = [
 ("D1",B1,-13,28400,21300,26000),("D2",B1,-10,26100,19800,22000),("D3",B1,-7,24750,18250,19000),
 ("D4",B1,-4,22900,16900,15500),("D5",B1,-1,21400,15700,13100),("D6",B2,-13,23800,17600,18000),
 ("D7",B2,-10,22100,16400,15000),("D8",B2,-7,20650,15150,12500),("D9",B2,-4,19300,14200,9800),
 ("D10",B2,-1,18100,13300,8000),("D11",B3,-13,18900,13800,14000),("D12",B3,-10,17450,12750,11500),
 ("D13",B3,-7,16200,11900,9200),("D14",B3,-4,15100,11100,6800),("D15",B3,-1,14250,10450,5580)]
PROVIDERS = [
 ("PR1",B1,P1,32,6000,750),("PR2",B2,P1,30,5000,500),("PR3",B3,P1,30,4500,0),
 ("PR4",B1,P2,38,4000,500),("PR5",B2,P2,36,3500,250),("PR6",B3,P2,36,3000,0),
 ("PR7",B1,P3,22,5000,0),("PR8",B2,P3,20,4500,300),("PR9",B3,P3,20,4000,0),
 ("PR10",B1,P4,6,9000,300),("PR11",B2,P4,6,8500,0),("PR12",B3,P4,6,8000,150)]
EXPENSES = [
 ("E1",B1,"إيجار",65000),("E2",B1,"رواتب إدارية",78000),("E3",B1,"مرافق",18000),
 ("E4",B1,"مستلزمات تشغيل",26000),("E5",B1,"تسويق",12000),("E6",B2,"إيجار",54000),
 ("E7",B2,"رواتب إدارية",66000),("E8",B2,"مرافق",15200),("E9",B2,"مستلزمات تشغيل",21800),
 ("E10",B2,"تسويق",10000),("E11",B3,"إيجار",42000),("E12",B3,"رواتب إدارية",54000),
 ("E13",B3,"مرافق",12400),("E14",B3,"مستلزمات تشغيل",17600),("E15",B3,"تسويق",8000)]
BRANCHES = [(B1,486000,68),(B2,392000,70),(B3,274000,66)]
REMITTANCES = [
 ("RMT-1001",B1,IA,"C1",-66,48000,45600,42000,3600,0,0),
 ("RMT-1002",B1,IA,"CLM-1002",-40,62000,58900,30000,5900,3000,20000),
 ("RMT-1003",B2,IC,"C5",-14,29750,26775,12000,2675,2100,10000),
 ("RMT-1004",B3,IB,"C8",-88,33800,30420,10000,3042,0,17378),
 ("RMT-1005",B1,IC,"C10",-55,27400,21920,0,2192,19728,0),
 ("RMT-1006",B1,IA,"C12",-8,44900,42655,20000,4265,0,18390)]
SUPPLIER_RETURNS = [
 ("RET-1001",B1,"مورد صيدلي أ SAMPLE","صنف صيدلي ب SAMPLE","LOT-B1 SAMPLE",24,-3,20,240,4320,0,"قيد الإرسال",None,7),
 ("RET-1002",B2,"مورد صيدلي ب SAMPLE","صنف صيدلي هـ SAMPLE","LOT-H SAMPLE",15,-20,30,180,4860,4860,"إشعار دائن مستلم","CN-100 SAMPLE",-5),
 ("RET-1003",B3,"مورد صيدلي ج SAMPLE","مستلزم طبي ب SAMPLE","LOT-M SAMPLE",-12,-9,10,540,2700,1200,"قبول جزئي","CN-101 SAMPLE",4),
 ("RET-1004",B1,"مورد صيدلي أ SAMPLE","صنف صيدلي ج SAMPLE","LOT-C SAMPLE",68,-1,8,610,4392,0,"بانتظار قبول المورد",None,10)]

EMERALD, GOLD = "07332B", "C9A227"
INPUT_FILL = PatternFill("solid", fgColor="FFF3B0")
FORMULA_FILL = PatternFill("solid", fgColor="DCEEFF")
HEAD_FILL = PatternFill("solid", fgColor=EMERALD)
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=EMERALD)
HEAD_FONT = Font(name="Calibri", size=11, bold=True, color="F8F1DC")
BOLD = Font(name="Calibri", size=11, bold=True)
NORMAL = Font(name="Calibri", size=11)
FORMULA_FONT = Font(name="Calibri", size=11, color="0B3D66")
THIN = Side(style="thin", color="D8CBA8")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY, NUM, PCT, DATEF = '#,##0.00', '#,##0.##', '0.00"%"', 'dd/mm/yyyy'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

def setup(ws, title, note, widths, freeze="A5", landscape=True):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddHeader.center.text = "MedLedger v4 SAMPLE - fictional data"
    ws.oddFooter.center.text = "Page &P of &N"
    ws.print_title_rows = "1:4"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(widths))
    c = ws.cell(row=1, column=1, value=title); c.font = TITLE_FONT; c.alignment = RIGHT
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(widths))
    c = ws.cell(row=2, column=1, value=note); c.font = Font(name="Calibri", size=10, italic=True, color="64736C")
    c.alignment = RIGHT
    if len(widths) > 2:
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=len(widths) - 1)
    c = ws.cell(row=3, column=1, value="Yellow = editable input, blue = live formula (do not type over blue cells). All data is fictional SAMPLE.")
    c.font = Font(name="Calibri", size=10, bold=True, color="9A6A00"); c.alignment = RIGHT
    if ws.title != "Home":
        link = ws.cell(row=3, column=len(widths), value="Back to Home")
        link.hyperlink = Hyperlink(ref=link.coordinate, location="'Home'!A1", display="Back to Home")
        link.font = Font(name="Calibri", size=11, bold=True, color="0E7C6B", underline="single")
        link.alignment = CENTER
    if freeze: ws.freeze_panes = freeze

def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = HEAD_FONT, HEAD_FILL, CENTER, BORDER
    ws.row_dimensions[row].height = 34
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(headers))}{row}"

def put(ws, row, col, value, kind="input", fmt=None):
    c = ws.cell(row=row, column=col, value=value)
    c.border, c.alignment = BORDER, CENTER
    if kind == "input": c.fill, c.font = INPUT_FILL, NORMAL
    elif kind == "formula": c.fill, c.font = FORMULA_FILL, FORMULA_FONT
    elif kind == "total": c.fill, c.font = PatternFill("solid", fgColor="EFE3BC"), BOLD
    else: c.font = NORMAL
    if fmt: c.number_format = fmt
    return c

def totals_row(ws, row, label, formulas):
    put(ws, row, 1, label, "total")
    for col, f in formulas.items():
        put(ws, row, col, f, "total", MONEY)

wb = Workbook()

# 1) Home (first sheet: as-of date, KPIs, links to every sheet)
ws = wb.active; ws.title = "Home"
setup(ws, "MedLedger v4 - Clinic & Pharmacy Finance (SAMPLE)",
      "Finance only: service revenue, insurance claims and remittances, pharmacy stock and supplier returns, daily collections, provider payouts and branch profit. No medical records and no patient data.",
      [38, 20, 34, 22], freeze=None, landscape=False)
header_row(ws, 4, ["Item", "Value", "Go to sheet", "What it holds"])
home_rows = [
 ("As-of date for aging and expiry (input)", AS_OF, "Services", "Service revenue and margin"),
 ("Service revenue, net (EGP)", "=Services!L39", "Claims", "Insurance claims and aging"),
 ("Insurance outstanding (EGP)", "=Claims!J35", "Remittances", "Payer remittance variance proof"),
 ("Patient share after insurance (EGP)", "=Remittances!J25", "Payer-Aging", "Outstanding by insurer and age bucket"),
 ("Contractual adjustment (EGP)", "=Remittances!H25", "Inventory", "Pharmacy stock value and expiry"),
 ("Unallocated remittance amount (EGP)", "=Remittances!M25", "FEFO-Plan", "Earliest-expiry dispensing plan"),
 ("Pharmacy inventory value (EGP)", "=Inventory!K35", "Rejection-Owners", "Denial follow-up owners"),
 ("Pending supplier credit (EGP)", "='Supplier-Returns'!M25", "Collections", "Daily cash, card and insurance"),
 ("Daily collections total (EGP)", "=Collections!G35", "Providers-Expenses", "Provider payouts and expenses"),
 ("Provider payouts, net owed (EGP)", "='Providers-Expenses'!J25", "Supplier-Returns", "Near-expiry returns and credit notes"),
 ("Provider balance remaining (EGP)", "='Providers-Expenses'!L25", "Branch-PnL-Checks", "Branch profit and 15 zero checks"),
 ("Operating profit (EGP)", "='Branch-PnL-Checks'!K8", "Guide", "How to use this workbook (last sheet)"),
]
for i, (label, value, sheet, holds) in enumerate(home_rows):
    r = 5 + i
    put(ws, r, 1, label, "plain"); ws.cell(row=r, column=1).alignment = RIGHT
    put(ws, r, 2, value, "input" if i == 0 else "formula", DATEF if i == 0 else MONEY)
    c = put(ws, r, 3, sheet, "plain")
    c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{sheet}'!A1", display=sheet)
    c.font = Font(name="Calibri", size=11, bold=True, color="0E7C6B", underline="single")
    put(ws, r, 4, holds, "plain"); ws.cell(row=r, column=4).alignment = RIGHT
    ws.row_dimensions[r].height = 24
ASOF = "'Home'!$B$5"

# 2) خدمات
ws = wb.create_sheet("Services")
setup(ws, "Services - Service Revenue (SAMPLE)", "خدمات مجمعة بالعدد والسعر ونسبة الخصم والتكلفة المباشرة، دون أي بيانات عن الأشخاص الذين تلقوا الخدمة.",
      [9,20,24,12,26,10,12,10,13,14,13,14,14,14,11])
header_row(ws, 4, ["Code","Branch","Service","Category","Provider","Qty","Price","Discount %","Unit cost",
                   "Gross","Discount value","Net","Direct cost","Margin","Margin %"])
for i in range(34):
    r = 5 + i; s = SERVICES[i] if i < len(SERVICES) else ("",)*9
    for col, v in enumerate(s, 1):
        put(ws, r, col, v if v != "" else None, "input",
            NUM if col in (6,8) else MONEY if col in (7,9) else None)
    put(ws, r, 10, f'=IF($A{r}="","",F{r}*G{r})', "formula", MONEY)
    put(ws, r, 11, f'=IF($A{r}="","",J{r}*H{r}/100)', "formula", MONEY)
    put(ws, r, 12, f'=IF($A{r}="","",J{r}-K{r})', "formula", MONEY)
    put(ws, r, 13, f'=IF($A{r}="","",F{r}*I{r})', "formula", MONEY)
    put(ws, r, 14, f'=IF($A{r}="","",L{r}-M{r})', "formula", MONEY)
    put(ws, r, 15, f'=IF(OR($A{r}="",L{r}=0),"",N{r}/L{r}*100)', "formula", PCT)
totals_row(ws, 39, "Total", {10:"=SUM(J5:J38)",11:"=SUM(K5:K38)",12:"=SUM(L5:L38)",
                                13:"=SUM(M5:M38)",14:"=SUM(N5:N38)"})

# 3) مطالبات
ws = wb.create_sheet("Claims")
setup(ws, "Claims - Insurance Claims and Outstanding (SAMPLE)", "المبلغ المقدم والمبلغ المعتمد والمبلغ المحصل والمتبقي وفئة عمر المستحق، محسوبة حتى التاريخ المختار في ورقة شرح.",
      [9,20,22,13,13,14,14,14,15,14,14,11,13,12,30,13,22,18,14,30])
header_row(ws, 4, ["Claim no.","Branch","Insurer","Claim date","Due date","Billed","Approved","Collected",
                   "Status","Outstanding","Unapproved","Days overdue","Aging bucket","Collection %","Rejection reason","Follow-up date","Follow-up owner","Denial category","Appeal deadline","Next action"])
CLAIM_EXTRA = {"C2": ("", d(-2), None, None, None, None), "C11": ("نقص مستند مالي مرفق SAMPLE", d(3), "مسؤول مطالبات أ SAMPLE", "مستندات ناقصة", d(12), "استكمال المستند المالي وإعادة الإرسال")}
for i in range(30):
    r = 5 + i
    if i < len(CLAIMS):
        code, br, ins, dd, due, amt, app, col, st = CLAIMS[i]
        vals = [code, br, ins, d(dd), d(due), amt, app, col, st]
    else: vals = [None]*9
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, "input", DATEF if col in (4,5) else MONEY if col in (6,7,8) else None)
    put(ws, r, 10, f'=IF($A{r}="","",MAX(G{r}-H{r},0))', "formula", MONEY)
    put(ws, r, 11, f'=IF($A{r}="","",MAX(F{r}-G{r},0))', "formula", MONEY)
    put(ws, r, 12, f'=IF($A{r}="","",{ASOF}-E{r})', "formula", NUM)
    put(ws, r, 13, f'=IF(OR($A{r}="",J{r}=0),"—",IF(L{r}<=0,"غير مستحق",IF(L{r}<=30,"1–30",IF(L{r}<=60,"31–60",IF(L{r}<=90,"61–90","أكثر من 90")))))', "formula")
    put(ws, r, 14, f'=IF(OR($A{r}="",G{r}=0),"",H{r}/G{r}*100)', "formula", PCT)
    extra = CLAIM_EXTRA.get(vals[0], (None,)*6) if vals[0] else (None,)*6
    put(ws, r, 15, extra[0], "input"); put(ws, r, 16, extra[1], "input", DATEF)
    put(ws, r, 17, extra[2], "input"); put(ws, r, 18, extra[3], "input")
    put(ws, r, 19, extra[4], "input", DATEF); put(ws, r, 20, extra[5], "input")
totals_row(ws, 35, "Total", {6:"=SUM(F5:F34)",7:"=SUM(G5:G34)",8:"=SUM(H5:H34)",
                                10:"=SUM(J5:J34)",11:"=SUM(K5:K34)"})
dv = DataValidation(type="list", formula1='"مقدمة,قيد المراجعة,معتمدة,محصلة جزئيًا,محصلة,مرفوضة,مستأنفة"', allow_blank=True)
ws.add_data_validation(dv); dv.add("I5:I34")


# 3b) Remittances + Payer-Aging
ws = wb.create_sheet("Remittances")
setup(ws, "Remittances - Payer Settlement Variance (SAMPLE)",
      "Each payer settlement line: billed, allowed, contractual adjustment, paid, patient share (amount only, no personal data), denied, pending and unallocated. Unallocated must be 0.00.",
      [13,20,22,13,13,14,14,16,14,16,12,12,14,11])
header_row(ws, 4, ["Remittance ref","Branch","Insurer","Claim no.","Remittance date","Billed","Allowed",
                   "Contractual adjustment","Paid by payer","Patient share","Denied","Pending","Unallocated","Paid % of allowed"])
for i in range(20):
    r = 5 + i
    if i < len(REMITTANCES):
        code, br, ins, claim, rd, billed, allowed, paid, patient, denied, pending = REMITTANCES[i]
        vals = [code, br, ins, claim, d(rd), billed, allowed]
    else:
        vals = [None]*7; paid = patient = denied = pending = None
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, "input", DATEF if col == 5 else MONEY if col in (6,7) else None)
    put(ws, r, 8, f'=IF($A{r}="","",F{r}-G{r})', "formula", MONEY)
    for col, v in [(9,paid),(10,patient),(11,denied),(12,pending)]:
        put(ws, r, col, v, "input", MONEY)
    put(ws, r, 13, f'=IF($A{r}="","",G{r}-I{r}-J{r}-K{r}-L{r})', "formula", MONEY)
    put(ws, r, 14, f'=IF(OR($A{r}="",G{r}=0),"",I{r}/G{r}*100)', "formula", PCT)
totals_row(ws, 25, "Total", {c: f"=SUM({get_column_letter(c)}5:{get_column_letter(c)}24)"
                             for c in (6,7,8,9,10,11,12,13)})

ws = wb.create_sheet("Payer-Aging")
setup(ws, "Payer Aging - Outstanding by Insurer (SAMPLE)",
      "Outstanding claims grouped by insurer and aging bucket, as of the Home date. The total must equal total insurance outstanding on Claims.",
      [26,13,15,13,13,13,13,16,16])
header_row(ws, 4, ["Insurer","Open claims","Not due","1-30","31-60","61-90","Over 90","Outstanding","Over-90 share %"])
for i in range(10):
    r = 5 + i
    put(ws, r, 1, [IA, IB, IC][i] if i < 3 else None, "input")
    put(ws, r, 2, f'=IF($A{r}="","",COUNTIFS(Claims!$C$5:$C$34,$A{r},Claims!$J$5:$J$34,">0"))', "formula", NUM)
    for col, bucket in [(3,"غير مستحق"),(4,"1–30"),(5,"31–60"),(6,"61–90"),(7,"أكثر من 90")]:
        put(ws, r, col, f'=IF($A{r}="","",SUMIFS(Claims!$J$5:$J$34,Claims!$C$5:$C$34,$A{r},Claims!$M$5:$M$34,"{bucket}"))', "formula", MONEY)
    put(ws, r, 8, f'=IF($A{r}="","",SUM(C{r}:G{r}))', "formula", MONEY)
    put(ws, r, 9, f'=IF(OR($A{r}="",H{r}=0),"",G{r}/H{r}*100)', "formula", PCT)
totals_row(ws, 15, "Total", {c: f"=SUM({get_column_letter(c)}5:{get_column_letter(c)}14)"
                             for c in (2,3,4,5,6,7,8)})

# 4) مخزون
ws = wb.create_sheet("Inventory")
setup(ws, "Inventory - Pharmacy Stock and Expiry (SAMPLE)", "قيمة المخزون بسعر التكلفة، وأيام التغطية، وحالة صلاحية المخزون، والكمية المقترحة لإعادة الطلب.",
      [9,20,24,12,10,12,12,13,11,12,14,14,14,12,15,11,13,13,16,20,14,13,12,12,13,13,14])
header_row(ws, 4, ["Code","Branch","Item","Category","Qty","Unit cost","Sale price","Expiry date",
                   "Reorder level","Avg daily use","Stock value","Retail value","Potential margin","Days to expiry",
                   "Expiry status","Cover days","Reorder?","Suggested order qty","Batch","Supplier","Storage location","Received date","Stop-sale days","Supplier return cutoff days","Expected to sell before expiry (FEFO)","Qty that may expire unsold","Value that may expire unsold"])
for i in range(30):
    r = 5 + i
    if i < len(INVENTORY):
        code, br, nm, cat, qty, cost, sale, exp, reo, avg = INVENTORY[i]
        vals = [code, br, nm, cat, qty, cost, sale, d(exp), reo, avg]
    else: vals = [None]*10
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, "input", DATEF if col == 8 else MONEY if col in (6,7) else NUM if col in (5,9,10) else None)
    put(ws, r, 11, f'=IF($A{r}="","",E{r}*F{r})', "formula", MONEY)
    put(ws, r, 12, f'=IF($A{r}="","",E{r}*G{r})', "formula", MONEY)
    put(ws, r, 13, f'=IF($A{r}="","",E{r}*(G{r}-F{r}))', "formula", MONEY)
    put(ws, r, 14, f'=IF($A{r}="","",H{r}-{ASOF})', "formula", NUM)
    put(ws, r, 15, f'=IF($A{r}="","",IF(N{r}<0,"منتهية",IF(N{r}<=30,"تنتهي خلال 30 يومًا أو أقل",IF(N{r}<=60,"تنتهي خلال 60 يومًا أو أقل",IF(N{r}<=90,"تنتهي خلال 90 يومًا أو أقل","سليمة")))))', "formula")
    put(ws, r, 16, f'=IF(OR($A{r}="",J{r}=0),"",E{r}/J{r})', "formula", NUM)
    put(ws, r, 17, f'=IF($A{r}="","",IF(E{r}<=I{r},"نعم — اطلب","لا"))', "formula")
    put(ws, r, 18, f'=IF($A{r}="","",IF(E{r}<=I{r},MAX(I{r}*2-E{r},0),0))', "formula", NUM)
    put(ws, r, 19, ("BATCH-" + vals[0] + " SAMPLE") if vals[0] else None, "input")
    put(ws, r, 20, "مورد صيدلي أ SAMPLE" if vals[0] in ("I2","I13") else None, "input")
    put(ws, r, 21, "رف أ SAMPLE" if vals[0] in ("I2","I13") else None, "input")
    put(ws, r, 22, d(-70) if vals[0]=="I2" else d(-20) if vals[0]=="I13" else None, "input", DATEF)
    put(ws, r, 23, 7 if vals[0] in ("I2","I13") else 30, "input", NUM)
    put(ws, r, 24, 45 if vals[0] in ("I2","I13") else 90, "input", NUM)
    put(ws, r, 25, f'=IF($A{r}="","",IF(N{r}<0,0,MIN(E{r},INT(J{r}*MAX(N{r}-W{r},0)))))', "formula", NUM)
    put(ws, r, 26, f'=IF($A{r}="","",MAX(E{r}-Y{r},0))', "formula", NUM)
    put(ws, r, 27, f'=IF($A{r}="","",Z{r}*F{r})', "formula", MONEY)
totals_row(ws, 35, "Total", {11:"=SUM(K5:K34)",12:"=SUM(L5:L34)",13:"=SUM(M5:M34)",27:"=SUM(AA5:AA34)"})

# 4b) FEFO + owners
ws = wb.create_sheet("FEFO-Plan")
setup(ws, "FEFO Plan - Earliest Expiry First (SAMPLE)", "مرجعها ورقة Inventory: الأقرب انتهاء أولا، والمتوقع بيعه بعد خصم أيام إيقاف البيع. وفي تطبيق الويب تخصم أيضا أيام التشغيلات الأقدم من الصنف نفسه.",
      [9,24,20,10,13,12,13,13,14,34])
header_row(ws, 4, ["Code","Item","Branch","Qty","Expiry date","Days to expiry","Expected to sell before expiry","Qty that may expire unsold","Value that may expire unsold","Suggested action"])
for i in range(30):
    r=5+i; src=5+i
    put(ws,r,1,f'=IF(\'Inventory\'!A{src}="","",\'Inventory\'!A{src})',"formula")
    put(ws,r,2,f'=IF($A{r}="","",\'Inventory\'!C{src})',"formula")
    put(ws,r,3,f'=IF($A{r}="","",\'Inventory\'!B{src})',"formula")
    put(ws,r,4,f'=IF($A{r}="","",\'Inventory\'!E{src})',"formula",NUM)
    put(ws,r,5,f'=IF($A{r}="","",\'Inventory\'!H{src})',"formula",DATEF)
    put(ws,r,6,f'=IF($A{r}="","",\'Inventory\'!N{src})',"formula",NUM)
    put(ws,r,7,f'=IF($A{r}="","",\'Inventory\'!Y{src})',"formula",NUM)
    put(ws,r,8,f'=IF($A{r}="","",\'Inventory\'!Z{src})',"formula",NUM)
    put(ws,r,9,f'=IF($A{r}="","",\'Inventory\'!AA{src})',"formula",MONEY)
    put(ws,r,10,f'=IF($A{r}="","",IF(F{r}<0,"اعزل الصنف المنتهي واعتمد شطبه من الحسابات",IF(H{r}=0,"اصرف هذه التشغيلة أولا لأنها الأقرب انتهاء",IF(F{r}>\'Inventory\'!X{src},"أرجع الكمية التي قد تنتهي إلى المورد قبل آخر موعد للإرجاع","انقل الكمية إلى فرع أسرع في البيع، أو خفض السعر حسب سياستك"))))',"formula")
totals_row(ws,35,"Total",{9:"=SUM(I5:I34)"})
ws = wb.create_sheet("Rejection-Owners")
setup(ws, "Rejection Owners - Denial Follow-up Summary (SAMPLE)", "عدد المطالبات المرفوضة والمستأنفة وقيمتها لكل مسؤول متابعة، من ورقة Claims.",
      [28,12,16,14,16])
header_row(ws,4,["Follow-up owner","Open claims","Billed value","Past deadline","Nearest deadline"])
owners=["مسؤول مطالبات أ SAMPLE"]
for i in range(20):
    r=5+i; put(ws,r,1,owners[i] if i<len(owners) else None,"input")
    put(ws,r,2,f'=IF($A{r}="","",COUNTIFS(\'Claims\'!$Q$5:$Q$34,$A{r},\'Claims\'!$I$5:$I$34,"مرفوضة")+COUNTIFS(\'Claims\'!$Q$5:$Q$34,$A{r},\'Claims\'!$I$5:$I$34,"مستأنفة"))',"formula",NUM)
    put(ws,r,3,f'=IF($A{r}="","",SUMIFS(\'Claims\'!$F$5:$F$34,\'Claims\'!$Q$5:$Q$34,$A{r},\'Claims\'!$I$5:$I$34,"مرفوضة")+SUMIFS(\'Claims\'!$F$5:$F$34,\'Claims\'!$Q$5:$Q$34,$A{r},\'Claims\'!$I$5:$I$34,"مستأنفة"))',"formula",MONEY)
    put(ws,r,4,f'=IF($A{r}="","",COUNTIFS(\'Claims\'!$Q$5:$Q$34,$A{r},\'Claims\'!$S$5:$S$34,"<"&{ASOF}))',"formula",NUM)
    put(ws,r,5,f'=IF($A{r}="","",MINIFS(\'Claims\'!$S$5:$S$34,\'Claims\'!$Q$5:$Q$34,$A{r}))',"formula",DATEF)
totals_row(ws,25,"Total",{2:"=SUM(B5:B24)",3:"=SUM(C5:C24)"})

# 5) تحصيلات
ws = wb.create_sheet("Collections")
setup(ws, "Collections - Daily Cash, Card and Insurance (SAMPLE)", "النقدي والبطاقة والتأمين لكل يوم وفرع. ومبلغ التأمين المحصل هنا يجب أن يساوي المبلغ المحصل في المطالبات، كما يظهر في فحوصات المطابقة.",
      [9,20,13,15,15,15,16,14,15,15,15,16])
header_row(ws, 4, ["Code","Branch","Date","Cash recorded","Card recorded","Insurance recorded","Total","Insurance share %",
                   "Cash counted","Card counted","Insurance counted","Reconciliation difference (recorded - counted)"])
COUNTED = {"D5": (21250, 15700, 13100)}
for i in range(30):
    r = 5 + i
    if i < len(COLLECTIONS):
        code, br, dd, cash, card, ins = COLLECTIONS[i]
        vals = [code, br, d(dd), cash, card, ins]
    else: vals = [None]*6
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, "input", DATEF if col == 3 else MONEY if col >= 4 else None)
    put(ws, r, 7, f'=IF($A{r}="","",D{r}+E{r}+F{r})', "formula", MONEY)
    put(ws, r, 8, f'=IF(OR($A{r}="",G{r}=0),"",F{r}/G{r}*100)', "formula", PCT)
    counted = COUNTED.get(vals[0], (None, None, None)) if vals[0] else (None, None, None)
    for col, v in enumerate(counted, 9):
        put(ws, r, col, v, "input", MONEY)
    put(ws, r, 12, f'=IF(OR($A{r}="",COUNT(I{r}:K{r})=0),"",(D{r}-IF(I{r}="",D{r},I{r}))+(E{r}-IF(J{r}="",E{r},J{r}))+(F{r}-IF(K{r}="",F{r},K{r})))', "formula", MONEY)
totals_row(ws, 35, "Total", {4:"=SUM(D5:D34)",5:"=SUM(E5:E34)",6:"=SUM(F5:F34)",7:"=SUM(G5:G34)",12:"=SUM(L5:L34)"})

# 6) مستحقات مقدمي الخدمة ومصروفات
ws = wb.create_sheet("Providers-Expenses")
setup(ws, "Providers and Expenses (SAMPLE)",
      "أرقام قابلة للتعديل: نسبة من صافي إيراد خدمات مقدم الخدمة في فرعه، مضافا إليها مبلغ ثابت ومخصوما منها الخصومات. والمصروفات في الأسفل تدخل في قائمة أرباح الفروع.",
      [9,20,28,12,14,13,16,14,14,16,14,16])
header_row(ws, 4, ["Code","Branch","Provider","Share %","Fixed amount","Deductions",
                   "Net service revenue","Share amount","Owed before deductions","Net owed","Paid","Balance remaining"])
PROVIDER_PAID = {"PR1":20000,"PR2":15000,"PR3":10000,"PR4":12000,"PR5":8000,"PR6":6000,
                 "PR7":9000,"PR8":7000,"PR9":5000,"PR10":8000,"PR11":7000,"PR12":6000}
for i in range(20):
    r = 5 + i; vals = list(PROVIDERS[i]) if i < len(PROVIDERS) else [None]*6
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, "input", NUM if col == 4 else MONEY if col in (5,6) else None)
    put(ws, r, 7, f'=IF($A{r}="","",SUMIFS(\'Services\'!$L$5:$L$38,\'Services\'!$E$5:$E$38,$C{r},\'Services\'!$B$5:$B$38,$B{r}))', "formula", MONEY)
    put(ws, r, 8, f'=IF($A{r}="","",G{r}*D{r}/100)', "formula", MONEY)
    put(ws, r, 9, f'=IF($A{r}="","",H{r}+E{r})', "formula", MONEY)
    put(ws, r, 10, f'=IF($A{r}="","",I{r}-F{r})', "formula", MONEY)
    put(ws, r, 11, PROVIDER_PAID.get(vals[0]) if vals[0] else None, "input", MONEY)
    put(ws, r, 12, f'=IF($A{r}="","",J{r}-IF(K{r}="",0,K{r}))', "formula", MONEY)
totals_row(ws, 25, "Providers total", {6:"=SUM(F5:F24)",7:"=SUM(G5:G24)",9:"=SUM(I5:I24)",10:"=SUM(J5:J24)",11:"=SUM(K5:K24)",12:"=SUM(L5:L24)"})
ws.merge_cells("A27:D27")
c = ws.cell(row=27, column=1, value="Operating Expenses by Branch (SAMPLE)")
c.font = TITLE_FONT; c.alignment = RIGHT
header_row(ws, 28, ["Code","Branch","Expense item","Amount"])
for i in range(24):
    r = 29 + i; vals = list(EXPENSES[i]) if i < len(EXPENSES) else [None]*4
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, "input", MONEY if col == 4 else None)
totals_row(ws, 53, "Operating expenses total", {4:"=SUM(D29:D52)"})


# 6b) Supplier-Returns
ws = wb.create_sheet("Supplier-Returns")
setup(ws, "Supplier Returns - Near-Expiry Credit Tracking (SAMPLE)",
      "Claimed value = qty x unit cost. A return is complete only when the credit note arrives: pending credit = expected - received. This sheet does not change stock quantities automatically.",
      [12,20,22,24,15,13,13,10,12,14,15,15,15,18,16,13])
header_row(ws, 4, ["Return no.","Branch","Supplier","Item","Batch","Expiry date","Return date","Qty",
                   "Unit cost","Claimed value","Expected credit","Credit received","Pending credit","Status","Credit note ref","Follow-up date"])
for i in range(20):
    r = 5 + i
    if i < len(SUPPLIER_RETURNS):
        code, br, sup, item, batch, exp, rd, qty, cost, expected, received, status, cnref, fu = SUPPLIER_RETURNS[i]
        vals = [code, br, sup, item, batch, d(exp), d(rd), qty, cost]
    else:
        vals = [None]*9; expected = received = status = cnref = fu = None
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, "input", DATEF if col in (6,7) else MONEY if col == 9 else NUM if col == 8 else None)
    put(ws, r, 10, f'=IF($A{r}="","",H{r}*I{r})', "formula", MONEY)
    put(ws, r, 11, expected, "input", MONEY)
    put(ws, r, 12, received, "input", MONEY)
    put(ws, r, 13, f'=IF($A{r}="","",K{r}-L{r})', "formula", MONEY)
    put(ws, r, 14, status, "input")
    put(ws, r, 15, cnref, "input")
    put(ws, r, 16, d(fu) if fu is not None else None, "input", DATEF)
totals_row(ws, 25, "Total", {c: f"=SUM({get_column_letter(c)}5:{get_column_letter(c)}24)"
                             for c in (8,10,11,12,13)})
dv = DataValidation(type="list", formula1='"بانتظار قبول المورد,قيد الإرسال,قبول جزئي,رفض المورد,إشعار دائن مستلم"', allow_blank=True)
ws.add_data_validation(dv); dv.add("N5:N24")

# 7) أرباح وفحوصات
ws = wb.create_sheet("Branch-PnL-Checks")
setup(ws, "Branch Profit and Zero Checks (SAMPLE)",
      "مبيعات الصيدلية ونسبة تكلفتها رقمان في الخلايا الصفراء لكل فرع. وكل فحص مطابقة في الأسفل يجب أن يكون فرقه 0.00.",
      [22,15,15,16,12,15,16,15,15,16,16,11])
header_row(ws, 4, ["Branch","Net service revenue","Direct service cost","Pharmacy sales","Pharmacy cost %","Pharmacy cost",
                   "Pharmacy gross profit","Provider payouts","Operating expenses","Revenue","Operating profit","Margin %"])
for i, (name, sales, cogs) in enumerate(BRANCHES):
    r = 5 + i
    put(ws, r, 1, name, "input")
    put(ws, r, 2, f'=SUMIFS(\'Services\'!$L$5:$L$38,\'Services\'!$B$5:$B$38,$A{r})', "formula", MONEY)
    put(ws, r, 3, f'=SUMIFS(\'Services\'!$M$5:$M$38,\'Services\'!$B$5:$B$38,$A{r})', "formula", MONEY)
    put(ws, r, 4, sales, "input", MONEY)
    put(ws, r, 5, cogs, "input", NUM)
    put(ws, r, 6, f'=D{r}*E{r}/100', "formula", MONEY)
    put(ws, r, 7, f'=D{r}-F{r}', "formula", MONEY)
    put(ws, r, 8, f'=SUMIFS(\'Providers-Expenses\'!$J$5:$J$24,\'Providers-Expenses\'!$B$5:$B$24,$A{r})', "formula", MONEY)
    put(ws, r, 9, f'=SUMIFS(\'Providers-Expenses\'!$D$29:$D$52,\'Providers-Expenses\'!$B$29:$B$52,$A{r})', "formula", MONEY)
    put(ws, r, 10, f'=B{r}+D{r}', "formula", MONEY)
    put(ws, r, 11, f'=B{r}-C{r}+G{r}-H{r}-I{r}', "formula", MONEY)
    put(ws, r, 12, f'=IF(J{r}=0,"",K{r}/J{r}*100)', "formula", PCT)
totals_row(ws, 8, "Combined", {c: f"=SUM({get_column_letter(c)}5:{get_column_letter(c)}7)"
                             for c in (2,3,4,6,7,8,9,10,11)})
ws.merge_cells("A10:C10")
c = ws.cell(row=10, column=1, value="Zero Checks - every difference must be 0.00")
c.font = TITLE_FONT; c.alignment = RIGHT
header_row(ws, 11, ["Check", "Difference", "Status"])
CHECKS = [
 ("إجمالي الخدمات − الخصم − الصافي", "='Services'!J39-'Services'!K39-'Services'!L39"),
 ("مجموع فئات الأعمار − مستحقات التأمين",
  '=SUMIFS(\'Claims\'!J5:J34,\'Claims\'!M5:M34,"غير مستحق")'
  '+SUMIFS(\'Claims\'!J5:J34,\'Claims\'!M5:M34,"1–30")'
  '+SUMIFS(\'Claims\'!J5:J34,\'Claims\'!M5:M34,"31–60")'
  '+SUMIFS(\'Claims\'!J5:J34,\'Claims\'!M5:M34,"61–90")'
  '+SUMIFS(\'Claims\'!J5:J34,\'Claims\'!M5:M34,"أكثر من 90")-\'Claims\'!J35'),
 ("تحصيل التأمين اليومي − المحصل في المطالبات", "='Collections'!F35-'Claims'!H35"),
 ("النقدي + البطاقة + التأمين − إجمالي التحصيل", "='Collections'!D35+'Collections'!E35+'Collections'!F35-'Collections'!G35"),
 ("قيمة مخزون الفروع − إجمالي المخزون",
  "=SUMIFS('Inventory'!K5:K34,'Inventory'!B5:B34,A5)"
  "+SUMIFS('Inventory'!K5:K34,'Inventory'!B5:B34,A6)"
  "+SUMIFS('Inventory'!K5:K34,'Inventory'!B5:B34,A7)-'Inventory'!K35"),
 ("مستحقات مقدمي الخدمة قبل الخصم − الخصومات − الصافي",
  "='Providers-Expenses'!I25-'Providers-Expenses'!F25-'Providers-Expenses'!J25"),
 ("معادلة أرباح الفروع: صافي الخدمات − تكلفتها + مجمل ربح الصيدلية − مستحقات مقدمي الخدمة − المصروفات − ربح التشغيل",
  "=B8-C8+G8-H8-I8-K8"),
 ("مجموع أرباح الفروع − الربح المجمع", "=SUM(K5:K7)-K8"),
 ("المدفوع لمقدمي الخدمة + رصيدهم المتبقي − الصافي المستحق",
  "='Providers-Expenses'!K25+'Providers-Expenses'!L25-'Providers-Expenses'!J25"),
 ("خطة الصرف بالأقرب انتهاء: قيمة الكمية التي قد تنتهي + قيمة المتوقع بيعه − قيمة المخزون", "=SUMPRODUCT('Inventory'!Z5:Z34,'Inventory'!F5:F34)+SUMPRODUCT('Inventory'!Y5:Y34,'Inventory'!F5:F34)-'Inventory'!K35"),
 ("فروق طرق التحصيل − مجموع فروق المطابقة",
  "=SUMPRODUCT(('Collections'!I5:I34<>\"\")*(N('Collections'!D5:D34)-N('Collections'!I5:I34)))"
  "+SUMPRODUCT(('Collections'!J5:J34<>\"\")*(N('Collections'!E5:E34)-N('Collections'!J5:J34)))"
  "+SUMPRODUCT(('Collections'!K5:K34<>\"\")*(N('Collections'!F5:F34)-N('Collections'!K5:K34)))"
  "-'Collections'!L35"),
 ("Remittances: billed - contractual - paid - patient share - denied - pending - unallocated",
  "=Remittances!F25-Remittances!H25-Remittances!I25-Remittances!J25-Remittances!K25-Remittances!L25-Remittances!M25"),
 ("Remittances: allowed - paid - patient share - denied - pending - unallocated",
  "=Remittances!G25-Remittances!I25-Remittances!J25-Remittances!K25-Remittances!L25-Remittances!M25"),
 ("Payer aging total - insurance outstanding", "='Payer-Aging'!H15-Claims!J35"),
 ("Supplier returns: credit received + pending credit - expected credit",
  "='Supplier-Returns'!L25+'Supplier-Returns'!M25-'Supplier-Returns'!K25"),
]
for i, (name, formula) in enumerate(CHECKS):
    r = 12 + i
    put(ws, r, 1, name, "plain"); ws.cell(row=r, column=1).alignment = RIGHT
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=1)
    put(ws, r, 2, formula, "formula", MONEY)
    put(ws, r, 3, f'=IF(ABS(B{r})<0.005,"مطابق ✓","يوجد فرق، راجع الأرقام المدخلة")', "formula")
ws.column_dimensions["A"].width = 52

# 13) Guide (last sheet)
ws = wb.create_sheet("Guide")
setup(ws, "Guide - MedLedger v4 (SAMPLE)",
      "أداة مالية تعليمية: إيرادات الخدمات، ومطالبات التأمين، ومخزون الصيدلية، والتحصيلات اليومية، ومستحقات مقدمي الخدمة، وأرباح الفروع.",
      [34, 22, 90], freeze=None, landscape=False)
rows = [
 ("As-of date (set it on Home)", "See Home!B5", "تحسب حتى تاريخ Home أعمار المطالبات وأيام صلاحية المخزون في كل الأوراق. غيره في ورقة Home وستتغير الفئات."),
 ("الغرض", "—", "متابعة مالية فقط لعيادات وصيدليات صغيرة متعددة الفروع: إيراد الخدمات، مستحقات شركات التأمين، قيمة المخزون وصلاحيته، التحصيل اليومي، مستحقات مقدمي الخدمة، وربح كل فرع."),
 ("حدود الأداة", "—", "بيانات مالية فقط: لا سجلات طبية، ولا تشخيص، ولا بيانات مرضى. كل الأسماء والأرقام خيالية وموسومة SAMPLE وليست بيانات أي جهة حقيقية."),
 ("الأصفر والأزرق", "—", "الأصفر للإدخال الذي تعدله بنفسك، والأزرق للمعادلات الحية. والصفوف الاحتياطية الفارغة معادلاتها جاهزة، فاكتب في الخلايا الصفراء فقط."),
 ("حساب إيرادات الخدمات", "—", "الصافي = العدد × السعر × (1 − نسبة الخصم). والهامش = الصافي − العدد × تكلفة الوحدة المباشرة."),
 ("حساب مطالبات التأمين", "—", "دورة المطالبة: مقدمة، ثم قيد المراجعة، ثم معتمدة، ثم محصلة جزئيا أو محصلة، أو مرفوضة مع سبب رفض مكتوب ثم مستأنفة عند الاعتراض. والمتبقي = المبلغ المعتمد − المبلغ المحصل، بحد أدنى صفر، والمبلغ المحصل لا يتجاوز المبلغ المعتمد. وفئة عمر المستحق تحسب من أيام التأخير عن تاريخ الاستحقاق: غير مستحق، ومن 1 إلى 30، ومن 31 إلى 60، ومن 61 إلى 90، وأكثر من 90 يوما."),
 ("حساب المخزون وخطة الصرف بالأقرب انتهاء (FEFO)", "—", "تسجل كل تشغيلة على حدة بالمورد ومكان التخزين وتاريخ الاستلام وأيام إيقاف البيع قبل الانتهاء وآخر موعد للإرجاع إلى المورد. وخطة الصرف بالأقرب انتهاء في ورقتها ترتب تشغيلات الصنف نفسه بالأقرب انتهاء أولا، وتحسب المتوقع بيعه قبل الانتهاء والكمية التي قد تنتهي قبل بيعها والإجراء المقترح الذي يحتاج إلى اعتمادك."),
 ("المسؤول عن المتابعة", "—", "كل مطالبة مرفوضة أو مستأنفة لها مسؤول متابعة مكتوب بالاسم، وتصنيف لسبب الرفض، وموعد نهائي للتصحيح أو الاستئناف، وخطوة تالية، وملخص المسؤولين عن متابعة الرفض في ورقة Rejection-Owners."),
 ("حساب التحصيل اليومي", "—", "إجمالي اليوم = النقدي + البطاقة + مبلغ التأمين المسجل، والمبلغ المعدود فعليا اختياري ويظهر فرق المطابقة (المسجل ناقص المعدود) في قائمة فروق مطابقة التحصيل. ومبلغ التأمين المحصل يوميا يجب أن يساوي المبلغ المحصل في المطالبات. وفي تطبيق الويب يمكن قفل شهر التحصيلات بعد اعتماده."),
 ("حساب مستحقات مقدمي الخدمة", "—", "الصافي المستحق = نسبة قابلة للتعديل من صافي إيراد خدمات مقدم الخدمة في فرعه + مبلغ ثابت − الخصومات، والرصيد المتبقي = الصافي المستحق − المدفوع فعليا، والمدفوع لا يتجاوز الصافي المستحق."),
 ("حساب أرباح الفروع", "—", "ربح التشغيل = صافي إيراد الخدمات − تكلفتها المباشرة + مجمل ربح الصيدلية − مستحقات مقدمي الخدمة − المصروفات التشغيلية. ومبيعات الصيدلية ونسبة تكلفتها رقمان يمكنك تعديلهما لكل فرع."),
 ("بداية فترة جديدة", "—", "انسخ الملف، وحدث تاريخ حساب الأعمار والصلاحية، وامسح الخلايا الصفراء فقط في صفوف البيانات، ثم أدخل بيانات الفترة الجديدة. ولا تمسح الخلايا الزرقاء لأن فيها المعادلات."),
 ("فحوصات المطابقة", "—", "في ورقة Branch-PnL-Checks عدد 15 فحص مطابقة يجب أن يكون فرقها 0.00 دائما."),
 ("تسويات شركات التأمين", "—", "كل سطر تسوية: المقدم ناقص المعترف به يساوي التسوية التعاقدية التي لا تحمل على المريض، والمعترف به يوزع على المدفوع وحصة المريض المالية والمرفوض والمعلق وغير الموزع. حصة المريض تسجل كمبلغ فقط دون أي بيانات شخصية."),
 ("أعمار المستحقات حسب الشركة", "—", "ورقة Payer-Aging تجمع المتبقي لكل شركة تأمين في فئات العمر، ومجموعها يجب أن يساوي إجمالي مستحقات التأمين المتبقية."),
 ("مرتجعات الموردين", "—", "قيمة المطالبة هي الكمية في تكلفة الوحدة، والائتمان المعلق هو المتوقع ناقص المستلم، والمرتجع لا يكتمل إلا بوصول الإشعار الدائن وتسجيل مرجعه. لا يغير هذا القسم كمية المخزون تلقائيا."),
 ("الإصدار v4", "30/12/2026", "يبدأ تطبيق الويب فارغا لبياناتك الفعلية، والبيانات التجريبية (SAMPLE) اختيارية ومعلنة، مع استيراد Excel وCSV بمعاينة وأخطاء مرقمة برقم الصف، وتصدير Excel محلي، ونسخة احتياطية (JSON)، وقفل شهر التحصيلات. وهذا المصنف فيه بيانات تجريبية (SAMPLE) للتعلم والتجربة."),
]
header_row(ws, 4, ["Topic", "Value", "Explanation"])
for i, (a, b, c) in enumerate(rows):
    r = 5 + i
    put(ws, r, 1, a, "plain"); ws.cell(row=r, column=1).alignment = RIGHT
    put(ws, r, 2, b, "plain")
    put(ws, r, 3, c, "plain"); ws.cell(row=r, column=3).alignment = RIGHT
    ws.row_dimensions[r].height = 42


for s in wb.worksheets:
    s.sheet_properties.tabColor = GOLD
wb.properties.creator = "Ahmed Ezzat Ahmed"
wb.properties.title = "MedLedger v4 SAMPLE - Clinic & Pharmacy Finance"
wb.properties.description = "SAMPLE fictional clinic and pharmacy finance workbook. Finance only; no medical records."
out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("clinic-pharmacy-finance.xlsx")
wb.save(out)
print(f"Wrote {out} ({len(wb.sheetnames)} sheets: {', '.join(wb.sheetnames)})")
