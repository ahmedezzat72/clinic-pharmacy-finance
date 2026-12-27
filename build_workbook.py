#!/usr/bin/env python3
"""Build clinic-pharmacy-finance.xlsx — MedLedger v3 clinic & pharmacy finance workbook (SAMPLE seed).
Yellow = input, blue = formula. Arabic RTL, 9 sheets, no macros, no external links.
Usage: python3 build_workbook.py [output.xlsx]
"""
import sys
from datetime import date, timedelta
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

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
MONEY, NUM, PCT, DATEF = '#,##0.00', '#,##0.##', '0.00"%"', 'yyyy-mm-dd'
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
    ws.oddHeader.center.text = "MedLedger SAMPLE — بيانات خيالية"
    ws.oddFooter.center.text = "صفحة &P من &N"
    ws.print_title_rows = "1:4"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(widths))
    c = ws.cell(row=1, column=1, value=title); c.font = TITLE_FONT; c.alignment = RIGHT
    ws.row_dimensions[1].height = 28
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(widths))
    c = ws.cell(row=2, column=1, value=note); c.font = Font(name="Calibri", size=10, italic=True, color="64736C")
    c.alignment = RIGHT
    ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=len(widths))
    c = ws.cell(row=3, column=1, value="الأصفر = إدخال قابل للتعديل · الأزرق = معادلة حية لا تُكتب فوقها · SAMPLE: كل البيانات خيالية")
    c.font = Font(name="Calibri", size=10, bold=True, color="9A6A00"); c.alignment = RIGHT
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

# 1) شرح
ws = wb.active; ws.title = "شرح"
setup(ws, "MedLedger — دفتر مالية العيادات والصيدليات (SAMPLE)",
      "نظام مالي تعليمي: خدمات، مطالبات تأمين، مخزون صيدلية، تحصيلات، مستحقات مقدمين، أرباح فروع.",
      [34, 22, 90], freeze=None, landscape=False)
rows = [
 ("تاريخ «كما في» (إدخال)", AS_OF, "تُحسب عليه أعمار المطالبات وأيام صلاحية المخزون في كل الشيتات. غيّره وستتحرك الفئات."),
 ("الغرض", "—", "متابعة مالية فقط لعيادات وصيدليات صغيرة متعددة الفروع: إيراد الخدمات، مستحقات شركات التأمين، قيمة المخزون وصلاحيته، التحصيل اليومي، مستحقات مقدمي الخدمة، وربح كل فرع."),
 ("حدود النظام", "—", "مالية فقط: لا سجلات طبية ولا تشخيص ولا بيانات مرضى. كل الأسماء والأرقام خيالية وموسومة SAMPLE وليست بيانات أي جهة حقيقية."),
 ("الأصفر / الأزرق", "—", "الأصفر إدخال تعدّله بنفسك، والأزرق معادلة حية. الصفوف الاحتياطية الفارغة معادلاتها جاهزة: اكتب في الأصفر فقط."),
 ("منطق الخدمات", "—", "الصافي = العدد × السعر × (1 − الخصم٪). الهامش = الصافي − العدد × تكلفة الوحدة المباشرة."),
 ("منطق المطالبات", "—", "دورة المطالبة: مقدمة، قيد المراجعة، معتمدة، محصلة جزئيًا، محصلة، مرفوضة بسبب رفض مكتوب، مستأنفة. المتبقي = المعتمد − المحصل (بحد أدنى صفر)، والمحصل لا يتجاوز المعتمد. فئة العمر من أيام التأخير: غير مستحق، 1–30، 31–60، 61–90، أكثر من 90."),
 ("منطق المخزون وFEFO", "—", "كل تشغيلة بالمورد والمكان والاستلام وايام ايقاف البيع وحد ارجاع المورد. خطة FEFO في شيتها ترتب نفس الصنف بالاقرب انتهاء وتحسب متوقعا ومعرضا للخطر واجراء مقترحا يحتاج اعتمادك."),
 ("مالك الرفض", "—", "كل مطالبة مرفوضة او مستأنفة لها مالك بالاسم وتصنيف سبب وموعد نهائي وخطوة تالية، وملخص المالكين في شيت مالكو-الرفض."),
 ("منطق التحصيل", "—", "إجمالي اليوم = نقدي + بطاقة + تأمين مسجل، والمعدود فعليا اختياري ويظهر فرق المطابقة (مسجل − معدود) كاستثناء. تحصيل التأمين اليومي يجب أن يطابق محصل المطالبات. في تطبيق الويب يمكن قفل شهر التحصيلات بعد اعتماده."),
 ("منطق المقدمين", "—", "المستحق الصافي = نسبة قابلة للتعديل من صافي إيراد خدمات المقدم في فرعه + مبلغ ثابت − خصومات، والرصيد المتبقي = الصافي − المدفوع فعليا (لا يتجاوز الصافي)."),
 ("منطق أرباح الفروع", "—", "ربح التشغيل = صافي الخدمات − تكلفتها المباشرة + مجمل ربح الصيدلية − مستحقات المقدمين − المصروفات. مبيعات الصيدلية ونسبة تكلفتها افتراضان قابلان للتعديل لكل فرع."),
 ("بداية فترة جديدة", "—", "انسخ الملف، حدّث تاريخ «كما في»، امسح الخلايا الصفراء فقط في صفوف البيانات وأدخل فترة جديدة. لا تمسح الأزرق."),
 ("الفحوصات", "—", "شيت أرباح-فروع-فحوصات فيه 11 فحصا فرقها يجب أن يكون 0.00 دائمًا."),
 ("الإصدار v3", "2026-12-27", "تطبيق الويب يبدأ فارغا لبياناتك الفعلية وبيانات SAMPLE اختيارية معلنة، مع استيراد Excel/CSV بمعاينة وأخطاء مرقمة، وتصدير Excel محلي، ونسخ JSON، وقفل شهر تحصيلات. هذا المصنف بذرة SAMPLE للتعلم والتجربة."),
]
header_row(ws, 4, ["البند", "القيمة", "الشرح"])
for i, (a, b, c) in enumerate(rows):
    r = 5 + i
    put(ws, r, 1, a, "plain"); ws.cell(row=r, column=1).alignment = RIGHT
    put(ws, r, 2, b, "input" if i == 0 else "plain", DATEF if i == 0 else None)
    put(ws, r, 3, c, "plain"); ws.cell(row=r, column=3).alignment = RIGHT
    ws.row_dimensions[r].height = 42
ASOF = "'شرح'!$B$5"

# 2) خدمات
ws = wb.create_sheet("خدمات-إيرادات")
setup(ws, "إيرادات الخدمات — SAMPLE", "خدمات مجمعة بالعدد والسعر والخصم والتكلفة المباشرة، دون أي بيانات عن متلقي الخدمة.",
      [9,20,24,12,26,10,12,10,13,14,13,14,14,14,11])
header_row(ws, 4, ["الكود","الفرع","الخدمة","الفئة","مقدم الخدمة","العدد","السعر","الخصم٪","تكلفة الوحدة",
                   "الإجمالي","قيمة الخصم","الصافي","التكلفة المباشرة","الهامش","الهامش٪"])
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
totals_row(ws, 39, "الإجمالي", {10:"=SUM(J5:J38)",11:"=SUM(K5:K38)",12:"=SUM(L5:L38)",
                                13:"=SUM(M5:M38)",14:"=SUM(N5:N38)"})

# 3) مطالبات
ws = wb.create_sheet("مطالبات-تأمين")
setup(ws, "مطالبات التأمين والمستحقات — SAMPLE", "المقدم والمعتمد والمحصل والمتبقي وفئة العمر مقابل تاريخ «كما في» في شيت شرح.",
      [9,20,22,13,13,14,14,14,15,14,14,11,13,12,30,13,22,18,14,30])
header_row(ws, 4, ["رقم المطالبة","الفرع","شركة التأمين","تاريخ المطالبة","الاستحقاق","المقدم","المعتمد","المحصل",
                   "الحالة","المتبقي","غير المعتمد","أيام التأخير","فئة العمر","نسبة التحصيل","سبب الرفض","تاريخ المتابعة","مالك متابعة الرفض","تصنيف السبب","الموعد النهائي","الخطوة التالية"])
CLAIM_EXTRA = {"C2": ("", d(-2), None, None, None, None), "C11": ("نقص مستند مالي مرفق SAMPLE", d(3), "مسؤول مطالبات أ SAMPLE", "مستندات ناقصة", d(12), "استكمال المستند المالي واعادة الارسال")}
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
totals_row(ws, 35, "الإجمالي", {6:"=SUM(F5:F34)",7:"=SUM(G5:G34)",8:"=SUM(H5:H34)",
                                10:"=SUM(J5:J34)",11:"=SUM(K5:K34)"})
dv = DataValidation(type="list", formula1='"مقدمة,قيد المراجعة,معتمدة,محصلة جزئيًا,محصلة,مرفوضة,مستأنفة"', allow_blank=True)
ws.add_data_validation(dv); dv.add("I5:I34")

# 4) مخزون
ws = wb.create_sheet("مخزون-صيدلية")
setup(ws, "مخزون الصيدلية والصلاحية — SAMPLE", "قيمة المخزون بالتكلفة، أيام التغطية، حالة الصلاحية، وكمية إعادة طلب مقترحة.",
      [9,20,24,12,10,12,12,13,11,12,14,14,14,12,15,11,13,13,16,20,14,13,12,12,13,13,14])
header_row(ws, 4, ["الكود","الفرع","الصنف","الفئة","الكمية","تكلفة الوحدة","سعر البيع","الانتهاء",
                   "حد إعادة الطلب","صرف يومي","قيمة المخزون","قيمة البيع","هامش محتمل","أيام للانتهاء",
                   "حالة الصلاحية","تغطية (يوم)","إعادة طلب؟","كمية مقترحة","التشغيلة","المورد","مكان التخزين","تاريخ الاستلام","ايام ايقاف البيع","حد ارجاع المورد","متوقع FEFO","معرض للخطر","قيمة المعرض"])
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
    put(ws, r, 15, f'=IF($A{r}="","",IF(N{r}<0,"منتهية",IF(N{r}<=30,"تنتهي ≤30 يومًا",IF(N{r}<=60,"تنتهي ≤60 يومًا",IF(N{r}<=90,"تنتهي ≤90 يومًا","سليمة")))))', "formula")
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
totals_row(ws, 35, "الإجمالي", {11:"=SUM(K5:K34)",12:"=SUM(L5:L34)",13:"=SUM(M5:M34)",27:"=SUM(AA5:AA34)"})

# 4b) FEFO + owners
ws = wb.create_sheet("خطة-FEFO")
setup(ws, "خطة FEFO والكمية المعرضة للخطر — SAMPLE", "مرجع من شيت المخزون: الاقرب انتهاء اولا، والمتوقع بعد ايام ايقاف البيع. تطبيق الويب يخصم ايضا ايام التشغيلات الاقدم لنفس الصنف.",
      [9,24,20,10,13,12,13,13,14,34])
header_row(ws, 4, ["الكود","الصنف","الفرع","الكمية","الانتهاء","ايام للانتهاء","متوقع بيعه","معرض للخطر","قيمة المعرض","اجراء مقترح"])
for i in range(30):
    r=5+i; src=5+i
    put(ws,r,1,f'=IF(\'مخزون-صيدلية\'!A{src}="","",\'مخزون-صيدلية\'!A{src})',"formula")
    put(ws,r,2,f'=IF($A{r}="","",\'مخزون-صيدلية\'!C{src})',"formula")
    put(ws,r,3,f'=IF($A{r}="","",\'مخزون-صيدلية\'!B{src})',"formula")
    put(ws,r,4,f'=IF($A{r}="","",\'مخزون-صيدلية\'!E{src})',"formula",NUM)
    put(ws,r,5,f'=IF($A{r}="","",\'مخزون-صيدلية\'!H{src})',"formula",DATEF)
    put(ws,r,6,f'=IF($A{r}="","",\'مخزون-صيدلية\'!N{src})',"formula",NUM)
    put(ws,r,7,f'=IF($A{r}="","",\'مخزون-صيدلية\'!Y{src})',"formula",NUM)
    put(ws,r,8,f'=IF($A{r}="","",\'مخزون-صيدلية\'!Z{src})',"formula",NUM)
    put(ws,r,9,f'=IF($A{r}="","",\'مخزون-صيدلية\'!AA{src})',"formula",MONEY)
    put(ws,r,10,f'=IF($A{r}="","",IF(F{r}<0,"عزل المنتهي واعتماد شطبه ماليا",IF(H{r}=0,"اصرف FEFO اولا",IF(F{r}>\'مخزون-صيدلية\'!X{src},"ارجع المعرض للمورد قبل حد الارجاع","انقل لفرع اسرع او خفض حسب السياسة"))))',"formula")
totals_row(ws,35,"الإجمالي",{9:"=SUM(I5:I34)"})
ws = wb.create_sheet("مالكو-الرفض")
setup(ws, "ملخص مالكي متابعة الرفض — SAMPLE", "عدد وقيمة المطالبات المرفوضة والمستأنفة لكل مالك من شيت المطالبات.",
      [28,12,16,14,16])
header_row(ws,4,["مالك المتابعة","مفتوح","قيمة مقدمة","فات موعدها","اقرب موعد نهائي"])
owners=["مسؤول مطالبات أ SAMPLE"]
for i in range(20):
    r=5+i; put(ws,r,1,owners[i] if i<len(owners) else None,"input")
    put(ws,r,2,f'=IF($A{r}="","",COUNTIFS(\'مطالبات-تأمين\'!$Q$5:$Q$34,$A{r},\'مطالبات-تأمين\'!$I$5:$I$34,"مرفوضة")+COUNTIFS(\'مطالبات-تأمين\'!$Q$5:$Q$34,$A{r},\'مطالبات-تأمين\'!$I$5:$I$34,"مستأنفة"))',"formula",NUM)
    put(ws,r,3,f'=IF($A{r}="","",SUMIFS(\'مطالبات-تأمين\'!$F$5:$F$34,\'مطالبات-تأمين\'!$Q$5:$Q$34,$A{r},\'مطالبات-تأمين\'!$I$5:$I$34,"مرفوضة")+SUMIFS(\'مطالبات-تأمين\'!$F$5:$F$34,\'مطالبات-تأمين\'!$Q$5:$Q$34,$A{r},\'مطالبات-تأمين\'!$I$5:$I$34,"مستأنفة"))',"formula",MONEY)
    put(ws,r,4,f'=IF($A{r}="","",COUNTIFS(\'مطالبات-تأمين\'!$Q$5:$Q$34,$A{r},\'مطالبات-تأمين\'!$S$5:$S$34,"<"&{ASOF}))',"formula",NUM)
    put(ws,r,5,f'=IF($A{r}="","",MINIFS(\'مطالبات-تأمين\'!$S$5:$S$34,\'مطالبات-تأمين\'!$Q$5:$Q$34,$A{r}))',"formula",DATEF)
totals_row(ws,25,"الإجمالي",{2:"=SUM(B5:B24)",3:"=SUM(C5:C24)"})

# 5) تحصيلات
ws = wb.create_sheet("تحصيلات-يومية")
setup(ws, "التحصيلات اليومية — SAMPLE", "نقدي + بطاقة + تأمين لكل يوم وفرع. عمود التأمين يطابق محصل المطالبات في الفحص الصفري.",
      [9,20,13,15,15,15,16,14,15,15,15,16])
header_row(ws, 4, ["الكود","الفرع","التاريخ","نقدي مسجل","بطاقة مسجلة","تأمين مسجل","الإجمالي","حصة التأمين٪",
                   "نقدي معدود","بطاقة معدودة","تأمين معدود","فرق المطابقة (مسجل − معدود)"])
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
totals_row(ws, 35, "الإجمالي", {4:"=SUM(D5:D34)",5:"=SUM(E5:E34)",6:"=SUM(F5:F34)",7:"=SUM(G5:G34)",12:"=SUM(L5:L34)"})

# 6) مقدمون ومصروفات
ws = wb.create_sheet("مستحقات-ومصروفات")
setup(ws, "مستحقات مقدمي الخدمة والمصروفات — SAMPLE",
      "افتراضات قابلة للتعديل: نسبة من صافي إيراد خدمات المقدم في فرعه + ثابت − خصومات. المصروفات بالأسفل تدخل أرباح الفروع.",
      [9,20,28,12,14,13,16,14,14,16,14,16])
header_row(ws, 4, ["الكود","الفرع","مقدم الخدمة","النسبة٪","ثابت","خصومات",
                   "إيراد خدماته الصافي","قيمة النسبة","قبل الخصم","الصافي المستحق","المدفوع","الرصيد المتبقي"])
PROVIDER_PAID = {"PR1":20000,"PR2":15000,"PR3":10000,"PR4":12000,"PR5":8000,"PR6":6000,
                 "PR7":9000,"PR8":7000,"PR9":5000,"PR10":8000,"PR11":7000,"PR12":6000}
for i in range(20):
    r = 5 + i; vals = list(PROVIDERS[i]) if i < len(PROVIDERS) else [None]*6
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, "input", NUM if col == 4 else MONEY if col in (5,6) else None)
    put(ws, r, 7, f'=IF($A{r}="","",SUMIFS(\'خدمات-إيرادات\'!$L$5:$L$38,\'خدمات-إيرادات\'!$E$5:$E$38,$C{r},\'خدمات-إيرادات\'!$B$5:$B$38,$B{r}))', "formula", MONEY)
    put(ws, r, 8, f'=IF($A{r}="","",G{r}*D{r}/100)', "formula", MONEY)
    put(ws, r, 9, f'=IF($A{r}="","",H{r}+E{r})', "formula", MONEY)
    put(ws, r, 10, f'=IF($A{r}="","",I{r}-F{r})', "formula", MONEY)
    put(ws, r, 11, PROVIDER_PAID.get(vals[0]) if vals[0] else None, "input", MONEY)
    put(ws, r, 12, f'=IF($A{r}="","",J{r}-IF(K{r}="",0,K{r}))', "formula", MONEY)
totals_row(ws, 25, "إجمالي المقدمين", {6:"=SUM(F5:F24)",7:"=SUM(G5:G24)",9:"=SUM(I5:I24)",10:"=SUM(J5:J24)",11:"=SUM(K5:K24)",12:"=SUM(L5:L24)"})
ws.merge_cells("A27:D27")
c = ws.cell(row=27, column=1, value="المصروفات التشغيلية لكل فرع — SAMPLE")
c.font = TITLE_FONT; c.alignment = RIGHT
header_row(ws, 28, ["الكود","الفرع","بند المصروف","المبلغ"])
for i in range(24):
    r = 29 + i; vals = list(EXPENSES[i]) if i < len(EXPENSES) else [None]*4
    for col, v in enumerate(vals, 1):
        put(ws, r, col, v, "input", MONEY if col == 4 else None)
totals_row(ws, 53, "إجمالي المصروفات", {4:"=SUM(D29:D52)"})

# 7) أرباح وفحوصات
ws = wb.create_sheet("أرباح-فروع-فحوصات")
setup(ws, "أرباح الفروع والفحوصات الصفرية — SAMPLE",
      "مبيعات الصيدلية ونسبة تكلفتها افتراضان أصفر لكل فرع. كل فحص بالأسفل يجب أن يكون 0.00.",
      [22,15,15,16,12,15,16,15,15,16,16,11])
header_row(ws, 4, ["الفرع","خدمات صافي","تكلفة خدمات","مبيعات صيدلية","تكلفة صيدلية٪","تكلفة صيدلية",
                   "مجمل ربح صيدلية","مقدمون","مصروفات","الإيراد","ربح التشغيل","الهامش٪"])
for i, (name, sales, cogs) in enumerate(BRANCHES):
    r = 5 + i
    put(ws, r, 1, name, "input")
    put(ws, r, 2, f'=SUMIFS(\'خدمات-إيرادات\'!$L$5:$L$38,\'خدمات-إيرادات\'!$B$5:$B$38,$A{r})', "formula", MONEY)
    put(ws, r, 3, f'=SUMIFS(\'خدمات-إيرادات\'!$M$5:$M$38,\'خدمات-إيرادات\'!$B$5:$B$38,$A{r})', "formula", MONEY)
    put(ws, r, 4, sales, "input", MONEY)
    put(ws, r, 5, cogs, "input", NUM)
    put(ws, r, 6, f'=D{r}*E{r}/100', "formula", MONEY)
    put(ws, r, 7, f'=D{r}-F{r}', "formula", MONEY)
    put(ws, r, 8, f'=SUMIFS(\'مستحقات-ومصروفات\'!$J$5:$J$24,\'مستحقات-ومصروفات\'!$B$5:$B$24,$A{r})', "formula", MONEY)
    put(ws, r, 9, f'=SUMIFS(\'مستحقات-ومصروفات\'!$D$29:$D$52,\'مستحقات-ومصروفات\'!$B$29:$B$52,$A{r})', "formula", MONEY)
    put(ws, r, 10, f'=B{r}+D{r}', "formula", MONEY)
    put(ws, r, 11, f'=B{r}-C{r}+G{r}-H{r}-I{r}', "formula", MONEY)
    put(ws, r, 12, f'=IF(J{r}=0,"",K{r}/J{r}*100)', "formula", PCT)
totals_row(ws, 8, "المجمع", {c: f"=SUM({get_column_letter(c)}5:{get_column_letter(c)}7)"
                             for c in (2,3,4,6,7,8,9,10,11)})
ws.merge_cells("A10:C10")
c = ws.cell(row=10, column=1, value="فحوصات الفرق الصفري — يجب أن تكون كلها 0.00")
c.font = TITLE_FONT; c.alignment = RIGHT
header_row(ws, 11, ["الفحص", "الفرق", "الحالة"])
CHECKS = [
 ("إجمالي الخدمات − الخصم − الصافي", "='خدمات-إيرادات'!J39-'خدمات-إيرادات'!K39-'خدمات-إيرادات'!L39"),
 ("مجموع فئات الأعمار − مستحقات التأمين",
  '=SUMIFS(\'مطالبات-تأمين\'!J5:J34,\'مطالبات-تأمين\'!M5:M34,"غير مستحق")'
  '+SUMIFS(\'مطالبات-تأمين\'!J5:J34,\'مطالبات-تأمين\'!M5:M34,"1–30")'
  '+SUMIFS(\'مطالبات-تأمين\'!J5:J34,\'مطالبات-تأمين\'!M5:M34,"31–60")'
  '+SUMIFS(\'مطالبات-تأمين\'!J5:J34,\'مطالبات-تأمين\'!M5:M34,"61–90")'
  '+SUMIFS(\'مطالبات-تأمين\'!J5:J34,\'مطالبات-تأمين\'!M5:M34,"أكثر من 90")-\'مطالبات-تأمين\'!J35'),
 ("تحصيل التأمين اليومي − محصل المطالبات", "='تحصيلات-يومية'!F35-'مطالبات-تأمين'!H35"),
 ("النقدي + البطاقة + التأمين − إجمالي التحصيل", "='تحصيلات-يومية'!D35+'تحصيلات-يومية'!E35+'تحصيلات-يومية'!F35-'تحصيلات-يومية'!G35"),
 ("قيمة مخزون الفروع − إجمالي المخزون",
  "=SUMIFS('مخزون-صيدلية'!K5:K34,'مخزون-صيدلية'!B5:B34,A5)"
  "+SUMIFS('مخزون-صيدلية'!K5:K34,'مخزون-صيدلية'!B5:B34,A6)"
  "+SUMIFS('مخزون-صيدلية'!K5:K34,'مخزون-صيدلية'!B5:B34,A7)-'مخزون-صيدلية'!K35"),
 ("مستحقات المقدمين قبل الخصم − الخصومات − الصافي",
  "='مستحقات-ومصروفات'!I25-'مستحقات-ومصروفات'!F25-'مستحقات-ومصروفات'!J25"),
 ("هوية أرباح الفروع (خدمات − تكلفة + مجمل صيدلية − مقدمون − مصروفات − ربح)",
  "=B8-C8+G8-H8-I8-K8"),
 ("مجموع أرباح الفروع − الربح المجمع", "=SUM(K5:K7)-K8"),
 ("مدفوع المقدمين + رصيدهم المتبقي − الصافي المستحق",
  "='مستحقات-ومصروفات'!K25+'مستحقات-ومصروفات'!L25-'مستحقات-ومصروفات'!J25"),
 ("FEFO معرض + متوقع − قيمة المخزون", "=SUMPRODUCT('مخزون-صيدلية'!Z5:Z34,'مخزون-صيدلية'!F5:F34)+SUMPRODUCT('مخزون-صيدلية'!Y5:Y34,'مخزون-صيدلية'!F5:F34)-'مخزون-صيدلية'!K35"),
 ("فروق قنوات التحصيل − مجموع الاستثناءات",
  "=SUMPRODUCT(('تحصيلات-يومية'!I5:I34<>\"\")*(N('تحصيلات-يومية'!D5:D34)-N('تحصيلات-يومية'!I5:I34)))"
  "+SUMPRODUCT(('تحصيلات-يومية'!J5:J34<>\"\")*(N('تحصيلات-يومية'!E5:E34)-N('تحصيلات-يومية'!J5:J34)))"
  "+SUMPRODUCT(('تحصيلات-يومية'!K5:K34<>\"\")*(N('تحصيلات-يومية'!F5:F34)-N('تحصيلات-يومية'!K5:K34)))"
  "-'تحصيلات-يومية'!L35"),
]
for i, (name, formula) in enumerate(CHECKS):
    r = 12 + i
    put(ws, r, 1, name, "plain"); ws.cell(row=r, column=1).alignment = RIGHT
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=1)
    put(ws, r, 2, formula, "formula", MONEY)
    put(ws, r, 3, f'=IF(ABS(B{r})<0.005,"مطابق ✓","يوجد فرق — راجع الإدخال")', "formula")
ws.column_dimensions["A"].width = 52

for s in wb.worksheets:
    s.sheet_properties.tabColor = GOLD
wb.properties.creator = "Ahmed Ezzat Ahmed"
wb.properties.title = "MedLedger v3 SAMPLE — Clinic & Pharmacy Finance"
wb.properties.description = "SAMPLE fictional clinic and pharmacy finance workbook. Finance only; no medical records."
out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("clinic-pharmacy-finance.xlsx")
wb.save(out)
print(f"Wrote {out} ({len(wb.sheetnames)} sheets: {', '.join(wb.sheetnames)})")
