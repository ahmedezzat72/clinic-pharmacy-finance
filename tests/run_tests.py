#!/usr/bin/env python3
"""Tests for MedLedger v4 remittance variance, payer aging, supplier returns (clinic-pharmacy-finance). Run: python3 tests/run_tests.py"""
import json, re, shutil, subprocess, sys, tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
passed, failed, skipped = [], [], []

def check(name, cond, detail=""):
    (passed if cond else failed).append(name)
    print(("PASS " if cond else "FAIL ") + name + (f" — {detail}" if detail and not cond else ""))

def approx(a, b, tol=0.01):
    try: return a is not None and abs(float(a) - b) <= tol
    except (TypeError, ValueError): return False

html = (ROOT / "index.html").read_text(encoding="utf-8")
readme = (ROOT / "README.md").read_text(encoding="utf-8")

for f in ["index.html", "README.md", "preview.svg", "sample-data.csv",
          "build_workbook.py", "clinic-pharmacy-finance.xlsx"]:
    check(f"file exists: {f}", (ROOT / f).is_file() and (ROOT / f).stat().st_size > 0)

# --- static HTML / responsive ---
for name, needle in [
    ("arabic RTL", 'lang="ar" dir="rtl"'), ("viewport-fit cover", "viewport-fit=cover"),
    ("safe-area insets", "env(safe-area-inset-"), ("touch targets 44px", "min-height:44px"),
    ("16px inputs small screens", "@media (max-width:820px)"),
    ("coarse pointer inputs", "@media (pointer:coarse)"),
    ("small phone breakpoint", "@media (max-width:420px)"),
    ("tiny phone breakpoint", "@media (max-width:340px)"),
    ("tables internal scroll", ".tablewrap{overflow-x:auto"),
    ("fluid grids", "minmax(min(215px,100%),1fr)"), ("fluid charts", ".fill{"),
    ("print landscape", "@page{size:A4 landscape"), ("localStorage", "localStorage"),
    ("SAMPLE opt-in", "تحميل بيانات SAMPLE التجريبية"), ("CSV export", "تصدير CSV"),
    ("Excel/CSV import", "استيراد Excel / CSV"), ("SAMPLE labelled", "البيانات التجريبية (SAMPLE) اختيارية ومعلنة"),
    ("empty start", "يبدأ فارغًا لبياناتك الفعلية"), ("wipe typed confirm", "مسح كل البيانات والبدء من جديد"),
    ("guide", "دليل الاستخدام — طريقة الاستخدام خطوة بخطوة"), ("version note", "الإصدار v4 — 30/12/2026"),
    ("remittances section", "تسويات شركات التأمين وفروق التسوية"),
    ("supplier returns section", "مرتجعات قرب الانتهاء إلى المورد والإشعار الدائن"),
    ("payer aging report", "أعمار مستحقات التأمين حسب شركة التأمين"),
    ("min font 13px", "small,.pill,.badge,.kpi .n{font-size:13px}"),
    ("month lock UI", "شهر التحصيلات المراد قفله بعد اعتماده"), ("follow-up list", "متابعة المطالبات"),
    ("expiry watchlist", "قائمة صلاحية المخزون"), ("provider statement", "كشف مستحقات مقدمي الخدمة"),
    ("collection exceptions", "فروق مطابقة التحصيل"), ("local xls export", "تصدير تقرير Excel (.xls)"),
    ("json backup", "حفظ نسخة احتياطية (JSON)"), ("import preview", "معاينة الاستيراد"),
    ("appealed status", "مستأنفة"), ("rejection reason", "سبب الرفض"),
    ("finance-only disclaimer", "لا سجلات طبية، ولا تشخيص، ولا بيانات مرضى"),
    ("author credited", "Ahmed Ezzat Ahmed"),
]:
    if name == "16px inputs small screens":
        check(name, needle in html and "font-size:16px" in html)
    else:
        check(name, needle in html)
check("no fixed page width overflow risk", "width:100vw" not in html and "min-width:1440" not in html)
check("README homepage placeholder", "https://ahmedezzat72.github.io/clinic-pharmacy-finance/" in readme)
check("README honest positioning", "ليس التطبيق منتجا طبيا" in readme)
check("no CDN / external scripts", "jsdelivr" not in html and "ExcelJS" not in html
      and "<script src" not in html and "http://" not in html)
check("wipe requires typing مسح", 'typed.trim()!=="مسح"' in html)
check("migration preserves saved data", "normalizeState(JSON.parse(localStorage.getItem(KEY)))" in html
      and "existing saved data migrated" in html)

# --- forbidden expertise claims (terms assembled to keep literals out of the repo) ---
forbidden = ["P" + "OS", "O" + "doo", "S" + "AP", "Quick" + "Books", "X" + "ero",
             "Power" + " BI", "Power" + "BI", "tax " + "specialist", "full " + "close",
             "programming " + "expert", "خبير " + "ضرائب", "إقفال " + "كامل"]
corpus = html + readme + (ROOT / "preview.svg").read_text(encoding="utf-8") + \
         (ROOT / "build_workbook.py").read_text(encoding="utf-8")
for term in forbidden:
    check(f"no forbidden claim: {term}", not re.search(r"\b"+re.escape(term)+r"\b", corpus, re.I))

# --- preview.svg ---
try:
    ET.fromstring((ROOT / "preview.svg").read_text(encoding="utf-8")); svg_ok = True
except ET.ParseError:
    svg_ok = False
check("preview.svg valid XML", svg_ok)
check("preview labelled illustration+SAMPLE",
      "SAMPLE" in (ROOT / "preview.svg").read_text(encoding="utf-8"))

# --- JS syntax + logic via node ---
node = shutil.which("node")
script = re.search(r"<script>(.*?)</script>", html, re.S).group(1)
calc = html.split("/*CALC_START*/")[1].split("/*CALC_END*/")[0]
if node:
    with tempfile.TemporaryDirectory() as td:
        p = Path(td) / "app.js"; p.write_text(script, encoding="utf-8")
        r = subprocess.run([node, "--check", str(p)], capture_output=True, text=True)
        check("JS syntax (node --check)", r.returncode == 0, r.stderr[:300])
        harness = calc + """
const st = seedState("2026-12-26"), t = totals(st, "", "2026-12-26");
const rt = parseCSV(toCSV(st)), trt = totals(rt, "", "2026-12-26");
const fs = require("fs");
const sample = parseCSV(fs.readFileSync(process.argv[2], "utf8"));
const ts = totals(sample, "", "2026-12-26");
const b1 = totals(st, st.branches[0].name, "2026-12-26");
console.log(JSON.stringify({t, checks: checks(st, "2026-12-26"), trt, ts, b1profit: b1.profit,
  counts: Object.fromEntries(Object.entries(st).map(([k,v]) => [k, v.length])),
  buckets: [-5,0,1,30,31,60,61,90,91].map(agingBucket),
  svc: serviceCalc({qty:10, price:200, discountPct:10, unitCost:50}),
  claim: claimCalc({amount:1000, approved:900, collected:400, dueDate:"2026-11-26"}, "2026-12-26"),
  inv: inventoryCalc({qty:20, unitCost:10, salePrice:15, expiry:"2027-01-10",
                      reorderLevel:25, avgDaily:2}, "2026-12-26"),
  expired: inventoryCalc({qty:5, unitCost:10, salePrice:15, expiry:"2026-12-01",
                          reorderLevel:3, avgDaily:1}, "2026-12-26").status,
  v2: (() => { const nst = normalizeState(seedState("2026-12-26"));
    const imp = importSheets([[["entity","code","branch","insurer","date","dueDate","amount","approved","collected","status"],
      ["claims","CLM-9","فرع أ","تأمين س","2026-12-01","2026-12-31","1000","900","950","محصلة جزئيًا"],
      ["claims","CLM-10","فرع أ","تأمين س","2026-12-01","2026-12-31","1000","900","400","محصلة جزئيًا"],
      ["claims","CLM-10","فرع أ","تأمين س","2026-12-01","2026-12-31","1000","900","400","محصلة جزئيًا"]]], []);
    const ar = importSheets([[["رقم المطالبة","الفرع","شركة التأمين","تاريخ المطالبة","تاريخ الاستحقاق","المبلغ المقدم","المعتمد","المحصل","الحالة"],
      ["CLM-20","فرع أ","تأمين س","01/12/2026","31/12/2026","1,000","900","400","محصلة جزئيًا"]]], []);
    const lockedImp = importSheets([[["entity","branch","date","cash","card","insurer"],
      ["collections","فرع أ","2026-11-05","100","50","25"]]], ["2026-11"]);
    const bk = validateBackup(makeBackup(nst));
    const badBk = validateBackup({app:"clinic-pharmacy-finance",
      branches:[{id:"B1",name:"x",pharmacySales:-5,cogsPct:50}],
      services:[],claims:[],inventory:[],collections:[],providers:[],expenses:[]});
    const xml = buildExcelXml(nst, "2026-12-26");
    return {emptyMode: emptyState().mode, emptyBranches: emptyState().branches.length,
      migratedMode: nst.mode, migratedCode: nst.claims[0].code,
      followUp: claimFollowUpList(nst,"2026-12-26","").length,
      watch: expiryWatchlist(nst,"2026-12-26","").map(x=>x.item.id+":"+x.calc.status),
      exceptions: collectionExceptions(nst,"").map(x=>x.totalDiff),
      impErrors: imp.errors, impClaims: imp.claims.length,
      arClaims: ar.claims.length, arDate: ar.claims[0] && ar.claims[0].date,
      lockedErrors: lockedImp.errors,
      backupOk: bk.ok, badBackupOk: badBk.ok, badBackupErrors: badBk.errors,
      xmlSheets: ["ملخص","المطالبات والمتابعة","قائمة الصلاحية","كشف مقدمي الخدمة","فحوصات المطابقة","بيانات للاستيراد"]
        .every(n=>xml.includes(n)),
      paidTooMuch: validateProvider(nst,{provider:"x",branch:nst.branches[0].name,
        payoutPct:0,fixed:100,deductions:0,paid:200},[],null),
      rejectedNoReason: validateClaim({code:"X1",insurer:"s",branch:"b",date:"2026-12-01",
        dueDate:"2026-12-31",amount:100,approved:0,collected:0,status:"مرفوضة"},[],null),
      dupService: validateService({code:"S1",name:"x",branch:"b",provider:"p",qty:1,price:10,
        discountPct:0,unitCost:1}, nst.services, null),
      badDate: validateInventory({code:"I9",name:"x",branch:"b",expiry:"2026-02-30",qty:1,
        unitCost:1,salePrice:2,reorderLevel:0,avgDaily:1},[],null),
      negative: validateExpense({branch:"b",category:"x",amount:-1}),
      fefo: fefoPlan(nst,"2026-12-26","").map(x=>({id:x.item.id,rank:x.rank,expected:x.expected,atRisk:x.atRisk,atRiskValue:x.atRiskValue,action:x.action})),
      owners: rejectionOwnerSummary(nst,"2026-12-26",""),
      backupVersion: makeBackup(nst).version,
      v2backup: validateBackup(Object.assign(makeBackup(nst),{version:2})).ok,
      v1backup: validateBackup(Object.assign(makeBackup(nst),{version:1})).ok,
      v3backupNoNew: (() => { const b = makeBackup(nst); delete b.remittances;
        delete b.supplierReturns; b.version = 3; const v = validateBackup(b);
        return v.ok && v.state.remittances.length === 0 && v.state.supplierReturns.length === 0; })(),
      remitUnit: remittanceCalc({billed:1000,allowed:800,paid:500,patientShare:160,denied:40,pending:100}),
      remitUnalloc: remittanceCalc({billed:1000,allowed:800,paid:500,patientShare:0,denied:0,pending:0}).unallocated,
      returnUnit: supplierReturnCalc({qty:10,unitCost:50,expectedCredit:450,creditReceived:200}),
      payerAging: payerAging(nst,"2026-12-26",""),
      remitBad: validateRemittance({code:"R1",insurer:"s",branch:"b",remitDate:"2026-12-01",
        billed:100,allowed:120,paid:0,patientShare:0,denied:0,pending:0},[],null),
      remitPartsBad: validateRemittance({code:"R1",insurer:"s",branch:"b",remitDate:"2026-12-01",
        billed:1000,allowed:800,paid:700,patientShare:200,denied:0,pending:0},[],null),
      returnBad: validateSupplierReturn({code:"T1",supplier:"s",name:"x",branch:"b",
        expiry:"2027-01-01",returnDate:"2026-12-01",qty:5,unitCost:10,expectedCredit:40,
        creditReceived:50,status:"قبول جزئي",creditNoteRef:""},[],null),
      returnNoRef: validateSupplierReturn({code:"T1",supplier:"s",name:"x",branch:"b",
        expiry:"2027-01-01",returnDate:"2026-12-01",qty:5,unitCost:10,expectedCredit:40,
        creditReceived:40,status:"إشعار دائن مستلم",creditNoteRef:""},[],null),
      impNew: (() => { const r = importSheets([[["entity","code","branch","insurer","remitDate","billed","allowed","paid","patientShare","denied","pending"],
          ["remittances","RMT-9","فرع أ","تأمين س","01/12/2026","1000","800","500","160","40","100"],
          ["remittances","RMT-10","فرع أ","تأمين س","01/12/2026","1000","1200","0","0","0","0"],
          ["supplierReturns","RET-9","فرع أ","","","","","","","",""]]], []);
        const r2imp = importSheets([[["entity","code","branch","supplier","name","expiry","returnDate","qty","unitCost","expectedCredit","creditReceived","status","creditNoteRef"],
          ["supplierReturns","RET-9","فرع أ","مورد س","صنف س","01/03/2027","01/12/2026","10","50","450","450","إشعار دائن مستلم","CN-9"],
          ["supplierReturns","RET-10","فرع أ","مورد س","صنف س","01/03/2027","01/12/2026","10","50","450","500","قبول جزئي","CN-10"]]], []);
        const ar = importSheets([[["رقم مرجع التسوية","الفرع","شركة التأمين","تاريخ التسوية","المبلغ المقدم","المبلغ المعترف به","المدفوع","حصة المريض المالية","المرفوض","المعلق"],
          ["RMT-20","فرع أ","تأمين س","01/12/2026","1,000","800","500","160","40","100"]]], []);
        return {remit: r.remittances.length, remitErrors: r.errors,
          ret: r2imp.supplierReturns.length, retErrors: r2imp.errors,
          arRemit: ar.remittances.length, arDate: ar.remittances[0] && ar.remittances[0].remitDate}; })(),
      xmlNewSheets: ["تسويات شركات التأمين","أعمار المستحقات حسب الشركة","مرتجعات الموردين"]
        .every(n=>xml.includes(n))}; })()}));
"""
        hp = Path(td) / "harness.js"; hp.write_text(harness, encoding="utf-8")
        r = subprocess.run([node, str(hp), str(ROOT / "sample-data.csv")],
                           capture_output=True, text=True)
        check("JS logic harness runs", r.returncode == 0, r.stderr[:400])
        if r.returncode == 0:
            d = json.loads(r.stdout); t = d["t"]
            check("seed counts", d["counts"] == {"branches":3,"services":14,"claims":12,
                  "remittances":6,"inventory":14,"supplierReturns":4,"collections":15,
                  "providers":12,"expenses":15}, str(d["counts"]))
            for key, want in [("serviceNet",1002278),("claimsSubmitted",522550),
                    ("claimsApproved",382575),("claimsCollected",205980),
                    ("claimsOutstanding",176595),("claimsPending",91100),
                    ("inventoryValue",296780),("expiryRiskValue",130380),
                    ("expiredValue",10260),("cash",309400),("card",228600),
                    ("insurerCollected",205980),("collectionsTotal",743980),
                    ("payouts",345904),("revenue",2154278),("profit",226284),
                    ("remitBilled",245850),("remitAllowed",226270),("remitContractual",19580),
                    ("remitPaid",114000),("patientShare",21674),("remitDenied",24828),
                    ("remitPending",65768),("remitUnallocated",0),("returnClaimed",20480),
                    ("returnExpected",16272),("returnReceived",6060),
                    ("returnPendingCredit",10212)]:
                check(f"seed total {key}={want}", approx(t[key], want), str(t[key]))
            check("reorder count 5", t["reorderCount"] == 5)
            check("aging buckets", t["aging"] == {"غير مستحق":90580,"1–30":14775,
                  "31–60":28900,"61–90":21920,"أكثر من 90":20420}, str(t["aging"]))
            check("branch profits", [round(p["profit"],2) for p in t["pls"]] ==
                  [110893.60, 76647.80, 38742.60], str(t["pls"]))
            check("15 zero checks pass", len(d["checks"]) == 15 and
                  all(c["pass"] and approx(c["amount"], 0) for c in d["checks"]))
            check("CSV round-trip totals", approx(d["trt"]["profit"], t["profit"]) and
                  approx(d["trt"]["claimsOutstanding"], t["claimsOutstanding"]) and
                  approx(d["trt"]["inventoryValue"], t["inventoryValue"]))
            check("sample-data.csv totals match seed", approx(d["ts"]["profit"], 226284) and
                  approx(d["ts"]["collectionsTotal"], 743980))
            check("branch filter profit", approx(d["b1profit"], 110893.60))
            check("aging bucket boundaries", d["buckets"] == ["غير مستحق","غير مستحق","1–30",
                  "1–30","31–60","31–60","61–90","61–90","أكثر من 90"], str(d["buckets"]))
            check("service calc unit", d["svc"] == {"gross":2000,"discount":200,"net":1800,
                  "directCost":500,"margin":1300,"marginPct":72.22}, str(d["svc"]))
            check("claim calc unit", d["claim"]["outstanding"] == 500 and
                  d["claim"]["bucket"] == "1–30" and approx(d["claim"]["collectionPct"], 44.44))
            check("inventory calc unit", d["inv"]["value"] == 200 and d["inv"]["status"] == "d30"
                  and d["inv"]["reorder"] is True and d["inv"]["suggestedOrder"] == 30
                  and d["inv"]["coverDays"] == 10)
            check("expired status unit", d["expired"] == "expired")
            v2 = d["v2"]
            check("v2 empty start", v2["emptyMode"] == "empty" and v2["emptyBranches"] == 0)
            check("v2 migration keeps SAMPLE data", v2["migratedMode"] == "sample" and v2["migratedCode"] == "C1")
            check("v2 follow-up list count 7", v2["followUp"] == 7, str(v2["followUp"]))
            check("v2 expiry watchlist 30/60/90", "I10:d60" in v2["watch"] and "I3:d90" in v2["watch"]
                  and "I6:d30" in v2["watch"] and "I11:expired" in v2["watch"], str(v2["watch"]))
            check("v2 collection exception 150", v2["exceptions"] == [150])
            check("v2 provider paid/balance totals", approx(t["providerPaid"], 113000)
                  and approx(t["providerBalance"], 232904))
            check("v2 import numbered errors + dup claim", len(v2["impErrors"]) == 2
                  and "صف 2" in v2["impErrors"][0] and v2["impClaims"] == 1, str(v2["impErrors"]))
            check("v2 arabic-header import", v2["arClaims"] == 1 and v2["arDate"] == "2026-12-01")
            check("v2 locked month import blocked", len(v2["lockedErrors"]) == 1
                  and "مقفل" in v2["lockedErrors"][0], str(v2["lockedErrors"]))
            check("v2 backup round-trip valid", v2["backupOk"] is True)
            check("v2 invalid backup rejected", v2["badBackupOk"] is False and len(v2["badBackupErrors"]) == 1)
            check("v2 local xls sheets", v2["xmlSheets"] is True)
            check("v2 paid<=owed validation", len(v2["paidTooMuch"]) == 1)
            check("v3 rejected needs reason owner category deadline action", len(v2["rejectedNoReason"]) >= 5)
            check("v2 duplicate service code", len(v2["dupService"]) == 1)
            check("v2 invalid expiry date", len(v2["badDate"]) == 1)
            check("v2 negative amount", len(v2["negative"]) == 1)
            check("v3 FEFO earlier lot first", any(x["id"]=="I2" and x["rank"]==1 for x in v2["fefo"]) and any(x["id"]=="I13" and x["rank"]==2 for x in v2["fefo"]), str(v2["fefo"]))
            check("v3 FEFO at-risk value positive", sum(x["atRiskValue"] for x in v2["fefo"]) > 0)
            check("v3 rejection owner summary", len(v2["owners"])==1 and v2["owners"][0]["count"]==1 and approx(v2["owners"][0]["amount"],18900), str(v2["owners"]))
            check("v4 backup version and v1/v2/v3 accepted", v2["backupVersion"]==4 and v2["v2backup"] is True
                  and v2["v1backup"] is True and v2["v3backupNoNew"] is True)
            check("v4 remittance calc unit", v2["remitUnit"]["contractual"]==200
                  and v2["remitUnit"]["unallocated"]==0 and v2["remitUnalloc"]==300)
            check("v4 supplier return calc unit", v2["returnUnit"]["claimed"]==500
                  and v2["returnUnit"]["pendingCredit"]==250)
            check("v4 payer aging by insurer", [(x["insurer"],x["total"]) for x in v2["payerAging"]] ==
                  [("شركة تأمين أ SAMPLE",119480),("شركة تأمين ج SAMPLE",36695),
                   ("شركة تأمين ب SAMPLE",20420)], str(v2["payerAging"]))
            check("v4 remittance validation", len(v2["remitBad"])==1 and len(v2["remitPartsBad"])==1)
            check("v4 supplier return validation", len(v2["returnBad"])==2 and len(v2["returnNoRef"])==1,
                  str(v2["returnBad"])+str(v2["returnNoRef"]))
            check("v4 import remittances numbered errors", v2["impNew"]["remit"]==1
                  and len(v2["impNew"]["remitErrors"])>=1
                  and any("صف 3" in e for e in v2["impNew"]["remitErrors"]), str(v2["impNew"]))
            check("v4 import supplier returns numbered errors", v2["impNew"]["ret"]==1
                  and len(v2["impNew"]["retErrors"])==1 and "صف 3" in v2["impNew"]["retErrors"][0],
                  str(v2["impNew"]))
            check("v4 arabic-header remittance import", v2["impNew"]["arRemit"]==1
                  and v2["impNew"]["arDate"]=="2026-12-01")
            check("v4 local xls new sheets", v2["xmlNewSheets"] is True)
else:
    skipped.append("node JS tests"); print("SKIP node not available")

# --- workbook structure ---
from openpyxl import load_workbook
wb = load_workbook(ROOT / "clinic-pharmacy-finance.xlsx")
expected_sheets = ["Home","Services","Claims","Remittances","Payer-Aging","Inventory","FEFO-Plan",
                   "Rejection-Owners","Collections","Providers-Expenses","Supplier-Returns",
                   "Branch-PnL-Checks","Guide"]
check("workbook 13 English sheets Home first Guide last", wb.sheetnames == expected_sheets, str(wb.sheetnames))
check("Home links to every sheet", all(
      any(c.hyperlink and c.hyperlink.location == f"'{n}'!A1" for row in wb["Home"].iter_rows() for c in row)
      for n in expected_sheets[1:]))
check("back-to-Home link on every other sheet", all(
      any(c.hyperlink and c.hyperlink.location == "'Home'!A1" for row in wb[n].iter_rows() for c in row)
      for n in expected_sheets[1:]))
check("workbook no external links", len(getattr(wb, "_external_links", [])) == 0)
for name in expected_sheets:
    ws = wb[name]
    check(f"sheet RTL+print: {name}", ws.sheet_view.rightToLeft is True and
          str(ws.page_setup.paperSize) == str(ws.PAPERSIZE_A4) and ws.sheet_properties.pageSetUpPr.fitToPage)
    if name not in ("Home", "Guide"):
        check(f"sheet freeze+landscape: {name}", ws.freeze_panes == "A5" and
              ws.page_setup.orientation == "landscape")
formula_counts = {name: sum(1 for row in wb[name].iter_rows() for c in row
                    if isinstance(c.value, str) and c.value.startswith("="))
                  for name in expected_sheets}
check("live formulas per data sheet", all(formula_counts[n] >= 20 for n in expected_sheets[1:-1]),
      str(formula_counts))
check("SUMIFS provider revenue", "SUMIFS" in str(wb["Providers-Expenses"]["G5"].value))
check("SUMIFS branch P&L", "SUMIFS" in str(wb["Branch-PnL-Checks"]["B5"].value))
check("yellow input fill", wb["Services"]["F5"].fill.fgColor.rgb.endswith("FFF3B0"))
check("blue formula fill", wb["Services"]["L5"].fill.fgColor.rgb.endswith("DCEEFF"))
check("claim status validation", len(wb["Claims"].data_validations.dataValidation) >= 1)
check("return status validation", len(wb["Supplier-Returns"].data_validations.dataValidation) >= 1)
check("as-of input cell on Home", str(wb["Home"]["B5"].value)[:10] == "2026-12-26")

# --- LibreOffice recalculation ---
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as td:
        r = subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx",
                            "--outdir", td, str(ROOT / "clinic-pharmacy-finance.xlsx")],
                           capture_output=True, text=True, timeout=180)
        out = Path(td) / "clinic-pharmacy-finance.xlsx"
        check("LibreOffice recalc converts", r.returncode == 0 and out.is_file(),
              (r.stdout + r.stderr)[:300])
        if out.is_file():
            rw = load_workbook(out, data_only=True)
            pl = rw["Branch-PnL-Checks"]
            check("recalc profit total", approx(pl["K8"].value, 226284), str(pl["K8"].value))
            check("recalc branch profits", approx(pl["K5"].value, 110893.60) and
                  approx(pl["K6"].value, 76647.80) and approx(pl["K7"].value, 38742.60))
            check("recalc 15 checks zero", all(approx(pl.cell(row=r, column=2).value, 0)
                  for r in range(12, 27)),
                  str([pl.cell(row=r, column=2).value for r in range(12, 27)]))
            check("recalc check statuses", all(pl.cell(row=r, column=3).value == "مطابق ✓"
                  for r in range(12, 27)))
            check("recalc provider paid/balance", approx(rw["Providers-Expenses"]["K25"].value, 113000)
                  and approx(rw["Providers-Expenses"]["L25"].value, 232904))
            check("recalc collection exception 150", approx(rw["Collections"]["L35"].value, 150))
            check("recalc expiry d60 bucket", rw["Inventory"]["O14"].value == "تنتهي خلال 60 يومًا أو أقل",
                  str(rw["Inventory"]["O14"].value))
            check("rejection reason in workbook", "SAMPLE" in str(rw["Claims"]["O15"].value))
            check("recalc claims outstanding", approx(rw["Claims"]["J35"].value, 176595))
            check("recalc insurer match", approx(rw["Collections"]["F35"].value, 205980) and
                  approx(rw["Claims"]["H35"].value, 205980))
            check("recalc inventory value", approx(rw["Inventory"]["K35"].value, 296780))
            check("recalc services net", approx(rw["Services"]["L39"].value, 1002278))
            check("recalc payouts", approx(rw["Providers-Expenses"]["J25"].value, 345904))
            rm = rw["Remittances"]
            check("recalc remittance totals", approx(rm["F25"].value, 245850)
                  and approx(rm["G25"].value, 226270) and approx(rm["H25"].value, 19580)
                  and approx(rm["I25"].value, 114000) and approx(rm["J25"].value, 21674)
                  and approx(rm["K25"].value, 24828) and approx(rm["L25"].value, 65768)
                  and approx(rm["M25"].value, 0))
            pa = rw["Payer-Aging"]
            check("recalc payer aging total", approx(pa["H15"].value, 176595)
                  and approx(pa["H5"].value, 119480) and approx(pa["G6"].value, 20420))
            sr = rw["Supplier-Returns"]
            check("recalc supplier return totals", approx(sr["J25"].value, 20480)
                  and approx(sr["K25"].value, 16272) and approx(sr["L25"].value, 6060)
                  and approx(sr["M25"].value, 10212))
            home = rw["Home"]
            check("recalc Home KPIs", approx(home["B6"].value, 1002278)
                  and approx(home["B8"].value, 21674) and approx(home["B12"].value, 10212)
                  and approx(home["B16"].value, 226284))
else:
    skipped.append("LibreOffice recalc"); print("SKIP LibreOffice not available")

# --- dates + Excel/CSV import-export round trip (DD/MM/YYYY) ---
if node:
    import json as _json
    _core = calc
    _js = _core + '\nfunction unesc(s){return s.replace(/&lt;/g,\'<\').replace(/&gt;/g,\'>\').replace(/&quot;/g,\'"\').replace(/&amp;/g,\'&\');}\nfunction serialOf(iso){return Math.round((new Date(iso+\'T00:00:00Z\')-Date.UTC(1899,11,30))/86400000);}\nfunction parseML(xml){const sheets=[];const wsRe=/<Worksheet ss:Name="([^"]*)">([\\s\\S]*?)<\\/Worksheet>/g;let m;\n  while((m=wsRe.exec(xml))){const rows=[];const rowRe=/<Row[^>]*>([\\s\\S]*?)<\\/Row>/g;let r;\n    while((r=rowRe.exec(m[2]))){const cells=[];const cellRe=/<Cell([^>]*)>(?:<Data ss:Type="([^"]*)">([\\s\\S]*?)<\\/Data>)?<\\/Cell>/g;let c;\n      while((c=cellRe.exec(r[1]))){const im=/ss:Index="(\\d+)"/.exec(c[1]);\n        if(im){while(cells.length<+im[1]-1)cells.push(\'\');}\n        let v=c[3]==null?\'\':unesc(c[3]);\n        if(c[2]===\'DateTime\')v=serialOf(v.slice(0,10));else if(c[2]===\'Number\')v=Number(v);\n        cells.push(v);}\n      rows.push(cells);}\n    sheets.push({name:unesc(m[1]),rows});}\n  return sheets;}\n\nconst out={};\nout.fmt=[fmtDate(\'2026-12-29\'),fmtMonth(\'2026-12\')];\nout.parse=[parseDateLoose(\'29/12/2026\'),parseDateLoose(\'2026-12-29\'),\n  parseDateLoose(serialOf(\'2026-12-29\')),parseDateLoose(\'31/02/2026\')||\'rejected\',\n  parseDateLoose(\'٢٩/١٢/٢٠٢٦\')];\nconst st=seedState(\'2026-12-26\');\nconst pick=t=>[t.serviceNet,t.claimsCollected,t.inventoryValue,t.profit];\nout.before=pick(totals(st,\'\',\'2026-12-26\'));\nout.csvAfter=pick(totals(parseCSV(toCSV(st)),\'\',\'2026-12-26\'));\nconst xml=buildExcelXml(st,\'2026-12-26\');\nout.xmlMeta=[(xml.match(/ss:Type="DateTime"/g)||[]).length>50,\n  (xml.match(/ss:Type="Number"/g)||[]).length>100,xml.includes(\'dd/mm/yyyy\'),\n  xml.includes(\'بيانات للاستيراد\')];\nconst imp=importSheets(parseML(xml).map(s=>s.rows),[]);\nout.excelAfter=pick(totals(imp,\'\',\'2026-12-26\'));\nout.excelErrors=imp.errors.length;\nconst ar=importSheets([[[\'رقم المطالبة\',\'الفرع\',\'شركة التأمين\',\'تاريخ المطالبة\',\'تاريخ الاستحقاق\',\'المبلغ المقدم\',\'المبلغ المعتمد\',\'المبلغ المحصل\',\'الحالة\'],\n  [\'CLM-1\',\'فرع أ\',\'تأمين س\',\'01/12/2026\',\'31/12/2026\',\'1,000\',\'900\',\'400\',\'محصلة جزئيًا\']]],[]);\nconst en=importSheets([[[\'claim number\',\'branch\',\'insurance company\',\'claim date\',\'due date\',\'submitted amount\',\'approved amount\',\'collected amount\',\'claim status\'],\n  [\'CLM-2\',\'Branch A\',\'Insurer S\',\'2026-12-01\',\'31/12/2026\',1000,900,400,\'محصلة جزئيًا\']]],[]);\nout.headers=[ar.claims.length,ar.claims[0].date,en.claims.length,en.claims[0].dueDate];\nconst bad=importSheets([[[\'رقم المطالبة\',\'الفرع\',\'شركة التأمين\',\'تاريخ المطالبة\',\'تاريخ الاستحقاق\',\'المبلغ المقدم\',\'المبلغ المعتمد\',\'المبلغ المحصل\',\'الحالة\'],\n  [\'CLM-3\',\'فرع أ\',\'تأمين س\',\'31/02/2026\',\'31/12/2026\',\'abc\',\'900\',\'400\',\'محصلة جزئيًا\']]],[]);\nout.badError=bad.errors.join(\' \');\nconsole.log(JSON.stringify(out));\n'
    with tempfile.TemporaryDirectory() as _td:
        _p = Path(_td) / 'roundtrip.js'; _p.write_text(_js, encoding='utf-8')
        _r = subprocess.run([node, str(_p)], capture_output=True, text=True)
    _o = _json.loads(_r.stdout) if _r.returncode == 0 else {}
    check('dates display DD/MM/YYYY and MM/YYYY', _o.get('fmt') == ['29/12/2026', '12/2026'], str(_o.get('fmt')))
    check('date import accepts DD/MM/YYYY, ISO, Excel serial, Arabic digits; rejects 31/02',
          _o.get('parse') == ['2026-12-29'] * 3 + ['rejected', '2026-12-29'], str(_o.get('parse')))
    check('Excel export has real DateTime cells, numeric cells, dd/mm/yyyy format',
          _o.get('xmlMeta') == [True, True, True, True], str(_o.get('xmlMeta')))
    check('Arabic and English import headers both accepted',
          len(_o.get('headers') or []) == 4 and _o['headers'][0] == 1 and _o['headers'][2] == 1, str(_o.get('headers')))
    check('bad date gives clear Arabic error with example',
          'تاريخ غير مفهوم' in (_o.get('badError') or '') and '29/12/2026' in (_o.get('badError') or ''), str(_o.get('badError')))
    check('CSV export re-imports with totals preserved', _o.get('csvAfter') == _o.get('before'), str(_o))
    check('Excel export re-imports with totals preserved and no errors',
          _o.get('excelAfter') == _o.get('before') and _o.get('excelErrors') == 0, str(_o))
check('no shadda in app, README, workbook builder, preview',
      '\u0651' not in (html + readme + (ROOT / 'build_workbook.py').read_text(encoding='utf-8')
                        + (ROOT / 'preview.svg').read_text(encoding='utf-8')))
print(f"\n{len(passed)} passed, {len(failed)} failed, {len(skipped)} skipped")
if failed:
    print("FAILED:", "; ".join(failed)); sys.exit(1)

# --- local formatted Excel export check (no CDN) ---
def _excel_export_check():
    import pathlib as _p
    _html = (_p.Path(__file__).resolve().parent.parent / "index.html").read_text(encoding="utf-8")
    assert "buildExcelXml" in _html, "local SpreadsheetML export missing"
    assert "تصدير تقرير Excel (.xls)" in _html, "excel export button missing"
    assert "jsdelivr" not in _html and "ExcelJS" not in _html, "CDN export must be gone"
    print("PASS local formatted Excel export present, no CDN")
_excel_export_check()

