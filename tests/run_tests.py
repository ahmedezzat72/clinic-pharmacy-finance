#!/usr/bin/env python3
"""Tests for MedLedger SAMPLE (clinic-pharmacy-finance). Run: python3 tests/run_tests.py"""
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
    ("reset SAMPLE", "إعادة بيانات SAMPLE"), ("CSV export", "تصدير CSV"),
    ("CSV import", "استيراد CSV"), ("SAMPLE labelled", "SAMPLE — كل البيانات خيالية"),
    ("finance-only disclaimer", "لا سجلات طبية ولا تشخيص ولا بيانات مرضى"),
    ("author credited", "Ahmed Ezzat Ahmed"), ("no external CDN", "cdn"),
]:
    if name == "no external CDN":
        check(name, "http://" not in html and "https://" not in html)
    elif name == "16px inputs small screens":
        check(name, needle in html and "font-size:16px" in html)
    else:
        check(name, needle in html)
check("no fixed page width overflow risk", "width:100vw" not in html and "min-width:1440" not in html)
check("README homepage placeholder", "https://ahmedezzat72.github.io/clinic-pharmacy-finance/" in readme)
check("README honest positioning", "تعليمي لعرض مهارات المحاسبة" in readme and "ليس منتجًا طبيًا" in readme)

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
script = re.search(r"<script>(.*)</script>", html, re.S).group(1)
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
                          reorderLevel:3, avgDaily:1}, "2026-12-26").status}));
"""
        hp = Path(td) / "harness.js"; hp.write_text(harness, encoding="utf-8")
        r = subprocess.run([node, str(hp), str(ROOT / "sample-data.csv")],
                           capture_output=True, text=True)
        check("JS logic harness runs", r.returncode == 0, r.stderr[:400])
        if r.returncode == 0:
            d = json.loads(r.stdout); t = d["t"]
            check("seed counts", d["counts"] == {"branches":3,"services":14,"claims":12,
                  "inventory":14,"collections":15,"providers":12,"expenses":15}, str(d["counts"]))
            for key, want in [("serviceNet",1002278),("claimsSubmitted",522550),
                    ("claimsApproved",382575),("claimsCollected",205980),
                    ("claimsOutstanding",176595),("claimsPending",91100),
                    ("inventoryValue",296780),("expiryRiskValue",130380),
                    ("expiredValue",10260),("cash",309400),("card",228600),
                    ("insurerCollected",205980),("collectionsTotal",743980),
                    ("payouts",345904),("revenue",2154278),("profit",226284)]:
                check(f"seed total {key}={want}", approx(t[key], want), str(t[key]))
            check("reorder count 5", t["reorderCount"] == 5)
            check("aging buckets", t["aging"] == {"غير مستحق":90580,"1–30":14775,
                  "31–60":28900,"61–90":21920,"أكثر من 90":20420}, str(t["aging"]))
            check("branch profits", [round(p["profit"],2) for p in t["pls"]] ==
                  [110893.60, 76647.80, 38742.60], str(t["pls"]))
            check("8 zero checks pass", len(d["checks"]) == 8 and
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
else:
    skipped.append("node JS tests"); print("SKIP node not available")

# --- workbook structure ---
from openpyxl import load_workbook
wb = load_workbook(ROOT / "clinic-pharmacy-finance.xlsx")
expected_sheets = ["شرح","خدمات-إيرادات","مطالبات-تأمين","مخزون-صيدلية",
                   "تحصيلات-يومية","مستحقات-ومصروفات","أرباح-فروع-فحوصات"]
check("workbook 7 Arabic sheets", wb.sheetnames == expected_sheets, str(wb.sheetnames))
check("no external links", len(getattr(wb, "_external_links", [])) == 0)
for name in expected_sheets:
    ws = wb[name]
    check(f"sheet RTL+print: {name}", ws.sheet_view.rightToLeft is True and
          str(ws.page_setup.paperSize) == str(ws.PAPERSIZE_A4) and ws.sheet_properties.pageSetUpPr.fitToPage)
    if name != "شرح":
        check(f"sheet freeze+landscape: {name}", ws.freeze_panes == "A5" and
              ws.page_setup.orientation == "landscape")
formula_counts = {name: sum(1 for row in wb[name].iter_rows() for c in row
                    if isinstance(c.value, str) and c.value.startswith("="))
                  for name in expected_sheets}
check("live formulas per data sheet", all(formula_counts[n] >= 20 for n in expected_sheets[1:]),
      str(formula_counts))
check("SUMIFS provider revenue", "SUMIFS" in str(wb["مستحقات-ومصروفات"]["G5"].value))
check("SUMIFS branch P&L", "SUMIFS" in str(wb["أرباح-فروع-فحوصات"]["B5"].value))
check("yellow input fill", wb["خدمات-إيرادات"]["F5"].fill.fgColor.rgb.endswith("FFF3B0"))
check("blue formula fill", wb["خدمات-إيرادات"]["L5"].fill.fgColor.rgb.endswith("DCEEFF"))
check("claim status validation", len(wb["مطالبات-تأمين"].data_validations.dataValidation) >= 1)
check("as-of input cell", str(wb["شرح"]["B5"].value)[:10] == "2026-12-26")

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
            pl = rw["أرباح-فروع-فحوصات"]
            check("recalc profit total", approx(pl["K8"].value, 226284), str(pl["K8"].value))
            check("recalc branch profits", approx(pl["K5"].value, 110893.60) and
                  approx(pl["K6"].value, 76647.80) and approx(pl["K7"].value, 38742.60))
            check("recalc 8 checks zero", all(approx(pl.cell(row=r, column=2).value, 0)
                  for r in range(12, 20)),
                  str([pl.cell(row=r, column=2).value for r in range(12, 20)]))
            check("recalc check statuses", all(pl.cell(row=r, column=3).value == "مطابق ✓"
                  for r in range(12, 20)))
            check("recalc claims outstanding", approx(rw["مطالبات-تأمين"]["J35"].value, 176595))
            check("recalc insurer match", approx(rw["تحصيلات-يومية"]["F35"].value, 205980) and
                  approx(rw["مطالبات-تأمين"]["H35"].value, 205980))
            check("recalc inventory value", approx(rw["مخزون-صيدلية"]["K35"].value, 296780))
            check("recalc services net", approx(rw["خدمات-إيرادات"]["L39"].value, 1002278))
            check("recalc payouts", approx(rw["مستحقات-ومصروفات"]["J25"].value, 345904))
else:
    skipped.append("LibreOffice recalc"); print("SKIP LibreOffice not available")

print(f"\n{len(passed)} passed, {len(failed)} failed, {len(skipped)} skipped")
if failed:
    print("FAILED:", "; ".join(failed)); sys.exit(1)
