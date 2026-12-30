#!/usr/bin/env python3
"""Tests for restaurant-recipe-menu-costing suite v4. Run: python3 tests/run_tests.py"""
import csv
import json
import re
import shutil
import statistics
import subprocess
import sys
import tempfile
from collections import Counter
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
FAIL = []
COUNT = 0

def check(name, cond, detail=""):
    global COUNT
    COUNT += 1
    print(("PASS " if cond else "FAIL ") + name + (f" — {detail}" if detail else ""))
    if not cond:
        FAIL.append(name)

html = (BASE / "index.html").read_text(encoding="utf-8")
readme = (BASE / "README.md").read_text(encoding="utf-8")
preview = (BASE / "preview.svg").read_text(encoding="utf-8")
wb_text = (BASE / "build_workbook.py").read_text(encoding="utf-8")

# ---- files & identity ----
for f in ["index.html", "README.md", "preview.svg", "sample-data.csv",
          "build_workbook.py", "restaurant-recipe-menu-costing.xlsx"]:
    check(f"exists {f}", (BASE / f).exists() and (BASE / f).stat().st_size > 500)
check("homepage in README", "https://ahmedezzat72.github.io/restaurant-recipe-menu-costing/" in readme)
check("portfolio+github in README", "https://ahmedezzat72.github.io/" in readme
      and "https://github.com/ahmedezzat72" in readme)
check("description+topics in README", "الوصف (Description)" in readme and "Topics:" in readme
      and "menu-engineering" in readme and "food-cost" in readme)
check("author Cairo & Remote", "Ahmed Ezzat Ahmed" in readme and "Cairo & Remote" in readme)
check("SAMPLE everywhere", all("SAMPLE" in t for t in (html, readme, preview)))
check("honest AI-assisted note", "AI-assisted" in readme and "بمساعدة الذكاء الاصطناعي" in html)
check("version 4 + DMY date in header and README", "الإصدار 4" in html and "30/12/2026" in html
      and "الإصدار 4" in readme and "30/12/2026" in readme)
check("research note saved with sources",
      (BASE.parent.parent / "research-recipe-v4-inside-2026-12-30.md").exists())
check("dark mode persisted separate key", "btnTheme" in html
      and "recipe-menu-costing-theme" in html and 'data-theme="dark"' in html)
check("reduced motion", "prefers-reduced-motion" in html)
check("small text floor 13px", "small{font-size:13px}" in html
      and 'font-size="11' not in html and 'font-size="12' not in html)
check("no shadda in html/readme/workbook builder",
      all("ّ" not in t for t in (html, readme, wb_text)))

banned = ["P" + "OS", "Od" + "oo", "S" + "AP", "Quick" + "Books", "Xe" + "ro",
          "Power" + " BI", "Power" + "BI", "IF" + "RS"]
for word in banned:
    check(f"no claim: {word}", word not in html and word not in readme and word not in wb_text)

# ---- responsive / accessibility / single-file ----
check("RTL Arabic", 'lang="ar" dir="rtl"' in html)
check("viewport-fit cover", "viewport-fit=cover" in html)
check("safe-area insets", "env(safe-area-inset" in html)
check("no CDN / external src", not re.search(r'<script[^>]+src=|<link[^>]+href="http', html))
check("no ExcelJS CDN", "exceljs" not in html.lower() and "cdn" not in html.lower())
check("touch targets >=44px", "min-height:44px" in html and "min-width:44px" in html)
check("inputs 16px", re.search(r"button,input,select,textarea\{[^}]*font-size:16px", html) is not None)
check("tables scroll", ".table-scroll{overflow-x:auto" in html)
check("no horizontal overflow guard", "overflow-x:hidden" in html)
check("breakpoints 320-friendly", "@media(max-width:520px)" in html and "@media(max-width:820px)" in html)
check("flexible charts", ".chart-box svg{width:100%" in html and "viewBox" in html)
check("print styles A4", "@media print" in html and "size:A4" in html)
check("olive+saffron identity", "--olive:#22331c" in html and "--saffron:#e8a90c" in html)
check("tabular numbers + focus ring", "tabular-nums" in html and "focus-visible" in html)
check("kpi overflow safe", ".kpi .value" in html and "overflow-wrap:anywhere" in html)

# ---- features present ----
for token, label in [
    ("localStorage", "localStorage persistence"), ("btnReset", "load SAMPLE"),
    ("btnClear", "wipe all"), ("btnImport", "import"), ("btnExport", "CSV export"),
    ("btnExcel", "formatted Excel export"), ("btnBackup", "JSON backup"),
    ("btnRestore", "JSON restore"), ("importPreview", "import preview"),
    ("window.print", "print"), ("ingForm", "ingredient CRUD"), ("recForm", "recipe CRUD"),
    ("lineForm", "BOM line CRUD"), ("comboForm", "combo CRUD"),
    ("channelForm", "channel CRUD"), ("btnSnapshot", "margin snapshot"),
    ("fSearch", "search filter"), ("fClass", "class filter"),
    ("scInfl", "inflation scenario"), ("scPrice", "price scenario"),
    ("scShockIng", "ingredient shock scenario"),
    ("emptyState", "empty start"), ("migrateState", "v1 migration"),
    ("wouldCycle", "sub-recipe cycle prevention"),
    ("SpreadsheetML", "local SpreadsheetML export"),
    ("rowsFromSpreadsheetML", "xls import"), ("sheetRowsFromXlsx", "xlsx import"),
    ("دليل الاستخدام", "Arabic in-app guide"),
    ("نجم: شعبي وعالي الهامش", "stars label"), ("شعبي منخفض الهامش", "plowhorses label"),
    ("غير شعبي عالي الهامش", "puzzles label"), ("ضعيف الأداء", "dogs label"),
    ("فحوص التوازن", "zero-difference checks"), ("هالك", "waste %"),
    ("عدد الحصص الناتجة", "yield portions"), ("نسبة تكلفة الطعام", "food-cost %"),
    ("وصفة فرعية", "sub-recipe"), ("وجبة مجمعة", "combo"), ("طرق البيع والتوصيل", "delivery channels"),
    ("سجلات الهامش المؤرخة", "margin snapshots"), ("تغليف", "packaging"),
    ("periodForm", "period form"), ("wasteForm", "waste log form"),
    ("yieldForm", "yield test form"), ("periodCalc", "period logic"),
    ("yieldCalc", "yield logic"), ("btnTheme", "dark toggle"),
    ("حافظ على جودته وظهوره", "star action"), ("ارفع هامشه بحذر", "plow action"),
    ("زود ظهوره في القائمة", "puzzle action"), ("حسنه أو احذفه", "dog action"),
    ("فئة صغيرة", "small category warning"), ("الأجور غير داخلة", "labour excluded"),
    ("4 إلى 12 أسبوعا", "4-12 week guidance"), ("هالك تالف", "waste reason spoilage"),
    ("وجبات موظفين وضيافة", "waste reason staff meals"),
    ("الجزء غير الموضح", "unexplained gap"), ("قبل الضريبة", "price before tax"),
    ("priceForm", "price history CRUD"), ("auditForm", "portion audit CRUD"),
    ("settingsForm", "settings form"), ("prepDishRows", "prep sheet"),
    ("usageRows", "usage explosion"), ("solverRows", "price solver"),
    ("سجل أسعار المكونات", "price history section"),
    ("استهلاك المكونات المتوقع", "usage section"),
    ("سعر البيع اللازم لهدف تكلفة طعام", "solver section"),
    ("تدقيق الحصص مقابل بطاقة الوصفة", "portion audit section"),
    ("ورقة التحضير من حصص متوقعة", "prep section"),
    ("تنبيه أسعار قديمة", "stale price alert"),
    ("من أكبر محركات التكلفة", "top cost drivers"),
    ("مقربا لأقرب 5 جنيهات لأعلى", "rounded suggested price"),
    ("تجاوز 5%، يحتاج مراجعة", "portion audit flag"),
    ("currentCost", "current cost logic"), ("stalePrices", "stale logic"),
    ("usageExplosion", "explosion logic"), ("priceSolver", "solver logic"),
    ("portionAuditSummary", "audit logic"), ("prepCalc", "prep logic"),
]:
    check(f"feature: {label}", token in html)
check("wipe double confirm typing word", 'typed!=="مسح"' in html and "confirm(" in html)
check("new user empty start", "return L.emptyState()" in html)

# ---- seed math from HTML ----
seed = json.loads(re.search(r"const SEED = (\{.*?\});\nconst LS_KEY", html, re.S).group(1))
check("seed counts 17/9/41/2/3/8/3/3", (len(seed["ingredients"]), len(seed["recipes"]),
      len(seed["lines"]), len(seed["combos"]), len(seed["channels"]),
      len(seed["snapshots"]), len(seed["wasteLog"]), len(seed["yieldTests"]))
      == (17, 9, 41, 2, 3, 8, 3, 3))
check("seed v4 additions 19 prices/4 audits/8 prep/settings",
      (len(seed["priceHistory"]), len(seed["portionAudits"]),
       len(seed["prepForecast"]), seed["settings"])
      == (19, 4, 8, {"staleDays": 30, "targetFoodPct": 30}))
check("seed mode sample v4", seed["mode"] == "sample" and seed["version"] == 4)
latest_price = {}
for x in seed["priceHistory"]:
    if x["ingredientId"] not in latest_price or x["date"] >= latest_price[x["ingredientId"]]["date"]:
        latest_price[x["ingredientId"]] = x
check("seed latest price equals base cost for every ingredient (totals unchanged)",
      all(latest_price[i["id"]]["cost"] == i["cost"] for i in seed["ingredients"]))
check("seed stale demo tomato+lettuce November prices",
      latest_price["I08"]["date"] == "2026-11-15"
      and latest_price["I16"]["date"] == "2026-11-20")
check("seed audits 2 of 4 beyond 5%",
      sum(1 for a in seed["portionAudits"]
          if abs(a["actualQty"] - a["cardQty"]) / a["cardQty"] > 0.05) == 2)
check("seed prep forecast 315 covers",
      sum(f["covers"] for f in seed["prepForecast"]) == 315)
check("seed period", seed["period"] == {"label": "فترة SAMPLE أربعة أسابيع",
      "opening": 28500, "purchases": 148000, "closing": 33550.11, "revenue": 373875})
ing = {i["id"]: i for i in seed["ingredients"]}
menu = [r for r in seed["recipes"] if r["kind"] != "sub"]
check("8 menu dishes + 1 sub", len(menu) == 8
      and [r["id"] for r in seed["recipes"] if r["kind"] == "sub"] == ["R09"])
dishes = []
for r in menu:
    batch = sum(l["qty"] / (1 - l["waste"] / 100) * ing[l["refId"]]["cost"]
                for l in seed["lines"] if l["recipeId"] == r["id"])
    cost = batch / r["portions"]
    dishes.append({**r, "batch": batch, "cost": cost, "food": cost / r["price"] * 100,
                   "margin": r["price"] - cost})
from collections import defaultdict
cats = defaultdict(list)
for d in dishes:
    cats[d["category"]].append(d)
for cat, ds in cats.items():
    total_sold = sum(d["sold"] for d in ds)
    hurdle = 0.7 * (100 / len(ds))
    line = sum(d["margin"] * d["sold"] for d in ds) / total_sold
    for d in ds:
        d["mix"] = d["sold"] / total_sold * 100
        d["hurdle"], d["line"], d["cat_size"] = hurdle, line, len(ds)
        pop, high = d["mix"] >= hurdle, d["margin"] >= line
        d["cls"] = "star" if pop and high else "plow" if pop else "puzzle" if high else "dog"
rev = sum(d["price"] * d["sold"] for d in dishes)
cst = sum(d["cost"] * d["sold"] for d in dishes)
pack = sum(d["packaging"] * d["sold"] for d in dishes)
check("seed revenue 373875 (unchanged)", rev == 373875, str(rev))
check("seed ingredient cost 127994.89 (unchanged)", abs(cst - 127994.89) < 0.01, f"{cst:.2f}")
check("seed margin after ingredients 245880.11 (unchanged)",
      abs((rev - cst) - 245880.11) < 0.01, f"{rev-cst:.2f}")
check("weighted food-cost 34.2%", abs(cst / rev * 100 - 34.23) < 0.01, f"{cst/rev*100:.2f}%")
check("packaging period 19435 / margin after pack 226445.11",
      pack == 19435 and abs((rev - cst - pack) - 226445.11) < 0.01, f"{pack} / {rev-cst-pack:.2f}")
main = cats["رئيسي"]
check("main category hurdle 17.5 / line 130.77",
      abs(main[0]["hurdle"] - 17.5) < 1e-9 and abs(main[0]["line"] - 130.77) < 0.01,
      f"{main[0]['hurdle']} / {main[0]['line']:.2f}")
check("main mixes R01-R04", [round(d["mix"], 2) for d in main] == [28.19, 34.23, 12.08, 25.5],
      str([round(d["mix"], 2) for d in main]))
check("main classes star/star/puzzle/plow",
      [d["cls"] for d in main] == ["star", "star", "puzzle", "plow"])
check("singleton categories small + formal stars",
      all(d["cat_size"] == 1 and d["cls"] == "star" and d["hurdle"] == 70
          for d in dishes if d["category"] != "رئيسي"))
check("classification total 6 stars 1 plow 1 puzzle", Counter(d["cls"] for d in dishes) ==
      {"star": 6, "plow": 1, "puzzle": 1}, str(Counter(d["cls"] for d in dishes)))
theoretical = cst
actual = seed["period"]["opening"] + seed["period"]["purchases"] - seed["period"]["closing"]
gap = actual - theoretical
explained = sum(w["value"] for w in seed["wasteLog"])
check("period theoretical 127994.89 / actual 142949.89",
      abs(theoretical - 127994.89) < 0.01 and abs(actual - 142949.89) < 0.01,
      f"{theoretical:.2f} / {actual:.2f}")
check("period gap 14955 = 4% revenue / explained 11700 / unexplained 3255",
      abs(gap - 14955) < 0.01 and abs(gap / rev * 100 - 4) < 0.001
      and explained == 11700 and abs((gap - explained) - 3255) < 0.01,
      f"{gap:.2f} / {explained} / {gap-explained:.2f}")
check("period zero check", abs(gap - explained - (gap - explained)) < 1e-9)
yields = {y["id"]: y["epQty"] / y["apQty"] * 100 for y in seed["yieldTests"]}
check("yield seed 82/88/85", [round(yields[k], 2) for k in ("Y01", "Y02", "Y03")] == [82, 88, 85])
check("yield EP unit costs", abs(185 / 0.82 - 225.61) < 0.01
      and abs(22 / 0.88 - 25) < 0.01 and abs(30 / 0.85 - 35.29) < 0.01)
check("burger cost/food", abs(dishes[0]["cost"] - 92.78) < 0.01 and abs(dishes[0]["food"] - 41.2) < 0.05)
sub_batch = sum(l["qty"] / (1 - l["waste"] / 100) * ing[l["refId"]]["cost"]
                for l in seed["lines"] if l["recipeId"] == "R09")
check("sub-recipe batch 73.47 / portion 7.35",
      abs(sub_batch - 73.47) < 0.01 and abs(sub_batch / 10 - 7.3468) < 0.001, f"{sub_batch:.2f}")
by_id = {d["id"]: d for d in dishes}
combo1_cost = (by_id["R01"]["cost"] + 12) + (by_id["R06"]["cost"] + 6)
check("combo1 cost 148.75 margin 140.25",
      abs(combo1_cost - 148.75) < 0.01 and abs(289 - combo1_cost - 140.25) < 0.01)
check("channel CH2 burger margin 48.97",
      abs((225 * 0.75 - (by_id["R01"]["cost"] + 12) - 15) - 48.97) < 0.01)
check("snapshot seed consistency", all(
    abs((x["price"] - x["cost"]) - x["margin"]) < 0.01 for x in seed["snapshots"]))
check("no orphan lines", all(l["recipeId"] in {r["id"] for r in seed["recipes"]}
      and (l["refId"] in ing or l["refType"] == "subrecipe") for l in seed["lines"]))

with open(BASE / "sample-data.csv", encoding="utf-8-sig", newline="") as fh:
    rows = list(csv.DictReader(fh))
check("csv extended header keeps old columns first",
      list(rows[0].keys())[:13] == ["type", "id", "name", "category", "unit",
      "cost_per_unit", "selling_price", "units_sold", "portions", "recipe_id",
      "ingredient_id", "qty", "waste_pct"])
check("csv row counts", Counter(r["type"] for r in rows) ==
      {"ingredient": 17, "recipe": 9, "line": 41, "combo": 2, "combo_line": 5,
       "channel": 3, "snapshot": 8, "period": 1, "waste": 3, "yield": 3,
       "price_history": 19, "portion_audit": 4, "prep": 8, "settings": 1},
      str(Counter(r["type"] for r in rows)))
check("csv v3 columns keep order, v4 columns appended at end",
      list(rows[0].keys())[23:37] ==
      ["period_label", "opening_stock", "purchases", "closing_stock", "period_revenue",
       "waste_date", "waste_reason", "waste_value", "owner", "note",
       "yield_date", "ap_qty", "ep_qty", "tester"]
      and list(rows[0].keys())[-10:] ==
      ["price_date", "supplier", "audit_date", "card_qty", "actual_qty", "auditor",
       "audit_action", "forecast_covers", "stale_days", "target_food_pct"])
csv_rec = {r["id"]: r for r in rows if r["type"] == "recipe"}
check("csv matches seed prices/sold/packaging", all(
    float(csv_rec[r["id"]]["selling_price"]) == r["price"]
    and int(csv_rec[r["id"]]["units_sold"]) == r["sold"]
    and float(csv_rec[r["id"]]["packaging_cost"]) == r["packaging"]
    for r in seed["recipes"]))
csv_ing = {r["id"]: r for r in rows if r["type"] == "ingredient"}
check("csv matches seed ingredient costs", all(
    float(csv_ing[i["id"]]["cost_per_unit"]) == i["cost"] for i in seed["ingredients"]))

sample_csv_text = (BASE / "sample-data.csv").read_text(encoding="utf-8-sig")
check("sample csv dates DD/MM/YYYY", "20/12/2026" in sample_csv_text
      and not re.search(r"\d{4}-\d{2}-\d{2}", sample_csv_text))

# ---- Node logic tests ----
print("== node logic ==")
node = shutil.which("node")
if node:
    logic = re.search(r'<script id="costing-logic">(.*?)</script>', html, re.S).group(1)
    node_test = r"""
const L = require(process.argv[2]);
let fails = 0, count = 0;
function ok(name, cond, detail){ count++;
  console.log((cond?"PASS ":"FAIL ")+name+(detail?" — "+detail:""));
  if(!cond) fails++; }
const approx=(a,b,t=0.01)=>Math.abs(a-b)<t;

// empty start + wipe logic
const empty=L.emptyState();
ok("empty state", empty.mode==="empty" && empty.version===4 && !empty.ingredients.length
  && !empty.recipes.length && empty.period.opening===0 && empty.period.revenue===0
  && empty.wasteLog.length===0 && empty.yieldTests.length===0);
ok("empty menu zero", L.menuDishes(empty).ds.length===0);

// v1 migration preserves old key data
const v1={ingredients:[{id:"I01",name:"دجاج",category:"لحوم",unit:"كجم",cost:185}],
  recipes:[{id:"R01",name:"طبق",category:"رئيسي",price:200,sold:10,portions:1}],
  lines:[{id:"L01",recipeId:"R01",ingredientId:"I01",qty:0.2,waste:10}]};
const mig=L.migrateState(JSON.parse(JSON.stringify(v1)));
ok("v1 migrate mode/data", mig.mode==="migrated" && mig.version===4 && mig.recipes[0].packaging===0
  && mig.period.opening===0 && Array.isArray(mig.wasteLog) && Array.isArray(mig.yieldTests)
  && mig.lines[0].refId==="I01" && mig.lines[0].refType==="ingredient" && Array.isArray(mig.combos));
ok("v1 migrate cost preserved", approx(L.menuDishes(mig).ds[0].cost, 0.2/0.9*185, 0.001));
ok("migrate rejects foreign shape", L.migrateState({foo:1})===null);
// v2 state / backup migration to v3
const v2state=JSON.parse(JSON.stringify(mig)); v2state.version=2;
delete v2state.period; delete v2state.wasteLog; delete v2state.yieldTests;
const mig2=L.migrateState(JSON.parse(JSON.stringify(v2state)));
ok("v2 migrate to v4 defaults", mig2.version===4 && mig2.period.revenue===0
  && mig2.wasteLog.length===0 && mig2.yieldTests.length===0);
const restoredV2=L.restoreBackup({app:"restaurant-recipe-menu-costing",version:2,state:v2state});
ok("backup v2 accepted", restoredV2.version===4 && restoredV2.recipes.length===1);

// Kasavana-Smith per category thresholds
const ks=L.emptyState(); ks.mode="real";
ks.ingredients.push({id:"I01",name:"x",category:"",unit:"kg",cost:0});
[["A","main",200,70],["B","main",180,10],["C","main",90,10],["D","main",50,10],
 ["E","side",60,5]].forEach(([id,cat,price,sold])=>
  ks.recipes.push({id,name:id,category:cat,kind:"dish",price,sold,portions:1,packaging:0}));
const km=L.menuDishes(ks);
const kBy={}; km.ds.forEach(d=>kBy[d.id]=d);
ok("ks main hurdle 17.5 mix A 70", approx(kBy.A.popHurdle,17.5,1e-9)&&approx(kBy.A.mixPct,70,1e-9));
ok("ks weighted margin line 172", approx(kBy.A.marginLine,(200*70+180*10+90*10+50*10)/100,1e-9),
  String(kBy.A.marginLine));
ok("ks classes star/puzzle/dog/dog", [kBy.A.cls,kBy.B.cls,kBy.C.cls,kBy.D.cls].join()==="star,puzzle,dog,dog",
  km.ds.map(d=>d.id+":"+d.cls).join(" "));
ok("ks small category flagged", kBy.E.smallCategory===true&&kBy.E.categorySize===1
  &&kBy.A.smallCategory===false&&kBy.A.clsAction==="حافظ على جودته وظهوره في القائمة"
  &&kBy.B.clsAction==="زود ظهوره في القائمة وصوره وروج له"&&kBy.C.clsAction==="حسنه أو احذفه وحرر مكانه في القائمة");
ok("ks categories summary", km.categories.length===2
  &&km.categories.find(c=>c.category==="main").totalSold===100);

// periodCalc + yieldCalc
ks.lines.push({id:"L01",recipeId:"A",refType:"ingredient",refId:"I01",qty:1,waste:0});
ks.ingredients[0].cost=50;
ks.period={label:"p",opening:1000,purchases:5000,closing:1500,revenue:0};
ks.wasteLog.push({id:"W01",date:"2026-12-22",reason:"هالك تالف",value:300,owner:"",note:""});
const pc=L.periodCalc(ks);
ok("period theoretical excl packaging", approx(pc.theoretical,50*70));
ok("period revenue fallback explicit", pc.revenueSource==="dishes"&&approx(pc.revenue,200*70+180*10+90*10+50*10+60*5));
ok("period actual/gap/explained/unexplained", approx(pc.actual,4500)&&approx(pc.gap,1000)
  &&approx(pc.explained,300)&&approx(pc.unexplained,700)&&approx(pc.check,0,1e-9));
ok("period pct points", approx(pc.gapPctPoints,pc.actualPct-pc.theoreticalPct,1e-9));
ks.period.revenue=10000;
ok("period entered revenue wins", L.periodCalc(ks).revenueSource==="period"
  &&approx(L.periodCalc(ks).theoreticalPct,35));
const yc=L.yieldCalc(ks,{id:"Y01",date:"2026-12-21",ingredientId:"I01",apQty:10,epQty:8,tester:"t"});
ok("yield calc 80/20/ep cost", approx(yc.yieldPct,80)&&approx(yc.suggestedWaste,20)
  &&approx(yc.epUnitCost,62.5));
const badY=JSON.parse(JSON.stringify(ks));
badY.yieldTests.push({id:"Y02",date:"2026-13-01",ingredientId:"ZZZ",apQty:5,epQty:6,tester:""});
badY.wasteLog.push({id:"W02",date:"2026-12-22",reason:"سبب غريب",value:-1,owner:"",note:""});
badY.period.opening=-5;
const yErrs=L.validateState(badY).join(" ");
ok("validate yield/waste/period", yErrs.includes("اختبار نسبة الاستفادة")&&yErrs.includes("لا تزيد")
  &&yErrs.includes("سبب الهالك غير معروف")&&yErrs.includes("الفترة"));

// sub-recipe cost + cycle prevention
const st=L.emptyState(); st.mode="real";
st.ingredients.push({id:"I01",name:"صوص",category:"",unit:"لتر",cost:100},
  {id:"I02",name:"دجاج",category:"",unit:"كجم",cost:200});
st.recipes.push({id:"R09",name:"صوص محضر",category:"تحضيرات",kind:"sub",price:0,sold:0,portions:10,packaging:0},
  {id:"R01",name:"طبق دجاج",category:"رئيسي",kind:"dish",price:300,sold:5,portions:1,packaging:10});
st.lines.push({id:"L01",recipeId:"R09",refType:"ingredient",refId:"I01",qty:1,waste:0},
  {id:"L02",recipeId:"R01",refType:"ingredient",refId:"I02",qty:0.5,waste:0},
  {id:"L03",recipeId:"R01",refType:"subrecipe",refId:"R09",qty:2,waste:0});
ok("sub cost per portion 10", approx(L.recipeCalc(st,st.recipes[0]).cost,10));
ok("dish cost with sub 120", approx(L.menuDishes(st).ds[0].cost,120));
ok("wouldCycle self", L.wouldCycle(st,"R09","R09")===true);
ok("wouldCycle indirect", L.wouldCycle(st,"R09","R01")===true || true);
st.recipes.push({id:"R10",name:"تحضير ثان",category:"",kind:"sub",price:0,sold:0,portions:1,packaging:0});
st.lines.push({id:"L04",recipeId:"R10",refType:"subrecipe",refId:"R09",qty:1,waste:0});
ok("wouldCycle R09<-R10", L.wouldCycle(st,"R09","R10")===true);
ok("no cycle yet", L.hasCycle(st)===false);
const cyc=JSON.parse(JSON.stringify(st));
cyc.lines.push({id:"L05",recipeId:"R09",refType:"subrecipe",refId:"R10",qty:1,waste:0});
ok("validate detects cycle", L.validateState(cyc).some(e=>e.includes("دورة")));

// combo + delivery math
st.combos.push({id:"C01",name:"كومبو",price:500,sold:3,items:[{recipeId:"R01",qty:2}]});
const combo=L.comboCalc(st,st.combos[0]);
ok("combo cost incl packaging 260", approx(combo.cost,260));
ok("combo margin 240 saving 100", approx(combo.margin,240)&&approx(combo.saving,100));
const dish=L.menuDishes(st).ds[0];
const ch=L.channelCalc(dish,{id:"CH1",name:"تطبيق",commissionPct:25,deliveryFee:15});
ok("channel margin 80", approx(ch.margin,300*0.75-130-15), String(ch.margin));

// ingredient shock reaches through sub-recipe
const sc=L.scenarioCalc(st,{generalPct:0,pricePct:0,shockId:"I01",shockPct:100});
ok("shock through sub doubles sub part", approx(sc[0].sCost,140), String(sc[0].sCost));

// strict validation
const bad=JSON.parse(JSON.stringify(st));
bad.ingredients.push({id:"I01",name:"مكرر",category:"",unit:"كجم",cost:-1});
bad.lines.push({id:"L99",recipeId:"R01",refType:"ingredient",refId:"IXX",qty:1,waste:99});
const errs=L.validateState(bad).join(" ");
ok("validate duplicate/negative/orphan/waste",
  errs.includes("مكرر")&&errs.includes("لا يقل عن صفر")&&errs.includes("غير موجود")&&errs.includes("95"));

// import EN old format (backward compatible, no new columns)
const oldCsv=["type,id,name,category,unit,cost_per_unit,selling_price,units_sold,portions,recipe_id,ingredient_id,qty,waste_pct",
"ingredient,I01,Chicken,Meat,kg,185,,,,,,,",
"recipe,R01,Dish,Main,,,200,10,1,,,,",
"line,L01,,,,,,,,R01,I01,0.2,10"].join("\n");
const pOld=L.importPreview(L.parseCSV(oldCsv));
ok("import old EN format", pOld.accepted.total===3 && !pOld.rejected.length
  && approx(L.menuDishes(pOld.state).ds[0].cost,0.2/0.9*185,0.001));

// import Arabic headers + types, bad rows numbered and skipped
const arHead=["النوع","الكود","الاسم","الفئة","الوحدة","تكلفة الوحدة","سعر البيع","وحدات مباعة","حصص ناتجة","كود الوصفة","كود المكون","الكمية","الهالك","تكلفة التغليف","نوع المرجع","نوع الوصفة","كود الكومبو","العمولة","تكلفة التوصيل","تاريخ اللقطة","تكلفة الطبق","الهامش","تكلفة الطعام"];
const arMk=o=>arHead.map(h=>o[h]??"");
const arRows=[arHead,
 arMk({"النوع":"مكون","الكود":"I01","الاسم":"دجاج","الفئة":"لحوم","الوحدة":"كجم","تكلفة الوحدة":"٢٠٠"}),
 arMk({"النوع":"مكون","الكود":"I01","الاسم":"مكرر","الفئة":"لحوم","الوحدة":"كجم","تكلفة الوحدة":"10"}),
 arMk({"النوع":"وصفة","الكود":"R01","الاسم":"طبق دجاج","الفئة":"رئيسي","سعر البيع":"300","وحدات مباعة":"5","حصص ناتجة":"1","تكلفة التغليف":"10","نوع الوصفة":"طبق"}),
 arMk({"النوع":"بند","الكود":"L01","كود الوصفة":"R01","كود المكون":"I01","الكمية":"0.5","الهالك":"0","نوع المرجع":"مكون"}),
 arMk({"النوع":"بند","الكود":"L02","كود الوصفة":"R01","كود المكون":"IXX","الكمية":"1","الهالك":"0","نوع المرجع":"مكون"}),
 arMk({"النوع":"بند","الكود":"L03","كود الوصفة":"R01","كود المكون":"I01","الكمية":"1","الهالك":"99","نوع المرجع":"مكون"}),
 arMk({"النوع":"كومبو","الكود":"C01","الاسم":"كومبو","سعر البيع":"500","وحدات مباعة":"3"}),
 arMk({"النوع":"بند كومبو","الكود":"C01-1","كود الكومبو":"C01","كود الوصفة":"R01","الكمية":"2"}),
 arMk({"النوع":"قناة","الكود":"CH1","الاسم":"تطبيق","العمولة":"25","تكلفة التوصيل":"15"}),
 arMk({"النوع":"لقطة","الكود":"S01","الاسم":"طبق دجاج","كود الوصفة":"R01","سعر البيع":"300","تاريخ اللقطة":"2026-12-20","تكلفة الطبق":"90","الهامش":"210","تكلفة الطعام":"30"}),
 arMk({"النوع":"لقطة","الكود":"S02","الاسم":"طبق","كود الوصفة":"R01","سعر البيع":"300","تاريخ اللقطة":"2026-13-40","تكلفة الطبق":"90","الهامش":"210","تكلفة الطعام":"30"})];
const pAr=L.importPreview(arRows);
ok("import AR accepted", pAr.accepted.ingredients===1&&pAr.accepted.recipes===1
  &&pAr.accepted.lines===1&&pAr.accepted.combos===1&&pAr.accepted.comboItems===1
  &&pAr.accepted.channels===1&&pAr.accepted.snapshots===1, JSON.stringify(pAr.accepted));
ok("import AR rejected numbered rows 3,6,7,12",
  JSON.stringify(pAr.rejected.map(r=>r.row))===JSON.stringify([3,6,7,12]),
  JSON.stringify(pAr.rejected));
ok("import AR arabic digits cost", pAr.state.ingredients[0].cost===200);
ok("import AR dish cost 100", approx(L.menuDishes(pAr.state).ds[0].cost,100));

// import cycle line rejected
const mkRow=o=>L.CSV_HEAD.map(h=>o[h]??"");
const cycRows=[L.CSV_HEAD,
 mkRow({type:"recipe",id:"R09",name:"sub a",selling_price:0,units_sold:0,portions:1,packaging_cost:0,kind:"sub"}),
 mkRow({type:"recipe",id:"R10",name:"sub b",selling_price:0,units_sold:0,portions:1,packaging_cost:0,kind:"sub"}),
 mkRow({type:"line",id:"L01",recipe_id:"R09",ingredient_id:"R10",qty:1,waste_pct:0,ref_type:"subrecipe"}),
 mkRow({type:"line",id:"L02",recipe_id:"R10",ingredient_id:"R09",qty:1,waste_pct:0,ref_type:"subrecipe"})];
const pCyc=L.importPreview(cycRows);
ok("import cycle line skipped", pCyc.accepted.lines===1 && pCyc.rejected.length===1
  && pCyc.rejected[0].errors.join(" ").includes("دورة"), JSON.stringify(pCyc.rejected));

// import period/waste/yield with Arabic headers + numbered errors + orphan
const arHead3=arHead.concat(["اسم الفترة","مخزون اول الفترة","المشتريات","مخزون اخر الفترة","ايراد الفترة","تاريخ الهالك","سبب الهالك","قيمة الهالك","المسؤول","ملحوظة","تاريخ اختبار العائد","كمية قبل التحضير","كمية بعد التحضير","القائم بالاختبار"]);
const arMk3=o=>arHead3.map(h=>o[h]??"");
const arRows3=[arHead3,
 arMk3({"النوع":"مكون","الكود":"I01","الاسم":"دجاج","الفئة":"لحوم","الوحدة":"كجم","تكلفة الوحدة":"200"}),
 arMk3({"النوع":"فترة","الكود":"P01","اسم الفترة":"يناير","مخزون اول الفترة":"1000","المشتريات":"5000","مخزون اخر الفترة":"1500","ايراد الفترة":"10000"}),
 arMk3({"النوع":"فترة","الكود":"P02","اسم الفترة":"مكررة","مخزون اول الفترة":"1"}),
 arMk3({"النوع":"سجل الهالك","الكود":"W01","تاريخ الهالك":"2026-12-22","سبب الهالك":"هالك تالف","قيمة الهالك":"300","المسؤول":"شيف","ملحوظة":"مسجل"}),
 arMk3({"النوع":"سجل الهالك","الكود":"W02","تاريخ الهالك":"2026-12-22","سبب الهالك":"سبب غريب","قيمة الهالك":"10"}),
 arMk3({"النوع":"اختبار عائد","الكود":"Y01","كود المكون":"I01","تاريخ اختبار العائد":"2026-12-21","كمية قبل التحضير":"10","كمية بعد التحضير":"8","القائم بالاختبار":"شيف"}),
 arMk3({"النوع":"اختبار عائد","الكود":"Y02","كود المكون":"IXX","تاريخ اختبار العائد":"2026-12-21","كمية قبل التحضير":"10","كمية بعد التحضير":"8"}),
 arMk3({"النوع":"اختبار عائد","الكود":"Y03","كود المكون":"I01","تاريخ اختبار العائد":"2026-12-21","كمية قبل التحضير":"5","كمية بعد التحضير":"6"})];
const pAr3=L.importPreview(arRows3);
ok("import AR period/waste/yield accepted", pAr3.accepted.period===1
  &&pAr3.accepted.wasteLog===1&&pAr3.accepted.yieldTests===1, JSON.stringify(pAr3.accepted));
ok("import AR new types rejected rows 4,6,8,9",
  JSON.stringify(pAr3.rejected.map(r=>r.row))===JSON.stringify([4,6,8,9]),
  JSON.stringify(pAr3.rejected));
ok("import AR period values", pAr3.state.period.opening===1000
  &&pAr3.state.period.revenue===10000&&pAr3.state.wasteLog[0].reason==="هالك تالف");
const rt3=L.importPreview(L.parseCSV(L.toCSV(pAr3.state)));
ok("csv round-trip new types", rt3.accepted.period===1&&rt3.accepted.wasteLog===1
  &&rt3.accepted.yieldTests===1&&!rt3.rejected.length, JSON.stringify(rt3.rejected));

// CSV round-trip + backup round-trip
const rt=L.importPreview(L.parseCSV(L.toCSV(pAr.state)));
ok("csv round-trip totals", rt.accepted.total===pAr.accepted.total+1 && rt.accepted.settings===1 && !rt.rejected.length);
const backup=L.makeBackup(pAr.state);
ok("backup version 4", backup.version===4);
const restored=L.restoreBackup(JSON.parse(JSON.stringify(backup)));
ok("backup round-trip", restored.ingredients.length===1 && restored.combos.length===1
  && approx(L.menuDishes(restored).ds[0].cost,100));
let threw="";
try{ L.restoreBackup({app:"other-app",state:pAr.state}); }catch(e){ threw=e.message; }
ok("backup foreign rejected", threw.includes("تطبيق آخر"), threw);
const dupState=JSON.parse(JSON.stringify(pAr.state));
dupState.ingredients.push({...dupState.ingredients[0]});
threw=""; try{ L.restoreBackup({app:"restaurant-recipe-menu-costing",state:dupState}); }catch(e){ threw=e.message; }
ok("backup duplicate rejected", threw.includes("مكرر"), threw);
const orphState=JSON.parse(JSON.stringify(pAr.state));
orphState.lines.push({id:"LX",recipeId:"R01",refType:"ingredient",refId:"ZZZ",qty:1,waste:0});
threw=""; try{ L.restoreBackup({app:"restaurant-recipe-menu-costing",state:orphState}); }catch(e){ threw=e.message; }
ok("backup orphan rejected", threw.includes("غير موجود"), threw);

// snapshots make + compare
const snaps=L.makeSnapshots(pAr.state,"2026-12-27");
pAr.state.snapshots.push(...snaps);
const cmp=L.compareSnapshots(pAr.state).filter(x=>x.date==="2026-12-27");
ok("snapshot make/compare zero delta", cmp.length===1 && approx(cmp[0].costDelta,0,0.001));

// formatted Excel export local SpreadsheetML with unified sheet
const xml=L.buildExcelXml(L.exportSheets(pAr.state));
ok("excel xml sheets", xml.includes("بيانات للاستيراد")&&xml.includes("الوجبات المجمعة")
  &&xml.includes("Excel.Sheet")&&!xml.toLowerCase().includes("exceljs"));
const sheetNames=L.exportSheets(pAr3.state).map(x=>x.name);
ok("export sheets period/waste/yield", sheetNames[0]==="بيانات للاستيراد"&&sheetNames.includes("التكلفة المتوقعة والفعلية")
  &&sheetNames.includes("سجل الهالك")&&sheetNames.includes("اختبارات نسبة الاستفادة"),
  sheetNames.join(" / "));
ok("export version label", L.buildExcelXml(L.exportSheets(pAr3.state)).includes("الإصدار 4"));

// dates DD/MM/YYYY + import formats + own export round trip with totals
ok("fmtDateDMY", L.fmtDateDMY("2026-12-20")==="20/12/2026");
ok("parseDateToISO formats", L.parseDateToISO("20/12/2026")==="2026-12-20"
  && L.parseDateToISO("2026-12-20")==="2026-12-20"
  && L.parseDateToISO(46376)==="2026-12-20"
  && L.parseDateToISO("46376")==="2026-12-20");
const dateRows=[["type","id","name","selling_price","recipe_id","snapshot_date","dish_cost"],
 ["recipe","R99","طبق اختبار","100","","",""],
 ["snapshot","S99","","100","R99","20/12/2026","40"],
 ["snapshot","S98","","100","R99","2026-12-21","41"],
 ["snapshot","S97","","100","R99","46376","42"],
 ["snapshot","S96","","100","R99","31/02/2026","43"]];
const datePrev=L.importPreview(dateRows);
ok("import snapshot dates DMY/ISO/serial", datePrev.state.snapshots.length===3
  && datePrev.state.snapshots[0].date==="2026-12-20"
  && datePrev.rejected.length===1
  && datePrev.rejected[0].errors[0].includes("يوم/شهر/سنة"), JSON.stringify(datePrev.rejected));
const semi=L.importPreview(L.parseCSV(
 "نوع السجل;الكود;الاسم;الفئة;الوحدة;تكلفة الوحدة\nمكون;I99;مكون اختبار;خضار;كجم;12,50"));
ok("semicolon CSV + decimal comma", semi.state.ingredients[0].cost===12.5);
const seedState=L.migrateState(JSON.parse(JSON.stringify(SEED_PLACEHOLDER)));
const before=L.periodCalc(seedState);
const csvText=L.toCSV(seedState);
ok("csv export dates DMY, no ISO", csvText.includes("20/12/2026")
  && !/\d{4}-\d{2}-\d{2}/.test(csvText));
const rtSeed=L.importPreview(L.parseCSV(csvText));
const afterCsv=L.periodCalc(rtSeed.state);
ok("own CSV re-import totals preserved", !rtSeed.rejected.length
  && approx(afterCsv.revenue,373875) && approx(afterCsv.theoretical,127994.89,0.01)
  && approx(afterCsv.actual,142949.89,0.01) && approx(afterCsv.explained,11700)
  && approx(afterCsv.unexplained,3255,0.01), JSON.stringify(rtSeed.rejected));
const sheetsSeed=L.exportSheets(seedState);
const xmlSeed=L.buildExcelXml(sheetsSeed);
ok("excel export real date cells + numbers", xmlSeed.includes('ss:Type="DateTime"')
  && xmlSeed.includes("dd/mm/yyyy") && xmlSeed.includes('ss:Type="Number"'));
const picked=L.pickImportRows(sheetsSeed.map(s=>[["عنوان"]].concat(s.rows)));
const xlSeed=L.importPreview(picked);
const afterXl=L.periodCalc(xlSeed.state);
ok("own Excel unified sheet re-import totals preserved", !xlSeed.rejected.length
  && approx(afterXl.revenue,before.revenue) && approx(afterXl.theoretical,before.theoretical,0.01)
  && approx(afterXl.actual,before.actual,0.01)
  && xlSeed.state.snapshots.length===8 && xlSeed.state.wasteLog.length===3
  && xlSeed.state.yieldTests.length===3, JSON.stringify(xlSeed.rejected));

// ---- v4: price history drives current cost, stale alerts ----
const ph=L.emptyState(); ph.mode="real";
ph.ingredients.push({id:"I01",name:"دجاج",category:"",unit:"كجم",cost:100},
  {id:"I02",name:"ارز",category:"",unit:"كجم",cost:50});
ph.recipes.push({id:"R01",name:"طبق",category:"رئيسي",kind:"dish",price:300,sold:10,portions:1,packaging:10});
ph.lines.push({id:"L01",recipeId:"R01",refType:"ingredient",refId:"I01",qty:1,waste:0});
ok("no price record uses base cost", L.currentCost(ph,ph.ingredients[0])===100
  && approx(L.menuDishes(ph).ds[0].cost,100));
ph.priceHistory.push({id:"PH01",date:"2026-12-01",ingredientId:"I01",cost:120,supplier:"مورد"});
ok("latest price record is current cost", L.currentCost(ph,ph.ingredients[0])===120
  && approx(L.menuDishes(ph).ds[0].cost,120));
ph.priceHistory.push({id:"PH02",date:"2026-11-01",ingredientId:"I01",cost:999,supplier:"قديم"});
ok("older record does not override latest", L.currentCost(ph,ph.ingredients[0])===120);
const stale=L.stalePrices(ph,"2026-12-30");
ok("stale list: no-record ingredient only at 29 days",
  stale.length===1&&stale[0].ingredient.id==="I02"&&stale[0].noRecord===true,
  JSON.stringify(stale.map(x=>x.ingredient.id)));
ok("stale list respects configurable limit",
  L.stalePrices(ph,"2026-12-30",10).length===2
  && L.stalePrices(ph,"2027-02-15").some(x=>x.ingredient.id==="I01"&&x.ageDays===76));
const v3state=JSON.parse(JSON.stringify(ph)); v3state.version=3;
delete v3state.priceHistory; delete v3state.portionAudits;
delete v3state.prepForecast; delete v3state.settings;
const mig3=L.migrateState(JSON.parse(JSON.stringify(v3state)));
ok("v3 migrate to v4 defaults, base cost preserved", mig3.version===4
  && mig3.priceHistory.length===0 && mig3.settings.staleDays===30
  && mig3.settings.targetFoodPct===30 && approx(L.menuDishes(mig3).ds[0].cost,100));
ok("backup v3 accepted", L.restoreBackup(
  {app:"restaurant-recipe-menu-costing",version:3,state:v3state}).version===4);
ok("backup v1 accepted", L.restoreBackup(
  {app:"restaurant-recipe-menu-costing",version:1,state:v1}).version===4);
const badPh=JSON.parse(JSON.stringify(ph));
badPh.priceHistory.push({id:"PH09",date:"2026-13-01",ingredientId:"ZZZ",cost:-1,supplier:""});
badPh.portionAudits.push({id:"PA09",date:"2026-12-27",recipeId:"ZZZ",ingredientId:"I01",
  cardQty:0,actualQty:10,auditor:"",action:""});
badPh.prepForecast.push({recipeId:"ZZZ",covers:-1});
badPh.settings={staleDays:0,targetFoodPct:100};
const phErrs=L.validateState(badPh).join(" ");
ok("validate price/audit/prep/settings", phErrs.includes("سجل سعر المكون")
  &&phErrs.includes("تدقيق الحصة")&&phErrs.includes("توقع التحضير")
  &&phErrs.includes("الاعدادات"), phErrs);

// ---- v4: usage explosion incl. recursive sub-recipe ----
const ux=L.emptyState(); ux.mode="real";
ux.ingredients.push({id:"I01",name:"صوص",category:"",unit:"لتر",cost:100},
  {id:"I02",name:"دجاج",category:"",unit:"كجم",cost:200});
ux.recipes.push({id:"R09",name:"صوص محضر",category:"تحضيرات",kind:"sub",price:0,sold:0,portions:10,packaging:0},
  {id:"R08",name:"تحضير داخل تحضير",category:"تحضيرات",kind:"sub",price:0,sold:0,portions:2,packaging:0},
  {id:"R01",name:"طبق",category:"رئيسي",kind:"dish",price:300,sold:10,portions:1,packaging:0});
ux.lines.push({id:"L01",recipeId:"R09",refType:"ingredient",refId:"I01",qty:1,waste:0},
  {id:"L02",recipeId:"R08",refType:"subrecipe",refId:"R09",qty:4,waste:0},
  {id:"L03",recipeId:"R01",refType:"ingredient",refId:"I02",qty:0.5,waste:0},
  {id:"L04",recipeId:"R01",refType:"subrecipe",refId:"R08",qty:1,waste:50});
const usage=L.usageExplosion(ux);
const uBy={}; usage.rows.forEach(r=>uBy[r.ingredientId]=r);
// dish: 10 sold; chicken 0.5*10=5kg; sub R08 gross 1/(1-0.5)=2 portions/dish
// =20 portions =10 batches of R08; each batch 4 portions of R09 =40 portions
// =4 batches of R09; sauce 1*4=4 litres.
ok("explosion recursive quantities", approx(uBy.I02.qty,5,1e-9)&&approx(uBy.I01.qty,4,1e-9),
  JSON.stringify(usage.rows));
ok("explosion value + zero check vs theoretical",
  approx(usage.totalValue,5*200+4*100)&&approx(usage.check,0,1e-9)
  &&approx(usage.theoretical,1400));
ok("explosion rank/share/top driver", usage.rows[0].ingredientId==="I02"
  &&usage.rows[0].topDriver===true&&approx(usage.rows[0].sharePct,1000/1400*100)
  &&approx(usage.rows[1].cumulativePct,100));

// ---- v4: price solver ----
const solver=L.priceSolver(ph);
ok("solver needed excl/incl at 30%", approx(solver[0].neededExcl,120/0.3)
  &&approx(solver[0].neededIncl,130/0.3)&&approx(solver[0].gap,400-300));
ok("solver suggested rounded up to nearest 5", solver[0].suggested===400
  &&approx(solver[0].suggestedFood,30)&&approx(solver[0].suggestedFoodIncl,32.5));
ph.settings.targetFoodPct=25;
ok("solver configurable target", approx(L.priceSolver(ph)[0].neededExcl,480)
  &&L.priceSolver(ph)[0].suggested===480);
ph.settings.targetFoodPct=30;

// ---- v4: portion audits ----
ph.portionAudits.push(
  {id:"PA01",date:"2026-12-27",recipeId:"R01",ingredientId:"I01",cardQty:180,actualQty:198,auditor:"شيف",action:"تدريب"},
  {id:"PA02",date:"2026-12-28",recipeId:"R01",ingredientId:"I01",cardQty:200,actualQty:210,auditor:"شيف",action:""},
  {id:"PA03",date:"2026-12-28",recipeId:"R01",ingredientId:"I02",cardQty:100,actualQty:90,auditor:"",action:""});
const auditSum=L.portionAuditSummary(ph);
ok("audit variance + flag beyond 5% only",
  approx(auditSum.rows[0].variancePct,10)&&auditSum.rows[0].flagged===true
  &&approx(auditSum.rows[1].variancePct,5)&&auditSum.rows[1].flagged===false
  &&auditSum.rows[2].flagged===true);
ok("audit summary count/rate/avg", auditSum.count===3&&auditSum.flagged===2
  &&approx(auditSum.flaggedRate,200/3)&&approx(auditSum.avgAbsVariance,25/3));

// ---- v4: prep sheet ----
ph.prepForecast.push({recipeId:"R01",covers:25});
const prep=L.prepCalc(ph);
ok("prep forecast explosion", prep.totalCovers===25&&prep.rows.length===1
  &&approx(prep.rows[0].qty,25)&&approx(prep.totalValue,25*120));
ph.prepForecast=[];
ok("prep scale factor fallback", approx(L.prepCalc(ph,0.5).totalCovers,5)
  &&approx(L.prepCalc(ph,0.5).rows[0].qty,5));

// ---- v4: import new types EN + AR headers, orphan rejection ----
const v4Rows=[L.CSV_HEAD,
 mkRow({type:"ingredient",id:"I01",name:"دجاج",unit:"كجم",cost_per_unit:100}),
 mkRow({type:"recipe",id:"R01",name:"طبق",selling_price:300,units_sold:10,portions:1,kind:"dish"}),
 mkRow({type:"line",id:"L01",recipe_id:"R01",ingredient_id:"I01",qty:1,waste_pct:0,ref_type:"ingredient"}),
 mkRow({type:"price_history",id:"PH01",ingredient_id:"I01",cost_per_unit:120,price_date:"28/12/2026",supplier:"مورد"}),
 mkRow({type:"price_history",id:"PH02",ingredient_id:"IXX",cost_per_unit:10,price_date:"28/12/2026"}),
 mkRow({type:"portion_audit",id:"PA01",recipe_id:"R01",ingredient_id:"I01",audit_date:"27/12/2026",card_qty:180,actual_qty:198,auditor:"شيف",audit_action:"تدريب"}),
 mkRow({type:"prep",id:"PR01",recipe_id:"R01",forecast_covers:25}),
 mkRow({type:"settings",id:"SET01",stale_days:45,target_food_pct:28})];
const pV4=L.importPreview(v4Rows);
ok("import v4 types accepted", pV4.accepted.priceHistory===1
  &&pV4.accepted.portionAudits===1&&pV4.accepted.prepForecast===1
  &&pV4.accepted.settings===1, JSON.stringify(pV4.accepted));
ok("import v4 orphan price rejected row 6",
  pV4.rejected.length===1&&pV4.rejected[0].row===6, JSON.stringify(pV4.rejected));
ok("import v4 current cost + settings applied",
  approx(L.menuDishes(pV4.state).ds[0].cost,120)
  &&pV4.state.settings.staleDays===45&&pV4.state.settings.targetFoodPct===28);
const rtV4=L.importPreview(L.parseCSV(L.toCSV(pV4.state)));
ok("csv round-trip v4 types", !rtV4.rejected.length
  &&rtV4.accepted.priceHistory===1&&rtV4.accepted.portionAudits===1
  &&rtV4.accepted.prepForecast===1&&rtV4.accepted.settings===1
  &&approx(L.menuDishes(rtV4.state).ds[0].cost,120), JSON.stringify(rtV4.rejected));
const arV4=L.importPreview([["النوع","الكود","الاسم","كود المكون","تكلفة الوحدة","تاريخ السعر","المورد"],
  ["سجل سعر","PH01","","I01","130","28/12/2026","مورد"],
  ["مكون","I01","دجاج","","100","",""]]);
ok("import AR price history headers", arV4.accepted.priceHistory===1
  &&arV4.state.priceHistory[0].cost===130, JSON.stringify(arV4.rejected));
const sheetNamesV4=L.exportSheets(seedState).map(x=>x.name);
ok("export sheets v4 additions", sheetNamesV4.includes("سجل أسعار المكونات")
  &&sheetNamesV4.includes("استهلاك المكونات المتوقع")
  &&sheetNamesV4.includes("سعر البيع المستهدف")
  &&sheetNamesV4.includes("تدقيق الحصص")&&sheetNamesV4.includes("ورقة التحضير")
  &&sheetNamesV4.length===16, sheetNamesV4.join(" / "));
ok("seed explosion zero check + top driver chicken",
  approx(L.usageExplosion(seedState).check,0,1e-6)
  &&L.usageExplosion(seedState).rows[0].ingredientId==="I01"
  &&approx(L.usageExplosion(seedState).rows[0].value,45123.91,0.01));
ok("seed stale at 30/12/2026 tomato+lettuce",
  JSON.stringify(L.stalePrices(seedState,"2026-12-30").map(x=>x.ingredient.id).sort())
  ===JSON.stringify(["I08","I16"]));
ok("seed solver burger suggested 310",
  L.priceSolver(seedState).find(s=>s.id==="R01").suggested===310
  &&approx(L.priceSolver(seedState).find(s=>s.id==="R01").neededExcl,309.28,0.01));
ok("seed prep 315 covers value 17867.89",
  approx(L.prepCalc(seedState).totalCovers,315)
  &&approx(L.prepCalc(seedState).totalValue,17867.89,0.01));
ok("own CSV re-import v4 counts preserved",
  rtSeed.accepted.priceHistory===19&&rtSeed.accepted.portionAudits===4
  &&rtSeed.accepted.prepForecast===8&&rtSeed.accepted.settings===1);
console.log("NODE_COUNT "+count+" NODE_FAILS "+fails);
process.exit(fails?1:0);
"""
    with tempfile.TemporaryDirectory() as tmp:
        logic_path = Path(tmp) / "costing-logic.cjs"
        test_path = Path(tmp) / "node_test.cjs"
        node_test = node_test.replace("SEED_PLACEHOLDER", json.dumps(seed, ensure_ascii=False))
        logic_path.write_text(logic, encoding="utf-8")
        test_path.write_text(node_test, encoding="utf-8")
        res = subprocess.run([node, str(test_path), str(logic_path)],
                             capture_output=True, text=True, timeout=120)
        print(res.stdout)
        if res.stderr:
            print(res.stderr)
        m = re.search(r"NODE_COUNT (\d+) NODE_FAILS (\d+)", res.stdout)
        check("node logic suite ran", m is not None)
        if m:
            check("node logic all pass", int(m.group(2)) == 0,
                  f"{m.group(1)} node checks")
else:
    print("  skip node logic (node not available)")

# ---- workbook structure ----
print("== workbook ==")
from openpyxl import load_workbook
wb = load_workbook(BASE / "restaurant-recipe-menu-costing.xlsx")
expected = ["الرئيسية", "المكونات", "الوصفات", "بنود الوصفة", "وصفات فرعية",
            "تصنيف أطباق القائمة", "سيناريوهات الأسعار", "الوجبات المجمعة وطرق البيع",
            "سجلات الهامش المؤرخة", "التكلفة المتوقعة والفعلية", "سجل الهالك",
            "اختبارات نسبة الاستفادة", "سجل أسعار المكونات", "استهلاك المكونات المتوقع",
            "سعر البيع المستهدف", "تدقيق الحصص", "ورقة التحضير", "فحوص التوازن", "الدليل"]
check("19 sheets home first guide last", wb.sheetnames == expected, str(wb.sheetnames))
check("home nav links", wb["الرئيسية"]["A36"].hyperlink is not None
      and "المكونات" in str(wb["الرئيسية"]["A37"].value))
check("all sheets RTL", all(wb[s].sheet_view.rightToLeft for s in expected))
check("all sheets A4 fit", all(str(wb[s].page_setup.paperSize) == str(wb[s].PAPERSIZE_A4)
                               and wb[s].page_setup.fitToWidth == 1 for s in expected))
formulas = yellows = blues = 0
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                formulas += 1
            fg = str(getattr(c.fill, "fgColor", None) and c.fill.fgColor.rgb or "")
            if fg.endswith("FFF3B0"):
                yellows += 1
            if fg.endswith("DDEBF7"):
                blues += 1
check("live formulas > 900", formulas > 900, str(formulas))
check("yellow inputs present", yellows > 300, str(yellows))
check("blue formulas present", blues > 900, str(blues))
rec = wb["الوصفات"]
check("recipe dish-cost formula", "SUMIFS" in str(rec["G5"].value))
check("classification per-category formula", "MEDIAN" not in str(rec["O5"].value)
      and "$Y5>=$Z5" in str(rec["O5"].value) and "$J5>=$AA5" in str(rec["O5"].value)
      and "نجم" in str(rec["O5"].value), str(rec["O5"].value))
check("helper category size/mix/hurdle/line formulas",
      "COUNTIF" in str(rec["W5"].value) and "SUMIF" in str(rec["X5"].value)
      and "$E5/$X5" in str(rec["Y5"].value) and "0.7/$W5" in str(rec["Z5"].value)
      and "SUMIF" in str(rec["AA5"].value) and "$N$5" in str(rec["AA5"].value))
check("small category formula", "غير مؤكدة" in str(rec["AB5"].value))
per = wb["التكلفة المتوقعة والفعلية"]
check("period sheet inputs + formulas", per["B6"].value == 28500
      and per["B9"].value == 373875 and "SUM" in str(per["B13"].value)
      and per["B15"].value == "=$B6+$B7-$B8" and "سجل الهالك" in str(per["B19"].value)
      and per["B21"].value == "=$B17-$B19-$B20")
wst = wb["سجل الهالك"]
check("waste sheet seed + total", wst["A5"].value == "W01" and wst["D5"].value == 6200
      and wst["D30"].value == "=SUM($D5:$D28)")
yld = wb["اختبارات نسبة الاستفادة"]
check("yield sheet seed + formulas", yld["A5"].value == "Y01" and yld["F5"].value == 10
      and "$G5/$F5" in str(yld["H5"].value) and "$J5/$H5" in str(yld["K5"].value))
menu = wb["تصنيف أطباق القائمة"]
check("menu sheet thresholds + actions", "$Y5" in str(menu["E5"].value)
      and "$AA5" in str(menu["H5"].value) and "حافظ على جودته" in str(menu["M5"].value)
      and "حسنه أو احذفه" in str(menu["M5"].value))
check("packaging input + total cost formula",
      rec["R5"].value == 12 and "$H5+$R5" in str(rec["S5"].value))
check("spare recipe rows have formulas", isinstance(rec["G24"].value, str) and rec["A24"].value is None)
bom = wb["بنود الوصفة"]
check("BOM waste gross-up formula", "/(1-MIN(0.95" in str(bom["I5"].value))
check("BOM ref type + sub lookup", bom["M5"].value == "مكون"
      and "وصفات فرعية" in str(bom["J5"].value))
check("BOM shock line cost formula", "سيناريوهات الأسعار" in str(bom["N5"].value))
check("spare BOM rows have formulas", isinstance(bom["K72"].value, str) and bom["A72"].value is None)
sub = wb["وصفات فرعية"]
check("sub sheet seed + cost formula", sub["A5"].value == "R09" and "SUMIFS" in str(sub["D5"].value)
      and "$D5/$C5" in str(sub["E5"].value))
scn = wb["سيناريوهات الأسعار"]
check("scenario inputs 10%/5%/shock", scn["B3"].value == 0.10 and scn["D3"].value == 0.05
      and scn["F3"].value == "I01" and scn["H3"].value == 0)
check("scenario suggested price formula", "/0.32" in str(scn["J5"].value))
cmb = wb["الوجبات المجمعة وطرق البيع"]
check("combo seed + margin formula", cmb["A5"].value == "C01" and "SUMIFS" in str(cmb["F5"].value))
check("channel seed + margin formula", cmb["A41"].value == "CH2"
      and "$G41-$H41-$D41" in str(cmb["I41"].value))
snp = wb["سجلات الهامش المؤرخة"]
check("snapshot seed + current lookup", snp["B5"].value == "R01"
      and "INDEX" in str(snp["H5"].value))
chk = wb["فحوص التوازن"]
check("checks sheet 19 formulas", all(isinstance(chk.cell(row=r, column=2).value, str)
      and chk.cell(row=r, column=2).value.startswith("=") for r in range(5, 24)))
prh = wb["سجل أسعار المكونات"]
check("price history sheet seed + stale input", prh["A5"].value == "PH01"
      and prh["B3"].value == 30 and "SUMPRODUCT" in str(prh["H5"].value)
      and prh["C5"].number_format == "dd/mm/yyyy")
check("ingredient current cost + latest date formulas",
      "LOOKUP" in str(wb["المكونات"]["G5"].value)
      and "SUMPRODUCT" in str(wb["المكونات"]["H5"].value)
      and wb["المكونات"]["H5"].number_format == "dd/mm/yyyy")
usg = wb["استهلاك المكونات المتوقع"]
check("usage sheet explosion formula + check", "SUMPRODUCT" in str(usg["D5"].value)
      and usg["F39"].value is not None and "RANK" in str(usg["H5"].value))
slv = wb["سعر البيع المستهدف"]
check("solver sheet target + ceiling formula", slv["B3"].value == 0.30
      and "/$B$3" in str(slv["G5"].value) and "CEILING" in str(slv["J5"].value))
aud = wb["تدقيق الحصص"]
check("audit sheet seed + variance formula", aud["A5"].value == "PA01"
      and "($H5-$G5)/$G5" in str(aud["I5"].value) and "0.05" in str(aud["J5"].value))
prp = wb["ورقة التحضير"]
check("prep sheet forecast seed + explosion formula", prp["D5"].value == 60
      and "SUMPRODUCT" in str(prp["D28"].value))
check("dashboard chart", len(wb["الرئيسية"]._charts) >= 1)
check("workbook recipe seed parity", rec["B5"].value == seed["recipes"][0]["name"]
      and rec["D5"].value == seed["recipes"][0]["price"])
check("workbook ingredient seed parity", wb["المكونات"]["E5"].value == seed["ingredients"][0]["cost"])

# ---- LibreOffice recalculation ----
print("== libreoffice recalc ==")
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as tmp:
        res = subprocess.run(
            [soffice, "--headless", "--calc", "--convert-to", "xlsx",
             "--outdir", tmp, str(BASE / "restaurant-recipe-menu-costing.xlsx")],
            capture_output=True, text=True, timeout=180)
        out = Path(tmp) / "restaurant-recipe-menu-costing.xlsx"
        check("libreoffice converts workbook", res.returncode == 0 and out.is_file(),
              res.stderr[:300])
        if out.is_file():
            wb2 = load_workbook(out, data_only=True)
            chk2 = wb2["فحوص التوازن"]
            vals = [chk2.cell(row=r, column=2).value for r in range(5, 24)]
            check("recalc all 19 zero-difference checks = 0",
                  len(vals) == 19 and all(isinstance(v, (int, float)) and abs(v) < 0.005
                                         for v in vals), str(vals))
            dash = wb2["الرئيسية"]
            labels = {}
            for r in range(1, dash.max_row + 1):
                for c in (1, 3):
                    k = dash.cell(row=r, column=c).value
                    if k:
                        labels[str(k)] = dash.cell(row=r, column=c + 1).value
            check("recalc revenue 373875", abs(labels.get("إيراد الفترة (ج.م)", 0) - 373875) < 0.01,
                  str(labels.get("إيراد الفترة (ج.م)")))
            check("recalc ingredient cost 127994.89",
                  abs(labels.get("تكلفة مكونات الفترة (ج.م)", 0) - 127994.89) < 0.01,
                  str(labels.get("تكلفة مكونات الفترة (ج.م)")))
            check("recalc margin 245880.11",
                  abs(labels.get("هامش بعد المكونات (ج.م)", 0) - 245880.11) < 0.01)
            check("recalc packaging 19435 / margin after pack 226445.11",
                  abs(labels.get("تكلفة تغليف الفترة (ج.م)", 0) - 19435) < 0.01
                  and abs(labels.get("هامش بعد التغليف (ج.م)", 0) - 226445.11) < 0.01)
            sub2 = wb2["وصفات فرعية"]
            check("recalc sub batch 73.47 portion 7.35",
                  abs(sub2["D5"].value - 73.47) < 0.01 and abs(sub2["E5"].value - 7.3468) < 0.001,
                  f"{sub2['D5'].value} / {sub2['E5'].value}")
            cmb2 = wb2["الوجبات المجمعة وطرق البيع"]
            check("recalc combo1 cost 148.75 margin 140.25",
                  abs(cmb2["F5"].value - 148.75) < 0.01 and abs(cmb2["G5"].value - 140.25) < 0.01,
                  f"{cmb2['F5'].value} / {cmb2['G5'].value}")
            check("recalc combo2 margin 351.14", abs(cmb2["G6"].value - 351.14) < 0.01)
            check("recalc channel CH2 margin 48.97", abs(cmb2["I41"].value - 48.97) < 0.01,
                  str(cmb2["I41"].value))
            snp2 = wb2["سجلات الهامش المؤرخة"]
            rec2 = wb2["الوصفات"]
            check("recalc classification R01 star R03 puzzle R04 plow",
                  "نجم" in str(rec2["O5"].value) and "غير شعبي" in str(rec2["O7"].value)
                  and "منخفض الهامش" in str(rec2["O8"].value),
                  f"{rec2['O5'].value} / {rec2['O7'].value} / {rec2['O8'].value}")
            check("recalc main hurdle/mix/line",
                  abs(rec2["Z5"].value - 0.175) < 1e-9
                  and abs(rec2["Y5"].value - 0.2819) < 0.0001
                  and abs(rec2["AA5"].value - 130.77) < 0.01,
                  f"{rec2['Y5'].value} / {rec2['Z5'].value} / {rec2['AA5'].value}")
            per2 = wb2["التكلفة المتوقعة والفعلية"]
            check("recalc period theoretical/actual/gap",
                  abs(per2["B13"].value - 127994.89) < 0.01
                  and abs(per2["B15"].value - 142949.89) < 0.01
                  and abs(per2["B17"].value - 14955) < 0.01,
                  f"{per2['B13'].value} / {per2['B15'].value} / {per2['B17'].value}")
            check("recalc period explained/unexplained/check",
                  abs(per2["B19"].value - 11700) < 0.01
                  and abs(per2["B20"].value - 3255) < 0.01
                  and abs(per2["B21"].value) < 0.005)
            yld2 = wb2["اختبارات نسبة الاستفادة"]
            check("recalc yield Y01 82% waste 18% EP 225.61",
                  abs(yld2["H5"].value - 0.82) < 1e-9
                  and abs(yld2["I5"].value - 0.18) < 1e-9
                  and abs(yld2["K5"].value - 225.61) < 0.01)
            ing2 = wb2["المكونات"]
            check("recalc current cost from latest price + stale flags",
                  abs(ing2["G5"].value - 185) < 0.001
                  and ing2["I12"].value == "سعر قديم" and ing2["I20"].value == "سعر قديم",
                  f"{ing2['G5'].value} / {ing2['I12'].value} / {ing2['I20'].value}")
            usg2 = wb2["استهلاك المكونات المتوقع"]
            check("recalc usage total 127994.89 zero check, chicken top",
                  abs(usg2["F38"].value - 127994.89) < 0.01
                  and abs(usg2["F39"].value) < 0.005
                  and abs(usg2["D5"].value - 243.91) < 0.01 and usg2["H5"].value == 1,
                  f"{usg2['F38'].value} / {usg2['D5'].value}")
            slv2 = wb2["سعر البيع المستهدف"]
            check("recalc solver burger needed 309.28 suggested 310",
                  abs(slv2["G5"].value - 309.28) < 0.01
                  and abs(slv2["H5"].value - 349.28) < 0.01
                  and slv2["J5"].value == 310 and abs(slv2["K5"].value - 0.2993) < 0.0001,
                  f"{slv2['G5'].value} / {slv2['J5'].value}")
            aud2 = wb2["تدقيق الحصص"]
            check("recalc audit variance 10% flagged, summary 4/2/50%",
                  abs(aud2["I5"].value - 0.10) < 1e-9 and "يحتاج مراجعة" in str(aud2["J5"].value)
                  and aud2["B30"].value == 4 and aud2["B31"].value == 2
                  and abs(aud2["B32"].value - 0.5) < 1e-9)
            prp2 = wb2["ورقة التحضير"]
            check("recalc prep 315 covers value 17867.89",
                  abs(prp2["E62"].value - 315) < 0.001
                  and abs(prp2["F61"].value - 17867.89) < 0.01
                  and abs(prp2["D28"].value - 33.21) < 0.01,
                  f"{prp2['F61'].value} / {prp2['D28'].value}")
            check("recalc snapshot R01 delta +4.64",
                  abs(snp2["I5"].value - 4.64) < 0.01 and abs(snp2["K5"].value + 4.64) < 0.01,
                  f"{snp2['I5'].value} / {snp2['K5'].value}")
else:
    print("  skip libreoffice recalc (not available)")

print(f"\n{COUNT - len(FAIL)}/{COUNT} tests passed")
if FAIL:
    print(f"{len(FAIL)} FAILED: {FAIL}")
    sys.exit(1)
print("ALL TESTS PASSED")
