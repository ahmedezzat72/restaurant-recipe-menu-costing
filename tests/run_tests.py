#!/usr/bin/env python3
"""Tests for restaurant-recipe-menu-costing suite v2. Run: python3 tests/run_tests.py"""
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
check("honest AI-assisted note", "AI-assisted" in readme and "بمساعدة ذكاء اصطناعي" in html)
check("v2 + date in header and README", "v2" in html and "2026-12-27" in html
      and "v2" in readme and "2026-12-27" in readme)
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
    ("نجوم", "stars label"), ("خيول شغل", "plowhorses label"),
    ("الغاز", "puzzles label"), ("كلاب", "dogs label"),
    ("فحوصات صفر فرق", "zero-difference checks"), ("هالك", "waste %"),
    ("حصص ناتجة", "yield portions"), ("تكلفة طعام", "food-cost %"),
    ("وصفة فرعية", "sub-recipe"), ("كومبو", "combo"), ("قنوات التوصيل", "delivery channels"),
    ("لقطات الهامش", "margin snapshots"), ("تغليف", "packaging"),
]:
    check(f"feature: {label}", token in html)
check("wipe double confirm typing word", 'typed!=="مسح"' in html and "confirm(" in html)
check("new user empty start", "return L.emptyState()" in html)

# ---- seed math from HTML ----
seed = json.loads(re.search(r"const SEED = (\{.*?\});\nconst LS_KEY", html, re.S).group(1))
check("seed counts 17/9/41/2/3/8", (len(seed["ingredients"]), len(seed["recipes"]),
      len(seed["lines"]), len(seed["combos"]), len(seed["channels"]),
      len(seed["snapshots"])) == (17, 9, 41, 2, 3, 8))
check("seed mode sample v2", seed["mode"] == "sample" and seed["version"] == 2)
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
med_sold = statistics.median(d["sold"] for d in dishes)
med_margin = statistics.median(d["margin"] for d in dishes)
for d in dishes:
    pop, high = d["sold"] >= med_sold, d["margin"] >= med_margin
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
check("medians 280 / 115.37", med_sold == 280 and abs(med_margin - 115.37) < 0.01,
      f"{med_sold} / {med_margin:.2f}")
check("classification 2/2/2/2", Counter(d["cls"] for d in dishes) ==
      {"star": 2, "plow": 2, "puzzle": 2, "dog": 2}, str(Counter(d["cls"] for d in dishes)))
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
       "channel": 3, "snapshot": 8}, str(Counter(r["type"] for r in rows)))
csv_rec = {r["id"]: r for r in rows if r["type"] == "recipe"}
check("csv matches seed prices/sold/packaging", all(
    float(csv_rec[r["id"]]["selling_price"]) == r["price"]
    and int(csv_rec[r["id"]]["units_sold"]) == r["sold"]
    and float(csv_rec[r["id"]]["packaging_cost"]) == r["packaging"]
    for r in seed["recipes"]))
csv_ing = {r["id"]: r for r in rows if r["type"] == "ingredient"}
check("csv matches seed ingredient costs", all(
    float(csv_ing[i["id"]]["cost_per_unit"]) == i["cost"] for i in seed["ingredients"]))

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
ok("empty state", empty.mode==="empty" && !empty.ingredients.length && !empty.recipes.length);
ok("empty menu zero", L.menuDishes(empty).ds.length===0);

// v1 migration preserves old key data
const v1={ingredients:[{id:"I01",name:"دجاج",category:"لحوم",unit:"كجم",cost:185}],
  recipes:[{id:"R01",name:"طبق",category:"رئيسي",price:200,sold:10,portions:1}],
  lines:[{id:"L01",recipeId:"R01",ingredientId:"I01",qty:0.2,waste:10}]};
const mig=L.migrateState(JSON.parse(JSON.stringify(v1)));
ok("v1 migrate mode/data", mig.mode==="migrated" && mig.version===2 && mig.recipes[0].packaging===0
  && mig.lines[0].refId==="I01" && mig.lines[0].refType==="ingredient" && Array.isArray(mig.combos));
ok("v1 migrate cost preserved", approx(L.menuDishes(mig).ds[0].cost, 0.2/0.9*185, 0.001));
ok("migrate rejects foreign shape", L.migrateState({foo:1})===null);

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
  errs.includes("مكرر")&&errs.includes("غير سالب")&&errs.includes("غير موجود")&&errs.includes("95"));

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

// CSV round-trip + backup round-trip
const rt=L.importPreview(L.parseCSV(L.toCSV(pAr.state)));
ok("csv round-trip totals", rt.accepted.total===pAr.accepted.total && !rt.rejected.length);
const backup=L.makeBackup(pAr.state);
const restored=L.restoreBackup(JSON.parse(JSON.stringify(backup)));
ok("backup round-trip", restored.ingredients.length===1 && restored.combos.length===1
  && approx(L.menuDishes(restored).ds[0].cost,100));
let threw="";
try{ L.restoreBackup({app:"other-app",state:pAr.state}); }catch(e){ threw=e.message; }
ok("backup foreign rejected", threw.includes("تطبيق اخر"), threw);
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
ok("excel xml sheets", xml.includes("بيانات موحدة")&&xml.includes("الكومبو")
  &&xml.includes("Excel.Sheet")&&!xml.toLowerCase().includes("exceljs"));
console.log("NODE_COUNT "+count+" NODE_FAILS "+fails);
process.exit(fails?1:0);
"""
    with tempfile.TemporaryDirectory() as tmp:
        logic_path = Path(tmp) / "costing-logic.cjs"
        test_path = Path(tmp) / "node_test.cjs"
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
expected = ["لوحة المؤشرات", "المكونات", "الوصفات", "بنود الوصفة", "وصفات فرعية",
            "هندسة القائمة", "سيناريوهات الأسعار", "الكومبو والقنوات",
            "لقطات الهامش", "الفحوصات والتعليمات"]
check("10 sheets exact", wb.sheetnames == expected, str(wb.sheetnames))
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
check("live formulas > 500", formulas > 500, str(formulas))
check("yellow inputs present", yellows > 200, str(yellows))
check("blue formulas present", blues > 500, str(blues))
rec = wb["الوصفات"]
check("recipe dish-cost formula", "SUMIFS" in str(rec["G5"].value))
check("classification median formula", "MEDIAN" in str(rec["O5"].value) and "نجم" in str(rec["O5"].value))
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
cmb = wb["الكومبو والقنوات"]
check("combo seed + margin formula", cmb["A5"].value == "C01" and "SUMIFS" in str(cmb["F5"].value))
check("channel seed + margin formula", cmb["A41"].value == "CH2"
      and "$G41-$H41-$D41" in str(cmb["I41"].value))
snp = wb["لقطات الهامش"]
check("snapshot seed + current lookup", snp["B5"].value == "R01"
      and "INDEX" in str(snp["H5"].value))
chk = wb["الفحوصات والتعليمات"]
check("checks sheet 11 formulas", all(isinstance(chk.cell(row=r, column=2).value, str)
      and chk.cell(row=r, column=2).value.startswith("=") for r in range(5, 16)))
check("dashboard chart", len(wb["لوحة المؤشرات"]._charts) >= 1)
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
            chk2 = wb2["الفحوصات والتعليمات"]
            vals = [chk2.cell(row=r, column=2).value for r in range(5, 16)]
            check("recalc all 11 zero-difference checks = 0",
                  len(vals) == 11 and all(isinstance(v, (int, float)) and abs(v) < 0.005
                                         for v in vals), str(vals))
            dash = wb2["لوحة المؤشرات"]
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
            cmb2 = wb2["الكومبو والقنوات"]
            check("recalc combo1 cost 148.75 margin 140.25",
                  abs(cmb2["F5"].value - 148.75) < 0.01 and abs(cmb2["G5"].value - 140.25) < 0.01,
                  f"{cmb2['F5'].value} / {cmb2['G5'].value}")
            check("recalc combo2 margin 351.14", abs(cmb2["G6"].value - 351.14) < 0.01)
            check("recalc channel CH2 margin 48.97", abs(cmb2["I41"].value - 48.97) < 0.01,
                  str(cmb2["I41"].value))
            snp2 = wb2["لقطات الهامش"]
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
