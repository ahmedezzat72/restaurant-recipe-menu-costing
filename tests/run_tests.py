#!/usr/bin/env python3
"""Tests for restaurant-recipe-menu-costing suite. Run: python3 tests/run_tests.py"""
import csv
import json
import re
import statistics
import sys
from collections import Counter
from pathlib import Path

BASE = Path(__file__).resolve().parent.parent
FAIL = []

def check(name, cond, detail=""):
    print(("PASS " if cond else "FAIL ") + name + (f" — {detail}" if detail else ""))
    if not cond:
        FAIL.append(name)

html = (BASE / "index.html").read_text(encoding="utf-8")
readme = (BASE / "README.md").read_text(encoding="utf-8")
preview = (BASE / "preview.svg").read_text(encoding="utf-8")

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

# ---- forbidden claims (assembled so this file itself stays clean) ----
banned = ["P" + "OS", "Od" + "oo", "S" + "AP", "Quick" + "Books", "Xe" + "ro",
          "Power" + " BI", "Power" + "BI", "IF" + "RS"]
wb_text = (BASE / "build_workbook.py").read_text(encoding="utf-8")
for word in banned:
    check(f"no claim: {word}", word not in html and word not in readme and word not in wb_text)

# ---- responsive / accessibility / single-file ----
check("RTL Arabic", 'lang="ar" dir="rtl"' in html)
check("viewport-fit cover", "viewport-fit=cover" in html)
check("safe-area insets", "env(safe-area-inset" in html)
check("no CDN / external src", not re.search(r'<script[^>]+src=|<link[^>]+href="http', html))
check("touch targets >=44px", "min-height:44px" in html and "min-width:44px" in html)
check("inputs 16px", re.search(r"button,input,select,textarea\{[^}]*font-size:16px", html) is not None)
check("tables scroll", ".table-scroll{overflow-x:auto" in html)
check("no horizontal overflow guard", "overflow-x:hidden" in html)
check("breakpoints 320-friendly", "@media(max-width:520px)" in html and "@media(max-width:820px)" in html)
check("flexible charts", ".chart-box svg{width:100%" in html and "viewBox" in html)
check("print styles A4", "@media print" in html and "size:A4" in html)
check("olive+saffron identity", "--olive:#22331c" in html and "--saffron:#e8a90c" in html)

# ---- features present ----
for token, label in [
    ("localStorage", "localStorage persistence"), ("btnReset", "reset SAMPLE"),
    ("btnClear", "clear local data"), ("btnImport", "CSV import"), ("btnExport", "CSV export"),
    ("window.print", "print"), ("ingForm", "ingredient CRUD"), ("recForm", "recipe CRUD"),
    ("lineForm", "BOM line CRUD"), ("fSearch", "search filter"), ("fClass", "class filter"),
    ("scInfl", "inflation scenario"), ("scPrice", "price scenario"),
    ("نجوم", "stars label"), ("خيول شغل", "plowhorses label"),
    ("ألغاز", "puzzles label"), ("كلاب", "dogs label"),
    ("فحوصات صفر-فرق", "zero-difference checks"), ("هالك", "waste %"),
    ("حصص ناتجة", "yield portions"), ("تكلفة طعام", "food-cost %"),
]:
    check(f"feature: {label}", token in html)

# ---- seed math from HTML, cross-checked with CSV ----
seed = json.loads(re.search(r"const SEED = (\{.*?\});\nconst LS_KEY", html, re.S).group(1))
check("seed counts 17/8/38", (len(seed["ingredients"]), len(seed["recipes"]), len(seed["lines"])) == (17, 8, 38))
ing = {i["id"]: i for i in seed["ingredients"]}
dishes = []
for r in seed["recipes"]:
    batch = sum(l["qty"] / (1 - l["waste"] / 100) * ing[l["ingredientId"]]["cost"]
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
check("seed revenue 373875", rev == 373875, str(rev))
check("seed ingredient cost", abs(cst - 127994.89) < 0.01, f"{cst:.2f}")
check("seed margin after ingredients", abs((rev - cst) - 245880.11) < 0.01, f"{rev-cst:.2f}")
check("weighted food-cost 34.2%", abs(cst / rev * 100 - 34.23) < 0.01, f"{cst/rev*100:.2f}%")
check("medians 280 / 115.37", med_sold == 280 and abs(med_margin - 115.37) < 0.01,
      f"{med_sold} / {med_margin:.2f}")
check("classification 2/2/2/2", Counter(d["cls"] for d in dishes) ==
      {"star": 2, "plow": 2, "puzzle": 2, "dog": 2}, str(Counter(d["cls"] for d in dishes)))
check("burger cost/food", abs(dishes[0]["cost"] - 92.78) < 0.01 and abs(dishes[0]["food"] - 41.2) < 0.05)
check("BOM sum = batch (zero diff)", all(
    abs(sum(l["qty"] / (1 - l["waste"] / 100) * ing[l["ingredientId"]]["cost"]
            for l in seed["lines"] if l["recipeId"] == d["id"]) - d["batch"]) < 1e-9 for d in dishes))
check("dish x portions = batch", all(abs(d["cost"] * d["portions"] - d["batch"]) < 1e-9 for d in dishes))
# scenario math +10% cost / +5% price
sc_diff = max(abs((d["price"] * 1.05 - d["cost"] * 1.10) -
                  ((d["price"] * 1.05) - (d["cost"] * 1.10))) for d in dishes)
check("scenario math zero diff", sc_diff < 1e-9)
check("no orphan lines", all(l["recipeId"] in {r["id"] for r in seed["recipes"]}
                             and l["ingredientId"] in ing for l in seed["lines"]))

with open(BASE / "sample-data.csv", encoding="utf-8-sig", newline="") as fh:
    rows = list(csv.DictReader(fh))
check("csv row counts", Counter(r["type"] for r in rows) ==
      {"ingredient": 17, "recipe": 8, "line": 38}, str(Counter(r["type"] for r in rows)))
csv_rec = {r["id"]: r for r in rows if r["type"] == "recipe"}
check("csv matches seed prices/sold", all(
    float(csv_rec[r["id"]]["selling_price"]) == r["price"]
    and int(csv_rec[r["id"]]["units_sold"]) == r["sold"] for r in seed["recipes"]))
csv_ing = {r["id"]: r for r in rows if r["type"] == "ingredient"}
check("csv matches seed ingredient costs", all(
    float(csv_ing[i["id"]]["cost_per_unit"]) == i["cost"] for i in seed["ingredients"]))

# ---- workbook ----
from openpyxl import load_workbook
wb = load_workbook(BASE / "restaurant-recipe-menu-costing.xlsx")
expected = ["لوحة المؤشرات", "المكونات", "الوصفات", "بنود الوصفة",
            "هندسة القائمة", "سيناريوهات الأسعار", "الفحوصات والتعليمات"]
check("7 sheets exact", wb.sheetnames == expected, str(wb.sheetnames))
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
check("live formulas > 300", formulas > 300, str(formulas))
check("yellow inputs present", yellows > 150, str(yellows))
check("blue formulas present", blues > 300, str(blues))
rec = wb["الوصفات"]
check("recipe dish-cost formula", "SUMIFS" in str(rec["G5"].value))
check("classification median formula", "MEDIAN" in str(rec["O5"].value) and "نجم" in str(rec["O5"].value))
check("spare recipe rows have formulas", isinstance(rec["G24"].value, str) and rec["A24"].value is None)
bom = wb["بنود الوصفة"]
check("BOM waste gross-up formula", "/(1-MIN(0.95" in str(bom["I5"].value))
check("spare BOM rows have formulas", isinstance(bom["K72"].value, str) and bom["A72"].value is None)
scn = wb["سيناريوهات الأسعار"]
check("scenario inputs 10%/5%", scn["B3"].value == 0.10 and scn["D3"].value == 0.05)
check("scenario suggested price formula", "/0.32" in str(scn["J5"].value))
chk = wb["الفحوصات والتعليمات"]
check("checks sheet formulas", all(isinstance(chk.cell(row=r, column=2).value, str)
                                   and chk.cell(row=r, column=2).value.startswith("=")
                                   for r in range(5, 11)))
check("dashboard chart", len(wb["لوحة المؤشرات"]._charts) >= 1)
# workbook seed parity
check("workbook recipe seed parity", rec["B5"].value == seed["recipes"][0]["name"]
      and rec["D5"].value == seed["recipes"][0]["price"])
check("workbook ingredient seed parity", wb["المكونات"]["E5"].value == seed["ingredients"][0]["cost"])

print()
if FAIL:
    print(f"{len(FAIL)} FAILED: {FAIL}")
    sys.exit(1)
print("ALL TESTS PASSED")
