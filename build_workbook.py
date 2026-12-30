#!/usr/bin/env python3
"""Build restaurant-recipe-menu-costing.xlsx — version 4 (30/12/2026), Arabic RTL sheets, SAMPLE data.

Home sheet first, guide last. Yellow cells = inputs you may edit.
Blue cells = live formulas (do not type over).
Dish cost = SUM of BOM line costs / portions. Line cost uses waste gross-up:
gross qty = net qty / (1 - waste%). Menu engineering is per category:
popularity hurdle = 70% x (100 / dishes in category) as menu-mix % inside the
category; margin line = sales-weighted average margin inside the category.
Theoretical period cost excludes packaging; labour is not included anywhere.
Version 4 adds dated ingredient price history (latest record is the current
cost, base cost when no record), theoretical ingredient usage explosion,
target food-cost price solver, portion audits and a prep sheet. In this
workbook the usage/prep explosion resolves one sub-recipe level; the web app
resolves sub-recipes recursively.
"""
from pathlib import Path
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, Reference

OUT = Path(__file__).with_name("restaurant-recipe-menu-costing.xlsx")

INGREDIENTS = [
    ("I01", "صدور دجاج", "لحوم ودواجن", "كجم", 185),
    ("I02", "لحم بقري مفروم", "لحوم ودواجن", "كجم", 340),
    ("I03", "أرز بسمتي", "نشويات", "كجم", 58),
    ("I04", "بطاطس", "خضار", "كجم", 22),
    ("I05", "جبن موزاريلا", "ألبان", "كجم", 290),
    ("I06", "دقيق", "نشويات", "كجم", 28),
    ("I07", "زيت قلي", "دهون وصوصات", "لتر", 72),
    ("I08", "طماطم", "خضار", "كجم", 18),
    ("I09", "بصل", "خضار", "كجم", 16),
    ("I10", "خبز برجر", "مخبوزات", "قطعة", 9),
    ("I11", "صوص خاص", "دهون وصوصات", "لتر", 95),
    ("I12", "بيض", "ألبان", "قطعة", 6.5),
    ("I13", "سكر", "حلويات", "كجم", 34),
    ("I14", "شوكولاتة", "حلويات", "كجم", 260),
    ("I15", "كريمة طبخ", "ألبان", "لتر", 110),
    ("I16", "خس", "خضار", "كجم", 30),
    ("I17", "مكرونة", "نشويات", "كجم", 45),
]
RECIPES = [
    ("R01", "برجر لحم كلاسيك", "رئيسي", 225, 420, 1, 12),
    ("R02", "دجاج مقرمش", "رئيسي", 195, 510, 1, 10),
    ("R03", "باستا كريمة بالدجاج", "رئيسي", 210, 180, 1, 9),
    ("R04", "أرز دجاج مشوي", "رئيسي", 165, 380, 1, 8),
    ("R05", "سلطة سيزر بالدجاج", "سلطات", 160, 140, 1, 7),
    ("R06", "بطاطس بالجبن", "جانبي", 95, 460, 1, 6),
    ("R07", "براوني شوكولاتة", "حلو", 85, 95, 1, 5),
    ("R08", "شكشوكة بالجبن", "فطور", 75, 70, 1, 6),
]
# id, recipe, ingredient, net qty, waste %
LINES = [
    ("L01","R01","I02",0.18,5),("L02","R01","I10",1,0),("L03","R01","I05",0.04,2),
    ("L04","R01","I04",0.15,8),("L05","R01","I11",0.03,3),("L06","R01","I16",0.03,10),
    ("L07","R02","I01",0.22,8),("L08","R02","I06",0.06,5),("L09","R02","I07",0.05,10),
    ("L10","R02","I04",0.18,8),("L11","R02","I11",0.04,3),
    ("L12","R03","I01",0.15,8),("L13","R03","I17",0.12,2),("L14","R03","I15",0.12,3),("L15","R03","I05",0.05,2),
    ("L16","R04","I03",0.18,3),("L17","R04","I01",0.18,8),("L18","R04","I09",0.05,12),
    ("L19","R04","I08",0.08,10),("L20","R04","I07",0.02,10),
    ("L21","R05","I01",0.12,8),("L22","R05","I16",0.15,15),("L23","R05","I05",0.03,2),("L24","R05","I11",0.05,3),
    ("L25","R06","I04",0.3,8),("L26","R06","I05",0.08,2),("L27","R06","I11",0.04,3),("L28","R06","I07",0.04,10),
    ("L29","R07","I14",0.06,2),("L30","R07","I13",0.05,1),("L31","R07","I12",1,0),
    ("L32","R07","I06",0.04,5),("L33","R07","I15",0.03,3),
    ("L34","R08","I12",3,0),("L35","R08","I08",0.15,10),("L36","R08","I09",0.06,12),
    ("L37","R08","I05",0.02,2),("L38","R08","I07",0.015,10),
    ("L39","R09","I11",0.5,3),("L40","R09","I15",0.2,3),("L41","R09","I09",0.1,12),
]
# SAMPLE additions (fictional): sub-recipe, combos, channels, margin snapshots
SUBRECIPES = [("R09", "صوص خاص محضر — وصفة فرعية SAMPLE", 10)]
COMBOS = [("C01", "وجبة برجر وبطاطس مجمعة SAMPLE", 289, 120),
          ("C02", "وجبة دجاج عائلية مجمعة SAMPLE", 599, 45)]
COMBO_LINES = [("C01","R01",1),("C01","R06",1),("C02","R02",2),("C02","R06",1),("C02","R07",2)]
CHANNELS = [("CH1", "صالة SAMPLE", 0, 0), ("CH2", "تطبيق توصيل SAMPLE", 25, 15),
            ("CH3", "توصيل خاص SAMPLE", 0, 25)]
# date, dish code, name, price, dish cost, margin, food %
SNAPSHOTS = [
    (date(2026,12,20),"R01","برجر لحم كلاسيك",225,88.14,136.86,39.2),
    (date(2026,12,20),"R02","دجاج مقرمش",195,55.32,139.68,28.4),
    (date(2026,12,20),"R03","باستا كريمة بالدجاج",210,60.87,149.13,29.0),
    (date(2026,12,20),"R04","أرز دجاج مشوي",165,48.51,116.49,29.4),
    (date(2026,12,20),"R05","سلطة سيزر بالدجاج",160,41.04,118.96,25.7),
    (date(2026,12,20),"R06","بطاطس بالجبن",95,36.07,58.93,38.0),
    (date(2026,12,20),"R07","براوني شوكولاتة",85,27.28,57.72,32.1),
    (date(2026,12,20),"R08","شكشوكة بالجبن",75,29.17,45.83,38.9),
]

# v3 SAMPLE period: theoretical 127,994.89 on revenue 373,875; actual is
# theoretical + about 4% of revenue; waste log explains 11,700 of the gap.
PERIOD = ("فترة SAMPLE اربعة اسابيع", 28500, 148000, 33550.11, 373875)
WASTE_LOG = [
    ("W01", date(2026,12,22), "هالك تالف", 6200, "شيف SAMPLE", "خضار ودجاج تالف مسجل SAMPLE"),
    ("W02", date(2026,12,24), "تحضير زائد", 3100, "مطبخ SAMPLE", "تحضير أكثر من الطلب SAMPLE"),
    ("W03", date(2026,12,26), "وجبات موظفين وضيافة", 2400, "إدارة SAMPLE", "وجبات مسجلة SAMPLE"),
]
WASTE_REASONS = ["هالك تالف", "تحضير زائد", "وجبات موظفين وضيافة",
                 "مرتجع غير مسجل", "استلام ناقص", "اخرى"]
YIELD_TESTS = [
    ("Y01", date(2026,12,21), "I01", 10, 8.2, "شيف SAMPLE"),
    ("Y02", date(2026,12,23), "I04", 20, 17.6, "مطبخ SAMPLE"),
    ("Y03", date(2026,12,25), "I16", 5, 4.25, "شيف SAMPLE"),
]

# v4 SAMPLE additions: latest price per ingredient equals its base cost, so
# every v3 total is unchanged. Tomato and lettuce prices are intentionally
# old so the stale-price alert shows. Dates are real date cells.
PRICE_HISTORY = [
    ("PH01", "I01", date(2026,12,1), 175, "مورد دواجن SAMPLE"),
    ("PH02", "I02", date(2026,12,5), 320, "مورد لحوم SAMPLE"),
] + [
    (f"PH{n+3:02d}", code, date(2026,11,15) if code == "I08"
     else date(2026,11,20) if code == "I16" else date(2026,12,28),
     cost, "مورد SAMPLE")
    for n, (code, _name, _cat, _unit, cost) in enumerate(INGREDIENTS)
]
PORTION_AUDITS = [
    ("PA01", date(2026,12,27), "R01", "I02", 180, 198, "شيف SAMPLE", "اعادة تدريب على استخدام الميزان SAMPLE"),
    ("PA02", date(2026,12,28), "R02", "I01", 220, 231, "شيف SAMPLE", "متابعة في التدقيق القادم SAMPLE"),
    ("PA03", date(2026,12,28), "R06", "I05", 80, 72, "مطبخ SAMPLE", "مراجعة حجم الحصة مع الشيف SAMPLE"),
    ("PA04", date(2026,12,29), "R04", "I03", 180, 185, "مطبخ SAMPLE", "لا اجراء، داخل الحد SAMPLE"),
]
PREP_FORECAST = [("R01",60),("R02",70),("R03",25),("R04",50),
                 ("R05",20),("R06",65),("R07",15),("R08",10)]
STALE_DAYS = 30
TARGET_FOOD_PCT = 0.30

OLIVE = "22331C"; OLIVE2 = "49662F"; SAFFRON = "E8A90C"; CREAM = "FFF8E8"
YELLOW = PatternFill("solid", fgColor="FFF3B0")   # input
BLUE = PatternFill("solid", fgColor="DDEBF7")     # formula
HEAD_FILL = PatternFill("solid", fgColor=OLIVE)
TITLE_FILL = PatternFill("solid", fgColor=OLIVE)
ACCENT_FILL = PatternFill("solid", fgColor=SAFFRON)
thin = Side(style="thin", color="D9C99E")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
MONEY = '#,##0.00'; MONEY0 = '#,##0'; PCT = '0.0%'; QTY = '0.0000;-0.0000;""'; DATEFMT = 'dd/mm/yyyy'

wb = Workbook()

def setup(ws, title, subtitle, widths, landscape=True):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddHeader.center.text = "تكلفة الوصفات وتصنيف أطباق القائمة — SAMPLE"
    ws.oddFooter.center.text = "صفحة &P من &N"
    ws.print_title_rows = "1:4"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    last = get_column_letter(len(widths))
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]; c.value = title
    c.font = Font(name="Calibri", size=16, bold=True, color=CREAM)
    c.fill = TITLE_FILL; c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]; c.value = subtitle + " | الإصدار 4 بتاريخ 30/12/2026"
    c.font = Font(name="Calibri", size=11, bold=True, color=OLIVE)
    c.fill = ACCENT_FILL; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 26
    ws.merge_cells(f"A3:{last}3")
    c = ws["A3"]; c.value = "الأصفر للإدخال الذي تعدله بنفسك، والأزرق للمعادلات الحية فلا تكتب فوقه، وكل البيانات SAMPLE تجريبية خيالية، والتواريخ بصيغة يوم/شهر/سنة"
    c.font = Font(name="Calibri", size=10, italic=True, color="554A2E")
    c.alignment = Alignment(horizontal="center", vertical="center")
    return ws

def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = Font(name="Calibri", size=11, bold=True, color=CREAM)
        c.fill = HEAD_FILL; c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 38
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(headers))}{row}"

def put(ws, row, col, value, fill=None, fmt=None, bold=False, align="center"):
    c = ws.cell(row=row, column=col, value=value)
    c.font = Font(name="Calibri", size=11, bold=bold, color="26301F")
    c.border = BORDER
    c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    if fill: c.fill = fill
    if fmt: c.number_format = fmt
    return c

REC = "'الوصفات'"; ING = "'المكونات'"; BOM = "'بنود الوصفة'"; SCN = "'سيناريوهات الأسعار'"
SUB = "'وصفات فرعية'"; CMB = "'الوجبات المجمعة وطرق البيع'"; SNP = "'سجلات الهامش المؤرخة'"
PER = "'التكلفة المتوقعة والفعلية'"; WST = "'سجل الهالك'"; YLD = "'اختبارات نسبة الاستفادة'"
PRH = "'سجل أسعار المكونات'"; USG = "'استهلاك المكونات المتوقع'"; SLV = "'سعر البيع المستهدف'"
AUD = "'تدقيق الحصص'"; PRP = "'ورقة التحضير'"
R_FIRST, R_LAST = 5, 24          # recipes incl. spare rows
I_FIRST, I_LAST = 5, 36          # ingredients incl. spare rows
B_FIRST, B_LAST = 5, 72          # BOM lines incl. spare rows

# ---------------------------------------------------------------- 1 dashboard
ws = wb.active; ws.title = "الرئيسية"
setup(ws, "الرئيسية — تكلفة الوصفات وتصنيف أطباق القائمة (SAMPLE)",
      "ابدأ من هنا: كل رقم معادلة حية، وروابط الأوراق عمل أسفل اللوحة، والدليل اخر ورقة عمل",
      [34, 22, 34, 22, 30])
kpis = [
    ("عدد الأطباق", f"=COUNTA({REC}!A{R_FIRST}:A{R_LAST})", MONEY0),
    ("عدد المكونات", f"=COUNTA({ING}!A{I_FIRST}:A{I_LAST})", MONEY0),
    ("إيراد الفترة (ج.م)", f"=SUM({REC}!L{R_FIRST}:L{R_LAST})", MONEY),
    ("تكلفة مكونات الفترة (ج.م)", f"=SUM({REC}!M{R_FIRST}:M{R_LAST})", MONEY),
    ("هامش بعد المكونات (ج.م)", f"=SUM({REC}!N{R_FIRST}:N{R_LAST})", MONEY),
    ("تكلفة طعام مرجحة", f"=IF(SUM({REC}!L{R_FIRST}:L{R_LAST})=0,\"\",SUM({REC}!M{R_FIRST}:M{R_LAST})/SUM({REC}!L{R_FIRST}:L{R_LAST}))", PCT),
    ("أطباق فئات صغيرة النتيجة غير مؤكدة", f"=COUNTIF({REC}!W{R_FIRST}:W{R_LAST},\"<3\")", MONEY0),
    ("الفرق بين الفعلية والمتوقعة (ج.م)", f"={PER}!B17", MONEY),
    ("الجزء غير الموضح من الفرق (ج.م)", f"={PER}!B20", MONEY),
    ("اختبارات عائد مسجلة", f"=COUNTA({YLD}!A5:A20)", MONEY0),
    ("أطباق نجم: شعبية وعالية الهامش", f"=COUNTIF({REC}!O{R_FIRST}:O{R_LAST},\"*نجم*\")", MONEY0),
    ("أطباق شعبية منخفضة الهامش", f"=COUNTIF({REC}!O{R_FIRST}:O{R_LAST},\"*منخفض الهامش*\")", MONEY0),
    ("أطباق غير شعبية عالية الهامش", f"=COUNTIF({REC}!O{R_FIRST}:O{R_LAST},\"*غير شعبي*\")", MONEY0),
    ("أطباق ضعيفة الأداء", f"=COUNTIF({REC}!O{R_FIRST}:O{R_LAST},\"*ضعيف الأداء*\")", MONEY0),
    ("الأعلى ربح فترة", f"=IFERROR(INDEX({REC}!B{R_FIRST}:B{R_LAST},MATCH(MAX({REC}!N{R_FIRST}:N{R_LAST}),{REC}!N{R_FIRST}:N{R_LAST},0)),\"\")", None),
    ("أعلى ربح فترة (ج.م)", f"=MAX({REC}!N{R_FIRST}:N{R_LAST})", MONEY),
    ("تكلفة تغليف الفترة (ج.م)", f"=SUM({REC}!U{R_FIRST}:U{R_LAST})", MONEY),
    ("هامش بعد التغليف (ج.م)", f"=SUM({REC}!N{R_FIRST}:N{R_LAST})-SUM({REC}!U{R_FIRST}:U{R_LAST})", MONEY),
    ("وصفات فرعية", f"=COUNTA({SUB}!A5:A16)", MONEY0),
    ("وجبة مجمعة / طرق بيع وتوصيل / سجلات هامش", f"=COUNTA({CMB}!A5:A12)&\" / \"&COUNTA({CMB}!A40:A47)&\" / \"&COUNTA({SNP}!A5:A28)", None),
    ("مكونات سعرها قديم أو بلا سجل سعر", f"=COUNTIF({ING}!I{I_FIRST}:I{I_LAST},\"سعر قديم\")+COUNTIF({ING}!I{I_FIRST}:I{I_LAST},\"بلا سجل سعر\")", MONEY0),
    ("تدقيقات حصص تجاوزت 5%", f"=COUNTIF({AUD}!J5:J28,\"*يحتاج مراجعة*\")", MONEY0),
]
header_row(ws, 4, ["المؤشر", "القيمة", "المؤشر", "القيمة", "ملاحظة"])
notes = ["الهامش بعد المكونات فقط —", "بدون اجور وايجار وطاقة.", "",
         "التصنيف داخل كل فئة:", "حد شعبية وخط هامش مرجح.", "",
         "التكلفة المتوقعة دون تغليف، والفعلية", "من المخزون والمشتريات.", "",
         "عدل الأصفر في الأوراق عمل", "التالية وستتحدث اللوحة.", "",
         "راجع ورقة عمل الفحوصات قبل", "اعتماد أي رقم.", "", "", ""]
for i in range(0, len(kpis), 2):
    r = 5 + i // 2
    put(ws, r, 1, kpis[i][0], align="right", bold=True)
    put(ws, r, 2, kpis[i][1], fill=BLUE, fmt=kpis[i][2], bold=True)
    if i + 1 < len(kpis):
        put(ws, r, 3, kpis[i + 1][0], align="right", bold=True)
        put(ws, r, 4, kpis[i + 1][1], fill=BLUE, fmt=kpis[i + 1][2], bold=True)
    put(ws, r, 5, notes[i // 2] if i // 2 < len(notes) else "", align="right")
chart = BarChart(); chart.type = "col"; chart.style = 10
chart.title = "نسبة تكلفة الطعام لكل طبق"; chart.y_axis.number_format = '0%'
chart.height, chart.width = 8.5, 17
data = None  # chart data is added after recipes sheet exists (see end)
ws2_ref = None
# chart data is added after recipes sheet exists (see end)

# ---------------------------------------------------------------- 2 ingredients
ws = wb.create_sheet("المكونات")
setup(ws, "المكونات وتكلفة الوحدة (SAMPLE)",
      "التكلفة الحالية من أحدث سجل سعر مؤرخ، وبلا سجل سعر تستخدم التكلفة الأساسية — الصفوف الفارغة أسفل الجدول للإضافة",
      [12, 26, 18, 12, 18, 14, 18, 16, 16])
header_row(ws, 4, ["الكود", "المكون", "الفئة", "الوحدة", "تكلفة الوحدة الأساسية (ج.م)", "بنود تستخدمه",
                   "التكلفة الحالية (ج.م)", "تاريخ أحدث سعر", "حالة السعر"])
for idx in range(I_FIRST, I_LAST + 1):
    seed = INGREDIENTS[idx - I_FIRST] if idx - I_FIRST < len(INGREDIENTS) else (None,) * 5
    for col, val in enumerate(seed, 1):
        put(ws, idx, col, val, fill=YELLOW, fmt=MONEY if col == 5 else None,
            align="right" if col in (2, 3) else "center")
    put(ws, idx, 6, f'=IF($A{idx}="","",COUNTIF({BOM}!$D${B_FIRST}:$D${B_LAST},$A{idx}))', fill=BLUE, fmt=MONEY0)
    put(ws, idx, 8, f'=IF($A{idx}="","",IF(SUMPRODUCT(MAX(({PRH}!$B$5:$B$44=$A{idx})*{PRH}!$C$5:$C$44))=0,"",'
        f'SUMPRODUCT(MAX(({PRH}!$B$5:$B$44=$A{idx})*{PRH}!$C$5:$C$44))))', fill=BLUE, fmt=DATEFMT)
    put(ws, idx, 7, f'=IF($A{idx}="","",IF($H{idx}="",$E{idx},'
        f'LOOKUP(2,1/(({PRH}!$B$5:$B$44=$A{idx})*({PRH}!$C$5:$C$44=$H{idx})),{PRH}!$D$5:$D$44)))',
        fill=BLUE, fmt=MONEY, bold=True)
    put(ws, idx, 9, f'=IF($A{idx}="","",IF($H{idx}="","بلا سجل سعر",'
        f'IF(TODAY()-$H{idx}>{PRH}!$B$3,"سعر قديم","محدث")))', fill=BLUE)
dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                    prompt="تكلفة الوحدة لا تكون سالبة", showErrorMessage=True)
ws.add_data_validation(dv); dv.add(f"E{I_FIRST}:E{I_LAST}")

# ---------------------------------------------------------------- 3 recipes
ws = wb.create_sheet("الوصفات")
setup(ws, "الوصفات: تكلفة الطبق والهامش والتصنيف (SAMPLE)",
      "التصنيف داخل كل فئة: حد شعبية 70% من الحصة المتساوية وخط هامش مرجح بالمبيعات — الأجور غير داخلة",
      [10, 26, 14, 13, 13, 11, 15, 14, 13, 13, 11, 15, 16, 15, 16, 13, 13, 13, 14, 15, 15, 12,
       13, 14, 13, 13, 16, 16])
header_row(ws, 4, ["الكود", "الطبق", "الفئة", "سعر البيع", "الوحدات المباعة", "عدد الحصص الناتجة",
                   "تكلفة الدفعة", "تكلفة الطبق", "تكلفة طعام %", "هامش الطبق", "نسبة الهامش %",
                   "إيراد الفترة", "مكونات الفترة", "ربح الفترة", "التصنيف", "فحص حصص", "|فحص|",
                   "تغليف للطبق", "التكلفة شاملة التغليف", "هامش بعد التغليف", "تغليف الفترة", "فحص تغليف",
                   "أطباق الفئة", "مبيعات الفئة", "حصة الفئة", "حد الشعبية",
                   "خط الهامش المرجح", "فئة صغيرة؟"])
for idx in range(R_FIRST, R_LAST + 1):
    seed = RECIPES[idx - R_FIRST] if idx - R_FIRST < len(RECIPES) else (None,) * 7
    for col, val in enumerate(seed[:6], 1):
        fmt = MONEY if col == 4 else (MONEY0 if col in (5, 6) else None)
        put(ws, idx, col, val, fill=YELLOW, fmt=fmt, align="right" if col in (2, 3) else "center")
    put(ws, idx, 18, seed[6], fill=YELLOW, fmt=MONEY)
    formulas = {
        7:  (f'=IF($A{idx}="","",SUMIFS({BOM}!$K${B_FIRST}:$K${B_LAST},{BOM}!$B${B_FIRST}:$B${B_LAST},$A{idx}))', MONEY),
        8:  (f'=IF($A{idx}="","",IF($F{idx}<=0,"",$G{idx}/$F{idx}))', MONEY),
        9:  (f'=IF(OR($A{idx}="",$D{idx}<=0),"",$H{idx}/$D{idx})', PCT),
        10: (f'=IF($A{idx}="","",$D{idx}-$H{idx})', MONEY),
        11: (f'=IF(OR($A{idx}="",$D{idx}<=0),"",$J{idx}/$D{idx})', PCT),
        12: (f'=IF($A{idx}="","",$D{idx}*$E{idx})', MONEY),
        13: (f'=IF($A{idx}="","",$H{idx}*$E{idx})', MONEY),
        14: (f'=IF($A{idx}="","",$J{idx}*$E{idx})', MONEY),
        15: (f'=IF($A{idx}="","",IF(AND($Y{idx}>=$Z{idx},$J{idx}>=$AA{idx}),"نجم: شعبي وعالي الهامش",'
             f'IF($Y{idx}>=$Z{idx},"شعبي منخفض الهامش",IF($J{idx}>=$AA{idx},"غير شعبي عالي الهامش","ضعيف الأداء"))))', None),
        23: (f'=IF($A{idx}="","",COUNTIF($C${R_FIRST}:$C${R_LAST},$C{idx}))', MONEY0),
        24: (f'=IF($A{idx}="","",SUMIF($C${R_FIRST}:$C${R_LAST},$C{idx},$E${R_FIRST}:$E${R_LAST}))', MONEY0),
        25: (f'=IF($A{idx}="","",IF($X{idx}=0,0,$E{idx}/$X{idx}))', PCT),
        26: (f'=IF($A{idx}="","",0.7/$W{idx})', PCT),
        27: (f'=IF($A{idx}="","",IF($X{idx}>0,SUMIF($C${R_FIRST}:$C${R_LAST},$C{idx},$N${R_FIRST}:$N${R_LAST})/$X{idx},'
             f'AVERAGEIF($C${R_FIRST}:$C${R_LAST},$C{idx},$J${R_FIRST}:$J${R_LAST})))', MONEY),
        28: (f'=IF($A{idx}="","",IF($W{idx}<3,"نعم، النتيجة غير مؤكدة لقلة عدد الأطباق","لا"))', None),
        16: (f'=IF($A{idx}="","",$H{idx}*$F{idx}-$G{idx})', '0.0000'),
        17: (f'=IF($A{idx}="","",ABS($P{idx}))', '0.0000'),
        19: (f'=IF($A{idx}="","",$H{idx}+$R{idx})', MONEY),
        20: (f'=IF($A{idx}="","",$D{idx}-$S{idx})', MONEY),
        21: (f'=IF($A{idx}="","",$R{idx}*$E{idx})', MONEY),
        22: (f'=IF($A{idx}="","",ABS($T{idx}-($J{idx}-$R{idx})))', '0.0000'),
    }
    for col, (f, fmt) in formulas.items():
        put(ws, idx, col, f, fill=BLUE, fmt=fmt, bold=(col in (8, 10, 15)))
dv = DataValidation(type="decimal", operator="greaterThan", formula1="0", showErrorMessage=True,
                    prompt="سعر البيع والحصص أكبر من صفر")
ws.add_data_validation(dv); dv.add(f"D{R_FIRST}:D{R_LAST}"); dv.add(f"F{R_FIRST}:F{R_LAST}")

# ---------------------------------------------------------------- 4 BOM lines
ws = wb.create_sheet("بنود الوصفة")
setup(ws, "بنود الوصفة BOM: كمية صافية + هالك = تكلفة بند (SAMPLE)",
      "الكمية الإجمالية = الصافية ÷ (1 − الهالك) • تكلفة البند = الإجمالية × تكلفة وحدة المكون",
      [10, 11, 24, 11, 24, 10, 14, 11, 15, 15, 15, 12, 16, 17, 14, 14, 14, 14])
header_row(ws, 4, ["كود البند", "كود الوصفة", "الوصفة", "كود المكون", "المكون", "الوحدة",
                   "كمية صافية", "هالك %", "كمية إجمالية", "تكلفة الوحدة الحالية", "تكلفة البند", "فحص يتيم",
                   "نوع المرجع", "تكلفة بعد زيادة مفاجئة في سعر مكون",
                   "عامل فترة الطبق", "عامل تحضير الطبق", "دفعات فرعية فترة", "دفعات فرعية تحضير"])
for idx in range(B_FIRST, B_LAST + 1):
    seed = LINES[idx - B_FIRST] if idx - B_FIRST < len(LINES) else None
    vals = {1: seed[0] if seed else None, 2: seed[1] if seed else None,
            4: seed[2] if seed else None, 7: seed[3] if seed else None,
            8: (seed[4] / 100) if seed else None}
    for col in (1, 2, 4, 7, 8):
        fmt = QTY if col == 7 else (PCT if col == 8 else None)
        put(ws, idx, col, vals[col], fill=YELLOW, fmt=fmt)
    put(ws, idx, 13, "مكون" if seed else None, fill=YELLOW)
    formulas = {
        3:  (f'=IF($B{idx}="","",IFERROR(INDEX({REC}!$B${R_FIRST}:$B${R_LAST},MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),IFERROR(INDEX({SUB}!$B$5:$B$16,MATCH($B{idx},{SUB}!$A$5:$A$16,0)),"غير موجودة")))', None),
        5:  (f'=IF($D{idx}="","",IF($M{idx}="وصفة فرعية",IFERROR(INDEX({SUB}!$B$5:$B$16,MATCH($D{idx},{SUB}!$A$5:$A$16,0)),"غير موجودة"),IFERROR(INDEX({ING}!$B${I_FIRST}:$B${I_LAST},MATCH($D{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),"غير موجود")))', None),
        6:  (f'=IF($D{idx}="","",IF($M{idx}="وصفة فرعية","حصة",IFERROR(INDEX({ING}!$D${I_FIRST}:$D${I_LAST},MATCH($D{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),"")))', None),
        9:  (f'=IF(OR($A{idx}="",$G{idx}=""),0,$G{idx}/(1-MIN(0.95,MAX(0,$H{idx}))))', QTY),
        10: (f'=IF($D{idx}="","",IF($M{idx}="وصفة فرعية",IFERROR(INDEX({SUB}!$E$5:$E$16,MATCH($D{idx},{SUB}!$A$5:$A$16,0)),0),IFERROR(INDEX({ING}!$G${I_FIRST}:$G${I_LAST},MATCH($D{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),0)))', MONEY),
        11: (f'=IF($A{idx}="","",$I{idx}*$J{idx})', MONEY),
        12: (f'=IF($A{idx}="","",IF(OR(AND(ISNA(MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),'
             f'ISNA(MATCH($B{idx},{SUB}!$A$5:$A$16,0))),'
             f'IF($M{idx}="وصفة فرعية",ISNA(MATCH($D{idx},{SUB}!$A$5:$A$16,0)),'
             f'ISNA(MATCH($D{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)))),1,0))', MONEY0),
        14: (f'=IF($A{idx}="","",$K{idx}*(1+IF(AND($M{idx}="مكون",$D{idx}={SCN}!$F$3),{SCN}!$H$3,0)))', MONEY),
    }
    for col, (f, fmt) in formulas.items():
        put(ws, idx, col, f, fill=BLUE, fmt=fmt, bold=(col == 11),
            align="right" if col in (3, 5) else "center")
    # explosion factors: dish factor = sold (or forecast covers) / portions;
    # sub factor = batches of the sub-recipe consumed, one sub level here.
    put(ws, idx, 15, f'=IF($A{idx}="",0,IFERROR(INDEX({REC}!$E${R_FIRST}:$E${R_LAST},MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0))'
        f'/INDEX({REC}!$F${R_FIRST}:$F${R_LAST},MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),0))', fill=BLUE, fmt=QTY)
    put(ws, idx, 16, f'=IF($A{idx}="",0,IFERROR(INDEX({PRP}!$E$5:$E$24,MATCH($B{idx},{PRP}!$A$5:$A$24,0))'
        f'/INDEX({REC}!$F${R_FIRST}:$F${R_LAST},MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),0))', fill=BLUE, fmt=QTY)
    put(ws, idx, 17, f'=IF($A{idx}="",0,IFERROR(INDEX({SUB}!$I$5:$I$16,MATCH($B{idx},{SUB}!$A$5:$A$16,0)),0))', fill=BLUE, fmt=QTY)
    put(ws, idx, 18, f'=IF($A{idx}="",0,IFERROR(INDEX({SUB}!$K$5:$K$16,MATCH($B{idx},{SUB}!$A$5:$A$16,0)),0))', fill=BLUE, fmt=QTY)
dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="0.95",
                    showErrorMessage=True, prompt="الهالك بين 0% و95%")
ws.add_data_validation(dv); dv.add(f"H{B_FIRST}:H{B_LAST}")
dv = DataValidation(type="list", formula1='"مكون,وصفة فرعية"', showErrorMessage=True,
                    prompt="نوع المرجع: مكون أو وصفة فرعية")
ws.add_data_validation(dv); dv.add(f"M{B_FIRST}:M{B_LAST}")

# ---------------------------------------------------------------- 5 sub-recipes
ws = wb.create_sheet("وصفات فرعية")
setup(ws, "وصفات فرعية (تحضيرات) وتكلفة الحصة (SAMPLE)",
      "بنودها في ورقة عمل بنود الوصفة بكودها — وتكلفة الحصة تدخل كبند في أي طبق بنوع مرجع: وصفة فرعية",
      [12, 38, 14, 16, 16, 14, 14, 18, 16, 18, 16])
header_row(ws, 4, ["الكود", "الوصفة الفرعية", "عدد الحصص الناتجة", "تكلفة الدفعة", "تكلفة الحصة", "عدد البنود", "فحص دفعة",
                   "حصص مستهلكة في الفترة", "دفعات الفترة", "حصص مستهلكة في التحضير", "دفعات التحضير"])
for idx in range(5, 17):
    seed = SUBRECIPES[idx - 5] if idx - 5 < len(SUBRECIPES) else (None, None, None)
    put(ws, idx, 1, seed[0], fill=YELLOW)
    put(ws, idx, 2, seed[1], fill=YELLOW, align="right")
    put(ws, idx, 3, seed[2], fill=YELLOW, fmt=QTY)
    put(ws, idx, 4, f'=IF($A{idx}="","",SUMIFS({BOM}!$K${B_FIRST}:$K${B_LAST},{BOM}!$B${B_FIRST}:$B${B_LAST},$A{idx}))', fill=BLUE, fmt=MONEY)
    put(ws, idx, 5, f'=IF(OR($A{idx}="",$C{idx}<=0),"",$D{idx}/$C{idx})', fill=BLUE, fmt=MONEY, bold=True)
    put(ws, idx, 6, f'=IF($A{idx}="","",COUNTIF({BOM}!$B${B_FIRST}:$B${B_LAST},$A{idx}))', fill=BLUE, fmt=MONEY0)
    put(ws, idx, 7, f'=IF($A{idx}="","",ABS($E{idx}*$C{idx}-$D{idx}))', fill=BLUE, fmt='0.0000')
    put(ws, idx, 8, f'=IF($A{idx}="","",SUMPRODUCT(({BOM}!$D${B_FIRST}:$D${B_LAST}=$A{idx})'
        f'*({BOM}!$M${B_FIRST}:$M${B_LAST}="وصفة فرعية")*{BOM}!$I${B_FIRST}:$I${B_LAST}*{BOM}!$O${B_FIRST}:$O${B_LAST}))',
        fill=BLUE, fmt=QTY)
    put(ws, idx, 9, f'=IF(OR($A{idx}="",$C{idx}<=0),"",$H{idx}/$C{idx})', fill=BLUE, fmt=QTY)
    put(ws, idx, 10, f'=IF($A{idx}="","",SUMPRODUCT(({BOM}!$D${B_FIRST}:$D${B_LAST}=$A{idx})'
        f'*({BOM}!$M${B_FIRST}:$M${B_LAST}="وصفة فرعية")*{BOM}!$I${B_FIRST}:$I${B_LAST}*{BOM}!$P${B_FIRST}:$P${B_LAST}))',
        fill=BLUE, fmt=QTY)
    put(ws, idx, 11, f'=IF(OR($A{idx}="",$C{idx}<=0),"",$J{idx}/$C{idx})', fill=BLUE, fmt=QTY)

# ---------------------------------------------------------------- 6 menu engineering
ws = wb.create_sheet("تصنيف أطباق القائمة")
setup(ws, "تصنيف أطباق القائمة حسب الشعبية والهامش (SAMPLE)",
      "داخل كل فئة: حد شعبية 70% من الحصة المتساوية وخط هامش مرجح — فترة 4 إلى 12 اسبوعا، والأجور غير داخلة",
      [10, 26, 14, 13, 13, 13, 14, 16, 13, 16, 12, 16, 52])
header_row(ws, 4, ["الكود", "الطبق", "الفئة", "الوحدات المباعة", "حصة الفئة", "حد الشعبية",
                   "هامش الطبق", "خط الهامش المرجح", "تكلفة طعام %", "التصنيف",
                   "أطباق الفئة", "فئة صغيرة؟", "الإجراء"])
for n, idx in enumerate(range(R_FIRST, R_LAST + 1)):
    r = idx
    put(ws, r, 1, f'=IF({REC}!$A{idx}="","",{REC}!$A{idx})', fill=BLUE)
    put(ws, r, 2, f'=IF($A{r}="","",{REC}!$B{idx})', fill=BLUE, align="right", bold=True)
    put(ws, r, 3, f'=IF($A{r}="","",{REC}!$C{idx})', fill=BLUE, align="right")
    put(ws, r, 4, f'=IF($A{r}="","",{REC}!$E{idx})', fill=BLUE, fmt=MONEY0)
    put(ws, r, 5, f'=IF($A{r}="","",{REC}!$Y{idx})', fill=BLUE, fmt=PCT)
    put(ws, r, 6, f'=IF($A{r}="","",{REC}!$Z{idx})', fill=BLUE, fmt=PCT)
    put(ws, r, 7, f'=IF($A{r}="","",{REC}!$J{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 8, f'=IF($A{r}="","",{REC}!$AA{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 9, f'=IF($A{r}="","",{REC}!$I{idx})', fill=BLUE, fmt=PCT)
    put(ws, r, 10, f'=IF($A{r}="","",{REC}!$O{idx})', fill=BLUE, bold=True)
    put(ws, r, 11, f'=IF($A{r}="","",{REC}!$W{idx})', fill=BLUE, fmt=MONEY0)
    put(ws, r, 12, f'=IF($A{r}="","",{REC}!$AB{idx})', fill=BLUE)
    put(ws, r, 13, f'=IF($A{r}="","",IF(ISNUMBER(SEARCH("نجم",$J{r})),"حافظ على جودته وظهوره في القائمة",'
                  f'IF(ISNUMBER(SEARCH("منخفض الهامش",$J{r})),"ارفع هامشه بحذر: راجع الهالك وحجم الحصة أو السعر بخطوات صغيرة",'
                  f'IF(ISNUMBER(SEARCH("غير شعبي",$J{r})),"زود ظهوره في القائمة وصوره وروج له",'
                  f'"حسنه أو احذفه وحرر مكانه في القائمة")))&IF($K{r}<3," — فئة صغيرة نتيجتها غير مؤكدة لقلة عدد الأطباق",""))',
        fill=BLUE, align="right")

# ---------------------------------------------------------------- 7 scenarios
ws = wb.create_sheet("سيناريوهات الأسعار")
setup(ws, "سيناريوهات الأسعار والحساسية (SAMPLE)",
      "غير النسبتين الصفراوين فقط — البيانات الأصلية لا تُلمس • السعر المقترح = تكلفة السيناريو ÷ 32%",
      [10, 26, 14, 15, 13, 14, 15, 14, 14, 17, 12])
# scenario inputs replace the legend row on this sheet
ws.unmerge_cells("A3:K3")
ws.merge_cells("I3:K3")
put(ws, 3, 9, "أصفر = إدخال  •  أزرق = معادلة حية  •  SAMPLE", align="center")
put(ws, 3, 1, "زيادة المكونات", bold=True, align="right")
put(ws, 3, 2, 0.10, fill=YELLOW, fmt=PCT, bold=True)
put(ws, 3, 3, "تغيير سعر البيع", bold=True, align="right")
put(ws, 3, 4, 0.05, fill=YELLOW, fmt=PCT, bold=True)
put(ws, 3, 5, "كود مكون الزيادة مفاجئة في السعر", bold=True, align="right")
put(ws, 3, 6, "I01", fill=YELLOW, bold=True)
put(ws, 3, 7, "زيادة مفاجئة في السعر اضافية %", bold=True, align="right")
put(ws, 3, 8, 0, fill=YELLOW, fmt=PCT, bold=True)
S_FIRST, S_LAST = 5, 24
header_row(ws, 4, ["الكود", "الطبق", "تكلفة حالية", "تكلفة سيناريو", "سعر حالي", "سعر سيناريو",
                   "طعام سيناريو %", "هامش سيناريو", "تغير الهامش", "سعر مقترح 32%", "|فحص|"])
for n, idx in enumerate(range(R_FIRST, R_LAST + 1)):
    r = S_FIRST + n
    put(ws, r, 1, f'=IF({REC}!$A{idx}="","",{REC}!$A{idx})', fill=BLUE)
    put(ws, r, 2, f'=IF($A{r}="","",{REC}!$B{idx})', fill=BLUE, align="right", bold=True)
    put(ws, r, 3, f'=IF($A{r}="","",{REC}!$H{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 4, f'=IF($A{r}="","",SUMIFS({BOM}!$N${B_FIRST}:$N${B_LAST},{BOM}!$B${B_FIRST}:$B${B_LAST},$A{r})'
        f'/INDEX({REC}!$F${R_FIRST}:$F${R_LAST},MATCH($A{r},{REC}!$A${R_FIRST}:$A${R_LAST},0))*(1+$B$3))', fill=BLUE, fmt=MONEY)
    put(ws, r, 5, f'=IF($A{r}="","",{REC}!$D{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 6, f'=IF($A{r}="","",$E{r}*(1+$D$3))', fill=BLUE, fmt=MONEY)
    put(ws, r, 7, f'=IF(OR($A{r}="",$F{r}<=0),"",$D{r}/$F{r})', fill=BLUE, fmt=PCT)
    put(ws, r, 8, f'=IF($A{r}="","",$F{r}-$D{r})', fill=BLUE, fmt=MONEY, bold=True)
    put(ws, r, 9, f'=IF($A{r}="","",$H{r}-{REC}!$J{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 10, f'=IF($A{r}="","",$D{r}/0.32)', fill=BLUE, fmt=MONEY)
    put(ws, r, 11, f'=IF($A{r}="","",ABS($H{r}-($F{r}-$D{r}))+ABS($F{r}-$E{r}*(1+$D$3)))',
        fill=BLUE, fmt='0.0000')

# ---------------------------------------------------------------- 8 combos & channels
ws = wb.create_sheet("الوجبات المجمعة وطرق البيع")
setup(ws, "الوجبة المجمعة وطرق البيع والتوصيل (SAMPLE)",
      "تكلفة الوجبة المجمعة شاملة التغليف • هامش طريقة البيع والتوصيل = صافي الإيراد بعد العمولة − التكلفة الشاملة − تكلفة توصيل يتحملها المطعم",
      [12, 30, 13, 13, 16, 15, 15, 12, 13, 15, 13])
header_row(ws, 4, ["كود الوجبة المجمعة", "الوجبة المجمعة", "سعر الوجبة المجمعة", "مباع", "مجموع أسعار الأطباق",
                   "التكلفة شاملة التغليف", "هامش الوجبة المجمعة", "نسبة الهامش %", "وفر العميل", "ربح الفترة", "فحص وجبة مجمعة"])
for idx in range(5, 13):
    seed = COMBOS[idx - 5] if idx - 5 < len(COMBOS) else (None,) * 4
    put(ws, idx, 1, seed[0], fill=YELLOW)
    put(ws, idx, 2, seed[1], fill=YELLOW, align="right")
    put(ws, idx, 3, seed[2], fill=YELLOW, fmt=MONEY)
    put(ws, idx, 4, seed[3], fill=YELLOW, fmt=MONEY0)
    put(ws, idx, 5, f'=IF($A{idx}="","",SUMIFS($G$16:$G$35,$A$16:$A$35,$A{idx}))', fill=BLUE, fmt=MONEY)
    put(ws, idx, 6, f'=IF($A{idx}="","",SUMIFS($H$16:$H$35,$A$16:$A$35,$A{idx}))', fill=BLUE, fmt=MONEY)
    put(ws, idx, 7, f'=IF($A{idx}="","",$C{idx}-$F{idx})', fill=BLUE, fmt=MONEY, bold=True)
    put(ws, idx, 8, f'=IF(OR($A{idx}="",$C{idx}<=0),"",$G{idx}/$C{idx})', fill=BLUE, fmt=PCT)
    put(ws, idx, 9, f'=IF($A{idx}="","",$E{idx}-$C{idx})', fill=BLUE, fmt=MONEY)
    put(ws, idx, 10, f'=IF($A{idx}="","",$G{idx}*$D{idx})', fill=BLUE, fmt=MONEY)
    put(ws, idx, 11, f'=IF($A{idx}="","",ABS($G{idx}-($C{idx}-$F{idx}))+ABS($I{idx}-($E{idx}-$C{idx})))', fill=BLUE, fmt='0.0000')
put(ws, 14, 1, "أطباق داخل الوجبة المجمعة — املأ الأصفر: كود الوجبة المجمعة وكود الطبق والعدد", bold=True, align="right")
header_row(ws, 15, ["كود الوجبة المجمعة", "كود الطبق", "الطبق", "العدد", "سعر الطبق", "التكلفة شاملة التغليف للطبق",
                    "قيمة الأسعار", "قيمة التكلفة", "", "", ""])
for n, idx in enumerate(range(16, 36)):
    seed = COMBO_LINES[n] if n < len(COMBO_LINES) else (None, None, None)
    put(ws, idx, 1, seed[0], fill=YELLOW)
    put(ws, idx, 2, seed[1], fill=YELLOW)
    put(ws, idx, 4, seed[2], fill=YELLOW, fmt=QTY)
    put(ws, idx, 3, f'=IF($B{idx}="","",IFERROR(INDEX({REC}!$B${R_FIRST}:$B${R_LAST},MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),"غير موجود"))', fill=BLUE, align="right")
    put(ws, idx, 5, f'=IF($B{idx}="","",IFERROR(INDEX({REC}!$D${R_FIRST}:$D${R_LAST},MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),0))', fill=BLUE, fmt=MONEY)
    put(ws, idx, 6, f'=IF($B{idx}="","",IFERROR(INDEX({REC}!$S${R_FIRST}:$S${R_LAST},MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),0))', fill=BLUE, fmt=MONEY)
    put(ws, idx, 7, f'=IF($A{idx}="","",$E{idx}*$D{idx})', fill=BLUE, fmt=MONEY)
    put(ws, idx, 8, f'=IF($A{idx}="","",$F{idx}*$D{idx})', fill=BLUE, fmt=MONEY)
put(ws, 37, 1, "طرق البيع والتوصيل لطبق مختار — غير كود الطبق الأصفر", bold=True, align="right")
put(ws, 38, 1, "كود الطبق المختار", bold=True, align="right")
put(ws, 38, 2, "R01", fill=YELLOW, bold=True)
put(ws, 38, 3, f'=IFERROR(INDEX({REC}!$B${R_FIRST}:$B${R_LAST},MATCH($B$38,{REC}!$A${R_FIRST}:$A${R_LAST},0)),"غير موجود")', fill=BLUE, align="right", bold=True)
header_row(ws, 39, ["كود طريقة البيع والتوصيل", "طريقة البيع والتوصيل", "نسبة العمولة %", "تكلفة توصيل للطلب", "سعر البيع",
                    "قيمة العمولة", "صافي إيراد", "التكلفة شاملة التغليف", "هامش طريقة البيع والتوصيل", "نسبة الهامش %", "فحص طريقة بيع"])
for n, idx in enumerate(range(40, 48)):
    seed = CHANNELS[n] if n < len(CHANNELS) else (None,) * 4
    put(ws, idx, 1, seed[0], fill=YELLOW)
    put(ws, idx, 2, seed[1], fill=YELLOW, align="right")
    put(ws, idx, 3, (seed[2] / 100) if seed[2] is not None else None, fill=YELLOW, fmt=PCT)
    put(ws, idx, 4, seed[3], fill=YELLOW, fmt=MONEY)
    put(ws, idx, 5, f'=IF($A{idx}="","",IFERROR(INDEX({REC}!$D${R_FIRST}:$D${R_LAST},MATCH($B$38,{REC}!$A${R_FIRST}:$A${R_LAST},0)),0))', fill=BLUE, fmt=MONEY)
    put(ws, idx, 6, f'=IF($A{idx}="","",$E{idx}*$C{idx})', fill=BLUE, fmt=MONEY)
    put(ws, idx, 7, f'=IF($A{idx}="","",$E{idx}-$F{idx})', fill=BLUE, fmt=MONEY)
    put(ws, idx, 8, f'=IF($A{idx}="","",IFERROR(INDEX({REC}!$S${R_FIRST}:$S${R_LAST},MATCH($B$38,{REC}!$A${R_FIRST}:$A${R_LAST},0)),0))', fill=BLUE, fmt=MONEY)
    put(ws, idx, 9, f'=IF($A{idx}="","",$G{idx}-$H{idx}-$D{idx})', fill=BLUE, fmt=MONEY, bold=True)
    put(ws, idx, 10, f'=IF(OR($A{idx}="",$E{idx}<=0),"",$I{idx}/$E{idx})', fill=BLUE, fmt=PCT)
    put(ws, idx, 11, f'=IF($A{idx}="","",ABS($I{idx}-($G{idx}-$H{idx}-$D{idx})))', fill=BLUE, fmt='0.0000')

# ---------------------------------------------------------------- 9 snapshots
ws = wb.create_sheet("سجلات الهامش المؤرخة")
setup(ws, "سجلات الهامش المؤرخة عبر الزمن (SAMPLE)",
      "سجل هامش مؤرخة لسعر وتكلفة وهامش الطبق تقارن بالحالي — أضف صفوفا جديدة بنفس المعادلات",
      [14, 11, 26, 13, 14, 14, 13, 14, 14, 14, 14, 12])
header_row(ws, 4, ["التاريخ", "كود الطبق", "الطبق", "سعر سجل الهامش", "تكلفة سجل الهامش", "هامش سجل الهامش",
                   "طعام سجل النسبة الهامش %", "تكلفة حالية", "تغير التكلفة", "هامش حالي", "تغير الهامش", "فحص سجل هامش"])
for n, idx in enumerate(range(5, 29)):
    seed = SNAPSHOTS[n] if n < len(SNAPSHOTS) else (None,) * 7
    put(ws, idx, 1, seed[0], fill=YELLOW, fmt=DATEFMT)
    put(ws, idx, 2, seed[1], fill=YELLOW)
    put(ws, idx, 3, seed[2], fill=YELLOW, align="right")
    put(ws, idx, 4, seed[3], fill=YELLOW, fmt=MONEY)
    put(ws, idx, 5, seed[4], fill=YELLOW, fmt=MONEY)
    put(ws, idx, 6, seed[5], fill=YELLOW, fmt=MONEY)
    put(ws, idx, 7, (seed[6] / 100) if seed[6] is not None else None, fill=YELLOW, fmt=PCT)
    put(ws, idx, 8, f'=IF($B{idx}="","",IFERROR(INDEX({REC}!$H${R_FIRST}:$H${R_LAST},MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),""))', fill=BLUE, fmt=MONEY)
    put(ws, idx, 9, f'=IF($B{idx}="","",$H{idx}-$E{idx})', fill=BLUE, fmt=MONEY)
    put(ws, idx, 10, f'=IF($B{idx}="","",IFERROR(INDEX({REC}!$J${R_FIRST}:$J${R_LAST},MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),""))', fill=BLUE, fmt=MONEY)
    put(ws, idx, 11, f'=IF($B{idx}="","",$J{idx}-$F{idx})', fill=BLUE, fmt=MONEY)
    put(ws, idx, 12, f'=IF($B{idx}="","",ABS(($D{idx}-$E{idx})-$F{idx}))', fill=BLUE, fmt='0.0000')

# ---------------------------------------------------------------- 10 period
ws = wb.create_sheet("التكلفة المتوقعة والفعلية")
setup(ws, "التكلفة المتوقعة من الوصفات مقابل التكلفة الفعلية من المخزون (SAMPLE)",
      "التكلفة المتوقعة من الوصفات للمكونات فقط دون تغليف، والتكلفة الفعلية من المخزون تساوي مخزون أول الفترة زائد المشتريات ناقص مخزون آخر الفترة، والفرق يوضح جزء منه سجل الهالك",
      [34, 22, 58], landscape=False)
header_row(ws, 4, ["البند", "القيمة", "ملاحظة"])
period_rows = [
    ("اسم الفترة", PERIOD[0], YELLOW, None, "اسم يصف الفترة ومدتها"),
    ("مخزون أول الفترة (ج.م)", PERIOD[1], YELLOW, MONEY, "جرد فعلي بسعر التكلفة"),
    ("مشتريات الفترة (ج.م)", PERIOD[2], YELLOW, MONEY, "مشتريات مكونات الفترة"),
    ("مخزون آخر الفترة (ج.م)", PERIOD[3], YELLOW, MONEY, "جرد فعلي بسعر التكلفة"),
    ("إيراد الفترة المدخل (ج.م)", PERIOD[4], YELLOW, MONEY, "صفر يعني استخدام إيراد الأطباق"),
    ("إيراد الأطباق سعر × مباع (ج.م)", f"=SUM({REC}!L{R_FIRST}:L{R_LAST})", BLUE, MONEY, "من ورقة عمل الوصفات"),
    ("إيراد الفترة المستخدم (ج.م)", "=IF($B9>0,$B9,$B10)", BLUE, MONEY, "اساس كل النسب"),
    ("اساس الإيراد", '=IF($B9>0,"إيراد مدخل للفترة","إيراد الأطباق لان إيراد الفترة صفر")', BLUE, None, "صريح حتى لا تختلط النسب"),
    ("التكلفة المتوقعة من الوصفات (ج.م)", f"=SUM({REC}!M{R_FIRST}:M{R_LAST})", BLUE, MONEY, "مكونات فقط بلا تغليف وبلا اجور"),
    ("نسبة التكلفة المتوقعة من الإيراد %", '=IF($B11=0,"",$B13/$B11)', BLUE, PCT, ""),
    ("فعلي اول + مشتريات − اخر (ج.م)", "=$B6+$B7-$B8", BLUE, MONEY, ""),
    ("نسبة التكلفة الفعلية من الإيراد %", '=IF($B11=0,"",$B15/$B11)', BLUE, PCT, ""),
    ("الفرق بين الفعلية والمتوقعة (ج.م)", "=$B15-$B13", BLUE, MONEY, "موجب يعني استهلاكا فعليا اعلى من الوصفات"),
    ("الفرق نقاط مئوية", '=IF($B11=0,"",$B16-$B14)', BLUE, PCT, ""),
    ("الجزء الموضح بسجل الهالك (ج.م)", f"=SUM({WST}!D5:D28)", BLUE, MONEY, "من ورقة عمل سجل الهالك"),
    ("الجزء غير الموضح (ج.م)", "=$B17-$B19", BLUE, MONEY, "يحتاج تحقيقا هادئا لا اتهاما"),
    ("فحص التوازن", "=$B17-$B19-$B20", BLUE, '0.0000', "فرق − موضح − الجزء غير الموضح"),
    ("الحكم", '=IF($B11=0,"ادخل إيراد الفترة أو الوحدات المباعة أولا",'
              'IF($B17>0.02*$B11,"الفرق أكبر من 2% من الإيراد: حقق في الهالك والاستلام والتحضير والمرتجعات، ولا تتهم احدا بالسرقة من رقم واحد",'
              'IF($B17<-0.02*$B11,"التكلفة الفعلية أقل من المتوقعة من الوصفات بأكثر من 2%: راجع الجرد والوصفات والكميات المباعة",'
              '"الفرق داخل 2% من الإيراد: تابع التسجيل اليومي")))', BLUE, None, ""),
]
for i, (label, value, fill, fmt, note) in enumerate(period_rows):
    r = 5 + i
    put(ws, r, 1, label, align="right", bold=True)
    put(ws, r, 2, value, fill=fill, fmt=fmt, bold=True,
        align="right" if isinstance(value, str) and not value.startswith("=") else "center")
    put(ws, r, 3, note, align="right")

# ---------------------------------------------------------------- 11 waste log
ws = wb.create_sheet("سجل الهالك")
setup(ws, "سجل الهالك الموضح سببه (SAMPLE)",
      "سجل الهالك يوما بيوم مع السبب والمسؤول والقيمة، ومجموع هذه الورقة هو الجزء الموضح في ورقة عمل التكلفة المتوقعة والفعلية",
      [12, 14, 26, 16, 20, 44])
header_row(ws, 4, ["الكود", "التاريخ", "السبب", "القيمة (ج.م)", "المسؤول", "ملاحظة"])
for idx in range(5, 29):
    seed = WASTE_LOG[idx - 5] if idx - 5 < len(WASTE_LOG) else (None,) * 6
    for col, val in enumerate(seed, 1):
        put(ws, idx, col, val, fill=YELLOW, fmt=MONEY if col == 4 else (DATEFMT if col == 2 else None),
            align="right" if col in (3, 5, 6) else "center")
put(ws, 30, 3, "إجمالي الموضح", bold=True, align="right")
put(ws, 30, 4, "=SUM($D5:$D28)", fill=BLUE, fmt=MONEY, bold=True)
dv = DataValidation(type="list", formula1='"' + ",".join(WASTE_REASONS) + '"',
                    showErrorMessage=True, prompt="اختر سبب الهالك من القائمة")
ws.add_data_validation(dv); dv.add("C5:C28")
dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                    showErrorMessage=True, prompt="قيمة الهالك لا تكون سالبة")
ws.add_data_validation(dv); dv.add("D5:D28")

# ---------------------------------------------------------------- 12 yield tests
ws = wb.create_sheet("اختبارات نسبة الاستفادة")
setup(ws, "اختبارات نسبة الاستفادة: قبل التحضير وبعده (SAMPLE)",
      "نسبة الاستفادة = بعد ÷ قبل • الهالك المقترح = 100% − نسبة الاستفادة • تكلفة بعد التحضير = التكلفة ÷ نسبة الاستفادة",
      [12, 14, 12, 24, 10, 15, 15, 12, 14, 15, 17, 18, 12])
header_row(ws, 4, ["الكود", "التاريخ", "كود المكون", "المكون", "الوحدة", "قبل التحضير",
                   "بعد التحضير", "نسبة الاستفادة", "هالك مقترح", "تكلفة الوحدة",
                   "تكلفة بعد التحضير", "القائم بالاختبار", "فحص الصحة"])
for idx in range(5, 21):
    seed = YIELD_TESTS[idx - 5] if idx - 5 < len(YIELD_TESTS) else (None,) * 6
    put(ws, idx, 1, seed[0], fill=YELLOW)
    put(ws, idx, 2, seed[1], fill=YELLOW, fmt=DATEFMT)
    put(ws, idx, 3, seed[2], fill=YELLOW)
    put(ws, idx, 6, seed[3], fill=YELLOW, fmt=QTY)
    put(ws, idx, 7, seed[4], fill=YELLOW, fmt=QTY)
    put(ws, idx, 12, seed[5], fill=YELLOW, align="right")
    put(ws, idx, 4, f'=IF($C{idx}="","",IFERROR(INDEX({ING}!$B${I_FIRST}:$B${I_LAST},MATCH($C{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),"غير موجود"))', fill=BLUE, align="right")
    put(ws, idx, 5, f'=IF($C{idx}="","",IFERROR(INDEX({ING}!$D${I_FIRST}:$D${I_LAST},MATCH($C{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),""))', fill=BLUE)
    put(ws, idx, 8, f'=IF(OR($A{idx}="",$F{idx}<=0),"",$G{idx}/$F{idx})', fill=BLUE, fmt=PCT, bold=True)
    put(ws, idx, 9, f'=IF($A{idx}="","",1-$H{idx})', fill=BLUE, fmt=PCT)
    put(ws, idx, 10, f'=IF($C{idx}="","",IFERROR(INDEX({ING}!$G${I_FIRST}:$G${I_LAST},MATCH($C{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),""))', fill=BLUE, fmt=MONEY)
    put(ws, idx, 11, f'=IF(OR($A{idx}="",$H{idx}<=0),"",$J{idx}/$H{idx})', fill=BLUE, fmt=MONEY, bold=True)
    put(ws, idx, 13, f'=IF($A{idx}="","",IF(OR($F{idx}<=0,$G{idx}<=0,$G{idx}>$F{idx},'
                     f'ISNA(MATCH($C{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0))),1,0))', fill=BLUE, fmt=MONEY0)


# ---------------------------------------------------------------- 13 price history
ws = wb.create_sheet("سجل أسعار المكونات")
setup(ws, "سجل أسعار المكونات وتنبيه قدم السعر (SAMPLE)",
      "أحدث سجل مؤرخ لكل مكون هو تكلفته الحالية في ورقة عمل المكونات، وبلا سجل تستخدم التكلفة الأساسية",
      [12, 12, 14, 16, 22, 26, 14, 18])
ws.unmerge_cells("A3:H3"); ws.merge_cells("C3:H3")
put(ws, 3, 3, "أصفر = إدخال  •  أزرق = معادلة حية  •  SAMPLE", align="center")
put(ws, 3, 1, "حد قدم السعر بالأيام", bold=True, align="right")
put(ws, 3, 2, STALE_DAYS, fill=YELLOW, fmt=MONEY0, bold=True)
header_row(ws, 4, ["الكود", "كود المكون", "التاريخ", "تكلفة الوحدة (ج.م)", "المورد",
                   "المكون", "عمر السعر بالأيام", "أحدث سعر؟"])
for idx in range(5, 45):
    seed = PRICE_HISTORY[idx - 5] if idx - 5 < len(PRICE_HISTORY) else (None,) * 5
    put(ws, idx, 1, seed[0], fill=YELLOW)
    put(ws, idx, 2, seed[1], fill=YELLOW)
    put(ws, idx, 3, seed[2], fill=YELLOW, fmt=DATEFMT)
    put(ws, idx, 4, seed[3], fill=YELLOW, fmt=MONEY)
    put(ws, idx, 5, seed[4], fill=YELLOW, align="right")
    put(ws, idx, 6, f'=IF($B{idx}="","",IFERROR(INDEX({ING}!$B${I_FIRST}:$B${I_LAST},MATCH($B{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),"غير موجود"))', fill=BLUE, align="right")
    put(ws, idx, 7, f'=IF($C{idx}="","",TODAY()-$C{idx})', fill=BLUE, fmt=MONEY0)
    put(ws, idx, 8, f'=IF($B{idx}="","",IF($C{idx}=SUMPRODUCT(MAX(($B$5:$B$44=$B{idx})*$C$5:$C$44)),"أحدث سعر","سعر سابق"))', fill=BLUE)
dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                    showErrorMessage=True, prompt="تكلفة الوحدة لا تكون سالبة")
ws.add_data_validation(dv); dv.add("D5:D44")

# ---------------------------------------------------------------- 14 usage explosion
ws = wb.create_sheet("استهلاك المكونات المتوقع")
setup(ws, "استهلاك المكونات المتوقع من مبيعات الفترة (SAMPLE)",
      "تفكيك الوحدات المباعة إلى مكونات شاملة الهالك — في هذا الملف مستوى واحد من الوصفات الفرعية، وفي تطبيق الويب حل كامل متكرر",
      [12, 26, 10, 20, 18, 16, 16, 12, 24])
header_row(ws, 4, ["كود المكون", "المكون", "الوحدة", "الكمية الإجمالية المتوقعة",
                   "تكلفة الوحدة الحالية", "القيمة (ج.م)", "الحصة من التكلفة المتوقعة",
                   "الترتيب", "تنبيه"])
for n, idx in enumerate(range(I_FIRST, I_LAST + 1)):
    r = 5 + n
    put(ws, r, 1, f'=IF({ING}!$A{idx}="","",{ING}!$A{idx})', fill=BLUE)
    put(ws, r, 2, f'=IF($A{r}="","",{ING}!$B{idx})', fill=BLUE, align="right", bold=True)
    put(ws, r, 3, f'=IF($A{r}="","",{ING}!$D{idx})', fill=BLUE)
    put(ws, r, 4, f'=IF($A{r}="","",SUMPRODUCT(({BOM}!$D${B_FIRST}:$D${B_LAST}=$A{r})'
        f'*({BOM}!$M${B_FIRST}:$M${B_LAST}="مكون")*{BOM}!$I${B_FIRST}:$I${B_LAST}'
        f'*({BOM}!$O${B_FIRST}:$O${B_LAST}+{BOM}!$Q${B_FIRST}:$Q${B_LAST})))', fill=BLUE, fmt=QTY)
    put(ws, r, 5, f'=IF($A{r}="","",{ING}!$G{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 6, f'=IF($A{r}="","",$D{r}*$E{r})', fill=BLUE, fmt=MONEY, bold=True)
    put(ws, r, 7, f'=IF($A{r}="","",IF(SUM($F$5:$F$36)=0,0,$F{r}/SUM($F$5:$F$36)))', fill=BLUE, fmt=PCT)
    put(ws, r, 8, f'=IF($A{r}="","",RANK($F{r},$F$5:$F$36))', fill=BLUE, fmt=MONEY0)
    put(ws, r, 9, f'=IF($A{r}="","",IF($H{r}<=5,"من أكبر محركات التكلفة",""))', fill=BLUE)
put(ws, 38, 2, "إجمالي قيمة الاستهلاك المتوقع", bold=True, align="right")
put(ws, 38, 6, "=SUM($F5:$F36)", fill=BLUE, fmt=MONEY, bold=True)
put(ws, 39, 2, "فحص التوازن: الإجمالي ناقص التكلفة المتوقعة من الوصفات", bold=True, align="right")
put(ws, 39, 6, f"=$F38-{PER}!B13", fill=BLUE, fmt='0.0000', bold=True)

# ---------------------------------------------------------------- 15 price solver
ws = wb.create_sheet("سعر البيع المستهدف")
setup(ws, "سعر البيع اللازم لهدف تكلفة طعام (SAMPLE)",
      "السعر اللازم دون تغليف وشاملا التغليف، والسعر المقترح مقرب لأقرب 5 جنيهات لأعلى",
      [10, 26, 14, 15, 13, 14, 17, 18, 16, 18, 16, 16, 12])
ws.unmerge_cells("A3:M3"); ws.merge_cells("C3:M3")
put(ws, 3, 3, "أصفر = إدخال  •  أزرق = معادلة حية  •  SAMPLE", align="center")
put(ws, 3, 1, "نسبة تكلفة الطعام المستهدفة", bold=True, align="right")
put(ws, 3, 2, TARGET_FOOD_PCT, fill=YELLOW, fmt=PCT, bold=True)
header_row(ws, 4, ["الكود", "الطبق", "سعر البيع الحالي", "تكلفة المكونات", "تكلفة التغليف",
                   "تكلفة طعام حالية %", "السعر اللازم دون تغليف", "السعر اللازم شاملا التغليف",
                   "الفرق عن السعر الحالي", "السعر المقترح مقربا لأقرب 5", "طعام عند المقترح %",
                   "طعام شامل التغليف عند المقترح %", "فحص"])
for n, idx in enumerate(range(R_FIRST, R_LAST + 1)):
    r = 5 + n
    put(ws, r, 1, f'=IF({REC}!$A{idx}="","",{REC}!$A{idx})', fill=BLUE)
    put(ws, r, 2, f'=IF($A{r}="","",{REC}!$B{idx})', fill=BLUE, align="right", bold=True)
    put(ws, r, 3, f'=IF($A{r}="","",{REC}!$D{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 4, f'=IF($A{r}="","",{REC}!$H{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 5, f'=IF($A{r}="","",{REC}!$R{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 6, f'=IF($A{r}="","",{REC}!$I{idx})', fill=BLUE, fmt=PCT)
    put(ws, r, 7, f'=IF($A{r}="","",$D{r}/$B$3)', fill=BLUE, fmt=MONEY, bold=True)
    put(ws, r, 8, f'=IF($A{r}="","",($D{r}+$E{r})/$B$3)', fill=BLUE, fmt=MONEY)
    put(ws, r, 9, f'=IF($A{r}="","",$G{r}-$C{r})', fill=BLUE, fmt=MONEY)
    put(ws, r, 10, f'=IF($A{r}="","",CEILING($G{r},5))', fill=BLUE, fmt=MONEY0, bold=True)
    put(ws, r, 11, f'=IF(OR($A{r}="",$J{r}<=0),"",$D{r}/$J{r})', fill=BLUE, fmt=PCT)
    put(ws, r, 12, f'=IF(OR($A{r}="",$J{r}<=0),"",($D{r}+$E{r})/$J{r})', fill=BLUE, fmt=PCT)
    put(ws, r, 13, f'=IF($A{r}="","",ABS($G{r}*$B$3-$D{r})+ABS($H{r}*$B$3-($D{r}+$E{r})))', fill=BLUE, fmt='0.0000')

# ---------------------------------------------------------------- 16 portion audits
ws = wb.create_sheet("تدقيق الحصص")
setup(ws, "تدقيق الحصص مقابل بطاقة الوصفة (SAMPLE)",
      "الانحراف الذي يتجاوز 5% بالزيادة أو النقصان يحتاج مراجعة هادئة وتسجيل الإجراء",
      [12, 14, 11, 24, 12, 24, 16, 16, 13, 22, 18, 40])
header_row(ws, 4, ["الكود", "التاريخ", "كود الطبق", "الطبق", "كود المكون", "المكون أو البند",
                   "كمية بطاقة الوصفة", "الكمية الفعلية", "الانحراف %", "الحالة", "المدقق", "الإجراء"])
for idx in range(5, 29):
    seed = PORTION_AUDITS[idx - 5] if idx - 5 < len(PORTION_AUDITS) else (None,) * 8
    put(ws, idx, 1, seed[0], fill=YELLOW)
    put(ws, idx, 2, seed[1], fill=YELLOW, fmt=DATEFMT)
    put(ws, idx, 3, seed[2], fill=YELLOW)
    put(ws, idx, 5, seed[3], fill=YELLOW)
    put(ws, idx, 7, seed[4], fill=YELLOW, fmt=QTY)
    put(ws, idx, 8, seed[5], fill=YELLOW, fmt=QTY)
    put(ws, idx, 11, seed[6], fill=YELLOW, align="right")
    put(ws, idx, 12, seed[7], fill=YELLOW, align="right")
    put(ws, idx, 4, f'=IF($C{idx}="","",IFERROR(INDEX({REC}!$B${R_FIRST}:$B${R_LAST},MATCH($C{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),"غير موجود"))', fill=BLUE, align="right")
    put(ws, idx, 6, f'=IF($E{idx}="","",IFERROR(INDEX({ING}!$B${I_FIRST}:$B${I_LAST},MATCH($E{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),"غير موجود"))', fill=BLUE, align="right")
    put(ws, idx, 9, f'=IF(OR($A{idx}="",$G{idx}<=0),"",($H{idx}-$G{idx})/$G{idx})', fill=BLUE, fmt=PCT, bold=True)
    put(ws, idx, 10, f'=IF($A{idx}="","",IF(ABS($I{idx})>0.05,"تجاوز 5%، يحتاج مراجعة","داخل حد 5%"))', fill=BLUE)
put(ws, 30, 1, "تدقيقات مسجلة", bold=True, align="right")
put(ws, 30, 2, "=COUNTA($A5:$A28)", fill=BLUE, fmt=MONEY0, bold=True)
put(ws, 31, 1, "تدقيقات تجاوزت 5%", bold=True, align="right")
put(ws, 31, 2, '=COUNTIF($J5:$J28,"*يحتاج مراجعة*")', fill=BLUE, fmt=MONEY0, bold=True)
put(ws, 32, 1, "نسبة التدقيقات المتجاوزة", bold=True, align="right")
put(ws, 32, 2, "=IF($B30=0,0,$B31/$B30)", fill=BLUE, fmt=PCT, bold=True)

# ---------------------------------------------------------------- 17 prep sheet
ws = wb.create_sheet("ورقة التحضير")
setup(ws, "ورقة التحضير من حصص متوقعة (SAMPLE)",
      "اكتب الحصص المتوقعة بالأصفر، أو اتركها فارغة ليستخدم المباع في المعامل، واطبع كميات المكونات أسفل الورقة",
      [12, 26, 18, 20, 20, 16])
ws.unmerge_cells("A3:F3"); ws.merge_cells("C3:F3")
put(ws, 3, 3, "أصفر = إدخال  •  أزرق = معادلة حية  •  SAMPLE", align="center")
put(ws, 3, 1, "معامل ضرب المباع عند غياب التوقع", bold=True, align="right")
put(ws, 3, 2, 0.1, fill=YELLOW, fmt='0.00', bold=True)
header_row(ws, 4, ["كود الطبق", "الطبق", "الوحدات المباعة في الفترة",
                   "حصص متوقعة للتحضير", "حصص التحضير المستخدمة", ""])
prep_map = dict(PREP_FORECAST)
for n, idx in enumerate(range(R_FIRST, R_LAST + 1)):
    r = 5 + n
    code = RECIPES[n][0] if n < len(RECIPES) else None
    put(ws, r, 1, f'=IF({REC}!$A{idx}="","",{REC}!$A{idx})', fill=BLUE)
    put(ws, r, 2, f'=IF($A{r}="","",{REC}!$B{idx})', fill=BLUE, align="right", bold=True)
    put(ws, r, 3, f'=IF($A{r}="","",{REC}!$E{idx})', fill=BLUE, fmt=MONEY0)
    put(ws, r, 4, prep_map.get(code), fill=YELLOW, fmt='0.00')
    put(ws, r, 5, f'=IF($A{r}="","",IF($D{r}="",$C{r}*$B$3,$D{r}))', fill=BLUE, fmt='0.00', bold=True)
put(ws, 26, 1, "كميات تحضير المكونات الإجمالية شاملة الهالك", bold=True, align="right")
header_row(ws, 27, ["كود المكون", "المكون", "الوحدة", "كمية التحضير الإجمالية",
                    "تكلفة الوحدة الحالية", "القيمة (ج.م)"])
for n, idx in enumerate(range(I_FIRST, I_LAST + 1)):
    r = 28 + n
    put(ws, r, 1, f'=IF({ING}!$A{idx}="","",{ING}!$A{idx})', fill=BLUE)
    put(ws, r, 2, f'=IF($A{r}="","",{ING}!$B{idx})', fill=BLUE, align="right", bold=True)
    put(ws, r, 3, f'=IF($A{r}="","",{ING}!$D{idx})', fill=BLUE)
    put(ws, r, 4, f'=IF($A{r}="","",SUMPRODUCT(({BOM}!$D${B_FIRST}:$D${B_LAST}=$A{r})'
        f'*({BOM}!$M${B_FIRST}:$M${B_LAST}="مكون")*{BOM}!$I${B_FIRST}:$I${B_LAST}'
        f'*({BOM}!$P${B_FIRST}:$P${B_LAST}+{BOM}!$R${B_FIRST}:$R${B_LAST})))', fill=BLUE, fmt=QTY)
    put(ws, r, 5, f'=IF($A{r}="","",{ING}!$G{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 6, f'=IF($A{r}="","",$D{r}*$E{r})', fill=BLUE, fmt=MONEY, bold=True)
put(ws, 61, 2, "إجمالي قيمة مكونات التحضير", bold=True, align="right")
put(ws, 61, 6, "=SUM($F28:$F59)", fill=BLUE, fmt=MONEY, bold=True)
put(ws, 62, 2, "إجمالي الحصص المتوقعة", bold=True, align="right")
put(ws, 62, 5, "=SUM($E5:$E24)", fill=BLUE, fmt='0.00', bold=True)

# ---------------------------------------------------------------- 18 checks
ws = wb.create_sheet("فحوص التوازن")
setup(ws, "فحوص التوازن (SAMPLE)",
      "إذا ظهر أي فحص بعلامة خطأ فلا تعتمد الأرقام حتى تعرف سبب الفرق وتصلحه",
      [52, 22, 20, 52], landscape=False)
header_row(ws, 4, ["الفحص", "الفرق", "الحالة", "معناه"])
checks = [
    ("مجموع بنود BOM − مجموع تكلفة الدفعات",
     f"=SUM({BOM}!K{B_FIRST}:K{B_LAST})-SUM({REC}!G{R_FIRST}:G{R_LAST})-SUM({SUB}!D5:D16)",
     "كل بند وصفة دخل في تكلفة طبق واحد"),
    ("أكبر |تكلفة الطبق × الحصص − الدفعة|",
     f"=MAX({REC}!Q{R_FIRST}:Q{R_LAST})",
     "تقسيم الدفعة على الحصص بلا فقد"),
    ("مجموع فحص حساب السيناريو",
     f"=SUM({SCN}!K{S_FIRST}:K{S_LAST})",
     "تكلفة وسعر وهامش السيناريو متسقة"),
    ("إيراد − مكونات − هامش الفترة",
     f"=SUM({REC}!L{R_FIRST}:L{R_LAST})-SUM({REC}!M{R_FIRST}:M{R_LAST})-SUM({REC}!N{R_FIRST}:N{R_LAST})",
     "مجمل الفترة مغلق حسابيًا"),
    ("أطباق مصنفة − عدد الأطباق",
     f"=SUMPRODUCT(--({REC}!O{R_FIRST}:O{R_LAST}<>\"\"))-COUNTA({REC}!A{R_FIRST}:A{R_LAST})",
     "كل طبق له تصنيف واحد"),
    ("بنود يتيمة (وصفة/مكون غير موجود)",
     f"=SUM({BOM}!L{B_FIRST}:L{B_LAST})",
     "لا بند يشير لكود غير موجود"),
    ("مجموع فحص تغليف الأطباق",
     f"=SUM({REC}!V{R_FIRST}:V{R_LAST})",
     "هامش بعد التغليف = هامش الطبق − التغليف"),
    ("مجموع فحص دفعات الوصفات الفرعية",
     f"=SUM({SUB}!G5:G16)",
     "تكلفة حصة الفرعية × حصصها = دفعتها"),
    ("مجموع فحص الوجبة المجمعة",
     f"=SUM({CMB}!K5:K12)",
     "هامش الوجبة المجمعة ووفر العميل متسقان"),
    ("مجموع فحص طرق البيع والتوصيل",
     f"=SUM({CMB}!K40:K47)",
     "هامش طريقة البيع والتوصيل بعد العمولة والتوصيل متسق"),
    ("مجموع فحص سجلات الهامش المؤرخة",
     f"=SUM({SNP}!L5:L28)",
     "سعر البيع وقت التسجيل ناقص التكلفة وقت التسجيل يساوي الهامش وقت التسجيل"),
    ("فرق الفترة − موضح − الجزء غير الموضح",
     f"={PER}!B21",
     "إغلاق حساب التكلفة المتوقعة والفعلية"),
    ("اختبارات عائد غير صالحة",
     f"=SUM({YLD}!M5:M20)",
     "بعد التحضير لا يزيد عن قبله والمكون موجود"),
    ("أطباق بلا حدود تصنيف فئة",
     f"=COUNTA({REC}!A{R_FIRST}:A{R_LAST})-COUNT({REC}!Y{R_FIRST}:Y{R_LAST})",
     "كل طبق له حصة فئة وحد شعبية وخط هامش"),
    ("استهلاك المكونات المتوقع − التكلفة المتوقعة من الوصفات",
     f"={USG}!F39",
     "تفكيك المبيعات إلى مكونات يساوي التكلفة المتوقعة"),
    ("مجموع فحص سعر البيع المستهدف",
     f"=SUM({SLV}!M5:M24)",
     "السعر اللازم في النسبة المستهدفة يساوي التكلفة"),
    ("سجلات أسعار غير مرتبطة بمكون موجود",
     f'=COUNTIF({PRH}!F5:F44,"غير موجود")',
     "كل سجل سعر لمكون موجود"),
    ("تدقيقات حصص غير مرتبطة بطبق أو مكون موجود",
     f'=COUNTIF({AUD}!D5:D28,"غير موجود")+COUNTIF({AUD}!F5:F28,"غير موجود")',
     "كل تدقيق مرتبط بطبق ومكون موجودين"),
    ("حصص تحضير سالبة",
     f'=COUNTIF({PRP}!E5:E24,"<0")',
     "حصص التحضير لا تكون سالبة"),
]
for i, (name, formula, meaning) in enumerate(checks):
    r = 5 + i
    put(ws, r, 1, name, align="right", bold=True)
    put(ws, r, 2, formula, fill=BLUE, fmt='0.0000', bold=True)
    put(ws, r, 3, f'=IF(ABS($B{r})<0.005,"✓ متوازن","✗ راجع")', fill=BLUE, bold=True)
    put(ws, r, 4, meaning, align="right")
# ---------------------------------------------------------------- 19 guide (last)
ws = wb.create_sheet("الدليل")
setup(ws, "دليل الاستخدام (SAMPLE)",
      "الرئيسية أولا وهذا الدليل أخيرا — أصفر ادخال وأزرق معادلة حية",
      [110], landscape=False)
instructions = [
    "طريقة الاستخدام:",
    "كل التواريخ في هذا الملف بصيغة يوم/شهر/سنة، مثال: 01/12/2026، وهي خلايا تاريخ حقيقية في Excel وليست نصا. الخلايا الصفراء للإدخال والزرقاء للمعادلات، فلا تكتب فوق الخلايا الزرقاء.",
    "1) ورقة عمل المكونات: حدث تكلفة وحدة كل مكون من آخر فاتورة شراء، شاملة ما تريد تحميله على التكلفة.",
    "2) ورقة عمل بنود الوصفة: اكتب الكمية الصافية لكل دفعة ونسبة هالك التحضير والتقليم. الكمية الإجمالية المطلوب شراؤها تحسب تلقائيا.",
    "3) ورقة عمل الوصفات: اكتب سعر البيع قبل الضريبة أو صافي ما يصلك فعلا، والوحدات المباعة في الفترة، وعدد الحصص الناتجة من الدفعة، وتكلفة التغليف للطبق الواحد. الأعمدة المساعدة الأخيرة تحسب عدد أطباق الفئة وحصة الطبق من مبيعات فئته وحد الشعبية ومتوسط هامش الفئة المرجح بالمبيعات.",
    "4) تصنيف أطباق القائمة يتم داخل كل فئة على حدة: حد الشعبية يساوي 70% في (100 مقسومة على عدد أطباق الفئة) كنسبة من وحدات الفئة المباعة، ومتوسط هامش الفئة مرجح بالمبيعات. استخدم مبيعات فترة من 4 إلى 12 أسبوعا. الأجور غير داخلة في الهامش، وإذا كانت الفئة أقل من 3 أطباق فالنتيجة غير مؤكدة لقلة عدد الأطباق. الإجراء المقترح: الطبق النجم الشعبي عالي الهامش حافظ على جودته وظهوره، والشعبي منخفض الهامش ارفع هامشه بحذر، وغير الشعبي عالي الهامش زود ظهوره في القائمة، وضعيف الأداء حسنه أو احذفه.",
    "5) التكلفة المتوقعة من الوصفات للمكونات فقط دون تغليف، والتكلفة الفعلية من المخزون تساوي مخزون أول الفترة زائد المشتريات ناقص مخزون آخر الفترة. إيراد الفترة المدخل هو أساس النسب، وإذا كان صفرا فيستخدم إيراد الأطباق. سجل الهالك الموضح سببه سببه موجود في ورقة عمل سجل الهالك، والجزء غير الموضح راجعه بهدوء. الفرق الأكبر من 2% من الإيراد يستحق المراجعة، ولا يعني وحده وجود سرقة.",
    "6) اختبارات نسبة الاستفادة: زن المكون قبل التحضير وبعده للدفعة نفسها وكرر القياس. قارن نسبة الهالك المقترحة بنسبة الهالك في بنود الوصفة قبل تغييرها.",
    "7) الصفوف الفارغة في كل جدول جاهزة للإضافة بالمعادلات نفسها. املأ الخلايا الصفراء فقط.",
    "8) تكلفة التغليف لكل طبق موجودة في ورقة عمل الوصفات، والوصفات الفرعية تدخل كبند نوعه وصفة فرعية، والوجبات المجمعة وطرق البيع والتوصيل وسجلات الهامش المؤرخة لكل منها ورقة عمل خاصة.",
    "9) سيناريو الزيادة المفاجئة في سعر مكون: اكتب كود المكون ونسبة زيادة إضافية فوق الزيادة العامة في تكلفة المكونات. في هذا الملف تطبق الزيادة على بنود المكون المباشرة، أما في تطبيق الويب فتصل إلى الأطباق عن طريق الوصفات الفرعية أيضا.",
    "10) سجل أسعار المكونات: سجل سعر كل مكون بتاريخه والمورد، فأحدث سجل مؤرخ هو التكلفة الحالية، وبلا سجل تستخدم التكلفة الأساسية في ورقة عمل المكونات. حد قدم السعر بالأيام في أعلى ورقة عمل سجل الأسعار، والسعر الأقدم منه يظهر في حالة السعر بالمكونات. عند تغير المورد أعد اختبار نسبة الاستفادة.",
    "11) استهلاك المكونات المتوقع يفكك الوحدات المباعة إلى كميات مكونات شاملة الهالك مرتبة بالترتيب والقيمة، وأكبر خمسة مكونات هي محركات التكلفة. في هذا الملف يحل مستوى واحد من الوصفات الفرعية، أما تطبيق الويب فيحل الوصفات الفرعية المتداخلة كاملة.",
    "12) سعر البيع المستهدف: غير نسبة تكلفة الطعام المستهدفة في أعلى الورقة، فيعرض السعر اللازم دون تغليف وشاملا التغليف والفرق عن السعر الحالي وسعرا مقترحا مقربا لأقرب 5 جنيهات لأعلى مع النسبة الناتجة عنده.",
    "13) تدقيق الحصص: اكتب كمية بطاقة الوصفة والكمية الفعلية بالجرام أو الوحدة، والانحراف الذي يتجاوز 5% يظهر كحالة تحتاج مراجعة، وسجل المدقق والإجراء.",
    "14) ورقة التحضير: اكتب الحصص المتوقعة لكل طبق بالأصفر، أو اتركها فارغة ليستخدم المباع في المعامل أعلى الورقة، ثم اطبع كميات تحضير المكونات أسفل الورقة وسلمها للمطبخ.",
    "حدود هذا الملف بصراحة: التكلفة هنا تكلفة مكونات فقط، والتكلفة المتوقعة من الوصفات لا تشمل التغليف، والهامش قبل الأجور والإيجار والطاقة والعمولات، فليس صافي ربح.",
    "كل البيانات SAMPLE تجريبية خيالية للتعليم. من تصميم محاسب وبمساعدة الذكاء الاصطناعي. Ahmed Ezzat Ahmed, Cairo & Remote.",
    "Portfolio: https://ahmedezzat72.github.io/  •  GitHub: https://github.com/ahmedezzat72",
]
for i, line in enumerate(instructions):
    ws.merge_cells(start_row=5 + i, start_column=1, end_row=5 + i, end_column=1)
    c = put(ws, 5 + i, 1, line, align="right", bold=(i == 0))
    c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
    ws.row_dimensions[5 + i].height = 36

# dashboard chart now that recipes exist
dash = wb["الرئيسية"]
data = Reference(wb["الوصفات"], min_col=9, min_row=4, max_row=R_FIRST + len(RECIPES) - 1)
cats = Reference(wb["الوصفات"], min_col=2, min_row=R_FIRST, max_row=R_FIRST + len(RECIPES) - 1)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.legend = None
dash.add_chart(chart, "A17")
put(dash, 35, 1, "روابط الأوراق عمل — اضغط للانتقال:", bold=True, align="right")
for i, name in enumerate(wb.sheetnames):
    r = 36 + i
    c = put(dash, r, 1, name, align="right", bold=True)
    c.hyperlink = f"#'{name}'!A1"
    c.font = Font(name="Calibri", size=11, bold=True, color="315F8F", underline="single")
    put(dash, r, 2, "افتح", align="center")

wb.active = wb["الرئيسية"]
wb.save(OUT)
print(f"saved {OUT} sheets={wb.sheetnames}")
