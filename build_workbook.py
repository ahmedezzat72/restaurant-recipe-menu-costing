#!/usr/bin/env python3
"""Build restaurant-recipe-menu-costing.xlsx — 7 Arabic RTL sheets, SAMPLE data.

Yellow cells = inputs you may edit. Blue cells = live formulas (do not type over).
Dish cost = SUM of BOM line costs / portions. Line cost uses waste gross-up:
gross qty = net qty / (1 - waste%). Classification = median popularity x median margin.
"""
from pathlib import Path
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
    ("R01", "برجر لحم كلاسيك", "رئيسي", 225, 420, 1),
    ("R02", "دجاج مقرمش", "رئيسي", 195, 510, 1),
    ("R03", "باستا كريمة بالدجاج", "رئيسي", 210, 180, 1),
    ("R04", "أرز دجاج مشوي", "رئيسي", 165, 380, 1),
    ("R05", "سلطة سيزر بالدجاج", "سلطات", 160, 140, 1),
    ("R06", "بطاطس بالجبن", "جانبي", 95, 460, 1),
    ("R07", "براوني شوكولاتة", "حلو", 85, 95, 1),
    ("R08", "شكشوكة بالجبن", "فطور", 75, 70, 1),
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
]

OLIVE = "22331C"; OLIVE2 = "49662F"; SAFFRON = "E8A90C"; CREAM = "FFF8E8"
YELLOW = PatternFill("solid", fgColor="FFF3B0")   # input
BLUE = PatternFill("solid", fgColor="DDEBF7")     # formula
HEAD_FILL = PatternFill("solid", fgColor=OLIVE)
TITLE_FILL = PatternFill("solid", fgColor=OLIVE)
ACCENT_FILL = PatternFill("solid", fgColor=SAFFRON)
thin = Side(style="thin", color="D9C99E")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
MONEY = '#,##0.00'; MONEY0 = '#,##0'; PCT = '0.0%'; QTY = '0.0000'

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
    ws.oddHeader.center.text = "تكلفة الوصفات وهندسة القائمة — SAMPLE"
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
    c = ws["A2"]; c.value = subtitle
    c.font = Font(name="Calibri", size=11, bold=True, color=OLIVE)
    c.fill = ACCENT_FILL; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 26
    ws.merge_cells(f"A3:{last}3")
    c = ws["A3"]; c.value = "أصفر = إدخال تعدّله بنفسك  •  أزرق = معادلة حية لا تكتب فوقها  •  كل البيانات SAMPLE خيالية"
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
R_FIRST, R_LAST = 5, 24          # recipes incl. spare rows
I_FIRST, I_LAST = 5, 36          # ingredients incl. spare rows
B_FIRST, B_LAST = 5, 72          # BOM lines incl. spare rows

# ---------------------------------------------------------------- 1 dashboard
ws = wb.active; ws.title = "لوحة المؤشرات"
setup(ws, "لوحة المؤشرات — تكلفة الوصفات وهندسة القائمة (SAMPLE)",
      "كل رقم هنا معادلة حية من شيتات المكونات والوصفات وبنود الوصفة",
      [34, 22, 34, 22, 30])
kpis = [
    ("عدد الأطباق", f"=COUNTA({REC}!A{R_FIRST}:A{R_LAST})", MONEY0),
    ("عدد المكونات", f"=COUNTA({ING}!A{I_FIRST}:A{I_LAST})", MONEY0),
    ("إيراد الفترة (ج.م)", f"=SUM({REC}!L{R_FIRST}:L{R_LAST})", MONEY),
    ("تكلفة مكونات الفترة (ج.م)", f"=SUM({REC}!M{R_FIRST}:M{R_LAST})", MONEY),
    ("هامش بعد المكونات (ج.م)", f"=SUM({REC}!N{R_FIRST}:N{R_LAST})", MONEY),
    ("تكلفة طعام مرجّحة", f"=IF(SUM({REC}!L{R_FIRST}:L{R_LAST})=0,\"\",SUM({REC}!M{R_FIRST}:M{R_LAST})/SUM({REC}!L{R_FIRST}:L{R_LAST}))", PCT),
    ("وسيط الشعبية (وحدة)", f"=MEDIAN({REC}!E{R_FIRST}:E{R_LAST})", MONEY0),
    ("وسيط هامش الطبق (ج.م)", f"=MEDIAN({REC}!J{R_FIRST}:J{R_LAST})", MONEY),
    ("⭐ نجوم", f"=COUNTIF({REC}!O{R_FIRST}:O{R_LAST},\"*نجم*\")", MONEY0),
    ("🐎 خيول شغل", f"=COUNTIF({REC}!O{R_FIRST}:O{R_LAST},\"*حصان*\")", MONEY0),
    ("🧩 ألغاز", f"=COUNTIF({REC}!O{R_FIRST}:O{R_LAST},\"*لغز*\")", MONEY0),
    ("🐕 كلاب", f"=COUNTIF({REC}!O{R_FIRST}:O{R_LAST},\"*كلب*\")", MONEY0),
    ("الأعلى ربح فترة", f"=IFERROR(INDEX({REC}!B{R_FIRST}:B{R_LAST},MATCH(MAX({REC}!N{R_FIRST}:N{R_LAST}),{REC}!N{R_FIRST}:N{R_LAST},0)),\"\")", None),
    ("أعلى ربح فترة (ج.م)", f"=MAX({REC}!N{R_FIRST}:N{R_LAST})", MONEY),
]
header_row(ws, 4, ["المؤشر", "القيمة", "المؤشر", "القيمة", "ملحوظة"])
notes = ["الهامش بعد المكونات فقط —", "بدون أجور وإيجار وطاقة.", "",
         "التصنيف: وسيط الشعبية ×", "وسيط هامش الطبق.", "",
         "عدّل الأصفر في الشيتات", "التالية وستتحدث اللوحة.", "",
         "راجع شيت الفحوصات قبل", "اعتماد أي رقم.", "", "", ""]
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
data = Reference(wb["لوحة المؤشرات"], min_col=2, min_row=4, max_row=5)  # placeholder replaced below
ws2_ref = None
# chart data is added after recipes sheet exists (see end)

# ---------------------------------------------------------------- 2 ingredients
ws = wb.create_sheet("المكونات")
setup(ws, "المكونات وتكلفة الوحدة (SAMPLE)",
      "عدّل تكلفة الوحدة بالأصفر وستُعاد تكلفة كل طبق يستخدم المكوّن — الصفوف الفارغة أسفل الجدول للإضافة",
      [12, 26, 18, 12, 18, 18])
header_row(ws, 4, ["الكود", "المكوّن", "الفئة", "الوحدة", "تكلفة الوحدة (ج.م)", "بنود تستخدمه"])
for idx in range(I_FIRST, I_LAST + 1):
    seed = INGREDIENTS[idx - I_FIRST] if idx - I_FIRST < len(INGREDIENTS) else (None,) * 5
    for col, val in enumerate(seed, 1):
        put(ws, idx, col, val, fill=YELLOW, fmt=MONEY if col == 5 else None,
            align="right" if col in (2, 3) else "center")
    put(ws, idx, 6, f'=IF($A{idx}="","",COUNTIF({BOM}!$D${B_FIRST}:$D${B_LAST},$A{idx}))', fill=BLUE, fmt=MONEY0)
dv = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0",
                    prompt="تكلفة الوحدة لا تكون سالبة", showErrorMessage=True)
ws.add_data_validation(dv); dv.add(f"E{I_FIRST}:E{I_LAST}")

# ---------------------------------------------------------------- 3 recipes
ws = wb.create_sheet("الوصفات")
setup(ws, "الوصفات: تكلفة الطبق والهامش والتصنيف (SAMPLE)",
      "تكلفة الدفعة = مجموع بنود الوصفة • تكلفة الطبق = الدفعة ÷ الحصص الناتجة • التصنيف بوسيط الشعبية والهامش",
      [10, 26, 14, 13, 13, 11, 15, 14, 13, 13, 11, 15, 16, 15, 16, 13, 13])
header_row(ws, 4, ["الكود", "الطبق", "الفئة", "سعر البيع", "وحدات مباعة", "حصص ناتجة",
                   "تكلفة الدفعة", "تكلفة الطبق", "تكلفة طعام %", "هامش الطبق", "هامش %",
                   "إيراد الفترة", "مكونات الفترة", "ربح الفترة", "التصنيف", "فحص حصص", "|فحص|"])
for idx in range(R_FIRST, R_LAST + 1):
    seed = RECIPES[idx - R_FIRST] if idx - R_FIRST < len(RECIPES) else (None,) * 6
    for col, val in enumerate(seed, 1):
        fmt = MONEY if col == 4 else (MONEY0 if col in (5, 6) else None)
        put(ws, idx, col, val, fill=YELLOW, fmt=fmt, align="right" if col in (2, 3) else "center")
    med_s = f"MEDIAN($E${R_FIRST}:$E${R_LAST})"; med_m = f"MEDIAN($J${R_FIRST}:$J${R_LAST})"
    formulas = {
        7:  (f'=IF($A{idx}="","",SUMIFS({BOM}!$K${B_FIRST}:$K${B_LAST},{BOM}!$B${B_FIRST}:$B${B_LAST},$A{idx}))', MONEY),
        8:  (f'=IF($A{idx}="","",IF($F{idx}<=0,"",$G{idx}/$F{idx}))', MONEY),
        9:  (f'=IF(OR($A{idx}="",$D{idx}<=0),"",$H{idx}/$D{idx})', PCT),
        10: (f'=IF($A{idx}="","",$D{idx}-$H{idx})', MONEY),
        11: (f'=IF(OR($A{idx}="",$D{idx}<=0),"",$J{idx}/$D{idx})', PCT),
        12: (f'=IF($A{idx}="","",$D{idx}*$E{idx})', MONEY),
        13: (f'=IF($A{idx}="","",$H{idx}*$E{idx})', MONEY),
        14: (f'=IF($A{idx}="","",$J{idx}*$E{idx})', MONEY),
        15: (f'=IF($A{idx}="","",IF(AND($E{idx}>={med_s},$J{idx}>={med_m}),"⭐ نجم",'
             f'IF($E{idx}>={med_s},"🐎 حصان شغل",IF($J{idx}>={med_m},"🧩 لغز","🐕 كلب"))))', None),
        16: (f'=IF($A{idx}="","",$H{idx}*$F{idx}-$G{idx})', '0.0000'),
        17: (f'=IF($A{idx}="","",ABS($P{idx}))', '0.0000'),
    }
    for col, (f, fmt) in formulas.items():
        put(ws, idx, col, f, fill=BLUE, fmt=fmt, bold=(col in (8, 10, 15)))
dv = DataValidation(type="decimal", operator="greaterThan", formula1="0", showErrorMessage=True,
                    prompt="سعر البيع والحصص أكبر من صفر")
ws.add_data_validation(dv); dv.add(f"D{R_FIRST}:D{R_LAST}"); dv.add(f"F{R_FIRST}:F{R_LAST}")

# ---------------------------------------------------------------- 4 BOM lines
ws = wb.create_sheet("بنود الوصفة")
setup(ws, "بنود الوصفة BOM: كمية صافية + هالك = تكلفة بند (SAMPLE)",
      "الكمية الإجمالية = الصافية ÷ (1 − الهالك) • تكلفة البند = الإجمالية × تكلفة وحدة المكوّن",
      [10, 11, 24, 11, 24, 10, 14, 11, 15, 15, 15, 12])
header_row(ws, 4, ["كود البند", "كود الوصفة", "الوصفة", "كود المكوّن", "المكوّن", "الوحدة",
                   "كمية صافية", "هالك %", "كمية إجمالية", "تكلفة الوحدة", "تكلفة البند", "فحص يتيم"])
for idx in range(B_FIRST, B_LAST + 1):
    seed = LINES[idx - B_FIRST] if idx - B_FIRST < len(LINES) else None
    vals = {1: seed[0] if seed else None, 2: seed[1] if seed else None,
            4: seed[2] if seed else None, 7: seed[3] if seed else None,
            8: (seed[4] / 100) if seed else None}
    for col in (1, 2, 4, 7, 8):
        fmt = QTY if col == 7 else (PCT if col == 8 else None)
        put(ws, idx, col, vals[col], fill=YELLOW, fmt=fmt)
    formulas = {
        3:  (f'=IF($B{idx}="","",IFERROR(INDEX({REC}!$B${R_FIRST}:$B${R_LAST},MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),"غير موجودة"))', None),
        5:  (f'=IF($D{idx}="","",IFERROR(INDEX({ING}!$B${I_FIRST}:$B${I_LAST},MATCH($D{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),"غير موجود"))', None),
        6:  (f'=IF($D{idx}="","",IFERROR(INDEX({ING}!$D${I_FIRST}:$D${I_LAST},MATCH($D{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),""))', None),
        9:  (f'=IF(OR($A{idx}="",$G{idx}=""),"",$G{idx}/(1-MIN(0.95,MAX(0,$H{idx}))))', QTY),
        10: (f'=IF($D{idx}="","",IFERROR(INDEX({ING}!$E${I_FIRST}:$E${I_LAST},MATCH($D{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0)),0))', MONEY),
        11: (f'=IF($A{idx}="","",$I{idx}*$J{idx})', MONEY),
        12: (f'=IF($A{idx}="","",IF(OR(ISNA(MATCH($B{idx},{REC}!$A${R_FIRST}:$A${R_LAST},0)),'
             f'ISNA(MATCH($D{idx},{ING}!$A${I_FIRST}:$A${I_LAST},0))),1,0))', MONEY0),
    }
    for col, (f, fmt) in formulas.items():
        put(ws, idx, col, f, fill=BLUE, fmt=fmt, bold=(col == 11),
            align="right" if col in (3, 5) else "center")
dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="0.95",
                    showErrorMessage=True, prompt="الهالك بين 0% و95%")
ws.add_data_validation(dv); dv.add(f"H{B_FIRST}:H{B_LAST}")

# ---------------------------------------------------------------- 5 menu engineering
ws = wb.create_sheet("هندسة القائمة")
setup(ws, "هندسة القائمة: نجوم / خيول شغل / ألغاز / كلاب (SAMPLE)",
      "الشعبية والهامش يقارنان بوسيط القائمة — التوصية بداية نقاش لا قرار تلقائي",
      [10, 26, 15, 15, 14, 16, 58])
header_row(ws, 4, ["الكود", "الطبق", "وحدات مباعة", "هامش الطبق", "تكلفة طعام %", "التصنيف", "التوصية العملية"])
for n, idx in enumerate(range(R_FIRST, R_LAST + 1)):
    r = idx
    put(ws, r, 1, f'=IF({REC}!$A{idx}="","",{REC}!$A{idx})', fill=BLUE)
    put(ws, r, 2, f'=IF($A{r}="","",{REC}!$B{idx})', fill=BLUE, align="right", bold=True)
    put(ws, r, 3, f'=IF($A{r}="","",{REC}!$E{idx})', fill=BLUE, fmt=MONEY0)
    put(ws, r, 4, f'=IF($A{r}="","",{REC}!$J{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 5, f'=IF($A{r}="","",{REC}!$I{idx})', fill=BLUE, fmt=PCT)
    put(ws, r, 6, f'=IF($A{r}="","",{REC}!$O{idx})', fill=BLUE, bold=True)
    put(ws, r, 7, f'=IF($A{r}="","",IF(ISNUMBER(SEARCH("نجم",$F{r})),"حافظ على الجودة وأبرزه في القائمة",'
                  f'IF(ISNUMBER(SEARCH("حصان",$F{r})),"راجع الهالك وحجم الحصة أو ارفع السعر بحذر",'
                  f'IF(ISNUMBER(SEARCH("لغز",$F{r})),"روّج له وصوّره وجرّب موضعًا أوضح في القائمة",'
                  f'"أعد تصميمه أو احذفه وحرّر مساحة القائمة"))))', fill=BLUE, align="right")

# ---------------------------------------------------------------- 6 scenarios
ws = wb.create_sheet("سيناريوهات الأسعار")
setup(ws, "سيناريوهات الأسعار والحساسية (SAMPLE)",
      "غيّر النسبتين الصفراوين فقط — البيانات الأصلية لا تُلمس • السعر المقترح = تكلفة السيناريو ÷ 32%",
      [10, 26, 14, 15, 13, 14, 15, 14, 14, 17, 12])
# scenario inputs replace the legend row on this sheet
ws.unmerge_cells("A3:K3")
ws.merge_cells("E3:K3")
put(ws, 3, 5, "أصفر = إدخال  •  أزرق = معادلة حية  •  SAMPLE", align="center")
put(ws, 3, 1, "تضخم المكونات", bold=True, align="right")
put(ws, 3, 2, 0.10, fill=YELLOW, fmt=PCT, bold=True)
put(ws, 3, 3, "تغيير سعر البيع", bold=True, align="right")
put(ws, 3, 4, 0.05, fill=YELLOW, fmt=PCT, bold=True)
S_FIRST, S_LAST = 5, 24
header_row(ws, 4, ["الكود", "الطبق", "تكلفة حالية", "تكلفة سيناريو", "سعر حالي", "سعر سيناريو",
                   "طعام سيناريو %", "هامش سيناريو", "تغيّر الهامش", "سعر مقترح 32%", "|فحص|"])
for n, idx in enumerate(range(R_FIRST, R_LAST + 1)):
    r = S_FIRST + n
    put(ws, r, 1, f'=IF({REC}!$A{idx}="","",{REC}!$A{idx})', fill=BLUE)
    put(ws, r, 2, f'=IF($A{r}="","",{REC}!$B{idx})', fill=BLUE, align="right", bold=True)
    put(ws, r, 3, f'=IF($A{r}="","",{REC}!$H{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 4, f'=IF($A{r}="","",$C{r}*(1+$B$3))', fill=BLUE, fmt=MONEY)
    put(ws, r, 5, f'=IF($A{r}="","",{REC}!$D{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 6, f'=IF($A{r}="","",$E{r}*(1+$D$3))', fill=BLUE, fmt=MONEY)
    put(ws, r, 7, f'=IF(OR($A{r}="",$F{r}<=0),"",$D{r}/$F{r})', fill=BLUE, fmt=PCT)
    put(ws, r, 8, f'=IF($A{r}="","",$F{r}-$D{r})', fill=BLUE, fmt=MONEY, bold=True)
    put(ws, r, 9, f'=IF($A{r}="","",$H{r}-{REC}!$J{idx})', fill=BLUE, fmt=MONEY)
    put(ws, r, 10, f'=IF($A{r}="","",$D{r}/0.32)', fill=BLUE, fmt=MONEY)
    put(ws, r, 11, f'=IF($A{r}="","",ABS($H{r}-($F{r}-$D{r}))+ABS($D{r}-$C{r}*(1+$B$3))+ABS($F{r}-$E{r}*(1+$D$3)))',
        fill=BLUE, fmt='0.0000')

# ---------------------------------------------------------------- 7 checks
ws = wb.create_sheet("الفحوصات والتعليمات")
setup(ws, "فحوصات صفر-فرق والتعليمات (SAMPLE)",
      "لو أي فحص ليس صفرًا / ليس ✓ — لا تعتمد الأرقام حتى تعرف السبب",
      [52, 22, 20, 52], landscape=False)
header_row(ws, 4, ["الفحص", "الفرق", "الحالة", "معناه"])
checks = [
    ("مجموع بنود BOM − مجموع تكلفة الدفعات",
     f"=SUM({BOM}!K{B_FIRST}:K{B_LAST})-SUM({REC}!G{R_FIRST}:G{R_LAST})",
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
    ("أطباق مصنّفة − عدد الأطباق",
     f"=SUMPRODUCT(--({REC}!O{R_FIRST}:O{R_LAST}<>\"\"))-COUNTA({REC}!A{R_FIRST}:A{R_LAST})",
     "كل طبق له تصنيف واحد"),
    ("بنود يتيمة (وصفة/مكوّن غير موجود)",
     f"=SUM({BOM}!L{B_FIRST}:L{B_LAST})",
     "لا بند يشير لكود غير موجود"),
]
for i, (name, formula, meaning) in enumerate(checks):
    r = 5 + i
    put(ws, r, 1, name, align="right", bold=True)
    put(ws, r, 2, formula, fill=BLUE, fmt='0.0000', bold=True)
    put(ws, r, 3, f'=IF(ABS($B{r})<0.005,"✓ صفر فرق","✗ راجع")', fill=BLUE, bold=True)
    put(ws, r, 4, meaning, align="right")
instructions = [
    "طريقة الاستخدام:",
    "1) شيت المكونات: حدّث تكلفة وحدة كل مكوّن من آخر فاتورة شراء (شاملة ما تريد تحميله).",
    "2) شيت بنود الوصفة: كمية صافية لكل دفعة + هالك تحضير/تقليم %. الكمية الإجمالية تُحسب تلقائيًا.",
    "3) شيت الوصفات: سعر البيع والوحدات المباعة بالفترة والحصص الناتجة من الدفعة (Yield).",
    "4) شيت هندسة القائمة: راجع التصنيف والتوصية، وشيت السيناريوهات: جرّب تضخمًا وتغيير سعر.",
    "5) الصفوف الفارغة في كل جدول جاهزة للإضافة بنفس المعادلات — املأ الأصفر فقط.",
    "حدود صريحة: التكلفة مكونات فقط، والهامش قبل الأجور والإيجار والطاقة والعمولات؛ ليس صافي ربح.",
    "كل البيانات SAMPLE خيالية للتعليم. من تصميم محاسب وبمساعدة ذكاء اصطناعي — Ahmed Ezzat Ahmed, Cairo & Remote.",
    "Portfolio: https://ahmedezzat72.github.io/  •  GitHub: https://github.com/ahmedezzat72",
]
r0 = 5 + len(checks) + 1
for i, line in enumerate(instructions):
    ws.merge_cells(start_row=r0 + i, start_column=1, end_row=r0 + i, end_column=4)
    c = put(ws, r0 + i, 1, line, align="right", bold=(i == 0))
    ws.row_dimensions[r0 + i].height = 24

# dashboard chart now that recipes exist
dash = wb["لوحة المؤشرات"]
data = Reference(wb["الوصفات"], min_col=9, min_row=4, max_row=R_FIRST + len(RECIPES) - 1)
cats = Reference(wb["الوصفات"], min_col=2, min_row=R_FIRST, max_row=R_FIRST + len(RECIPES) - 1)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.legend = None
dash.add_chart(chart, "A13")

wb.active = wb["لوحة المؤشرات"]
wb.save(OUT)
print(f"saved {OUT} sheets={wb.sheetnames}")
