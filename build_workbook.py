#!/usr/bin/env python3
"""Build bank-reconciliation-control.xlsx — VaultRecon v3 (2026-12-28).

10 Arabic RTL sheets (Home first linked, guide last), yellow = input, blue = formula, live SUMIFS/COUNTIFS,
40 rows per ledger (13 SAMPLE seed + spare), A4 print setup, no macros,
no external links. Seed mirrors index.html exactly (as-of 2026-12-31):
statement 187,000 + DIT 28,050 - outstanding 26,450 - bank error 2,000
= book 200,475 + interest 1,275 - charges 450 - direct debit 6,200
- NSF 8,500 = adjusted 186,600 on both sides, difference 0.00.
"""
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

AS_OF = date(2026, 12, 31)
OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name(
    "bank-reconciliation-control.xlsx")

INK = "0B3D2E"
YELLOW = PatternFill("solid", fgColor="FFF2A8")   # input
BLUE = PatternFill("solid", fgColor="DCEEFF")     # formula
HEAD_FILL = PatternFill("solid", fgColor=INK)
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=INK)
HEAD_FONT = Font(name="Calibri", size=11, bold=True, color="FFFDF4")
BOLD = Font(name="Calibri", size=11, bold=True, color=INK)
NORMAL = Font(name="Calibri", size=11)
THIN = Side(style="thin", color="D8CDB0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00'
PCT = '0.0%'

TYPES = ["تحويل / إيداع وارد", "دفع / شيك صادر", "مصاريف بنكية", "فوائد دائنة",
         "خصم مباشر", "شيك مرتد (NSF)", "خطأ بنكي"]
METHODS = ["مرجع", "مبلغ+نافذة", "يدوي", "قيد منشأ", "اقتراح مبلغ"]
REVIEWS = ["قيد المراجعة", "تمت المراجعة", "يحتاج متابعة"]
EX_CLASSES = ["إيداع بالطريق", "شيك معلق", "مصاريف بنكية", "فوائد دائنة",
              "شيك مرتد NSF", "خصم مباشر", "خطأ بنكي",
              "غير مطابق بالكشف", "غير مطابق بالدفتر"]

# (amount, ref, desc, type, book_offset, bank_offset) — matched pairs
PAIRS = [
    (45000, "TRF-101", "تحصيل من عميل SAMPLE أ", TYPES[0], -12, -10),
    (-28500, "CHQ-2041", "دفع لمورد SAMPLE ب", TYPES[1], -15, -11),
    (32750, "TRF-118", "تحصيل من عميل SAMPLE ج", TYPES[0], -9, -8),
    (-12000, "TRF-RENT", "إيجار شهري SAMPLE", TYPES[1], -20, -20),
    (-19400, "CHQ-2055", "دفع لمورد SAMPLE د", TYPES[1], -7, -5),
    (21600, "DEP-330", "إيداع مبيعات SAMPLE", TYPES[0], -6, -6),
    (-3850, "DD-UTIL", "مرافق SAMPLE", TYPES[1], -14, -13),
    (15900, "TRF-142", "تحصيل من عميل SAMPLE هـ", TYPES[0], -3, -2),
]
BANK_ONLY = [
    (-450, "FEE-01", "مصاريف بنكية شهرية SAMPLE", TYPES[2], -2),
    (1275, "INT-01", "فوائد دائنة SAMPLE", TYPES[3], -1),
    (-6200, "DD-INS", "خصم مباشر تأمين غير مسجل SAMPLE", TYPES[4], -6),
    (2000, "ERR-01", "إيداع بالخطأ من البنك SAMPLE — يُعكس", TYPES[6], -12),
    (-8500, "NSF-01", "شيك عميل مرتد SAMPLE", TYPES[5], -4),
]
BOOK_ONLY = [
    (18400, "DEP-401", "إيداع بالطريق SAMPLE", TYPES[0], -1),
    (9650, "DEP-402", "إيداع بالطريق SAMPLE — متابعة", TYPES[0], -9),
    (-14200, "CHQ-2070", "شيك معلق لمورد SAMPLE", TYPES[1], -5),
    (-7350, "CHQ-2074", "شيك معلق SAMPLE — قيد المتابعة", TYPES[1], -38),
    (-4900, "CHQ-1988", "شيك قديم معلق SAMPLE — قديم ويحتاج متابعة", TYPES[1], -96),
]

bank_rows, book_rows = [], []
for i, (amt, ref, desc, typ, bo, ko) in enumerate(PAIRS, 1):
    book_rows.append((AS_OF + timedelta(days=bo), ref, desc + " (دفتر)", typ, amt, f"M{i}", "مرجع"))
    bank_rows.append((AS_OF + timedelta(days=ko), ref, desc + " (كشف)", typ, amt, f"M{i}", "مرجع"))
for amt, ref, desc, typ, off in BANK_ONLY:
    bank_rows.append((AS_OF + timedelta(days=off), ref, desc, typ, amt, "", ""))
for amt, ref, desc, typ, off in BOOK_ONLY:
    book_rows.append((AS_OF + timedelta(days=off), ref, desc, typ, amt, "", ""))

wb = Workbook()


def setup(ws, title, widths, landscape=True):
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False
    ws.title = title
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddHeader.center.text = "VaultRecon — رقابة التسوية البنكية SAMPLE"
    ws.oddFooter.center.text = "صفحة &P من &N — بيانات SAMPLE خيالية"
    return ws


def put(ws, cell, value, font=NORMAL, fill=None, fmt=None, align=None, border=True):
    c = ws[cell]
    c.value = value
    c.font = font
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    c.alignment = align or Alignment(vertical="center", wrap_text=True)
    if border:
        c.border = BORDER
    return c


def title_block(ws, title, note, last_col="H"):
    put(ws, "A1", title, TITLE_FONT, border=False)
    ws.merge_cells(f"A1:{last_col}1")
    ws.row_dimensions[1].height = 30
    put(ws, "A2", note, Font(name="Calibri", size=11, color="5C6D62"), border=False)
    ws.merge_cells(f"A2:{last_col}2")
    ws.row_dimensions[2].height = 34


# ---------------- 1) الرئيسية ----------------
ws = setup(wb.active, "الرئيسية", [34, 26, 74], landscape=False)
title_block(ws, "VaultRecon v3 — رقابة التسوية البنكية SAMPLE",
            "نظام صممه محاسب (Ahmed Ezzat Ahmed — Cairo & Remote) ببيانات SAMPLE خيالية بالكامل، "
            "كعرض تفاعلي بمساعدة أدوات ذكاء اصطناعي في البناء. ليس نظاما بنكيا ولا يتصل بأي بنك. "
            "الأصفر إدخال والأزرق معادلة حية.", "C")
put(ws, "A4", "الرصيد المعدل طرف البنك", BOLD)
put(ws, "B4", "='المطابقة والتسوية'!B9", BOLD, BLUE, MONEY)
put(ws, "A5", "الرصيد المعدل طرف الدفتر", BOLD)
put(ws, "B5", "='المطابقة والتسوية'!B17", BOLD, BLUE, MONEY)
put(ws, "A6", "الفرق (يجب 0.00)", BOLD)
put(ws, "B6", "='المطابقة والتسوية'!B18", BOLD, BLUE, MONEY)
put(ws, "A7", "بنود غير مطابقة", BOLD)
put(ws, "B7", "='لوحة وفحوصات'!B6", BOLD, BLUE, "0")
put(ws, "A9", "روابط الأوراق", BOLD, PatternFill("solid", fgColor="EAF6EF"))
ws.merge_cells("A9:C9")
HOME_LINKS = [
    ("إعدادات وأرصدة", "تاريخ التسوية والأرصدة والحد المسموح به"),
    ("كشف البنك", "بنود الكشف مع مسؤول وموعد متابعة ومستوى تصعيد المتابعة"),
    ("دفتر النقدية", "قيود الدفتر مع مسؤول وموعد متابعة ومستوى تصعيد المتابعة"),
    ("المطابقة والتسوية", "كشف التسوية من الطرفين"),
    ("عمر البنود والتنبيهات", "عمر البنود غير المطابقة غير المطابقة وتنبيهات حية"),
    ("لوحة وفحوصات", "مؤشرات و8 فحوصات الفرق الصفري"),
    ("بنود غير مطابقة وتشخيص الفرق", "تصنيف البند غير المطابقات وتشخيص الفروق"),
    ("الاعتماد والمتابعة", "من أعد التسوية ومن راجعها وطلبات تسوية بنود صغيرة وقواعد تصنيف"),
    ("الدليل", "شرح الاستخدام خطوة بخطوة"),
]
for i, (name, desc) in enumerate(HOME_LINKS):
    r = 10 + i
    c = put(ws, f"A{r}", name, BOLD)
    c.hyperlink = f"#{name}!A1"
    c.font = Font(name="Calibri", size=11, bold=True, color="0E5240", underline="single")
    put(ws, f"B{r}", "فتح الورقة", NORMAL)
    ws[f"B{r}"].hyperlink = f"#{name}!A1"
    put(ws, f"C{r}", desc, NORMAL)
    ws.row_dimensions[r].height = 26
GUIDE_ROWS = [
    ("الغرض", "مطابقة بنود كشف البنك مع قيود دفتر النقدية، وتصنيف البنود غير المطابقة وعمر البنود غير المطابقةها، "
               "حتى يتساوى الرصيد المعدل من الطرفين بفرق 0.00."),
    ("الألوان", "الأصفر = إدخال يدوي فقط. الأزرق = معادلة حية لا تُكتب فوقها."),
    ("قواعد المطابقة", "1) مرجع مطابق + مبلغ مطابق. 2) مبلغ مطابق داخل عدد أيام مسموح به لفرق التاريخ (في تطبيق الويب). "
                        "3) يدويًا بكتابة نفس رقم المطابقة (M1, M2…) في الطرفين. اختلاف المبلغ يمنع المطابقة."),
    ("بنود التسوية", "إيداع بالطريق وشيك معلق يعدلان طرف البنك. فوائد ومصاريف وخصم مباشر وشيك مرتد "
                      "تعدل طرف الدفتر. خطأ البنك يُعكس من طرف البنك ولا يسجل في الدفاتر."),
    ("بداية فترة جديدة", "انسخ الملف، حدث تاريخ التسوية والأرصدة الافتتاحية/الختامية في «إعدادات وأرصدة»، "
                          "وامسح الأعمدة الصفراء فقط في الكشف والدفتر (الصفوف الاحتياطية جاهزة بمعادلاتها)."),
    ("الأوراق", "إعدادات وأرصدة · كشف البنك · دفتر النقدية · المطابقة والتسوية · عمر البنود والتنبيهات · لوحة وفحوصات."),
    ("نسخة v3 بتاريخ 28/12/2026", "اقتراحات مطابقة مع درجة وأسباب لكل اقتراح وقبول مجموعة الاقتراحات فوق حد، متابعة بنود غير مطابقة "
     "بمسؤول وموعد وتصعيد المتابعة، اعتماد بشخص أعد التسوية وشخص راجعها مختلفين وأرقام فترة محفوظة، طلبات تسوية بنود صغيرة ضمن حد مسموح به "
     "بموافقة شخص آخر، قواعد تصنيف كلمات مفتاحية، رمز تحقق من التكرار، إثبات رصيد فترة، ووضع ليلي. "
     "بيانات v2 المحفوظة ونسخ JSON القديمة تقبل وتنتقل كما هي من دون فقد."),
    ("الاعتماد والمتابعة", "ورقة الاعتماد والمتابعة فيه من أعد التسوية ومن راجعها مختلفان وفحص فرق صفري، "
     "وطلبات تسوية بنود صغيرة لا تعتمد إلا بموافق مختلف عن المعد، وقواعد تصنيف. أعمدة المسؤول والموعد "
     "في الكشف والدفتر صفراء، ومستوى تصعيد المتابعة معادلة زرقاء حية."),
    ("البنود غير المطابقة", "ورقة بنود غير مطابقة وتشخيص الفرق يجمع كل تصنيف بعدد وقيمة حية من الكشف والدفتر، "
     "وعمود تصنيف البند غير المطابق في كل دفتر معادلة حية، وعمود حالة المراجعة إدخال أصفر مستقل عن المطابقة."),
    ("تنبيه", "كل الأسماء والأرقام SAMPLE. راجع البنود غير المطابقة فوق 30/90 يوما قبل أي اعتماد."),
]

# ---------------- 2) إعدادات وأرصدة ----------------
ws = setup(wb.create_sheet(), "إعدادات وأرصدة", [38, 24, 70], landscape=False)
title_block(ws, "إعدادات وأرصدة SAMPLE",
            "عدل الخلايا الصفراء فقط. الأرصدة الختامية كما تظهر في كشف البنك ودفتر النقدية قبل التسوية.", "C")
settings = [
    ("تاريخ التسوية", AS_OF, "dd/mm/yyyy", "أساس حساب عمر البنود غير المطابقة"),
    ("حد فرق التاريخ للمطابقة بالمبلغ (أيام)", 5, "0", "تُستخدم في المطابقة الآلية بتطبيق الويب"),
    ("رصيد البنك الافتتاحي", 147375, MONEY, "بداية الفترة"),
    ("رصيد الدفتر الافتتاحي", 147375, MONEY, "بداية الفترة"),
    ("رصيد كشف البنك الختامي", 187000, MONEY, "قبل التسوية"),
    ("رصيد دفتر النقدية الختامي", 200475, MONEY, "قبل التسوية"),
    ("حد مسموح به اقتراح التسوية", 500, MONEY, "بند كشف اصغر منه يقترح تسويته بموافقة شخص آخر"),
]
for i, (label, val, fmt, note) in enumerate(settings):
    r = 4 + i
    put(ws, f"A{r}", label, BOLD)
    put(ws, f"B{r}", val, NORMAL, YELLOW, fmt)
    put(ws, f"C{r}", note)
    ws.row_dimensions[r].height = 26
# B4=asOf B5=window B6=openBank B7=openBook B8=stmt B9=book B10=tolerance
put(ws, "A12", "فحص سريع: صافي حركة الكشف المتوقع (ختامي − افتتاحي)", BOLD)
put(ws, "B12", "=B8-B6", BOLD, BLUE, MONEY)
put(ws, "A13", "فحص سريع: صافي حركة الدفتر المتوقع (ختامي − افتتاحي)", BOLD)
put(ws, "B13", "=B9-B7", BOLD, BLUE, MONEY)
put(ws, "A14", "إثبات رصيد الفترة من الافتتاحي إلى الختامي كشف: افتتاحي + صافي بنود الكشف − ختامي (يجب أن يكون صفرا)", BOLD)
put(ws, "B14", "=B6+SUM('كشف البنك'!E5:E44)-B8", BOLD, BLUE, MONEY)
put(ws, "A15", "إثبات رصيد الفترة من الافتتاحي إلى الختامي دفتر: افتتاحي + صافي قيود الدفتر − ختامي (يجب أن يكون صفرا)", BOLD)
put(ws, "B15", "=B7+SUM('دفتر النقدية'!E5:E44)-B9", BOLD, BLUE, MONEY)

# ---------------- 3+4) ledgers ----------------
HEADERS = ["التاريخ", "المرجع", "الوصف SAMPLE", "النوع", "المبلغ (+ وارد / − صادر)",
           "رقم المطابقة", "طريقة المطابقة", "الحالة", "القيمة المطلقة", "العمر (يوم)", "فئة العمر",
           "حالة المراجعة", "تصنيف البند غير المطابق", "مسؤول المتابعة", "موعد المتابعة", "مستوى تصعيد المتابعة"]
FIRST, LAST = 5, 44  # 40 rows: 13 seed + 27 spare


def ledger(title, rows_data, note, side="bank"):
    ws = setup(wb.create_sheet(), title, [14, 15, 44, 22, 24, 14, 16, 14, 17, 12, 14, 17, 20, 20, 15, 24])
    title_block(ws, title + " — SAMPLE", note, "P")
    for j, h in enumerate(HEADERS, 1):
        c = ws.cell(row=4, column=j, value=h)
        c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BORDER
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[4].height = 36
    for i in range(FIRST, LAST + 1):
        data = rows_data[i - FIRST] if i - FIRST < len(rows_data) else (None,) * 7
        for j, val in enumerate(data, 1):
            c = ws.cell(row=i, column=j, value=val if val != "" else None)
            c.font, c.fill, c.border = NORMAL, YELLOW, BORDER
            c.alignment = Alignment(vertical="center", wrap_text=(j == 3))
        follow = {"CHQ-1988": -7, "CHQ-2074": 3, "DEP-402": 2, "NSF-01": 4}
        review = ws.cell(row=i, column=12,
                         value=(("تمت المراجعة" if data[5] else
                                 "يحتاج متابعة" if data[1] in follow else "قيد المراجعة")
                                if data[0] else None))
        owner = ws.cell(row=i, column=14,
                        value="مسؤول متابعة SAMPLE" if data[1] in follow else None)
        owner.font, owner.fill, owner.border = NORMAL, YELLOW, BORDER
        due = ws.cell(row=i, column=15,
                      value=(AS_OF + timedelta(days=follow[data[1]])) if data[1] in follow else None)
        due.font, due.fill, due.border = NORMAL, YELLOW, BORDER
        due.number_format = "dd/mm/yyyy"
        review.font, review.fill, review.border = NORMAL, YELLOW, BORDER
        review.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=i, column=1).number_format = "dd/mm/yyyy"
        ws.cell(row=i, column=5).number_format = MONEY
        formulas = {
            8: f'=IF($A{i}="","",IF($F{i}="","غير مطابق","مطابق"))',
            9: f'=IF($A{i}="","",ABS($E{i}))',
            10: f'=IF($A{i}="","",\'إعدادات وأرصدة\'!$B$4-$A{i})',
            11: (f'=IF($A{i}="","",IF($J{i}<=7,"0-7",IF($J{i}<=30,"8-30",'
                 f'IF($J{i}<=60,"31-60",IF($J{i}<=90,"61-90","90+")))))'),
            13: (f'=IF($A{i}="","",IF($F{i}<>"","",'
                 + (f'IF($D{i}="خطأ بنكي","خطأ بنكي",IF($D{i}="مصاريف بنكية","مصاريف بنكية",'
                    f'IF($D{i}="فوائد دائنة","فوائد دائنة",IF($D{i}="خصم مباشر","خصم مباشر",'
                    f'IF($D{i}="شيك مرتد (NSF)","شيك مرتد NSF","غير مطابق بالكشف")))))'
                    if side == "bank" else
                    f'IF(AND($D{i}="تحويل / إيداع وارد",$E{i}>0),"إيداع بالطريق",'
                    f'IF(AND($D{i}="دفع / شيك صادر",$E{i}<0),"شيك معلق","غير مطابق بالدفتر"))')
                 + '))'),
            16: (f'=IF($A{i}="","",IF($F{i}<>"","",'
                 f'IF(AND($O{i}<>"",$O{i}<\'إعدادات وأرصدة\'!$B$4),"يحتاج تصعيد المتابعةا — موعد فات",'
                 f'IF($J{i}>90,"يحتاج تصعيد المتابعةا — فوق 90 يوم",'
                 f'IF(AND($O{i}<>"",$O{i}-\'إعدادات وأرصدة\'!$B$4<=3),"موعد قريب",'
                 f'IF($J{i}>30,"متابعة — فوق 30 يوم","عادي"))))))'),
        }
        for j, f in formulas.items():
            c = ws.cell(row=i, column=j, value=f)
            c.font, c.fill, c.border = NORMAL, BLUE, BORDER
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.cell(row=i, column=9).number_format = MONEY
        ws.row_dimensions[i].height = 22
    dv_type = DataValidation(type="list", formula1='"' + ",".join(TYPES) + '"',
                             allow_blank=True, showErrorMessage=True,
                             errorTitle="نوع غير معروف", error="اختر نوعًا من القائمة.")
    dv_method = DataValidation(type="list", formula1='"' + ",".join(METHODS) + '"',
                               allow_blank=True)
    ws.add_data_validation(dv_type)
    ws.add_data_validation(dv_method)
    dv_type.add(f"D{FIRST}:D{LAST}")
    dv_method.add(f"G{FIRST}:G{LAST}")
    dv_review = DataValidation(type="list", formula1='"' + ",".join(REVIEWS) + '"',
                               allow_blank=True)
    ws.add_data_validation(dv_review)
    dv_review.add(f"L{FIRST}:L{LAST}")
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:P{LAST}"
    ws.print_title_rows = "1:4"
    # totals row
    r = LAST + 2
    put(ws, f"A{r}", "إجماليات حية", BOLD)
    put(ws, f"B{r}", f"=COUNTA(A{FIRST}:A{LAST})", BOLD, BLUE, "0")
    put(ws, f"C{r}", "بندا مسجلًا (الصفوف الفارغة احتياطية)", NORMAL)
    put(ws, f"E{r}", f"=SUM(E{FIRST}:E{LAST})", BOLD, BLUE, MONEY)
    put(ws, f"H{r}", f'=COUNTIF(H{FIRST}:H{LAST},"مطابق")&" مطابق / "&COUNTIF(H{FIRST}:H{LAST},"غير مطابق")&" معلق"',
        BOLD, BLUE)
    ws.merge_cells(f"H{r}:P{r}")
    return ws


ledger("كشف البنك", bank_rows,
       "بنود الكشف كما وردت من البنك SAMPLE. اكتب رقم المطابقة نفسه في الطرفين للمطابقة اليدوية. "
       "الموجب وارد والسالب صادر. الصفوف الفارغة احتياطية بمعادلات جاهزة.")
ledger("دفتر النقدية", book_rows,
       "قيود الدفتر SAMPLE. الإيداع غير المطابق = إيداع بالطريق، والدفع غير المطابق = شيك معلق. "
       "الصفوف الفارغة احتياطية بمعادلات جاهزة.", side="book")

BANK, BOOK = "'كشف البنك'", "'دفتر النقدية'"
SET = "'إعدادات وأرصدة'"
R = f"{FIRST}:{LAST}"


def rng(sheet, col):
    return f"{sheet}!${col}${FIRST}:${col}${LAST}"


# ---------------- 5) المطابقة والتسوية ----------------
ws = setup(wb.create_sheet(), "المطابقة والتسوية", [58, 26, 62], landscape=False)
title_block(ws, "كشف التسوية البنكية SAMPLE",
            "كل القيم معادلات SUMIFS حية من الكشف والدفتر — غير أي بند أو مطابقة وسيتحرك الكشف فورا.", "C")
lines = [
    (4, "طرف البنك", None, None, True),
    (5, "رصيد كشف البنك الختامي", f"={SET}!B8", MONEY, False),
    (6, "+ إيداعات بالطريق (دفتر غير مطابق موجب)",
     f'=SUMIFS({rng(BOOK,"E")},{rng(BOOK,"F")},"",{rng(BOOK,"E")},">0")', MONEY, False),
    (7, "− شيكات غير مطابقة (دفتر غير مطابق سالب)",
     f'=SUMIFS({rng(BOOK,"E")},{rng(BOOK,"F")},"",{rng(BOOK,"E")},"<0")', MONEY, False),
    (8, "− خطأ بنكي يُعكس (كشف غير مطابق)",
     f'=-SUMIFS({rng(BANK,"E")},{rng(BANK,"F")},"",{rng(BANK,"D")},"خطأ بنكي")', MONEY, False),
    (9, "الرصيد المعدل — طرف البنك", "=SUM(B5:B8)", MONEY, True),
    (11, "طرف الدفتر", None, None, True),
    (12, "رصيد دفتر النقدية الختامي", f"={SET}!B9", MONEY, False),
    (13, "+ فوائد دائنة غير مسجلة",
     f'=SUMIFS({rng(BANK,"E")},{rng(BANK,"F")},"",{rng(BANK,"D")},"فوائد دائنة")', MONEY, False),
    (14, "− مصاريف بنكية غير مسجلة",
     f'=SUMIFS({rng(BANK,"E")},{rng(BANK,"F")},"",{rng(BANK,"D")},"مصاريف بنكية")', MONEY, False),
    (15, "− خصم مباشر غير مسجل",
     f'=SUMIFS({rng(BANK,"E")},{rng(BANK,"F")},"",{rng(BANK,"D")},"خصم مباشر")', MONEY, False),
    (16, "− شيك مرتد NSF غير مسجل",
     f'=SUMIFS({rng(BANK,"E")},{rng(BANK,"F")},"",{rng(BANK,"D")},"شيك مرتد (NSF)")', MONEY, False),
    (17, "الرصيد المعدل — طرف الدفتر", "=SUM(B12:B16)", MONEY, True),
    (18, "الفرق بين المعدلين (يجب أن يكون 0.00)", "=B9-B17", MONEY, True),
    (20, "ملخص المطابقة", None, None, True),
    (21, "أزواج مطابقة (عدد مطابق بالكشف)",
     f'=COUNTIF({rng(BANK,"H")},"مطابق")', "0", False),
    (22, "قيمة المطابق بالكشف (مطلقة)",
     f'=SUMIFS({rng(BANK,"I")},{rng(BANK,"H")},"مطابق")', MONEY, False),
    (23, "بنود غير مطابقة بالكشف",
     f'=COUNTIF({rng(BANK,"H")},"غير مطابق")', "0", False),
    (24, "بنود غير مطابقة بالدفتر",
     f'=COUNTIF({rng(BOOK,"H")},"غير مطابق")', "0", False),
    (25, "إجمالي تسويات الدفتر (فوائد+مصاريف+خصم+مرتد)", "=SUM(B13:B16)", MONEY, False),
]
for r, label, formula, fmt, strong in lines:
    put(ws, f"A{r}", label, BOLD if strong else NORMAL,
        PatternFill("solid", fgColor="EAF6EF") if strong and formula is None else None)
    if formula:
        put(ws, f"B{r}", formula, BOLD if strong else NORMAL, BLUE, fmt)
    ws.row_dimensions[r].height = 26
put(ws, "C18", "أي رقم غير الصفر = بند ناقص أو مطابقة خاطئة — راجع «عمر البنود والتنبيهات».")
put(ws, "C9", "187,000 + 28,050 − 26,450 − 2,000 = 186,600 في بيانات SAMPLE.")
put(ws, "C17", "200,475 + 1,275 − 450 − 6,200 − 8,500 = 186,600 في بيانات SAMPLE.")

# ---------------- 6) عمر البنود والتنبيهات ----------------
ws = setup(wb.create_sheet(), "عمر البنود والتنبيهات", [22, 12, 16, 16, 16, 20, 20, 20])
title_block(ws, "عمر البنود غير المطابقة SAMPLE",
            "COUNTIFS/SUMIFS حية حسب عمر البند من تاريخ التسوية. القديم فوق 30 يوما تنبيه، وفوق 90 يوما خطر.", "H")
heads = ["فئة العمر", "المفتاح", "عدد الكشف", "عدد الدفتر", "العدد الكلي",
         "قيمة الكشف", "قيمة الدفتر", "القيمة الكلية"]
for j, h in enumerate(heads, 1):
    c = ws.cell(row=4, column=j, value=h)
    c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BORDER
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[4].height = 34
buckets = [("0–7 أيام", "0-7"), ("8–30 يوما", "8-30"), ("31–60 يوما", "31-60"),
           ("61–90 يوما", "61-90"), ("أكثر من 90 يوما", "90+")]
for i, (label, key) in enumerate(buckets):
    r = 5 + i
    put(ws, f"A{r}", label, BOLD)
    put(ws, f"B{r}", key, NORMAL, None, None, Alignment(horizontal="center"))
    put(ws, f"C{r}", f'=COUNTIFS({rng(BANK,"H")},"غير مطابق",{rng(BANK,"K")},$B{r})', NORMAL, BLUE, "0")
    put(ws, f"D{r}", f'=COUNTIFS({rng(BOOK,"H")},"غير مطابق",{rng(BOOK,"K")},$B{r})', NORMAL, BLUE, "0")
    put(ws, f"E{r}", f"=C{r}+D{r}", BOLD, BLUE, "0")
    put(ws, f"F{r}", f'=SUMIFS({rng(BANK,"I")},{rng(BANK,"H")},"غير مطابق",{rng(BANK,"K")},$B{r})', NORMAL, BLUE, MONEY)
    put(ws, f"G{r}", f'=SUMIFS({rng(BOOK,"I")},{rng(BOOK,"H")},"غير مطابق",{rng(BOOK,"K")},$B{r})', NORMAL, BLUE, MONEY)
    put(ws, f"H{r}", f"=F{r}+G{r}", BOLD, BLUE, MONEY)
    ws.row_dimensions[r].height = 25
put(ws, "A10", "الإجمالي", BOLD)
for col in "CDEFGH":
    put(ws, f"{col}10", f"=SUM({col}5:{col}9)", BOLD, BLUE, MONEY if col in "FGH" else "0")
alerts = [
    (12, "تنبيهات رقابة حية", None, None),
    (13, "بنود غير مطابقة أقدم من 30 يوما (عدد)",
     f'=COUNTIFS({rng(BANK,"H")},"غير مطابق",{rng(BANK,"J")},">30")'
     f'+COUNTIFS({rng(BOOK,"H")},"غير مطابق",{rng(BOOK,"J")},">30")', "0"),
    (14, "قيمة المعلق أقدم من 30 يوما",
     f'=SUMIFS({rng(BANK,"I")},{rng(BANK,"H")},"غير مطابق",{rng(BANK,"J")},">30")'
     f'+SUMIFS({rng(BOOK,"I")},{rng(BOOK,"H")},"غير مطابق",{rng(BOOK,"J")},">30")', MONEY),
    (15, "بنود غير مطابقة أقدم من 90 يوما (عدد)",
     f'=COUNTIFS({rng(BANK,"H")},"غير مطابق",{rng(BANK,"J")},">90")'
     f'+COUNTIFS({rng(BOOK,"H")},"غير مطابق",{rng(BOOK,"J")},">90")', "0"),
    (16, "شيكات مرتدة NSF غير مسجلة (قيمة مطلقة)",
     f'=ABS(SUMIFS({rng(BANK,"E")},{rng(BANK,"F")},"",{rng(BANK,"D")},"شيك مرتد (NSF)"))', MONEY),
    (17, "أخطاء بنكية تنتظر العكس (قيمة)",
     f'=SUMIFS({rng(BANK,"E")},{rng(BANK,"F")},"",{rng(BANK,"D")},"خطأ بنكي")', MONEY),
    (18, "بنود كشف إيداع/دفع بلا مقابل بالدفتر (عدد)",
     f'=COUNTIFS({rng(BANK,"H")},"غير مطابق",{rng(BANK,"D")},"تحويل / إيداع وارد")'
     f'+COUNTIFS({rng(BANK,"H")},"غير مطابق",{rng(BANK,"D")},"دفع / شيك صادر")', "0"),
]
for r, label, formula, fmt in alerts:
    put(ws, f"A{r}", label, BOLD)
    ws.merge_cells(f"A{r}:E{r}")
    if formula:
        put(ws, f"F{r}", formula, BOLD, BLUE, fmt)
        ws.merge_cells(f"F{r}:H{r}")
    ws.row_dimensions[r].height = 26

# ---------------- 7) لوحة وفحوصات ----------------
ws = setup(wb.create_sheet(), "لوحة وفحوصات", [58, 26, 62], landscape=False)
title_block(ws, "لوحة المؤشرات وفحوصات الفرق الصفري SAMPLE",
            "كل رقم معادلة حية. الفحوصات الثمانية يجب أن تظهر 0.00 دائما.", "C")
REC = "'المطابقة والتسوية'"
AGE = "'عمر البنود والتنبيهات'"
kpis = [
    (4, "إجمالي البنود (كشف + دفتر)",
     f"=COUNTA({rng(BANK,'A')})+COUNTA({rng(BOOK,'A')})", "0"),
    (5, "بنود مطابقة",
     f'=COUNTIF({rng(BANK,"H")},"مطابق")+COUNTIF({rng(BOOK,"H")},"مطابق")', "0"),
    (6, "بنود غير مطابقة",
     f'=COUNTIF({rng(BANK,"H")},"غير مطابق")+COUNTIF({rng(BOOK,"H")},"غير مطابق")', "0"),
    (7, "نسبة المطابقة", "=IF(B4=0,0,B5/B4)", PCT),
    (8, "قيمة المطابق بالكشف (مطلقة)", f"={REC}!B22", MONEY),
    (9, "قيمة غير المطابق (مطلقة، الطرفان)", f"={AGE}!H10", MONEY),
    (10, "الرصيد المعدل — بنك", f"={REC}!B9", MONEY),
    (11, "الرصيد المعدل — دفتر", f"={REC}!B17", MONEY),
    (12, "فرق التسوية", f"={REC}!B18", MONEY),
    (13, "إيداعات بالطريق", f"={REC}!B6", MONEY),
    (14, "شيكات غير مطابقة (مطلقة)", f"=ABS({REC}!B7)", MONEY),
    (15, "تسويات دفتر مطلوبة القيد", f"={REC}!B25", MONEY),
]
for r, label, formula, fmt in kpis:
    put(ws, f"A{r}", label, BOLD if r in (10, 11, 12) else NORMAL)
    put(ws, f"B{r}", formula, BOLD, BLUE, fmt)
    ws.row_dimensions[r].height = 25
put(ws, "A17", "فحوصات الفرق الصفري — يجب 0.00", BOLD,
    PatternFill("solid", fgColor="EAF6EF"))
ws.merge_cells("A17:C17")
checks = [
    ("1) الالرصيد المعدل (البنك) − الالرصيد المعدل (الدفتر)", f"={REC}!B18"),
    ("2) رصيد البنك الافتتاحي + صافي الكشف − رصيد الكشف",
     f"={SET}!B6+SUM({rng(BANK,'E')})-{SET}!B8"),
    ("3) رصيد الدفتر الافتتاحي + صافي الدفتر − رصيد الدفتر",
     f"={SET}!B7+SUM({rng(BOOK,'E')})-{SET}!B9"),
    ("4) صافي المطابق بالكشف − صافي المطابق بالدفتر",
     f'=SUMIFS({rng(BANK,"E")},{rng(BANK,"H")},"مطابق")'
     f'-SUMIFS({rng(BOOK,"E")},{rng(BOOK,"H")},"مطابق")'),
    ("5) عدد المطابق بالكشف − عدد المطابق بالدفتر",
     f'=COUNTIF({rng(BANK,"H")},"مطابق")-COUNTIF({rng(BOOK,"H")},"مطابق")'),
    ("6) إجمالي البنود − مطابق − غير مطابق", "=B4-B5-B6"),
    ("7) مجموع فئات العمر − قيمة غير المطابق",
     f"={AGE}!H10-(SUMIFS({rng(BANK,'I')},{rng(BANK,'H')},\"غير مطابق\")"
     f"+SUMIFS({rng(BOOK,'I')},{rng(BOOK,'H')},\"غير مطابق\"))"),
    ("8) إيداعات بالطريق + شيكات غير مطابقة − صافي دفتر غير مطابق",
     f'={REC}!B6+{REC}!B7-SUMIFS({rng(BOOK,"E")},{rng(BOOK,"F")},"")'),
]
for i, (label, formula) in enumerate(checks):
    r = 18 + i
    put(ws, f"A{r}", label, NORMAL)
    put(ws, f"B{r}", formula, BOLD, BLUE, MONEY)
    put(ws, f"C{r}", f'=IF(ABS(B{r})<0.005,"✅ صفر — سليم","🔴 راجع البنود")', NORMAL, BLUE)
    ws.row_dimensions[r].height = 25
put(ws, "A27", "ملحوظة: SAMPLE فقط — لا تدخل بيانات بنكية حقيقية في نسخة العرض العامة.", BOLD)
ws.merge_cells("A27:C27")

# ---------------- 8) بنود غير مطابقة وتشخيص الفرق ----------------
ws = setup(wb.create_sheet(), "بنود غير مطابقة وتشخيص الفرق", [30, 16, 22, 22, 46])
title_block(ws, "البنود غير المطابقة مصنفة وتشخيص الفروق SAMPLE",
            "COUNTIFS وSUMIFS حية من عمود تصنيف البند غير المطابق في الكشف والدفتر. حالة المراجعة مستقلة عن المطابقة.", "E")
for j, htxt in enumerate(["تصنيف البند غير المطابق", "العدد", "القيمة المطلقة", "الصافي", "الإجراء المعتاد"], 1):
    c = ws.cell(row=4, column=j, value=htxt)
    c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BORDER
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[4].height = 34
actions = {
    "إيداع بالطريق": "يتابع حتى يظهر بالكشف",
    "شيك معلق": "يتابع المستفيد، والقديم فوق 90 يوم يحتاج قرار ادارة",
    "مصاريف بنكية": "يقيد في الدفاتر أو ينشأ من شاشة البنود غير المطابقة في الويب",
    "فوائد دائنة": "يقيد ايراد فوائد في الدفاتر",
    "شيك مرتد NSF": "يسجل على العميل ويتابع التحصيل",
    "خصم مباشر": "يقيد ويتحقق من التفويض",
    "خطأ بنكي": "يخاطب البنك للعكس ولا يقيد",
    "غير مطابق بالكشف": "قيد غير مسجل في الدفتر أو مطابقة لم تتم",
    "غير مطابق بالدفتر": "يراجع نوع القيد ومقابله بالكشف",
}
for i, cls in enumerate(EX_CLASSES):
    r = 5 + i
    put(ws, f"A{r}", cls, BOLD)
    put(ws, f"B{r}", f'=COUNTIF({rng(BANK, "M")},$A{r})+COUNTIF({rng(BOOK, "M")},$A{r})',
        NORMAL, BLUE, "0")
    put(ws, f"C{r}", f'=SUMIFS({rng(BANK, "I")},{rng(BANK, "M")},$A{r})'
        f'+SUMIFS({rng(BOOK, "I")},{rng(BOOK, "M")},$A{r})', NORMAL, BLUE, MONEY)
    put(ws, f"D{r}", f'=SUMIFS({rng(BANK, "E")},{rng(BANK, "M")},$A{r})'
        f'+SUMIFS({rng(BOOK, "E")},{rng(BOOK, "M")},$A{r})', NORMAL, BLUE, MONEY)
    put(ws, f"E{r}", actions[cls], NORMAL)
    ws.row_dimensions[r].height = 28
put(ws, "A14", "إجمالي البنود غير المطابقة", BOLD)
for col, fmt in (("B", "0"), ("C", MONEY), ("D", MONEY)):
    put(ws, f"{col}14", f"=SUM({col}5:{col}13)", BOLD, BLUE, fmt)
put(ws, "A16", "حالة المراجعة (مستقلة عن المطابقة)", BOLD,
    PatternFill("solid", fgColor="EAF6EF"))
ws.merge_cells("A16:E16")
for i, rv in enumerate(REVIEWS):
    r = 17 + i
    put(ws, f"A{r}", rv, NORMAL)
    put(ws, f"B{r}", f'=COUNTIF({rng(BANK, "L")},$A{r})+COUNTIF({rng(BOOK, "L")},$A{r})',
        NORMAL, BLUE, "0")
    ws.row_dimensions[r].height = 25
put(ws, "A21", "فرق التسوية الحالي (يجب أن يكون صفرا)", BOLD)
put(ws, "B21", f"={REC}!B18", BOLD, BLUE, MONEY)
put(ws, "C21", f'=IF(ABS(B21)<0.005,"متوازنة","راجع البنود غير المطابقة أعلاه")', NORMAL, BLUE)
ws.merge_cells("C21:E21")
ws.freeze_panes = "A5"
ws.print_title_rows = "1:4"

# ---------------- 9) الاعتماد والمتابعة ----------------
ws = setup(wb.create_sheet(), "الاعتماد والمتابعة", [34, 24, 24, 24, 30], landscape=False)
title_block(ws, "الاعتماد والمتابعة وطلبات تسوية البنود الصغيرة SAMPLE",
            "اعتماد الفترة يحتاج شخصا أعد التسوية وشخصا آخر راجعها، وأن يكون الفرق صفرا. الاقتراح لا يعتمد إلا بموافق مختلف عن من أعده. الأصفر إدخال والأزرق فحص حي.", "E")
put(ws, "A4", "اعتماد فترة التسوية", BOLD, PatternFill("solid", fgColor="EAF6EF"))
ws.merge_cells("A4:E4")
sign_rows = [("من أعده", "من أعده SAMPLE"), ("المراجع (شخص آخر غير من أعد التسوية)", "مراجع SAMPLE"),
             ("تاريخ الاعتماد", AS_OF)]
for i, (label, val) in enumerate(sign_rows):
    r = 5 + i
    put(ws, f"A{r}", label, BOLD)
    put(ws, f"B{r}", val, NORMAL, YELLOW, "dd/mm/yyyy" if i == 2 else None)
put(ws, "A8", "فرق التسوية الحالي", BOLD)
put(ws, "B8", f"={REC}!B18", BOLD, BLUE, MONEY)
put(ws, "A9", "فحص الاعتماد", BOLD)
put(ws, "B9", '=IF(AND(B5<>"",B6<>"",LOWER(TRIM(B5))<>LOWER(TRIM(B6)),ABS(B8)<0.005),'
              '"جاهز للاعتماد","لا اعتماد: راجع اختلاف من أعد التسوية والمراجع والفرق الصفري")',
    BOLD, BLUE)
ws.merge_cells("B9:E9")
put(ws, "A11", "مستويات تصعيد المتابعة المتابعة (حية من الكشف والدفتر)", BOLD,
    PatternFill("solid", fgColor="EAF6EF"))
ws.merge_cells("A11:E11")
for i, lvl in enumerate(["يحتاج تصعيد المتابعةا — موعد فات", "يحتاج تصعيد المتابعةا — فوق 90 يوم", "موعد قريب",
                         "متابعة — فوق 30 يوم", "عادي"]):
    r = 12 + i
    put(ws, f"A{r}", lvl, NORMAL)
    put(ws, f"B{r}", f'=COUNTIF({rng(BANK, "P")},$A{r})+COUNTIF({rng(BOOK, "P")},$A{r})',
        NORMAL, BLUE, "0")
put(ws, "A18", "طلبات تسوية بنود صغيرة ضمن الحد المسموح به", BOLD, PatternFill("solid", fgColor="EAF6EF"))
ws.merge_cells("A18:E18")
for j, htxt in enumerate(["مرجع البند", "المبلغ", "من أعده", "الموافق (مختلف)", "فحص القرار"], 1):
    c = ws.cell(row=19, column=j, value=htxt)
    c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BORDER
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
for r in range(20, 26):
    for j in range(1, 5):
        c = ws.cell(row=r, column=j)
        c.font, c.fill, c.border = NORMAL, YELLOW, BORDER
    ws.cell(row=r, column=2).number_format = MONEY
    put(ws, f"E{r}", f'=IF($A{r}="","",IF(ABS($B{r})>\'إعدادات وأرصدة\'!$B$10,'
                     f'"فوق الحد المسموح به",IF(AND($D{r}<>"",LOWER(TRIM($D{r}))=LOWER(TRIM($C{r}))),'
                     f'"الموافق يجب أن يختلف عن من أعده","ضمن الحد وبانتظار قرار مختلف")))',
        NORMAL, BLUE)
put(ws, "A27", "قواعد تصنيف كلمات مفتاحية (تطبق في تطبيق الويب)", BOLD,
    PatternFill("solid", fgColor="EAF6EF"))
ws.merge_cells("A27:E27")
for j, htxt in enumerate(["الكلمة", "التصنيف"], 1):
    c = ws.cell(row=28, column=j, value=htxt)
    c.font, c.fill, c.border = HEAD_FONT, HEAD_FILL, BORDER
for i, (kw, typ) in enumerate([("رسوم", TYPES[2]), ("مصاريف", TYPES[2]),
                               ("فوائد", TYPES[3]), ("خصم مباشر", TYPES[4]),
                               ("مرتد", TYPES[5])]):
    r = 29 + i
    put(ws, f"A{r}", kw, NORMAL, YELLOW)
    put(ws, f"B{r}", typ, NORMAL, YELLOW)
ws.freeze_panes = "A4"
ws.print_title_rows = "1:2"

# ---------------- 10) الدليل (آخر ورقة) ----------------
ws = setup(wb.create_sheet(), "الدليل", [26, 110], landscape=False)
title_block(ws, "الدليل — VaultRecon v3 SAMPLE",
            "شرح الاستخدام خطوة بخطوة. الأصفر إدخال والأزرق معادلة حية لا تكتب فوقها.", "B")
r = 4
for a, b in GUIDE_ROWS:
    put(ws, f"A{r}", a, BOLD)
    put(ws, f"B{r}", b)
    ws.row_dimensions[r].height = 48
    r += 1

for name in wb.sheetnames:
    if name != "الرئيسية":
        c = wb[name]["A3"]
        c.value = "العودة للرئيسية"
        c.hyperlink = "#الرئيسية!A1"
        c.font = Font(name="Calibri", size=11, bold=True, color="0E5240", underline="single")

wb.active = wb["الرئيسية"]
wb.save(OUT)
print(f"Wrote {OUT} — 10 sheets, seed adjusted 186600 both sides")
