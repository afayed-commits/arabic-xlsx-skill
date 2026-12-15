#!/usr/bin/env python3
"""Build a small Arabic RTL grades workbook with dummy data.

Demonstrates the arabic-xlsx skill rules: right-to-left flag on every
sheet, Arabic font, percents stored as fractions, settings in their own
sheet, live formulas using pre-2007 functions only, and quoted Arabic
sheet names in cross-sheet references.

Requires XlsxWriter:  pip install xlsxwriter
Usage:  python3 make_grades_example.py [output.xlsx]
Then audit it:  python3 ../scripts/audit_arabic_xlsx.py output.xlsx
"""

import sys

import xlsxwriter

OUT = sys.argv[1] if len(sys.argv) > 1 else "grades-example.xlsx"

wb = xlsxwriter.Workbook(OUT)
header = wb.add_format({"font_name": "Arial", "bold": True, "align": "center",
                        "bg_color": "D9E2F3", "border": 1})
arabic = wb.add_format({"font_name": "Arial", "align": "right"})
center = wb.add_format({"font_name": "Arial", "align": "center"})
percent = wb.add_format({"font_name": "Arial", "align": "center",
                         "num_format": "0%"})

# --- Settings sheet (also RTL, like every sheet) ---
settings = wb.add_worksheet("الإعدادات")
settings.right_to_left()
settings.set_column(0, 0, 22)
settings.set_column(1, 1, 14)
settings.write(0, 0, "حد الإتقان", header)
settings.write(0, 1, 0.6, percent)          # threshold lives in a cell
settings.write(1, 0, "الدرجة الكاملة", header)
settings.write(1, 1, 20, center)

# --- Grades sheet, dummy students only ---
ws = wb.add_worksheet("درجات الطلاب")
ws.right_to_left()
ws.set_column(0, 0, 26)   # student name (first logical column, shows right)
ws.set_column(1, 3, 14)
for col, title in enumerate(["اسم الطالب", "الدرجة", "النسبة", "التقدير"]):
    ws.write(0, col, title, header)

students = [("طالب تجريبي 1", 18), ("طالب تجريبي 2", 12),
            ("طالب تجريبي 3", 9), ("طالب تجريبي 4", 20)]
for row, (name, score) in enumerate(students, start=1):
    ws.write(row, 0, name, arabic)
    ws.write(row, 1, score, center)
    # Live formulas, pre-2007 functions, quoted Arabic sheet name.
    ws.write_formula(row, 2, f"=B{row + 1}/'الإعدادات'!$B$2", percent)
    ws.write_formula(
        row, 3,
        f"=IF(C{row + 1}>='الإعدادات'!$B$1,\"متقن\",\"يحتاج دعم\")",
        center)

avg_row = len(students) + 1
ws.write(avg_row, 0, "متوسط النسبة", header)
ws.write_formula(avg_row, 2, f"=AVERAGE(C2:C{len(students) + 1})", percent)

wb.close()
print(f"wrote {OUT}")
