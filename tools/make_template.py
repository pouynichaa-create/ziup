"""Build quiz-template.xlsx: the form the admin team fills in Excel or Google Sheets,
then imports on the Question sets page (นำเข้าจากไฟล์). sheet.js reads it back.

Usage: python tools/make_template.py   (writes quiz-template.xlsx at the repo root)
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).resolve().parents[1] / "quiz-template.xlsx"
FONT = "Leelawadee UI"
PURPLE, MINT, PALE, GREY = "46178F", "3CF7C8", "F3EEFB", "6B7280"
TIMES = [5, 10, 20, 30, 45, 60, 90, 120]
ROWS = 100  # rows prepared with numbers and dropdowns

EXAMPLES = [
    ("ได้อีเมลแจ้งว่ารหัสผ่านจะหมดอายุ ให้กดลิงก์เพื่อยืนยันภายใน 1 ชั่วโมง ควรทำอย่างไร",
     "กดลิงก์แล้วเปลี่ยนรหัสทันที", "ตอบกลับอีเมลเพื่อถามรายละเอียด",
     "ไม่กดลิงก์ และแจ้งทีม IT ผ่านช่องทางที่องค์กรกำหนด", "ส่งต่อให้เพื่อนร่วมงานช่วยดู", "C", 20),
    ("ข้อใดคือรหัสผ่านที่ปลอดภัยที่สุด",
     "ชื่อเล่นตามด้วยปีเกิด", "Password123!", "วลียาวหลายคำที่จำได้ เช่น ช้างกินกล้วยใต้ต้นมะม่วง", "", "C", 20),
    ("ใช้ Wi-Fi สาธารณะแล้วเข้าระบบงานผ่าน VPN ขององค์กรถือว่าปลอดภัยกว่าไม่ใช้ VPN",
     "ถูก", "ผิด", "", "", "A", 10),
]

thin = Side(style="thin", color="D4CBE8")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="top")

wb = Workbook()
ws = wb.active
ws.title = "คำถาม"
ws.sheet_view.showGridLines = False

# the label spans the narrow number column and the question column, so it is never cut off
ws.merge_cells("A1:B1")
ws["A1"] = "ชื่อชุดคำถาม →"
ws["A1"].font = Font(name=FONT, bold=True, size=12, color=PURPLE)
ws["A1"].alignment = Alignment(horizontal="right", vertical="center")
ws.merge_cells("C1:H1")
ws["C1"] = "ความปลอดภัยไซเบอร์ (แก้เป็นชื่อชุดของคุณ)"
ws["C1"].font = Font(name=FONT, bold=True, size=14)
ws["C1"].fill = PatternFill("solid", fgColor=PALE)
ws["C1"].alignment = Alignment(vertical="center")
ws.row_dimensions[1].height = 28
ws["A2"] = "กรอก 1 แถวต่อ 1 ข้อ · ตัวเลือก C และ D เว้นว่างได้ · คำตอบที่ถูกเลือก A–D · เวลาเลือกจากรายการ · ดูวิธีใช้ที่ชีต \"วิธีใช้\""
ws["A2"].font = Font(name=FONT, size=10, color=GREY, italic=True)
ws.merge_cells("A2:H2")

heads = ["ข้อ", "คำถาม", "ตัวเลือก A", "ตัวเลือก B", "ตัวเลือก C", "ตัวเลือก D", "คำตอบที่ถูก", "เวลา (วินาที)"]
widths = [6, 52, 28, 28, 28, 28, 13, 13]
for i, (h, w) in enumerate(zip(heads, widths), start=1):
    c = ws.cell(row=3, column=i, value=h)
    c.font = Font(name=FONT, bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=PURPLE)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = box
    ws.column_dimensions[c.column_letter].width = w
ws.row_dimensions[3].height = 26

for r in range(4, 4 + ROWS):
    ex = EXAMPLES[r - 4] if r - 4 < len(EXAMPLES) else None
    vals = [r - 3, *(ex or ("", "", "", "", "", "", ""))]
    for i, v in enumerate(vals, start=1):
        c = ws.cell(row=r, column=i, value=v if v != "" else None)
        c.font = Font(name=FONT, color=GREY if i == 1 else "111111")
        c.alignment = center if i in (1, 7, 8) else wrap
        c.border = box
    if not ex:
        ws.cell(row=r, column=8, value=None)

answer = DataValidation(type="list", formula1='"A,B,C,D"', allow_blank=True,
                        errorTitle="คำตอบที่ถูก", error="เลือก A, B, C หรือ D",
                        promptTitle="คำตอบที่ถูก", prompt="เลือกตัวอักษรของตัวเลือกที่ถูก")
time = DataValidation(type="list", formula1='"' + ",".join(map(str, TIMES)) + '"', allow_blank=True,
                      errorTitle="เวลา", error="เลือกเวลาจากรายการ: " + ", ".join(map(str, TIMES)) + " วินาที",
                      promptTitle="เวลา (วินาที)", prompt="ว่างไว้ = 20 วินาที")
for dv, col in ((answer, "G"), (time, "H")):
    dv.showErrorMessage = True
    dv.showInputMessage = True
    ws.add_data_validation(dv)
    dv.add(f"{col}4:{col}{3 + ROWS}")
ws.freeze_panes = "C4"

# ---- instructions ----
hs = wb.create_sheet("วิธีใช้")
hs.sheet_view.showGridLines = False
hs.column_dimensions["A"].width = 4
hs.column_dimensions["B"].width = 100
lines = [
    ("h", "วิธีทำชุดคำถามนอกระบบ แล้วนำเข้า ZIUP (CyberQuiz Live)"),
    ("", ""),
    ("s", "1. กรอกคำถาม"),
    ("", "ไปที่ชีต \"คำถาม\" แก้ชื่อชุดในช่องสีม่วงอ่อนแถวบนสุด (C1) แล้วกรอก 1 แถวต่อ 1 ข้อ ลบ 3 ข้อตัวอย่างออกหรือเขียนทับได้"),
    ("", "ต้องมี: คำถาม, ตัวเลือก A, ตัวเลือก B และคำตอบที่ถูก ตัวเลือก C และ D เว้นว่างได้ (เช่น ข้อ ถูก/ผิด)"),
    ("", "คำตอบที่ถูก: เลือก A, B, C หรือ D จากรายการ (พิมพ์ ก ข ค ง หรือ 1–4 ก็ได้)"),
    ("", "เวลา: เลือก 5, 10, 20, 30, 45, 60, 90 หรือ 120 วินาที ว่างไว้ = 20 วินาที"),
    ("", "แถวที่ไม่มีคำถามและไม่มีตัวเลือกจะถูกข้าม จึงเว้นแถวว่างไว้ได้ ใส่ได้มากกว่า 100 ข้อโดยกรอกต่อลงไป"),
    ("", "อย่าเปลี่ยนชื่อหัวตารางในแถวที่ 3 ระบบใช้ชื่อหัวตารางหาคอลัมน์"),
    ("", ""),
    ("s", "2. บันทึกไฟล์"),
    ("", "Excel: บันทึกเป็น .xlsx ตามปกติ (หรือ CSV UTF-8 ก็ได้)"),
    ("", "Google Sheets: File > Download > Microsoft Excel (.xlsx) หรือ Comma-separated values (.csv)"),
    ("", ""),
    ("s", "3. นำเข้า"),
    ("", "เปิด ZIUP > ปุ่ม \"สร้างห้อง / จัดการคำถาม (ผู้จัด)\" > หน้า \"ชุดคำถาม\" > การ์ด \"นำเข้าจากไฟล์\" > เลือกไฟล์… (หรือลากไฟล์มาวางที่หน้านั้น)"),
    ("", "ระบบเพิ่มเป็นชุดใหม่และเปิดหน้าแก้ไขให้ ถ้ามีจุดที่ต้องตรวจ จะแสดงเลขแถวของไฟล์นี้ไว้ด้านบน"),
    ("", "ตรวจทานในหน้าแก้ไข แล้วกดปุ่ม \"เปิดห้อง\""),
    ("", ""),
    ("s", "แก้ชุดเดิมด้วย Excel"),
    ("", "ในหน้าแก้ไขกด \"ส่งออก CSV (Excel)\" ได้ไฟล์รูปแบบเดียวกับแบบฟอร์มนี้ แก้แล้วนำเข้าใหม่ (จะได้เป็นชุดใหม่ ชุดเดิมยังอยู่)"),
]
for i, (kind, text) in enumerate(lines, start=1):
    c = hs.cell(row=i, column=2, value=text or None)
    c.alignment = Alignment(wrap_text=True, vertical="top")
    if kind == "h":
        c.font = Font(name=FONT, bold=True, size=16, color=PURPLE)
        hs.row_dimensions[i].height = 30
    elif kind == "s":
        c.font = Font(name=FONT, bold=True, size=12, color=PURPLE)
    else:
        c.font = Font(name=FONT, size=11)

wb.active = 0
wb.save(OUT)
print("wrote", OUT)
