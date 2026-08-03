"""ساخت فایل‌های قالب (Word و Excel) که کاربر می‌تواند از داخل برنامه دانلود و ویرایش کند."""

import os
from docx import Document
from docx.shared import Pt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ASSETS_DIR = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "assets", "templates")


def build_docx_template():
    doc = Document()

    title = doc.add_paragraph("سلام {seller_name} عزیز،")
    title.runs[0].font.size = Pt(13)
    title.runs[0].font.bold = True

    doc.add_paragraph(
        "این یک متن نمونه برای ایمیل شماست. می‌توانید این پاراگراف‌ها را کاملاً پاک کرده و "
        "متن دلخواه خودتان را بنویسید."
    )
    doc.add_paragraph(
        "کد فروشندگی شما {seller_id} است و ایمیل ثبت‌شده در سامانه {email} می‌باشد. "
        "در صورت وجود هرگونه سوال با پشتیبانی در تماس باشید."
    )
    doc.add_paragraph("با احترام،\nتیم پشتیبانی")

    note = doc.add_paragraph()
    note_run = note.add_run(
        "\nراهنما: عبارت‌های {seller_name}، {seller_id} و {email} به‌صورت خودکار برای هر گیرنده "
        "با مقدار واقعی از فایل Excel جایگزین می‌شوند. این پاراگراف راهنما را قبل از استفاده حذف کنید."
    )
    note_run.italic = True
    note_run.font.size = Pt(9)

    os.makedirs(ASSETS_DIR, exist_ok=True)
    out_path = os.path.join(ASSETS_DIR, "email_template.docx")
    doc.save(out_path)
    print(f"Word template written to {out_path}")


def build_xlsx_template():
    wb = Workbook()
    ws = wb.active
    ws.title = "Recipients"

    headers = ["seller id", "seller name", "email"]
    header_fill = PatternFill(start_color="007AFF", end_color="007AFF", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    sample_rows = [
        ["1001", "فروشگاه الف", "shopA@example.com"],
        ["1002", "فروشگاه ب", "shopB@example.com"],
        ["1003", "فروشگاه ج", "shopC@example.com"],
    ]
    for row_idx, row_data in enumerate(sample_rows, start=2):
        for col_idx, value in enumerate(row_data, start=1):
            ws.cell(row=row_idx, column=col_idx, value=value)

    for col_idx in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = 24

    os.makedirs(ASSETS_DIR, exist_ok=True)
    out_path = os.path.join(ASSETS_DIR, "recipients_template.xlsx")
    wb.save(out_path)
    print(f"Excel template written to {out_path}")


if __name__ == "__main__":
    build_docx_template()
    build_xlsx_template()
