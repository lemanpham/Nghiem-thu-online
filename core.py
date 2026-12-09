"""Logic tạo biên bản nghiệm thu từ báo giá PDF.

Giữ nguyên cách đọc PDF của main.py (bản 20/5), nhưng:
- làm việc hoàn toàn trong bộ nhớ (không dùng thư mục input/output chung)
- không bị sập khi PDF thiếu dữ liệu, mà trả về danh sách cảnh báo
- tự chèn thêm dòng vào template khi báo giá dài hơn số dòng có sẵn
- tự chỉnh chiều cao dòng để chữ không bị cắt
"""

import io
import math
import os
import re
from copy import copy
from datetime import datetime
from zoneinfo import ZoneInfo

import pdfplumber
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, Side

TEMPLATE_FILE = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "template",
    "bien_ban_nghiem_thu.xlsx",
)

FIRST_ROW = 18          # dòng nội dung đầu tiên trong template
TEMPLATE_CAPACITY = 11  # template có sẵn dòng 18..28 (11 dòng)
MIN_ROW_HEIGHT = 34.5   # chiều cao dòng mặc định của template


# =========================================================
# HÀM PHỤ
# =========================================================
def clean_line(text):
    lines = [x.strip() for x in text.split("\n") if x.strip()]
    return " ".join(lines)


def clean_multiline_text(text):
    if not text:
        return ""
    return re.sub(r"\s+", " ", text.replace("\n", " ")).strip()


def short_quote_no(quote_no):
    """IQ-P1201195 -> P1201195"""
    return quote_no.split("-", 1)[-1]


def safe_filename(name):
    """Bỏ ký tự không được phép trong tên file (như / \\ : ...)."""
    name = re.sub(r'[\\/:*?"<>|\s]+', "_", name).strip("._")
    return name or "bao_gia"


# =========================================================
# ĐỌC PDF
# =========================================================
def parse_quote(pdf_bytes):
    """Đọc PDF báo giá, trả về dict dữ liệu + danh sách cảnh báo."""

    data = {
        "quote_no": "",
        "company": "",
        "address": "",
        "contact": "",
        "phone": "",
        "project_address": "",
        "blocks": [],
        "warnings": [],
    }

    text_all = ""
    current = None

    try:
        pdf = pdfplumber.open(io.BytesIO(pdf_bytes))
    except Exception:
        data["warnings"].append(
            "Không mở được file này. Có thể file bị hỏng, đặt mật khẩu "
            "hoặc không phải PDF."
        )
        return data

    with pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                text_all += t + "\n"

            for table in page.extract_tables():
                for row in table:
                    if not row:
                        continue

                    # ---------- khách hàng / dự án ----------
                    for cell in row:
                        if cell:
                            _read_info_cell(str(cell), data)

                    # ---------- bảng hạng mục ----------
                    cells = [str(x).strip() if x else "" for x in row]
                    txt = " ".join(cells)

                    if "Mục" in txt and "Dịch vụ" in txt:
                        # Bảng bị ngắt trang thì tiêu đề có thể lặp lại:
                        # đang có hạng mục dở dang thì viết tiếp, không bỏ.
                        if current is None:
                            current = {"system": "", "items": []}

                    if "Hệ thống:" in txt and current is not None:
                        m = re.search(r"Hệ thống:\s*(.*?)\s*Tổng năm", txt)
                        if m:
                            current["system"] = m.group(1)

                    if len(cells) >= 6 and cells[0].isdigit():
                        if current is None:
                            current = {"system": "", "items": []}
                        current["items"].append([
                            clean_multiline_text(cells[3]),  # Nội dung
                            cells[1],                        # Mã
                            cells[5],                        # Số lượng
                            cells[4],                        # Đơn vị
                        ])

                    if "Tổng cộng" in txt and current is not None:
                        if current["items"]:
                            data["blocks"].append(current)
                        current = None

    # Hạng mục cuối chưa có dòng "Tổng cộng"
    if current is not None and current["items"]:
        data["blocks"].append(current)

    m = re.search(r"Số báo giá\s*([A-Z0-9\-\/]+)", text_all, re.I)
    if m:
        data["quote_no"] = m.group(1)

    # ---------- cảnh báo ----------
    if not text_all.strip():
        data["warnings"].append(
            "File PDF này không có chữ (có thể là bản scan/ảnh). "
            "Tool chỉ đọc được PDF xuất trực tiếp từ hệ thống báo giá."
        )
    else:
        if not data["quote_no"]:
            data["warnings"].append("Không tìm thấy số báo giá.")
        if not data["company"]:
            data["warnings"].append("Không tìm thấy thông tin khách hàng.")
        if not data["project_address"]:
            data["warnings"].append("Không tìm thấy địa chỉ dự án.")
        if not data["blocks"]:
            data["warnings"].append(
                "Không tìm thấy bảng hạng mục. Có thể đây không phải mẫu "
                "báo giá thông thường."
            )

    return data


def _read_info_cell(text, data):
    if "Thông tin Khách hàng" in text:
        m = re.search(r"Công ty\s*(.*?)\nĐịa chỉ", text, re.S)
        if m:
            data["company"] = clean_line(m.group(1))

        m = re.search(r"Địa chỉ\s*(.*?)\nNgười liên hệ", text, re.S)
        if m:
            data["address"] = clean_line(m.group(1))

        m = re.search(r"Người liên hệ\s*(.*?)\nEmail", text, re.S)
        if m:
            parts = m.group(1).split("|")
            data["contact"] = clean_line(parts[0])
            if len(parts) > 1:
                data["phone"] = clean_line(parts[1])

    if "Thông tin dự án" in text:
        m = re.search(r"Địa chỉ\s*(.*)", text, re.S)
        if m:
            address = m.group(1).split("Thông tin báo giá")[0]
            data["project_address"] = clean_line(address)


# =========================================================
# GHI EXCEL
# =========================================================
def _estimate_height(text, width_chars):
    """Ước lượng chiều cao dòng (pt) để chữ xuống dòng không bị cắt."""
    if not text:
        return MIN_ROW_HEIGHT
    per_line = max(10, int(width_chars * 0.8))
    lines = 0
    for part in str(text).split("\n"):
        lines += max(1, math.ceil(len(part) / per_line))
    return max(MIN_ROW_HEIGHT, lines * 15.5 + 6)


def _insert_rows_keep_footer(ws, at_row, n):
    """Chèn n dòng trống tại at_row, đẩy phần chân biên bản xuống đúng chỗ."""

    old_heights = {
        r: d.height
        for r, d in ws.row_dimensions.items()
        if r >= at_row and d.height
    }

    moved_merges = []
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row >= at_row:
            moved_merges.append(
                (rng.min_row, rng.min_col, rng.max_row, rng.max_col)
            )
            ws.unmerge_cells(str(rng))

    ws.insert_rows(at_row, n)

    for r in sorted(old_heights, reverse=True):
        ws.row_dimensions[r + n].height = old_heights[r]
    for r in range(at_row, at_row + n):
        ws.row_dimensions[r].height = MIN_ROW_HEIGHT

    for r1, c1, r2, c2 in moved_merges:
        ws.merge_cells(
            start_row=r1 + n, start_column=c1,
            end_row=r2 + n, end_column=c2,
        )


def build_excel(data, extras=None):
    """Tạo file Excel biên bản. Trả về bytes."""

    extras = extras or {}
    wb = load_workbook(TEMPLATE_FILE)
    ws = wb.active

    quote_no = data.get("quote_no", "")
    clean_quote = short_quote_no(quote_no)
    blocks = data.get("blocks", [])

    # ---------- chèn dòng nếu báo giá dài ----------
    needed = sum(1 + len(b["items"]) for b in blocks)
    extra_rows = max(0, needed - TEMPLATE_CAPACITY)

    footer_quote_cell = "G51"
    spacer_formula_row = 32   # B32 = J32 (dòng kết luận)
    sign_a_row = 45           # A45 = J10 (tên người ký bên A)
    sign_b_row = 40           # D40 = K5  (tên công ty bên B)

    if extra_rows:
        _insert_rows_keep_footer(ws, TEMPLATE_CAPACITY + FIRST_ROW, extra_rows)
        footer_quote_cell = f"G{51 + extra_rows}"
        spacer_formula_row += extra_rows
        sign_a_row += extra_rows
        sign_b_row += extra_rows
        ws.print_area = f"A1:G{45 + extra_rows}"

    # Công thức trong phần chân phải trỏ lại đúng ô sau khi dịch dòng
    ws[f"B{spacer_formula_row}"] = f"=J{spacer_formula_row}"
    ws[f"A{sign_a_row}"] = "=J10"
    ws[f"D{sign_b_row}"] = "=K5"
    ws[footer_quote_cell] = f"Service quotation No: {quote_no}"

    # ---------- đầu biên bản ----------
    ws["F5"] = f"Số: {clean_quote}/BBNT-LM-Z3M"
    ws["A6"] = f"Căn cứ vào báo giá số {clean_quote}"
    ws["A7"] = f"Địa chỉ dự án: {data.get('project_address', '')}"

    year = datetime.now(ZoneInfo("Asia/Ho_Chi_Minh")).year
    day = extras.get("day") or "    "
    month = extras.get("month") or "    "
    ws["A8"] = (
        f"Hôm nay, ngày {day} tháng {month} năm {year}, "
        f"đại diện hai bên gồm có:"
    )

    ws["K5"] = data.get("company", "")
    ws["K6"] = data.get("address", "")
    ws["K7"] = data.get("contact", "")
    ws["K8"] = data.get("phone", "")

    # Người đại diện Bên B (để trống nếu không nhập, ký tay)
    if extras.get("rep_name"):
        ws["C12"] = extras["rep_name"]
    if extras.get("rep_title"):
        ws["E12"] = extras["rep_title"]

    wrap = Alignment(wrap_text=True, vertical="center")
    for c in ["K5", "K6", "K7", "K8"]:
        ws[c].alignment = wrap

    no_wrap = Alignment(wrap_text=False, vertical="center")
    ws["A7"].alignment = no_wrap
    ws["A8"].alignment = no_wrap

    # ---------- bảng hạng mục ----------
    center = Alignment(horizontal="center", vertical="center")
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    width_c = ws.column_dimensions["C"].width or 41
    width_cf = sum(
        (ws.column_dimensions[c].width or 12) for c in "CDEF"
    )

    row = FIRST_ROW
    for i, block in enumerate(blocks):
        stt = 1

        # dòng tiêu đề hạng mục
        title = f"Hạng mục {i + 1} - Hệ thống:\n{block['system']}"
        ws[f"B{row}"] = chr(65 + i)
        ws[f"C{row}"] = title
        ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=6)

        ws[f"B{row}"].alignment = center
        ws[f"B{row}"].font = Font(name="Times New Roman", bold=True, size=12)
        ws[f"C{row}"].alignment = Alignment(
            horizontal="left", vertical="center", wrap_text=True
        )
        ws[f"C{row}"].font = Font(name="Times New Roman", bold=True, size=12)
        for col in "BCDEF":
            ws[f"{col}{row}"].border = border
        ws.row_dimensions[row].height = _estimate_height(title, width_cf)
        row += 1

        # các dòng hàng hóa / nhân công
        for item in block["items"]:
            ws[f"B{row}"] = stt
            ws[f"C{row}"] = item[0]
            ws[f"D{row}"] = item[1]
            ws[f"E{row}"] = item[2]
            ws[f"F{row}"] = item[3]

            ws[f"B{row}"].alignment = center
            ws[f"D{row}"].alignment = center
            ws[f"E{row}"].alignment = center
            ws[f"F{row}"].alignment = center
            ws[f"C{row}"].alignment = wrap

            for col in "BCDEF":
                ws[f"{col}{row}"].border = border
                ws[f"{col}{row}"].font = Font(name="Times New Roman", size=12)
            ws.row_dimensions[row].height = _estimate_height(item[0], width_c)

            row += 1
            stt += 1

    # ---------- font ----------
    for r in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for cell in r:
            if cell.value and cell.font:
                f = copy(cell.font)
                f.name = "Times New Roman"
                cell.font = f

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def output_filename(data):
    return f"Bien_ban_nghiem_thu_{safe_filename(short_quote_no(data.get('quote_no', '')))}.xlsx"
