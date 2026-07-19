#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Bóc tách nội dung các file DOCX luyện đọc TOEIC (song ngữ Anh - Việt) trong
thư mục `output/` thành các file XLSX tương ứng trong thư mục `output-parsed/`,
đặt tên `{tên file}_parsed.xlsx`.

Cấu trúc DOCX nguồn (do pdf_to_docx.py tạo ra), lặp lại cho từng bài đọc:
  1. Một ảnh  -> đoạn văn tiếng Anh của bài đọc (không cần lấy).
  2. Dòng "Bản dịch:" rồi các đoạn văn -> BẢN DỊCH tiếng Việt của bài đọc.
  3. Một bảng 2 cột: cột TRÁI = câu hỏi + đáp án tiếng Anh (đề gốc),
     cột PHẢI = bản dịch tiếng Việt của câu hỏi + đáp án.
     Đáp án đúng đã được IN ĐẬM sẵn ở cả hai cột.
  4. (tuỳ chọn) Dòng "Vocab:" rồi vài từ vựng -> bỏ qua.

Quy ước xuất ra XLSX (13 cột) theo yêu cầu:
   1 STT           : số câu hỏi gốc (176, 177, ...)
   2 Dạng câu hỏi  : mặc định "trắc nghiệm"
   3 Audio         : để trống
   4 Image         : để trống
   5 Câu hỏi       : đề câu hỏi tiếng Anh (bỏ số thứ tự, bỏ đáp án)
   6-9 A/B/C/D     : nội dung 4 đáp án tiếng Anh (chỉ nội dung)
   10 Đáp án       : chữ cái đáp án đúng (A/B/C/D) - lấy từ chữ in đậm
   11 Giải thích   : bản dịch tiếng Việt của câu hỏi + đáp án (cột phải)
   12 Transcript   : để trống
   13 Bản dịch     : bản dịch tiếng Việt của bài đọc, MERGE ô cho các câu
                     hỏi cùng một bài đọc.
"""

import os
import re
import glob

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

INPUT_DIR = "output"
OUTPUT_DIR = "output-parsed"

HEADERS = [
    "STT", "Dạng câu hỏi", "Audio", "Image", "Câu hỏi",
    "A", "B", "C", "D", "Đáp án", "Giải thích", "Transcript", "Bản dịch",
]
DEFAULT_TYPE = "Trắc nghiệm"

NUM_RE = re.compile(r"^\s*(\d{1,3})\s*[.)]\s*")
OPT_RE = re.compile(r"^\(([A-D])\)\s*(.*)$")


# ----------------------------------------------------------------------------
# Duyệt các block (đoạn văn / bảng) đúng thứ tự trong tài liệu
# ----------------------------------------------------------------------------
def iter_blocks(doc):
    body = doc.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def para_has_image(p):
    return "graphicData" in p._p.xml or "<w:drawing" in p._p.xml


def cell_lines(cell):
    """Trả về danh sách (text, is_bold) cho từng đoạn không rỗng trong ô."""
    out = []
    for p in cell.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        bold = any(r.bold for r in p.runs if r.text and r.text.strip())
        out.append((txt, bold))
    return out


# ----------------------------------------------------------------------------
# Bóc 1 ô câu hỏi thành: số câu, đề bài, các đáp án, chữ cái in đậm
# ----------------------------------------------------------------------------
def parse_question_cell(cell):
    lines = cell_lines(cell)
    number = None
    stem_parts = []
    options = {}          # letter -> text
    order = []            # thứ tự xuất hiện của đáp án
    bold_letter = None
    cur = None            # đáp án đang gom dở (None = đang ở phần đề)

    for i, (txt, bold) in enumerate(lines):
        t = txt
        if i == 0:
            m = NUM_RE.match(t)
            if m:
                number = int(m.group(1))
                t = t[m.end():].strip()
                if not t:
                    continue
        mo = OPT_RE.match(t)
        if mo:
            cur = mo.group(1)
            options[cur] = mo.group(2).strip()
            order.append(cur)
            if bold and bold_letter is None:
                bold_letter = cur
        elif cur is None:
            stem_parts.append(t)
        else:
            # dòng nối tiếp của đáp án hiện tại
            options[cur] = (options[cur] + " " + t).strip()
            if bold and bold_letter is None:
                bold_letter = cur

    stem = " ".join(stem_parts).strip()
    return {
        "number": number,
        "stem": stem,
        "options": options,
        "order": order,
        "answer": bold_letter,
    }


def build_vn_explanation(vn):
    """Ghép đề + đáp án tiếng Việt (cột phải) thành một khối bản dịch câu hỏi."""
    parts = []
    if vn["stem"]:
        parts.append(vn["stem"])
    for L in vn["order"]:
        parts.append(f"({L}) {vn['options'].get(L, '')}".rstrip())
    return "\n".join(parts).strip()


# ----------------------------------------------------------------------------
# Bóc toàn bộ tài liệu -> danh sách nhóm bài đọc, mỗi nhóm gồm bản dịch + câu hỏi
# ----------------------------------------------------------------------------
def parse_document(path):
    doc = Document(path)
    groups = []           # [{"translation": str, "questions": [row...]}]
    collecting = False    # đang gom bản dịch bài đọc
    translation = []
    last_num = 0

    for blk in iter_blocks(doc):
        if isinstance(blk, Paragraph):
            if para_has_image(blk):
                collecting = False
                translation = []
                continue
            txt = blk.text.strip()
            if not txt:
                continue
            low = txt.lower()
            if low.startswith("bản dịch"):
                collecting = True
                translation = []
                continue
            if low.startswith("vocab"):
                collecting = False
                continue
            if collecting:
                translation.append(txt)
        else:  # Table
            trans_text = "\n".join(translation).strip()
            questions = []
            for row in blk.rows:
                cells = row.cells
                if len(cells) < 2:
                    continue
                en = parse_question_cell(cells[0])
                vn = parse_question_cell(cells[1])
                # bỏ hàng rỗng (không có đề lẫn đáp án)
                if not en["stem"] and not en["options"]:
                    continue
                number = en["number"] or vn["number"]
                if number is None:
                    number = last_num + 1
                last_num = number

                answer = en["answer"] or vn["answer"] or ""
                questions.append({
                    "stt": number,
                    "question": en["stem"],
                    "A": en["options"].get("A", ""),
                    "B": en["options"].get("B", ""),
                    "C": en["options"].get("C", ""),
                    "D": en["options"].get("D", ""),
                    "answer": answer,
                    "explanation": build_vn_explanation(vn),
                })
            if questions:
                groups.append({"translation": trans_text, "questions": questions})
            collecting = False
            translation = []

    return groups


# ----------------------------------------------------------------------------
# Ghi ra XLSX (13 cột), merge cột "Bản dịch" theo từng bài đọc
# ----------------------------------------------------------------------------
THIN = Side(style="thin", color="D0D0D0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEADER_FILL = PatternFill("solid", fgColor="D9E1F2")
WRAP_TOP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

# bề rộng cột (index 1..13)
COL_WIDTHS = [6, 14, 8, 8, 42, 26, 26, 26, 26, 8, 42, 12, 46]


def write_xlsx(groups, out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Questions"

    # tiêu đề
    for c, name in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=c, value=name)
        cell.font = Font(bold=True)
        cell.fill = HEADER_FILL
        cell.alignment = CENTER
        cell.border = BORDER
    ws.freeze_panes = "A2"

    r = 2
    for g in groups:
        start_row = r
        for q in g["questions"]:
            values = [
                q["stt"], DEFAULT_TYPE, "", "", q["question"],
                q["A"], q["B"], q["C"], q["D"], q["answer"],
                q["explanation"], "", g["translation"],
            ]
            for c, v in enumerate(values, start=1):
                cell = ws.cell(row=r, column=c, value=v)
                cell.border = BORDER
                if c in (1, 2, 3, 4, 10):          # cột ngắn -> căn giữa
                    cell.alignment = CENTER
                else:
                    cell.alignment = WRAP_TOP
            r += 1
        # merge cột "Bản dịch" (cột 13) cho cả nhóm bài đọc
        if r - 1 > start_row:
            ws.merge_cells(start_row=start_row, start_column=13,
                           end_row=r - 1, end_column=13)
        ws.cell(row=start_row, column=13).alignment = WRAP_TOP

    for c, w in enumerate(COL_WIDTHS, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w

    wb.save(out_path)


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def convert(docx_path):
    base = os.path.splitext(os.path.basename(docx_path))[0]
    if base.endswith("_new"):
        base = base[:-4]
    out_path = os.path.join(OUTPUT_DIR, f"{base}_parsed.xlsx")
    groups = parse_document(docx_path)
    write_xlsx(groups, out_path)
    total = sum(len(g["questions"]) for g in groups)
    print(f"  -> {out_path}  ({len(groups)} bài đọc, {total} câu hỏi)")


def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    docs = sorted(glob.glob(os.path.join(INPUT_DIR, "*.docx")))
    if not docs:
        print(f"Không tìm thấy file DOCX nào trong thư mục '{INPUT_DIR}/'.")
        return
    for d in docs:
        print(f"Đang xử lý: {os.path.basename(d)}")
        convert(d)
    print(f"\nHoàn tất {len(docs)} file. Kết quả trong thư mục '{OUTPUT_DIR}/'.")


if __name__ == "__main__":
    main()
