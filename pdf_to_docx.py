#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Chuyển tài liệu luyện đọc TOEIC (PDF song ngữ Anh - Việt) sang DOCX.

Đặc điểm của PDF nguồn:
  - Heading ("Questions X-Y refer to...") và các đoạn văn tiếng Anh được nhúng
    dưới dạng ẢNH (không có text) -> ta render lại đúng vùng đó thành ảnh và nhúng
    vào DOCX để giống PDF nhất có thể.
  - Bản dịch tiếng Việt và toàn bộ câu hỏi/đáp án là TEXT thật (nhưng dấu thanh
    bị tách rời thành glyph riêng) -> ta tự gom span theo toạ độ rồi chuẩn hoá NFC.
  - Các cụm từ "màu mè" trong bản dịch là ảnh chồng lên text đen bên dưới ->
    ta bỏ hết ảnh này (yêu cầu: không cần màu), text đen bên dưới vẫn đầy đủ.
  - Đáp án đúng đã được IN ĐẬM sẵn trong cột tiếng Anh -> giữ nguyên bold, đồng
    thời bôi đậm luôn đáp án tương ứng ở cột tiếng Việt.

Kết quả: output/{tên file cũ}_new.docx
"""

import io
import os
import re
import glob
import unicodedata
from collections import defaultdict

import fitz  # PyMuPDF
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ----------------------------------------------------------------------------
# Cấu hình
# ----------------------------------------------------------------------------
INPUT_DIR = "LC_input"
OUTPUT_DIR = "LC_output"
IMG_DPI = 200                 # độ phân giải render vùng ảnh tiếng Anh
BAND_TOP_PAD = 22             # chừa thêm phía trên band để không cắt mất heading
BAND_SIDE_PAD = 6
TALL_IMG_MIN_H = 60           # ảnh cao hơn ngưỡng này -> coi là "ô văn bản" (đoạn văn)
CLUSTER_GAP = 45              # khoảng cách dọc để gộp các ảnh nội dung thành 1 band
Y_TOL = 4                     # dung sai gom span cùng một dòng
FONT_NAME = "Calibri"
FONT_SIZE = 10.5


# ----------------------------------------------------------------------------
# Tiện ích tái tạo dòng text từ span (xử lý dấu thanh tiếng Việt tách rời)
# ----------------------------------------------------------------------------
def get_spans(page):
    spans = []
    for block in page.get_text("dict")["blocks"]:
        if block["type"] != 0:
            continue
        for line in block["lines"]:
            for s in line["spans"]:
                if s["text"].strip() == "":
                    continue
                spans.append(s)
    return spans


def cluster_lines(spans):
    """Gom span thành các dòng nhìn thấy được (theo baseline y), rồi sắp theo x."""
    rows = defaultdict(list)
    for s in spans:
        yb = round(s["bbox"][3])
        key = None
        for k in rows:
            if abs(k - yb) <= Y_TOL:
                key = k
                break
        rows[key if key is not None else yb].append(s)

    lines = []
    for yb in sorted(rows):
        ss = sorted(rows[yb], key=lambda s: s["bbox"][0])
        lines.append({
            "y": min(s["bbox"][1] for s in ss),
            "x0": min(s["bbox"][0] for s in ss),
            "x1": max(s["bbox"][2] for s in ss),
            "spans": ss,
        })
    lines.sort(key=lambda l: l["y"])
    return lines


def spans_to_runs(spans):
    """Chuyển danh sách span (đã sắp theo x) thành các run (text, bold), gộp NFC."""
    runs = []
    for s in spans:
        bold = "Bold" in s["font"]
        txt = s["text"]
        if runs and runs[-1][1] == bold:
            runs[-1][0] += txt
        else:
            runs.append([txt, bold])
    # chuẩn hoá NFC từng run và bỏ run rỗng
    out = []
    for txt, bold in runs:
        txt = unicodedata.normalize("NFC", txt)
        if txt != "":
            out.append((txt, bold))
    return out


def runs_text(runs):
    return "".join(t for t, _ in runs).strip()


def line_runs(line):
    return spans_to_runs(sorted(line["spans"], key=lambda s: s["bbox"][0]))


def line_text(line):
    return runs_text(line_runs(line))


# ----------------------------------------------------------------------------
# Phân loại ảnh: nội dung tiếng Anh (giữ) vs overlay màu chồng lên text (bỏ)
# ----------------------------------------------------------------------------
def content_image_bands(page, line_rects):
    """Trả về danh sách band (fitz.Rect) chứa nội dung tiếng Anh cần render."""
    keep = []
    for block in page.get_text("dict")["blocks"]:
        if block["type"] != 1:
            continue
        r = fitz.Rect(block["bbox"])
        # bỏ nếu ảnh chồng lên một dòng text (đó là overlay màu)
        overlaps_text = any(
            r.intersects(tr) and (min(r.y1, tr.y1) - max(r.y0, tr.y0)) > 3
            for tr in line_rects
        )
        if not overlaps_text:
            keep.append(r)
    if not keep:
        return []

    # chỉ giữ cụm ảnh có chứa ít nhất một "ô văn bản" cao (đoạn văn);
    # cụm chỉ gồm các mảnh nhỏ ở đỉnh trang là rác -> loại.
    keep.sort(key=lambda r: r.y0)
    clusters = []
    cur = [keep[0]]
    for r in keep[1:]:
        if r.y0 - cur[-1].y1 <= CLUSTER_GAP:
            cur.append(r)
        else:
            clusters.append(cur)
            cur = [r]
    clusters.append(cur)

    bands = []
    for cl in clusters:
        if not any((r.y1 - r.y0) > TALL_IMG_MIN_H for r in cl):
            continue  # cụm không có đoạn văn -> bỏ
        band = fitz.Rect(
            min(r.x0 for r in cl), min(r.y0 for r in cl),
            max(r.x1 for r in cl), max(r.y1 for r in cl),
        )
        bands.append(band)
    return bands


def render_band(page, band):
    clip = fitz.Rect(
        max(0, band.x0 - BAND_SIDE_PAD),
        max(0, band.y0 - BAND_TOP_PAD),
        min(page.rect.width, band.x1 + BAND_SIDE_PAD),
        min(page.rect.height, band.y1 + 4),
    )
    pix = page.get_pixmap(dpi=IMG_DPI, clip=clip)
    return io.BytesIO(pix.tobytes("png")), clip.width / clip.height


# ----------------------------------------------------------------------------
# Tách 2 cột (Anh | Việt) - phát hiện "rãnh giữa" (gutter) ở cấp độ trang
# ----------------------------------------------------------------------------
MIN_GUTTER = 14          # bề rộng tối thiểu của rãnh giữa hai cột
MIN_QROWS = 4            # số dòng tối thiểu để coi là có vùng 2 cột


def detect_gutter(lines, W):
    """Tìm vị trí bắt đầu cột phải (rightcol_x) một cách tổng quát: đó là toạ độ
    mà NHIỀU dòng cùng có một khoảng trống rộng ngay trước nó. Trả x hoặc None."""
    lob, hib = W * 0.22, W * 0.80   # cột phải không nằm sát mép trái/phải
    starts = []
    for l in lines:
        xs = sorted(l["spans"], key=lambda s: s["bbox"][0])
        for a, b in zip(xs, xs[1:]):
            if b["bbox"][0] - a["bbox"][2] >= MIN_GUTTER and lob <= b["bbox"][0] <= hib:
                starts.append(b["bbox"][0])
    if len(starts) < MIN_QROWS:
        return None
    best_x, best_n = None, 0
    for c in starts:
        n = sum(1 for x in starts if abs(x - c) <= 8)
        if n > best_n:
            best_n, best_x = n, c
    if best_n < MIN_QROWS:
        return None
    cluster = [x for x in starts if abs(x - best_x) <= 8]
    return sum(cluster) / len(cluster)


def classify_line(line, rc):
    """Phân loại dòng theo cột: 'both' (2 cột), 'R' (chỉ cột phải), 'L' (chỉ cột
    trái), 'FULL' (chữ bắc ngang rc -> văn bản chảy liền, không phải bảng)."""
    spans = line["spans"]
    if any(s["bbox"][0] < rc - 2 and s["bbox"][2] > rc + 2 for s in spans):
        return "FULL"
    left = any((s["bbox"][0] + s["bbox"][2]) / 2 < rc for s in spans)
    right = any((s["bbox"][0] + s["bbox"][2]) / 2 >= rc for s in spans)
    if left and right:
        return "both"
    return "L" if left else "R"


QNUM_RE = re.compile(r"^\s*(\d{2,3})\s*[.)]")           # số câu hỏi TOEIC (101-200)
SECTION_RE = re.compile(r"^\s*(Vocab|Bản\s*d|Questions?\b)")


def has_right(line, rc):
    return any((s["bbox"][0] + s["bbox"][2]) / 2 >= rc for s in line["spans"])


def has_left(line, rc):
    return any((s["bbox"][0] + s["bbox"][2]) / 2 < rc for s in line["spans"])


def find_qa_regions(lines, rc):
    """Xác định các vùng câu hỏi 2 cột. Một vùng là chuỗi liền mạch các dòng
    KHÔNG phải prose (không bắc ngang rc) và không phải mục Vocab/Bản dịch; phải
    chứa số câu hỏi hoặc các dòng đáp án (A)-(D) và có nội dung ở cả hai cột.
    Trả list (i_start, i_end) theo chỉ số dòng."""
    n = len(lines)
    regions = []
    i = 0
    while i < n:
        l = lines[i]
        if classify_line(l, rc) == "FULL" or SECTION_RE.match(line_text(l)):
            i += 1
            continue
        # bắt đầu một run các dòng không-prose
        start = i
        end = i
        j = i + 1
        while j < n:
            lj = lines[j]
            if classify_line(lj, rc) == "FULL":
                break
            if SECTION_RE.match(line_text(lj)):
                break
            if lj["y"] - lines[j - 1]["y"] > 60:
                break
            end = j
            j += 1
        # cắt bỏ dòng đầu là prose ngắn (lời chào, tiêu đề) - giữ lại số câu/đáp án
        while start <= end:
            t = line_text(lines[start])
            if QNUM_RE.match(t) or OPT_RE.match(t) or has_right(lines[start], rc):
                break
            start += 1
        seg = lines[start:end + 1]
        is_qa = any(QNUM_RE.match(line_text(x)) for x in seg) or \
            sum(1 for x in seg if OPT_RE.match(line_text(x))) >= 3
        both_cols = any(has_left(x, rc) for x in seg) and any(has_right(x, rc) for x in seg)
        if seg and is_qa and both_cols:
            regions.append((start, end))
        i = end + 1
    return regions


def build_questions(region_lines, rc):
    """Dựng danh sách câu hỏi từ các dòng của một vùng bảng. Cột trái/phải được
    tái tạo độc lập (chịu được EN/VN lệch dòng); mỗi câu là một dải y xác định
    bởi các dòng có số câu hỏi ở cột trái."""
    left_spans, right_spans = [], []
    for l in region_lines:
        for s in l["spans"]:
            if (s["bbox"][0] + s["bbox"][2]) / 2 < rc:
                left_spans.append(s)
            else:
                right_spans.append(s)
    left_lines = cluster_lines(left_spans)
    right_lines = cluster_lines(right_spans)

    starts = [L["y"] for L in left_lines if QNUM_RE.match(line_text(L))]
    if not starts:
        starts = [region_lines[0]["y"]]

    def bucket(col_lines):
        groups = [[] for _ in starts]
        for L in col_lines:
            # bỏ số trang đứng riêng ở cuối trang
            if re.fullmatch(r"\d{1,3}", line_text(L)) and L["y"] > 780:
                continue
            qi = 0
            for k, sy in enumerate(starts):
                if L["y"] >= sy - 8:
                    qi = k
            groups[qi].append(line_runs(L))
        return groups

    left_groups = bucket(left_lines)
    right_groups = bucket(right_lines)

    questions = []
    for lg, rg in zip(left_groups, right_groups):
        questions.append({"left": lg, "right": rg})
    return questions


# ----------------------------------------------------------------------------
# Trích cấu trúc từng trang thành danh sách "item" theo thứ tự đọc
#   item = ("image", bytesio, ratio)
#   item = ("para", runs)                    # 1 dòng full-width
#   item = ("qrow", left_lines, right_lines) # 1 dòng trong bảng 2 cột
# ----------------------------------------------------------------------------
def parse_page(page):
    W = page.rect.width
    spans = get_spans(page)
    lines = cluster_lines(spans)
    gutter = detect_gutter(lines, W)
    # dùng bbox thật của span cho việc kiểm tra overlap ảnh
    real_rects = []
    for l in lines:
        real_rects.append(fitz.Rect(
            l["x0"], min(s["bbox"][1] for s in l["spans"]),
            l["x1"], max(s["bbox"][3] for s in l["spans"]),
        ))
    bands = content_image_bands(page, real_rects)

    # xác định các vùng câu hỏi 2 cột
    regions = find_qa_regions(lines, gutter) if gutter is not None else []
    line_region = {}   # chỉ số dòng -> id vùng
    for rid, (a, b) in enumerate(regions):
        for k in range(a, b + 1):
            line_region[k] = rid

    # tạo danh sách sự kiện theo y để trộn ảnh, đoạn văn và bảng đúng thứ tự
    events = []
    for band in bands:
        events.append((band.y0, "image", band, None))
    emitted_region = set()
    for idx, l in enumerate(lines):
        rid = line_region.get(idx)
        if rid is not None:
            if rid in emitted_region:
                continue
            emitted_region.add(rid)
            events.append((l["y"], "table", regions[rid], None))
        else:
            events.append((l["y"], "line", l, None))
    events.sort(key=lambda e: e[0])

    items = []
    for _, kind, obj, _ in events:
        if kind == "image":
            bio, ratio = render_band(page, obj)
            items.append(("image", bio, ratio))
        elif kind == "table":
            a, b = obj
            questions = build_questions(lines[a:b + 1], gutter)
            propagate_bold(questions)
            items.append(("table", questions))
        else:
            runs = line_runs(obj)
            text = runs_text(runs)
            # bỏ số trang đứng riêng ở cuối trang
            if re.fullmatch(r"\d{1,3}", text) and obj["y"] > 780:
                continue
            if text:
                items.append(("para", runs))
    return items


# ----------------------------------------------------------------------------
# Ghép các "qrow" liên tiếp thành các câu hỏi (mỗi câu = 1 hàng bảng 2 cột)
# ----------------------------------------------------------------------------
QNUM_RE = re.compile(r"^\s*\d+\s*\.")
OPT_RE = re.compile(r"^\s*\(([A-D])\)")


def propagate_bold(questions):
    """Đáp án đúng đã in đậm sẵn ở cột trái (tiếng Anh). Tìm chữ cái đáp án đó và
    bôi đậm luôn dòng tương ứng ở cột phải (tiếng Việt / giải thích)."""
    for q in questions:
        answer_letter = None
        for runs in q["left"]:
            m = OPT_RE.match(runs_text(runs))
            if m and any(b for _, b in runs):
                answer_letter = m.group(1)
                break
        if not answer_letter:
            continue
        for i, runs in enumerate(q["right"]):
            m = OPT_RE.match(runs_text(runs))          # cột VN dạng "(B) ..."
            if m and m.group(1) == answer_letter:
                q["right"][i] = [(t, True) for t, _ in runs]


# ----------------------------------------------------------------------------
# Xây dựng DOCX
# ----------------------------------------------------------------------------
def set_cell_border(cell, **kwargs):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    borders = tcPr.find(qn("w:tcBorders"))
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tcPr.append(borders)
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "BFBFBF")
        borders.append(el)


def add_runs_paragraph(container, runs, size=FONT_SIZE, space_after=0):
    p = container.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    for text, bold in runs:
        r = p.add_run(text)
        r.font.name = FONT_NAME
        r.font.size = Pt(size)
        r.bold = bool(bold)
    return p


def fill_cell(cell, lines):
    cell.paragraphs[0]._p.getparent().remove(cell.paragraphs[0]._p)
    for runs in lines:
        p = cell.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        for text, bold in runs:
            r = p.add_run(text)
            r.font.name = FONT_NAME
            r.font.size = Pt(FONT_SIZE)
            r.bold = bool(bold)


def build_docx(all_pages_items, out_path, content_width_in):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.55)
    section.left_margin = Inches(0.6)
    section.right_margin = Inches(0.6)
    usable = content_width_in

    style = doc.styles["Normal"]
    style.font.name = FONT_NAME
    style.font.size = Pt(FONT_SIZE)

    first_item = True
    for items in all_pages_items:
        # gom các qrow liên tiếp để dựng bảng câu hỏi
        i = 0
        while i < len(items):
            kind = items[i][0]
            if kind == "image":
                # mỗi đoạn văn (ảnh) bắt đầu trên một trang mới, giống bố cục PDF
                if not first_item:
                    doc.add_page_break()
                _, bio, ratio = items[i]
                width = min(usable, 6.6)
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_after = Pt(4)
                run = p.add_run()
                run.add_picture(bio, width=Inches(width))
                first_item = False
                i += 1
            elif kind == "para":
                add_runs_paragraph(doc, items[i][1])
                first_item = False
                i += 1
            elif kind == "table":
                questions = items[i][1]
                table = doc.add_table(rows=0, cols=2)
                table.autofit = False
                col_w = Inches(usable / 2)
                for q in questions:
                    if not q["left"] and not q["right"]:
                        continue
                    row = table.add_row()
                    for cell, lines in ((row.cells[0], q["left"]),
                                        (row.cells[1], q["right"])):
                        cell.width = col_w
                        set_cell_border(cell)
                        fill_cell(cell, lines)
                for row in table.rows:
                    row.cells[0].width = col_w
                    row.cells[1].width = col_w
                doc.add_paragraph().paragraph_format.space_after = Pt(2)
                first_item = False
                i += 1
            else:
                i += 1

    doc.save(out_path)


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def convert(pdf_path):
    name = os.path.splitext(os.path.basename(pdf_path))[0]
    out_path = os.path.join(OUTPUT_DIR, f"{name}_new.docx")
    doc = fitz.open(pdf_path)
    all_items = [parse_page(page) for page in doc]
    # độ rộng nội dung = khổ giấy - lề
    page_w_in = doc[0].rect.width / 72.0
    content_width_in = page_w_in - 1.2
    doc.close()
    build_docx(all_items, out_path, content_width_in)
    print(f"  -> {out_path}")


def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    pdfs = sorted(glob.glob(os.path.join(INPUT_DIR, "*.pdf")))
    if not pdfs:
        print("Không tìm thấy file PDF nào trong thư mục 'input/'.")
        return
    for pdf in pdfs:
        print(f"Đang xử lý: {os.path.basename(pdf)}")
        convert(pdf)
    print(f"\nHoàn tất {len(pdfs)} file. Kết quả nằm trong thư mục '{OUTPUT_DIR}/'.")


if __name__ == "__main__":
    main()
