#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Convert PDF "Giải chi tiết TOEIC LC" (LC_input/) sang DOCX chỉnh sửa được,
giữ đúng format gốc: bảng 2 cột Anh - Việt, hàng PART màu cam, đáp án in đậm
(kể cả bold nội dòng trong transcript), tiêu đề trang đầu.

Vì sao không dùng thư viện convert trực tiếp (pdf2docx, v.v.):
  - Chữ nhìn thấy trong PDF nguồn là HÀNG TRĂM ẢNH NHỎ mỗi trang, còn lớp
    text ẩn bên dưới có metrics hỏng (mọi glyph bề rộng = 0, mất khoảng
    trắng quanh ký tự có dấu) -> mọi cách tái tạo theo toạ độ text đều hỏng,
    pdf2docx thì treo vô hạn khi phân tích số lượng ảnh đó.
  - Bù lại, KHUNG BẢNG là vector thật -> lấy được toạ độ chính xác từng ô.

Cách làm:
  1. Trích khung bảng (đường kẻ ngang/dọc) từ vector drawings -> hàng/ô.
  2. Render từng ô rồi OCR bằng Apple Vision (vi-VT + en-US, offline).
  3. Phát hiện chữ đậm theo từng TỪ bằng tỷ lệ mực sống sót sau phép co
     (erosion 2x2): nét đậm dày hơn nên tỷ lệ cao hơn hẳn (~0.78 vs ~0.62).
  4. Phát hiện màu chữ (cam cho hàng PART, xanh cho tiêu đề) từ pixel mực.
  5. Dựng lại DOCX bằng python-docx: bảng 2 cột đúng bề rộng, hàng PART
     merge 2 ô, giữ bold/màu, mỗi trang PDF = 1 trang DOCX.

Kết quả: LC_output/{tên file gốc}_converted.docx

Cách chạy (dùng Python trong venv/ - đã cài pymupdf, python-docx, opencv,
pyobjc-framework-Vision):
    venv/bin/python LC_pdf_to_docx.py              # mọi PDF trong LC_input/
    venv/bin/python LC_pdf_to_docx.py <file.pdf>   # 1 file cụ thể
"""

import io
import re
import sys
import time
from collections import namedtuple
from pathlib import Path

import cv2
import fitz  # PyMuPDF
import numpy as np
import objc
import Quartz
import Vision
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Emu, Mm, Pt, RGBColor

BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "LC_input"
OUTPUT_DIR = BASE_DIR / "LC_output"

DPI = 250                  # độ phân giải render để OCR
SCALE = DPI / 72.0
INK_THRESHOLD = 170        # gray < ngưỡng này = pixel mực
BOLD_RATIO = 0.70          # tỷ lệ mực sau erosion 2x2: > ngưỡng -> chữ đậm
CONTENT_TOP = 62.0         # bỏ logo header phía trên
CONTENT_BOTTOM = 790.0     # bỏ footer marketing + số trang phía dưới
LINE_TOL = 2.5             # gom các đường kẻ trùng nhau (pt)
CELL_INSET_X = 1.5         # cắt lùi khỏi đường kẻ dọc (pt)
CELL_INSET_Y = 0.75        # cắt lùi khỏi đường kẻ ngang - phải nhỏ, kẻo mất
                           # dấu chấm dưới của ậ/ạ ở dòng sát viền (pt)
BASE_FONT = "Calibri"
BASE_SIZE = 10.5           # pt, cỡ chữ trong bảng

# đồ hoạ minh hoạ (hoá đơn, biểu đồ... của câu "look at the graphic") là khối
# ảnh LỚN, khác hẳn các mảnh ảnh-chữ cao ~16pt -> nhận diện theo kích thước
GFX_MIN_W = 40             # pt
GFX_MIN_H = 22             # pt
GFX_DPI = 220              # độ phân giải render đồ hoạ nhúng vào DOCX

ORANGE = RGBColor(0xED, 0x7D, 0x31)
BLUE = RGBColor(0x00, 0x70, 0xC0)

Line = namedtuple("Line", "y0 y1 x0 x1 words rgb")

# dòng bắt đầu một đoạn mới trong ô: số câu "7." / "50-52", đáp án "(A)",
# "PART 2", nhãn "Lời dịch"/"Tóm tắt"/"Vocab", lượt thoại "M-Au"/"W-Br"...
NEW_PARA_RE = re.compile(
    r"^\s*(?:\(?[A-D][).]"
    r"|\d{1,3}\s*[.\-–—]"
    r"|PART\b"
    r"|Lời\s*dịch|Tóm\s*tắt|Vocab"
    r"|[MW]\s?[-–—]\s?[A-Z][a-z])"
)


# ----------------------------------------------------------------------------
# 1. Trích khung bảng từ vector drawings
# ----------------------------------------------------------------------------
def _cluster(values, tol):
    """Gom các giá trị gần nhau, trả về list giá trị trung bình mỗi cụm."""
    out = []
    for v in sorted(values):
        if out and v - out[-1][-1] <= tol:
            out[-1].append(v)
        else:
            out.append([v])
    return [sum(c) / len(c) for c in out]


def extract_grid(page):
    """Trả về (row_ys, vlines): các mốc y của hàng và list đường dọc
    dạng (x, [khoảng y đã hợp nhất])."""
    hys, vsegs = [], []
    for d in page.get_drawings():
        for item in d["items"]:
            if item[0] == "re":
                r = item[1]
            elif item[0] == "l":
                p1, p2 = item[1], item[2]
                r = fitz.Rect(min(p1.x, p2.x), min(p1.y, p2.y),
                              max(p1.x, p2.x), max(p1.y, p2.y))
            else:
                continue
            if r.y0 < CONTENT_TOP or r.y1 > CONTENT_BOTTOM:
                continue
            w, h = r.x1 - r.x0, r.y1 - r.y0
            if h <= 2.5 and w > 8:
                hys.append((r.y0 + r.y1) / 2)
            elif w <= 2.5 and h > 8:
                vsegs.append(((r.x0 + r.x1) / 2, r.y0, r.y1))

    row_ys = _cluster(hys, LINE_TOL)

    # gom đường dọc theo x rồi hợp nhất các khoảng y (cho phép hở < 3pt)
    vlines = []
    for x in _cluster([v[0] for v in vsegs], LINE_TOL):
        ivs = sorted((y0, y1) for vx, y0, y1 in vsegs if abs(vx - x) <= LINE_TOL + 0.5)
        merged = []
        for y0, y1 in ivs:
            if merged and y0 - merged[-1][1] <= 3:
                merged[-1][1] = max(merged[-1][1], y1)
            else:
                merged.append([y0, y1])
        vlines.append((x, merged))
    return row_ys, vlines


def build_tables(row_ys, vlines):
    """Ghép các mốc y + đường dọc thành list bảng.
    Mỗi bảng = list hàng; mỗi hàng = (y0, y1, [x0, x1, ...] mốc cột)."""
    def spanning_xs(y0, y1):
        xs = []
        for x, ivs in vlines:
            if any(a <= y0 + 3 and b >= y1 - 3 for a, b in ivs):
                xs.append(x)
        return xs

    tables, current = [], []
    for y0, y1 in zip(row_ys, row_ys[1:]):
        xs = spanning_xs(y0, y1)
        if len(xs) >= 2 and y1 - y0 > 6:
            current.append((y0, y1, xs))
        elif current:
            tables.append(current)
            current = []
    if current:
        tables.append(current)
    return tables


# ----------------------------------------------------------------------------
# 2. OCR một vùng bằng Apple Vision + phát hiện bold/màu theo từ
# ----------------------------------------------------------------------------
def _recognize(png_bytes, fast=False):
    """Chạy Vision trên ảnh PNG, trả về list observation (chưa xử lý).
    fast=True dùng engine cũ - kém chính xác nhưng chịu nhận các mẩu text
    cực ngắn (số câu '5.' đứng riêng) mà engine Accurate bỏ qua."""
    data = Quartz.CFDataCreate(None, png_bytes, len(png_bytes))
    src = Quartz.CGImageSourceCreateWithData(data, None)
    if src is None:
        return []
    img = Quartz.CGImageSourceCreateImageAtIndex(src, 0, None)
    if img is None:
        return []
    req = Vision.VNRecognizeTextRequest.alloc().init()
    req.setRecognitionLevel_(
        Vision.VNRequestTextRecognitionLevelFast if fast
        else Vision.VNRequestTextRecognitionLevelAccurate)
    req.setRecognitionLanguages_(["vi-VT", "en-US"])
    req.setUsesLanguageCorrection_(not fast)
    handler = Vision.VNImageRequestHandler.alloc().initWithCGImage_options_(img, None)
    ok, _ = handler.performRequests_error_([req], None)
    return list(req.results() or []) if ok else []


def _harvest_lines(observations, ink, eroded, arr, ox, oy, rw, rh):
    """Chuyển observation thành dòng (y_top, y_bot, words, màu) theo pixel
    toàn ô. Toạ độ normalized của observation được ánh xạ về vùng pixel gốc
    (ox, oy, rw, rh) để đo bold/màu trên ảnh KHÔNG phóng to (erosion phụ
    thuộc độ dày nét)."""
    lines = []
    for obs in observations:
        cand = obs.topCandidates_(1)[0]
        text = str(cand.string())
        bb = obs.boundingBox()
        y_top = oy + (1 - bb.origin.y - bb.size.height) * rh
        y_bot = oy + (1 - bb.origin.y) * rh

        words, colors = [], []
        pos = 0
        prev_bold = False
        for w in text.split(" "):
            if w:
                bold = prev_bold
                box, _err = cand.boundingBoxForRange_error_(
                    Quartz.NSRange(pos, len(w)), None)
                if box is not None:
                    b = box.boundingBox()
                    x0 = max(int(ox + b.origin.x * rw), 0)
                    x1 = int(ox + (b.origin.x + b.size.width) * rw)
                    y1p = int(oy + (1 - b.origin.y) * rh)
                    y0p = max(int(oy + (1 - b.origin.y - b.size.height) * rh), 0)
                    region_ink = ink[y0p:y1p, x0:x1]
                    n_ink = int(region_ink.sum())
                    if n_ink > 20:
                        bold = eroded[y0p:y1p, x0:x1].sum() / n_ink > BOLD_RATIO
                        ys, xs = np.nonzero(region_ink)
                        colors.append(arr[y0p + ys, x0 + xs].mean(axis=0))
                words.append((w, bold))
                prev_bold = bold
            pos += len(w) + 1
        if words:
            bgr = np.mean(colors, axis=0) if colors else np.zeros(3)
            x0 = ox + bb.origin.x * rw
            x1 = ox + (bb.origin.x + bb.size.width) * rw
            lines.append(Line(y_top, y_bot, x0, x1, words,
                              (bgr[2], bgr[1], bgr[0])))
    return lines


def _rescue_missed_bands(lines, ink, eroded, arr, skip_ranges=()):
    """Vision hay bỏ sót dòng quá ngắn (vd số câu '1.' đứng riêng). Tìm các
    dải mực chưa được dòng nào phủ, phóng to 3 lần rồi OCR lại. Rất dè dặt
    để không OCR lại các lát cắt của dòng đã nhận (sinh text trùng/rác).
    skip_ranges: các khoảng pixel-y cần bỏ qua (vùng đồ hoạ nhúng ảnh)."""
    H, W = ink.shape
    covered = np.zeros(H, dtype=bool)
    for line in lines:
        covered[max(int(line.y0) - 4, 0):min(int(line.y1) + 4, H)] = True
    for y0, y1 in skip_ranges:
        covered[max(int(y0), 0):min(int(y1), H)] = True
    ink_rows = ink.sum(axis=1) > 2
    bands, start = [], None
    for y in range(H):
        if ink_rows[y] and not covered[y]:
            start = y if start is None else start
        elif start is not None:
            bands.append((start, y))
            start = None
    if start is not None:
        bands.append((start, H))

    def accept(observations, ox, oy, rw, rh):
        added = 0
        for obs in observations:
            cand = obs.topCandidates_(1)[0]
            if cand.confidence() < 0.35 \
                    or not re.search(r"[0-9A-Za-zÀ-ỹ]", str(cand.string())):
                continue
            got = _harvest_lines([obs], ink, eroded, arr, ox, oy, rw, rh)
            # bỏ nếu chồng lấp đáng kể lên dòng đã nhận
            for line in got:
                seg = covered[max(int(line.y0), 0):min(int(line.y1), H)]
                if seg.size and seg.mean() > 0.5:
                    continue
                lines.append(line)
                added += 1
        return added

    for y0, y1 in bands:
        # một dòng chữ thật ở 250dpi cao >= ~20px; lát mỏng hơn là phần thò
        # ra của dòng đã nhận -> bỏ
        if y1 - y0 < 12 or int(ink[y0:y1].sum()) < 60:
            continue
        y0p, y1p = max(y0 - 4, 0), min(y1 + 4, H)
        big = cv2.resize(arr[y0p:y1p], None, fx=3, fy=3,
                         interpolation=cv2.INTER_CUBIC)
        okenc, buf = cv2.imencode(".png", big)
        if okenc and accept(_recognize(buf.tobytes()), 0, y0p, W, y1p - y0p):
            continue
        # engine Accurate bỏ qua mẩu quá ngắn -> cắt sát vùng mực, phóng to
        # 4 lần, thêm viền trắng rồi thử engine Fast
        cols = np.nonzero(ink[y0p:y1p].sum(axis=0) > 0)[0]
        if cols.size == 0:
            continue
        x0p, x1p = max(int(cols.min()) - 8, 0), min(int(cols.max()) + 8, W)
        big = cv2.resize(arr[y0p:y1p, x0p:x1p], None, fx=4, fy=4,
                         interpolation=cv2.INTER_CUBIC)
        big = cv2.copyMakeBorder(big, 40, 40, 40, 40,
                                 cv2.BORDER_CONSTANT, value=(255, 255, 255))
        okenc, buf = cv2.imencode(".png", big)
        if okenc:
            # ảnh có viền 40px + phóng 4x: ánh xạ ngược về pixel gốc
            accept(_recognize(buf.tobytes(), fast=True),
                   x0p - 10, y0p - 10, big.shape[1] / 4, big.shape[0] / 4)
    return lines


def page_graphics(page):
    """Tìm các khối đồ hoạ minh hoạ trên trang (khối ảnh lớn trong vùng nội
    dung), gộp các khối chạm/gần nhau. Trả về list fitz.Rect (toạ độ trang)."""
    rects = []
    for b in page.get_text("dict")["blocks"]:
        if b["type"] != 1:
            continue
        r = fitz.Rect(b["bbox"])
        if r.y0 < CONTENT_TOP or r.y1 > CONTENT_BOTTOM:
            continue
        if r.width >= GFX_MIN_W and r.height >= GFX_MIN_H:
            rects.append(r)
    # gộp các khối giao nhau hoặc cách nhau < 8pt (đồ hoạ ghép từ nhiều mảnh)
    merged = True
    while merged:
        merged = False
        out = []
        for r in rects:
            for o in out:
                if fitz.Rect(r.x0 - 8, r.y0 - 8, r.x1 + 8, r.y1 + 8).intersects(o):
                    o.include_rect(r)
                    merged = True
                    break
            else:
                out.append(fitz.Rect(r))
        rects = out
    return rects


def ocr_region(page, rect, graphics=()):
    """OCR vùng rect của trang. Trả về list item theo thứ tự đọc:
      ("text", y_trang, [(từ, bold), ...], màu_RGB)
      ("img",  y_trang, png_bytes, bề_rộng_pt)  - đồ hoạ minh hoạ nhúng ảnh."""
    rect = fitz.Rect(rect.x0 + CELL_INSET_X, rect.y0 + CELL_INSET_Y,
                     rect.x1 - CELL_INSET_X, rect.y1 - CELL_INSET_Y)
    if rect.is_empty or rect.width < 4 or rect.height < 4:
        return []
    pix = page.get_pixmap(dpi=DPI, clip=rect)
    png = pix.tobytes("png")
    arr = cv2.imdecode(np.frombuffer(png, np.uint8), cv2.IMREAD_COLOR)
    if arr is None:
        return []
    H, W = arr.shape[:2]
    gray = cv2.cvtColor(arr, cv2.COLOR_BGR2GRAY)
    ink = (gray < INK_THRESHOLD).astype(np.uint8)
    eroded = cv2.erode(ink, np.ones((2, 2), np.uint8))

    gfx = [g for g in graphics if g.intersects(rect)]
    gfx_px = [((g.y0 - rect.y0) * SCALE, (g.y1 - rect.y0) * SCALE) for g in gfx]

    lines = _harvest_lines(_recognize(png), ink, eroded, arr, 0, 0, W, H)
    lines = _rescue_missed_bands(lines, ink, eroded, arr, skip_ranges=gfx_px)
    lines.sort(key=lambda l: l.y0)

    def inside_graphic(line):
        cy = rect.y0 + (line.y0 + line.y1) / 2 / SCALE
        cx = rect.x0 + (line.x0 + line.x1) / 2 / SCALE
        return any(g.y0 - 2 <= cy <= g.y1 + 2 and g.x0 - 2 <= cx <= g.x1 + 2
                   for g in gfx)

    items = [("text", rect.y0 + line.y0 / SCALE, line.words, line.rgb)
             for line in lines if not inside_graphic(line)]
    for g in gfx:
        clip = fitz.Rect(g.x0 - 2, g.y0 - 2, g.x1 + 2, g.y1 + 2) & page.rect
        gpix = page.get_pixmap(dpi=GFX_DPI, clip=clip)
        items.append(("img", g.y0, gpix.tobytes("png"), clip.width))
    items.sort(key=lambda it: it[1])
    return items


def lines_to_paragraphs(items):
    """Gộp các item OCR thành đoạn: dòng text khớp NEW_PARA_RE mở đoạn mới,
    dòng khác nối tiếp đoạn trước; đồ hoạ đứng riêng một item. Trả về list:
      ("para", runs, màu)  với runs = [(text, bold), ...]
      ("img",  png_bytes, bề_rộng_pt)"""
    paras = []
    for it in items:
        if it[0] == "img":
            paras.append({"img": (it[2], it[3])})
            continue
        _kind, _y, words, rgb = it
        text = " ".join(w for w, _ in words)
        if not paras or "img" in paras[-1] or NEW_PARA_RE.match(text):
            paras.append({"words": list(words), "colors": [rgb]})
        else:
            paras[-1]["words"].extend(words)
            paras[-1]["colors"].append(rgb)

    out = []
    for p in paras:
        if "img" in p:
            out.append(("img", *p["img"]))
            continue
        words = _uniform_bold(p["words"]) if UNIFORM_BOLD_RE.match(
            p["words"][0][0]) else _smooth_bold(p["words"])
        runs = []
        for w, bold in words:
            w = _fix_glued_digits(w)
            if runs and runs[-1][1] == bold:
                runs[-1][0] += (" " + w)
            else:
                runs.append([w, bold])
        rgb = tuple(np.mean(p["colors"], axis=0))
        out.append(("para", [(t, b) for t, b in runs], rgb))
    return out


# đoạn đáp án "(A) ...", số câu "7."/"50-52", "PART ..." trong tài liệu nguồn
# luôn đậm/thường TOÀN ĐOẠN -> biểu quyết theo đa số (tính theo số ký tự)
UNIFORM_BOLD_RE = re.compile(r"^(?:\(?[A-D][).]|\d{1,3}[.)]?|\d{1,3}\s*[-–]\s*\d{1,3}\.?|PART)$")


def _uniform_bold(words):
    total = sum(len(w) for w, _ in words)
    boldn = sum(len(w) for w, b in words if b)
    bold = boldn * 2 > total
    return [(w, bold) for w, _ in words]


def _smooth_bold(words):
    """Từ rất ngắn (thường là chữ số lẻ) hay bị đo bold sai — nếu cả hai từ
    bên cạnh cùng kiểu ngược lại thì sửa theo hàng xóm."""
    ws = [list(w) for w in words]
    for i, (txt, bold) in enumerate(ws):
        if len(txt.strip(".,;:()")) <= 2:
            prev_b = ws[i - 1][1] if i > 0 else None
            next_b = ws[i + 1][1] if i < len(ws) - 1 else None
            neighbors = [b for b in (prev_b, next_b) if b is not None]
            if neighbors and all(b != bold for b in neighbors) \
                    and len({*neighbors}) == 1:
                ws[i][1] = neighbors[0]
    return [(t, b) for t, b in ws]


VN_SPECIFIC = re.compile(r"[ăâđêôơưàảãáạằẳẵắặầẩẫấậèẻẽéẹềểễếệìỉĩíịòỏõóọồổỗốộ"
                         r"ờởỡớợùủũúụừửữứựỳỷỹýỵĂÂĐÊÔƠƯ]", re.IGNORECASE)


def _fix_glued_digits(w):
    """OCR đôi khi nuốt khoảng trắng quanh chữ số: 'mặc1chiếc' -> 'mặc 1 chiếc'.
    Chỉ tách digit->chữ khi phần chữ là tiếng Việt (tránh phá '21st')."""
    w = re.sub(r"([A-Za-zÀ-ỹ])(\d)", r"\1 \2", w)
    w = re.sub(r"(\d)([A-Za-zÀ-ỹ]+)",
               lambda m: f"{m.group(1)} {m.group(2)}"
               if VN_SPECIFIC.search(m.group(2)) else m.group(0), w)
    return w


def pick_color(rgb):
    """Màu chữ: cam (hàng PART), xanh (tiêu đề) hoặc None (đen mặc định)."""
    r, g, b = rgb
    if r - b > 50 and r > 120:
        return ORANGE
    if b - r > 50 and b > 120:
        return BLUE
    return None


# ----------------------------------------------------------------------------
# 3. Dựng DOCX
# ----------------------------------------------------------------------------
def set_cell_borders(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "6")
        el.set(qn("w:color"), "404040")
        borders.append(el)
    tcPr.append(borders)


def fill_container(container, items, size=BASE_SIZE, align=None, max_w_pt=None):
    """Ghi list item ("para", runs, rgb) / ("img", png, w_pt) vào cell/document.
    Paragraph đầu của cell được tái sử dụng để tránh dòng trống thừa."""
    first = True
    for it in items:
        if first and container.paragraphs and not container.paragraphs[0].runs \
                and container.paragraphs[0].text == "":
            p = container.paragraphs[0]
        else:
            p = container.add_paragraph()
        first = False
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.0
        if align is not None:
            p.alignment = align

        if it[0] == "img":
            _kind, png, w_pt = it
            if max_w_pt is not None:
                w_pt = min(w_pt, max_w_pt)
            p.add_run().add_picture(io.BytesIO(png), width=Emu(int(w_pt * 12700)))
            continue

        _kind, runs, rgb = it
        color = pick_color(rgb)
        for text, bold in runs:
            r = p.add_run(text)
            r.font.name = BASE_FONT
            r.font.size = Pt(size)
            r.bold = bold or (color is not None)
            if color is not None:
                r.font.color.rgb = color


def add_table(doc, page, rows, graphics=()):
    """rows: list (y0, y1, xs). Bảng luôn dựng theo bộ cột đầy đủ nhất;
    hàng ít cột hơn (vd hàng PART) thì merge các ô."""
    all_xs = sorted({round(x) for _, _, xs in rows for x in xs})
    col_xs = _cluster(all_xs, LINE_TOL)
    ncols = len(col_xs) - 1
    if ncols < 1:
        return

    table = doc.add_table(rows=0, cols=ncols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    col_widths = [Emu(int((col_xs[i + 1] - col_xs[i]) * 12700))
                  for i in range(ncols)]

    for y0, y1, xs in rows:
        row = table.add_row()
        for i, w in enumerate(col_widths):
            row.cells[i].width = w
            set_cell_borders(row.cells[i])
        # ánh xạ mốc cột của hàng vào bộ cột chung -> merge nếu thiếu mốc
        idx = [min(range(len(col_xs)), key=lambda k: abs(col_xs[k] - x)) for x in xs]
        for a, b in zip(idx, idx[1:]):
            cell = row.cells[a]
            for k in range(a + 1, b):
                cell = cell.merge(row.cells[k])
            rect = fitz.Rect(col_xs[a], y0, col_xs[b], y1)
            paras = lines_to_paragraphs(ocr_region(page, rect, graphics))
            fill_container(cell, paras,
                           max_w_pt=col_xs[b] - col_xs[a] - 14)


def add_free_text(doc, page, rect, centered):
    """OCR vùng ngoài bảng (tiêu đề trang đầu...) thành các đoạn văn."""
    for it in ocr_region(page, rect):
        if it[0] == "img":
            p = doc.add_paragraph()
            if centered:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.add_run().add_picture(io.BytesIO(it[2]),
                                    width=Emu(int(min(it[3], 490) * 12700)))
            continue
        _kind, _y, words, rgb = it
        p = doc.add_paragraph()
        if centered:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(6)
        color = pick_color(rgb)
        r = p.add_run(" ".join(w for w, _ in words))
        r.font.name = BASE_FONT
        r.font.size = Pt(16)
        r.bold = True
        if color is not None:
            r.font.color.rgb = color


# ----------------------------------------------------------------------------
# 4. Pipeline từng file
# ----------------------------------------------------------------------------
def setup_document(page_rect):
    doc = Document()
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Emu(int(52 * 12700))
    section.right_margin = Emu(int((page_rect.width - 547) * 12700))
    section.top_margin = Emu(int(56 * 12700))
    section.bottom_margin = Emu(int(48 * 12700))
    style = doc.styles["Normal"]
    style.font.name = BASE_FONT
    style.font.size = Pt(BASE_SIZE)
    return doc


def convert_one(pdf_path: Path) -> Path:
    out_path = OUTPUT_DIR / f"{pdf_path.stem}_converted.docx"
    print(f"→ Converting: {pdf_path.name}")
    t0 = time.time()

    src = fitz.open(str(pdf_path))
    doc = setup_document(src[0].rect)
    wrote_anything = False

    for pno, page in enumerate(src):
        with objc.autorelease_pool():
            row_ys, vlines = extract_grid(page)
            tables = build_tables(row_ys, vlines)
            graphics = page_graphics(page)

            page_has_content = False
            cursor_y = CONTENT_TOP
            for rows in tables:
                top = rows[0][0]
                if top - cursor_y > 18:  # vùng tự do phía trên bảng (tiêu đề)
                    if wrote_anything and not page_has_content:
                        doc.add_page_break()
                        page_has_content = True
                    add_free_text(doc, page,
                                  fitz.Rect(45, cursor_y, 555, top - 2),
                                  centered=(pno == 0))
                    wrote_anything = True
                if wrote_anything and not page_has_content:
                    doc.add_page_break()
                add_table(doc, page, rows, graphics)
                sp = doc.add_paragraph()
                sp.paragraph_format.space_after = Pt(4)
                wrote_anything = True
                page_has_content = True
                cursor_y = rows[-1][1]

        print(f"    trang {pno + 1}/{len(src)} xong "
              f"({len(tables)} bảng)", flush=True)

    src.close()
    doc.save(str(out_path))
    print(f"  ✓ Done in {time.time() - t0:.1f}s → {out_path.relative_to(BASE_DIR)}")
    return out_path


def main() -> int:
    OUTPUT_DIR.mkdir(exist_ok=True)
    if len(sys.argv) > 1:
        pdf_files = [Path(p) for p in sys.argv[1:]]
    else:
        pdf_files = sorted(INPUT_DIR.glob("*.pdf"))
    if not pdf_files:
        print(f"Không tìm thấy file PDF nào trong {INPUT_DIR}")
        return 1

    failed = []
    for pdf in pdf_files:
        try:
            convert_one(pdf)
        except Exception as exc:  # noqa: BLE001 - báo lỗi từng file, không dừng batch
            failed.append(pdf.name)
            print(f"  ✗ FAILED: {pdf.name}: {exc}")

    print(f"\nHoàn tất: {len(pdf_files) - len(failed)}/{len(pdf_files)} file thành công.")
    if failed:
        print("Các file lỗi:", *failed, sep="\n  - ")
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
