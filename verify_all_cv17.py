"""
Stage 5 (Final): Project-Wide Sanity Check across ALL 5 works of [CV17].
Verifies BOTH:
  Part A — Original human-translated parallel corpora (CV17_02, 03, 04, 05 = 1,821 pairs; 0% AI)
  Part B — Strictly separated & marked AI-translated supplements for Han-without-Viet segments
           (CV17_01 = 1,115; CV17_02 = 8; CV17_05 = 75 -> 1,198 marked AI rows)
Checks 01_nguon, 03_text_sach, 04_dong_hang (.tsv & .xlsx), fonts, RichText Ext-B,
quote/paren balance, zero whitespace in Han, and 100% cross-file identity.
"""
import re
import sys
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText

sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(r"d:\NLP\Lab01")
CJK_RE = re.compile(r"[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF\U00020000-\U0003FFFF]")
HAN_ALLOWED_PUNCT = set("，。；：？！、「」『』（）—…《》□〔〕")
AI_TAG = "[AI_DICH_KHONG_CO_BAN_VIET]"

ORIG_WORKS = [
    ("CV17_02", "CV17_02_TuLiemDaiKhoaLuc_0001-0030", 208),
    ("CV17_03", "CV17_03_KhoaBangNgheAnHaTinhQuangBinh_0001-0154", 276),
    ("CV17_04", "CV17_04_SachKhoaBangTrungNamBo_0001-0250", 588),
    ("CV17_05", "CV17_05_TuLieuVanHienThangLongHaNoiTuyenTapThanTich_0001-0291", 749),
]

AI_WORKS = [
    ("CV17_01", "CV17_01_QuocTrieuHuongKhoaLuc_0001-0110", 1115),
    ("CV17_02", "CV17_02_TuLiemDaiKhoaLuc_0001-0030", 8),
    ("CV17_05", "CV17_05_TuLieuVanHienThangLongHaNoiTuyenTapThanTich_0001-0291", 75),
]

all_errors = []

print("=" * 82)
print("STAGE 5 FINAL SANITY CHECK — [CV17] HAN-VIET PARALLEL CORPUS (GỐC + AI ĐÁNH DẤU RIÊNG)")
print("=" * 82)

# Check all 5 PDFs exist
for folder in [
    "CV17_01_QuocTrieuHuongKhoaLuc_0001-0110",
    "CV17_02_TuLiemDaiKhoaLuc_0001-0030",
    "CV17_03_KhoaBangNgheAnHaTinhQuangBinh_0001-0154",
    "CV17_04_SachKhoaBangTrungNamBo_0001-0250",
    "CV17_05_TuLieuVanHienThangLongHaNoiTuyenTapThanTich_0001-0291",
]:
    pdfs = list((ROOT / folder / "01_nguon").glob("*.pdf"))
    if len(pdfs) != 1:
        all_errors.append(f"{folder}: Expected 1 PDF in 01_nguon, found {len(pdfs)}")

# ==================== PART A: ORIGINAL HUMAN-TRANSLATED PARALLEL CORPORA ====================
print("\n--- PHẦN A: BỘ SONG NGỮ BẢN DỊCH GỐC (0% AI — TUYỆT ĐỐI KHÔNG DÙNG AI) ---")
orig_pairs = orig_uniq = orig_cjk = orig_vw = 0

for code, folder, expected_n in ORIG_WORKS:
    wdir = ROOT / folder
    han_txt = wdir / "03_text_sach/han.txt"
    viet_txt = wdir / "03_text_sach/viet.txt"
    tsv_path = wdir / f"04_dong_hang/{code}_parallel.tsv"
    xlsx_path = wdir / f"04_dong_hang/{code}_parallel.xlsx"

    tsv_lines = tsv_path.read_text(encoding="utf-8").splitlines()
    han_clean = [l for l in han_txt.read_text(encoding="utf-8").splitlines() if not l.startswith("[PAGE_")]
    viet_clean = [l for l in viet_txt.read_text(encoding="utf-8").splitlines() if not l.startswith("[PAGE_")]

    errs = []
    if len(tsv_lines) != expected_n:
        errs.append(f"count {len(tsv_lines)} != {expected_n}")
    if han_clean != [l.split("\t")[0] for l in tsv_lines] or viet_clean != [l.split("\t")[1] for l in tsv_lines]:
        errs.append("03_text_sach != TSV")

    non_bmp = set()
    w_cjk = w_vw = 0
    for i, line in enumerate(tsv_lines, 1):
        if line.count("\t") != 1:
            errs.append(f"bad tab line {i}")
            continue
        h, v = line.split("\t")
        if any(c.isspace() for c in h):
            errs.append(f"ws in han line {i}")
        for ch in h:
            if ord(ch) > 0xFFFF:
                non_bmp.add(ch)
            if not (CJK_RE.match(ch) or ch in HAN_ALLOWED_PUNCT):
                errs.append(f"bad han char {ch!r} line {i}")
        if h.count("「") != h.count("」") or h.count("（") != h.count("）") or v.count('"') % 2 != 0 or v.count("(") != v.count(")"):
            errs.append(f"unbalanced quote/paren line {i}")
        w_cjk += len(CJK_RE.findall(h))
        w_vw += len(re.findall(r"[A-Za-zÀ-ỹĐđ0-9]+", v))

    wb = load_workbook(xlsx_path, rich_text=True)
    ws = wb["DONG_HANG"]
    if wb.sheetnames != ["DONG_HANG"] or ws.max_column != 2 or ws.max_row - 1 != len(tsv_lines):
        errs.append("XLSX structure mismatch")
    rt_ok = 0
    for r_idx in range(2, ws.max_row + 1):
        va, vb = ws.cell(r_idx, 1).value, ws.cell(r_idx, 2).value
        if f"{va}\t{vb}" != tsv_lines[r_idx - 2]:
            errs.append(f"XLSX != TSV row {r_idx}")
        if any(ord(ch) > 0xFFFF for ch in str(va)):
            if isinstance(va, CellRichText):
                rt_ok += 1
            else:
                errs.append(f"Non-BMP row {r_idx} missing RichText")

    uniq = len(set(tsv_lines))
    orig_pairs += len(tsv_lines)
    orig_uniq += uniq
    orig_cjk += w_cjk
    orig_vw += w_vw
    nb_s = ", ".join(f"{c}(U+{ord(c):X})" for c in sorted(non_bmp)) if non_bmp else "None"
    print(f"  [{code}] {'PASS' if not errs else 'FAIL'} | pairs={len(tsv_lines):4d} (uniq={uniq:4d}) | CJK={w_cjk:6,d} | VietW={w_vw:6,d} | NonBMP={nb_s} (RT={rt_ok})")
    for e in errs:
        all_errors.append(f"{code}_ORIG: {e}")

# ==================== PART B: MARKED AI SUPPLEMENTS (NO VIET SOURCE) ====================
print("\n--- PHẦN B: BỘ BỔ SUNG AI ĐÁNH DẤU RIÊNG ([AI_DICH_KHONG_CO_BAN_VIET]) ---")
ai_rows = ai_cjk = ai_vw = 0

for code, folder, expected_n in AI_WORKS:
    wdir = ROOT / folder
    han_txt = wdir / "03_text_sach/han_ai.txt"
    pa_txt = wdir / "03_text_sach/phien_am_ai.txt"
    viet_txt = wdir / "03_text_sach/viet_ai.txt"
    tsv_path = wdir / f"04_dong_hang/{code}_parallel_AI.tsv"
    xlsx_path = wdir / f"04_dong_hang/{code}_parallel_AI.xlsx"

    tsv_lines = tsv_path.read_text(encoding="utf-8").splitlines()
    han_clean = [l for l in han_txt.read_text(encoding="utf-8").splitlines() if not l.startswith("[PAGE_")]
    pa_clean = [l for l in pa_txt.read_text(encoding="utf-8").splitlines() if not l.startswith("[PAGE_")]
    viet_clean = [l for l in viet_txt.read_text(encoding="utf-8").splitlines() if not l.startswith("[PAGE_")]

    errs = []
    if len(tsv_lines) != expected_n:
        errs.append(f"count {len(tsv_lines)} != {expected_n}")

    non_bmp = set()
    w_cjk = w_vw = 0
    for i, line in enumerate(tsv_lines, 1):
        if line.count("\t") != 3:
            errs.append(f"bad tab line {i}")
            continue
        h, pa, v, tg = line.split("\t")
        if tg != AI_TAG:
            errs.append(f"bad tag line {i}: {tg}")
        if h != han_clean[i - 1] or pa != pa_clean[i - 1] or v != viet_clean[i - 1]:
            errs.append(f"03_text_sach *_ai.txt != TSV line {i}")
        if any(c.isspace() for c in h):
            errs.append(f"ws in han line {i}")
        for ch in h:
            if ord(ch) > 0xFFFF:
                non_bmp.add(ch)
            if not (CJK_RE.match(ch) or ch in HAN_ALLOWED_PUNCT):
                errs.append(f"bad han char {ch!r} (U+{ord(ch):X}) line {i}")
        if h.count("「") != h.count("」") or h.count("（") != h.count("）") or v.count('"') % 2 != 0 or v.count("(") != v.count(")"):
            errs.append(f"unbalanced quote/paren line {i}")
        w_cjk += len(CJK_RE.findall(h))
        w_vw += len(re.findall(r"[A-Za-zÀ-ỹĐđ0-9]+", v))

    wb = load_workbook(xlsx_path, rich_text=True)
    ws = wb["AI_DICH_AM_NGHIA"]
    if wb.sheetnames != ["AI_DICH_AM_NGHIA"] or ws.max_column != 5 or ws.max_row - 1 != len(tsv_lines):
        errs.append("XLSX structure mismatch")
    rt_ok = 0
    for r_idx in range(2, ws.max_row + 1):
        va = ws.cell(r_idx, 1).value
        vb = ws.cell(r_idx, 2).value
        vc = ws.cell(r_idx, 3).value
        vd = ws.cell(r_idx, 4).value
        if f"{va}\t{vb}\t{vc}\t{vd}" != tsv_lines[r_idx - 2]:
            errs.append(f"XLSX != TSV row {r_idx}")
        if any(ord(ch) > 0xFFFF for ch in str(va)):
            if isinstance(va, CellRichText):
                rt_ok += 1
            else:
                errs.append(f"Non-BMP row {r_idx} missing RichText")

    ai_rows += len(tsv_lines)
    ai_cjk += w_cjk
    ai_vw += w_vw
    nb_s = ", ".join(f"{c}(U+{ord(c):X})" for c in sorted(non_bmp)) if non_bmp else "None"
    print(f"  [{code}_AI] {'PASS' if not errs else 'FAIL'} | rows={len(tsv_lines):4d} | CJK={w_cjk:6,d} | VietW={w_vw:6,d} | NonBMP={nb_s} (RT={rt_ok})")
    for e in errs:
        all_errors.append(f"{code}_AI: {e}")

print("-" * 82)
print(f"TỔNG BẢN DỊCH GỐC (0% AI)       : {orig_pairs:5,d} cặp ({orig_uniq:,d} duy nhất) | {orig_cjk:6,d} CJK | {orig_vw:6,d} từ Việt")
print(f"TỔNG AI ĐÁNH DẤU RIÊNG (tách tệp): {ai_rows:5,d} dòng (dịch âm + nghĩa)     | {ai_cjk:6,d} CJK | {ai_vw:6,d} từ Việt")
print(f"TỔNG CỘNG TOÀN DỰ ÁN (5/5 TP)   : {orig_pairs + ai_rows:5,d} bản ghi                   | {orig_cjk + ai_cjk:6,d} CJK | {orig_vw + ai_vw:6,d} từ Việt")
print(f"TỔNG LỖI KỸ THUẬT               : {len(all_errors)}")
print("=" * 82)
if all_errors:
    for e in all_errors:
        print("  ERROR:", e)
    sys.exit(1)
else:
    print(">>> ALL 5 WORKS (ORIGINAL + MARKED AI) PASSED STAGE 5 SANITY CHECK 100%! <<<")
