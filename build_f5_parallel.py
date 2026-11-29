import collections
import csv
import re
import sys
import unicodedata
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font, Alignment

sys.stdout.reconfigure(encoding="utf-8")

CJK_RE = re.compile(r"[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF\U00020000-\U0002A6DF]")
HAN_ALLOWED_PUNCT = set("，。；：？！、「」『』（）—…")

BASE_DIR = Path("CV17_05_TuLieuVanHienThangLongHaNoiTuyenTapThanTich_0001-0291")
OCR_DIR = BASE_DIR / "02_ocr_tho"
CLEAN_HAN = BASE_DIR / "03_text_sach/han.txt"
CLEAN_VIET = BASE_DIR / "03_text_sach/viet.txt"
OUT_TSV = BASE_DIR / "04_dong_hang/CV17_05_parallel.tsv"
OUT_XLSX = BASE_DIR / "04_dong_hang/CV17_05_parallel.xlsx"
AUDIT_CSV = OCR_DIR / "CV17_05_extraction_audit.csv"

ARTICLES = [
    ("Bài 02 - Thôn Bài Lâm",    OCR_DIR / "bai02_bai_lam/bai02_aligned.csv"),
    ("Bài 07 - Xã Đa Phúc",      OCR_DIR / "bai07_da_phuc/bai07_aligned.csv"),
    ("Bài 14 - Xã Giã Cát",      OCR_DIR / "bai14_gia_cat/bai14_aligned.csv"),
    ("Bài 15 - Thôn Giang Triều",OCR_DIR / "bai15_giang_trieu/bai15_aligned.csv"),
    ("Bài 16 - Trại Giảng Võ",   OCR_DIR / "bai16_giang_vo/bai16_aligned.csv"),
    ("Bài 18 - Thôn Hậu Ái",     OCR_DIR / "bai18_hau_ai/bai18_pilot_aligned.csv"),
]


def first_page_num(page_str: str) -> int:
    m = re.search(r"\d+", page_str)
    if not m:
        raise ValueError(f"Không tìm thấy số trang trong {page_str!r}")
    return int(m.group())


def build_file05():
    records = []
    per_article_counts = []

    for art_name, csv_path in ARTICLES:
        if not csv_path.exists():
            raise FileNotFoundError(f"Thiếu tệp đầu vào: {csv_path}")
        with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        per_article_counts.append((art_name, len(rows)))

        for r in rows:
            h_clean = unicodedata.normalize("NFC", r["han"].strip())
            v_clean = unicodedata.normalize("NFC", re.sub(r"\s+", " ", r["viet"].strip()))
            hp_num = first_page_num(r["han_page"])
            vp_num = first_page_num(r["viet_page"])
            hl = len(CJK_RE.findall(h_clean))
            vl = len(re.findall(r"[A-Za-zÀ-ỹĐđ0-9]+", v_clean))
            non_bmp = "".join(sorted({ch for ch in h_clean if ord(ch) > 0xFFFF}))

            records.append({
                "pair_id": len(records) + 1,
                "article": art_name,
                "han_page": r["han_page"].strip(),
                "viet_page": r["viet_page"].strip(),
                "han_page_num": hp_num,
                "viet_page_num": vp_num,
                "han_clean": h_clean,
                "viet_clean": v_clean,
                "han_cjk_len": hl,
                "viet_words": vl,
                "ratio": round(vl / hl, 2) if hl else 0.0,
                "non_bmp": non_bmp,
            })

    # 1. Xuất 03_text_sach/han.txt và viet.txt kèm thẻ [PAGE_XXXX]
    CLEAN_HAN.parent.mkdir(parents=True, exist_ok=True)
    han_lines_with_page = []
    viet_lines_with_page = []
    last_hp = None
    last_vp = None
    for rec in records:
        if rec["han_page_num"] != last_hp:
            han_lines_with_page.append(f"[PAGE_{rec['han_page_num']:04d}]")
            last_hp = rec["han_page_num"]
        han_lines_with_page.append(rec["han_clean"])

        if rec["viet_page_num"] != last_vp:
            viet_lines_with_page.append(f"[PAGE_{rec['viet_page_num']:04d}]")
            last_vp = rec["viet_page_num"]
        viet_lines_with_page.append(rec["viet_clean"])

    CLEAN_HAN.write_text("\n".join(han_lines_with_page) + "\n", encoding="utf-8")
    CLEAN_VIET.write_text("\n".join(viet_lines_with_page) + "\n", encoding="utf-8")

    # 2. Xuất 04_dong_hang/CV17_05_parallel.tsv
    OUT_TSV.parent.mkdir(parents=True, exist_ok=True)
    tsv_lines = [f"{r['han_clean']}\t{r['viet_clean']}" for r in records]
    OUT_TSV.write_text("\n".join(tsv_lines) + "\n", encoding="utf-8")

    # 3. Xuất 04_dong_hang/CV17_05_parallel.xlsx (1 sheet DONG_HANG, 2 cột Hán/Việt, SimSun-ExtB cho Non-BMP)
    wb = Workbook()
    ws = wb.active
    ws.title = "DONG_HANG"
    ws.append(["Hán", "Việt"])

    header_font = Font(name="Calibri", size=12, bold=True)
    han_font = Font(name="SimSun", size=12)
    viet_font = Font(name="Times New Roman", size=12)

    ws["A1"].font = header_font
    ws["B1"].font = header_font
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")

    inline_simsun = InlineFont(rFont="SimSun", sz=12)
    inline_extb = InlineFont(rFont="SimSun-ExtB", sz=12)
    cell_align = Alignment(horizontal="left", vertical="top", wrap_text=True)

    for r in records:
        han_val = r["han_clean"]
        if any(ord(ch) > 0xFFFF for ch in han_val):
            blocks = []
            for ch in han_val:
                fnt = inline_extb if ord(ch) > 0xFFFF else inline_simsun
                blocks.append(TextBlock(fnt, ch))
            cell_han = CellRichText(blocks)
        else:
            cell_han = han_val

        ws.append([cell_han, r["viet_clean"]])
        row_idx = ws.max_row
        c1 = ws.cell(row=row_idx, column=1)
        c2 = ws.cell(row=row_idx, column=2)
        if not isinstance(cell_han, CellRichText):
            c1.font = han_font
        c2.font = viet_font
        c1.alignment = cell_align
        c2.alignment = cell_align

    ws.column_dimensions["A"].width = 58
    ws.column_dimensions["B"].width = 80
    ws.freeze_panes = "A2"
    wb.save(OUT_XLSX)

    # 4. Xuất 02_ocr_tho/CV17_05_extraction_audit.csv
    audit_fields = [
        "pair_id", "article", "han_page", "viet_page",
        "han_clean", "viet_clean", "han_cjk_len", "viet_words", "ratio", "non_bmp",
    ]
    with open(AUDIT_CSV, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=audit_fields, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(records)

    print(f"[BUILD OK] CV17_05 tổng hợp 6/6 bài song ngữ: {len(records)} cặp")
    for name, cnt in per_article_counts:
        print(f"    - {name:28s}: {cnt:3d} cặp")
    print(f"  03_text_sach : {CLEAN_HAN} ({len(han_lines_with_page)} dòng gồm thẻ trang)")
    print(f"                 {CLEAN_VIET} ({len(viet_lines_with_page)} dòng gồm thẻ trang)")
    print(f"  04_dong_hang : {OUT_TSV}")
    print(f"                 {OUT_XLSX}")
    print(f"  Audit log    : {AUDIT_CSV}")

    run_sanity_checks(records)


def run_sanity_checks(records: list[dict]):
    print("\n" + "=" * 85)
    print("KIỂM THỬ CHẤT LƯỢNG TỰ ĐỘNG (SANITY CHECK - CV17_05)")
    print("=" * 85)
    errors = []

    h_txt = CLEAN_HAN.read_text(encoding="utf-8").splitlines()
    v_txt = CLEAN_VIET.read_text(encoding="utf-8").splitlines()
    h_data = [x for x in h_txt if not x.startswith("[PAGE_")]
    v_data = [x for x in v_txt if not x.startswith("[PAGE_")]
    if len(h_data) != len(records) or len(v_data) != len(records):
        errors.append(f"Số dòng dữ liệu 03_text_sach (H={len(h_data)}, V={len(v_data)}) != records ({len(records)})")

    tsv_raw = OUT_TSV.read_text(encoding="utf-8").splitlines()
    if len(tsv_raw) != len(records):
        errors.append(f"Số dòng TSV ({len(tsv_raw)}) != records ({len(records)})")

    tsv_pairs = []
    non_bmp_chars = set()
    ext_a_chars = set()
    for idx, line in enumerate(tsv_raw, 1):
        if not line.strip():
            errors.append(f"TSV dòng {idx}: dòng trống")
            continue
        if line.count("\t") != 1:
            errors.append(f"TSV dòng {idx}: số TAB != 1")
            continue
        if "\r" in line or "\n" in line:
            errors.append(f"TSV dòng {idx}: chứa xuống dòng nội bộ")
        h, v = line.split("\t")
        if not h or not v:
            errors.append(f"TSV dòng {idx}: vế rỗng")
        if h != h.strip() or v != v.strip() or "  " in v:
            errors.append(f"TSV dòng {idx}: khoảng trắng thừa")
        if " " in h:
            errors.append(f"TSV dòng {idx}: vế Hán có khoảng trắng")
        if "[PAGE_" in h or "[PAGE_" in v or "[IMG]" in h or "[META]" in h:
            errors.append(f"TSV dòng {idx}: sót thẻ kỹ thuật")

        # Quote & paren balance
        if h.count("「") != h.count("」") or h.count("（") != h.count("）"):
            errors.append(f"TSV dòng {idx}: ngoặc Hán lẻ ({h!r})")
        if v.count("“") != v.count("”") or v.count('"') % 2 != 0 or v.count("(") != v.count(")"):
            errors.append(f"TSV dòng {idx}: ngoặc Việt lẻ ({v!r})")

        for ch in h:
            if ord(ch) > 0xFFFF:
                non_bmp_chars.add(f"{ch} (U+{ord(ch):05X})")
            elif 0x3400 <= ord(ch) <= 0x4DBF:
                ext_a_chars.add(f"{ch} (U+{ord(ch):04X})")
            if not CJK_RE.match(ch) and ch not in HAN_ALLOWED_PUNCT:
                errors.append(f"TSV dòng {idx}: ký tự lạ vế Hán {ch!r} (U+{ord(ch):04X})")

        weird_vn = [c for c in v if (0x0400 <= ord(c) <= 0x04FF) or (0x0300 <= ord(c) <= 0x036F)]
        if weird_vn:
            errors.append(f"TSV dòng {idx}: ký tự lỗi vế Việt {weird_vn}")

        tsv_pairs.append((h, v))

    if list(zip(h_data, v_data)) != tsv_pairs:
        errors.append("03_text_sach (han.txt/viet.txt) không khớp 100% với TSV")

    wb = load_workbook(OUT_XLSX, read_only=True)
    if wb.sheetnames != ["DONG_HANG"]:
        errors.append(f"XLSX sheet names = {wb.sheetnames} != ['DONG_HANG']")
    ws = wb["DONG_HANG"]
    xlsx_rows = list(ws.iter_rows(values_only=True))
    if not xlsx_rows or list(xlsx_rows[0]) != ["Hán", "Việt"]:
        errors.append("XLSX header không khớp ['Hán', 'Việt']")
    if ws.max_column != 2:
        errors.append(f"XLSX số cột = {ws.max_column} != 2")
    xlsx_pairs = [(r[0], r[1]) for r in xlsx_rows[1:]]
    if xlsx_pairs != tsv_pairs:
        errors.append("XLSX không khớp 100% với TSV")
    wb.close()

    total_h_cjk = sum(r["han_cjk_len"] for r in records)
    total_v_words = sum(r["viet_words"] for r in records)
    avg_ratio = sum(r["ratio"] for r in records) / len(records)
    cnt = collections.Counter(tsv_raw)

    print(f"- Tổng cặp hợp lệ (TSV = XLSX = 03_text_sach) : {len(tsv_pairs)} cặp ({len(cnt)} cặp duy nhất)")
    print(f"- Tổng chữ Hán / từ tiếng Việt                : {total_h_cjk:,} chữ Hán / {total_v_words:,} từ Việt (tỷ lệ TB {avg_ratio:.2f})")
    print(f"- Ký tự Non-BMP (đã gán SimSun-ExtB RichText) : {sorted(non_bmp_chars)}")
    print(f"- Ký tự CJK Ext-A                             : {sorted(ext_a_chars)}")
    print(f"- Khớp 100% từng dòng giữa TSV và XLSX        : {'ĐẠT' if xlsx_pairs == tsv_pairs else 'KHÔNG ĐẠT'}")
    print(f"- Số lỗi định dạng / ngoặc lẻ / ký tự lạ      : {len(errors)}")
    if errors:
        for e in errors[:20]:
            print(f"    [LỖI] {e}")
    else:
        print(">>> KẾT LUẬN SANITY CHECK CV17_05: ĐẠT 100% TẤT CẢ TIÊU CHÍ! <<<")

    print("\n--- MẪU ĐẦU - GIỮA - CUỐI (12 CẶP TRÊN CẢ 6 BÀI) ---")
    sample_idx = [0, 77, 78, 133, 134, 268, 269, 514, 515, 710, 711, len(records) - 1]
    for i in sample_idx:
        r = records[i]
        print(f"  #{r['pair_id']:03d} [{r['article'][:6]} | {r['han_page']}↔{r['viet_page']}] {r['han_clean'][:28]}...  ||  {r['viet_clean'][:48]}...")


if __name__ == "__main__":
    build_file05()
