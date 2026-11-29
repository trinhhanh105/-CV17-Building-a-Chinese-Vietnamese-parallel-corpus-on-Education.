import csv
import re
import sys
import unicodedata
from pathlib import Path
import pymupdf
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment

sys.stdout.reconfigure(encoding="utf-8")

CJK_RE = re.compile(r"[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF\U00020000-\U0002A6DF]")
WATERMARK_TEXTS = {"Archives.gov.vn"}

BASE_DIR = Path("CV17_03_KhoaBangNgheAnHaTinhQuangBinh_0001-0154")
PDF_PATH = BASE_DIR / "01_nguon/03_khoa-bang-nghe-an-ha-tinh-quang-binh-164310-020717-29_trang_0001-0154.pdf"
ANOM_CSV = BASE_DIR / "02_ocr_tho/CV17_03_anomalies_review.csv"
AUDIT_CSV = BASE_DIR / "02_ocr_tho/CV17_03_extraction_audit.csv"
CLEAN_HAN = BASE_DIR / "03_text_sach/han.txt"
CLEAN_VIET = BASE_DIR / "03_text_sach/viet.txt"
OUT_TSV = BASE_DIR / "04_dong_hang/CV17_03_parallel.tsv"
OUT_XLSX = BASE_DIR / "04_dong_hang/CV17_03_parallel.xlsx"

START_PAGE = 47

# Các chỉnh sửa đã chốt với người dùng trong CSV review (id -> (recovered_char, han_final, status))
USER_CONFIRMED_OVERRIDES = {
    14: ("榘", "阮榘", "CONFIRMED (sửa chính xác 矢+巨+木 = 榘 U+6998 theo ảnh PDF & Đăng khoa lục 1910)"),
    33: ("麻", "胡士麻", "CONFIRMED (giữ tự dạng khắc gỗ 麻)"),
    34: ("常", "黎士常", "CONFIRMED (chuẩn hóa từ 𲑋 Ext-J sang 常)"),
    37: ("傡", "阮世傡", "CONFIRMED (giữ 傡 U+50A1)"),
}

# Các sửa lỗi đặc thù đã xác minh trực tiếp trên ảnh PDF gốc File 03
MANUAL_VIET_FIXES = {
    (55, "Nguyễn Sĩ \u032cn"): "Nguyễn Sĩ Ấn",
    (55, "Nguyễn Sĩ ̬n"): "Nguyễn Sĩ Ấn",
    (89, "VũNgọc Giá"): "Vũ Ngọc Giá",
}
MANUAL_HAN_FIXES = {
    (136, "Lê Nguyên Huệ"): "黎元惠",  # Chữ 惠 dạng vector outline trên P136, đã đối chiếu ảnh PDF
}


def is_corrupt_nom_char(ch: str) -> bool:
    if ch.isspace() or ch in "()（）,.;:[]-–—":
        return False
    return not bool(CJK_RE.match(ch))


def update_and_load_anomaly_map() -> dict[tuple[int, str], tuple[str, str]]:
    """Cập nhật xác nhận người dùng vào CSV review và nạp bảng ánh xạ (page, viet_raw_norm) -> (han_final, note)."""
    with open(ANOM_CSV, "r", encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
        fieldnames = list(rows[0].keys())

    anom_map = {}
    for row in rows:
        rid = int(row["id"])
        if rid in USER_CONFIRMED_OVERRIDES:
            rc, hf, st = USER_CONFIRMED_OVERRIDES[rid]
            row["recovered_char"] = rc
            row["han_final"] = hf
            row["status"] = st
        elif row["status"] == "VERIFIED":
            row["status"] = "CONFIRMED"

        key = (int(row["page"]), " ".join(row["viet_raw"].split()))
        anom_map[key] = (row["han_final"].strip(), f"ANOM#{rid:02d}:{row['type']}:{row['status']}")

    with open(ANOM_CSV, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames)
        w.writeheader()
        w.writerows(rows)

    return anom_map


def extract_visual_rows(page: pymupdf.Page):
    d = page.get_text("dict")
    items = []
    for b in d["blocks"]:
        if b["type"] != 0:
            continue
        for l in b["lines"]:
            for s in l["spans"]:
                t = s["text"]
                if not t.strip() or t.strip() in WATERMARK_TEXTS or s["font"] == "Helvetica":
                    continue
                x0, y0, x1, y1 = s["bbox"]
                items.append({
                    "kind": "txt",
                    "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                    "ymid": (y0 + y1) / 2.0,
                    "text": t,
                    "font": s["font"],
                })

    for info in page.get_image_info(xrefs=True):
        x0, y0, x1, y1 = info["bbox"]
        if (x1 - x0) < 60 and (y1 - y0) < 60:
            items.append({
                "kind": "img",
                "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                "ymid": (y0 + y1) / 2.0,
            })

    items.sort(key=lambda it: (it["ymid"], it["x0"]))
    rows = []
    for it in items:
        placed = False
        for r in rows:
            if abs(r["ymid"] - it["ymid"]) <= 6.5:
                r["items"].append(it)
                placed = True
                break
        if not placed:
            rows.append({"ymid": it["ymid"], "items": [it]})

    for r in rows:
        r["items"].sort(key=lambda it: it["x0"])
    return rows


def clean_viet_name(viet_raw: str, pno: int) -> tuple[str, str]:
    """Làm sạch tên tiếng Việt: bỏ STT đầu dòng, cụm tên đổi/tên cũ, dấu ngoặc chú thích."""
    s = " ".join(viet_raw.split()).strip()
    entry_type = "MAIN"

    # Kiểm tra dòng tên đổi / tên cũ / tên khác
    alt_match = re.search(
        r"(?:Sau đổi thành|Tên cũ là|Được vua phê bút son đổi tên là|Còn có tên khác là)\s+([^\)\(]+)",
        s,
        flags=re.IGNORECASE,
    )
    if alt_match:
        s = alt_match.group(1)
        entry_type = "ALT_NAME"

    # Bỏ STT đầu dòng (ví dụ "1. ", "14.", "1.Vương")
    s = re.sub(r"^\d+\.\s*", "", s)
    # Bỏ chú thích dạng (1), (2)
    s = re.sub(r"\(\d+\)", "", s)
    # Bỏ ngoặc, dấu câu thừa ở 2 đầu
    s = s.strip(" ()[].,;:\t")
    # Chuẩn hóa khoảng trắng và Unicode NFC
    s = unicodedata.normalize("NFC", " ".join(s.split()))

    # Áp dụng sửa lỗi thủ công đã xác minh (P055, P089)
    if (pno, s) in MANUAL_VIET_FIXES:
        s = MANUAL_VIET_FIXES[(pno, s)]
    return s, entry_type


def clean_han_text(han_str: str) -> str:
    """Chuẩn hóa vế Hán: giữ nguyên các chữ Hán hợp lệ và viết liền không khoảng trắng."""
    chars = CJK_RE.findall(han_str)
    return "".join(chars)


def build_file03():
    anom_map = update_and_load_anomaly_map()
    doc = pymupdf.open(PDF_PATH)

    records = []
    used_anom_keys = set()

    for idx in range(START_PAGE - 1, len(doc)):
        pno = idx + 1
        page = doc[idx]
        rows = extract_visual_rows(page)

        for row in rows:
            han_tokens = []
            viet_tokens = []
            has_img = False
            has_corrupt_nom = False
            has_han = False

            for it in row["items"]:
                if it["kind"] == "img":
                    has_img = True
                    has_han = True
                    han_tokens.append("[IMG]")
                else:
                    t = it["text"]
                    f = it["font"]
                    is_nom = ("ChuNom" in f or "NomNa" in f)
                    if is_nom or CJK_RE.search(t):
                        has_han = True
                        for ch in t:
                            if is_nom and is_corrupt_nom_char(ch):
                                has_corrupt_nom = True
                        han_tokens.append(t)
                    else:
                        viet_tokens.append(t)

            if not has_han:
                continue

            viet_raw = " ".join("".join(viet_tokens).split()).strip()
            han_raw = " ".join("".join(han_tokens).split()).strip()
            viet_clean, entry_type = clean_viet_name(viet_raw, pno)

            note = "OK"
            key = (pno, viet_raw)
            if has_img or has_corrupt_nom:
                if key not in anom_map:
                    raise RuntimeError(f"Thiếu ánh xạ phục hồi cho dị thường tại P{pno:03d}: {viet_raw!r} | {han_raw!r}")
                han_clean, note = anom_map[key]
                han_clean = clean_han_text(han_clean)
                used_anom_keys.add(key)
            else:
                han_clean = clean_han_text(han_raw)

            if (pno, viet_clean) in MANUAL_HAN_FIXES:
                han_clean = MANUAL_HAN_FIXES[(pno, viet_clean)]
                note = "MANUAL_VECTOR_FIX (PDF verified)"

            records.append({
                "pair_id": len(records) + 1,
                "page": pno,
                "entry_type": entry_type,
                "viet_raw": viet_raw,
                "han_raw": han_raw,
                "han_clean": han_clean,
                "viet_clean": viet_clean,
                "han_len": len(han_clean),
                "viet_syllables": len(viet_clean.split()),
                "len_match": len(han_clean) == len(viet_clean.split()),
                "source_note": note,
            })

    unused_anoms = set(anom_map.keys()) - used_anom_keys
    if unused_anoms:
        raise RuntimeError(f"Có {len(unused_anoms)} mục trong anomalies CSV chưa được áp dụng: {unused_anoms}")

    # 1. Xuất 03_text_sach/han.txt và viet.txt kèm thẻ [PAGE_XXXX]
    CLEAN_HAN.parent.mkdir(parents=True, exist_ok=True)
    han_lines_with_page = []
    viet_lines_with_page = []
    last_page = None
    for rec in records:
        if rec["page"] != last_page:
            tag = f"[PAGE_{rec['page']:04d}]"
            han_lines_with_page.append(tag)
            viet_lines_with_page.append(tag)
            last_page = rec["page"]
        han_lines_with_page.append(rec["han_clean"])
        viet_lines_with_page.append(rec["viet_clean"])

    CLEAN_HAN.write_text("\n".join(han_lines_with_page) + "\n", encoding="utf-8")
    CLEAN_VIET.write_text("\n".join(viet_lines_with_page) + "\n", encoding="utf-8")

    # 2. Xuất 04_dong_hang/CV17_03_parallel.tsv
    OUT_TSV.parent.mkdir(parents=True, exist_ok=True)
    tsv_lines = [f"{r['han_clean']}\t{r['viet_clean']}" for r in records]
    OUT_TSV.write_text("\n".join(tsv_lines) + "\n", encoding="utf-8")

    # 3. Xuất 04_dong_hang/CV17_03_parallel.xlsx (sheet DONG_HANG, cột A: Hán, cột B: Việt)
    wb = Workbook()
    ws = wb.active
    ws.title = "DONG_HANG"
    ws.append(["Hán", "Việt"])

    header_font = Font(name="Calibri", size=12, bold=True)
    han_font = Font(name="SimSun", size=12)
    viet_font = Font(name="Times New Roman", size=12)

    ws["A1"].font = header_font
    ws["B1"].font = header_font
    ws["A1"].alignment = Alignment(horizontal="center")
    ws["B1"].alignment = Alignment(horizontal="center")

    for r in records:
        ws.append([r["han_clean"], r["viet_clean"]])
        row_idx = ws.max_row
        ws.cell(row=row_idx, column=1).font = han_font
        ws.cell(row=row_idx, column=2).font = viet_font

    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 28
    wb.save(OUT_XLSX)

    # 4. Xuất 02_ocr_tho/CV17_03_extraction_audit.csv
    with open(AUDIT_CSV, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=list(records[0].keys()))
        writer.writeheader()
        writer.writerows(records)

    print(f"[BUILD OK] Tổng số cặp xuất ra: {len(records)} (MAIN={sum(1 for r in records if r['entry_type']=='MAIN')}, ALT_NAME={sum(1 for r in records if r['entry_type']=='ALT_NAME')})")
    print(f"  03_text_sach : {CLEAN_HAN} ({len(han_lines_with_page)} dòng gồm thẻ trang)")
    print(f"                 {CLEAN_VIET} ({len(viet_lines_with_page)} dòng gồm thẻ trang)")
    print(f"  04_dong_hang : {OUT_TSV}")
    print(f"                 {OUT_XLSX}")
    print(f"  Audit log    : {AUDIT_CSV}")

    # 5. SANITY CHECK TỰ ĐỘNG
    run_sanity_checks(records)


def run_sanity_checks(records: list[dict]):
    print("\n" + "=" * 85)
    print("KIỂM THỬ CHẤT LƯỢNG TỰ ĐỘNG (SANITY CHECK - CV17_03)")
    print("=" * 85)
    errors = []

    # Check 03_text_sach
    h_txt = CLEAN_HAN.read_text(encoding="utf-8").splitlines()
    v_txt = CLEAN_VIET.read_text(encoding="utf-8").splitlines()
    if len(h_txt) != len(v_txt):
        errors.append(f"Số dòng han.txt ({len(h_txt)}) != viet.txt ({len(v_txt)})")
    h_data = [x for x in h_txt if not x.startswith("[PAGE_")]
    v_data = [x for x in v_txt if not x.startswith("[PAGE_")]
    if len(h_data) != len(records) or len(v_data) != len(records):
        errors.append(f"Số dòng dữ liệu trong 03_text_sach không khớp records ({len(h_data)}, {len(v_data)}, {len(records)})")

    # Check TSV
    tsv_raw = OUT_TSV.read_text(encoding="utf-8").splitlines()
    if len(tsv_raw) != len(records):
        errors.append(f"Số dòng TSV ({len(tsv_raw)}) != records ({len(records)})")

    tsv_pairs = []
    for idx, line in enumerate(tsv_raw, 1):
        if not line.strip():
            errors.append(f"TSV dòng {idx}: dòng trống")
            continue
        if line.count("\t") != 1:
            errors.append(f"TSV dòng {idx}: số TAB = {line.count(chr(9))} != 1 -> {line!r}")
            continue
        if "\r" in line or "\n" in line:
            errors.append(f"TSV dòng {idx}: chứa ký tự xuống dòng nội bộ")
        h, v = line.split("\t")
        if not h or not v:
            errors.append(f"TSV dòng {idx}: vế rỗng ({h!r}, {v!r})")
        if " " in h:
            errors.append(f"TSV dòng {idx}: vế Hán còn khoảng trắng ({h!r})")
        if "[PAGE_" in h or "[PAGE_" in v or "[IMG]" in h or "[ERR:" in h:
            errors.append(f"TSV dòng {idx}: sót thẻ kỹ thuật ({line!r})")
        # Kiểm tra ký tự không phải CJK ở vế Hán
        non_cjk = [c for c in h if not CJK_RE.match(c)]
        if non_cjk:
            errors.append(f"TSV dòng {idx}: vế Hán chứa ký tự lạ {non_cjk} trong {h!r}")
        # Kiểm tra ký tự lỗi Cyrillic / combining ở vế Việt
        weird_vn = [c for c in v if (0x0400 <= ord(c) <= 0x04FF) or (0x0300 <= ord(c) <= 0x036F)]
        if weird_vn:
            errors.append(f"TSV dòng {idx}: vế Việt chứa ký tự lỗi {weird_vn} trong {v!r}")
        tsv_pairs.append((h, v))

    # Check XLSX
    wb = load_workbook(OUT_XLSX, read_only=True)
    if wb.sheetnames != ["DONG_HANG"]:
        errors.append(f"XLSX sheet names = {wb.sheetnames} != ['DONG_HANG']")
    ws = wb["DONG_HANG"]
    xlsx_rows = list(ws.iter_rows(values_only=True))
    if not xlsx_rows or list(xlsx_rows[0]) != ["Hán", "Việt"]:
        errors.append(f"XLSX header = {xlsx_rows[0] if xlsx_rows else None} != ['Hán', 'Việt']")
    if ws.max_column != 2:
        errors.append(f"XLSX số cột = {ws.max_column} != 2")

    xlsx_pairs = [(r[0], r[1]) for r in xlsx_rows[1:]]
    if xlsx_pairs != tsv_pairs:
        errors.append(f"XLSX ({len(xlsx_pairs)} dòng) KHÔNG khớp 100% với TSV ({len(tsv_pairs)} dòng)")
    wb.close()

    # Check len_match (số chữ Hán == số âm tiết Việt)
    mismatches = [r for r in records if not r["len_match"]]

    print(f"- Tổng cặp hợp lệ (TSV = XLSX = 03_text_sach) : {len(tsv_pairs)} cặp")
    print(f"- Khớp 100% từng dòng giữa TSV và XLSX        : {'ĐẠT' if xlsx_pairs == tsv_pairs else 'KHÔNG ĐẠT'}")
    print(f"- Số lỗi định dạng / ký tự lạ / sót thẻ       : {len(errors)}")
    print(f"- Số dòng lệch độ dài (số chữ Hán != tiếng VN): {len(mismatches)}")
    if mismatches:
        for m in mismatches:
            print(f"    [LỆCH] #{m['pair_id']} P{m['page']:03d}: {m['han_clean']} ({m['han_len']}) <-> {m['viet_clean']} ({m['viet_syllables']})")
    if errors:
        for e in errors[:20]:
            print(f"    [LỖI] {e}")
    else:
        print(">>> KẾT LUẬN SANITY CHECK: ĐẠT 100% TẤT CẢ TIÊU CHÍ! <<<")

    # In mẫu kiểm tra đầu - giữa - cuối
    print("\n--- MẪU NGẪU NHIÊN / ĐẦU - GIỮA - CUỐI (15 CẶP) ---")
    sample_indices = [0, 1, 2, 14, 15, 50, 99, 137, 138, 175, 220, 232, 240, len(records) - 2, len(records) - 1]
    for i in sorted(set(x for x in sample_indices if 0 <= x < len(records))):
        r = records[i]
        print(f"  #{r['pair_id']:03d} [P{r['page']:03d}] ({r['entry_type']:8s}) {r['han_clean']}  <->  {r['viet_clean']}  [{r['source_note']}]")


if __name__ == "__main__":
    build_file03()
