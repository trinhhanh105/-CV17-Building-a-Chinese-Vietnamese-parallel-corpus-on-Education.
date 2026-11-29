"""
Merge all 6 verified JSON chunks of CV17_01 (Quốc triều hương khoa lục, P0004-P0110)
into strictly separated, marked AI deliverables (dịch âm + dịch nghĩa AI cho nguồn đơn ngữ Hán):
  - 02_ocr_tho/CV17_01_ocr_ai_audit.csv
  - 03_text_sach/han_ai.txt, phien_am_ai.txt, viet_ai.txt
  - 04_dong_hang/CV17_01_parallel_AI.tsv, CV17_01_parallel_AI.xlsx
"""
import csv
import json
import re
import sys
from pathlib import Path
from build_f2_ai import export_ai_dataset, TAG

sys.stdout.reconfigure(encoding="utf-8")

SCRATCH = Path(r"C:\Users\Hanh\.gemini\antigravity\brain\65cf6af5-f287-46f3-864d-ca7679298b36\scratch")
BASE_DIR = Path("CV17_01_QuocTrieuHuongKhoaLuc_0001-0110")
OUT_HAN = BASE_DIR / "03_text_sach/han_ai.txt"
OUT_PA = BASE_DIR / "03_text_sach/phien_am_ai.txt"
OUT_VIET = BASE_DIR / "03_text_sach/viet_ai.txt"
OUT_TSV = BASE_DIR / "04_dong_hang/CV17_01_parallel_AI.tsv"
OUT_XLSX = BASE_DIR / "04_dong_hang/CV17_01_parallel_AI.xlsx"
AUDIT_CSV = BASE_DIR / "02_ocr_tho/CV17_01_ocr_ai_audit.csv"
RAW_TXT = BASE_DIR / "02_ocr_tho/f1_ocr_raw.txt"

CJK_RE = re.compile(r"[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF\U00020000-\U0003FFFF]")


def main():
    chunks = []
    for i in range(1, 7):
        p = SCRATCH / f"f1_chunk_{i:02d}.json"
        chunks.append(json.load(open(p, encoding="utf-8")))

    # Stitch exact cross-page seam between Chunk 1 LAST (P0020) and Chunk 2 FIRST (P0021)
    c1_last = chunks[0][-1]
    c2_first = chunks[1][0]
    assert c1_last["han"] == "第二場詩一篇用", f"Unexpected C1 last: {c1_last}"
    assert c2_first["han"].startswith("唐律，賦一篇用"), f"Unexpected C2 first: {c2_first}"

    stitched = {
        "page": "P0020-P0021",
        "han": c1_last["han"] + c2_first["han"],
        "phien_am": (
            "Đệ nhị trường thi nhất thiên dụng Đường luật, phú nhất thiên dụng cổ thể hoặc tao hoặc tuyển "
            "(ngũ bách tự dĩ thượng); đệ tam trường chiếu nhất thiên dụng Hán thể, chế, biểu các nhất thiên dụng "
            "Đường thể tứ lục; tứ trường sách nhất thiên, dụng kinh sử thời vụ (xuất đề nhất thiên tự dĩ thượng)."
        ),
        "dich_nghia": (
            "Kỳ hai thi một bài thơ theo thể Đường luật, một bài phú theo cổ thể hoặc thể tao, thể tuyển "
            "(từ năm trăm chữ trở lên); kỳ ba thi một bài chiếu theo thể Hán, một bài chế và một bài biểu theo "
            "thể Đường tứ lục; kỳ bốn thi một bài văn sách về kinh sử và thời vụ (đề ra từ một nghìn chữ trở lên)."
        ),
        "source_note": "P0020-P0021 (Quyển thủ — Nhà Trần, phép thi bốn trường năm Quang Thái thứ 9)",
    }
    chunks[0][-1] = stitched
    chunks[1] = chunks[1][1:]

    merged = [row for ch in chunks for row in ch]
    records = [
        (r["page"], r["han"], r["phien_am"], r["dich_nghia"], r["source_note"])
        for r in merged
    ]

    # Export AI dataset (.tsv, .xlsx, han_ai.txt, phien_am_ai.txt, viet_ai.txt)
    export_ai_dataset(records, OUT_HAN, OUT_PA, OUT_VIET, OUT_TSV, OUT_XLSX)

    # Export raw OCR trace text
    raw_lines = []
    last_pg = None
    for r in merged:
        if r["page"] != last_pg:
            raw_lines.append(f"\n[{r['page']}] {r['source_note']}")
            last_pg = r["page"]
        raw_lines.append(r["han"])
    RAW_TXT.write_text("\n".join(raw_lines).lstrip() + "\n", encoding="utf-8")

    # Export audit CSV
    total_cjk = 0
    total_viet_w = 0
    non_bmp = set()
    with open(AUDIT_CSV, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow([
            "row_id", "page", "han", "phien_am_ai", "dich_nghia_ai",
            "tag", "source_note", "han_cjk_len", "viet_words", "non_bmp"
        ])
        for idx, r in enumerate(merged, 1):
            hl = len(CJK_RE.findall(r["han"]))
            vl = len(re.findall(r"[A-Za-zÀ-ỹĐđ0-9]+", r["dich_nghia"]))
            nb = "".join(sorted({ch for ch in r["han"] if ord(ch) > 0xFFFF}))
            non_bmp.update(nb)
            total_cjk += hl
            total_viet_w += vl
            w.writerow([
                idx, r["page"], r["han"], r["phien_am"], r["dich_nghia"],
                TAG, r["source_note"], hl, vl, nb
            ])

    nb_str = ", ".join(f"{c}(U+{ord(c):X})" for c in sorted(non_bmp))
    print(f"CV17_01 SUMMARY: {len(merged)} rows | {total_cjk:,} CJK chars | {total_viet_w:,} Viet words | Non-BMP: {nb_str}")


if __name__ == "__main__":
    main()
