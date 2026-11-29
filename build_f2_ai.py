"""
Build marked AI supplement for CV17_02 (Từ Liêm đại khoa lục) — tách tệp và đánh dấu riêng phần AI dịch âm/dịch nghĩa.
Covers ONLY the 5 Han segments that have NO Vietnamese translation (Lược dịch) in the source book.
Strictly separated from CV17_02_parallel.tsv/.xlsx (208 human-translated pairs untouched).
"""
import re
import sys
import unicodedata
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = Path("CV17_02_TuLiemDaiKhoaLuc_0001-0030")
OUT_HAN = BASE_DIR / "03_text_sach/han_ai.txt"
OUT_PA = BASE_DIR / "03_text_sach/phien_am_ai.txt"
OUT_VIET = BASE_DIR / "03_text_sach/viet_ai.txt"
OUT_TSV = BASE_DIR / "04_dong_hang/CV17_02_parallel_AI.tsv"
OUT_XLSX = BASE_DIR / "04_dong_hang/CV17_02_parallel_AI.xlsx"

TAG = "[AI_DICH_KHONG_CO_BAN_VIET]"

# (han_page, han, phien_am, dich_nghia, source_note)
AI_RECORDS = [
    (
        "P0011_L",
        "旵是名李惠尊，三甲同進士阮伯惇。",
        "Sảm thị danh Lý Huệ Tôn, Tam giáp đồng Tiến sĩ Nguyễn Bá Đôn.",
        "Sảm là húy của vua Lý Huệ Tông; Tam giáp đồng Tiến sĩ Nguyễn Bá Đôn.",
        "P0011_L (tr.16, #02 Đỗ Kính Tu — dòng chú cuối không có trong Lược dịch)"
    ),
    (
        "P0019_R",
        "命為行軍諸名記錄。",
        "Mệnh vi hành quân chư danh ký lục.",
        "Được giao giữ chức Ký lục ghi chép danh sách các đạo hành quân.",
        "P0019_R (tr.33, #10 Nguyễn Như Uyên — vế Hán bị bỏ sót trong Lược dịch)"
    ),
    (
        "P0020_L",
        "洪德三年壬辰科一員。",
        "Hồng Đức tam niên Nhâm Thìn khoa nhất viên.",
        "Năm Hồng Đức thứ 3 (1472), khoa Nhâm Thìn, lấy đỗ một người.",
        "P0020_L (tr.34, #11 Nguyễn Lan — sách chỉ in Phiên âm, thiếu Lược dịch)"
    ),
    (
        "P0028_R",
        "謹附錄之。",
        "Cẩn phụ lục chi.",
        "Kính cẩn chép phụ lục vào đây.",
        "P0028_R (tr.51, #26 Phạm Lân Định — câu kết không có trong Lược dịch)"
    ),
    (
        "P0030_R",
        "三甲阮謙光",
        "Tam giáp Nguyễn Khiêm Quang.",
        "Tam giáp Nguyễn Khiêm Quang.",
        "P0030_R (tr.55, #29 Nguyễn Khiêm Quang — PDF bị cắt ngay trước mục Lược dịch)"
    ),
    (
        "P0030_R",
        "下安決社人，鄉試解元。",
        "Hạ Yên Quyết xã nhân, Hương thí Giải nguyên.",
        "Người xã Hạ Yên Quyết, đỗ Giải nguyên kỳ thi Hương.",
        "P0030_R (tr.55, #29 Nguyễn Khiêm Quang — PDF bị cắt ngay trước mục Lược dịch)"
    ),
    (
        "P0030_R",
        "仕至參政。",
        "Sĩ chí Tham chính.",
        "Làm quan đến chức Tham chính.",
        "P0030_R (tr.55, #29 Nguyễn Khiêm Quang — PDF bị cắt ngay trước mục Lược dịch)"
    ),
    (
        "P0030_R",
        "如淵之孫。",
        "Như Uyên chi tôn.",
        "Là cháu nội của Nguyễn Như Uyên.",
        "P0030_R (tr.55, #29 Nguyễn Khiêm Quang — PDF bị cắt ngay trước mục Lược dịch)"
    ),
]


def first_page_num(p: str) -> int:
    return int(re.search(r"\d+", p).group())


def export_ai_dataset(records, out_han, out_pa, out_viet, out_tsv, out_xlsx):
    out_han.parent.mkdir(parents=True, exist_ok=True)
    out_tsv.parent.mkdir(parents=True, exist_ok=True)

    han_lines, pa_lines, viet_lines, tsv_lines = [], [], [], []
    last_p = None
    norm_recs = []

    for hp, h_raw, pa_raw, v_raw, src in records:
        h = unicodedata.normalize("NFC", h_raw.strip())
        pa = unicodedata.normalize("NFC", re.sub(r"\s+", " ", pa_raw.strip()))
        v = unicodedata.normalize("NFC", re.sub(r"\s+", " ", v_raw.strip()))
        pnum = first_page_num(hp)
        if pnum != last_p:
            tag_p = f"[PAGE_{pnum:04d}]"
            han_lines.append(tag_p)
            pa_lines.append(tag_p)
            viet_lines.append(tag_p)
            last_p = pnum
        han_lines.append(h)
        pa_lines.append(pa)
        viet_lines.append(v)
        tsv_lines.append(f"{h}\t{pa}\t{v}\t{TAG}")
        norm_recs.append((h, pa, v, TAG, src))

    out_han.write_text("\n".join(han_lines) + "\n", encoding="utf-8")
    out_pa.write_text("\n".join(pa_lines) + "\n", encoding="utf-8")
    out_viet.write_text("\n".join(viet_lines) + "\n", encoding="utf-8")
    out_tsv.write_text("\n".join(tsv_lines) + "\n", encoding="utf-8")

    wb = Workbook()
    ws = wb.active
    ws.title = "AI_DICH_AM_NGHIA"
    headers = ["Hán", "Dịch âm (AI)", "Dịch nghĩa (AI)", "Nhãn đánh dấu", "Nguồn / Trang gốc"]
    ws.append(headers)

    thin = Side(border_style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_fill = PatternFill(start_color="7F6000", end_color="7F6000", fill_type="solid")
    tag_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

    hdr_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    han_font = Font(name="SimSun", size=12)
    viet_font = Font(name="Times New Roman", size=12)
    tag_font = Font(name="Calibri", size=10, bold=True, color="7F6000")
    src_font = Font(name="Calibri", size=10, color="595959")
    inline_simsun = InlineFont(rFont="SimSun", sz=12)
    inline_extb = InlineFont(rFont="SimSun-ExtB", sz=12)
    align_left = Alignment(horizontal="left", vertical="top", wrap_text=True)
    align_ctr = Alignment(horizontal="center", vertical="top", wrap_text=True)

    for c in range(1, 6):
        cell = ws.cell(1, c)
        cell.font = hdr_font
        cell.fill = hdr_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 26

    for r_idx, (h, pa, v, tag, src) in enumerate(norm_recs, start=2):
        ca = ws.cell(r_idx, 1)
        if any(ord(ch) > 0xFFFF for ch in h):
            blocks, buf, cur = [], [], None
            for ch in h:
                is_e = ord(ch) > 0xFFFF
                if cur is None:
                    cur, buf = is_e, [ch]
                elif is_e == cur:
                    buf.append(ch)
                else:
                    blocks.append(TextBlock(inline_extb if cur else inline_simsun, "".join(buf)))
                    cur, buf = is_e, [ch]
            if buf:
                blocks.append(TextBlock(inline_extb if cur else inline_simsun, "".join(buf)))
            ca.value = CellRichText(blocks)
        else:
            ca.value = h
            ca.font = han_font
        ca.alignment = align_left
        ca.border = border

        cb = ws.cell(r_idx, 2, pa)
        cb.font = viet_font
        cb.alignment = align_left
        cb.border = border

        cc = ws.cell(r_idx, 3, v)
        cc.font = viet_font
        cc.alignment = align_left
        cc.border = border

        cd = ws.cell(r_idx, 4, tag)
        cd.font = tag_font
        cd.fill = tag_fill
        cd.alignment = align_ctr
        cd.border = border

        ce = ws.cell(r_idx, 5, src)
        ce.font = src_font
        ce.alignment = align_left
        ce.border = border

    for col, w in [("A", 34), ("B", 42), ("C", 52), ("D", 30), ("E", 42)]:
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(out_xlsx)

    # Sanity check
    wb_chk = load_workbook(out_xlsx)
    ws_chk = wb_chk["AI_DICH_AM_NGHIA"]
    assert ws_chk.max_row - 1 == len(tsv_lines), "Row count mismatch!"
    for idx, line in enumerate(tsv_lines, 1):
        assert line.count("\t") == 3, f"Bad tab count at line {idx}"
        h, pa, v, tg = line.split("\t")
        assert not any(c.isspace() for c in h), f"Whitespace in Han at {idx}"
        assert str(ws_chk.cell(idx + 1, 1).value) == h
        assert str(ws_chk.cell(idx + 1, 2).value) == pa
        assert str(ws_chk.cell(idx + 1, 3).value) == v
        assert str(ws_chk.cell(idx + 1, 4).value) == tg
    print(f"PASSED: {out_xlsx.name} & {out_tsv.name} ({len(tsv_lines)} AI-marked rows, 0 errors)")


if __name__ == "__main__":
    export_ai_dataset(AI_RECORDS, OUT_HAN, OUT_PA, OUT_VIET, OUT_TSV, OUT_XLSX)
