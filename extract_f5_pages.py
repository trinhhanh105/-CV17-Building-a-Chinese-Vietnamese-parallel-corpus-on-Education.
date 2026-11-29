import argparse
import sys
from pathlib import Path
import pymupdf

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = Path("CV17_05_TuLieuVanHienThangLongHaNoiTuyenTapThanTich_0001-0291")
NGUON_DIR = BASE_DIR / "01_nguon"
OCR_DIR = BASE_DIR / "02_ocr_tho"

ARTICLES = {
    "bai02_bai_lam":    {"viet": (58, 61),   "han": (71, 89)},
    "bai07_da_phuc":    {"viet": (112, 114), "han": (115, 125)},
    "bai14_gia_cat":    {"viet": (170, 177), "han": (178, 191)},
    "bai15_giang_trieu":{"viet": (192, 202), "han": (203, 228)},
    "bai16_giang_vo":   {"viet": (229, 240), "han": (241, 272)},
    "bai18_hau_ai":     {"viet": (280, 281), "han": (282, 290)},
}


def export_article(name: str, dpi: int = 300):
    cfg = ARTICLES[name]
    pdfs = list(NGUON_DIR.glob("*.pdf"))
    assert pdfs, f"Không tìm thấy PDF nguồn trong {NGUON_DIR}"
    doc = pymupdf.open(pdfs[0])

    art_dir = OCR_DIR / name
    img_v_dir = art_dir / "images_viet"
    img_h_dir = art_dir / "images_han"
    img_v_dir.mkdir(parents=True, exist_ok=True)
    img_h_dir.mkdir(parents=True, exist_ok=True)

    zoom = dpi / 72.0
    mat = pymupdf.Matrix(zoom, zoom)

    # 1. Xuất ảnh Việt + lớp OCR Việt thô để hiệu đính
    v_start, v_end = cfg["viet"]
    viet_raw_chunks = []
    for pno in range(v_start, v_end + 1):
        page = doc[pno - 1]
        pix = page.get_pixmap(matrix=mat)
        pix.save(img_v_dir / f"P{pno:04d}.png")
        viet_raw_chunks.append(f"[PAGE_{pno:04d}]\n{page.get_text('text').strip()}")

    viet_raw_path = art_dir / "viet_ocr_raw.txt"
    viet_raw_path.write_text("\n\n".join(viet_raw_chunks) + "\n", encoding="utf-8")

    # 2. Xuất ảnh Hán 300 DPI
    h_start, h_end = cfg["han"]
    for pno in range(h_start, h_end + 1):
        page = doc[pno - 1]
        pix = page.get_pixmap(matrix=mat)
        pix.save(img_h_dir / f"P{pno:04d}.png")

    print(f"[EXPORT OK] {name}: Viet P{v_start:03d}-P{v_end:03d} ({v_end-v_start+1} tr) | Han P{h_start:03d}-P{h_end:03d} ({h_end-h_start+1} tr) @ {dpi} DPI")
    print(f"  Viet raw OCR: {viet_raw_path}")
    print(f"  Viet images : {img_v_dir}")
    print(f"  Han images  : {img_h_dir}")


def main():
    parser = argparse.ArgumentParser(description="Tách ảnh 300 DPI và text OCR Việt thô cho từng bài File 05.")
    parser.add_argument("articles", nargs="+", choices=list(ARTICLES.keys()), help="Tên mã bài cần tách")
    parser.add_argument("--dpi", type=int, default=300)
    args = parser.parse_args()
    for a in args.articles:
        export_article(a, args.dpi)


if __name__ == "__main__":
    main()
