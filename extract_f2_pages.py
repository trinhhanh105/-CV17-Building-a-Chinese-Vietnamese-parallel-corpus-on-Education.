import sys
from pathlib import Path
import pymupdf

sys.stdout.reconfigure(encoding="utf-8")

BASE_DIR = Path("CV17_02_TuLiemDaiKhoaLuc_0001-0030")
NGUON_DIR = BASE_DIR / "01_nguon"
OUT_SPLIT = BASE_DIR / "02_ocr_tho/pages_split"
OUT_FULL = BASE_DIR / "02_ocr_tho/pages_full"


def main(dpi: int = 300):
    pdfs = list(NGUON_DIR.glob("*.pdf"))
    assert pdfs, f"Không tìm thấy PDF nguồn trong {NGUON_DIR}"
    doc = pymupdf.open(pdfs[0])
    OUT_SPLIT.mkdir(parents=True, exist_ok=True)
    OUT_FULL.mkdir(parents=True, exist_ok=True)

    mat = pymupdf.Matrix(dpi / 72.0, dpi / 72.0)
    spread_count = 0
    single_count = 0

    for pno in range(1, len(doc) + 1):
        page = doc[pno - 1]
        r = page.rect
        if r.width > r.height:
            # Landscape 2-page spread -> split Left & Right with 1.5% spine overlap
            spread_count += 1
            clip_l = pymupdf.Rect(0, 0, r.width * 0.515, r.height)
            clip_r = pymupdf.Rect(r.width * 0.485, 0, r.width, r.height)
            pix_l = page.get_pixmap(matrix=mat, clip=clip_l)
            pix_r = page.get_pixmap(matrix=mat, clip=clip_r)
            pix_l.save(OUT_SPLIT / f"P{pno:04d}_L.png")
            pix_r.save(OUT_SPLIT / f"P{pno:04d}_R.png")
        else:
            single_count += 1
            pix = page.get_pixmap(matrix=mat)
            pix.save(OUT_FULL / f"P{pno:04d}.png")

    print(f"[EXPORT OK] CV17_02: {len(doc)} PDF pages ({single_count} single, {spread_count} spreads -> {spread_count*2} split pages) @ {dpi} DPI")
    print(f"  Split pages dir: {OUT_SPLIT}")


if __name__ == "__main__":
    main(300)
