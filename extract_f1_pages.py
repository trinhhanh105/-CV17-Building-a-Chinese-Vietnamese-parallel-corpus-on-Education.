"""Extract all 110 pages of CV17_01 (Quốc triều hương khoa lục) to 250 DPI PNGs."""
import sys
from pathlib import Path
import fitz

sys.stdout.reconfigure(encoding="utf-8")

base = Path("CV17_01_QuocTrieuHuongKhoaLuc_0001-0110")
pdfs = list((base / "01_nguon").glob("*.pdf"))
assert len(pdfs) == 1, f"Expected 1 PDF, found {pdfs}"
out_dir = base / "02_ocr_tho/pages"
out_dir.mkdir(parents=True, exist_ok=True)

doc = fitz.open(pdfs[0])
print(f"Opened {pdfs[0].name}: {len(doc)} pages")
mat = fitz.Matrix(250 / 72, 250 / 72)
for i, page in enumerate(doc, 1):
    out_png = out_dir / f"P{i:04d}.png"
    if not out_png.exists():
        pix = page.get_pixmap(matrix=mat, colorspace=fitz.csGRAY)
        pix.save(str(out_png))
print(f"Done! Exported {len(list(out_dir.glob('*.png')))} PNGs to {out_dir}")
