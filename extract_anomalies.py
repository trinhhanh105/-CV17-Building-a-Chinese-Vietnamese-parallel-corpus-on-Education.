import csv
import re
import sys
from pathlib import Path
import pymupdf
from PIL import Image, ImageDraw, ImageFont

sys.stdout.reconfigure(encoding="utf-8")

CJK_RE = re.compile(r"[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF\U00020000-\U0002A6DF]")
WATERMARK_TEXTS = {"Archives.gov.vn"}

CONFIGS = [
    {
        "code": "CV17_03",
        "pdf": Path("CV17_03_KhoaBangNgheAnHaTinhQuangBinh_0001-0154/01_nguon/03_khoa-bang-nghe-an-ha-tinh-quang-binh-164310-020717-29_trang_0001-0154.pdf"),
        "out_dir": Path("CV17_03_KhoaBangNgheAnHaTinhQuangBinh_0001-0154/02_ocr_tho"),
        "start_page": 47,
    },
    {
        "code": "CV17_04",
        "pdf": Path("CV17_04_SachKhoaBangTrungNamBo_0001-0250/01_nguon/04_sach-khoa-bang-trung-nam-bo-103721-030717-20_trang_0001-0250.pdf"),
        "out_dir": Path("CV17_04_SachKhoaBangTrungNamBo_0001-0250/02_ocr_tho"),
        "start_page": 56,
    },
]


def is_corrupt_nom_char(ch: str) -> bool:
    """Kiểm tra ký tự trong font ChuNomKhai/NomNaTong có phải ký tự lỗi mã hay không."""
    if ch.isspace() or ch in "()（）,.;:[]-–—":
        return False
    return not bool(CJK_RE.match(ch))


def extract_visual_rows(page: pymupdf.Page):
    """Gom các text span và ảnh chữ Hán nhỏ (<60pt) thành các dòng trực quan theo trục y."""
    d = page.get_text("dict")
    items = []

    for b in d["blocks"]:
        if b["type"] != 0:
            continue
        for l in b["lines"]:
            for s in l["spans"]:
                t = s["text"]
                if not t.strip():
                    continue
                if t.strip() in WATERMARK_TEXTS or s["font"] == "Helvetica":
                    continue
                x0, y0, x1, y1 = s["bbox"]
                items.append({
                    "kind": "txt",
                    "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                    "ymid": (y0 + y1) / 2.0,
                    "text": t,
                    "font": s["font"],
                    "size": s["size"],
                })

    for info in page.get_image_info(xrefs=True):
        x0, y0, x1, y1 = info["bbox"]
        w, h = x1 - x0, y1 - y0
        if w < 60 and h < 60:
            items.append({
                "kind": "img",
                "x0": x0, "y0": y0, "x1": x1, "y1": y1,
                "ymid": (y0 + y1) / 2.0,
                "w": round(w, 1), "h": round(h, 1),
                "xref": info["xref"],
            })

    items.sort(key=lambda it: (it["ymid"], it["x0"]))
    rows = []
    for it in items:
        placed = False
        for r in rows:
            if abs(r["ymid"] - it["ymid"]) <= 6.5:
                r["items"].append(it)
                # cập nhật ymid trung bình nhẹ nhàng
                r["y0"] = min(r["y0"], it["y0"])
                r["y1"] = max(r["y1"], it["y1"])
                r["x0"] = min(r["x0"], it["x0"])
                r["x1"] = max(r["x1"], it["x1"])
                placed = True
                break
        if not placed:
            rows.append({
                "ymid": it["ymid"],
                "x0": it["x0"], "y0": it["y0"],
                "x1": it["x1"], "y1": it["y1"],
                "items": [it],
            })

    for r in rows:
        r["items"].sort(key=lambda it: it["x0"])
    return rows


def clean_viet_name_for_count(viet_str: str) -> str:
    s = viet_str.strip()
    # Bỏ STT đầu dòng như "1. ", "12."
    s = re.sub(r"^\d+\.\s*", "", s)
    # Bỏ ngoặc chú thích (1), (2)...
    s = re.sub(r"\(\d+\)", "", s)
    # Nếu là dòng đổi tên "(Sau đổi thành X)" / "(Tên cũ là X)" / "(Còn có tên khác là X)"
    m = re.search(r"(?:đổi thành|tên là|Tên cũ là|tên khác là)\s+([^\)\(]+)", s, re.I)
    if m:
        s = m.group(1)
    s = s.strip(" ()[].,;:")
    return s


def build_contact_sheets(anomalies: list[dict], out_dir: Path, code: str, per_sheet: int = 20):
    """Ghép các ảnh cắt dòng dị thường thành bảng đối chiếu trực quan (contact sheet) độ phân giải cao."""
    try:
        font = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 18)
        font_sm = ImageFont.truetype("C:/Windows/Fonts/arial.ttf", 15)
    except Exception:
        font = ImageFont.load_default()
        font_sm = font

    sheet_paths = []
    for s_idx in range(0, len(anomalies), per_sheet):
        batch = anomalies[s_idx:s_idx + per_sheet]
        cols = 2
        rows_cnt = (len(batch) + cols - 1) // cols
        cell_w = 900
        cell_h = 125
        pad = 12
        img_w = cols * cell_w + (cols + 1) * pad
        img_h = rows_cnt * cell_h + (rows_cnt + 1) * pad + 40

        canvas = Image.new("RGB", (img_w, img_h), "white")
        draw = ImageDraw.Draw(canvas)
        sheet_num = s_idx // per_sheet + 1
        draw.text((pad, 10), f"{code} - Review Sheet {sheet_num} (Items {s_idx + 1}..{s_idx + len(batch)} / {len(anomalies)})", fill="navy", font=font)

        for idx, item in enumerate(batch):
            r = idx // cols
            c = idx % cols
            cx = pad + c * (cell_w + pad)
            cy = 40 + pad + r * (cell_h + pad)
            draw.rectangle([cx, cy, cx + cell_w, cy + cell_h], outline="#999999", width=1)
            label = f"#{item['id']:02d} [P{item['page']:03d}] {item['type']} | Viet: {item['viet_raw']}"
            draw.text((cx + 8, cy + 6), label[:85], fill="black", font=font_sm)
            sub = f"Han text: {item['han_raw']}"
            draw.text((cx + 8, cy + 28), sub[:85], fill="#b00020", font=font_sm)

            crop_img = Image.open(item["crop_path"])
            # Resize giữ tỷ lệ để vừa khu vực ảnh trong ô
            max_w = cell_w - 16
            max_h = cell_h - 56
            ratio = min(max_w / crop_img.width, max_h / crop_img.height, 1.0)
            new_size = (max(1, int(crop_img.width * ratio)), max(1, int(crop_img.height * ratio)))
            crop_resized = crop_img.resize(new_size, Image.Resampling.LANCZOS)
            canvas.paste(crop_resized, (cx + 8, cy + 52))

        sheet_path = out_dir / f"{code}_review_sheet_{sheet_num:02d}.png"
        canvas.save(sheet_path)
        sheet_paths.append(sheet_path)
    return sheet_paths


def process_file(cfg: dict):
    code = cfg["code"]
    pdf_path = cfg["pdf"]
    out_dir = cfg["out_dir"]
    crops_dir = out_dir / "crops"
    crops_dir.mkdir(parents=True, exist_ok=True)

    doc = pymupdf.open(pdf_path)
    anomalies = []
    mismatch_only = []
    total_han_rows = 0
    anom_id = 0

    for idx in range(cfg["start_page"] - 1, len(doc)):
        pno = idx + 1
        page = doc[idx]
        rows = extract_visual_rows(page)

        for r_i, row in enumerate(rows):
            han_tokens = []
            viet_tokens = []
            img_boxes = []
            corrupt_chars = []
            has_han_or_img = False

            for it in row["items"]:
                if it["kind"] == "img":
                    has_han_or_img = True
                    img_boxes.append(it)
                    han_tokens.append("[IMG]")
                else:
                    t = it["text"]
                    f = it["font"]
                    is_nom_font = ("ChuNom" in f or "NomNa" in f)
                    if is_nom_font or CJK_RE.search(t):
                        has_han_or_img = True
                        # Kiểm tra từng ký tự trong span Hán/Nôm
                        cleaned_tok = []
                        for ch in t:
                            if is_nom_font and is_corrupt_nom_char(ch):
                                corrupt_chars.append((ch, hex(ord(ch)), f))
                                cleaned_tok.append(f"[ERR:{hex(ord(ch))}]")
                            else:
                                cleaned_tok.append(ch)
                        han_tokens.append("".join(cleaned_tok))
                    else:
                        viet_tokens.append(t)

            if not has_han_or_img:
                continue

            total_han_rows += 1
            viet_raw = " ".join("".join(viet_tokens).split()).strip()
            han_raw = " ".join("".join(han_tokens).split()).strip()

            # Nếu viet_raw trống (do tên Việt nằm lệch dòng ngay phía trên, như P065 File 03), lấy thêm ngữ cảnh dòng trên
            context_prev = ""
            if not viet_raw and r_i > 0:
                prev_txt = "".join(it["text"] for it in rows[r_i - 1]["items"] if it["kind"] == "txt").strip()
                context_prev = prev_txt

            # Kiểm tra lệch số âm tiết Việt vs số chữ Hán (để không bỏ sót lỗi ẩn)
            viet_clean = clean_viet_name_for_count(viet_raw or context_prev)
            vn_syllables = len(viet_clean.split()) if viet_clean else 0
            cjk_cnt = len(CJK_RE.findall(han_raw))
            total_han_slots = cjk_cnt + len(img_boxes) + len(corrupt_chars)

            is_anomaly = bool(img_boxes or corrupt_chars or (not viet_raw))
            if is_anomaly:
                anom_id += 1
                if img_boxes and corrupt_chars:
                    atype = "IMG+ERR"
                elif img_boxes:
                    atype = "INLINE_IMG"
                elif corrupt_chars:
                    atype = "CORRUPT_NOM"
                else:
                    atype = "SPLIT_LINE"

                # Cắt ảnh ngữ cảnh dòng từ PDF gốc ở 3.5x (~252 DPI)
                y0 = max(0, row["y0"] - (24 if not viet_raw else 8))
                y1 = min(page.rect.height, row["y1"] + 8)
                x0 = max(0, min(row["x0"], 60) - 8)
                x1 = min(page.rect.width, row["x1"] + 24)
                clip = pymupdf.Rect(x0, y0, x1, y1)
                pix = page.get_pixmap(matrix=pymupdf.Matrix(3.5, 3.5), clip=clip)
                crop_path = crops_dir / f"{code}_anom_{anom_id:03d}_P{pno:03d}.png"
                pix.save(crop_path)

                anomalies.append({
                    "id": anom_id,
                    "code": code,
                    "page": pno,
                    "type": atype,
                    "viet_raw": viet_raw if viet_raw else f"[DÒNG TRÊN] {context_prev}",
                    "han_raw": han_raw,
                    "n_img": len(img_boxes),
                    "corrupt_detail": "; ".join(f"{c[0]}({c[1]})" for c in corrupt_chars),
                    "vn_syllables": vn_syllables,
                    "han_slots": total_han_slots,
                    "crop_path": str(crop_path),
                    "recovered_char": "",
                    "han_final": "",
                    "status": "PENDING_REVIEW",
                })
            elif vn_syllables > 0 and vn_syllables != cjk_cnt:
                # Ghi nhận thêm các dòng lệch độ dài (không có ảnh hay ký tự lỗi) để kiểm tra!
                mismatch_only.append((pno, viet_raw, han_raw, vn_syllables, cjk_cnt))

    # Xuất CSV review
    csv_path = out_dir / f"{code}_anomalies_review.csv"
    fieldnames = [
        "id", "code", "page", "type", "viet_raw", "han_raw",
        "n_img", "corrupt_detail", "vn_syllables", "han_slots",
        "crop_path", "recovered_char", "han_final", "status"
    ]
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(anomalies)

    sheet_paths = build_contact_sheets(anomalies, out_dir, code, per_sheet=20)

    print("=" * 90)
    print(f"{code}: Tổng dòng Hán={total_han_rows} | Tổng dị thường cắt ảnh={len(anomalies)} | Lệch số tiếng (không ảnh/lỗi)={len(mismatch_only)}")
    print(f"  CSV review : {csv_path}")
    print(f"  Sheets     : {[str(p) for p in sheet_paths]}")
    if mismatch_only:
        print(f"  --- Các dòng lệch số tiếng Việt vs chữ Hán (cần rà soát) ---")
        for m in mismatch_only[:30]:
            print(f"    P{m[0]:03d}: Viet={m[1]!r} ({m[3]}) vs Han={m[2]!r} ({m[4]})")


def main():
    for cfg in CONFIGS:
        process_file(cfg)


if __name__ == "__main__":
    main()
