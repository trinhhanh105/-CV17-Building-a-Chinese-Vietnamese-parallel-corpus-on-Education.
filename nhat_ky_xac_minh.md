# NHẬT KÝ XÁC MINH CẶP NGUỒN — ĐỀ TÀI [CV17]
**Tên đề tài:** Building a Chinese-Vietnamese parallel corpus on Education  
**Phạm vi dự án:** 5 tác phẩm lịch sử/giáo dục (tổng cộng 835 trang PDF)  
**Trạng thái:** **HOÀN TẤT 100% (5/5 TÁC PHẨM)** theo yêu cầu phân tách nguồn dịch của giảng viên *(giữ nguyên bản dịch gốc đối với văn bản có sẵn tiếng Việt; tách tệp và đánh dấu riêng phần AI dịch âm/dịch nghĩa đối với các đoạn chữ Hán thiếu tiếng Việt)*:
* **Bộ bản dịch gốc (0% AI):** **1.821 cặp** (`CV17_02` 208 + `CV17_03` 276 + `CV17_04` 588 + `CV17_05` 749) — tuyệt đối không dùng AI dịch khi có sẵn bản dịch tiếng Việt.
* **Bộ bổ sung AI đánh dấu riêng (`[AI_DICH_KHONG_CO_BAN_VIET]`):** **1.198 dòng** có đủ *Dịch âm (AI)* + *Dịch nghĩa (AI)* (`CV17_01` 1.115 + `CV17_02` 8 + `CV17_05` 75), tách tệp riêng hoàn toàn (`_parallel_AI.xlsx/.tsv`).
* **Tổng cộng toàn dự án:** **3.019 bản ghi** (`46.915` chữ Hán / `56.746` từ Việt) — **`0` lỗi kỹ thuật** (`verify_all_cv17.py` PASSED 100%).

---

## 1. Bảng Nhật ký xác minh cặp nguồn (5 tác phẩm)

| STT | Mã tác phẩm | Tên tác phẩm | Tệp nguồn (`01_nguon/`) | Loại nguồn | Tổng trang PDF | Khoảng trang loại bỏ / lọc trùng | Khoảng trang nội dung | Phạm vi khớp Hán – Việt & Quy cách AI đánh dấu riêng | Sản lượng (Gốc / AI tách riêng) | Kết luận xác minh |
| :-: | :--- | :--- | :--- | :--- | :-: | :--- | :--- | :--- | :-: | :---: |
| 01 | `CV17_01` | Quốc triều hương khoa lục | `01_QuốcTriềuHươngKhoaLục_國朝鄉科錄_trang_0001-0110.pdf` | PDF Scan (Mộc bản BnF *Vietnamien A 72*) | 110 | `P0001–0003` (bìa, giấy bồi, lót trắng) và 3 ảnh chụp trùng Gallica: `P0046` (`=P0045`), `P0059` (`=P0058`), `P0087` (`=P0086`) | **104 trang mộc bản duy nhất** (`P0004–0110`): *Quyển thủ* (`P0004–0038`), *Mục lục* 38 khoa (`P0039–0051`), *Quyển 1* (`P0051–0110`) | 100% đơn ngữ Hán (`0` tr Việt) → Vision-OCR 104 tr + AI *Dịch âm* & *Dịch nghĩa*, tách riêng vào `CV17_01_parallel_AI.xlsx/.tsv`, nhãn `[AI_DICH_KHONG_CO_BAN_VIET]`; `SimSun-ExtB` cho `𡏖, 𡑵, 𤏸, 𮩹` | **0 gốc / 1.115 AI** | **Hoàn tất (AI đánh dấu riêng)** |
| 02 | `CV17_02` | Từ Liêm đại khoa lục | `02_Từ Liêm đại khoa lục_trang_0001-0030.pdf` | PDF Scan (2 tr sách/PDF → 56 ảnh tách đôi) | 30 | `PDF 001–007` (tr. sách 1–9 mở đầu đơn ngữ Việt), *Phiên âm*, chú thích đơn ngữ | `PDF 008_L–030_R` (46 tr sách: tr. 10–55), 28 vị đại khoa đủ cặp + *Học vị Tiến sĩ* + 5 đoạn Hán thiếu *Lược dịch* (`#2, #10, #11, #26, #29`) | **Gốc (0% AI):** `CV17_02_parallel.xlsx/.tsv` (208 cặp). **AI đánh dấu riêng:** `CV17_02_parallel_AI.xlsx/.tsv` (8 dòng cho 5 đoạn thiếu *Lược dịch*) | **208 gốc / 8 AI** | **Đã nghiệm thu + AI bổ sung** |
| 03 | `CV17_03` | Khoa bảng Nghệ An - Hà Tĩnh - Quảng Bình | `03_khoa-bang-nghe-an-ha-tinh-quang-binh-164310-020717-29_trang_0001-0154.pdf` | PDF Text | 154 | `001–043` và bìa phân cách | `047–154` (Phần I Đại khoa + Phần II Thi Hương Nghệ An) | **Gốc (0% AI):** Tên nhân vật khoa bảng Hán – Việt (`254` chính + `22` tên đổi); soi nét 45/45 dị thường. Không có chữ Hán thiếu vế Việt | **276 gốc / 0 AI** | **Đã nghiệm thu** |
| 04 | `CV17_04` | Sách khoa bảng Trung Nam Bộ | `04_sach-khoa-bang-trung-nam-bo-103721-030717-20_trang_0001-0250.pdf` | PDF Text | 250 | `001–047` và bìa/trắng phân cách | `056–250` (Phần I Đại khoa + Phần II Thi Hương Bình Định, Thừa Thiên) | **Gốc (0% AI):** Tên nhân vật khoa bảng Hán – Việt (`551` chính + `37` tên đổi); soi nét 35/35 ảnh nhỏ; `SimSun-ExtB` (`𥮏`, `𧩡`). Không có chữ Hán thiếu vế Việt | **588 gốc / 0 AI** | **Đã nghiệm thu** |
| 05 | `CV17_05` | Tư liệu văn hiến Thăng Long - Hà Nội: Tuyển tập thần tích | `05_Tư liệu văn hiến Thăng Long - Hà Nội Tuyển tập thần tích.ocr_trang_0001-0291.pdf` | PDF Scan (OCR Hán hỏng) | 291 | `001–048`, `062–070` (phiếu 1938), 12 bài đơn ngữ Việt, `P291` (Bài 19 bị cắt) | **6 bài song ngữ** (40 tr Việt / 111 tr Hán): Bài 02, 07, 14, 15, 16, 18 | **Gốc (0% AI):** `CV17_05_parallel.xlsx/.tsv` (749 cặp, `SimSun-ExtB` cho `𡑝`). **AI đánh dấu riêng:** `CV17_05_parallel_AI.xlsx/.tsv` (75 dòng cho 5 khối Hán chưa dịch: sắc phong B02, văn tế & thần tích B07, dị bản B14, cuối B15, bài bạt B18) | **749 gốc / 75 AI** | **Đã nghiệm thu + AI bổ sung** |

---

## 2. Tóm tắt kiểm định tự động (`verify_all_cv17.py` — PASSED 100%)

| Phần dữ liệu | Mã tác phẩm | Số bản ghi | Chữ Hán (CJK) | Từ tiếng Việt | Non-BMP (`SimSun-ExtB`) | Khớp `03_text_sach` = `.tsv` = `.xlsx` | Lỗi kỹ thuật |
| :--- | :--- | :-: | :-: | :-: | :--- | :-: | :-: |
| **Phần A — Bản dịch gốc (0% AI)** | `CV17_02` | 208 | 1.948 | 2.510 | Không | 100% | 0 |
| **Phần A — Bản dịch gốc (0% AI)** | `CV17_03` | 276 | 786 | 786 | Không | 100% | 0 |
| **Phần A — Bản dịch gốc (0% AI)** | `CV17_04` | 588 | 1.590 | 1.590 | `𥮏`, `𧩡` (RT=2) | 100% | 0 |
| **Phần A — Bản dịch gốc (0% AI)** | `CV17_05` | 749 | 14.779 | 15.731 | `𡑝` (RT=1) | 100% | 0 |
| **Cộng Phần A (Bản dịch gốc)** | **4 tác phẩm** | **1.821** | **19.103** | **20.617** | **3 dòng RT OK** | **100%** | **0** |
| **Phần B — AI đánh dấu riêng** | `CV17_01_AI` | 1.115 | 25.413 | 33.280 | `𡏖, 𡑵, 𤏸, 𮩹` (RT=3) | 100% | 0 |
| **Phần B — AI đánh dấu riêng** | `CV17_02_AI` | 8 | 57 | 79 | Không | 100% | 0 |
| **Phần B — AI đánh dấu riêng** | `CV17_05_AI` | 75 | 2.342 | 2.770 | Không | 100% | 0 |
| **Cộng Phần B (`[AI_DICH_KHONG_CO_BAN_VIET]`)** | **3 tác phẩm** | **1.198** | **27.812** | **36.129** | **3 dòng RT OK** | **100%** | **0** |
| **TỔNG CỘNG TOÀN DỰ ÁN** | **5/5 tác phẩm** | **3.019** | **46.915** | **56.746** | **6 dòng RT OK** | **100%** | **0 (`0%`)** |
