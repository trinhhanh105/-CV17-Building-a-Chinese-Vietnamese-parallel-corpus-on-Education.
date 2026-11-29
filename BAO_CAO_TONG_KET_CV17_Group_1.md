# BÁO CÁO ĐỒ ÁN GIỮA KỲ — ĐỀ TÀI [CV17]

## BUILDING A CHINESE–VIETNAMESE PARALLEL CORPUS ON EDUCATION

* **Nhóm:** `Group_1` | **Lớp:** Nhập môn xử lý ngôn ngữ tự nhiên - 24CNTThuc1
* **Thành viên:** Trịnh Hạnh (`21127040`) — Nguyễn Thanh Nguyên (`24127468`)
* **GitHub:** [https://github.com/trinhhanh105/-CV17-Building-a-Chinese-Vietnamese-parallel-corpus-on-Education.](https://github.com/trinhhanh105/-CV17-Building-a-Chinese-Vietnamese-parallel-corpus-on-Education.)

---

## 1. GIỚI THIỆU

* **Mục tiêu:** Xây dựng kho ngữ liệu song ngữ Hán – Việt chất lượng cao về chủ đề Giáo dục và khoa bảng Việt Nam, phục vụ dịch máy Hán văn cổ – Việt, nhận dạng thực thể lịch sử và tra cứu văn hiến.
* **Bài toán được giao:** Trích xuất, làm sạch, chuẩn hóa và dóng hàng dữ liệu Hán – Việt từ bộ tư liệu PDF lịch sử đa dạng định dạng (PDF Text hiện đại, PDF Scan sách in trang đôi, PDF Scan mộc bản và bản thảo viết tay cột dọc), bảo đảm truy vết ngược tới từng trang gốc.
* **Phạm vi dữ liệu:** **05 tác phẩm** thư tịch khoa bảng và văn hiến cổ với tổng cộng **835 trang PDF** (`CV17_01` → `CV17_05`).
* **Kết quả mong đợi:** (1) Tỷ lệ lỗi dóng hàng (*Omission*, *Addition*, *Missing*) **≤ 30%** (mục tiêu nội bộ **≤ 20%**, **0% lỗi kỹ thuật**); (2) **Tuyệt đối không dùng AI** dịch âm/dịch nghĩa khi sách đã có sẵn bản dịch tiếng Việt, chỉ tách tệp và đánh dấu riêng phần AI dịch âm – dịch nghĩa cho đoạn chữ Hán thiếu tiếng Việt; (3) Xuất đủ `03_text_sach/`, `04_dong_hang/` (`.tsv`, `.xlsx` chuẩn font `SimSun`/`SimSun-ExtB`), nhật ký xác minh và script kiểm định tự động.

---

## 2. DỮ LIỆU VÀ CÔNG CỤ SỬ DỤNG

### 2.1. Dữ liệu đầu vào và nguồn dữ liệu

| Mã         | Tên tác phẩm & Nguồn xuất xứ                                                              | Định dạng nguồn             | Trang | Đặc điểm ngôn ngữ & Phạm vi khai thác                                                                                                                                                 |
| :---------- | :---------------------------------------------------------------------------------------------- | :------------------------------ | :---: | :-------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `CV17_01` | *Quốc triều hương khoa lục* (Cao Xuân Dục; mộc bản BnF *Vietnamien A 72*, Gallica) | PDF Scan mộc bản cổ          |  110  | **100% đơn ngữ Hán cổ** viết dọc (Quyển thủ, Mục lục 38 khoa, Quyển 1 Cử nhân 1807–1831) → tách riêng AI dịch âm & nghĩa.                                          |
| `CV17_02` | *Từ Liêm đại khoa lục* (NXB Thời đại, 2008)                                           | PDF Scan trang đôi (2 tr/PDF) |  30  | Song ngữ 3 tầng (*Hán*, *Phiên âm*, *Lược dịch*): 28 vị đại khoa + *Học vị Tiến sĩ* (tr. 10–55); 5 đoạn Hán thiếu dịch (gồm `#29`) tách sang tệp AI riêng. |
| `CV17_03` | *Khoa bảng Nghệ An – Hà Tĩnh – Quảng Bình*                                            | PDF Text (+ ảnh Hán nhúng)   |  154  | Cặp thực thể tên khoa bảng (chính & tên đổi) Phần I Đại khoa (`P047–132`) và Phần II Thi Hương (`P134–154`); tiểu sử đơn ngữ Việt.                                |
| `CV17_04` | *Sách khoa bảng Trung Nam Bộ*                                                              | PDF Text (+ ảnh Hán nhúng)   |  250  | Cặp thực thể tên khoa bảng Phần I Đại khoa (`P056–150`) và Phần II Thi Hương Bình Định, Thừa Thiên (`P158–250`).                                                       |
| `CV17_05` | *Tuyển tập thần tích Thăng Long – Hà Nội*                                             | PDF Scan (OCR Hán hỏng)       |  291  | 6/19 bài đủ cặp (40 tr Việt ↔ 111 tr Hán viết tay cột dọc: Bài 02, 07, 14, 15, 16, 18); 5 khối phụ lục/sắc phong/dị bản Hán (~22 tr) tách sang tệp AI riêng.             |

### 2.2. Công cụ, thư viện và mô hình sử dụng

* **Xử lý PDF & ảnh (`Python 3.11`):** `PyMuPDF (fitz)` để khảo sát lớp text, trích tọa độ và xuất ảnh 250–300 DPI; `Pillow (PIL)` để tách đôi trang khổ ngang (+1,5% biên gáy) và cắt ảnh phóng đại ký tự Hán dị thường.
* **Nhận dạng & bổ sung AI có kiểm soát:** Mô hình ngôn ngữ đa phương thức (Vision-LLM) để Vision-OCR ảnh mộc bản/bản thảo cột dọc (phải sang trái, trên xuống dưới) và chỉ sinh *Dịch âm* + *Dịch nghĩa* đánh dấu riêng cho các phần **không có bản dịch tiếng Việt**.
* **Chuẩn hóa, xuất dữ liệu & quản lý mã nguồn:** `openpyxl` (`SimSun`, `Times New Roman`, `CellRichText` với `SimSun-ExtB` cho ký tự Non-BMP), `csv`/`re`/`unicodedata` (chuẩn NFC, Sanity Check tự động), `Git` và `GitHub`.

---

## 3. QUY TRÌNH THỰC HIỆN

### 3.1. Tổng quan quy trình

> **Bước 1: Kiểm kê nguồn** → **Bước 2: Tách ảnh / Trích xuất & Vision-OCR** → **Bước 3: Chuẩn hóa & Dóng hàng bản dịch gốc (`0% AI`)** → **Bước 4: Tách tệp & đánh dấu riêng phần AI cho chữ Hán thiếu Việt** → **Bước 5: Kiểm định tự động & Đóng gói**

### 3.2. Các bước thực hiện chính

1. **Kiểm kê nguồn & lập nhật ký xác minh:** Xác định rõ trang nội dung, trang bìa/mở đầu, ảnh chụp trùng, trang in ngược và ranh giới song ngữ cho cả 5 tệp; ghi nhận mốc đầu – giữa – cuối vào `nhat_ky_xac_minh.xlsx/.md`, tuyệt đối bảo toàn PDF gốc trong `01_nguon/`.
2. **Trích xuất văn bản theo đặc thù nguồn:**
   * *PDF Text (`CV17_03`, `CV17_04`):* Trích cặp tên chính/tên đổi theo bố cục; cắt ảnh phóng đại toàn bộ **80 dị thường** (65 ảnh Hán nhúng + 15 lỗi font `ChuNomKhai`) ghép thành bảng đối chiếu để soi từng nét phục hồi đúng Unicode.
   * *PDF Scan trang đôi (`CV17_02`):* Cắt 28 trang đôi thành 56 ảnh 300 DPI, Vision-OCR 46 trang nội dung, loại bỏ *Phiên âm* và chú thích đơn ngữ, chỉ giữ *Nguyên văn Hán* ↔ *Lược dịch* (kèm 2 câu đối dịch trong *Bổ sung*).
   * *PDF Scan cột dọc (`CV17_05`, `CV17_01`):* Xuất ảnh 250–300 DPI, Vision-OCR cột dọc (bỏ nhãn gáy *bản tâm*, đặt tiểu chú hai cột trong `（...）`), hiệu đính 40 trang Việt ở `CV17_05` và đối chiếu kiểm tổng thí sinh từng khoa ở `CV17_01`.
3. **Chuẩn hóa và dóng hàng bản dịch gốc (`0% AI`):** Vế Hán viết liền không khoảng trắng, thêm dấu câu Văn ngôn chuẩn (`，。：「」（）`), sửa lỗi chế bản rõ ràng về phồn thể. Vế Việt sửa lỗi OCR nhưng giữ trung thực mặt chữ sách in gốc. Tách câu dài thành mệnh đề tối giản (1–1 / 1–2), gộp cặp kề khi bản dịch đảo vế để bảo toàn trình tự Hán, và loại bỏ ngoặc kép/ngoặc đơn lẻ cặp.
4. **Tách tệp và đánh dấu riêng phần AI:** Mọi đoạn Hán không có vế Việt (`CV17_01` và các phần thiếu dịch ở `CV17_02`, `CV17_05`) được xuất riêng sang `<MA>_parallel_AI.tsv/.xlsx` (sheet `AI_DICH_AM_NGHIA`, 5 cột: `Hán | Dịch âm (AI) | Dịch nghĩa (AI) | Nhãn đánh dấu | Nguồn / Trang gốc`, gắn nhãn `[AI_DICH_KHONG_CO_BAN_VIET]` tô nền vàng nhạt) và `03_text_sach/*_ai.txt`, không trộn vào tệp gốc.
5. **Kiểm định tự động (`verify_all_cv17.py`):** Kiểm tra 100% số dòng, số cột `TAB`, khoảng trắng trong Hán, cân bằng dấu ngoặc, khớp tuyệt đối `03_text_sach` = `.tsv` = `.xlsx` và RichText `SimSun-ExtB`.

---

## 4. KẾT QUẢ ĐẠT ĐƯỢC

### 4.1. Khối lượng dữ liệu đã xử lý

Hoàn tất **5/5 tác phẩm (835 trang PDF)** với **3.019 bản ghi** sạch lỗi kỹ thuật (**1.821 cặp bản dịch gốc `0% AI`** + **1.198 dòng AI đánh dấu riêng**):

| Mã             | Tên tác phẩm                                      |        Trang PDF        |    Bản dịch gốc (`0% AI`)    | AI đánh dấu riêng | Chữ Hán (CJK) |    Từ Việt    | Non-BMP (`SimSun-ExtB`)     |    Lỗi    |
| :-------------- | :--------------------------------------------------- | :---------------------: | :-------------------------------: | :-------------------: | :--------------: | :--------------: | :---------------------------- | :---------: |
| `CV17_01`     | *Quốc triều hương khoa lục*                   | 110 *(104 nội dung)* |               `0`               |    **1.115**    |      25.413      |      33.280      | `𡏖,𡑵,𤏸,𮩹` (3 dòng)     | **0** |
| `CV17_02`     | *Từ Liêm đại khoa lục*                        |  30 *(56 tr tách)*  | **208** *(205 duy nhất)* |      **8**      |      2.005      |      2.589      | Không                        | **0** |
| `CV17_03`     | *Khoa bảng Nghệ An – Hà Tĩnh – Quảng Bình* |           154           | **276** *(260 duy nhất)* |         `0`         |       786       |       786       | Không                        | **0** |
| `CV17_04`     | *Sách khoa bảng Trung Nam Bộ*                   |           250           | **588** *(564 duy nhất)* |         `0`         |      1.590      |      1.590      | `𥮏, 𧩡` (2 dòng)          | **0** |
| `CV17_05`     | *Tuyển tập thần tích Thăng Long – Hà Nội*  |           291           | **749** *(749 duy nhất)* |     **75**     |      17.121      |      18.501      | `𡑝` (1 dòng)              | **0** |
| **TỔNG** | **5/5 tác phẩm**                             |      **835**      |       **1.821 cặp**       | **1.198 dòng** | **46.915** | **56.746** | **6 dòng RichText OK** | **0** |

### 4.2. Các sản phẩm đầu ra đã tạo

* **Hồ sơ & mã nguồn tổng thể:** `BAO_CAO_TONG_KET_CV17_Group_1.md`, `nhat_ky_xac_minh.xlsx/.md`, `verify_all_cv17.py`, bộ script tái lập `extract_*.py` và `build_*.py` (tổng 496 tệp bàn giao trên GitHub, đã lọc tệp tạm qua `.gitignore`).
* **5 thư mục tác phẩm chuẩn 4 tầng (`CV17_01` → `CV17_05`):** Gồm `01_nguon/` (PDF gốc), `02_ocr_tho/` (ảnh PNG tách trang/crop dị thường, OCR thô, bảng kiểm duyệt `.csv`), `03_text_sach/` (`han.txt`, `viet.txt` cho bản gốc; `*_ai.txt` cho phần AI kèm `[PAGE_XXXX]`), và `04_dong_hang/` gồm bộ bản dịch gốc (`CV17_02..05_parallel.tsv/.xlsx`) tách biệt hoàn toàn với bộ AI đánh dấu riêng (`CV17_01/02/05_parallel_AI.tsv/.xlsx`).

### 4.3. Ví dụ minh họa kết quả

**A. Dữ liệu bản dịch gốc (`0% AI` — từ `*_parallel.tsv/.xlsx`):**

| Nguồn      | Cấp độ                       | Hán                                                           | Việt (nguyên văn sách gốc)                                                                                                                            |
| :---------- | :------------------------------ | :------------------------------------------------------------- | :--------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `CV17_04` | Thực thể *(Non-BMP)*        | `陳文𥮏`                                                     | Trần Văn Điển                                                                                                                                          |
| `CV17_02` | Câu (*Tô Hiến Thành*)     | `大定二年，申利反，憲誠進討之，擒利送京師。`                 | Năm Đại Định thứ hai (1141), tên Thân Lợi làm phản, ông được lệnh vua đem quân tiến đánh, bắt được Thân Lợi đưa về kinh sư. |
| `CV17_05` | Câu (*Bài 18, Nôm `𡑝`*) | `又有𡑝庵者，土阜可三畝餘，阜中有窩，窩中有突，是公祖塋也。` | Lại có mả am, gò đất đáng hơn ba mẫu, trong gò đất có một cái hang, trong hang có lỗ thủng đó là mồ mả của tổ ông.              |

**B. Dữ liệu AI đánh dấu riêng cho chữ Hán thiếu tiếng Việt (từ `*_parallel_AI.xlsx`):**

| Nguồn      | Hán                                                               | Dịch âm (AI)                                                                                                                                    | Dịch nghĩa (AI)                                                                                                                                                   | Nhãn đánh dấu               |
| :---------- | :----------------------------------------------------------------- | :------------------------------------------------------------------------------------------------------------------------------------------------ | :------------------------------------------------------------------------------------------------------------------------------------------------------------------ | :------------------------------ |
| `CV17_01` | `武登楊（青威裒書，官知府，探花范誠之祖；祖孫登科）。`           | Vũ Đăng Dương (Thanh Oai Bầu Thư, quan Tri phủ, Thám hoa Phạm Thành chi tổ; tổ tôn đăng khoa).                                    | Vũ Đăng Dương (người xã Bầu Thư huyện Thanh Oai, làm quan Tri phủ, ông nội của Thám hoa Phạm Thành; ông cháu cùng đỗ khoa bảng).           | `[AI_DICH_KHONG_CO_BAN_VIET]` |
| `CV17_05` | `敕本境城隍靈扶之神，向來護國庇民，稔著靈應，節蒙頒給贈敕留祀。` | Sắc Bản Cảnh Thành Hoàng Linh Phù chi thần, hướng lai hộ quốc tý dân, nẫm trứ linh ứng, tiết mông ban cấp tặng sắc lưu tự. | Sắc cho Bản Cảnh Thành Hoàng Linh Phù chi thần, xưa nay giúp nước che chở dân, linh ứng rõ rệt, nhiều lần được ban tặng sắc phong lưu thờ. | `[AI_DICH_KHONG_CO_BAN_VIET]` |

---

## 5. ĐÁNH GIÁ VÀ THẢO LUẬN

* **Cách đánh giá & Kết quả đánh giá:** Nhóm kết hợp (i) kiểm định kỹ thuật tự động toàn bộ 3.019 dòng bằng `verify_all_cv17.py` và (ii) kiểm tra thủ công đối chiếu ảnh gốc (soi 80/80 chữ Hán dị thường của `CV17_03/04`, kiểm tra tỷ lệ độ dài và trật tự câu trên toàn bộ `CV17_02` và 6/6 bài `CV17_05`, đối chiếu tổng thí sinh từng khoa ở `CV17_01`). **Kết quả:** `0 / 3.019` lỗi định dạng và sai lệch đa tệp; tỷ lệ lỗi dóng hàng thực tế xấp xỉ **0%** (vượt xa yêu cầu ≤ 30%); tuân thủ **100%** không dùng AI trên 1.821 cặp bản dịch gốc.
* **Những vấn đề gặp phải, nguyên nhân và cách xử lý:**
  1. *Chữ Hán nhúng ảnh bitmap & lỗi font cổ (`CV17_03`, `CV17_04`):* Do chế bản chèn ảnh nhỏ hoặc dùng font cũ (`VNI-Windows`, `ChuNomKhai`) cho chữ hiếm → khắc phục bằng cắt ảnh phóng đại soi từng nét phục hồi đúng Unicode và dùng `SimSun-ExtB` hiển thị ký tự Non-BMP (`𥮏`, `𧩡`).
  2. *Sách trang đôi, lỗi chế bản & đảo vế dịch (`CV17_02`):* Do scan 2 trang/PDF và lỗi đánh máy ở bản in 2008 (`纆→錄`, `形部→刑部`, lẫn 4 chữ giản thể, lỗi in tuổi `37` thay vì `30`, mục `#29` bị cắt) → tách đôi 300 DPI (+1,5% biên gáy), zoom 4 lần chuẩn hóa lỗi chế bản Hán, gộp 3 cặp đảo vế (`#17, #24, #25`), giữ nguyên mặt chữ bản Việt gốc và tách 5 đoạn thiếu dịch sang tệp AI riêng.
  3. *Lỗi in ấn của NXB & ghép nhiều văn bản khác nhau (`CV17_05`):* Lớp OCR Hán gốc bị hỏng; Bài 02 in ngược trang `P079→P071` và kèm 5 sắc phong; Bài 07 đóng ghép thêm văn tế Từ Đạo Hạnh và thần tích Đỗ Cảnh Thạc; Bài 14 khác dị bản cuối bài; Bài 16 in trùng lá `[4a]` (`P245=P246`) làm mất lá `[3b]`; Bài 18 bỏ không dịch bài bạt cuối → đảo lại chiều đọc Bài 02, loại đoạn Việt mất Hán ở Bài 16, tách 5 khối Hán chưa dịch sang tệp AI riêng và gán `SimSun-ExtB` cho chữ Nôm `𡑝`.
  4. *Tư liệu đơn ngữ Hán & ảnh chụp trùng (`CV17_01`):* Mộc bản BnF không có tiếng Việt, bị chụp lặp 3 trang (`P0046=P0045`, `P0059=P0058`, `P0087=P0086`), có dạng khắc giản lược `德`, 4 chữ Non-BMP và 2 chỗ khuất gáy (`□□`) → lọc bỏ 3 bìa và 3 ảnh trùng, Vision-OCR 104 trang duy nhất và xuất riêng sang tệp AI đánh dấu đầy đủ.

---

## 6. KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN

* **Những nội dung đã hoàn thành:** Xây dựng và kiểm định hoàn chỉnh kho ngữ liệu cho toàn bộ **05 tác phẩm (835 trang PDF)** với **3.019 bản ghi** (**1.821 cặp bản dịch gốc `0% AI`** + **1.198 dòng AI đánh dấu riêng**, **0 lỗi kỹ thuật**), đầy đủ nhật ký xác minh, bảng đối chiếu và mã nguồn tái lập trên GitHub.
* **Những hạn chế còn tồn tại:** Một số bản dịch in gốc còn chứa lỗi in/chênh số so với nguyên văn Hán (nhóm bảo lưu nguyên trạng để giữ trung thực tư liệu và ghi chú rõ trong `audit.csv`); phần AI dịch âm – dịch nghĩa của `CV17_01` tuy đã kiểm khớp cấu trúc và số lượng thí sinh nhưng vẫn cần chuyên gia Hán – Nôm rà soát sâu thêm các địa danh cổ hiếm nếu dùng cho xuất bản học thuật.
* **Hướng phát triển:** Bổ sung bản dịch tiếng Việt đã xuất bản của *Quốc triều hương khoa lục* (bản dịch Nguyễn Thúy Nga – Nguyễn Thị Lâm) để nâng cấp `CV17_01` lên tầng bản dịch gốc, đồng thời khai thác tập dữ liệu để tinh chỉnh mô hình dịch máy Hán văn cổ – Việt chuyên biệt cho lĩnh vực lịch sử giáo dục.
