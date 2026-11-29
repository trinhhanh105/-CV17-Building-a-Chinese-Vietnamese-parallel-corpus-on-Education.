# BÁO CÁO TỔNG KẾT ĐỒ ÁN GIỮA KỲ

## ĐỀ TÀI [CV17]: BUILDING A CHINESE–VIETNAMESE PARALLEL CORPUS ON EDUCATION

---

### THÔNG TIN NHÓM THỰC HIỆN

* **Nhóm:** `Group_1`
* **Lớp / Nhóm đăng ký:** `NLP_CLC_T5_2026`
* **Thành viên thực hiện:**
  1. **Trịnh Hạnh** — MSSV: `21127040`
  2. **Nguyễn Thanh Nguyên** — MSSV: `24127468`
* **Đề tài:** `[CV17]` Xây dựng kho ngữ liệu song ngữ Hán – Việt chủ đề Giáo dục (*Building a Chinese–Vietnamese parallel corpus on Education*)
* **Phạm vi dữ liệu nguồn:** 05 tác phẩm thư tịch khoa bảng và văn hiến giáo dục cổ (tổng cộng **835 trang PDF**)
* **Kho lưu trữ GitHub:** [https://github.com/trinhhanh105/-CV17-Building-a-Chinese-Vietnamese-parallel-corpus-on-Education.](https://github.com/trinhhanh105/-CV17-Building-a-Chinese-Vietnamese-parallel-corpus-on-Education.)

---

## 1. MỤC TIÊU VÀ YÊU CẦU CHẤT LƯỢNG CỦA ĐỀ TÀI

Đề tài hướng tới việc xây dựng một kho ngữ liệu song ngữ Hán – Việt có độ tin cậy cao phục vụ các bài toán Xử lý Ngôn ngữ Tự nhiên (dịch máy Hán – Việt cổ, nhận dạng thực thể lịch sử, tra cứu di sản khoa bảng – giáo dục). Bộ dữ liệu phải đáp ứng đồng thời các tiêu chuẩn nghiệm thu sau:

1. **Độ chính xác dóng hàng cao:** Tỷ lệ lỗi dịch/dóng hàng (thiếu dịch *Omission*, thêm thông tin *Addition*, thiếu dòng *Missing*) bắt buộc **≤ 30%** (nhóm đặt mục tiêu kiểm soát nội bộ **≤ 20%** và hướng tới **0% lỗi kỹ thuật**).
2. **Tuân thủ tuyệt đối nguyên tắc phân tách nguồn dịch:**
   * Đối với mọi tài liệu hoặc đoạn văn bản **đã có sẵn bản dịch tiếng Việt trong sách gốc**, tuyệt đối **không** dùng công cụ AI để dịch âm hay dịch nghĩa thay thế; giữ nguyên sự trung thực với văn bản dịch in gốc.
   * Đối với các tài liệu hoặc đoạn chữ Hán **không có vế tiếng Việt tương ứng**, thực hiện **tách tệp và đánh dấu riêng biệt**, sử dụng AI để bổ sung đầy đủ cả **dịch âm (phiên âm Hán – Việt)** và **dịch nghĩa tiếng Việt**, đảm bảo không trộn lẫn với dữ liệu bản dịch gốc.
3. **Chuẩn hóa cấu trúc lưu trữ và khả năng truy vết ngược:**
   * Mỗi tác phẩm được tổ chức thống nhất thành 4 thư mục: `01_nguon/` (bảo toàn PDF gốc), `02_ocr_tho/` (ảnh tách trang, OCR thô, bảng đối chiếu kiểm duyệt), `03_text_sach/` (văn bản sạch tách cột kèm thẻ mốc trang `[PAGE_XXXX]`), và `04_dong_hang/` (cặp tệp `.tsv` và `.xlsx` khớp nhau 100% từng dòng).
   * Đảm bảo hiển thị chính xác toàn bộ ký tự chữ Hán hiếm / chữ Nôm ngoài mặt phẳng cơ sở Unicode (Non-BMP) trong Excel bằng cơ chế `CellRichText` với font `SimSun-ExtB`.

---

## 2. QUY TRÌNH XỬ LÝ VÀ CÁC CHUẨN MỰC KỸ THUẬT ÁP DỤNG

Để giải quyết đồng thời 3 dạng nguồn PDF khác nhau (*PDF Text có chữ Hán nhúng ảnh*, *PDF Scan sách in hiện đại trang đôi*, và *PDF Scan mộc bản / bản thảo viết tay cột dọc*), nhóm xây dựng quy trình xử lý khép kín gồm 5 bước:

1. **Khảo sát & kiểm kê nguồn trực tiếp:** Kiểm tra lớp text, phát hiện trang bìa/trang trắng, trang chụp trùng, trang in ngược hoặc lỗi in ấn của nhà xuất bản; ghi nhận toàn bộ mốc đầu – giữa – cuối vào nhật ký xác minh (`nhat_ky_xac_minh.xlsx` và `nhat_ky_xac_minh.md`).
2. **Tách ảnh độ phân giải cao & trích xuất văn bản:**
   * Với PDF Text có chữ Hán nhúng bitmap hoặc lỗi font cổ: cắt ảnh phóng đại từng ký tự dị thường để đối chiếu soi từng nét và phục hồi chính xác mã Unicode.
   * Với PDF Scan trang đôi: tách đôi trang trái/phải ở độ phân giải 300 DPI kèm biên gáy dự phòng 1,5% để không mất chữ vùng gáy.
   * Với PDF Scan chữ Hán viết tay/mộc bản cột dọc: xuất ảnh 250–300 DPI, thực hiện Vision-OCR theo đúng chiều đọc thư tịch cổ Á Đông (cột dọc từ phải sang trái, từ trên xuống dưới), bỏ qua nhãn gáy trang (*bản tâm*) và đưa các dòng tiểu chú hai cột (*song hành tiểu tự*) vào trong ngoặc đơn toàn giác `（...）`.
3. **Chuẩn hóa văn bản Hán – Việt và chiến lược dóng hàng:**
   * **Vế chữ Hán:** Viết liền không khoảng trắng giữa các chữ Hán; bổ sung dấu câu Văn ngôn chuẩn (`，`, `。`, `：「」`, `（）`); chuẩn hóa các lỗi chế bản rõ ràng hoặc chữ giản thể lẫn tạp sang chính tự phồn thể đồng nhất.
   * **Vế tiếng Việt (bản dịch gốc):** Sửa lỗi nhận dạng OCR nhưng bảo lưu trung thực mặt chữ sách in gốc (không tự ý chỉnh sửa các dị biệt học thuật hay lỗi in của bản sách gốc, mà ghi chú minh bạch trong bảng kiểm duyệt `audit.csv`).
   * **Phân đoạn câu/mệnh đề:** Tách các câu ghép dài thành các mệnh đề hoàn chỉnh tối giản (quan hệ 1–1 hoặc 1–2); gộp cặp kề nhau khi bản dịch đảo trật tự hai vế để bảo toàn 100% trình tự nguyên bản chữ Hán; loại bỏ hoàn toàn dấu ngoặc kép/ngoặc đơn lẻ cặp trên mọi dòng.
4. **Cơ chế tách tệp và đánh dấu riêng cho dữ liệu AI dịch âm – dịch nghĩa:**
   * Giữ nguyên vẹn 100% các tệp bản dịch gốc (`<MA>_parallel.tsv`, `<MA>_parallel.xlsx` gồm 1 sheet `DONG_HANG`, 2 cột `Hán | Việt`, và `03_text_sach/han.txt`, `viet.txt`).
   * Với mọi khối chữ Hán không có bản dịch tiếng Việt, tách sang bộ tệp riêng (`<MA>_parallel_AI.tsv`, `<MA>_parallel_AI.xlsx` gồm 1 sheet `AI_DICH_AM_NGHIA` với 5 cột: `Hán | Dịch âm (AI) | Dịch nghĩa (AI) | Nhãn đánh dấu | Nguồn / Trang gốc`, gắn nhãn `[AI_DICH_KHONG_CO_BAN_VIET]` tô nền vàng nhạt; kèm riêng `han_ai.txt`, `phien_am_ai.txt`, `viet_ai.txt` trong `03_text_sach/`).
5. **Kiểm định tự động toàn dự án (Sanity Check):** Sử dụng script `verify_all_cv17.py` để kiểm tra chéo 100% số dòng, số ký tự `TAB`, khoảng trắng trong chữ Hán, cân bằng dấu ngoặc, khớp tuyệt đối từng ô giữa `03_text_sach/`, `.tsv`, `.xlsx` và xác minh định dạng `SimSun-ExtB` cho toàn bộ ký tự Non-BMP.

---

## 3. PHÂN TÍCH CHI TIẾT QUÁ TRÌNH XỬ LÝ TỪNG TÁC PHẨM

### 3.1. File 01 — `CV17_01`: *Quốc triều hương khoa lục* (110 trang PDF)

* **Đặc điểm nguồn:** Bản chụp mộc bản chữ Hán cổ (*Département des Manuscrits, Vietnamien A 72*, lưu trữ tại Thư viện Quốc gia Pháp BnF), 100% ảnh scan (0 trang text), **100% đơn ngữ chữ Hán cổ viết dọc không dấu câu (0 trang tiếng Việt)**.
* **Các vấn đề phát sinh & cách giải quyết cụ thể:**
  * *Lọc trang không chứa nội dung và ảnh chụp trùng:* Qua kiểm tra trực tiếp 110 trang ảnh 250 DPI, nhóm loại bỏ 3 trang bìa/giấy bồi (`P0001–P0003`) và phát hiện, lọc bỏ **3 trang bị chụp trùng từ nguồn Gallica** (`P0046` trùng `P0045`, `P0059` trùng `P0058`, `P0087` trùng `P0086`), giữ lại đúng **104 trang mộc bản duy nhất** (`P0004–P0110`).
  * *Xử lý trọn vẹn 3 khối cấu trúc thư tịch:*
    * **Quyển thủ (`P0004–P0038`):** Tựa của Hoàng Cao Khải, Tiểu dẫn của Cao Xuân Dục, *Thiên Nam khoa cử tổng luận*, *Thiên Nam tiền triều hương hội khoa thứ thí pháp lược biên* và 9 mục *Phàm lệ* — tách thành câu văn ngôn hoàn chỉnh, bảo lưu đầy đủ các chú thích đầu trang (*mi chú*) và nối liền mượt câu bị vắt trang `P0020–P0021`.
    * **Mục lục (`P0039–P0051`):** Niên biểu đủ 38 khoa thi Hương từ Gia Long Đinh Mão (1807) đến Thành Thái Tân Mão (1891) với tổng cộng 3.980 vị đỗ đạt — đối chiếu kiểm tổng từng trường thi cho mỗi khoa.
    * **Quyển 1 (`P0051–P0110`):** Danh sách Cử nhân từ khoa Gia Long 6 (1807) đến Minh Mệnh 12 (1831) — trình bày mỗi vị Cử nhân thành 1 bản ghi cấu trúc gọn gồm họ tên, quê quán, chức quan, ghi chú thân tộc và nhãn đầu trang (*Thế khoa*, *Huynh đệ đồng khoa*, *Phụ tử đăng khoa*, *Tổ tôn đăng khoa*); đối chiếu đủ số lượng Cử nhân theo từng trường thi.
  * *Xử lý đặc thù mộc bản và ký tự hiếm:* Chuẩn hóa dạng khắc giản lược 4 nét của chữ `德` tại 5 vị trí; gán định dạng RichText `SimSun-ExtB` cho 4 chữ Non-BMP (`𡏖`, `𡑵`, `𤏸`, `𮩹`); ghi nhận 2 vị trí bị khuất gáy sách bằng ký hiệu `□□`.
  * *Xử lý thiếu vế tiếng Việt:* Vì toàn tệp không có bản dịch Việt, toàn bộ 104 trang nội dung được tách vào bộ tệp AI đánh dấu riêng (`CV17_01_parallel_AI.tsv/.xlsx`) với đủ cột *Dịch âm (AI)*, *Dịch nghĩa (AI)* và nhãn `[AI_DICH_KHONG_CO_BAN_VIET]`.
* **Kết quả:** **0 cặp bản dịch gốc** | **1.115 dòng AI đánh dấu riêng** (`25.413` chữ Hán / `33.280` từ Việt), `0` lỗi kỹ thuật.

---

### 3.2. File 02 — `CV17_02`: *Từ Liêm đại khoa lục* (30 trang PDF / 56 trang sách tách đôi)

* **Đặc điểm nguồn:** Bản PDF scan sách khảo cứu – dịch thuật hiện đại (NXB Thời đại, 2008), mỗi trang PDF khổ ngang chứa 2 trang sách đối diện nhau. Cấu trúc mỗi nhân vật gồm 3 tầng: *Nguyên văn chữ Hán*, *Phiên âm* và *Lược dịch* (kèm *Bổ sung* / *Ghi chú*).
* **Các vấn đề phát sinh & cách giải quyết cụ thể:**
  * *Tách đôi trang ảnh và xác định chính xác phạm vi:* Cắt đôi 28 trang PDF khổ ngang thành 56 ảnh 300 DPI (cộng 1,5% biên gáy). Loại bỏ phần mở đầu đơn ngữ tiếng Việt (`PDF P0001–P0007`, trang sách `1–9`), giữ đúng 46 trang nội dung khoa bảng (`PDF P0008_L–P0030_R`, trang sách `10–55`) gồm **28 vị đại khoa đủ cặp (`#1 Tô Hiến Thành` → `#28 Nguyễn Trọng Oánh`)** và mục ***Học vị Tiến sĩ đời sau*** (`進士以下`).
  * *Lọc bỏ phần không phải bản dịch nghĩa:* Loại bỏ toàn bộ các khối *Phiên âm* và chú thích/bổ sung đơn ngữ; chỉ giữ 2 bản dịch câu đối trong phần *Bổ sung* của `#1 Tô Hiến Thành` và `#2 Đỗ Kính Tu` vì có câu đối chữ Hán đối ứng trong *Nguyên văn chữ Hán*.
  * *Chuẩn hóa lỗi chế bản Hán & bảo toàn trật tự:* Sau khi phóng đại 4 lần đối chiếu với *Phiên âm* và *Lược dịch*, chuẩn hóa lỗi in nhầm chữ `纆` thành `錄` tại 4 vị trí, sửa lỗi in `形部` thành `刑部` (`#27`), đưa 4 chữ giản thể lẫn tạp (`乱, 旧, 称, 迁`) về chính tự phồn thể (`亂, 舊, 稱, 遷`), và xác minh chính tự hai anh em Tiến sĩ làng Vân Canh là `李陳瑻` (Lý Trần Quán) và `李陳預` (Lý Trần Dự). Gộp 3 cặp có hai vế bị dịch giả đảo thứ tự (`#17 Nguyễn Minh Điền`, `#24 Nguyễn Vũ`, `#25 Đỗ Văn Hãng`) để giữ đúng 100% trình tự nguyên bản chữ Hán. Giữ nguyên mặt chữ bản dịch Việt in gốc (kèm 38 ghi chú chi tiết trong `CV17_02_extraction_audit.csv`).
  * *Xử lý các đoạn chữ Hán thiếu Lược dịch:* Tách riêng 5 đoạn chữ Hán không có *Lược dịch* (4 mẩu ngắn ở `#2, #10, #11, #26` và toàn bộ mục `#29 Nguyễn Khiêm Quang` bị cắt mất phần dịch ở cuối PDF) sang tệp đánh dấu riêng `CV17_02_parallel_AI.tsv/.xlsx` với đủ dịch âm và dịch nghĩa AI.
* **Kết quả:** **208 cặp bản dịch gốc (`0% AI`, 205 duy nhất)** + **8 dòng AI đánh dấu riêng** (`2.005` chữ Hán / `2.589` từ Việt), `0` lỗi kỹ thuật.

---

### 3.3. File 03 — `CV17_03`: *Khoa bảng Nghệ An – Hà Tĩnh – Quảng Bình* (154 trang PDF)

* **Đặc điểm nguồn:** PDF Text hiện đại gồm phần mở đầu (`P001–P043`, đơn ngữ Việt/Anh), Phần I Đại khoa (`P047–P132`) và Phần II Thi Hương trường Nghệ An (`P134–P154`). Mối quan hệ song ngữ nằm ở **cặp thực thể tên nhân vật khoa bảng (tên chính và tên đổi/tên cũ)**; phần tiểu sử là đơn ngữ tiếng Việt (không có chữ Hán đối ứng).
* **Các vấn đề phát sinh & cách giải quyết cụ thể:**
  * *Phục hồi 100% dị thường chữ Hán:* Phát hiện bìa sách dùng bảng mã VNI-Windows, có **30 chữ Hán bị nhúng dạng ảnh bitmap nhỏ**, **15 dòng lỗi font `ChuNomKhai`** và **3 trường hợp ngoại lệ đặc biệt** (`P055`, `P089`, và nét vector chữ `惠` ở `P136`). Nhóm cắt 45 ảnh crop phóng đại ghép thành 3 bảng đối chiếu (`review_sheet_01..03.png`), soi từng nét để phục hồi chuẩn xác 45/45 trường hợp (như `阮榘` P081, `胡士麻` P138, `黎士常` P139, `阮世傡` P142).
  * *Chuẩn hóa cặp thực thể:* Trích xuất đầy đủ cả tên chính (`254` cặp) và tên đổi/tên cũ (`22` cặp), viết liền không khoảng trắng ở vế Hán, bảo lưu đúng trình tự trang (gồm `260` cặp duy nhất và `16` trường hợp nhân vật đỗ cả Thi Hương lẫn Đại khoa xuất hiện hợp lệ ở hai phần). Không có đoạn chữ Hán nào thiếu tiếng Việt nên không phát sinh tệp AI.
* **Kết quả:** **276 cặp bản dịch gốc (`0% AI`)** | **0 dòng AI** (`786` chữ Hán / `786` từ Việt), `0` lỗi kỹ thuật.

---

### 3.4. File 04 — `CV17_04`: *Sách khoa bảng Trung Nam Bộ* (250 trang PDF)

* **Đặc điểm nguồn:** PDF Text tương đồng cấu trúc với File 03, gồm phần mở đầu (`P001–P047`), Phần I Đại khoa Trung & Nam Bộ (`P056–P150`) và Phần II Thi Hương trường Bình Định & Thừa Thiên (`P158–P250`).
* **Các vấn đề phát sinh & cách giải quyết cụ thể:**
  * *Phục hồi 35 ảnh chữ Hán nhúng và xử lý tên đổi vắt dòng:* Cắt 35 ảnh crop ghép thành 2 bảng đối chiếu (`review_sheet_01..02.png`), soi từng nét phục hồi 35/35 trường hợp (như `阮箖` P113, `尊室煔` P119); xử lý chuẩn xác 4 ngoại lệ tên đổi vắt dòng hoặc thiếu ngoặc tại `P205`, `P210`, `P228` và `P242` (`德成 ↔ Đức Thành`).
  * *Xử lý ký tự Unicode mở rộng (Non-BMP):* Gán định dạng `CellRichText` với font `SimSun-ExtB` cho 2 ký tự hiếm `𥮏` (`U+25B8F`, P159) và `𧩡` (`U+27A61`, P168) để đảm bảo hiển thị chuẩn trên Excel. Không có đoạn chữ Hán nào thiếu tiếng Việt nên không phát sinh tệp AI.
* **Kết quả:** **588 cặp bản dịch gốc (`0% AI`; `551` chính + `37` tên đổi; `564` duy nhất)** | **0 dòng AI** (`1.590` chữ Hán / `1.590` từ Việt), `0` lỗi kỹ thuật.

---

### 3.5. File 05 — `CV17_05`: *Tư liệu văn hiến Thăng Long – Hà Nội: Tuyển tập thần tích* (291 trang PDF)

* **Đặc điểm nguồn:** PDF scan tuyển tập 19 bài thần tích, trong đó lớp OCR chữ Hán sẵn có trong PDF bị hỏng hoàn toàn. Qua kiểm kê từng bài, chỉ có **6/19 bài có đầy đủ cả bản dịch tiếng Việt (40 trang) lẫn nguyên bản chữ Hán viết tay cột dọc (111 trang)**; 12 bài còn lại là đơn ngữ tiếng Việt và Bài 19 bị cắt ngay trang cuối `P291`.
* **Các vấn đề phát sinh & cách giải quyết cụ thể cho từng bài:**
  * **Bài 02 — Thôn Bài Lâm (`78` cặp gốc):** Nguyên bản chữ Hán bị nhà xuất bản in ngược từ trang cuối về trang đầu (`P079 → P071`) và kèm thêm 10 trang phiếu Quốc ngữ 1938 (`P062–070`) cùng 5 đạo sắc phong triều Nguyễn (`P080–089`) không có bản dịch Việt. Nhóm đảo lại đúng chiều đọc `P079 → P071` để dóng hàng 78 cặp gốc, đồng thời Vision-OCR 5 đạo sắc phong (`P080–089`: Khải Định 9, Duy Tân 3, Đồng Khánh 2, Tự Đức 33, Tự Đức 6) đưa vào tệp AI đánh dấu riêng (`15` dòng).
  * **Bài 07 — Xã Đa Phúc (`56` cặp gốc):** Chính văn thần tích Lữ Gia nằm ở `P116–120`; 5 trang cuối `P121–125` thực chất là 2 văn bản chữ Hán khác được đóng ghép trong cùng tập (bài văn tế Thiền sư Từ Đạo Hạnh do Phùng Khắc Khoan soạn + câu đối chùa Thiên Phúc, và thần tích Sứ quân Đỗ Cảnh Thạc) không có bản dịch Việt. Nhóm tách `P121–125` sang tệp AI đánh dấu riêng (`30` dòng).
  * **Bài 14 — Xã Giã Cát (`135` cặp gốc):** Bản dịch tiếng Việt và nguyên bản chữ Hán có 2 vùng dị bản ở cuối bài (`P188–189` và ngày hóa `P190–191`) không tương ứng ngữ nghĩa. Nhóm loại khỏi tập bản dịch gốc để tránh sai lệch dóng hàng và đưa toàn bộ 5 đoạn dị bản Hán này sang tệp AI đánh dấu riêng.
  * **Bài 15 — Thôn Giang Triều (`246` cặp gốc):** Gồm 2 bản thần tích (Bản 1 Lê Minh Thự `103` cặp + Bản 2 Nguyễn Hầu `143` cặp). Nhóm gộp cặp bị đảo vế (`#016+#017`) để bảo toàn trình tự nguyên bản Hán, đồng thời đưa phần lễ tục – lạc khoản cuối Bản 1 (`P212–214`), tiêu đề Bản 2 (`P215`) và 1 đạo quân bị dịch sót (`P223`) sang tệp AI đánh dấu riêng (`11` dòng).
  * **Bài 16 — Trại Giảng Võ (`196` cặp gốc):** Nhà xuất bản in trùng lá `[4a]` trên cả hai trang `P245` và `P246`, làm thất lạc hoàn toàn lá Hán `[3b]`. Nhóm xác minh trực tiếp qua ảnh 300 DPI, loại bỏ đoạn tiếng Việt tương ứng lá `[3b]` bị mất chữ Hán để tránh ghép sai; gộp 1 cặp vắt ranh giới câu (`#186+#187`) và giữ nguyên mặt chữ bản dịch in gốc.
  * **Bài 18 — Thôn Hậu Ái (`38` cặp gốc):** Phần chính văn dịch dừng ở giữa trang `P287`; toàn bộ bài bạt luận bình rất dài của Nguyễn Bá Đôn (`P287–290`) không được dịch sang tiếng Việt. Nhóm đưa 14 đoạn của bài bạt sang tệp AI đánh dấu riêng, và gán RichText `SimSun-ExtB` cho chữ Nôm Non-BMP `𡑝` (`U+2145D`, nghĩa là *đất/gò*) trong chính văn.
* **Kết quả:** **749 cặp bản dịch gốc (`0% AI`, 749/749 duy nhất)** + **75 dòng AI đánh dấu riêng** (`17.121` chữ Hán / `18.501` từ Việt), `0` lỗi kỹ thuật.

---

## 4. TỔNG HỢP SẢN LƯỢNG VÀ KẾT QUẢ KIỂM ĐỊNH TOÀN DỰ ÁN

Toàn bộ dữ liệu của 5 tác phẩm đã vượt qua kiểm định tự động bằng script `verify_all_cv17.py` với **0 lỗi kỹ thuật trên tổng số 3.019 bản ghi**:

| Mã tác phẩm        | Tên tác phẩm                                      |        Trang PDF        | Bản dịch gốc (`0% AI`) | AI đánh dấu riêng (Dịch âm + Nghĩa) | Tổng chữ Hán (CJK) | Tổng từ Việt | Non-BMP (`SimSun-ExtB`)     | Khớp `03_text_sach` = `.tsv` = `.xlsx` |   Lỗi kỹ thuật   |
| :-------------------- | :--------------------------------------------------- | :---------------------: | :-------------------------: | :----------------------------------------: | :-------------------: | :--------------: | :---------------------------- | :-------------------------------------------: | :------------------: |
| `CV17_01`           | *Quốc triều hương khoa lục*                   | 110 *(104 nội dung)* |         **0**         |              **1.115**              |        25.413        |      33.280      | `𡏖, 𡑵, 𤏸, 𮩹` (3 dòng)  |                     100%                     |     **0**     |
| `CV17_02`           | *Từ Liêm đại khoa lục*                        |  30 *(56 tr tách)*  |        **208**        |                **8**                |         2.005         |      2.589      | Không                        |                     100%                     |     **0**     |
| `CV17_03`           | *Khoa bảng Nghệ An – Hà Tĩnh – Quảng Bình* |           154           |        **276**        |                **0**                |          786          |       786       | Không                        |                     100%                     |     **0**     |
| `CV17_04`           | *Sách khoa bảng Trung Nam Bộ*                   |           250           |        **588**        |                **0**                |         1.590         |      1.590      | `𥮏`, `𧩡` (2 dòng)      |                     100%                     |     **0**     |
| `CV17_05`           | *Tuyển tập thần tích Thăng Long – Hà Nội*  |           291           |        **749**        |                **75**                |        17.121        |      18.501      | `𡑝` (1 dòng)              |                     100%                     |     **0**     |
| **TỔNG CỘNG** | **5/5 tác phẩm**                             |      **835**      |    **1.821 cặp**    |           **1.198 dòng**           |   **46.915**   | **56.746** | **6 dòng RichText OK** |                **100%**                | **0 (`0%`)** |

### Các tiêu chí kiểm định đã xác nhận đạt 100%

* **Độ sạch định dạng:** `0` dòng trống, `0` ký tự xuống dòng nội bộ, `0` khoảng trắng trong vế chữ Hán, `0` lỗi số lượng cột `TAB` (đúng 1 `TAB`/dòng với tệp gốc và 3 `TAB`/dòng với tệp AI), `0` dấu ngoặc kép hoặc ngoặc đơn lẻ cặp.
* **Tính đồng nhất đa tệp:** 100% nội dung các tệp trong `03_text_sach/` khớp từng dòng với `.tsv` và `.xlsx` trong `04_dong_hang/`.
* **Tính tuân thủ quy định nguồn dịch:** `0%` can thiệp AI trên toàn bộ **1.821 cặp bản dịch gốc**; `100%` các đoạn chữ Hán không có tiếng Việt (**1.198 dòng**) đều được tách tệp riêng, gắn nhãn `[AI_DICH_KHONG_CO_BAN_VIET]` và cung cấp đầy đủ cả *Dịch âm (AI)* lẫn *Dịch nghĩa (AI)*.

---

## 5. CẤU TRÚC THƯ MỤC VÀ SẢN PHẨM BÀN GIAO

Toàn bộ mã nguồn, dữ liệu song ngữ và hồ sơ kiểm định được lưu trữ công khai tại GitHub: [https://github.com/trinhhanh105/-CV17-Building-a-Chinese-Vietnamese-parallel-corpus-on-Education.](https://github.com/trinhhanh105/-CV17-Building-a-Chinese-Vietnamese-parallel-corpus-on-Education.)

```text
Lab01/
├── BAO_CAO_TONG_KET_CV17_Group_1.md                 # Báo cáo tổng kết nộp giảng viên
├── nhat_ky_xac_minh.xlsx / nhat_ky_xac_minh.md      # Nhật ký xác minh chi tiết 5 tác phẩm
├── verify_all_cv17.py                               # Script kiểm định tự động toàn dự án
├── extract_*.py / build_*.py                        # Bộ script tái lập 100% quy trình xử lý
│
├── CV17_01_QuocTrieuHuongKhoaLuc_0001-0110/
│   ├── 01_nguon/                                    # PDF mộc bản gốc (110 trang)
│   ├── 02_ocr_tho/                                  # 110 ảnh PNG, f1_ocr_raw.txt, audit CSV, biên bản
│   ├── 03_text_sach/                                # han_ai.txt, phien_am_ai.txt, viet_ai.txt
│   └── 04_dong_hang/                                # CV17_01_parallel_AI.tsv / .xlsx (1.115 dòng)
│
├── CV17_02_TuLiemDaiKhoaLuc_0001-0030/
│   ├── 01_nguon/                                    # PDF gốc (30 trang)
│   ├── 02_ocr_tho/                                  # 56 ảnh tách đôi, f2_ocr_raw.txt, audit CSV
│   ├── 03_text_sach/                                # han.txt, viet.txt (gốc) + *_ai.txt (AI)
│   └── 04_dong_hang/                                # CV17_02_parallel (.tsv/.xlsx: 208) + _AI (8)
│
├── CV17_03_KhoaBangNgheAnHaTinhQuangBinh_0001-0154/
│   ├── 01_nguon/                                    # PDF gốc (154 trang)
│   ├── 02_ocr_tho/                                  # 45 ảnh crop dị thường, 3 review sheet, audit CSV
│   ├── 03_text_sach/                                # han.txt, viet.txt
│   └── 04_dong_hang/                                # CV17_03_parallel.tsv / .xlsx (276 cặp)
│
├── CV17_04_SachKhoaBangTrungNamBo_0001-0250/
│   ├── 01_nguon/                                    # PDF gốc (250 trang)
│   ├── 02_ocr_tho/                                  # 35 ảnh crop dị thường, 2 review sheet, audit CSV
│   ├── 03_text_sach/                                # han.txt, viet.txt
│   └── 04_dong_hang/                                # CV17_04_parallel.tsv / .xlsx (588 cặp)
│
└── CV17_05_TuLieuVanHienThangLongHaNoiTuyenTapThanTich_0001-0291/
    ├── 01_nguon/                                    # PDF gốc (291 trang)
    ├── 02_ocr_tho/                                  # 6 thư mục bài (151 ảnh 300 DPI, OCR thô, CSV)
    ├── 03_text_sach/                                # han.txt, viet.txt (gốc) + *_ai.txt (AI)
    └── 04_dong_hang/                                # CV17_05_parallel (.tsv/.xlsx: 749) + _AI (75)
```

---

## 6. ĐÁNH GIÁ HẠN CHẾ VÀ HƯỚNG PHÁT TRIỂN

* **Hạn chế khách quan từ tư liệu gốc:**
  * Một số sách in hiện đại còn tồn tại lỗi in/chênh lệch niên đại hoặc con số giữa nguyên văn chữ Hán và bản dịch tiếng Việt (như lỗi in tuổi, tên sông, năm dương lịch trong *Từ Liêm đại khoa lục*, hay lỗi nhà xuất bản in trùng lá `[4a]` mất lá `[3b]` ở Bài 16 *Tuyển tập thần tích*). Nhóm chọn hướng bảo lưu trung thực mặt chữ sách in và chú thích đầy đủ trong bảng kiểm duyệt để phục vụ nghiên cứu đối chiếu văn bản học.
  * Phần dữ liệu đánh dấu riêng `[AI_DICH_KHONG_CO_BAN_VIET]` (đặc biệt 1.115 dòng mộc bản *Quốc triều hương khoa lục*) đạt độ chính xác cao ở mức dịch âm/dịch nghĩa tự động, song vẫn nên được chuyên gia Hán – Nôm hiệu đính thêm đối với các địa danh cổ ít gặp nếu đưa vào xuất bản học thuật.
* **Hướng phát triển tiếp theo:**
  * Bổ sung bản dịch tiếng Việt đã xuất bản của *Quốc triều hương khoa lục* (bản dịch Nguyễn Thúy Nga – Nguyễn Thị Lâm) để đối chiếu nâng cấp bộ `CV17_01` từ tầng AI bổ sung sang tầng bản dịch gốc.
  * Khai thác kho dữ liệu **1.821 cặp bản dịch gốc** và **1.198 dòng AI đánh dấu riêng** để tinh chỉnh (fine-tune) mô hình dịch máy Hán văn cổ – Việt chuyên biệt cho lĩnh vực lịch sử giáo dục và khoa bảng Việt Nam.
