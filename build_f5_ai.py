"""
Build marked AI supplement for CV17_05 (Tuyển tập thần tích Thăng Long - Hà Nội) — tách tệp và đánh dấu riêng phần AI dịch âm/dịch nghĩa.
Covers ONLY the Han blocks/appendices that have NO Vietnamese translation in the source book:
  - Bài 02: P0080-P0089 (5 đạo sắc phong triều Nguyễn)
  - Bài 07: P0121-P0125 (Văn tế Từ Đạo Hạnh của Phùng Khắc Khoan + Thần tích Đỗ Cảnh Thạc)
  - Bài 14: P0188-P0191 (Các đoạn dị bản không khớp bản dịch Việt)
  - Bài 15: P0212-P0215, P0223 (Phần cuối Bản 1, tiêu đề Bản 2, đạo quân 1 chưa dịch)
  - Bài 18: P0287-P0290 (Bài bạt luận bình của Nguyễn Bá Đôn cuối thần tích Hậu Ái)
Strictly separated from CV17_05_parallel.tsv/.xlsx (749 human-translated pairs untouched).
"""
from pathlib import Path
from build_f2_ai import export_ai_dataset

BASE_DIR = Path("CV17_05_TuLieuVanHienThangLongHaNoiTuyenTapThanTich_0001-0291")
OUT_HAN = BASE_DIR / "03_text_sach/han_ai.txt"
OUT_PA = BASE_DIR / "03_text_sach/phien_am_ai.txt"
OUT_VIET = BASE_DIR / "03_text_sach/viet_ai.txt"
OUT_TSV = BASE_DIR / "04_dong_hang/CV17_05_parallel_AI.tsv"
OUT_XLSX = BASE_DIR / "04_dong_hang/CV17_05_parallel_AI.xlsx"

# (han_page, han, phien_am, dich_nghia, source_note)
AI_RECORDS = [
    # ==================== BÀI 02: 5 ĐẠO SẮC PHONG TRIỀU NGUYỄN (P0080-P0089) ====================
    (
        "P0081",
        "敕河東省應和府排林社下村從前奉事原贈靈扶翊保中興本境城隍明惠古公尊神，護國庇民，稔著靈應，節蒙頒給敕封準許奉事。",
        "Sắc Hà Đông tỉnh Ứng Hòa phủ Bài Lâm xã Hạ thôn tòng tiền phụng sự nguyên tặng Linh Phù Dực Bảo Trung Hưng Bản Cảnh Thành Hoàng Minh Huệ Cổ Công tôn thần, hộ quốc tý dân, nẫm trứ linh ứng, tiết mông ban cấp sắc phong chuẩn hứa phụng sự.",
        "Sắc cho thôn Hạ, xã Bài Lâm, phủ Ứng Hòa, tỉnh Hà Đông từ trước phụng thờ vị tôn thần nguyên được tặng phong là Linh Phù Dực Bảo Trung Hưng Bản Cảnh Thành Hoàng Minh Huệ Cổ Công, đã giúp nước che chở dân, linh ứng rõ rệt, nhiều lần được ban sắc phong chuẩn cho phụng thờ.",
        "Bài 02 — P0081-P0080 (Sắc phong Khải Định 9, không có bản dịch Việt)"
    ),
    (
        "P0081",
        "肆今正值朕四旬大慶節，經頒寶詔覃恩，禮隆登秩，著加贈敦凝尊神，特準奉事，用誌國慶而申祀典。欽哉！",
        "Tứ kim chính trị trẫm tứ tuần đại khánh tiết, kinh ban bảo chiếu đàm ân, lễ long đăng trật, trước gia tặng Đôn Ngưng tôn thần, đặc chuẩn phụng sự, dụng chí quốc khánh nhi thân tự điển. Khâm tai!",
        "Nay nhân dịp lễ đại khánh tứ tuần của trẫm, đã ban chiếu báu rộng mở ân trạch, long trọng gia tăng bậc lễ, bèn gia tặng là Đôn Ngưng tôn thần, đặc chuẩn cho phụng thờ, để ghi dấu ngày vui lớn của nước nhà và tỏ rõ điển lễ tế tự. Kính thay!",
        "Bài 02 — P0081-P0080 (Sắc phong Khải Định 9)"
    ),
    (
        "P0080",
        "啟定玖年柒月貳拾五日。",
        "Khải Định cửu niên thất nguyệt nhị thập ngũ nhật.",
        "Ngày 25 tháng 7 năm Khải Định thứ 9 (1924).",
        "Bài 02 — P0080 (Niên đại sắc phong Khải Định 9)"
    ),
    (
        "P0083",
        "敕旨河東省山朗縣排林社上下二村從前奉事建義秉忠扶正蜚英顯烈卓翊保中興東海段上等神、翊保中興靈扶本境城隍之神，節經頒給敕封準其奉事。",
        "Sắc chỉ Hà Đông tỉnh Sơn Lãng huyện Bài Lâm xã Thượng Hạ nhị thôn tòng tiền phụng sự Kiến Nghĩa Bỉnh Trung Phù Chính Phi Anh Hiển Liệt Trác Dực Bảo Trung Hưng Đông Hải Đoàn thượng đẳng thần, Dực Bảo Trung Hưng Linh Phù Bản Cảnh Thành Hoàng chi thần, tiết kinh ban cấp sắc phong chuẩn kỳ phụng sự.",
        "Sắc chỉ cho hai thôn Thượng và Hạ, xã Bài Lâm, huyện Sơn Lãng, tỉnh Hà Đông từ trước phụng thờ vị thượng đẳng thần Kiến Nghĩa Bỉnh Trung Phù Chính Phi Anh Hiển Liệt Trác Dực Bảo Trung Hưng Đông Hải Đoàn và vị Dực Bảo Trung Hưng Linh Phù Bản Cảnh Thành Hoàng chi thần, nhiều lần đã được ban sắc phong chuẩn cho phụng thờ.",
        "Bài 02 — P0083-P0082 (Sắc phong Duy Tân 3, không có bản dịch Việt)"
    ),
    (
        "P0083",
        "維新元年晉光大禮，經頒寶詔覃恩，禮隆登秩，特準依舊奉事，用誌國慶而申祀典。欽哉！",
        "Duy Tân nguyên niên Tấn quang đại lễ, kinh ban bảo chiếu đàm ân, lễ long đăng trật, đặc chuẩn y cựu phụng sự, dụng chí quốc khánh nhi thân tự điển. Khâm tai!",
        "Nhân đại lễ Tấn quang năm Duy Tân thứ nhất, đã ban chiếu báu rộng mở ân trạch, long trọng gia tăng bậc lễ, đặc chuẩn cho phụng thờ như cũ, để ghi dấu ngày vui lớn của nước nhà và tỏ rõ điển lễ tế tự. Kính thay!",
        "Bài 02 — P0083-P0082 (Sắc phong Duy Tân 3)"
    ),
    (
        "P0082",
        "維新叁年捌月拾壹日。",
        "Duy Tân tam niên bát nguyệt thập nhất nhật.",
        "Ngày 11 tháng 8 năm Duy Tân thứ 3 (1909).",
        "Bài 02 — P0082 (Niên đại sắc phong Duy Tân 3)"
    ),
    (
        "P0085",
        "敕本境城隍靈扶之神，向來護國庇民，稔著靈應，節蒙頒給贈敕留祀。",
        "Sắc Bản Cảnh Thành Hoàng Linh Phù chi thần, hướng lai hộ quốc tý dân, nẫm trứ linh ứng, tiết mông ban cấp tặng sắc lưu tự.",
        "Sắc cho Bản Cảnh Thành Hoàng Linh Phù chi thần, xưa nay giúp nước che chở dân, linh ứng rõ rệt, nhiều lần được ban tặng sắc phong lưu thờ.",
        "Bài 02 — P0085-P0084 (Sắc phong Đồng Khánh 2, không có bản dịch Việt)"
    ),
    (
        "P0085",
        "肆今丕膺耿命，緬念神庥，可加贈翊中興之神，仍準許美德道懷安縣排林社下隣依舊奉事，神其相佑保我黎民。欽哉！",
        "Tứ kim phi ưng cảnh mệnh, miễn niệm thần hưu, khả gia tặng Dực Trung Hưng chi thần, nhưng chuẩn hứa Mỹ Đức đạo Hoài An huyện Bài Lâm xã Hạ Lân y cựu phụng sự, thần kỳ tương hữu bảo ngã lê dân. Khâm tai!",
        "Nay trẫm nối nhận mệnh lớn sáng suốt, hằng nhớ ân đức của thần, gia tặng làm Dực Trung Hưng chi thần, vẫn chuẩn cho lân Hạ, xã Bài Lâm, huyện Hoài An, đạo Mỹ Đức phụng thờ như cũ; thần hãy giúp rập bảo hộ lê dân ta. Kính thay!",
        "Bài 02 — P0085-P0084 (Sắc phong Đồng Khánh 2)"
    ),
    (
        "P0084",
        "同慶貳年柒月初壹日。",
        "Đồng Khánh nhị niên thất nguyệt sơ nhất nhật.",
        "Ngày mồng 1 tháng 7 năm Đồng Khánh thứ 2 (1887).",
        "Bài 02 — P0084 (Niên đại sắc phong Đồng Khánh 2)"
    ),
    (
        "P0087",
        "敕旨美德道懷安縣排林社下隣從前奉事本境城隍靈扶之神，節經頒給敕封準其奉事。",
        "Sắc chỉ Mỹ Đức đạo Hoài An huyện Bài Lâm xã Hạ Lân tòng tiền phụng sự Bản Cảnh Thành Hoàng Linh Phù chi thần, tiết kinh ban cấp sắc phong chuẩn kỳ phụng sự.",
        "Sắc chỉ cho lân Hạ, xã Bài Lâm, huyện Hoài An, đạo Mỹ Đức từ trước phụng thờ Bản Cảnh Thành Hoàng Linh Phù chi thần, nhiều lần đã được ban sắc phong chuẩn cho phụng thờ.",
        "Bài 02 — P0087-P0086 (Sắc phong Tự Đức 33, không có bản dịch Việt)"
    ),
    (
        "P0087",
        "嗣德三十一年正值朕五旬大慶節，經頒寶詔覃恩，禮隆登秩，特準許依舊奉事，用誌國慶而伸祀典。欽哉！",
        "Tự Đức tam thập nhất niên chính trị trẫm ngũ tuần đại khánh tiết, kinh ban bảo chiếu đàm ân, lễ long đăng trật, đặc chuẩn hứa y cựu phụng sự, dụng chí quốc khánh nhi thân tự điển. Khâm tai!",
        "Năm Tự Đức thứ 31 nhân dịp đại khánh ngũ tuần của trẫm, đã ban chiếu báu rộng mở ân trạch, long trọng gia tăng bậc lễ, đặc chuẩn cho phụng thờ như cũ, để ghi dấu ngày vui lớn của nước nhà và tỏ rõ điển lễ tế tự. Kính thay!",
        "Bài 02 — P0087-P0086 (Sắc phong Tự Đức 33)"
    ),
    (
        "P0086",
        "嗣德叁拾叁年拾壹月貳拾肆日。",
        "Tự Đức tam thập tam niên thập nhất nguyệt nhị thập tứ nhật.",
        "Ngày 24 tháng 11 năm Tự Đức thứ 33 (1880).",
        "Bài 02 — P0086 (Niên đại sắc phong Tự Đức 33)"
    ),
    (
        "P0089",
        "敕河內省懷安縣排林社下鄰原祀神號，未有預封。",
        "Sắc Hà Nội tỉnh Hoài An huyện Bài Lâm xã Hạ Lân nguyên tự thần hiệu, vị hữu dự phong.",
        "Sắc cho lân Hạ, xã Bài Lâm, huyện Hoài An, tỉnh Hà Nội, vị thần vốn được phụng thờ từ trước nhưng chưa được dự phong.",
        "Bài 02 — P0089-P0088 (Sắc phong Tự Đức 6, không có bản dịch Việt)"
    ),
    (
        "P0089",
        "肆今丕膺耿命，覃布恩霈，特準給予城隍之神敕文一道，贈為本境城隍靈扶之神，仍準許該鄰依舊奉事，神其相佑保我黎民。欽哉！",
        "Tứ kim phi ưng cảnh mệnh, đàm bố ân phái, đặc chuẩn cấp dữ Thành Hoàng chi thần sắc văn nhất đạo, tặng vi Bản Cảnh Thành Hoàng Linh Phù chi thần, nhưng chuẩn hứa cai lân y cựu phụng sự, thần kỳ tương hữu bảo ngã lê dân. Khâm tai!",
        "Nay trẫm nối nhận mệnh lớn sáng suốt, rộng ban ơn nhuần, đặc chuẩn ban cho một đạo sắc văn thần Thành hoàng, tặng phong là Bản Cảnh Thành Hoàng Linh Phù chi thần, vẫn chuẩn cho lân ấy phụng thờ như cũ; thần hãy giúp rập bảo hộ lê dân ta. Kính thay!",
        "Bài 02 — P0089-P0088 (Sắc phong Tự Đức 6)"
    ),
    (
        "P0088",
        "嗣德陸年正月拾肆日。",
        "Tự Đức lục niên chính nguyệt thập tứ nhật.",
        "Ngày 14 tháng Giêng năm Tự Đức thứ 6 (1853).",
        "Bài 02 — P0088 (Niên đại sắc phong Tự Đức 6)"
    ),

    # ==================== BÀI 07: VĂN TẾ TỪ ĐẠO HẠNH & THẦN TÍCH ĐỖ CẢNH THẠC (P0121-P0125) ====================
    (
        "P0121",
        "聖王真一炎精，玄機瀲灩，降生應昌期於南國，稟最靈最秀之資；往學求妙術於西天，具乃聖乃神之體。",
        "Thánh vương chân nhất Viêm tinh, huyền cơ liễm diễm, giáng sinh ứng xương kỳ ư Nam quốc, bẩm tối linh tối tú chi tư; vãng học cầu diệu thuật ư Tây Thiên, cụ nãi thánh nãi thần chi thể.",
        "Đức Thánh vương vốn là tinh khí thuần nhất phương Nam, cơ mầu rực rỡ; giáng sinh đúng kỳ thịnh vượng ở nước Nam, bẩm thụ tư chất linh thiêng tú khí bậc nhất; sang Tây Thiên cầu học diệu thuật, vẹn toàn thể chất bậc thánh bậc thần.",
        "Bài 07 — P0121 (Văn tế Thiền sư Từ Đạo Hạnh, không có bản dịch Việt)"
    ),
    (
        "P0121",
        "修煉完香火三生，變化運神通六智；捨妄臨真登覺岸，擁慈雲而涉海過山。",
        "Tu luyện hoàn hương hỏa tam sinh, biến hóa vận thần thông lục trí; xả vọng lâm chân đăng giác ngạn, ủng từ vân nhi thiệp hải quá sơn.",
        "Tu luyện trọn vẹn nhân duyên hương hỏa ba kiếp, biến hóa vận dụng sáu phép thần thông trí tuệ; bỏ vọng về chân bước lên bờ giác, nương mây lành mà vượt biển qua non.",
        "Bài 07 — P0121 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0121",
        "超凡入聖轉神樞，依日月而騰空覆水；包藏宇宙一壺，伸縮江山萬里。",
        "Siêu phàm nhập thánh chuyển thần xu, y nhật nguyệt nhi đằng không phúc thủy; bao tàng vũ trụ nhất hồ, thân súc giang sơn vạn lý.",
        "Vượt phàm vào thánh xoay chuyển cơ thần, nương nhật nguyệt mà bay lên không trung lật cả mặt nước; thu cả vũ trụ vào trong một bầu, co duỗi non sông muôn dặm.",
        "Bài 07 — P0121 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0121",
        "三尊伏應隨心，叩威光默透青空；四鎮王來候法輪，變現愈彰靈異。",
        "Tam Tôn phục ứng tùy tâm, khấu uy quang mặc thấu thanh không; Tứ trấn vương lai hậu pháp luân, biến hiện dũ chương linh dị.",
        "Tam Tôn thuận ứng theo lòng, ánh uy linh lặng lẽ thấu tận trời xanh; Tứ trấn Thiên vương đến chầu bánh xe pháp, biến hiện càng rạng rỡ linh dị.",
        "Bài 07 — P0121 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0121",
        "蘇水逆流錦杖，奪鬼神出沒之機；柴山向擲石盤，先天地化生之理。",
        "Tô thủy nghịch lưu cẩm trượng, đoạt quỷ thần xuất một chi cơ; Sài Sơn hướng trịch thạch bàn, tiên thiên địa hóa sinh chi lý.",
        "Gậy tích trượng trôi ngược dòng sông Tô, đoạt lấy cơ biến xuất hiện ẩn tàng của quỷ thần; bàn đá ném về hướng núi Sài, thấu trước lẽ hóa sinh của trời đất.",
        "Bài 07 — P0121 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0121",
        "甬水現成玉相，龍威乘十八子王；靈臺起證金身，室位儼廿三天帝。",
        "Dũng thủy hiện thành ngọc tướng, long uy thừa thập bát tử vương; Linh đài khởi chứng kim thân, thất vị nghiễm nhập tam thiên đế.",
        "Dòng nước hiện thành tướng ngọc, uy rồng kế vị bậc vua họ Lý; đài thiêng chứng đắc thân vàng, ngôi báu uy nghiêm tựa vị thiên đế cõi trời thứ hai mươi ba.",
        "Bài 07 — P0121 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0121",
        "仰得道是仙是佛，彼岸登兄弟有三；獨然而聖而神，禪籙宛古今無二。",
        "Ngưỡng đắc đạo thị tiên thị Phật, bỉ ngạn đăng huynh đệ hữu tam; độc nhiên nhi thánh nhi thần, thiền lục uyển cổ kim vô nhị.",
        "Ngưỡng mộ bậc đắc đạo vừa là tiên vừa là Phật, ba anh em cùng bước lên bờ giác; riêng bậc vừa là thánh vừa là thần, trong sổ thiền cổ kim chưa từng có hai.",
        "Bài 07 — P0121 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0121-P0122",
        "長聲英長播於炎邦，靈跡永垂於酋社。",
        "Trường thanh anh trường bá ư Viêm bang, linh tích vĩnh thùy ư tù xã.",
        "Tiếng thơm anh linh mãi truyền khắp nước Nam, dấu thiêng lưu truyền vĩnh viễn nơi bản xã.",
        "Bài 07 — P0121-P0122 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0122",
        "儼若有孚顯若神，必通必應之機；格思何可度思，遂所願所求之志。",
        "Nghiễm nhược hữu phu hiển nhược thần, tất thông tất ứng chi cơ; cách tư hà khả đạc tư, toại sở nguyện sở cầu chi chí.",
        "Uy nghiêm chân thành hiển hách như thần, cơ cảm ứng tất thông tất ứng; sự cảm cách nào ai lường hết được, làm thỏa lòng điều ước nguyện cầu xin.",
        "Bài 07 — P0122 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0122",
        "最靈高百聖之名，崇奉享四辰之禮。",
        "Tối linh cao bách thánh chi danh, sùng phụng hưởng tứ thần chi lễ.",
        "Linh thiêng bậc nhất vượt lên danh tiếng trăm vị thánh, được tôn thờ hưởng lễ tế bốn mùa.",
        "Bài 07 — P0122 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0122",
        "歲云邁適丁春節，正化登天主之佳辰；禮載陳胥奏雲箋，表傳誦聖功之美意。",
        "Tuế vân mại thích đinh xuân tiết, chính hóa đăng thiên chủ chi giai thần; lễ tái trần tư tấu vân tiên, biểu truyền tụng thánh công chi mỹ ý.",
        "Năm tháng chuyển vần vừa gặp tiết xuân, đúng ngày lành thánh hóa lên cõi trời; lễ vật bày biện cùng dâng sớ mây, bày tỏ tấm lòng ca ngợi công đức thánh thần.",
        "Bài 07 — P0122 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0122",
        "丹誠仰達於青霄，玄貺祈臻於皂隸。",
        "Đan thành ngưỡng đạt ư thanh tiêu, huyền huống kỳ trăn ư tạo lệ.",
        "Tấm lòng son ngưỡng vọng thấu lên tầng mây xanh, cầu mong ân huệ huyền diệu ban xuống cho hàng thứ dân.",
        "Bài 07 — P0122 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0122",
        "閭里春臺壽域，萬戶陶康阜之庥；國家磐石泰山，億載衍靈長之治。",
        "Lư lý xuân đài thọ vực, vạn hộ đào khang phụ chi hưu; quốc gia bàn thạch Thái Sơn, ức tải diễn linh trường chi trị.",
        "Xóm làng vui cảnh xuân đài cõi thọ, muôn nhà đượm hưởng phúc lành ấm no; đất nước vững bền như bàn thạch núi Thái, muôn đời nối dài nền thịnh trị dài lâu.",
        "Bài 07 — P0122 (Văn tế Từ Đạo Hạnh)"
    ),
    (
        "P0122",
        "祭文大哲神禪師，馮克寬奉撰。",
        "Tế văn Đại Triết Thần Thiền sư, Phùng Khắc Khoan phụng soạn.",
        "Bài văn tế Đại Triết Thần Thiền sư, do Phùng Khắc Khoan kính soạn.",
        "Bài 07 — P0122 (Lạc khoản bài văn tế)"
    ),
    (
        "P0122",
        "天福寺：為仙為佛為國王，生化三身留異跡；孝德妙玄機，慧劍不轉（蘇江留）。",
        "Thiên Phúc tự: Vi tiên vi Phật vi quốc vương, sinh hóa tam thân lưu dị tích; hiếu đức diệu huyền cơ, tuệ kiếm bất chuyển (Tô Giang lưu).",
        "Chùa Thiên Phúc: Làm tiên, làm Phật, làm quốc vương, hóa hiện ba thân lưu dấu lạ; hiếu đức cơ mầu huyền diệu, gươm trí tuệ chẳng đổi dời (còn lưu ở sông Tô).",
        "Bài 07 — P0122 (Câu đối chùa Thiên Phúc)"
    ),
    (
        "P0122",
        "有尚有朔有天市，江山一帶奇表見；仙凡傳巨跡，柴岩（石尚痕）。",
        "Hữu Thượng hữu Sóc hữu Thiên Thị, giang sơn nhất đới kỳ biểu kiến; tiên phàm truyền cự tích, Sài Nham (thạch thượng ngân).",
        "Có Thượng, có Sóc, có Thiên Thị, một dải non sông hiện vẻ kỳ; tiên phàm truyền dấu lớn, núi Sài (trên đá vẫn còn vết tích).",
        "Bài 07 — P0122 (Câu đối chùa Thiên Phúc)"
    ),
    (
        "P0123",
        "按聖跡者，前吳王建國，自稱正統之君。故漢會選相才大略，掃除吳王，取天下為王。",
        "Án thánh tích giả, Tiền Ngô Vương kiến quốc, tự xưng chính thống chi quân. Cố Hán hội tuyển tướng tài đại lược, tảo trừ Ngô Vương, thủ thiên hạ vi vương.",
        "Xét theo thánh tích, Tiền Ngô Vương dựng nước, tự xưng là bậc vua chính thống; nhà Nam Hán bèn chọn bậc tướng có tài mưu lược lớn để đánh dẹp họ Ngô, mưu lấy thiên hạ làm vua.",
        "Bài 07 — P0123 (Thần tích Sứ quân Đỗ Cảnh Thạc, không có bản dịch Việt)"
    ),
    (
        "P0123",
        "第五使君姓杜諱碩，廣東城順德人，文武聖神，漢封鎮杜洞江。",
        "Đệ ngũ sứ quân tính Đỗ húy Thạc, Quảng Đông thành Thuận Đức nhân, văn võ thánh thần, Hán phong trấn Đỗ Động Giang.",
        "Vị sứ quân thứ năm họ Đỗ húy là Thạc, người huyện Thuận Đức thành Quảng Đông, tài văn võ thánh thần, được phong trấn giữ vùng Đỗ Động Giang.",
        "Bài 07 — P0123 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0123",
        "忽然己巳年正月初八日，丁公起安山縣柴溪社人阮德誠、瑞圭社人阮公誌、天福村人潘文議，率手下餘三百人，就上杜江伏命，頒干戈迎上等官回安山縣除賊守縣得安。",
        "Hốt nhiên Kỷ Tỵ niên chính nguyệt sơ bát nhật, Đinh công khởi An Sơn huyện Sài Khê xã nhân Nguyễn Đức Thành, Thụy Khuê xã nhân Nguyễn Công Chí, Thiên Phúc thôn nhân Phan Văn Nghị, suất thủ hạ dư tam bách nhân, tựu Thượng Đỗ Giang phục mệnh, ban can qua nghênh thượng đẳng quan hồi An Sơn huyện trừ tặc thủ huyện đắc an.",
        "Bỗng vào ngày mồng 8 tháng Giêng năm Kỷ Tỵ, Đinh công dấy binh cùng người xã Sài Khê huyện An Sơn là Nguyễn Đức Thành, người xã Thụy Khuê là Nguyễn Công Chí, người thôn Thiên Phúc là Phan Văn Nghị, dẫn hơn ba trăm thủ hạ đến Thượng Đỗ Giang chịu mệnh, nhận binh khí đón vị thượng đẳng quan về huyện An Sơn dẹp giặc giữ huyện được yên.",
        "Bài 07 — P0123 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0123",
        "歌筵飲喜，國泰民安，將來運達自然。",
        "Ca diên ẩm hỷ, quốc thái dân an, tương lai vận đạt tự nhiên.",
        "Mở tiệc ca hát vui mừng, nước thái dân an, tương lai vận hội hanh thông tự nhiên.",
        "Bài 07 — P0123 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0123",
        "至庚午年十二月初六日，丁公起掃除一陣，盡殺十二使君。",
        "Chí Canh Ngọ niên thập nhị nguyệt sơ lục nhật, Đinh công khởi tảo trừ nhất trận, tận sát thập nhị sứ quân.",
        "Đến ngày mồng 6 tháng 12 năm Canh Ngọ, Đinh công xuất quân đánh dẹp một trận, diệt trừ hết mười hai sứ quân.",
        "Bài 07 — P0123 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0123",
        "杜相化在安山縣，化於庚午年十二月初六日，仰面呼天曰：「臣生為相兩國，死作神。」",
        "Đỗ tướng hóa tại An Sơn huyện, hóa ư Canh Ngọ niên thập nhị nguyệt sơ lục nhật, ngưỡng diện hô thiên viết: \"Thần sinh vi tướng lưỡng quốc, tử tác thần.\"",
        "Đỗ tướng công hóa tại huyện An Sơn vào ngày mồng 6 tháng 12 năm Canh Ngọ, ngửa mặt kêu trời rằng: \"Thần sống làm tướng hai nước, chết hóa làm thần.\"",
        "Bài 07 — P0123 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0123-P0124",
        "三社人物弗安，其老往占卜，卜師告曰：「始有神化在彼處，民愚弗識而奉事，故茲作動。首神上天，新神保護原於杜洞。形體想人像，黎朝敕命班之顯跡。」",
        "Tam xã nhân vật phất an, kỳ lão vãng chiêm bốc, bốc sư cáo viết: \"Thủy hữu thần hóa tại bỉ xứ, dân ngu phất thức nhi phụng sự, cố tư tác động. Thủ thần thượng thiên, tân thần bảo hộ nguyên ư Đỗ Động. Hình thể tưởng nhân tượng, Lê triều sắc mệnh ban chi hiển tích.\"",
        "Người vật ba xã chẳng được yên, các bô lão đi xem bói, thầy bói bảo rằng: \"Vốn có vị thần hóa ở nơi ấy, dân ngu không biết mà thờ phụng nên thần mới hiển động. Thần cũ lên trời, thần mới bảo hộ vốn từ vùng Đỗ Động. Hãy tạc tượng theo hình người, triều Lê sẽ ban sắc mệnh hiển dương thánh tích.\"",
        "Bài 07 — P0123-P0124 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0124",
        "靈聲傳三社，崇祠享祀，丕于稔秋，彰靈應，感必通，求必應。",
        "Linh thanh truyền tam xã, sùng từ hưởng tự, phi vu nẫm thu, chương linh ứng, cảm tất thông, cầu tất ứng.",
        "Tiếng linh thiêng truyền khắp ba xã, lập đền tôn thờ hưởng tế tự, lớn lao qua bao năm tháng, tỏ rõ linh ứng, hễ cảm tất thông, hễ cầu tất ứng.",
        "Bài 07 — P0124 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0124",
        "黎大行祭求神效百靈扶國，三社祠上神入殿應聲奏曰：「臣請攻併諸丁部，悉平之陰扶。」",
        "Lê Đại Hành tế cầu thần hiệu bách linh phù quốc, tam xã từ thượng thần nhập điện ứng thanh tấu viết: \"Thần thỉnh công tinh chư Đinh bộ, tất bình chi âm phù.\"",
        "Vua Lê Đại Hành làm lễ tế cầu thần linh giúp nước, vị thượng thần đền ba xã hiện vào điện ứng tiếng tâu rằng: \"Thần xin âm phù đánh dẹp hết các dư đảng họ Đinh cho yên.\"",
        "Bài 07 — P0124 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0124",
        "黎大行諱桓，青廉縣保泰人，帝即位改元愛洲，獻百靈神，賞宴百官。",
        "Lê Đại Hành húy Hoàn, Thanh Liêm huyện Bảo Thái nhân, đế tức vị cải nguyên Ái Châu, hiến bách linh thần, thưởng yến bách quan.",
        "Vua Lê Đại Hành húy là Hoàn, người xã Bảo Thái huyện Thanh Liêm; khi lên ngôi đổi niên hiệu, dâng lễ tế bách thần và ban tiệc thưởng trăm quan.",
        "Bài 07 — P0124 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0124",
        "詔問百官曰：「天下何祠三社？」杜釋伏命奏曰：「山西鎮安山縣此處有柴溪社、瑞圭社、栗柴社（天福村），故號三社也。」",
        "Chiếu vấn bách quan viết: \"Thiên hạ hà từ tam xã?\" Đỗ Thích phục mệnh tấu viết: \"Sơn Tây trấn An Sơn huyện thử xứ hữu Sài Khê xã, Thụy Khuê xã, Lật Sài xã (Thiên Phúc thôn), cố hiệu tam xã dã.\"",
        "Vua xuống chiếu hỏi trăm quan rằng: \"Trong thiên hạ nơi nào gọi là đền ba xã?\" Đỗ Thích vâng mệnh tâu rằng: \"Ở huyện An Sơn trấn Sơn Tây có ba xã Sài Khê, Thụy Khuê và Lật Sài (thôn Thiên Phúc), vì thế gọi là ba xã.\"",
        "Bài 07 — P0124 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0124",
        "帝喜曰：「神靈護國為功。」乃召其老柴溪社人賜好金十斤，回民作廟雕塑神像，留顯跡于千秋。",
        "Đế hỷ viết: \"Thần linh hộ quốc vi công.\" Nãi triệu kỳ lão Sài Khê xã nhân tứ hảo kim thập cân, hồi dân tác miếu điêu tố thần tượng, lưu hiển tích vu thiên thu.",
        "Vua mừng nói: \"Thần linh có công giúp nước.\" Bèn triệu các bô lão xã Sài Khê ban cho mười cân vàng tốt, đem về cho dân dựng miếu tạc tượng thần, lưu dấu hiển linh muôn thuở.",
        "Bài 07 — P0124 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0124",
        "據係遞年正月十四日、十五日、十八日，三士司祭春生席日；十二月初六日化神日。",
        "Cứ hệ đệ niên chính nguyệt thập tứ nhật, thập ngũ nhật, thập bát nhật, tam sĩ ty tế xuân sinh tịch nhật; thập nhị nguyệt sơ lục nhật hóa thần nhật.",
        "Cứ hằng năm vào các ngày 14, 15 và 18 tháng Giêng cử hành lễ tế tiệc sinh thần mùa xuân; ngày mồng 6 tháng 12 là ngày hóa thần.",
        "Bài 07 — P0124 (Thần tích Đỗ Cảnh Thạc)"
    ),
    (
        "P0125",
        "里長阮廷。",
        "Lý trưởng Nguyễn Đình.",
        "Lý trưởng Nguyễn Đình (ký nhận và đóng triện).",
        "Bài 07 — P0125 (Chữ ký Lý trưởng cuối tập)"
    ),

    # ==================== BÀI 14: CÁC ĐOẠN DỊ BẢN KHÔNG KHỚP BẢN DỊCH (P0188-P0191) ====================
    (
        "P0188",
        "吟訖，三公引兵而進，直抵賊屯，合力大戰賊軍，賊敗走。三公乘勝遠鬭，斬獲蜀將於馬上，餘黨悉平。",
        "Ngâm ngật, tam công dẫn binh nhi tiến, trực để tặc đồn, hợp lực đại chiến tặc quân, tặc bại tẩu. Tam công thừa thắng viễn đấu, trảm hoạch Thục tướng ư mã thượng, dư đảng tất bình.",
        "Ngâm xong, ba ông dẫn quân tiến thẳng đến đồn giặc, hợp lực đánh lớn với quân giặc khiến giặc thua chạy. Ba ông thừa thắng truy kích đánh xa, chém chết tướng Thục ngay trên lưng ngựa, dư đảng đều bị dẹp yên.",
        "Bài 14 — P0188 (Vùng dị bản 1 không khớp bản dịch gốc, tách riêng dịch bằng AI)"
    ),
    (
        "P0188",
        "崇公為傘圓山左聖大王，顯公為傘山右聖大王。三公領命拜謝帝前，爰賦一詩云：「帝憐臣子錫恩榮，兄弟三人共大成。忠孝一心千古在，兒孫鐘鼎滿門庭。」",
        "Sùng công vi Tản Viên Sơn Tả Thánh Đại Vương, Hiển công vi Tản Sơn Hữu Thánh Đại Vương. Tam công lĩnh mệnh bái tạ đế tiền, viên phú nhất thi vân: \"Đế lân thần tử tích ân vinh, Huynh đệ tam nhân cộng đại thành. Trung hiếu nhất tâm thiên cổ tại, Nhi tôn chung đỉnh mãn môn đình.\"",
        "Phong Sùng công là Tản Viên Sơn Tả Thánh Đại Vương, Hiển công là Tản Sơn Hữu Thánh Đại Vương. Ba ông lĩnh mệnh bái tạ trước vua, bèn làm một bài thơ rằng: \"Vua thương bề tôi ban ơn vinh, Anh em ba người cùng thành công lớn. Một lòng trung hiếu còn mãi nghìn thu, Con cháu chung đỉnh đầy cửa nhà.\"",
        "Bài 14 — P0188 (Vùng dị bản 2 không khớp bản dịch gốc, tách riêng dịch bằng AI)"
    ),
    (
        "P0188-P0189",
        "吟訖，三公奏請週遊天下，帝許之。於是三公歷山川間覓風水。",
        "Ngâm ngật, tam công tấu thỉnh chu du thiên hạ, đế hứa chi. Ư thị tam công lịch sơn xuyên gian mịch phong thủy.",
        "Ngâm xong, ba ông tâu xin đi chu du khắp thiên hạ, vua chuẩn y. Từ đó ba ông đi qua khắp chốn núi sông tìm đất phong thủy.",
        "Bài 14 — P0188-P0189 (Vùng dị bản 2 tiếp)"
    ),
    (
        "P0189",
        "三公一時俱變矣。帝聞之，憐其有功於國，贈封敕旨。",
        "Tam công nhất thời câu biến hỹ. Đế văn chi, lân kỳ hữu công ư quốc, tặng phong sắc chỉ.",
        "Ba ông cùng hóa trong một lúc. Nhà vua nghe tin, thương tiếc công lao với nước, bèn ban sắc chỉ tặng phong.",
        "Bài 14 — P0189 (Vùng dị bản 3 không khớp bản dịch gốc, tách riêng dịch bằng AI)"
    ),
    (
        "P0190-P0191",
        "一、十一月初六日，三位化日。禮用上齋盤，下黑豬粢酒等物。",
        "Nhất, thập nhất nguyệt sơ lục nhật, tam vị hóa nhật. Lễ dụng thượng trai bàn, hạ hắc trư tư tửu đẳng vật.",
        "Một là ngày mồng 6 tháng 11, ngày hóa của ba vị. Lễ vật trên dùng mâm chay, dưới dùng lợn đen, xôi rượu cùng các lễ phẩm.",
        "Bài 14 — P0190-P0191 (Vùng dị bản ngày hóa không khớp bản dịch gốc, tách riêng dịch bằng AI)"
    ),

    # ==================== BÀI 15: PHẦN HÁN CHƯA DỊCH (P0212-P0215, P0223) ====================
    (
        "P0212",
        "敕旨頒回許大貝社江潮村立廟寫神號以奉之，留傳萬代，與天地長存。猗歟休哉！",
        "Sắc chỉ ban hồi hứa Đại Bối xã Giang Triều thôn lập miếu tả thần hiệu dĩ phụng chi, lưu truyền vạn đại, dữ thiên địa trường tồn. Y dư hưu tai!",
        "Ban sắc chỉ về cho thôn Giang Triều, xã Đại Bối lập miếu viết thần hiệu để phụng thờ, lưu truyền muôn đời, trường tồn cùng trời đất. Đẹp thay tốt thay!",
        "Bài 15 — P0212 (Đoạn kết Bản 1 không có trong bản dịch Việt)"
    ),
    (
        "P0213",
        "一、追封扶國靈應普化顯德保佑黎明署威聖扶運大王上等福神，准許大貝社江潮村奉事。",
        "Nhất, truy phong Phù Quốc Linh Ứng Phổ Hóa Hiển Đức Bảo Hựu Lê Minh Thự Uy Thánh Phù Vận Đại Vương thượng đẳng phúc thần, chuẩn hứa Đại Bối xã Giang Triều thôn phụng sự.",
        "Một là truy phong Phù Quốc Linh Ứng Phổ Hóa Hiển Đức Bảo Hựu Lê Minh Thự Uy Thánh Phù Vận Đại Vương thượng đẳng phúc thần, chuẩn cho thôn Giang Triều, xã Đại Bối phụng thờ.",
        "Bài 15 — P0213 (Lệ thờ & cấm kỵ cuối Bản 1 chưa dịch)"
    ),
    (
        "P0213",
        "一、奉開生化各席與諱字切禁：美、花、署，與色服行禮，以紅色並禁。",
        "Nhất, phụng khai sinh hóa các tịch dữ húy tự thiết cấm: Mỹ, Hoa, Thự, dữ sắc phục hành lễ, dĩ hồng sắc tịnh cấm.",
        "Một là kính mở các tiệc ngày sinh, ngày hóa cùng các chữ húy nghiêm cấm: Mỹ, Hoa, Thự; về màu áo khi hành lễ đều cấm dùng màu đỏ.",
        "Bài 15 — P0213 (Lệ thờ cuối Bản 1)"
    ),
    (
        "P0213",
        "一、生神正月十六日，禮用上進齋盤、糍菓，下豬雞粢酒，唱歌三日。",
        "Nhất, sinh thần chính nguyệt thập lục nhật, lễ dụng thượng tiến trai bàn, từ quả, hạ trư kê tư tửu, xướng ca tam nhật.",
        "Một là ngày sinh thần 16 tháng Giêng, lễ vật trên dâng mâm chay, bánh dày, hoa quả; dưới dùng lợn, gà, xôi, rượu; hát xướng ba ngày.",
        "Bài 15 — P0213 (Lệ thờ cuối Bản 1)"
    ),
    (
        "P0213",
        "一、化神八月十二日，禮用牛牢、粢粫、酒飯等物。",
        "Nhất, hóa thần bát nguyệt thập nhị nhật, lễ dụng ngưu lao, tư nhu, tửu phạn đẳng vật.",
        "Một là ngày hóa thần 12 tháng 8, lễ vật dùng trâu bò, xôi nếp, rượu cơm cùng các thứ.",
        "Bài 15 — P0213 (Lệ thờ cuối Bản 1)"
    ),
    (
        "P0213",
        "一、慶賀八月十六日，禮用上齋，下豬雞粢酒，唱歌一日。",
        "Nhất, khánh hạ bát nguyệt thập lục nhật, lễ dụng thượng trai, hạ trư kê tư tửu, xướng ca nhất nhật.",
        "Một là lễ khánh hạ ngày 16 tháng 8, lễ vật trên dùng đồ chay, dưới dùng lợn, gà, xôi, rượu; hát xướng một ngày.",
        "Bài 15 — P0213 (Lệ thờ cuối Bản 1)"
    ),
    (
        "P0213",
        "一、慶賀十二月十二日，禮用依如生日。",
        "Nhất, khánh hạ thập nhị nguyệt thập nhị nhật, lễ dụng y như sinh nhật.",
        "Một là lễ khánh hạ ngày 12 tháng 12, lễ vật dùng theo như ngày sinh.",
        "Bài 15 — P0213 (Lệ thờ cuối Bản 1)"
    ),
    (
        "P0213",
        "洪德元年孟春月穀日，翰林院東閣大學士臣阮炳奉撰。",
        "Hồng Đức nguyên niên mạnh xuân nguyệt cốc nhật, Hàn lâm viện Đông các Đại học sĩ thần Nguyễn Bính phụng soạn.",
        "Ngày lành tháng Giêng năm Hồng Đức thứ nhất (1470), Hàn lâm viện Đông các Đại học sĩ bề tôi Nguyễn Bính kính soạn.",
        "Bài 15 — P0213 (Lạc khoản Bản 1)"
    ),
    (
        "P0214",
        "皇朝永佑四年仲冬月吉日，管監百神知殿雄嶺少卿臣阮賢再遵前朝舊正本奉抄。八品書吏臣阮重光奉寫。",
        "Hoàng triều Vĩnh Hựu tứ niên trọng đông nguyệt cát nhật, Quản giám bách thần Tri điện Hùng Lĩnh thiếu khanh thần Nguyễn Hiền tái tuân tiền triều cựu chính bản phụng sao. Bát phẩm thư lại thần Nguyễn Trọng Quang phụng tả.",
        "Ngày tốt tháng 11 năm Vĩnh Hựu thứ 4 (1738) bản triều, Quản giám bách thần Tri điện Hùng Lĩnh thiếu khanh bề tôi Nguyễn Hiền lại tuân theo chính bản cũ triều trước kính sao. Bát phẩm thư lại bề tôi Nguyễn Trọng Quang kính chép.",
        "Bài 15 — P0214 (Lạc khoản Bản 1)"
    ),
    (
        "P0215",
        "雄睿王朝一位大王玉譜錄（坎支第二部上等，國朝禮部尚書官祠堂正本）。",
        "Hùng Duệ Vương triều nhất vị Đại Vương ngọc phả lục (Khảm chi đệ nhị bộ thượng đẳng, Quốc triều Lễ bộ Thượng thư quan từ đường chính bản).",
        "Ngọc phả lục một vị Đại Vương triều Hùng Duệ Vương (chi Khảm bộ thứ hai thượng đẳng, chính bản từ đường quan Thượng thư bộ Lễ bản triều).",
        "Bài 15 — P0215 (Tiêu đề Bản 2 không có trong bản dịch Việt)"
    ),
    (
        "P0223",
        "一道從十州漢長瓊涯山路出。",
        "Nhất đạo tòng Thập Châu Hán Trường Quỳnh Nhai sơn lộ xuất.",
        "Một đạo theo đường núi Thập Châu, Hán Trường, Quỳnh Nhai tiến ra.",
        "Bài 15 — P0223 (Đạo quân thứ nhất bị bỏ sót trong bản dịch Việt)"
    ),

    # ==================== BÀI 18: BÀI BẠT LUẬN BÌNH CỦA NGUYỄN BÁ ĐÔN (P0287-P0290) ====================
    (
        "P0287",
        "噫！公生逢季世，盡力匡扶，高尊初政，藹然可觀。輔政之初，史以蘇李並稱，信不誣也。",
        "Y! Công sinh phùng quý thế, tận lực khuông phù, Cao Tôn sơ chính, ái nhiên khả quan. Phụ chính chi sơ, sử dĩ Tô Lý tịnh xưng, tín bất vu dã.",
        "Ôi! Ông sinh gặp thời mạt thế, dốc sức giúp rập; buổi đầu triều Lý Cao Tông, chính sự tốt đẹp đáng xem. Lúc mới phụ chính, sử sách gọi chung hai họ Tô – Lý, quả thực không ngoa vậy.",
        "Bài 18 — P0287 (Bài bạt Nguyễn Bá Đôn chưa được dịch)"
    ),
    (
        "P0287",
        "後此弍拾捌年，始復見于冊，則有討大黃、受顧命二事。",
        "Hậu thử nhị thập bát niên, thủy phục kiến vu sách, tắc hữu thảo Đại Hoàng, thụ cố mệnh nhị sự.",
        "Sau đó hai mươi tám năm mới lại thấy chép trong sử sách, ấy là hai việc đi đánh dẹp Đại Hoàng và nhận di chiếu cố mệnh.",
        "Bài 18 — P0287 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0287",
        "史書姓杜，午峰吳公仕史論疑姓李姓杜為二人，蓋就貞符君德始終不同，與坐視惠尊之荒淫概論也。",
        "Sử thư tính Đỗ, Ngọ Phong Ngô công Sĩ sử luận nghi tính Lý tính Đỗ vi nhị nhân, cái tựu Trinh Phù quân đức thủy chung bất đồng, dữ tọa thị Huệ Tôn chi hoang dâm khái luận dã.",
        "Sử chép là họ Đỗ; ông Ngô Thì Sĩ hiệu Ngọ Phong trong bài sử luận nghi người họ Lý và người họ Đỗ là hai người khác nhau, ấy là căn cứ vào đức độ vua đời Trinh Phù đầu cuối khác nhau và việc ngồi nhìn Lý Huệ Tông hoang dâm mà bàn gộp vậy.",
        "Bài 18 — P0287 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0287-P0288",
        "惟吳公士連則以為一，蓋以舊從賜姓，後從原姓，如費公信之例也〔費公信官李神朝，史前書李公信，後書費公信〕。潘公輝注《歷朝人物誌》從之。",
        "Duy Ngô công Sĩ Liên tắc dĩ vi nhất, cái dĩ cựu tòng tứ tính, hậu tòng nguyên tính, như Phí Công Tín chi lệ dã (Phí Công Tín quan Lý Thần triều, sử tiền thư Lý Công Tín, hậu thư Phí Công Tín). Phan công Huy Chú Lịch triều nhân vật chí tòng chi.",
        "Chỉ có ông Ngô Sĩ Liên cho là một người, bởi trước theo họ vua ban, sau theo họ gốc, cũng như lệ của Phí Công Tín (Phí Công Tín làm quan triều Lý Thần Tông, sử trước chép là Lý Công Tín, sau chép là Phí Công Tín). Sách Lịch triều nhân vật chí của ông Phan Huy Chú cũng theo thuyết đó.",
        "Bài 18 — P0287-P0288 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0288",
        "讀史至此，不能不使人疑焉。夫公正人也，當國大臣而弍拾捌年無事可書，安知其不因事而或濟于外，史有關載者歟？",
        "Độc sử chí thử, bất năng bất sử nhân nghi yên. Phù công chính nhân dã, đương quốc đại thần nhi nhị thập bát niên vô sự khả thư, an tri kỳ bất nhân sự nhi hoặc tế vu ngoại, sử hữu khuyết tải giả dư?",
        "Đọc sử đến đây không thể không khiến người ta sinh nghi. Ôi, ông là bậc người ngay thẳng, làm đại thần đương triều mà suốt hai mươi tám năm không có việc gì được chép, sao biết được không phải ông vì việc mà ra trấn ngoài, hay sử sách có chỗ bỏ sót chăng?",
        "Bài 18 — P0288 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0288",
        "及晚年召還，而國政在於譚、以蒙，兵權歸於陳嗣慶，權漸不由己，欲以隻手挽登山之日，不亦難乎！難乎！然而當日事勢未易強論也。",
        "Cập vãn niên triệu hoàn, nhi quốc chính tại ư Đàm, Dĩ Mông, binh quyền quy ư Trần Tự Khánh, quyền tiệm bất do kỷ, dục dĩ chích thủ vãn đăng sơn chi nhật, bất diệc nan hồ! Nan hồ! Nhiên nhi đương nhật sự thế vị dị cưỡng luận dã.",
        "Đến tuổi già được triệu về triều, thì việc nước đã nằm trong tay họ Đàm (Đàm Dĩ Mông), binh quyền thuộc về Trần Tự Khánh, quyền bính dần chẳng còn do mình, muốn lấy một bàn tay níu vầng mặt trời sắp lặn trên núi, há chẳng khó lắm thay! Khó lắm thay! Song thời thế ngày ấy chẳng dễ gượng bàn được.",
        "Bài 18 — P0288 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0288",
        "迨夫遭讒，誰知吾之廉貞，寧葬江魚之腹，以從三閭大夫之後，而不肯辱于天長漁子之手，其剛方氣概為何如？公卒史不書，或有所諱歟！",
        "Đãi phù tao sàm, thùy tri ngô chi liêm trinh, ninh táng giang ngư chi phúc, dĩ tòng Tam Lư đại phu chi hậu, nhi bất khẳng nhục vu Thiên Trường ngư tử chi thủ, kỳ cương phương khí khái vi hà như? Công tốt sử bất thư, hoặc hữu sở húy dư!",
        "Đến khi gặp lời gièm pha, ai thấu nỗi lòng liêm khiết trung trinh của ta, thà vùi thân trong bụng cá sông để nối gót bậc Tam Lư đại phu (Khuất Nguyên), chứ quyết không chịu nhục dưới tay kẻ chài lưới đất Thiên Trường, khí phách cương trực ấy cao cả biết nhường nào! Việc ông mất mà sử không chép, phải chăng có điều kiêng kỵ chăng!",
        "Bài 18 — P0288 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0288-P0289",
        "惇，公邑人也，自少聞諸邑老談公遺事，每嚮往焉。第舊編淪落，名諱莫詳，至有指公為前後李南帝時人，則其舛謬無稽甚矣。",
        "Đôn, công ấp nhân dã, tự thiếu văn chư ấp lão đàm công di sự, mỗi hướng vãng yên. Đệ cựu biên luân lạc, danh húy mạc tường, chí hữu chỉ công vi Tiền Hậu Lý Nam Đế thời nhân, tắc kỳ suyễn mậu vô kê thậm hỹ.",
        "Tôi là Đôn, người cùng làng với ông, từ nhỏ nghe các bô lão trong làng kể lại chuyện xưa của ông mà hằng lòng ngưỡng mộ. Chỉ hiềm sách cũ thất lạc, tên húy chẳng rõ, đến nỗi có kẻ lầm ông là người thời Tiền hay Hậu Lý Nam Đế, thật là sai lầm vô căn cứ lắm vậy.",
        "Bài 18 — P0288-P0289 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0289",
        "及長，從事部院，每欲稽錄公之行狀，考其名諱鄉貫，以質夫平日之所聞，而故典亦罕有及，忠臣心事鬱而不彰，竊是嘆焉。",
        "Cập trưởng, tòng sự bộ viện, mỗi dục kê lục công chi hành trạng, khảo kỳ danh húy hương quán, dĩ chất phù bình nhật chi sở văn, nhi cố điển diệc hãn hữu cập, trung thần tâm sự uất nhi bất chương, thiết thị thán yên.",
        "Khi trưởng thành ra làm việc nơi bộ viện, tôi hằng muốn tra cứu ghi chép hành trạng của ông, khảo chứng tên húy quê quán để đối chiếu với điều từng nghe ngày thường, song điển cũ cũng hiếm chỗ nhắc tới, tâm sự bậc trung thần u uất chẳng được sáng tỏ, riêng lấy làm cảm thán.",
        "Bài 18 — P0289 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0289",
        "近得延河榜眼黎相公《見聞小錄》一編，有載雲耕社乃李朝太尉杜敬修故里，今有祠，乃知公之果為吾邑人，而邑老從來所陳事狀非無所自。",
        "Cận đắc Diên Hà bảng nhãn Lê tướng công Kiến văn tiểu lục nhất biên, hữu tải Vân Canh xã nãi Lý triều Thái úy Đỗ Kính Tu cố lý, kim hữu từ, nãi tri công chi quả vi ngô ấp nhân, nhi ấp lão tòng lai sở trần sự trạng phi vô sở tự.",
        "Gần đây tìm được cuốn Kiến văn tiểu lục của Bảng nhãn Lê Quý Đôn người Diên Hà, trong đó có chép xã Vân Canh chính là quê cũ của Thái úy Đỗ Kính Tu triều Lý, nay vẫn còn đền thờ; mới biết ông quả thật là người làng ta, và những sự tích các bô lão xưa nay kể lại chẳng phải không có căn cứ.",
        "Bài 18 — P0289 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0289-P0290",
        "輒敢依據正史，參之《歷朝憲章人物志》，而附以鄉人所傳聞者，具錄于此。末復竊以己意附論，極知淺陋。",
        "Triếp cảm y cứ chính sử, tham chi Lịch triều hiến chương nhân vật chí, nhi phụ dĩ hương nhân sở truyền văn giả, cụ lục vu thử. Mạt phục thiết dĩ kỷ ý phụ luận, cực tri thiển lậu.",
        "Tôi bèn mạo muội căn cứ chính sử, tham khảo thêm Lịch triều hiến chương nhân vật chí, rồi phụ thêm những điều người làng truyền tụng mà chép đủ ở đây. Cuối bài lại mạn phép lấy ý riêng phụ bàn, tự biết là hết sức nông cạn.",
        "Bài 18 — P0289-P0290 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0290",
        "且去公七八百年，世遠言埋，公之潛德無所闡明，第一念區區景行先哲之私，雖遠而千百里猶聞風而興起，況幸生同地，入遺祠，瞻遺像，有不敢想其遺烈者乎？",
        "Thả khứ công thất bát bách niên, thế viễn ngôn mai, công chi tiềm đức vô sở xiển minh, đệ nhất niệm khu khu cảnh hành tiên triết chi tư, tuy viễn nhi thiên bách lý do văn phong nhi hưng khởi, huống hạnh sinh đồng địa, nhập di từ, chiêm di tượng, hữu bất cảm tưởng kỳ di liệt giả hồ?",
        "Vả cách ông đã bảy tám trăm năm, đời xa lời khuất, đức dày ẩn tàng của ông không chỗ nào soi tỏ; chỉ với một tấm lòng nhỏ bé ngưỡng vọng bậc tiên triết, dẫu xa nghìn trăm dặm nghe phong tiết còn thấy phấn khởi, huống hồ may mắn sinh cùng quê hương, bước vào đền xưa, chiêm ngưỡng tượng cũ, há chẳng dám tưởng nhớ công liệt để lại của ông sao?",
        "Bài 18 — P0290 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0290",
        "若夫有所未備者，謹俟于後之博雅君子。",
        "Nhược phù hữu sở vị bị giả, cẩn sĩ vu hậu chi bác nhã quân tử.",
        "Còn như có chỗ nào chưa đầy đủ, xin kính đợi các bậc quân tử học rộng đời sau bổ khuyết.",
        "Bài 18 — P0290 (Bài bạt Nguyễn Bá Đôn)"
    ),
    (
        "P0290",
        "邑子雲譚裕齋阮伯惇拜錄。嗣德拾弍年歲次己未七月既望。承認寔本社神跡，里長阮文璠。",
        "Ấp tử Vân Đàm Dụ Trai Nguyễn Bá Đôn bái lục. Tự Đức thập nhị niên tuế thứ Kỷ Mùi thất nguyệt ký vọng. Thừa nhận thực bản xã thần tích, Lý trưởng Nguyễn Văn Phan.",
        "Người cùng ấp là Dụ Trai Nguyễn Bá Đôn ở Vân Đàm kính chép. Ngày 16 tháng 7 năm Kỷ Mùi niên hiệu Tự Đức thứ 12 (1859). Thừa nhận đúng là thần tích bản xã, Lý trưởng Nguyễn Văn Phan.",
        "Bài 18 — P0290 (Lạc khoản bài bạt Nguyễn Bá Đôn)"
    ),
]

if __name__ == "__main__":
    export_ai_dataset(AI_RECORDS, OUT_HAN, OUT_PA, OUT_VIET, OUT_TSV, OUT_XLSX)
