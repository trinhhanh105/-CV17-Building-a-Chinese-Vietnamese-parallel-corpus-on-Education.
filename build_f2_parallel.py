import collections
import csv
import re
import sys
import unicodedata
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font, Alignment

sys.stdout.reconfigure(encoding="utf-8")

CJK_RE = re.compile(r"[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF\U00020000-\U0002A6DF]")
HAN_ALLOWED_PUNCT = set("，。；：？！、「」『』（）—…")

BASE_DIR = Path("CV17_02_TuLiemDaiKhoaLuc_0001-0030")
OCR_DIR = BASE_DIR / "02_ocr_tho"
CLEAN_HAN = BASE_DIR / "03_text_sach/han.txt"
CLEAN_VIET = BASE_DIR / "03_text_sach/viet.txt"
OUT_TSV = BASE_DIR / "04_dong_hang/CV17_02_parallel.tsv"
OUT_XLSX = BASE_DIR / "04_dong_hang/CV17_02_parallel.xlsx"
AUDIT_CSV = OCR_DIR / "CV17_02_extraction_audit.csv"

# Format: (section, han_page, viet_page, han, viet, note)
# Quy chuẩn: Chỉ giữ nội dung song ngữ có thật (loại mở đầu, Phiên âm, chú thích đơn ngữ, đoạn Hán thiếu Lược dịch)
#            Bổ sung dấu câu Văn ngôn chuẩn, viết liền không khoảng trắng ở vế Hán
#            Tách câu ghép dài thành các mệnh đề hoàn chỉnh tối giản
#        No unbalanced quotes; faithful to original printed Vietnamese text.
PAIRS = [
    # ==================== #1 TÔ HIẾN THÀNH ====================
    ("#01 Tô Hiến Thành", "P0008_L", "P0008_L",
     "太學生蘇憲誠",
     "Thái học sinh Tô Hiến Thành", ""),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "下姥社人，伊社祀在賢祠。",
     "Người làng Hạ Mỗ. Nhà thờ ông tại ngay làng ông.", ""),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "李朝太學生。",
     "Ông đỗ khoa thái học sinh triều Lý.", ""),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "又為寧平嘉遠神紹社福神。",
     "Ông là Phúc thần xã Thần Thiệu, Gia Viễn, Ninh Bình.", ""),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "神紹社事跡：烏鳶人，丹鳳縣烏鳶今下姥。",
     "Sự tích xã Thần Thiệu chép: Ông là người làng Ô Diên, nay là xã Hạ Mỗ, huyện Đan Phượng - Hoài Đức, Từ Liêm cũ.", ""),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "越史：李英宗初，官太傅，領典兵事。",
     "Việt sử chép: Triều Lý Anh Tông, ông giữ chức Thái phó, trông việc quân binh (Thái phó là trong hàng tam công).", ""),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "大定二年，申利反，憲誠進討之，擒利送京師。",
     "Năm Đại Định thứ hai (1141), tên Thân Lợi làm phản, ông được lệnh vua đem quân tiến đánh, bắt được Thân Lợi đưa về kinh sư.", ""),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "二十年，牛吼哀牢叛，奉命討之，以功拜太尉。",
     "Năm thứ 20 (1159) Ngưu Hống bên Ai Lao làm phản, ông đi chinh phạt. Thắng lợi trở về ông được phong Thái uý.", ""),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "二十一年，為都將，巡西南邊。",
     "Năm thứ 21 (1160) ông được thăng chức đô tướng, tuần thú biên giới phía Nam.",
     "Bản dịch in 'phía Nam' cho '西南邊' (giữ nguyên mặt chữ sách in)"),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "寶應五年，伐占城，占人請和。",
     "Năm Bảo Ứng thứ 5 (1167) ông vâng mệnh đánh Chiêm Thành. Người Chiêm xin cầu hoà.", ""),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "至寶二年，拜入內檢校太傅，平章軍國重事。",
     "Năm Chí Bảo thứ 2 (1175) ông nhận chức Kiểm hiệu Thái phó bình chương quân quốc trọng sự.", ""),
    ("#01 Tô Hiến Thành", "P0008_L", "P0009_R",
     "王爵，輔翼東宮。",
     "Ông được phong tước vương; ông được phụ dực Đông cung.", ""),
    ("#01 Tô Hiến Thành", "P0008_L-0008_R", "P0009_R",
     "帝弗豫，命抱太子攝政，遺詔輔太子，國家事務一委裁決。",
     "Khi vua ốm, sai ông bế Thái tử, nhiếp chính công việc quốc gia giao cho ông quyết định (thái tử là Long Cán).", ""),
    ("#01 Tô Hiến Thành", "P0008_R", "P0010_L",
     "太后欲立故太子，不奉旨，事遂寢。",
     "Bà Thái hậu muốn lập thái tử cũ (Long Xưởng), ông không vâng lệnh.", ""),
    ("#01 Tô Hiến Thành", "P0008_R", "P0010_L",
     "高宗即位，拜太尉，典禁兵。",
     "Cao Tông lên ngôi (1176), ông nhận chức Thái uý, nắm cấm binh.", ""),
    ("#01 Tô Hiến Thành", "P0008_R", "P0010_L",
     "及卒，帝輟朝六日。",
     "Khi ông mất (1179, đời Lý Cao Tông) nhà vua nghỉ chầu sáu ngày.", ""),
    ("#01 Tô Hiến Thành", "P0008_R", "P0010_L",
     "士連論：「盡忠竭節，不愧古人風。」",
     "Sử thần Ngô Sĩ Liên bàn: \"Hết lòng trung, hết tiết nghĩa, chẳng hổ thẹn với phong độ người xưa\".", ""),
    ("#01 Tô Hiến Thành", "P0008_R", "P0010_L",
     "吳士謂為社稷之臣。",
     "Ông lại coi mình: \"Là bậc bầy tôi xã tắc.\"",
     "Dịch giả hiểu '吳士' thành 'Ông' (giữ nguyên mặt chữ sách in)"),
    ("#01 Tô Hiến Thành", "P0008_R", "P0010_L",
     "人物志列為勳賢之輔。",
     "Sách Nhân vật chí chép \"Ông vào hàng huân hiền chi phụ\".", ""),
    ("#01 Tô Hiến Thành", "P0008_R", "P0010_R",
     "下姥降生才智將，李朝卓出節忠臣。",
     "Hạ Mỗ giáng sinh vị tướng tài trí, Triều Lý trội lên bề tôi trung thành.",
     "Câu đối đền Sầm Sơn (bản dịch ở Bổ sung mục 3, tr. 15)"),

    # ==================== #2 ĐỖ KÍNH TU ====================
    ("#02 Đỗ Kính Tu", "P0010_R", "P0010_R",
     "大王杜敬修",
     "Đại vương Đỗ Kính Tu", ""),
    ("#02 Đỗ Kính Tu", "P0010_R", "P0012_L",
     "雲耕社人。",
     "Ông là người thôn Hậu Ái, xã Vân Canh.", ""),
    ("#02 Đỗ Kính Tu", "P0010_R", "P0012_L",
     "見聞小錄：雲耕乃太尉杜敬修故里，今有祠厚愛神祠，錄伊村人也。",
     "Kiến văn tiểu lục chép: Xã Vân Canh là làng cũ của Lý Thái uý Đỗ Kính Tu. Đền thờ ông hiện nay ở thôn Hậu Ái, xã Vân Canh, Từ Liêm.",
     "Chuẩn hóa chữ in nhầm '纆' → '錄' trong 見聞小錄"),
    ("#02 Đỗ Kính Tu", "P0010_R", "P0012_L",
     "登李太學生，歷官入內檢校太尉輔國。",
     "Ông đậu Thái học sinh triều Lý, làm quan nhập nội kiểm hiệu Thái uý, phụ quốc.", ""),
    ("#02 Đỗ Kính Tu", "P0010_R", "P0012_L",
     "辰主少國與。",
     "Lúc ấy vua (Lý Huệ Tông) trong nước có nhiều biến cố ngờ vực.",
     "Sách in '與' (đọc là nghi/dự)"),
    ("#02 Đỗ Kính Tu", "P0010_R", "P0012_L",
     "公毒剛直，群小憚之。",
     "Ông là người cương trực, bầy tiểu nhân rất sợ hãi.",
     "Sách in '毒' (vốn chữ 素)"),
    ("#02 Đỗ Kính Tu", "P0010_R", "P0012_R",
     "因公方開沉洞小溪通鑿江。",
     "Nhân việc ông cho khơi ngòi từ Đồng Trầm (Hậu Ái) chảy ra sông Nhuệ.", ""),
    ("#02 Đỗ Kính Tu", "P0010_R", "P0012_R",
     "誣構為陰有異圖。",
     "Bọn chúng lấy cớ làm phản ông: vu cho ông có âm mưu phản quốc.", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "公不能自白，策馬攜童赴君臣洲江邊，住馬說曰：「一心許國，投江後體魄不離此處。」乃赴水死。",
     "Ông không biện bạch nổi, bèn tính kế quất ngựa cùng đồng bộc, tới bãi Quân Thần (bãi Thượng Cát, Từ Liêm) cho dừng ngựa, khấn: \"Tôi một lòng vì nước, sau khi gieo mình, xin cho thể phách không rời chỗ này\", liền tự tận.", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "三日後，人馬浮在江水，身不離馬，面色如生。",
     "Quả nhiên, sau ba ngày, cả ông và tiểu đồng, người ngựa đều nổi trên mặt sông, không lìa nhau. Sắc mặt như lúc đang sống.", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "鄉人感公忠義，立祠祀之。",
     "Dân làng cảm động ông là bậc trung nghĩa vẹn tròn, rồi dựng đền thờ (Nay là đình thôn Hậu Ái, xã Vân Canh).", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "嘉隆初敕封：「深仁廣惠濟世祐民開國大王」。",
     "Thời đầu Gia Long có sắc phong ông là: “Đại vương mở nước, nhân sâu, huệ rộng, tế thế, giúp dân”.", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "嗣德十一年加贈「俊良之神」。",
     "Đời Tự Đức năm thứ 11 lại gia phong: \"Tuấn lương chi thần\".", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "相傳村郭外有田名外營者，公故宅也。",
     "Tương truyền rằng: \"Ngoài luỹ làng có khu ruộng là nơi Ngoại dinh, nơi đó là nhà xưa của ông\".", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "越史：李貞符七年，為帝師。",
     "Việt sử chép năm thứ 7 niên hiệu Trinh Phù nhà Lý (1182) ông là Đế sư (thầy vua).", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "內侍帷幄，外教民以忠孝。",
     "Trong thì chầu màn trướng, ngoài dạy dân trung hiếu.", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "自是太后不敢萌異圖。",
     "Từ đấy Thái hậu không dám có âm mưu gì khác.", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "寶佑二年，討大黃江叛人。",
     "Năm Bảo Hựu thứ 2 (1203) ông đi dẹp kẻ bạo loạn ở sông Vị Hoàng.",
     "Bản dịch in 'sông Vị Hoàng' cho '大黃江' (giữ nguyên mặt chữ sách in)"),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "治平六年，受顧命。",
     "Năm Trị Bình thứ 6 (1280) ông lĩnh thụ cố mệnh.",
     "Bản dịch in '(1280)' (thực ra 1210; giữ nguyên mặt chữ sách in)"),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "人物志列為勳賢之輔。",
     "Nhân vật chí xếp ông vào hàng \"huân hiền chi phụ\".", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0012_R",
     "李朝賜國姓李。",
     "Triều Lý ban quốc tính Lý, cho nên còn gọi ông là Lý Kính Tu.", ""),
    ("#02 Đỗ Kính Tu", "P0011_L", "P0013_L",
     "登山難挽日，英雄付江流。",
     "Mặt trời trên đỉnh núi, khó mà kéo lại được. Tâm sự người anh hùng đành để trôi theo dòng sông.",
     "Câu đối đình Hậu Ái (bản dịch ở Bổ sung mục 1, tr. 20)"),

    # ==================== #3 HOÀNG QUÁN CHI ====================
    ("#03 Hoàng Quán Chi", "P0013_R", "P0014_L",
     "光泰六年癸酉科太學生一員。",
     "Năm Quang Thái học (1393) Khoa Quý Dậu Thái học sinh - một người",
     "Sách in 'Quang Thái học' (lỗi in chữ 'thứ 6'; giữ nguyên mặt chữ sách in)"),
    ("#03 Hoàng Quán Chi", "P0013_R", "P0013_R",
     "黃貫之",
     "Hoàng Quán Chi", ""),
    ("#03 Hoàng Quán Chi", "P0013_R", "P0014_L",
     "下安決社人，中第一。",
     "Người xã Hạ Yên Quyết. Trúng đệ nhất.", ""),
    ("#03 Hoàng Quán Chi", "P0013_R", "P0014_L",
     "仕至審刑院尚書。",
     "Làm Quan đến Thẩm hình viện, Thượng thư", ""),
    ("#03 Hoàng Quán Chi", "P0013_R", "P0014_L",
     "數仕邑志，公上應星光。",
     "Trong số danh sĩ của ấp: Ông đứng vào hàng sao sáng", ""),
    ("#03 Hoàng Quán Chi", "P0013_R", "P0014_L",
     "文章為天下冠。",
     "Văn chương đệ nhất trong thiên hạ", ""),
    ("#03 Hoàng Quán Chi", "P0013_R", "P0014_L",
     "註：公母夜汲，井見星落水，飲而有娠，遂生公。",
     "Chú thích: Bà mẹ ông đêm ra giếng gánh nước, thấy ngôi sao sa vào thùng nước, uống mà mang thai rồi sinh ra ông.", ""),

    # ==================== #4 NGUYỄN QUANG MINH ====================
    ("#04 Nguyễn Quang Minh", "P0014_R", "P0015_L",
     "聖元元年庚辰科太學生。",
     "Năm Thánh Nguyên thứ nhất - khoa Canh Thìn (1400) Thái học sinh - một người", ""),
    ("#04 Nguyễn Quang Minh", "P0014_R", "P0014_R",
     "阮光明",
     "Nguyễn Quang Minh", ""),
    ("#04 Nguyễn Quang Minh", "P0014_R", "P0015_L",
     "下安決社人。",
     "Người xã Hạ Yên Quyết", ""),
    ("#04 Nguyễn Quang Minh", "P0014_R", "P0015_L",
     "仕至內侍行遣。",
     "Quan đến Nội thị hành khiển.", ""),
    ("#04 Nguyễn Quang Minh", "P0014_R", "P0015_L",
     "按下姥蘇公、雲耕社公、安決阮公，登科錄所不載。",
     "Xét thấy: Tô Hiến Thành ở xã Hạ Mỗ và Nguyễn Quang Minh ở Hạ Yên Quyết. Sách Đăng khoa lục không thấy chép.",
     "Sách Hán in '社公' (vốn 杜公 Đỗ Kính Tu), bản dịch bỏ sót vế Đỗ Kính Tu"),
    ("#04 Nguyễn Quang Minh", "P0014_R", "P0015_L",
     "蓋當辰試無定年，辰或作輟。",
     "Do lúc ấy thi chưa có năm nhất định. Có lúc thi, có lúc lại thôi.", ""),
    ("#04 Nguyễn Quang Minh", "P0014_R", "P0015_L",
     "史館無有歷科編次，故登科錄但記中數，而姓名多缺焉。",
     "Cho nên Đăng khoa lục chỉ chép số đỗ, mà họ tên còn thiếu nhiều.", ""),
    ("#04 Nguyễn Quang Minh", "P0014_R", "P0015_L",
     "質之該等社賢祠、神祠、邑志，確有可據。",
     "Chúng tôi đã chất chính, thăm dò tài thần từ ấp chỉ, văn chỉ trong các xã ấy, quả có thể căn cứ được.", ""),
    ("#04 Nguyễn Quang Minh", "P0014_R", "P0015_L",
     "蓋橋懷德府登科錄及府學碑備焉。",
     "Kể cả Đăng khoa lục Hoài Đức và bia phủ học phủ Hoài Đức để bổ sung.", ""),

    # ==================== #5 PHAN PHU TIÊN ====================
    ("#05 Phan Phu Tiên", "P0015_R", "P0016_L",
     "順天二年己酉明經科。",
     "Thuận Thiên năm thứ 2 Kỷ Dậu mở khoa Minh Kinh bác sĩ (1429)", ""),
    ("#05 Phan Phu Tiên", "P0015_R", "P0015_R",
     "潘孚先",
     "Phan Phu Tiên", ""),
    ("#05 Phan Phu Tiên", "P0015_R", "P0016_L",
     "已太學生胡朝。",
     "Thái học sinh dưới thời nhà Hồ", ""),
    ("#05 Phan Phu Tiên", "P0015_R", "P0016_L",
     "東鄂社人，字信臣，號默軒。",
     "Người xã Đông Ngạc, tự Tín Thần, hiệu Mặc Hiên.", ""),
    ("#05 Phan Phu Tiên", "P0015_R", "P0016_L",
     "戊辰官天長安撫副使。",
     "Năm Mậu Thìn làm quan: Thiên Trường An phủ phó sứ.", ""),
    ("#05 Phan Phu Tiên", "P0015_R", "P0016_L",
     "陞國子博士。",
     "Thăng lên Quốc tử bác sĩ.", ""),
    ("#05 Phan Phu Tiên", "P0015_R", "P0016_L",
     "延寧間知史院。",
     "Quãng năm Diên Ninh ông làm Tri sử viện.", ""),
    ("#05 Phan Phu Tiên", "P0015_R", "P0016_L",
     "編撰史記，自陳太尊至明人還國，凡十卷，及撰定國朝律令。",
     "Ông biên soạn sách Sử ký từ lúc vua Trần Thái Tông đến buổi người Minh về nước, gồm 10 quyển và soạn định ra \"Quốc triều luật lệnh\".", ""),
    ("#05 Phan Phu Tiên", "P0015_R", "P0016_R",
     "有越音群賢精選詩賦集行于世。",
     "Có sách Việt Âm, Quần hiền trinh tuyển thi phú tập lưu hành ở đời.", ""),
    ("#05 Phan Phu Tiên", "P0015_R", "P0016_R",
     "文選有上越音詩表。",
     "Văn tuyển có bài biểu dâng vua - tập Việt thư.", ""),

    # ==================== HỌC VỊ TIẾN SĨ ĐỜI SAU ====================
    ("Học vị Tiến sĩ đời sau", "P0016_R", "P0016_R",
     "進士以下",
     "Học vị Tiến sĩ đời sau", ""),
    ("Học vị Tiến sĩ đời sau", "P0016_R", "P0017_L",
     "按三魁之始稱於陳朝。",
     "Tên gọi Tiến sĩ là Tam khôi bắt đầu từ triều Trần.", ""),
    ("Học vị Tiến sĩ đời sau", "P0016_R", "P0017_L",
     "中選者第一曰狀元，第二曰榜眼，第三曰探花，其下曰黃甲。",
     "Người trúng tuyển thứ nhất là Trạng Nguyên, thứ hai là Bảng Nhãn, thứ ba là Thám Hoa; dưới đến Hoàng Giáp.", ""),
    ("Học vị Tiến sĩ đời sau", "P0016_R", "P0017_L",
     "黎大寶年間始賜進士，改狀元、榜眼、探花為一甲進士及第一、二、三名，正榜為二甲進士出身，附榜為三甲同進士出身。",
     "Năm Đại Bảo (1442) triều Lê đặt ra Tiến sĩ, đổi Trạng Nguyên, Bảng Nhãn, Thám Hoa là nhất giáp Tiến sĩ cập đệ nhất, nhị, tam danh; Chính bảng là đệ nhị giáp Tiến sĩ xuất thân; Phụ bảng là Tam giáp đồng Tiến sĩ xuất thân.",
     "Bỏ chú thích năm (1442) chen trong văn bản Hán"),
    ("Học vị Tiến sĩ đời sau", "P0016_R", "P0017_L",
     "是集但於姓名上題一甲、二甲、三甲等字，以從省文。",
     "Tập tục này chỉ biên họ tên ở trên đề nhất giáp, nhị giáp và tam giáp cho ngắn gọn.", ""),

    # ==================== #6 TẠ TỬ ĐIÊN ====================
    ("#06 Tạ Tử Điên", "P0017_L", "P0017_R",
     "太和六年戊辰科一員。",
     "Thái Hoà năm thứ 6, Khoa Mậu Thìn (1448) - một người", ""),
    ("#06 Tạ Tử Điên", "P0017_L", "P0017_L",
     "三甲謝子顛",
     "Tam giáp Tạ Tử Điên", ""),
    ("#06 Tạ Tử Điên", "P0017_L", "P0017_R",
     "倚羅社人。",
     "Người xã Ỷ La (không ghi năm sinh năm mất)", ""),
    ("#06 Tạ Tử Điên", "P0017_L", "P0017_R",
     "原貫雲耕（厚愛村）。",
     "Nguyên quán Vân Canh", ""),
    ("#06 Tạ Tử Điên", "P0017_L", "P0017_R",
     "光順壬午充貢部副使。",
     "Năm Nhâm Ngọ niên hiệu Quang Thuận, ông là Phó sứ đoàn cống bộ", ""),
    ("#06 Tạ Tử Điên", "P0017_R", "P0017_R",
     "仕至參政。",
     "Làm Quan đến chức Tham chính.", ""),
    ("#06 Tạ Tử Điên", "P0017_R", "P0017_R",
     "移居于羅浮。",
     "Di cư về làng La Phù.", ""),
    ("#06 Tạ Tử Điên", "P0017_R", "P0017_R",
     "今羅浮姓謝皆其後也。",
     "Nay họ Tạ ở xã La Phù đều là con cháu ông", ""),

    # ==================== #7 NGUYỄN THẾ AM ====================
    ("#07 Nguyễn Thế Am", "P0018_L", "P0018_L",
     "太和十一年癸酉科一員。",
     "Năm thứ 11 niên hiệu Thái Hoà, Khoa Quý Dậu (1453) - một người", ""),
    ("#07 Nguyễn Thế Am", "P0018_L", "P0018_L",
     "三甲阮世庵",
     "Tam giáp Nguyễn Thế Am", ""),
    ("#07 Nguyễn Thế Am", "P0018_L", "P0018_L",
     "西姥社人，十九歲中。",
     "Người xã Tây Mỗ, đỗ năm 19 tuổi", ""),
    ("#07 Nguyễn Thế Am", "P0018_L", "P0018_L",
     "仕至轉運使。",
     "Quan đến chức Chuyển vận sứ.", ""),

    # ==================== #8 ĐỖ BÁ LƯỢC ====================
    ("#08 Đỗ Bá Lược", "P0018_R", "P0018_R",
     "光順四年癸未科二員。",
     "Năm thứ tư niên hiệu Quan Thuận - khoa Quý Mùi (1463) - hai người",
     "Sách in 'Quan Thuận' (giữ nguyên mặt chữ sách in)"),
    ("#08 Đỗ Bá Lược", "P0018_R", "P0018_R",
     "三甲杜伯略",
     "Tam giáp Đỗ Bá Lược", ""),
    ("#08 Đỗ Bá Lược", "P0018_R", "P0018_R",
     "永畿社人。",
     "Quê xã Vĩnh Kỳ.", ""),
    ("#08 Đỗ Bá Lược", "P0018_R", "P0018_R",
     "二十八歲中。",
     "Ông đỗ năm 28 tuổi.", ""),
    ("#08 Đỗ Bá Lược", "P0018_R", "P0018_R",
     "歷仕轉運使、翰林承旨。",
     "Làm quan tới chức chuyển vận sứ, Hàn lâm thừa chỉ", ""),

    # ==================== #9 NGUYỄN TÔNG ====================
    ("#09 Nguyễn Tông", "P0019_L", "P0019_L",
     "三甲阮琮",
     "Tam giáp Nguyễn Tông", ""),
    ("#09 Nguyễn Tông", "P0019_L", "P0019_L",
     "義路社人。",
     "Người xã Nghĩa Lộ.", ""),
    ("#09 Nguyễn Tông", "P0019_L", "P0019_L",
     "仕至奉天府尹。",
     "Làm quan tới chức Phụng thiên Phủ Doãn.", ""),
    ("#09 Nguyễn Tông", "P0019_L", "P0019_L",
     "按義路社黎朝屬青威縣，今押入本縣之羅內總。",
     "Thời Lê thuộc huyện Thanh Oai, nay sáp nhập với tổng La Nội huyện nhà.",
     "Sách Hán in '押入' (phiên âm 'sáp nhập')"),
    ("#09 Nguyễn Tông", "P0019_L", "P0019_L",
     "阮琮、阮爍、阮瑀三公各依科次具錄，不敢岐別也。",
     "Ba ông Nguyễn Tông, Nguyễn Thước, Nguyễn Vũ đều theo khoa thứ mà chép vào đủ không dám phân biệt.", ""),

    # ==================== #10 NGUYỄN NHƯ UYÊN ====================
    ("#10 Nguyễn Như Uyên", "P0019_R", "P0019_R",
     "光順十年己丑科一員。",
     "Năm thứ 10 niên hiệu Quang Thuận - Khoa Kỷ Sửu (1469) - một người.", ""),
    ("#10 Nguyễn Như Uyên", "P0019_R", "P0019_R",
     "二甲阮如淵",
     "Nhị giáp Nguyễn Như Uyên", ""),
    ("#10 Nguyễn Như Uyên", "P0019_R", "P0020_L",
     "下安決社人。",
     "Người xã Hạ Yên Quyết (Nay thuộc làng cót, phường Yên Hoà)", ""),
    ("#10 Nguyễn Như Uyên", "P0019_R", "P0020_L",
     "三十三歲中。",
     "Đỗ năm 33 tuổi", ""),
    ("#10 Nguyễn Như Uyên", "P0019_R", "P0020_L",
     "洪德己亥征盆蠻。",
     "Năm Kỷ Hợi - Hồng Đức, đi đánh Bồn Man",
     "Loại vế Hán '命為行軍諸名記錄' không có trong Lược dịch (chuyển phần thiếu dịch sang tệp AI đánh dấu riêng)"),
    ("#10 Nguyễn Như Uyên", "P0019_R", "P0020_L",
     "歷仕吏部尚書。",
     "Làm Quan: thượng thư bộ Lại.", ""),
    ("#10 Nguyễn Như Uyên", "P0019_R", "P0020_L",
     "掌六部事，兼國子監祭酒，入侍經筵。",
     "Giữ việc cả sáu bộ, kiêm chức Quốc tử giám Tế tửu, Nhập thị kinh diên.", ""),
    ("#10 Nguyễn Như Uyên", "P0019_R", "P0020_L",
     "致仕。",
     "Nghỉ hưu", ""),

    # ==================== #11 NGUYỄN LAN ====================
    ("#11 Nguyễn Lan", "P0020_L", "P0020_L",
     "三甲阮蘭",
     "Tam giáp Nguyễn Lan",
     "Loại dòng '洪德三年壬辰科一員' chưa được dịch trong Lược dịch (chuyển phần thiếu dịch sang tệp AI đánh dấu riêng)"),
    ("#11 Nguyễn Lan", "P0020_L", "P0020_L",
     "義都社人。",
     "Người xã Nghĩa Đô (nay là phường Nghĩa Đô thuộc quận Cầu Giấy).", ""),
    ("#11 Nguyễn Lan", "P0020_L", "P0020_L",
     "三十歲中。",
     "Đỗ năm 30 tuổi", ""),
    ("#11 Nguyễn Lan", "P0020_L", "P0020_L",
     "仕至刑科都給事中。",
     "Làm Quan chức Hình khoa Đô cấp sự trung", ""),

    # ==================== #12 ÔNG NGHĨA ĐẠT ====================
    ("#12 Ông Nghĩa Đạt", "P0020_R", "P0020_R",
     "洪德六年乙未科四員。",
     "Năm thứ 6 niên hiệu Hồng Đức - Khoa Ất Mùi (1475) - bốn người", ""),
    ("#12 Ông Nghĩa Đạt", "P0020_R", "P0020_R",
     "一甲榜眼翁義達",
     "Nhất giáp Bảng nhãn Ông Nghĩa Đạt", ""),
    ("#12 Ông Nghĩa Đạt", "P0020_R", "P0020_R",
     "富家社人，洪德十七年丙午奉正使，謝賜幣。",
     "Người xã Phú Gia - Năm Hồng Đức thứ 17, Bính Ngọ (1476) đi sứ sang nhà Minh. Làm chánh sứ. Tạ ơn ban tiền.",
     "Sách in '(1476)' cho Hồng Đức 17 Bính Ngọ (thực ra 1486; giữ nguyên mặt chữ sách in)"),
    ("#12 Ông Nghĩa Đạt", "P0020_R", "P0020_R",
     "仕至副都御史。",
     "Làm Quan chức Phó đô ngự sử", ""),
    ("#12 Ông Nghĩa Đạt", "P0020_R", "P0021_L",
     "伊社諸鄉貢姓翁者皆其後也。",
     "Con cháu ông ở xứ ấy đều mang họ Ông.", ""),
    ("#12 Ông Nghĩa Đạt", "P0020_R", "P0021_L",
     "今改姓公。",
     "Nay đổi ra họ Công.", ""),

    # ==================== #13 ĐỖ TRÍ TRUNG ====================
    ("#13 Đỗ Trí Trung", "P0021_L", "P0021_L",
     "二甲杜致中",
     "Nhị giáp Đỗ Trí Trung", ""),
    ("#13 Đỗ Trí Trung", "P0021_L", "P0021_L",
     "下姥社人，三十歲中。",
     "Người xã Hạ Mỗ. Đỗ năm 37 tuổi.",
     "Chênh số học thuật trong sách in: Hán '三十歲中' (30) vs Lược dịch '37 tuổi' (giữ nguyên mặt chữ sách in)"),
    ("#13 Đỗ Trí Trung", "P0021_L", "P0021_L",
     "歷仕寺卿，入內左侍郎。",
     "Làm Quan đến chức Tự Khanh; nhập nội Tả thị lang", ""),
    ("#13 Đỗ Trí Trung", "P0021_L", "P0021_L",
     "登科錄作致忠。",
     "Đăng khoa lục chép là: Trí Trung (chữ Trung này có chữ tâm ở dưới, nghĩa là trung thành, chữ Trung trên không có chữ tâm ở dưới, nghĩa là giữa).", ""),

    # ==================== #14 NGUYỄN QUAN HIỀN ====================
    ("#14 Nguyễn Quan Hiền", "P0021_R", "P0021_R",
     "三甲阮觀賢",
     "Tam giáp Nguyễn Quan Hiền", ""),
    ("#14 Nguyễn Quan Hiền", "P0021_R", "P0021_R",
     "永畿社人。",
     "Người xã Vĩnh Kỳ", ""),
    ("#14 Nguyễn Quan Hiền", "P0021_R", "P0021_R",
     "景統戊午充貢部正使。",
     "Năm Mậu Ngọ niên hiệu Cảnh Thống (1498) ông sung chánh sứ đoàn cống bộ", ""),
    ("#14 Nguyễn Quan Hiền", "P0021_R", "P0021_R",
     "歷陞刑部右侍郎。",
     "Dần tăng lên hữu thị lang bộ Hình",
     "Sách in 'Dần tăng lên' (giữ nguyên mặt chữ sách in)"),
    ("#14 Nguyễn Quan Hiền", "P0021_R", "P0021_R",
     "登科錄作翠會社人。",
     "Đăng khoa lục chép người xã Thuý Hội", ""),
    ("#14 Nguyễn Quan Hiền", "P0021_R", "P0021_R",
     "二十九歲中。",
     "Ông đỗ năm 29 tuổi", ""),

    # ==================== #15 HOÀNG THIỆU ====================
    ("#15 Hoàng Thiệu", "P0022_L", "P0022_L",
     "三甲黃邵",
     "Tam giáp Hoàng Thiệu", ""),
    ("#15 Hoàng Thiệu", "P0022_L", "P0022_L",
     "西姥社人，屋安隴。",
     "Người xã Tây Mỗ - Nhà ở xã An Lũng", ""),
    ("#15 Hoàng Thiệu", "P0022_L", "P0022_L",
     "三十三歲中。",
     "Đỗ năm 33 tuổi (1475) Khoa thi Ất Mùi", ""),
    ("#15 Hoàng Thiệu", "P0022_L", "P0022_L",
     "乙巳官吏部都給事中，行稅驛丞等職。",
     "Quan: Năm Ất Tỵ giữ chức Đô cấp sự trung bộ Lại, kiêm các chức thuế",
     "Lược dịch lược nghĩa '驛丞' (chú giải ở mục Ghi chú phía dưới)"),
    ("#15 Hoàng Thiệu", "P0022_L", "P0022_L",
     "除銓例仕刑部尚書。",
     "Theo lệ thăng tuyển làm thượng thư bộ Hình.", ""),
    ("#15 Hoàng Thiệu", "P0022_L", "P0022_L",
     "致仕。",
     "Nghỉ hưu", ""),

    # ==================== #16 NGUYỄN DUY TRINH ====================
    ("#16 Nguyễn Duy Trinh", "P0022_R", "P0022_R",
     "洪德十二年辛丑科一員。",
     "Năm Hồng Đức thứ 12 - Khoa Tân Sửu (1481) - một người", ""),
    ("#16 Nguyễn Duy Trinh", "P0022_R", "P0022_R",
     "二甲阮維禎",
     "Nhị giáp Nguyễn Duy Trinh", ""),
    ("#16 Nguyễn Duy Trinh", "P0022_R", "P0022_R",
     "上葛社人。",
     "Người xã Thượng Cát", ""),
    ("#16 Nguyễn Duy Trinh", "P0022_R", "P0022_R",
     "三十九歲中。",
     "Đỗ năm 39 tuổi.", ""),
    ("#16 Nguyễn Duy Trinh", "P0022_R", "P0022_R",
     "景統庚申官刑部左侍郎。",
     "Năm Canh Thân, niên hiệu Cảnh Thống làm quan Tả thị lang bộ Hình.", ""),
    ("#16 Nguyễn Duy Trinh", "P0022_R", "P0022_R",
     "奉正使如明。",
     "Phụng mệnh làm Chánh sứ sang nhà Minh", ""),
    ("#16 Nguyễn Duy Trinh", "P0022_R", "P0022_R",
     "謝賜淳皇祭。",
     "Tạ ơn ban phúng tế Thuần Hoàng.", ""),

    # ==================== #17 NGUYỄN MINH ĐIỀN ====================
    ("#17 Nguyễn Minh Điền", "P0023_L", "P0023_L",
     "洪德二十一年庚戌科一員。",
     "Năm Hồng Đức thứ 21 - Khoa Canh Tuất (1490) - một người", ""),
    ("#17 Nguyễn Minh Điền", "P0023_L", "P0023_L",
     "三甲阮明鈿",
     "Tam giáp Nguyễn Minh Điền", ""),
    ("#17 Nguyễn Minh Điền", "P0023_L", "P0023_L",
     "西就社人。",
     "Người xã Tây Tựu", ""),
    ("#17 Nguyễn Minh Điền", "P0023_L", "P0023_L",
     "三十三歲中，仕至寺卿。",
     "Làm Quan đến Chức Tự Khanh. Đỗ khoa Canh Tuất (1490) năm 33 tuổi.",
     "Gộp 2 vế đảo trật tự giữa Hán và Việt; loại chú giải chen 'Sách Liệt truyện đăng khoa bị khảo / Tam giáp đồng Tiến sĩ xuất thân' (không có đối ứng song ngữ)"),

    # ==================== #18 NGUYỄN VŨ ====================
    ("#18 Nguyễn Vũ", "P0023_R", "P0023_R",
     "景統二年己未科二員。",
     "Năm Cảnh Thống thứ 2 - Khoa Kỷ Mùi (1499) - hai người", ""),
    ("#18 Nguyễn Vũ", "P0023_R", "P0023_R",
     "二甲阮瑀",
     "Nhị giáp Nguyễn Vũ", ""),
    ("#18 Nguyễn Vũ", "P0023_R", "P0023_R",
     "義路社人。",
     "Người xã Nghĩa Lộ (nay là thôn Nghĩa Lộ, xã Yên Nghĩa)", ""),
    ("#18 Nguyễn Vũ", "P0023_R", "P0023_R",
     "仕至右侍郎，入侍經筵，兼國子司業。",
     "Làm quan tới chức Hữu Thị Lang, Nhập thị Kinh Diên kiêm Quốc tử tư nghiệp (đứng thứ hai trong Quốc tử giám), ông đỗ năm 1499, đời Lê Hiến Tông.", ""),
    ("#18 Nguyễn Vũ", "P0023_R", "P0024_L",
     "琮之子。",
     "Là con Nguyễn Tông.", ""),
    ("#18 Nguyễn Vũ", "P0023_R", "P0024_L",
     "由黎朝屬青威縣。",
     "Triều Lê, Nghĩa Lộ thuộc Thanh Oai.", ""),

    # ==================== #19 NGUYỄN XUÂN NHAM ====================
    ("#19 Nguyễn Xuân Nham", "P0024_L", "P0024_L",
     "三甲阮春巖",
     "Tam giáp Nguyễn Xuân Nham", ""),
    ("#19 Nguyễn Xuân Nham", "P0024_L", "P0024_L",
     "下安決社人。",
     "Người xã Hạ Yên Quyết", ""),
    ("#19 Nguyễn Xuân Nham", "P0024_L", "P0024_L",
     "仕至參政，如淵之侄。",
     "Làm quan chức Tham chính - Là cháu họ Như Uyên", ""),

    # ==================== #20 ĐOÀN NHÂN THỤC ====================
    ("#20 Đoàn Nhân Thục", "P0024_R", "P0024_R",
     "景統五年壬戌科一員。",
     "Năm Cảnh Thống thứ 5 - Khoa Nhâm Tuất (1502) - một người", ""),
    ("#20 Đoàn Nhân Thục", "P0024_R", "P0024_R",
     "二甲段仁淑",
     "Nhị giáp Đoàn Nhân Thục", ""),
    ("#20 Đoàn Nhân Thục", "P0024_R", "P0024_R",
     "義都社人。",
     "Người xã Nghĩa Đô (nay là phường Nghĩa Đô, quận Cầu Giấy)", ""),
    ("#20 Đoàn Nhân Thục", "P0024_R", "P0024_R",
     "仕至憲察使。",
     "Quan Hiến sát sứ Đời Lê Hiến Tông", ""),

    # ==================== #21 BÙI DOÃN NGUYÊN ====================
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0025_R",
     "端慶元年乙丑科三員。",
     "Năm Đoan Khánh thứ nhất - Khoa thi Ất Sửu (1505) - ba người", ""),
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0025_L",
     "一甲榜眼裴允元",
     "Nhất giáp Bảng nhãn Bùi Doãn Nguyên", ""),
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0025_R",
     "西姥社人，籍永昌東作，三十二歲中，應制合格。",
     "Người xã Tây Mỗ. Sổ làng Đông Tác, Vĩnh Xương chép: Đỗ năm 32 tuổi. Ứng chế hợp cách.", ""),
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0025_R",
     "光紹間仕翰林侍書。",
     "Khoảng năm Quang Thiệu (1516-1522) đời Lê Chiêu Tông, giữ chức Hàn lâm Thị thư.", ""),
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0026_L",
     "偽莫之亂，昭尊奔清華。",
     "Gặp loạn nhà Mạc. Vua Chiêu Tông nhà Lê phải chạy vào Thanh Hoá.",
     "Chuẩn hóa phồn thể '乱' → '亂'"),
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0026_L",
     "徒步追隨，因病道卒，年五十。",
     "Ông đi theo đường bộ, mắc bệnh trên đường rồi mất ở tuổi 50.", ""),
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0026_L",
     "中興後錄節義，贈尚書，謚純節。",
     "Sau khi nhà Lê trung hưng, lục tặng Tiết Nghĩa - Thượng thư, cho thuỵ là Thuần Tiết.",
     "Chuẩn hóa chữ in nhầm '纆' → '錄'"),
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0026_L",
     "家譜安壽允篤之叔，中場裴允傑即其後也。",
     "Gia phả chép: Ông là chú Bùi Doãn Đốc, xã An Thọ. Bùi Doãn Kiệt là con cháu sau này.", ""),
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0026_L",
     "按登科錄作裴元，永昌人，無允字而不詳社名。",
     "Xét Đăng khoa lục chép: Bùi Nguyên người Vĩnh Xương. Không có chữ Doãn, không có tên xã.",
     "Loại chữ in thừa '纆' trước '錄' trong 登科纆錄"),
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0026_L",
     "登科考作永昌東作。",
     "Đăng khoa khảo: ông là người làng Đông Tác - Vĩnh Xương.", ""),
    ("#21 Bùi Doãn Nguyên", "P0025_L", "P0026_L",
     "今據後裔現貫西姥，且依縣錄舊本隸本縣。",
     "Căn cứ con cháu hiện ở xã Tây Mỗ nên hằng y theo Huyện lục bản cũ rồi chép vào bản huyện.",
     "Chuẩn hóa '纆' → '錄' và phồn thể '旧' → '舊'"),

    # ==================== #22 LƯU VĂN NGUYÊN ====================
    ("#22 Lưu Văn Nguyên", "P0026_L", "P0026_L",
     "二甲劉文源",
     "Nhị giáp Lưu Văn Nguyên", ""),
    ("#22 Lưu Văn Nguyên", "P0026_L", "P0026_L",
     "仁美社人，三十三歲中。",
     "Người xã Nhân Mỹ - Đỗ năm 33 tuổi Đoan Khánh thứ nhất", ""),
    ("#22 Lưu Văn Nguyên", "P0026_L", "P0026_L",
     "官都給事中。",
     "Quan đến Đô cấp sự trung", ""),

    # ==================== #23 NGUYỄN TỬ MỸ ====================
    ("#23 Nguyễn Tử Mỹ", "P0026_R", "P0026_R",
     "三甲阮子美",
     "Tam giáp Nguyễn Tử Mỹ", ""),
    ("#23 Nguyễn Tử Mỹ", "P0026_R", "P0026_R",
     "羅內社人。",
     "Người xã La Nội", ""),
    ("#23 Nguyễn Tử Mỹ", "P0026_R", "P0026_R",
     "二十二歲中。",
     "Đỗ năm 22 tuổi - Thiếu Tuấn", ""),
    ("#23 Nguyễn Tử Mỹ", "P0026_R", "P0026_R",
     "仕至翰林院承旨掌院事。",
     "Làm quan đến chức Hàn lâm viện thừa chỉ.", ""),
    ("#23 Nguyễn Tử Mỹ", "P0026_R", "P0026_R",
     "義山伯。",
     "Tước: Nghĩa Sơn bá", ""),

    # ==================== #24 NGUYỄN VŨ ====================
    ("#24 Nguyễn Vũ", "P0027_L", "P0027_R",
     "洪順六年甲戌科三員。",
     "Năm Hồng Thuận thứ 6 - Khoa thi Giáp Tuất (1514) - ba người", ""),
    ("#24 Nguyễn Vũ", "P0027_L", "P0027_L",
     "二甲阮瑀",
     "Nhị giáp Nguyễn Vũ", ""),
    ("#24 Nguyễn Vũ", "P0027_L", "P0027_R",
     "大姥社人，五十八歲中。",
     "Người xã Đại Mỗ, huyện Từ Liêm - Đỗ năm 58 tuổi", ""),
    ("#24 Nguyễn Vũ", "P0027_L", "P0027_R",
     "初以鄉貢，善草書。",
     "Ông đỗ hương cống, giỏi viết chữ thảo.", ""),
    ("#24 Nguyễn Vũ", "P0027_L", "P0027_R",
     "侍襄翼帝，及帝舉義，首往應之，累官兵部左侍郎，甚見寵幸。",
     "Thờ vua Lê Tương Dực, dần được thăng chức đến Tả thị lang Bộ binh. Ông được vua yêu mến. Năm vua khởi nghĩa, ông theo ngay từ lúc đầu.",
     "Gộp 2 câu đảo trật tự giữa Hán và Việt để bảo toàn 100% trình tự nguyên bản"),
    ("#24 Nguyễn Vũ", "P0027_L", "P0027_R",
     "是科會試文不合格，帝許入庭對，置正榜首。",
     "Năm ấy thi hội, ông làm bài không trúng cách, vua vẫn cho vào dự thi đình. Lấy đỗ chính bảng.", ""),
    ("#24 Nguyễn Vũ", "P0027_L", "P0027_R",
     "擢刑部尚書，兼保天殿大學士、翰林承旨，入侍經筵。",
     "Nhắc lên chức thượng thư bộ Hình Bảo thiên điện Đại học sĩ - Hàn lâm thừa chỉ, vào chầu Kinh diên.",
     "Sách in 'Nhắc lên' (vốn Nhấc lên; giữ nguyên mặt chữ sách in)"),
    ("#24 Nguyễn Vũ", "P0027_L", "P0027_R",
     "逮鄭惟鏟弑逆。",
     "Đến lúc Trịnh Duy Sản thí nghịch.", ""),
    ("#24 Nguyễn Vũ", "P0027_L", "P0027_R-0028_L",
     "公聞變慷慨，謂其子曰：「食君之祿，當死君之難。」亟往赴之，遂為所害。",
     "Ông thấy biến, khẳng khái bảo con rằng: Đã ăn lộc vua nên phải chết với nạn vua, rồi ông đi ngay, gặp bọn Sản, cả vua và ông đều bị giết (1516).", ""),
    ("#24 Nguyễn Vũ", "P0027_L", "P0028_L",
     "時稱節義。",
     "Lúc đó đời khen là tiết nghĩa.",
     "Chuẩn hóa phồn thể '称' → '稱'"),

    # ==================== #25 ĐỖ VĂN HÃNG ====================
    ("#25 Đỗ Văn Hãng", "P0028_L", "P0028_L",
     "三甲杜文沆",
     "Tam giáp Đỗ Văn Hãng", ""),
    ("#25 Đỗ Văn Hãng", "P0028_L", "P0028_L",
     "米池社人，屋富美。",
     "Người xã Mễ Trì. Trú quán tại xã Phú Mỹ (Mỹ Đình)", ""),
    ("#25 Đỗ Văn Hãng", "P0028_L", "P0028_L",
     "仕至侍郎，二十九歲中。",
     "Thi đỗ năm 29 tuổi. Làm quan đến chức Thị lang.",
     "Gộp 2 vế đảo trật tự giữa Hán và Việt để bảo toàn 100% trình tự nguyên bản"),

    # ==================== #26 PHẠM LÂN ĐỊNH ====================
    ("#26 Phạm Lân Định", "P0028_L", "P0028_L",
     "三甲范麟定",
     "Tam giáp Phạm Lân Định", ""),
    ("#26 Phạm Lân Định", "P0028_L", "P0029_L",
     "東鄂社人。",
     "Người xã Đông Ngạc", ""),
    ("#26 Phạm Lân Định", "P0028_L", "P0029_L",
     "歷仕翰林院討校、金吾衛斷事、參議、大理寺卿。",
     "Làm quan chức Hàn lâm viện Thảo hiệu, Kim ngô vệ đoán sự, Tham nghị Đại Lý Tự khanh.", ""),
    ("#26 Phạm Lân Định", "P0028_L", "P0029_L",
     "宣政使，俊良侯。",
     "Tuyên chánh sứ tước Tuấn Lương hầu.", ""),
    ("#26 Phạm Lân Định", "P0028_R", "P0029_L",
     "三十一歲中。",
     "Đỗ năm 31 tuổi, năm Hồng Thuận thứ 6 (1514).", ""),
    ("#26 Phạm Lân Định", "P0028_R", "P0029_L",
     "按是科有阮秉德，年二十二，中三甲。",
     "Năm ấy có Nguyễn Bỉnh Đức tuổi chừng 22 đỗ tam giáp.", ""),
    ("#26 Phạm Lân Định", "P0028_R", "P0029_L",
     "仕莫至尚書、少傅，兼東閣大學士，廉郡公。",
     "Quan tới Thượng thư, Thiếu phó, kiêm Đông Các đại học sĩ, tước Liêm quận công.", ""),
    ("#26 Phạm Lân Định", "P0028_R", "P0029_L",
     "原籍廣德盛光。",
     "Ông người phường Thịnh Quang, huyện Quảng Đức (nay thuộc quận Đống Đa).", ""),
    ("#26 Phạm Lân Định", "P0028_R", "P0029_L",
     "屋香梗，今遺塋在槐市村地分，近苗芽壘。",
     "Ông trú quán ở xã Hương Canh, huyện Từ Liêm, di về gần lũy Miêu Nha thôn Hòe Thị.",
     "Loại '謹附錄之' không có trong Lược dịch (chuyển phần thiếu dịch sang tệp AI đánh dấu riêng)"),

    # ==================== #27 ĐẶNG CÔNG TOẢN ====================
    ("#27 Đặng Công Toản", "P0029_L", "P0029_R",
     "光紹五年庚辰科一員。",
     "Năm quang Thiệu thứ 5 - Khoa Canh Thìn (1520) - một người",
     "Sách in 'quang Thiệu' viết thường chữ q (giữ nguyên mặt chữ sách in)"),
    ("#27 Đặng Công Toản", "P0029_L", "P0029_L",
     "三甲鄧公瓚",
     "Tam giáp Đặng Công Toản", ""),
    ("#27 Đặng Công Toản", "P0029_L", "P0029_R",
     "上安決社人，二十七歲中。",
     "Quê Thượng An Quyết. Đỗ năm 27 tuổi, tức năm 1520", ""),
    ("#27 Đặng Công Toản", "P0029_L", "P0029_R",
     "黎亡仕莫。",
     "Lê mất thờ nhà Mạc.",
     "Loại chú thích đơn ngữ '(Sách LTĐK: Đại Việt lịch triều đăng khoa lục).' (không có đối ứng song ngữ)"),
    ("#27 Đặng Công Toản", "P0029_L", "P0029_R",
     "至刑部左侍郎，行承政使。",
     "Làm quan tới chức Tả thị lang bộ Hình. Hành thừa chánh sứ.",
     "Chuẩn hóa lỗi in '形部' → '刑部'"),
    ("#27 Đặng Công Toản", "P0029_R", "P0030_L",
     "原不拔縣泰拔社，進士陳瑾之後。",
     "Nguyên gốc ở xã Thái Bạt, huyện Bất Bạt, thuộc dòng dõi Tiến sĩ Trần Cẩn.", ""),
    ("#27 Đặng Công Toản", "P0029_R", "P0030_L",
     "其後一支遷仙遊扶董，鄧公郅登狀元。",
     "Về sau một chi rời về Tiên Du, Phù Đổng huyện Gia Lâm; có Đặng Công Chất đỗ Trạng nguyên.",
     "Chuẩn hóa phồn thể '迁' → '遷'"),
    ("#27 Đặng Công Toản", "P0029_R", "P0030_L",
     "一支遷雲耕，李陳瑻、李陳預登進士。",
     "Một chi về Vân Canh có Lý Trần Quán, Lý Trần Dự là hai anh em đều đỗ Tiến sĩ (1766 và 1769).",
     "Chuẩn hóa phồn thể '迁' → '遷' và chính tự '預' (Lý Trần Dự)"),
    ("#27 Đặng Công Toản", "P0029_R", "P0030_L",
     "一支遷安山，鄧陳顓登進士。",
     "Một chi về An Sơn (thuộc phủ Quốc Oai), có Đặng Trần Chuyên đỗ tiến sĩ năm 1848.",
     "Chuẩn hóa phồn thể '迁' → '遷'; loại câu chú thích thêm trong ngoặc '(Một chi về Thượng Yên Quyết...)' (không có đối ứng song ngữ)"),

    # ==================== #28 NGUYỄN TRỌNG OÁNH ====================
    ("#28 Nguyễn Trọng Oánh", "P0030_L", "P0030_R",
     "統元元年癸未科二員。",
     "Năm Thống Nguyên thứ 2 - Khoa thi Quý Mùi (1523) - hai người",
     "Nguyên bản Hán chép '統元元年' kèm chú thích (*) sửa là nhị niên, Lược dịch dùng 'thứ 2'"),
    ("#28 Nguyễn Trọng Oánh", "P0030_L", "P0030_L",
     "二甲阮仲瑩",
     "Nhị giáp Nguyễn Trọng Oánh", ""),
    ("#28 Nguyễn Trọng Oánh", "P0030_L", "P0030_R",
     "永畿社人，屋香梗。",
     "Người xã Vĩnh Kỳ, làm nhà ở Hương Canh.", ""),
    ("#28 Nguyễn Trọng Oánh", "P0030_L", "P0030_R",
     "仕至奉天府尹，伯爵。",
     "Quan: Phụng Thiên Phủ Doãn. Tước bá.",
     "Loại chú thích đơn ngữ 'Không ghi ngày tháng sinh tử.' và 'Hậu duệ là ông Nguyễn Trọng Nhâm (Xuân Thuỷ)' (không có đối ứng song ngữ)"),
    ("#28 Nguyễn Trọng Oánh", "P0030_L", "P0030_R",
     "仁安之父。",
     "Là cha của Nhân An (Tam giáp Tiến sĩ)", ""),
]


def first_page_num(page_str: str) -> int:
    m = re.search(r"\d+", page_str)
    if not m:
        raise ValueError(f"Không tìm thấy số trang trong {page_str!r}")
    return int(m.group())


def build_file02():
    records = []
    for idx, (sec, hp, vp, h_raw, v_raw, note) in enumerate(PAIRS, 1):
        h_clean = unicodedata.normalize("NFC", h_raw.strip())
        v_clean = unicodedata.normalize("NFC", re.sub(r"\s+", " ", v_raw.strip()))
        hp_num = first_page_num(hp)
        vp_num = first_page_num(vp)
        hl = len(CJK_RE.findall(h_clean))
        vl = len(re.findall(r"[A-Za-zÀ-ỹĐđ0-9]+", v_clean))
        non_bmp = "".join(sorted({ch for ch in h_clean if ord(ch) > 0xFFFF}))

        records.append({
            "pair_id": idx,
            "section": sec,
            "han_page": hp,
            "viet_page": vp,
            "han_page_num": hp_num,
            "viet_page_num": vp_num,
            "han_clean": h_clean,
            "viet_clean": v_clean,
            "han_cjk_len": hl,
            "viet_words": vl,
            "ratio": round(vl / hl, 2) if hl else 0.0,
            "non_bmp": non_bmp,
            "note": note,
        })

    # 1. Xuất 03_text_sach/han.txt và viet.txt kèm thẻ [PAGE_XXXX]
    CLEAN_HAN.parent.mkdir(parents=True, exist_ok=True)
    han_lines_with_page = []
    viet_lines_with_page = []
    last_hp = None
    last_vp = None
    for rec in records:
        if rec["han_page_num"] != last_hp:
            han_lines_with_page.append(f"[PAGE_{rec['han_page_num']:04d}]")
            last_hp = rec["han_page_num"]
        han_lines_with_page.append(rec["han_clean"])

        if rec["viet_page_num"] != last_vp:
            viet_lines_with_page.append(f"[PAGE_{rec['viet_page_num']:04d}]")
            last_vp = rec["viet_page_num"]
        viet_lines_with_page.append(rec["viet_clean"])

    CLEAN_HAN.write_text("\n".join(han_lines_with_page) + "\n", encoding="utf-8")
    CLEAN_VIET.write_text("\n".join(viet_lines_with_page) + "\n", encoding="utf-8")

    # 2. Xuất 04_dong_hang/CV17_02_parallel.tsv
    OUT_TSV.parent.mkdir(parents=True, exist_ok=True)
    tsv_lines = [f"{r['han_clean']}\t{r['viet_clean']}" for r in records]
    OUT_TSV.write_text("\n".join(tsv_lines) + "\n", encoding="utf-8")

    # 3. Xuất 04_dong_hang/CV17_02_parallel.xlsx
    wb = Workbook()
    ws = wb.active
    ws.title = "DONG_HANG"
    ws.append(["Hán", "Việt"])

    header_font = Font(name="Calibri", size=12, bold=True)
    han_font = Font(name="SimSun", size=12)
    viet_font = Font(name="Times New Roman", size=12)
    ws["A1"].font = header_font
    ws["B1"].font = header_font
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws["B1"].alignment = Alignment(horizontal="center", vertical="center")

    inline_simsun = InlineFont(rFont="SimSun", sz=12)
    inline_extb = InlineFont(rFont="SimSun-ExtB", sz=12)
    cell_align = Alignment(horizontal="left", vertical="top", wrap_text=True)

    non_bmp_rows = 0
    for row_idx, rec in enumerate(records, start=2):
        h_text = rec["han_clean"]
        v_text = rec["viet_clean"]
        cell_a = ws.cell(row=row_idx, column=1)
        if any(ord(ch) > 0xFFFF for ch in h_text):
            non_bmp_rows += 1
            blocks = []
            buf = []
            cur_extb = None
            for ch in h_text:
                is_extb = ord(ch) > 0xFFFF
                if cur_extb is None:
                    cur_extb = is_extb
                    buf.append(ch)
                elif is_extb == cur_extb:
                    buf.append(ch)
                else:
                    blocks.append(TextBlock(inline_extb if cur_extb else inline_simsun, "".join(buf)))
                    buf = [ch]
                    cur_extb = is_extb
            if buf:
                blocks.append(TextBlock(inline_extb if cur_extb else inline_simsun, "".join(buf)))
            cell_a.value = CellRichText(blocks)
        else:
            cell_a.value = h_text
            cell_a.font = han_font
        cell_a.alignment = cell_align

        cell_b = ws.cell(row=row_idx, column=2, value=v_text)
        cell_b.font = viet_font
        cell_b.alignment = cell_align

    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 76
    ws.freeze_panes = "A2"
    wb.save(OUT_XLSX)

    # 4. Xuất 02_ocr_tho/CV17_02_extraction_audit.csv
    with open(AUDIT_CSV, "w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(
            f,
            fieldnames=[
                "pair_id", "section", "han_page", "viet_page",
                "han_clean", "viet_clean", "han_cjk_len", "viet_words",
                "ratio", "non_bmp", "note",
            ],
        )
        writer.writeheader()
        for rec in records:
            writer.writerow({k: rec[k] for k in writer.fieldnames})

    # ==================== SANITY CHECK & DEEP QA ====================
    errors = []
    raw_tsv_lines = OUT_TSV.read_text(encoding="utf-8").splitlines()
    if len(raw_tsv_lines) != len(records):
        errors.append(f"TSV count mismatch: {len(raw_tsv_lines)} vs {len(records)}")

    for i, line in enumerate(raw_tsv_lines, 1):
        if not line.strip():
            errors.append(f"TSV empty line {i}")
        if line.count("\t") != 1:
            errors.append(f"TSV bad TAB count at line {i}: {line.count(chr(9))}")
        h, v = line.split("\t")
        if not h or not v:
            errors.append(f"TSV empty col at line {i}")
        if any(c.isspace() for c in h):
            errors.append(f"Han contains whitespace at line {i}: {h!r}")
        for ch in h:
            if not (CJK_RE.match(ch) or ch in HAN_ALLOWED_PUNCT):
                errors.append(f"Unexpected Han char {ch!r} (U+{ord(ch):04X}) at line {i}: {h}")
        # Balanced quotes & parens
        if h.count("「") != h.count("」") or h.count("『") != h.count("』") or h.count("（") != h.count("）"):
            errors.append(f"Unbalanced Han quote/paren at line {i}: {h}")
        if v.count('"') % 2 != 0 or v.count("“") != v.count("”") or v.count("(") != v.count(")"):
            errors.append(f"Unbalanced Viet quote/paren at line {i}: {v}")

    # Verify XLSX == TSV 100%
    wb_chk = load_workbook(OUT_XLSX)
    if wb_chk.sheetnames != ["DONG_HANG"]:
        errors.append(f"XLSX bad sheetnames: {wb_chk.sheetnames}")
    ws_chk = wb_chk["DONG_HANG"]
    if ws_chk.max_column != 2 or ws_chk.cell(1, 1).value != "Hán" or ws_chk.cell(1, 2).value != "Việt":
        errors.append("XLSX bad header or column count")
    xlsx_rows = []
    for r in range(2, ws_chk.max_row + 1):
        hv = str(ws_chk.cell(r, 1).value or "")
        vv = str(ws_chk.cell(r, 2).value or "")
        xlsx_rows.append(f"{hv}\t{vv}")
    if xlsx_rows != raw_tsv_lines:
        errors.append(f"XLSX != TSV mismatch ({len(xlsx_rows)} vs {len(raw_tsv_lines)})")

    # Verify 03_text_sach == TSV
    han_clean_only = [l for l in CLEAN_HAN.read_text(encoding="utf-8").splitlines() if not l.startswith("[PAGE_")]
    viet_clean_only = [l for l in CLEAN_VIET.read_text(encoding="utf-8").splitlines() if not l.startswith("[PAGE_")]
    if han_clean_only != [r["han_clean"] for r in records]:
        errors.append("03_text_sach/han.txt != records")
    if viet_clean_only != [r["viet_clean"] for r in records]:
        errors.append("03_text_sach/viet.txt != records")

    # Stats & Outliers
    sec_counts = collections.Counter(r["section"] for r in records)
    unique_pairs = len(set(raw_tsv_lines))
    dup_pairs = [(p, c) for p, c in collections.Counter(raw_tsv_lines).items() if c > 1]
    total_han = sum(r["han_cjk_len"] for r in records)
    total_viet = sum(r["viet_words"] for r in records)
    avg_ratio = round(sum(r["ratio"] for r in records) / len(records), 2)
    outliers = [r for r in records if r["han_cjk_len"] >= 4 and (r["ratio"] < 0.6 or r["ratio"] > 3.5)]
    noted = [r for r in records if r["note"]]

    print("=" * 68)
    print("CV17_02 - TỪ LIÊM ĐẠI KHOA LỤC — BUILD & SANITY CHECK REPORT")
    print("=" * 68)
    print(f"Tổng số cặp chính thức : {len(records)}")
    print(f"Số cặp duy nhất        : {unique_pairs} (lặp: {len(records) - unique_pairs})")
    print(f"Tổng chữ Hán (CJK)     : {total_han:,}")
    print(f"Tổng từ tiếng Việt     : {total_viet:,}")
    print(f"Tỷ lệ Việt/Hán TB      : {avg_ratio}")
    print(f"Số dòng Non-BMP (Ext-B): {non_bmp_rows}")
    print(f"Số lỗi kỹ thuật        : {len(errors)}")
    if dup_pairs:
        print("\nCặp trùng lặp:")
        for p, c in dup_pairs:
            print(f"  x{c}: {p}")
    if outliers:
        print(f"\nCảnh báo tỷ lệ độ dài bất thường ({len(outliers)}):")
        for r in outliers:
            print(f"  #{r['pair_id']:03d} [{r['section']}] ratio={r['ratio']} (H={r['han_cjk_len']}, V={r['viet_words']}): {r['han_clean']} || {r['viet_clean']}")
    print(f"\nSố dòng có ghi chú nguồn/chuẩn hóa ({len(noted)}):")
    for r in noted:
        print(f"  #{r['pair_id']:03d} [{r['section']}]: {r['note']}")
    print("\nPhân bổ theo mục/nhân vật:")
    for s, cnt in sec_counts.items():
        print(f"  {s:28s}: {cnt:2d} cặp")
    if errors:
        print("\nLỖI PHÁT HIỆN:")
        for e in errors:
            print("  ERROR:", e)
        sys.exit(1)
    else:
        print("\n>>> SANITY CHECK PASSED 100%! (0 errors, TSV == XLSX == 03_text_sach) <<<")


if __name__ == "__main__":
    build_file02()
