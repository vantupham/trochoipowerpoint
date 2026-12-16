#!/usr/bin/env python3
"""Sinh ribbon/customUI.xml tu danh muc tro choi (mot noi duy nhat de them tro moi).

    python3 tools/make_ribbon.py ribbon/customUI.xml

Moi nhom la mot nut lon co danh sach tha xuong (40 tro khong vua mot hang nut).
"""
import sys
from xml.sax.saxutils import quoteattr

GROUPS = [
    ("QUIZ", "Đố vui", "ic_loaitru", "Đố vui, trắc nghiệm"),
    ("WORD", "Ô chữ", "ic_ochu", "Ô chữ, từ vựng"),
    ("MATCH", "Ghép nối", "ic_noicap", "Ghép nối, phân loại, sắp xếp"),
    ("LUCK", "Ngẫu nhiên", "ic_vongquay", "May mắn, ngẫu nhiên"),
    ("TEAM", "Thi đua", "ic_bangdiem", "Thi đua đội, công cụ lớp"),
    ("KIDS", "Mầm non", "ic_mamnon", "Nhận biết (mầm non)"),
    ("THINK", "Tư duy", "ic_khobau", "Tư duy, khám phá"),
]

# (ma, ten, nhom, cap hoc, can macro, mo ta)
GAMES = [
    ("DUNGSAI", "Đúng hay sai", "QUIZ", "MN, TH, TrH", False, "Mỗi nhận định một slide, học sinh chọn Đúng hoặc Sai."),
    ("LOAITRU", "Trắc nghiệm loại trừ", "QUIZ", "TH, TrH", False, "Câu hỏi A, B, C, D cho cả lớp giơ bảng con, ai sai ngồi xuống."),
    ("LEOTHANG", "Leo thang câu hỏi", "QUIZ", "TH, TrH", False, "Câu khó dần theo bậc thang điểm, có trợ giúp 50:50."),
    ("BANGO", "Bảng ô điểm", "QUIZ", "TH, TrH", False, "Bảng chủ đề và ô điểm, chọn ô để trả lời câu hỏi."),
    ("HOPQUA", "Hộp quà bí mật", "QUIZ", "MN, TH", False, "Chọn hộp quà, trả lời câu hỏi để mở quà."),
    ("DOHINH", "Đố hình", "QUIZ", "MN, TH, TrH", False, "Nhìn hình (hoặc đọc câu đố) rồi chọn đáp án đúng."),
    ("NEMBONG", "Ném bóng vào rổ", "QUIZ", "TH, TrH", True, "Kéo quả bóng ném vào rổ có đáp án đúng."),
    ("NHANH", "Ai nhanh hơn", "QUIZ", "TH, TrH", False, "Câu hỏi có thanh thời gian đếm ngược."),
    ("OCHU", "Ô chữ", "WORD", "TH, TrH", False, "Ô chữ hàng ngang, từ khóa hàng dọc."),
    ("MANHGHEP", "Mảnh ghép bí ẩn", "WORD", "MN, TH, TrH", False, "Trả lời đúng để lật mảnh ghép, đoán bức ảnh phía sau."),
    ("XEPCHU", "Xếp chữ", "WORD", "TH, TrH", False, "Chữ cái bị xáo trộn, sắp lại thành từ đúng."),
    ("DOANCHU", "Đoán chữ cái", "WORD", "TH, TrH", False, "Đoán từ bí ẩn bằng cách chọn từng chữ cái."),
    ("TIMTU", "Tìm từ trong bảng chữ", "WORD", "TH, TrH", True, "Bảng chữ cái có từ ẩn theo hàng, cột, chéo."),
    ("DIENTU", "Điền từ còn thiếu", "WORD", "TH, TrH", False, "Kéo hoặc bấm chọn từ đúng điền vào chỗ trống trong câu."),
    ("LATTHE", "Lật thẻ trí nhớ", "MATCH", "MN, TH, TrH", False, "Lật hai thẻ để tìm cặp tương ứng."),
    ("LATCAP", "Lật cặp tìm hình", "MATCH", "MN, TH, TrH", True, "Lật hai ô tìm cặp giống nhau, lộ dần ảnh bí ẩn, đoán từ khóa (kiểu Trúc xanh)."),
    ("GHEPTRANH", "Ghép tranh", "MATCH", "MN, TH", True, "Tranh cắt thành 4–12 mảnh, kéo từng mảnh vào đúng chỗ."),
    ("NOICAP", "Nối cặp", "MATCH", "TH, TrH", False, "Nối vế bên trái với vế đúng bên phải, bấm hoặc kéo thả."),
    ("PHANLOAI", "Phân loại", "MATCH", "MN, TH, TrH", False, "Đưa từng mục vào đúng giỏ, bấm hoặc kéo thả."),
    ("SAPXEP", "Sắp xếp thứ tự", "MATCH", "TH, TrH", False, "Sắp xếp các thẻ theo đúng thứ tự, bấm hoặc kéo thả."),
    ("GHEPBONG", "Ghép hình với bóng", "MATCH", "MN", False, "Kéo con vật, đồ vật vào đúng cái bóng (hoặc bấm chọn)."),
    ("GANNHAN", "Gắn nhãn hình", "MATCH", "TH, TrH", False, "Kéo nhãn tới đúng vị trí trên hình (hoặc bấm chọn)."),
    ("VONGQUAY", "Vòng quay may mắn", "LUCK", "MN, TH, TrH", True, "Quay ngẫu nhiên tên, câu hỏi hoặc phần thưởng."),
    ("BOCTHAM", "Bốc thăm", "LUCK", "TH, TrH", True, "Bốc thăm ngẫu nhiên tên học sinh, không trùng lặp."),
    ("COONTAP", "Cờ ôn tập", "LUCK", "TH, TrH", True, "Tung xúc xắc, đi trên bàn cờ, dừng ô nào trả lời câu ô đó."),
    ("HAIQUA", "Hái quả", "LUCK", "MN, TH", False, "Cây táo hoặc chùm bóng bay, mỗi quả là một câu hỏi."),
    ("DUAVEDICH", "Đua về đích", "LUCK", "MN, TH", True, "Các đội tiến dần về đích mỗi khi trả lời đúng."),
    ("BANGDIEM", "Bảng điểm thi đua", "TEAM", "MN, TH, TrH", True, "Bảng điểm 2 đến 6 đội, bấm để cộng trừ điểm."),
    ("KEOCO", "Kéo co kiến thức", "TEAM", "TH, TrH", True, "Hai đội trả lời, sợi dây nghiêng về đội đúng."),
    ("TRONGCAY", "Trồng cây, leo núi", "TEAM", "MN, TH", False, "Mỗi câu đúng cây lớn thêm hoặc leo lên một đoạn."),
    ("CONGCU", "Công cụ lớp học", "TEAM", "MN, TH, TrH", True, "Đồng hồ đếm ngược, chia nhóm ngẫu nhiên, tín hiệu yên lặng."),
    ("CHOTHUAN", "Cho thú ăn", "KIDS", "MN, TH", True, "Bạn thú hỏi, kéo món ăn có đáp án đúng vào miệng bạn."),
    ("HINHGIONG", "Tìm hình giống nhau", "KIDS", "MN", False, "Chọn hình giống hình mẫu."),
    ("DIEMKHAC", "Tìm điểm khác nhau", "KIDS", "MN, TH", False, "Hai tranh gần giống, bấm vào chỗ khác."),
    ("DEMSO", "Đếm và chọn số", "KIDS", "MN", False, "Đếm đồ vật trên tranh, kéo hoặc bấm đúng chữ số."),
    ("NGHETIENG", "Nghe tiếng đoán vật", "KIDS", "MN", False, "Phát âm thanh, bé chọn đúng con vật, đồ vật."),
    ("BIENMAT", "Cái gì biến mất", "KIDS", "MN", False, "Xem nhóm đồ vật, một thứ biến mất, đoán thứ đó."),
    ("NHANBIET", "Nhận biết chữ, số, màu", "KIDS", "MN", False, "Chọn đúng chữ cái, chữ số, màu sắc, hình khối."),
    ("THOATHIEM", "Phòng thoát hiểm", "THINK", "TrH", True, "Giải chuỗi câu đố để lấy mã mở từng cánh cửa."),
    ("KHOBAU", "Truy tìm kho báu", "THINK", "TH, TrH", False, "Bản đồ nhiều trạm, mỗi trạm một thử thách."),
    ("MATTHU", "Giải mật thư", "THINK", "TH, TrH", False, "Giải mã thông điệp: viết ngược, số thay chữ, dời chữ."),
    ("MECUNG", "Mê cung kiến thức", "THINK", "TH, TrH", False, "Mỗi ngã rẽ là một câu hỏi, chọn đúng cửa mới đi tiếp."),
    ("HAITHAT", "Hai thật một giả", "THINK", "TrH", False, "Ba nhận định, tìm câu giả và giải thích."),
    ("CANBANG", "Cân thăng bằng", "THINK", "TH, TrH", True, "Kéo quả cân vào đĩa cho cân thăng bằng, cân nghiêng theo tổng."),
    ("DICHO", "Đi chợ", "THINK", "TH", True, "Kéo tiền vào ví để trả đúng giá món hàng."),
    ("TRUCTG", "Trục thời gian", "THINK", "TH, TrH", True, "Kéo sự kiện vào đúng mốc trên trục thời gian, trục số."),
    ("THEGHINHO", "Thẻ ghi nhớ", "THINK", "TH, TrH", False, "Thẻ hai mặt, bấm để lật."),
]


# Y tuong bien tau noi bat (ban 1.4): hien khi re chuot vao nut tro
IDEAS = {
    "DUNGSAI": "Thần gió đúng sai: cả lớp đứng lên nếu Đúng, ngồi xuống nếu Sai.",
    "LOAITRU": "Đố bằng hình ảnh: chèn hình vào câu hỏi hoặc phương án.",
    "NHANH": "Câu khó 30 giây, câu dễ 10 giây (cột Số giây).",
    "LEOTHANG": "Thi Ai là triệu phú cuối học kì, có trợ giúp 50:50.",
    "HAITHAT": "Làm quen đầu năm: học sinh tự viết 3 câu về bản thân.",
    "DOHINH": "Nhìn chi tiết nhỏ đoán con vật.",
    "MECUNG": "Giải cứu bạn Cú Mèo qua 5 ngã rẽ.",
    "HOPQUA": "Mỗi hộp một phần quà khác: sticker, cộng điểm.",
    "HAIQUA": "Bóng bay cho tiết vui, cây táo cho mùa thu.",
    "BANGO": "Chủ đề theo chương, điểm cao cho câu vận dụng.",
    "MANHGHEP": "Ảnh nhân vật lịch sử, đoán trước khi lật hết mảnh.",
    "KHOBAU": "Trạm theo tổ, làm việc nhóm quanh lớp.",
    "THOATHIEM": "Mã mở cửa là kết quả phép tính.",
    "OCHU": "Từ khóa là tên bài học hôm nay.",
    "XEPCHU": "Từ vựng tiếng Anh theo chủ đề.",
    "DOANCHU": "Tên nhà khoa học, tên thành phố.",
    "DIENTU": "Điền từ vào câu thơ, câu ca dao.",
    "TIMTU": "Tìm tên các loài hoa.",
    "MATTHU": "Mật thư báo bài tập về nhà.",
    "NOICAP": "Nối từ tiếng Anh với hình, học sinh lên kéo thả.",
    "PHANLOAI": "Phân loại rác tái chế và không tái chế.",
    "SAPXEP": "Sắp xếp các bước thí nghiệm.",
    "LATTHE": "Cặp phép tính và kết quả.",
    "LATCAP": "Ảnh danh lam thắng cảnh, mỗi cặp là từ và nghĩa.",
    "CHOTHUAN": "Bạn thỏ hỏi phép cộng trong phạm vi 10.",
    "GHEPTRANH": "Ghép tranh con vật, ghép xong gọi tên.",
    "NEMBONG": "Ôn tập cuối tuần, mỗi tổ ném một lượt.",
    "CANBANG": "Tìm số hạng còn thiếu bằng cái cân.",
    "DICHO": "Mua đồ dùng học tập, trả đúng tiền.",
    "TRUCTG": "Các mốc lịch sử dân tộc.",
    "THEGHINHO": "Ôn công thức trước giờ kiểm tra.",
    "GANNHAN": "Gắn tên bộ phận của cây, của cơ thể.",
    "VONGQUAY": "Quay chọn dạng bài: đọc, viết, nói.",
    "BOCTHAM": "Gọi tên cả năm học, mỗi em một lần.",
    "CONGCU": "Chia nhóm thảo luận kèm đồng hồ 5 phút.",
    "BANGDIEM": "Thi đua cả tuần, mỗi lần bấm +5 điểm.",
    "KEOCO": "Tổ đấu tổ, 7 bước để thắng.",
    "DUAVEDICH": "Đua 4 tổ suốt tiết học.",
    "COONTAP": "4 đội, mỗi ô một câu ôn chương.",
    "TRONGCAY": "Cả lớp cùng giúp bạn leo lên đỉnh núi.",
    "HINHGIONG": "Chủ đề con vật nuôi trong nhà.",
    "GHEPBONG": "Bóng của đồ dùng trong lớp.",
    "DEMSO": "Đếm quả trên cây, từ 1 đến 10.",
    "BIENMAT": "Đồ chơi trong góc lớp.",
    "NHANBIET": "Tìm chữ cái đầu tên bé.",
    "NGHETIENG": "Tiếng kêu con vật, tiếng xe cộ.",
    "DIEMKHAC": "Hai bức tranh lớp học.",
}


def a(v):
    return quoteattr(v)


def build(available):
    games = [g for g in GAMES if g[0] in available]
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           '<customUI xmlns="http://schemas.microsoft.com/office/2006/01/customui">',
           '  <ribbon>', '    <tabs>', '      <tab id="CLG_Tab" label="Trò chơi lớp học">',
           ]
    actions = []
    games_out = ['        <group id="CLG_GrpGames" label="Chọn trò chơi (' + str(len(games)) + ' trò)">']
    for gid, short, icon, full in GROUPS:
        items = [g for g in games if g[2] == gid]
        if not items:
            continue
        games_out.append(f'          <menu id="CLG_Menu_{gid}" label={a(short)} size="large" image="{icon}" itemSize="large" '
                   f'screentip={a(full)} supertip={a(str(len(items)) + " trò. Bấm để chọn, add-in chèn slide nhập liệu.")}>')
        for code, name, _, lv, macro, desc in items:
            d = f"{desc} Cấp học: {lv}. " + ("Cần lưu .pptm." if macro else "Không cần macro.")
            tip = f"{desc} Ý tưởng: {IDEAS[code]} Xem thêm ý tưởng và nút Thử ngay ở Tùy chỉnh > Ý tưởng. Cấp học: {lv}."
            games_out.append(f'            <button id="CLG_{code}" tag="{code}" label={a(name)} image="ic_{code.lower()}" '
                       f'onAction="CLG_OnNew" description={a(d)} screentip={a(name)} supertip={a(tip)}/>')
        games_out.append('          </menu>')
    games_out.append('        </group>')
    actions.append('        <group id="CLG_GrpActions" label="Thao tác">')
    actions.append('          <button id="CLG_Generate" label="Tạo / Cập nhật" size="large" image="ic_generate" onAction="CLG_OnGenerate" screentip="Tạo hoặc cập nhật trò chơi" supertip="Chọn slide nhập liệu (hoặc một slide của trò chơi) rồi bấm để sinh lại các slide trò chơi."/>')
    actions.append('          <button id="CLG_Play" label="Chơi thử" size="large" image="ic_play" onAction="CLG_OnPlay" screentip="Chơi thử" supertip="Trình chiếu từ slide đầu tiên của trò chơi đang chọn."/>')
    actions.append('          <button id="CLG_Customize" label="Tùy chỉnh" size="large" image="ic_customize" onAction="CLG_OnCustomize" screentip="Tùy chỉnh trò chơi" supertip="Mở hộp Tùy chỉnh: giao diện, phông và cỡ chữ, luật chơi, nhãn nút (Tiếng Việt hoặc English). Có xem trước, lưu làm mặc định của bạn."/>')
    actions.append('          <button id="CLG_InsertImage" label="Chèn hình" size="large" image="ic_picture" onAction="CLG_OnInsertImage" screentip="Chèn hình vào bảng nhập liệu" supertip="Bấm vào một ô của bảng nội dung rồi bấm nút này để chọn một hoặc nhiều ảnh. Thẻ, đáp án, mục kéo thả... sẽ hiện bằng hình."/>')
    actions.append('          <menu id="CLG_SwitchMenu" label="Đổi trò" size="large" image="ic_switch" itemSize="normal" screentip="Đổi sang trò khác" supertip="Giữ nguyên nội dung đã nhập, chuyển sang một trò chơi khác.">')
    for gid, short, icon, full in GROUPS:
        items = [g for g in games if g[2] == gid]
        if not items:
            continue
        actions.append(f'            <menuSeparator id="CLG_SwSep_{gid}" title={a(full)}/>')
        for code, name, *_ in items:
            actions.append(f'            <button id="CLG_SW_{code}" tag="{code}" label={a(name)} image="ic_{code.lower()}" onAction="CLG_OnSwitch"/>')
    actions.append('          </menu>')
    # Thu vien, Excel: nut nho xep san 3 nut mot cot, bam mot lan la dung
    actions.append('          <button id="CLG_LibSave" label="Lưu vào thư viện" image="ic_libsave" onAction="CLG_OnLibSave" screentip="Lưu vào thư viện" supertip="Lưu nội dung trò chơi đang chọn (kèm hình) thành file .tcl trong Documents\\TroChoiLopHoc."/>')
    actions.append('          <button id="CLG_LibOpen" label="Mở từ thư viện" image="ic_libopen" onAction="CLG_OnLibOpen" screentip="Mở từ thư viện" supertip="Chọn một file .tcl để tạo lại trò chơi trong bài giảng này."/>')
    actions.append('          <button id="CLG_LibFolder" label="Thư mục thư viện" image="ic_folder" onAction="CLG_OnLibFolder" screentip="Mở thư mục thư viện" supertip="Xem, sao chép hoặc gửi các file .tcl đã lưu."/>')
    actions.append('          <button id="CLG_Import" label="Nhập Excel / CSV" image="ic_import" onAction="CLG_OnImport" screentip="Nhập nội dung từ Excel hoặc CSV" supertip="Chọn file .xlsx hoặc .csv cho bảng nhập liệu đang chọn. Thứ tự cột giống bảng nhập liệu."/>')
    actions.append('          <button id="CLG_Lock" label="Khóa / mở khóa slide" image="ic_lock" onAction="CLG_OnLock" screentip="Khóa slide trò chơi" supertip="Slide đã khóa được giữ nguyên khi bấm Tạo / Cập nhật (chữ, hình, hiệu ứng bạn tự sửa). Bấm lần nữa để mở khóa. Hình bạn tự thêm trên slide chưa khóa cũng được giữ khi tạo lại."/>')
    actions.append('          <button id="CLG_Print" label="In phiếu học tập" image="ic_print" onAction="CLG_OnPrint" screentip="In phiếu học tập và đáp án" supertip="Tạo một tệp mới khổ A4 từ nội dung trò đang chọn: phiếu cho học sinh làm trên giấy và trang đáp án cho giáo viên. In hoặc lưu PDF từ tệp đó."/>')
    actions.append('          <button id="CLG_Sample" label="File Excel mẫu" image="ic_sample" onAction="CLG_OnSample" screentip="Mở file Excel mẫu" supertip="File mẫu có sẵn một trang cho mỗi trò, sửa rồi nhập vào."/>')
    actions.append('          <button id="CLG_Delete" label="Xóa trò chơi" image="ic_delete" onAction="CLG_OnDelete" screentip="Xóa trò chơi" supertip="Xóa slide nhập liệu và các slide của trò chơi đang chọn."/>')
    actions.append('          <separator id="CLG_SepHelp"/>')
    actions.append('          <button id="CLG_Help" label="Hướng dẫn" size="large" image="ic_help" onAction="CLG_OnHelp"/>')
    actions.append('          <button id="CLG_CheckSetup" label="Kiểm tra cài đặt" size="large" image="ic_check" onAction="CLG_OnCheckSetup" screentip="Kiểm tra cài đặt" supertip="Xem phiên bản, thư mục cài, quyền chèn macro, vị trí tin cậy; mở trang tải bản mới."/>')
    actions.append('        </group>')
    out += actions + games_out + ['      </tab>', '    </tabs>', '  </ribbon>', '</customUI>']
    return "\n".join(out) + "\n"


def implemented():
    """Ma tro da co trong GameList cua modMain.bas."""
    import re
    src = open("src/modMain.bas", encoding="utf-8").read()
    m = re.search(r"Public Function GameList\(\).*?End Function", src, re.S)
    return set(re.findall(r'"([A-Z]+)"', m.group(0)))


if __name__ == "__main__":
    have = implemented()
    missing = have - {g[0] for g in GAMES}
    if missing:
        sys.exit("thieu trong danh muc ribbon: " + ", ".join(sorted(missing)))
    open(sys.argv[1], "w", encoding="utf-8").write(build(have))
    print("ok", len(have), "tro ->", sys.argv[1])
