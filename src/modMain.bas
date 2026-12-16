Attribute VB_Name = "modMain"
' ===========================================================================
'  Tro choi lop hoc - Dieu phoi chinh: Ribbon, slide nhap lieu, sinh tro choi
' ===========================================================================
Option Explicit

Public Const APP_VERSION As String = "4.0"
Public Const RELEASE_URL As String = "https://github.com/vantupham/trochoipowerpoint/releases/latest"

' Trang thai dung chung khi dang sinh slide
Public gAt As Long          ' vi tri chen slide tiep theo
Public gCurId As String        ' ma tro choi (tam thoi, co hau to _new)
Public gGame As String      ' ma loai tro choi
Public gTileMark As Boolean ' ban 1.5: bang chon danh dau o da mo (can macro)

' ---------------------------------------------------------------------------
'  Danh muc tro choi
' ---------------------------------------------------------------------------
Public Function GameList() As Variant
    GameList = Array("DUNGSAI", "LOAITRU", "HOPQUA", "NHANH", "BANGO", "DIENTU", "HAIQUA", _
                     "OCHU", "XEPCHU", "DOANCHU", "MANHGHEP", "THEGHINHO", _
                     "LATTHE", "LATCAP", "NOICAP", "PHANLOAI", "SAPXEP", "GHEPTRANH", "CHOTHUAN", "NEMBONG", _
                     "VONGQUAY", "BOCTHAM", "BANGDIEM", "DUAVEDICH", _
                     "DOHINH", "HAITHAT", "LEOTHANG", "MECUNG", "KHOBAU", "MATTHU", "CANBANG", "DICHO", "TRUCTG", _
                     "HINHGIONG", "GHEPBONG", "DEMSO", "BIENMAT", "NHANBIET", "NGHETIENG", "DIEMKHAC", "GANNHAN", _
                     "KEOCO", "TRONGCAY", "COONTAP", "THOATHIEM", "TIMTU", "CONGCU")
End Function

Public Function GameTitle(ByVal g As String) As String
    Select Case g
        Case "DUNGSAI": GameTitle = U("Đúng hay sai")
        Case "LOAITRU": GameTitle = U("Trắc nghiệm loại trừ")
        Case "HOPQUA": GameTitle = U("Hộp quà bí mật")
        Case "OCHU": GameTitle = U("Ô chữ")
        Case "MANHGHEP": GameTitle = U("Mảnh ghép bí ẩn")
        Case "LATTHE": GameTitle = U("Lật thẻ trí nhớ")
        Case "LATCAP": GameTitle = U("Lật cặp tìm hình")
        Case "CHOTHUAN": GameTitle = U("Cho thú ăn")
        Case "GHEPTRANH": GameTitle = U("Ghép tranh")
        Case "NEMBONG": GameTitle = U("Ném bóng vào rổ")
        Case "CANBANG": GameTitle = U("Cân thăng bằng")
        Case "DICHO": GameTitle = U("Đi chợ")
        Case "TRUCTG": GameTitle = U("Trục thời gian")
        Case "VONGQUAY": GameTitle = U("Vòng quay may mắn")
        Case "BANGDIEM": GameTitle = U("Bảng điểm thi đua")
        Case "BANGO": GameTitle = U("Bảng ô điểm")
        Case "NHANH": GameTitle = U("Ai nhanh hơn")
        Case "XEPCHU": GameTitle = U("Xếp chữ")
        Case "DOANCHU": GameTitle = U("Đoán chữ cái")
        Case "DIENTU": GameTitle = U("Điền từ còn thiếu")
        Case "NOICAP": GameTitle = U("Nối cặp")
        Case "PHANLOAI": GameTitle = U("Phân loại")
        Case "SAPXEP": GameTitle = U("Sắp xếp thứ tự")
        Case "THEGHINHO": GameTitle = U("Thẻ ghi nhớ")
        Case "HAIQUA": GameTitle = U("Hái quả")
        Case "BOCTHAM": GameTitle = U("Bốc thăm")
        Case "DUAVEDICH": GameTitle = U("Đua về đích")
        Case "DOHINH": GameTitle = U("Đố hình")
        Case "HAITHAT": GameTitle = U("Hai thật một giả")
        Case "LEOTHANG": GameTitle = U("Leo thang câu hỏi")
        Case "MECUNG": GameTitle = U("Mê cung kiến thức")
        Case "KHOBAU": GameTitle = U("Truy tìm kho báu")
        Case "MATTHU": GameTitle = U("Giải mật thư")
        Case "HINHGIONG": GameTitle = U("Tìm hình giống nhau")
        Case "GHEPBONG": GameTitle = U("Ghép hình với bóng")
        Case "DEMSO": GameTitle = U("Đếm và chọn số")
        Case "BIENMAT": GameTitle = U("Cái gì biến mất")
        Case "NHANBIET": GameTitle = U("Nhận biết chữ, số, màu")
        Case "NGHETIENG": GameTitle = U("Nghe tiếng đoán vật")
        Case "DIEMKHAC": GameTitle = U("Tìm điểm khác nhau")
        Case "GANNHAN": GameTitle = U("Gắn nhãn hình")
        Case "KEOCO": GameTitle = U("Kéo co kiến thức")
        Case "TRONGCAY": GameTitle = U("Trồng cây, leo núi")
        Case "COONTAP": GameTitle = U("Cờ ôn tập")
        Case "THOATHIEM": GameTitle = U("Phòng thoát hiểm")
        Case "TIMTU": GameTitle = U("Tìm từ trong bảng chữ")
        Case "CONGCU": GameTitle = U("Công cụ lớp học")
        Case Else: GameTitle = g
    End Select
End Function

Public Function IsKnownGame(ByVal g As String) As Boolean
    IsKnownGame = (GameTitle(g) <> g)
End Function

Public Function GameNeedsMacro(ByVal g As String) As Boolean
    Select Case g
        Case "VONGQUAY", "BANGDIEM", "BOCTHAM", "DUAVEDICH", "KEOCO", "COONTAP", "THOATHIEM", "TIMTU", "CONGCU"
            GameNeedsMacro = True
        Case Else
            GameNeedsMacro = AlwaysDrag(g)
    End Select
End Function

' Ban 3.2: tro chi choi bang keo tha (luon can macro va o noi)
Public Function AlwaysDrag(ByVal g As String) As Boolean
    Select Case g
        Case "CHOTHUAN", "GHEPTRANH", "NEMBONG", "CANBANG", "DICHO", "TRUCTG": AlwaysDrag = True
    End Select
End Function

' Tro co che do keo tha (tuy chon "Cach choi" o dong thu 3 cua bang tuy chon)
Public Function SupportsDrag(ByVal g As String) As Boolean
    Select Case g
        Case "PHANLOAI", "SAPXEP", "NOICAP", "XEPCHU", "DIENTU", "GHEPBONG", "GANNHAN", "DEMSO"
            SupportsDrag = True
    End Select
End Function

Public Function DragOn(ByVal g As String, ByVal opts As Variant) As Boolean
    Dim n As String
    If Not SupportsDrag(g) Then Exit Function
    n = Norm(CStr(opts(2)))
    DragOn = (InStr(1, n, Norm(U("kéo")), vbBinaryCompare) > 0 Or InStr(1, n, "keo", vbBinaryCompare) > 0)
End Function

' "STAY": de nguyen cho tha, cham khi bam Kiem tra; "BACK": tha sai tra ve ngay
Public Function DropMode(ByVal opts As Variant, Optional ByVal idx As Long = 3) As String
    Dim n As String
    n = Norm(CStr(opts(idx)))
    If InStr(1, n, Norm(U("để")), vbBinaryCompare) > 0 Or InStr(1, n, Norm(U("kiểm")), vbBinaryCompare) > 0 Or InStr(1, n, "kiem", vbBinaryCompare) > 0 Then
        DropMode = "STAY"
    Else
        DropMode = "BACK"
    End If
End Function

Public Function UsesMacro(ByVal g As String, ByVal opts As Variant) As Boolean
    UsesMacro = GameNeedsMacro(g) Or DragOn(g, opts) Or TileMarkOn(g, opts) Or LatCapAuto(g, opts)
End Function

' Ban 1.5: tuy chon "Danh dau o da mo" cua Hop qua, Bang o diem (dong 3), Hai qua (dong 4)
Public Function TileMarkOn(ByVal g As String, ByVal opts As Variant) As Boolean
    Dim k As Long
    Select Case g
        Case "HOPQUA", "BANGO": k = 2
        Case "HAIQUA": k = 3
        Case Else: Exit Function
    End Select
    If Not IsArray(opts) Then Exit Function
    If UBound(opts) < k Then Exit Function
    TileMarkOn = (ChoiceIndex(CStr(opts(k)), Split(U("Không|Có"), "|")) = 2)
End Function

Public Function GameCols(ByVal g As String) As Variant
    Select Case g
        Case "DUNGSAI": GameCols = Array(U("Nhận định"), U("Đáp án (Đúng/Sai)"), U("Giải thích (không bắt buộc)"))
        Case "LOAITRU": GameCols = Array(U("Câu hỏi"), "A", "B", "C", "D", U("Đáp án đúng (A/B/C/D)"))
        Case "HOPQUA": GameCols = Array(U("Câu hỏi"), U("Đáp án"), U("Phần quà (không bắt buộc)"))
        Case "OCHU": GameCols = Array(U("Gợi ý hàng ngang"), U("Đáp án (viết liền)"), U("Vị trí chữ khóa (số)"))
        Case "MANHGHEP": GameCols = Array(U("Câu hỏi"), U("Đáp án"))
        Case "LATTHE": GameCols = Array(U("Thẻ thứ nhất"), U("Thẻ ghép đôi"))
        Case "LATCAP": GameCols = Array(U("Thẻ thứ nhất"), U("Thẻ ghép đôi (trống: giống thẻ thứ nhất)"))
        Case "CHOTHUAN": GameCols = Array(U("Câu hỏi của bạn thú"), U("Món ăn đúng (đáp án)"), U("Món ăn sai 1"), U("Món ăn sai 2 (không bắt buộc)"), U("Món ăn sai 3 (không bắt buộc)"))
        Case "GHEPTRANH": GameCols = Array(U("Tranh (bấm Chèn hình)"), U("Tên tranh, hiện khi ghép xong (không bắt buộc)"), U("Số mảnh: 4, 6, 9, 12 (trống: 6)"))
        Case "CANBANG": GameCols = Array(U("Vật ở đĩa trái (tên, không bắt buộc)"), U("Khối lượng của vật (số)"), U("Các quả cân (số, cách nhau dấu phẩy; số lẻ dùng dấu chấm)"))
        Case "DICHO": GameCols = Array(U("Món hàng (chữ hoặc hình)"), U("Giá (đồng, ví dụ 15000)"))
        Case "TRUCTG": GameCols = Array(U("Sự kiện"), U("Năm (trước Công nguyên ghi số âm)"))
        Case "NEMBONG": GameCols = Array(U("Câu hỏi"), "A", "B", U("C (không bắt buộc)"), U("D (không bắt buộc)"), U("Đáp án đúng (A/B/C/D)"))
        Case "VONGQUAY": GameCols = Array(U("Nội dung ô (tên, câu hỏi, phần thưởng)"))
        Case "BANGDIEM": GameCols = Array(U("Tên đội"))
        Case "BANGO": GameCols = Array(U("Chủ đề"), U("Điểm"), U("Câu hỏi"), U("Đáp án"))
        Case "NHANH": GameCols = Array(U("Câu hỏi"), U("Đáp án"), U("Số giây (trống: mặc định)"))
        Case "XEPCHU": GameCols = Array(U("Từ cần xếp"), U("Gợi ý (không bắt buộc)"))
        Case "DOANCHU": GameCols = Array(U("Từ bí ẩn"), U("Gợi ý"))
        Case "DIENTU": GameCols = Array(U("Câu (dùng ___ cho chỗ trống)"), U("Từ đúng"), U("Từ sai 1"), U("Từ sai 2"), U("Từ sai 3"))
        Case "NOICAP": GameCols = Array(U("Vế A"), U("Vế B (ghép đúng với A)"))
        Case "PHANLOAI": GameCols = Array(U("Mục cần phân loại"), U("Thuộc nhóm"))
        Case "SAPXEP": GameCols = Array(U("Các mục theo ĐÚNG thứ tự, từ trên xuống"))
        Case "THEGHINHO": GameCols = Array(U("Mặt trước"), U("Mặt sau"))
        Case "HAIQUA": GameCols = Array(U("Câu hỏi"), U("Đáp án"))
        Case "BOCTHAM": GameCols = Array(U("Tên (học sinh, nhóm, câu hỏi...)"))
        Case "DUAVEDICH": GameCols = Array(U("Tên đội"))
        Case "DOHINH": GameCols = Array(U("Hình (Chèn hình) hoặc câu đố"), "A", "B", "C", "D", U("Đáp án đúng (A/B/C/D)"))
        Case "HAITHAT": GameCols = Array(U("Nhận định 1"), U("Nhận định 2"), U("Nhận định 3"), U("Câu giả (1/2/3)"), U("Giải thích (không bắt buộc)"))
        Case "LEOTHANG": GameCols = Array(U("Câu hỏi (dễ trước, khó sau)"), "A", "B", "C", "D", U("Đáp án đúng (A/B/C/D)"), U("Điểm (trống: tự tính)"))
        Case "MECUNG": GameCols = Array(U("Câu hỏi tại ngã rẽ"), U("Cửa đúng"), U("Cửa sai 1"), U("Cửa sai 2 (không bắt buộc)"))
        Case "KHOBAU": GameCols = Array(U("Tên trạm"), U("Thử thách (câu hỏi, nhiệm vụ)"), U("Đáp án (không bắt buộc)"))
        Case "HINHGIONG": GameCols = Array(U("Hình mẫu"), U("Hình giống (trống: dùng hình mẫu)"), U("Hình khác 1"), U("Hình khác 2"), U("Hình khác 3 (không bắt buộc)"))
        Case "GHEPBONG": GameCols = Array(U("Hình (PNG nền trong suốt)"), U("Bóng (trống: tự tạo từ hình)"))
        Case "DEMSO": GameCols = Array(U("Đồ vật (hình hoặc chữ)"), U("Số lượng (1–10)"), U("Số sai 1 (trống: tự chọn)"), U("Số sai 2 (trống: tự chọn)"))
        Case "BIENMAT": GameCols = Array(U("Đồ vật 1"), U("Đồ vật 2"), U("Đồ vật 3"), U("Đồ vật 4 (không bắt buộc)"), U("Đồ vật 5 (không bắt buộc)"), U("Đồ vật biến mất (1–5)"))
        Case "NHANBIET": GameCols = Array(U("Yêu cầu (cô đọc)"), U("Đáp án đúng"), U("Sai 1"), U("Sai 2 (không bắt buộc)"), U("Sai 3 (không bắt buộc)"))
        Case "NGHETIENG": GameCols = Array(U("Âm thanh (Chèn hình để chọn .mp3/.wav)"), U("Đáp án đúng"), U("Sai 1"), U("Sai 2 (không bắt buộc)"))
        Case "DIEMKHAC": GameCols = Array(U("Tranh gốc"), U("Tranh có điểm khác"), U("Số điểm khác (1–7)"))
        Case "GANNHAN": GameCols = Array(U("Nhãn (tên bộ phận)"))
        Case "KEOCO": GameCols = Array(U("Câu hỏi"), U("Đáp án"))
        Case "TRONGCAY": GameCols = Array(U("Câu hỏi"), U("Đáp án"))
        Case "COONTAP": GameCols = Array(U("Câu hỏi của ô (ô 1, 2, 3...)"), U("Đáp án"))
        Case "THOATHIEM": GameCols = Array(U("Câu đố của phòng"), U("Mã mở cửa (1–6 chữ số)"), U("Gợi ý (không bắt buộc)"))
        Case "TIMTU": GameCols = Array(U("Từ cần tìm (không dấu khi vào bảng)"), U("Hiện trong danh sách (trống: hiện chính từ đó)"))
        Case "CONGCU": GameCols = Array(U("Tên học sinh (dùng để chia nhóm)"))
        Case "MATTHU": GameCols = Array(U("Thông điệp"), U("Cách mã hóa: 1 = Viết ngược, 2 = Số thay chữ, 3 = Dời chữ"), U("Gợi ý (không bắt buộc)"))
    End Select
End Function

Public Function GameSamples(ByVal g As String) As Variant
    Select Case g
        Case "DUNGSAI"
            GameSamples = Array( _
                Array(U("Con mèo có 4 chân."), U("Đúng"), U("Mèo là động vật bốn chân.")), _
                Array(U("5 + 3 = 9"), U("Sai"), U("5 + 3 = 8.")))
        Case "LOAITRU"
            GameSamples = Array( _
                Array(U("Thủ đô của Việt Nam là?"), U("Hà Nội"), U("Huế"), U("Đà Nẵng"), U("TP. Hồ Chí Minh"), "A"), _
                Array(U("12 × 3 = ?"), "32", "36", "38", "42", "B"))
        Case "HOPQUA"
            GameSamples = Array( _
                Array(U("Kể tên 3 loài hoa."), U("Hoa hồng, hoa cúc, hoa sen..."), U("Một tràng pháo tay!")), _
                Array(U("Số nào lớn nhất: 19, 91, 59?"), "91", U("Một ngôi sao thi đua")))
        Case "OCHU"
            GameSamples = Array( _
                Array(U("Con vật kêu meo meo"), U("CONMEO"), "4"), _
                Array(U("Mùa có hoa đào nở"), U("MUAXUAN"), "6"), _
                Array(U("Loài vật biết bay, có lông vũ"), U("CHIM"), "2"))
        Case "MANHGHEP"
            GameSamples = Array( _
                Array(U("2 + 2 = ?"), "4"), _
                Array(U("Màu của lá cây?"), U("Xanh lá")), _
                Array(U("Con gì kêu ò ó o?"), U("Con gà trống")), _
                Array(U("Một tuần có mấy ngày?"), "7"))
        Case "LATTHE"
            GameSamples = Array( _
                Array("cat", U("con mèo")), _
                Array("dog", U("con chó")), _
                Array("bird", U("con chim")))
        Case "LATCAP"
            GameSamples = Array( _
                Array(U("3 + 4"), "7"), Array(U("2 × 5"), "10"), _
                Array(U("9 − 6"), "3"), Array(U("8 : 2"), "4"), _
                Array(U("6 + 6"), "12"), Array(U("3 × 3"), "9"))
        Case "CHOTHUAN"
            GameSamples = Array( _
                Array(U("3 + 2 bằng mấy?"), "5", "4", "6", ""), _
                Array(U("Con gì kêu meo meo?"), U("Con mèo"), U("Con chó"), U("Con gà"), U("Con vịt")), _
                Array(U("Quả chuối có màu gì khi chín?"), U("Màu vàng"), U("Màu tím"), U("Màu xanh dương"), ""))
        Case "GHEPTRANH"
            GameSamples = Array()
        Case "NEMBONG"
            GameSamples = Array( _
                Array(U("6 × 7 = ?"), "36", "42", "48", "", "B"), _
                Array(U("Thủ đô của Nhật Bản là?"), U("Bắc Kinh"), U("Seoul"), U("Tô-ky-ô"), U("Băng Cốc"), "C"), _
                Array(U("Nước sôi ở bao nhiêu độ C?"), U("100 °C"), U("90 °C"), "", "", "A"))
        Case "CANBANG"
            GameSamples = Array( _
                Array(U("Quả dưa"), "7", "1, 2, 4, 5"), _
                Array(U("Túi gạo"), "10", "2, 3, 5, 6"), _
                Array("", "15", "3, 5, 7, 10"))
        Case "DICHO"
            GameSamples = Array(Array(U("Quyển vở"), "8000"), Array(U("Hộp bút"), "25000"), Array(U("Quả bóng"), "43000"))
        Case "TRUCTG"
            GameSamples = Array( _
                Array(U("Hai Bà Trưng khởi nghĩa"), "40"), _
                Array(U("Ngô Quyền thắng trận Bạch Đằng"), "938"), _
                Array(U("Lý Thái Tổ dời đô về Thăng Long"), "1010"), _
                Array(U("Cách mạng tháng Tám"), "1945"), _
                Array(U("Chiến thắng Điện Biên Phủ"), "1954"))
        Case "VONGQUAY"
            GameSamples = Array(Array(U("Tổ 1")), Array(U("Tổ 2")), Array(U("Tổ 3")), Array(U("Tổ 4")))
        Case "BANGDIEM"
            GameSamples = Array(Array(U("Đội Sao Mai")), Array(U("Đội Hoa Sen")))
        Case "BANGO"
            GameSamples = Array( _
                Array(U("Toán"), "100", U("5 + 7 = ?"), "12"), _
                Array(U("Toán"), "200", U("9 × 6 = ?"), "54"), _
                Array(U("Tiếng Việt"), "100", U("Từ trái nghĩa với “cao” là gì?"), U("thấp")), _
                Array(U("Tiếng Việt"), "200", U("Tiếng Việt có mấy thanh điệu?"), U("6 thanh")), _
                Array(U("Tự nhiên"), "100", U("Con vật nào đẻ trứng: mèo, gà, chó?"), U("Con gà")), _
                Array(U("Tự nhiên"), "200", U("Cây cần gì để lớn lên?"), U("Nước, ánh sáng, không khí, đất")))
        Case "NHANH"
            GameSamples = Array( _
                Array(U("Kể tên 3 con vật sống dưới nước."), U("Cá, tôm, cua..."), "15"), _
                Array(U("8 × 7 = ?"), "56", "10"), _
                Array(U("Thủ đô của nước Pháp là gì?"), U("Pa-ri"), ""))
        Case "XEPCHU"
            GameSamples = Array( _
                Array(U("TRƯỜNG HỌC"), U("Nơi em đến học mỗi ngày")), _
                Array(U("BÚT CHÌ"), U("Dùng để viết, có thể tẩy được")), _
                Array("APPLE", U("Quả táo (tiếng Anh)")))
        Case "DOANCHU"
            GameSamples = Array( _
                Array(U("HOA SEN"), U("Loài hoa mọc trong đầm, được xem là quốc hoa")), _
                Array(U("CẦU VỒNG"), U("Hiện trên bầu trời sau cơn mưa, có bảy màu")), _
                Array("ELEPHANT", U("Con voi (tiếng Anh)")))
        Case "DIENTU"
            GameSamples = Array( _
                Array(U("Mặt trời mọc ở hướng ___."), U("Đông"), U("Tây"), U("Nam"), U("Bắc")), _
                Array(U("Con ___ kêu meo meo."), U("mèo"), U("chó"), U("gà"), ""), _
                Array(U("She ___ a student."), "is", "are", "am", ""))
        Case "NOICAP"
            GameSamples = Array( _
                Array("cat", U("con mèo")), Array("dog", U("con chó")), _
                Array("bird", U("con chim")), Array("fish", U("con cá")))
        Case "PHANLOAI"
            GameSamples = Array( _
                Array(U("Con cá"), U("Sống dưới nước")), Array(U("Con bò"), U("Sống trên cạn")), _
                Array(U("Con tôm"), U("Sống dưới nước")), Array(U("Con gà"), U("Sống trên cạn")), _
                Array(U("Con cua"), U("Sống dưới nước")), Array(U("Con mèo"), U("Sống trên cạn")))
        Case "SAPXEP"
            GameSamples = Array(Array(U("Gieo hạt")), Array(U("Hạt nảy mầm")), Array(U("Cây con lớn lên")), _
                                Array(U("Cây ra hoa")), Array(U("Cây kết quả")))
        Case "THEGHINHO"
            GameSamples = Array( _
                Array(U("Hà Nội"), U("Thủ đô của Việt Nam")), _
                Array("H2O", U("Công thức hóa học của nước")), _
                Array(U("7 × 8"), "56"))
        Case "HAIQUA"
            GameSamples = Array( _
                Array(U("2 + 3 = ?"), "5"), Array(U("Bầu trời ban ngày có màu gì?"), U("Màu xanh")), _
                Array(U("Con gì có vòi dài?"), U("Con voi")), Array(U("Một năm có mấy tháng?"), "12"))
        Case "BOCTHAM"
            GameSamples = Array(Array(U("Nguyễn An")), Array(U("Trần Bình")), Array(U("Lê Chi")), _
                                Array(U("Phạm Dũng")), Array(U("Hoàng Em")))
        Case "DUAVEDICH"
            GameSamples = Array(Array(U("Đội Đỏ")), Array(U("Đội Xanh")), Array(U("Đội Vàng")))
        Case "DOHINH"
            GameSamples = Array( _
                Array(U("Con gì kêu “meo meo”, thích bắt chuột?"), U("Con chó"), U("Con mèo"), U("Con gà"), "", "B"), _
                Array(U("Quả gì vỏ xanh, ruột đỏ, hạt đen, ăn mùa hè?"), U("Quả dưa hấu"), U("Quả cam"), U("Quả chuối"), U("Quả táo"), "A"))
        Case "HAITHAT"
            GameSamples = Array( _
                Array(U("Mặt Trời mọc ở hướng Đông."), U("Nước sôi ở 100 °C (áp suất thường)."), U("Cá voi là loài cá."), "3", U("Cá voi là động vật có vú, thở bằng phổi.")), _
                Array(U("Việt Nam có 63 tỉnh, thành trước năm 2025."), U("Hình vuông có 5 cạnh."), U("Ong làm ra mật."), "2", U("Hình vuông có 4 cạnh bằng nhau.")))
        Case "LEOTHANG"
            GameSamples = Array( _
                Array(U("5 + 4 = ?"), "8", "9", "10", "", "B", ""), _
                Array(U("Thủ đô của Việt Nam là?"), U("Huế"), U("Đà Nẵng"), U("Hà Nội"), U("Cần Thơ"), "C", ""), _
                Array(U("Một năm nhuận có bao nhiêu ngày?"), "364", "365", "366", "367", "C", ""))
        Case "MECUNG"
            GameSamples = Array( _
                Array(U("3 × 4 = ?"), "12", "7", "34"), _
                Array(U("Từ nào viết đúng chính tả?"), U("Xinh đẹp"), U("Sinh đẹp"), ""), _
                Array(U("Con vật nào sống dưới nước?"), U("Con cá"), U("Con mèo"), U("Con gà")))
        Case "KHOBAU"
            GameSamples = Array( _
                Array(U("Rừng xanh"), U("Kể tên 3 loài cây có trong rừng."), U("Ví dụ: lim, thông, tre...")), _
                Array(U("Suối bạc"), U("Nước ở thể rắn gọi là gì?"), U("Nước đá")), _
                Array(U("Hang đá"), U("Cả đội cùng hát một bài về thầy cô."), ""))
        Case "MATTHU"
            GameSamples = Array( _
                Array(U("Học, học nữa, học mãi"), "1", ""), _
                Array(U("Chăm ngoan"), "2", U("A = 1, B = 2...")), _
                Array(U("Đoàn kết"), "3", U("Dời ngược lại 3 chữ cái")))
        Case "HINHGIONG"
            GameSamples = Array( _
                Array(U("hình tròn"), "", U("hình vuông"), U("hình tam giác"), U("hình sao")), _
                Array(U("Bé"), "", U("Bê"), U("Bè"), U("Bẻ")))
        Case "GHEPBONG"
            GameSamples = Array()
        Case "DEMSO"
            GameSamples = Array(Array(U("★"), "3", "", ""), Array(U("●"), "5", "", ""))
        Case "BIENMAT"
            GameSamples = Array( _
                Array(U("màu đỏ"), U("màu vàng"), U("màu xanh"), U("màu tím"), "", "2"), _
                Array(U("hình tròn"), U("hình vuông"), U("hình sao"), U("hình trái tim"), U("hình tam giác"), "4"))
        Case "NHANBIET"
            GameSamples = Array( _
                Array(U("Bé tìm chữ A"), "A", U("Ă"), U("Â"), "", ""), _
                Array(U("Màu đỏ ở đâu?"), U("màu đỏ"), U("màu xanh"), U("màu vàng"), "", ""), _
                Array(U("Hình tam giác ở đâu?"), U("hình tam giác"), U("hình tròn"), U("hình vuông"), "", ""), _
                Array(U("Số 5 ở đâu?"), "5", "2", "8", "", ""))
        Case "NGHETIENG", "DIEMKHAC"
            GameSamples = Array()
        Case "GANNHAN"
            GameSamples = Array(Array(U("Rễ")), Array(U("Thân")), Array(U("Lá")), Array(U("Hoa")))
        Case "KEOCO", "TRONGCAY"
            GameSamples = Array(Array(U("9 + 6 = ?"), "15"), Array(U("Con vật nào là vua của rừng xanh?"), U("Con hổ (sư tử)")), _
                                Array(U("Trái Đất quay quanh gì?"), U("Mặt Trời")), Array(U("Một tuần có mấy ngày?"), "7"))
        Case "COONTAP"
            GameSamples = Array(Array(U("2 × 7 = ?"), "14"), Array(U("Kể tên 3 loài hoa."), ""), Array(U("Thủ đô của Việt Nam?"), U("Hà Nội")), _
                                Array(U("Hát một bài hát."), ""), Array(U("Số liền sau 99 là?"), "100"), Array(U("Con gì có 8 chân?"), U("Con nhện")), _
                                Array(U("Lùi 1 ô? Không! Trả lời: 15 − 8 = ?"), "7"), Array(U("Nước đóng băng ở bao nhiêu độ C?"), "0 °C"))
        Case "THOATHIEM"
            GameSamples = Array( _
                Array(U("Số nhỏ nhất có 3 chữ số là?"), "100", U("Nó có 1 chữ số 1 và 2 chữ số 0")), _
                Array(U("Mã là số ngày trong tháng Hai của năm không nhuận."), "28", ""), _
                Array(U("Ghép chữ số: số chân con gà, số chân con chó, số cánh con chim."), "242", U("Gà 2 chân, chó 4 chân")))
        Case "TIMTU"
            GameSamples = Array(Array(U("mèo"), ""), Array(U("chó"), ""), Array(U("gà"), ""), Array(U("vịt"), ""), Array(U("trâu"), ""), Array(U("ngựa"), U("Con vật kéo xe, chạy nhanh")))
        Case "CONGCU"
            GameSamples = Array(Array(U("Nguyễn An")), Array(U("Trần Bình")), Array(U("Lê Chi")), Array(U("Phạm Dũng")), _
                                Array(U("Hoàng Em")), Array(U("Vũ Giang")), Array(U("Đỗ Hà")), Array(U("Bùi Khang")))
    End Select
End Function

Private Function GameHelp(ByVal g As String) As String
    Dim h As String
    Select Case g
        Case "DUNGSAI": h = U("Mỗi dòng là một nhận định. Cột Đáp án ghi Đúng hoặc Sai. Khi chơi: bấm nút ĐÚNG hoặc SAI để xem phản hồi.")
        Case "LOAITRU": h = U("Mỗi dòng là một câu hỏi 2–4 lựa chọn. Cả lớp ghi đáp án A/B/C/D lên bảng con, ai sai thì ngồi xuống. Bấm nút ĐÁP ÁN để hiện đáp án đúng.")
        Case "HOPQUA": h = U("Mỗi dòng là một hộp quà (2–12 hộp). Khi chơi: chọn hộp, trả lời câu hỏi, bấm ĐÁP ÁN rồi MỞ QUÀ.")
        Case "OCHU": h = U("Mỗi dòng là một hàng ngang (2–12 hàng). Đáp án viết liền không dấu cách. Vị trí chữ khóa là số thứ tự của chữ cái nằm trong cột từ khóa. Khi chơi: bấm số hàng để hiện gợi ý, bấm lần nữa để mở đáp án.")
        Case "MANHGHEP": h = U("Dán (Ctrl+V) một bức ảnh bí ẩn vào slide này. Mỗi dòng là một câu hỏi ứng với một mảnh ghép (2–12). Khi chơi: bấm mảnh, bấm câu hỏi để xem đáp án, bấm lần nữa để lật mảnh.")
        Case "LATTHE": h = U("Mỗi dòng là một cặp thẻ (2–10 cặp), ví dụ từ và nghĩa, phép tính và kết quả. Muốn hai thẻ giống nhau thì nhập giống nhau. Thẻ được xáo ngẫu nhiên mỗi lần bấm Tạo.")
        Case "LATCAP": h = U("Mỗi dòng là một cặp ô (4–10 cặp): chữ, phép tính hoặc hình (Chèn hình). Để trống thẻ ghép đôi thì hai ô giống hệt nhau. Dán (Ctrl+V) ảnh bí ẩn vào slide này, ghi từ khóa ở bảng tùy chọn. Cách chơi 2 (tự động chấm) cần lưu .pptm.")
        Case "CHOTHUAN": h = U("Mỗi dòng một câu hỏi của bạn thú: đáp án đúng và 1–3 đáp án sai, mỗi đáp án là một món ăn (chữ hoặc hình). Khi chơi: kéo món ăn đúng vào miệng bạn thú. Cần lưu .pptm.")
        Case "GHEPTRANH": h = U("Mỗi dòng một bức tranh: bấm vào ô Tranh rồi bấm Chèn hình. Số mảnh 4, 6, 9 hoặc 12. Khi chơi: kéo từng mảnh vào đúng ô trong khung. Cần lưu .pptm.")
        Case "NEMBONG": h = U("Mỗi dòng một câu hỏi có 2–4 phương án A–D và đáp án đúng. Khi chơi: kéo quả bóng vào rổ có đáp án đúng. Cần lưu .pptm.")
        Case "CANBANG": h = U("Mỗi dòng một lần cân: vật ở đĩa trái và khối lượng của nó, các quả cân (2–10 quả, cách nhau dấu phẩy). Phải có cách chọn quả cân bằng đúng khối lượng. Khi chơi: kéo quả cân vào đĩa phải. Cần lưu .pptm.")
        Case "DICHO": h = U("Mỗi dòng một món hàng và giá (đồng). Tờ tiền dùng được và số tờ mỗi loại ở bảng tùy chọn. Khi chơi: kéo tiền vào ví để trả đúng giá. Cần lưu .pptm.")
        Case "TRUCTG": h = U("Mỗi dòng một sự kiện và năm (3–8 sự kiện, mỗi sự kiện một năm khác nhau). Năm trước Công nguyên ghi số âm. Dùng được cho trục số: cột Năm ghi số. Khi chơi: kéo thẻ vào đúng mốc trên trục. Cần lưu .pptm.")
        Case "VONGQUAY": h = U("Mỗi dòng là một ô trên vòng quay (2–16 ô). Trò này dùng macro: hãy lưu bài giảng dạng .pptm.")
        Case "BANGDIEM": h = U("Mỗi dòng là một đội (2–6 đội). Trò này dùng macro: hãy lưu bài giảng dạng .pptm. Có thể đặt slide bảng điểm ở bất kỳ đâu và quay lại bằng liên kết.")
        Case "BANGO": h = U("Mỗi dòng là một ô trên bảng (2–25 ô): tối đa 5 chủ đề, mỗi chủ đề tối đa 5 câu. Điểm để trống sẽ tự đánh 100, 200... Khi chơi: chọn ô, trả lời, bấm ĐÁP ÁN rồi quay về bảng.")
        Case "NHANH": h = U("Mỗi dòng là một câu hỏi tính giờ. Khi chơi: bấm BẮT ĐẦU, đồng hồ chạy, số giây giảm dần từng giây, hết giờ thì hiện HẾT GIỜ. Số giây để trống sẽ lấy giá trị mặc định ở bảng tùy chọn.")
        Case "XEPCHU": h = U("Mỗi dòng là một từ hoặc cụm từ (2–16 chữ cái). Các chữ cái được xáo trộn. Cách chơi Kéo thả (mặc định, lưu bài dạng .pptm): học sinh kéo từng chữ cái vào ô, đúng thì chữ nằm gọn trong ô. Cách chơi Bấm: bấm ĐÁP ÁN để hiện lần lượt từng chữ.")
        Case "DOANCHU": h = U("Mỗi dòng là một từ bí ẩn (tối đa 16 chữ cái) kèm gợi ý. Khi chơi: học sinh đoán chữ cái, bấm phím chữ trên màn hình để mở các ô có chữ đó (không phân biệt dấu).")
        Case "DIENTU": h = U("Mỗi dòng là một câu có chỗ trống ghi bằng ___, một từ đúng và 1–3 từ sai. Khi chơi: kéo từ thả vào câu (Cách chơi 2, cần lưu .pptm) hoặc bấm vào từ (Cách chơi 1); từ đúng sẽ được điền vào câu.")
        Case "NOICAP": h = U("Mỗi dòng là một cặp ghép đúng (2–24 cặp, mỗi slide tối đa 6 cặp). Cột B được xáo trộn. Mặc định chơi Kéo thả: học sinh kéo vế A thả vào vế B đúng (cần lưu .pptm). Cách chơi = Bấm: bấm vào vế A để hiện đường nối tới vế B đúng.")
        Case "PHANLOAI": h = U("Mỗi dòng là một mục (4–16 mục) và tên nhóm của nó (2–4 nhóm). Mặc định chơi Kéo thả: học sinh tự kéo mục vào giỏ (cần lưu .pptm). Cách chơi = Bấm: bấm vào mục để đưa vào đúng giỏ, không cần macro.")
        Case "SAPXEP": h = U("Nhập các mục theo ĐÚNG thứ tự từ trên xuống (3–10 mục). Khi chơi các thẻ được xáo trộn. Mặc định chơi Kéo thả: học sinh kéo thẻ vào ô số thứ tự (cần lưu .pptm). Cách chơi = Bấm: bấm vào thẻ để xem số thứ tự đúng, bấm ĐÁP ÁN để hiện lần lượt.")
        Case "THEGHINHO": h = U("Mỗi dòng là một thẻ hai mặt: từ và nghĩa, câu hỏi và đáp án, khái niệm và định nghĩa... Khi chơi: bấm vào thẻ để lật qua lại.")
        Case "HAIQUA": h = U("Mỗi dòng là một quả trên cây (2–12 quả). Khi chơi: chọn quả, trả lời câu hỏi, bấm ĐÁP ÁN rồi quay về cây.")
        Case "BOCTHAM": h = U("Mỗi dòng là một lá thăm (2–60): tên học sinh, nhóm hoặc câu hỏi. Mỗi lần bấm BỐC THĂM sẽ chọn ngẫu nhiên, mặc định không bốc trùng. Trò này dùng macro: hãy lưu bài giảng dạng .pptm.")
        Case "DUAVEDICH": h = U("Mỗi dòng là một đội (2–6 đội). Bấm +1 để đội tiến một bước, đội đầu tiên về đích sẽ được thông báo. Trò này dùng macro: hãy lưu bài giảng dạng .pptm.")
        Case "DOHINH": h = U("Mỗi dòng là một câu: cột đầu là hình (bấm vào ô rồi bấm Chèn hình) hoặc câu đố bằng chữ, sau đó 2–4 lựa chọn và đáp án đúng A/B/C/D. Khi chơi: bấm vào lựa chọn để kiểm tra.")
        Case "HAITHAT": h = U("Mỗi dòng là một lượt gồm 3 nhận định, trong đó có 1 câu giả. Cột Câu giả ghi 1, 2 hoặc 3. Khi chơi: bấm vào từng nhận định để lật THẬT/GIẢ; lời giải thích hiện cùng câu giả.")
        Case "LEOTHANG": h = U("Mỗi dòng là một bậc thang (3–15 câu), xếp từ dễ đến khó. Điểm để trống sẽ tự đánh 10, 20, 30... Bậc 5, 10, 15 là mốc an toàn. Khi chơi: bấm lựa chọn để kiểm tra, nút 50:50 bỏ bớt hai lựa chọn sai.")
        Case "MECUNG": h = U("Mỗi dòng là một ngã rẽ (2–15): câu hỏi, cửa đúng và 1–2 cửa sai. Các cửa được xáo vị trí. Khi chơi: chọn đúng cửa thì sang ngã rẽ tiếp theo, chọn sai thì vào ngõ cụt và quay lại.")
        Case "KHOBAU": h = U("Mỗi dòng là một trạm trên bản đồ (2–8 trạm): tên trạm, thử thách và đáp án. Khi chơi: bấm trạm đang sáng để nhận thử thách, xong thì về bản đồ đi tiếp; qua hết trạm sẽ mở kho báu.")
        Case "HINHGIONG": h = U("Mỗi dòng một lượt: hình mẫu, hình giống (để trống thì dùng lại hình mẫu) và 1–3 hình khác. Dùng được hình ảnh (Chèn hình), chữ, tên màu (màu đỏ...) hoặc tên hình khối (hình tròn...).")
        Case "GHEPBONG": h = U("Mỗi dòng là một con vật, đồ vật: bấm vào ô Hình rồi bấm Chèn hình. Nên dùng ảnh PNG nền trong suốt: cột Bóng để trống thì add-in tự tạo bóng đen. Bóng của các dòng khác làm lựa chọn sai, nên cần ít nhất 2 dòng (tốt nhất 3).")
        Case "DEMSO": h = U("Mỗi dòng một lượt: đồ vật (hình hoặc biểu tượng như ★ ●), số lượng 1–10. Hai số sai để trống sẽ tự chọn số gần đúng. Khi chơi bé đếm rồi kéo số vào ô dấu hỏi (Cách chơi 2, cần lưu .pptm) hoặc bấm số (Cách chơi 1).")
        Case "BIENMAT": h = U("Mỗi dòng một lượt: 3–5 đồ vật (hình, chữ, màu hoặc hình khối) và số thứ tự đồ vật sẽ biến mất. Khi chơi: bấm NHẮM MẮT, màn che hiện lên rồi đồ vật biến mất; bấm ĐÁP ÁN để nó hiện lại.")
        Case "NHANBIET": h = U("Mỗi dòng một yêu cầu cô đọc cho bé, đáp án đúng và 1–3 lựa chọn sai. Ghi tên màu (màu đỏ, màu xanh lá...) sẽ hiện chấm màu; ghi tên hình (hình tròn, hình vuông, hình tam giác, hình sao, hình trái tim...) sẽ hiện hình khối; chữ và số hiện chữ to.")
        Case "NGHETIENG": h = U("Mỗi dòng một lượt: bấm vào ô Âm thanh rồi bấm Chèn hình để chọn file .mp3/.wav (âm thanh được nhúng vào bài). Đáp án và lựa chọn sai nên là hình ảnh. Khi chơi: bấm NGHE để phát.")
        Case "DIEMKHAC": h = U("Mỗi dòng một cặp tranh (Chèn hình vào hai ô) và số điểm khác. Sau khi Tạo, kéo các vòng tròn đỏ trên tranh bên PHẢI tới đúng chỗ khác nhau rồi bấm Tạo / Cập nhật lần nữa: vùng bấm sẽ khớp theo vòng đỏ.")
        Case "GANNHAN": h = U("Dán (Ctrl+V) hình cần gắn nhãn (cây, cơ thể, bản đồ...) vào slide này. Mỗi dòng là một nhãn (2–10). Sau khi Tạo, kéo các ghim số tới đúng vị trí trên hình rồi bấm Tạo / Cập nhật lần nữa để giữ vị trí.")
        Case "KEOCO": h = U("Mỗi dòng là một câu hỏi (2–50). Đặt tên hai đội và số bước để thắng ở bảng tùy chọn. Khi chơi: đội trả lời đúng thì bấm nút của đội đó, dây nhích một bước; Câu tiếp đổi câu hỏi. Trò này dùng macro: lưu bài dạng .pptm.")
        Case "TRONGCAY": h = U("Mỗi dòng là một câu hỏi (2–20). Kiểu Trồng cây: cây lớn dần, ra quả. Kiểu Leo núi: người leo lên dần tới đỉnh. Khi chơi: trả lời đúng thì bấm ĐÚNG RỒI để hiện đáp án và cây lớn thêm.")
        Case "COONTAP": h = U("Mỗi dòng là câu hỏi của một ô trên bàn cờ (6–30 ô), theo thứ tự ô 1, 2, 3... Chọn số đội 1–4. Khi chơi: bấm TUNG XÚC XẮC, quân cờ tự đi, câu hỏi của ô hiện lên. Trò này dùng macro: lưu bài dạng .pptm.")
        Case "THOATHIEM": h = U("Mỗi dòng là một phòng (2–10): câu đố, mã mở cửa là số 1–6 chữ số, gợi ý nếu có. Khi chơi: bấm phím số rồi MỞ; đúng mã thì cửa mở và hiện nút sang phòng tiếp. Bấm BẮT ĐẦU ở slide đầu để đặt lại các phòng. Trò này dùng macro: lưu bài dạng .pptm.")
        Case "TIMTU": h = U("Mỗi dòng là một từ cần tìm (2–12 từ, mỗi từ tối đa 12 chữ cái). Từ được bỏ dấu, bỏ khoảng trắng khi đưa vào bảng. Cột thứ hai (không bắt buộc) là gợi ý hiện trong danh sách thay cho từ. Trò này dùng macro: lưu bài dạng .pptm.")
        Case "CONGCU": h = U("Một bộ công cụ: đồng hồ đếm ngược, chia nhóm ngẫu nhiên, tín hiệu yên lặng. Mỗi dòng là tên một học sinh để chia nhóm (có thể để trống nếu chỉ dùng đồng hồ). Trò này dùng macro: lưu bài dạng .pptm.")
        Case "MATTHU": h = U("Mỗi dòng là một mật thư. Cách mã hóa: 1 = viết ngược, 2 = số thay chữ (A=1, B=2...), 3 = dời chữ (số bước ở bảng tùy chọn). Thông điệp được bỏ dấu khi mã hóa. Khi chơi: bấm QUY TẮC, GỢI Ý hoặc GIẢI MÃ.")
    End Select
    GameHelp = h & vbCr & U("Thêm dòng: bấm chuột vào bảng, chọn Layout > Insert Below. Có thể nhập từ Excel/CSV bằng nút Nhập Excel. Xong thì bấm ""Tạo / Cập nhật"".")
End Function

' Moi phan tu: Array(ten tuy chon, gia tri mac dinh)
' Cap hoc cua tro: MN chi mam non, TRH chi trung hoc, con lai dung chung
Public Function GameLevel(ByVal g As String) As String
    Select Case g
        Case "HINHGIONG", "GHEPBONG", "DEMSO", "BIENMAT", "NHANBIET", "NGHETIENG": GameLevel = "MN"
        Case "THOATHIEM", "HAITHAT": GameLevel = "TRH"
        Case Else: GameLevel = "ALL"
    End Select
End Function

' Giao dien mac dinh theo cap hoc: 7 = Mam non, 9 = Trung hoc, 1 = Vui nhon
Public Function DefaultThemeIdx(ByVal g As String) As Long
    Select Case GameLevel(g)
        Case "MN": DefaultThemeIdx = 7
        Case "TRH": DefaultThemeIdx = 9
        Case Else: DefaultThemeIdx = 1
    End Select
End Function

Public Function GameOpts(ByVal g As String) As Variant
    Dim common1 As Variant, common2 As Variant
    common1 = Array(U("Tiêu đề trò chơi"), GameTitle(g))
    common2 = Choice(U("Giao diện"), U("Vui nhộn|Biển xanh|Rừng xanh|Kẹo ngọt|Đêm sao|Tối giản|Mầm non|Tiểu học|Trung học"), DefaultThemeIdx(g))
    Select Case g
        Case "OCHU"
            GameOpts = Array(common1, common2, Array(U("Từ khóa (để trống: tự ghép)"), ""), Array(U("Gợi ý từ khóa"), ""))
        Case "MANHGHEP"
            GameOpts = Array(common1, common2, Array(U("Đáp án bức ảnh"), ""))
        Case "CHOTHUAN"
            GameOpts = Array(common1, common2, Choice(U("Bạn thú"), AnimalChoices(), 9), Choice(U("Khi kéo sai"), U("Trả về ngay|Để nguyên, bấm Kiểm tra"), 1))
        Case "GHEPTRANH"
            GameOpts = Array(common1, common2, Choice(U("Hiện tranh mờ làm mẫu trong khung"), U("Không|Có"), 2), Choice(U("Khi kéo sai"), U("Trả về ngay|Để nguyên, bấm Kiểm tra"), 1))
        Case "CANBANG"
            GameOpts = Array(common1, common2, Choice(U("Hiện tổng ở đĩa phải"), U("Có|Không"), 1))
        Case "DICHO"
            GameOpts = Array(common1, common2, Array(U("Các tờ tiền dùng được (nghìn đồng, cách nhau dấu phẩy)"), "1, 2, 5, 10, 20, 50"), Array(U("Số tờ mỗi loại (1–3)"), "2"))
        Case "TRUCTG"
            GameOpts = Array(common1, common2, Choice(U("Hiện năm ở hai đầu trục"), U("Có|Không"), 1), Choice(U("Khi kéo sai"), U("Trả về ngay|Để nguyên, bấm Kiểm tra"), 1))
        Case "NEMBONG"
            GameOpts = Array(common1, common2, Choice(U("Khi kéo sai"), U("Trả về ngay|Để nguyên, bấm Kiểm tra"), 1))
        Case "LATCAP"
            GameOpts = Array(common1, common2, Array(U("Từ khóa của ảnh bí ẩn"), ""), Array(U("Số đội (1–4)"), "2"), _
                             Array(U("Điểm mỗi cặp"), "10"), Array(U("Điểm đoán đúng từ khóa"), "30"), _
                             Choice(U("Cách chơi"), U("Giáo viên tự lật|Tự động chấm (cần lưu .pptm)"), 2))
        Case "BANGDIEM"
            GameOpts = Array(common1, common2, Array(U("Điểm mỗi lần bấm"), "1"))
        Case "NHANH"
            GameOpts = Array(common1, common2, Array(U("Số giây mặc định mỗi câu"), "15"), _
                             Choice(U("Kiểu đồng hồ"), U("Thanh ngang|Vòng tròn"), 2))
        Case "HAIQUA"
            GameOpts = Array(common1, common2, Choice(U("Kiểu"), U("Cây táo|Bóng bay"), 1), _
                             Choice(U("Đánh dấu ô đã mở (cần lưu .pptm)"), U("Không|Có"), 1))
        Case "HOPQUA", "BANGO"
            GameOpts = Array(common1, common2, Choice(U("Đánh dấu ô đã mở (cần lưu .pptm)"), U("Không|Có"), 1))
        Case "BOCTHAM"
            GameOpts = Array(common1, common2, Choice(U("Cho bốc trùng tên"), U("Không|Có"), 1))
        Case "DUAVEDICH"
            GameOpts = Array(common1, common2, Array(U("Số bước về đích (3–30)"), "10"))
        Case "PHANLOAI"
            GameOpts = Array(common1, common2, Choice(U("Cách chơi (kéo thả cần lưu .pptm)"), U("Bấm|Kéo thả"), 2), _
                             Choice(U("Khi kéo sai"), U("Trả về ngay|Để nguyên, bấm Kiểm tra"), 1))
        Case "LEOTHANG"
            GameOpts = Array(common1, common2, Choice(U("Trợ giúp 50:50"), U("Có|Không"), 1))
        Case "XEPCHU"
            GameOpts = Array(common1, common2, Choice(U("Cách chơi (kéo thả cần lưu .pptm)"), U("Bấm|Kéo thả"), 2), _
                             Choice(U("Khi kéo sai"), U("Trả về ngay|Để nguyên, bấm Kiểm tra"), 1))
        Case "SAPXEP", "NOICAP", "DIENTU", "GHEPBONG", "GANNHAN", "DEMSO"
            GameOpts = Array(common1, common2, Choice(U("Cách chơi (kéo thả cần lưu .pptm)"), U("Bấm|Kéo thả"), 2), _
                             Choice(U("Khi kéo sai"), U("Trả về ngay|Để nguyên, bấm Kiểm tra"), 1))
        Case "KEOCO"
            GameOpts = Array(common1, common2, Array(U("Tên đội bên trái"), U("Đội Đỏ")), Array(U("Tên đội bên phải"), U("Đội Xanh")), Array(U("Số bước để thắng (3–10)"), "5"))
        Case "TRONGCAY"
            GameOpts = Array(common1, common2, Choice(U("Kiểu"), U("Trồng cây|Leo núi"), 1))
        Case "COONTAP"
            GameOpts = Array(common1, common2, Array(U("Số đội (1–4)"), "2"))
        Case "CONGCU"
            GameOpts = Array(common1, common2, Array(U("Số nhóm khi chia (2–8)"), "4"), Array(U("Thời gian mặc định (phút)"), "5"))
        Case "MATTHU"
            GameOpts = Array(common1, common2, Array(U("Số bước dời chữ (cách 3, từ 1 đến 25)"), "3"))
        Case Else
            GameOpts = Array(common1, common2)
    End Select
End Function

' Tuy chon chon tu danh sach: o nhan ghi cac so quy doi, o gia tri ghi "1 · Ten"
'  phan tu 0: nhan, 1: gia tri mac dinh, 2: cac lua chon (ngan bang |)
Private Function Choice(ByVal label As String, ByVal choices As String, ByVal defIdx As Long) As Variant
    Dim ch As Variant, i As Long, s As String
    ch = Split(choices, "|")
    s = label & vbCr & U("Gõ số: ")
    For i = 0 To UBound(ch)
        If i > 0 Then s = s & ", "
        s = s & (i + 1) & " = " & ch(i)
    Next i
    Choice = Array(s, ChoiceText(ch, defIdx), choices)
End Function

Public Function ChoiceText(ByVal ch As Variant, ByVal k As Long) As String
    ChoiceText = k & U(" · ") & ch(k - 1)
End Function

' So thu tu lua chon (1..n) tu gia tri giao vien nhap; 0 neu khong hop le
Public Function ChoiceIndex(ByVal v As String, ByVal ch As Variant) As Long
    Dim i As Long, n As String, pv As String, pc As String
    v = Trim$(Replace(v, vbCr, " "))
    If Len(v) = 0 Then Exit Function
    i = 1
    Do While i <= Len(v)
        If Mid$(v, i, 1) Like "#" Then n = n & Mid$(v, i, 1) Else Exit Do
        i = i + 1
    Loop
    If Len(n) > 0 And Len(n) <= 3 Then
        If CLng(n) >= 1 And CLng(n) <= UBound(ch) + 1 Then ChoiceIndex = CLng(n)
        Exit Function
    End If
    ' Gia tri bang chu (bai giang, thu vien cu): so khop khong dau
    pv = Plain(v)
    For i = 0 To UBound(ch)
        If pv = Plain(CStr(ch(i))) Then ChoiceIndex = i + 1: Exit Function
    Next i
    For i = 0 To UBound(ch)
        pc = Plain(CStr(ch(i)))
        If Len(pv) >= 2 Then
            If InStr(1, pc, pv) = 1 Or InStr(1, pv, pc) = 1 Then ChoiceIndex = i + 1: Exit Function
        End If
    Next i
End Function

' Doi cac tuy chon dang so ve ten lua chon (de cac tro doc nhu cu) va ghi lai
' "so · ten" vao bang cho giao vien thay; tra ve thong bao loi neu nhap sai
Public Function NormalizeOpts(ByVal g As String, ByRef opts As Variant, ByVal tbl As Table) As String
    Dim defs As Variant, i As Long, ch As Variant, k As Long, s As String, j As Long, nm As String
    defs = GameOpts(g)
    For i = 0 To UBound(defs)
        If UBound(defs(i)) >= 2 Then
            ch = Split(CStr(defs(i)(2)), "|")
            If Len(Trim$(CStr(opts(i)))) = 0 Then
                k = 1
            Else
                k = ChoiceIndex(CStr(opts(i)), ch)
            End If
            If k = 0 Then
                nm = Split(CStr(defs(i)(0)), vbCr)(0)
                s = ""
                For j = 0 To UBound(ch)
                    s = s & vbCr & "   " & (j + 1) & " = " & ch(j)
                Next j
                NormalizeOpts = U("Tùy chọn """) & nm & U(""" đang ghi """) & CStr(opts(i)) & U(""", chưa đúng.") & vbCr & _
                                U("Hãy gõ một số:") & s
                Exit Function
            End If
            opts(i) = CStr(ch(k - 1))
            On Error Resume Next
            If i + 2 <= tbl.Rows.Count Then
                If tbl.Cell(i + 2, 2).Shape.TextFrame.TextRange.Text <> ChoiceText(ch, k) Then
                    tbl.Cell(i + 2, 2).Shape.TextFrame.TextRange.Text = ChoiceText(ch, k)
                End If
            End If
            On Error GoTo 0
        End If
    Next i
End Function

Private Sub GameLimits(ByVal g As String, ByRef minN As Long, ByRef maxN As Long)
    minN = 2: maxN = 12
    Select Case g
        Case "DUNGSAI", "LOAITRU", "NHANH", "DIENTU", "THEGHINHO": minN = 1: maxN = 50
        Case "XEPCHU", "DOANCHU": minN = 1: maxN = 30
        Case "LATTHE": maxN = 10
        Case "LATCAP": minN = 4: maxN = 10
        Case "CHOTHUAN", "NEMBONG": minN = 1: maxN = 30
        Case "GHEPTRANH": minN = 1: maxN = 10
        Case "CANBANG", "DICHO": minN = 1: maxN = 20
        Case "TRUCTG": minN = 3: maxN = 8
        Case "VONGQUAY", "PHANLOAI": maxN = 16
        Case "BANGDIEM", "DUAVEDICH": maxN = 6
        Case "BANGO": maxN = 25
        Case "NOICAP": maxN = 24
        Case "SAPXEP": minN = 3: maxN = 10
        Case "BOCTHAM": maxN = 60
        Case "DOHINH", "HAITHAT", "MATTHU": minN = 1: maxN = 50
        Case "LEOTHANG": minN = 3: maxN = 15
        Case "MECUNG": maxN = 15
        Case "KHOBAU": maxN = 8
        Case "HINHGIONG", "DEMSO", "BIENMAT", "NHANBIET", "NGHETIENG": minN = 1: maxN = 30
        Case "GHEPBONG": maxN = 20
        Case "DIEMKHAC": minN = 1: maxN = 10
        Case "GANNHAN": maxN = 10
        Case "KEOCO": maxN = 50
        Case "TRONGCAY": maxN = 20
        Case "COONTAP": minN = 6: maxN = 30
        Case "THOATHIEM": maxN = 10
        Case "TIMTU": maxN = 12
        Case "CONGCU": minN = 0: maxN = 60
    End Select
    If g = "PHANLOAI" Then minN = 4
End Sub

' ---------------------------------------------------------------------------
'  Ribbon callbacks
' ---------------------------------------------------------------------------
Public Sub CLG_OnNew(control As Object)
    On Error GoTo fail
    CreateInputSlide control.Tag
    Exit Sub
fail:
    Say U("Có lỗi khi tạo bảng nhập liệu: ") & Err.Description, 16
End Sub

Public Sub CLG_OnGenerate(control As Object)
    GenerateGame
End Sub

Public Sub CLG_OnPlay(control As Object)
    On Error GoTo fail
    PlayTest
    Exit Sub
fail:
    Say U("Không chạy thử được: ") & Err.Description, 16
End Sub

Public Sub CLG_OnDelete(control As Object)
    On Error GoTo fail
    DeleteCurrentGame
    Exit Sub
fail:
    Say U("Không xóa được: ") & Err.Description, 16
End Sub

' ---------------------------------------------------------------------------
'  Ban 3.8: Kiem tra cai dat (phien ban, thu muc, quyen macro, vi tri tin cay)
' ---------------------------------------------------------------------------

Public Sub CLG_OnCheckSetup(control As Object)
    Dim t As String, dir1 As String, a As AddIn, ok As Boolean, sh As Object, v As String, tl As String
    Dim vbom As Boolean, nBad As Long
    On Error Resume Next
    For Each a In Application.AddIns
        If InStr(1, a.FullName, "TroChoiLopHoc", vbTextCompare) > 0 Then dir1 = a.Path
    Next a
    If Len(dir1) = 0 Then dir1 = Environ$("APPDATA") & "\Microsoft\AddIns\TroChoiLopHoc"
    v = Application.Version
    Set sh = CreateObject("WScript.Shell")
    t = U("Phiên bản add-in: ") & APP_VERSION & U("   ·   PowerPoint ") & v & vbCr
    t = t & U("Thư mục cài: ") & dir1 & vbCr & vbCr
    ' Tep di kem
    t = t & CheckLine(Len(Dir$(dir1 & "\CLG_Runtime.bas")) > 0, U("Tệp CLG_Runtime.bas (cho trò có macro)"), nBad)
    t = t & CheckLine(Len(Dir$(dir1 & "\GoiY.txt")) > 0, U("Tệp GoiY.txt (gợi ý)"), nBad)
    t = t & CheckLine(Len(Dir$(dir1 & "\MauNhapLieu.xlsx")) > 0, U("Tệp MauNhapLieu.xlsx (Excel mẫu)"), nBad)
    ' Vi tri tin cay
    tl = ""
    tl = sh.RegRead("HKCU\Software\Microsoft\Office\" & v & "\PowerPoint\Security\Trusted Locations\TroChoiLopHoc\Path")
    t = t & CheckLine(Len(tl) > 0, U("Thư mục cài là vị trí tin cậy"), nBad)
    tl = ""
    tl = sh.RegRead("HKCU\Software\Microsoft\Office\" & v & "\PowerPoint\Security\Trusted Locations\TroChoiLopHoc_BaiGiang\Path")
    If Len(tl) > 0 Then
        t = t & CheckLine(True, U("Thư mục lưu bài tin cậy: ") & tl, nBad)
    Else
        t = t & CheckLine(False, U("Chưa có thư mục lưu bài tin cậy (cài bằng 1_CaiDat.bat để tạo)"), nBad)
    End If
    ' Quyen truy cap du an VBA: thu doc that
    Err.Clear
    Dim n As Long
    n = Application.VBE.VBProjects.Count
    vbom = (Err.Number = 0)
    Err.Clear
    t = t & CheckLine(vbom, IIf(vbom, U("Quyền chèn macro (AccessVBOM): đã bật, dùng được đủ 47 trò"), _
                                      U("Quyền chèn macro (AccessVBOM): chưa bật, chỉ dùng được 32 trò không macro")), nBad)
    t = t & vbCr
    If nBad = 0 Then
        t = t & U("Cài đặt đầy đủ.")
    Else
        t = t & U("Có mục chưa đạt. Cách sửa: đóng PowerPoint, chạy lại 1_CaiDat.bat trong gói cài đặt.")
    End If
    t = t & vbCr & vbCr & U("Mở trang tải bản mới nhất trên GitHub?")
    If Say(t, 4 Or IIf(nBad = 0, 64, 48)) = 6 Then
        CreateObject("Shell.Application").ShellExecute RELEASE_URL
    End If
End Sub

Private Function CheckLine(ByVal good As Boolean, ByVal txt As String, ByRef nBad As Long) As String
    If good Then
        CheckLine = ChrW(10004) & "  " & txt & vbCr
    Else
        CheckLine = ChrW(10006) & "  " & txt & vbCr
        nBad = nBad + 1
    End If
End Function

Public Sub CLG_OnHelp(control As Object)
    Say U("Cách dùng:") & vbCr & _
        U("1. Chọn một trò chơi trên thẻ Trò chơi lớp học. Add-in chèn một slide nhập liệu (slide ẩn, không hiện khi trình chiếu).") & vbCr & _
        U("2. Nhập nội dung vào bảng, có thể dán từ Excel hoặc Word. Ở bảng tùy chọn, các mục có danh sách thì gõ số (ví dụ Cách chơi: 2 = Kéo thả).") & vbCr & _
        U("   Dùng hình: bấm vào một ô của bảng nội dung rồi bấm Chèn hình (chọn được nhiều ảnh, điền lần lượt xuống dưới).") & vbCr & _
        U("3. Bấm Tạo / Cập nhật. Các slide trò chơi được chèn ngay sau slide nhập liệu.") & vbCr & _
        U("4. Bấm Chơi thử để trình chiếu từ slide đầu của trò.") & vbCr & vbCr & _
        U("Muốn sửa: quay lại slide nhập liệu, sửa bảng rồi bấm Tạo / Cập nhật lần nữa.") & vbCr & _
        U("Đổi trò: chuyển nội dung sang trò khác. Thư viện: lưu và mở lại bộ nội dung. Nhập Excel: lấy nội dung từ file Excel hoặc CSV.") & vbCr & _
        U("Trò cần macro (Vòng quay, Bốc thăm, Bảng điểm, Đua về đích, Kéo co, Cờ ôn tập, Phòng thoát hiểm, Tìm từ, Công cụ lớp học, Cho thú ăn, Ghép tranh, Ném bóng vào rổ, Cân thăng bằng, Đi chợ, Trục thời gian), cách chơi Kéo thả và Lật cặp tìm hình tự động chấm cần lưu bài dạng .pptm.") & vbCr & _
        U("Giao diện Mầm non, Tiểu học, Trung học được chọn sẵn theo cấp học của trò; đổi được bằng cách gõ số ở ô Giao diện.") & vbCr & _
        U("Tùy chỉnh: chọn giao diện, phông và cỡ chữ, luật chơi, nhãn nút (Tiếng Việt hoặc English) có xem trước; lưu làm mặc định cho các trò sau.") & vbCr & _
        U("In phiếu học tập: tạo tệp A4 gồm phiếu cho học sinh và trang đáp án từ nội dung trò đang chọn.") & vbCr & _
        U("Sửa tay trên slide trò chơi: hình bạn tự thêm được giữ khi tạo lại; muốn giữ nguyên cả slide thì bấm Khóa / mở khóa slide.") & vbCr & vbCr & _
        U("Trò chơi lớp học, phiên bản ") & APP_VERSION & U(". Miễn phí cho giáo viên.") & vbCr & _
        U("Tác giả: Phạm Văn Tú") & vbCr & _
        U("Xem video hướng dẫn tại kênh YouTube @phamvantu") & vbCr & _
        U("Tải miễn phí tại https://github.com/vantupham/trochoipowerpoint")
End Sub

' ---------------------------------------------------------------------------
'  Slide hien tai
' ---------------------------------------------------------------------------
Public Function CurrentSlide() As Slide
    Dim s As Slide
    On Error Resume Next
    Set s = ActiveWindow.View.Slide
    If s Is Nothing Then Set s = ActiveWindow.Selection.SlideRange(1)
    On Error GoTo 0
    Set CurrentSlide = s
End Function

Public Function FindInputSlide() As Slide
    Dim cur As Slide, s As Slide, id As String
    Set cur = CurrentSlide()
    If cur Is Nothing Then Exit Function
    If cur.Tags(TAG_KIND) = "INPUT" Then
        Set FindInputSlide = cur
        Exit Function
    End If
    id = cur.Tags(TAG_ID)
    If Len(id) = 0 Then Exit Function
    For Each s In ActivePresentation.Slides
        If s.Tags(TAG_KIND) = "INPUT" And s.Tags(TAG_ID) = id Then
            Set FindInputSlide = s
            Exit Function
        End If
    Next s
End Function

' ---------------------------------------------------------------------------
'  Slide nhap lieu
' ---------------------------------------------------------------------------
Public Sub CreateInputSlide(ByVal g As String)
    Dim cur As Slide, idx As Long, s As Slide
    If ActiveWindow Is Nothing Then
        Say U("Hãy mở một bài trình chiếu trước."), 48
        Exit Sub
    End If
    Set cur = CurrentSlide()
    If cur Is Nothing Then idx = ActivePresentation.Slides.Count + 1 Else idx = cur.SlideIndex + 1
    Set s = BuildInputSlide(g, idx, Nothing, Empty, "")
    ActiveWindow.View.GotoSlide s.SlideIndex
End Sub

' Khung Goi y tren slide nhap lieu (chu canh trai, dong dau dam)
Private Function AddTipBox(ByVal s As Slide, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, ByVal tip As String, ByRef th As ThemeT) As Shape
    Dim shp As Shape, txt As String, sz As Single
    txt = U("GỢI Ý TÙY CHỈNH") & vbCr & Replace(Replace(tip, "[", "("), "]", ")")
    sz = FitFont(txt, w - 16, h - 12, FS(10), 7)
    Set shp = AddBox(s, x, y, w, h, RGB(232, 242, 255), txt, sz, RGB(25, 55, 105), th, False, msoShapeRoundedRectangle, RGB(150, 185, 230))
    shp.Name = "CLG_TipBox"
    shp.Tags.Add TAG_ROLE, "TIP"
    With shp.TextFrame
        .VerticalAnchor = msoAnchorTop
        .MarginLeft = 8: .MarginRight = 8: .MarginTop = 6: .MarginBottom = 6
        .TextRange.ParagraphFormat.Alignment = ppAlignLeft
        .TextRange.Paragraphs(1).Font.Bold = msoTrue
        .TextRange.Paragraphs(1).Font.Color.RGB = RGB(31, 95, 191)
    End With
    Set AddTipBox = shp
End Function

' Tao slide nhap lieu tai vi tri idx.
'  data: Collection cac mang chuoi (Nothing: dung du lieu mau)
'  optVals: mang gia tri tuy chon theo thu tu (Empty: mac dinh)
'  keepId: giu ma tro choi cu (de cac slide tro choi van gan voi slide nay)
Public Function BuildInputSlide(ByVal g As String, ByVal idx As Long, ByVal data As Collection, ByVal optVals As Variant, ByVal keepId As String) As Slide
    Dim th As ThemeT, s As Slide, v As String
    Dim cols As Variant, samples As Variant, opts As Variant, row As Variant
    Dim tblShp As Shape, optShp As Shape, nRows As Long, nData As Long, r As Long, c As Long, hint As Shape, cellSize As Single, y As Single
    Dim tip As String, side As Boolean

    ReadSlideSize
    gFontBoost = 1
    th = GetTheme(U("Tối giản"))
    gFlatFill = th.Flat
    If idx > ActivePresentation.Slides.Count + 1 Then idx = ActivePresentation.Slides.Count + 1

    Set s = NewBlankSlide(idx)
    SetBg s, RGB(255, 255, 255)
    s.Tags.Add TAG_KIND, "INPUT"
    s.Tags.Add TAG_GAME, g
    If Len(keepId) > 0 Then s.Tags.Add TAG_ID, keepId Else s.Tags.Add TAG_ID, NewGameId()
    s.SlideShowTransition.Hidden = msoTrue

    AddLabel s, SW * 0.02, SH * 0.01, SW * 0.96, SH * 0.08, U("BẢNG NHẬP LIỆU · ") & UCase$(GameTitle(g)) & U("  (slide ẩn, không trình chiếu)"), FS(20), th.Primary, th, True, ppAlignLeft
    Set hint = AddLabel(s, SW * 0.02, SH * 0.1, SW * 0.5, SH * 0.24, GameHelp(g) & IIf(Len(ImgCols(g)) > 0, vbCr & U("Dùng hình ảnh: bấm vào một ô rồi bấm Chèn hình trên thẻ Trò chơi lớp học."), ""), FS(11), th.Text, th, False, ppAlignLeft)
    hint.Name = "CLG_InputHelp"

    ' Bang tuy chon
    opts = GameOpts(g)
    Set optShp = s.Shapes.AddTable(UBound(opts) + 2, 2, SW * 0.55, SH * 0.1, SW * 0.43, SH * 0.05 * (UBound(opts) + 2))
    optShp.Tags.Add TAG_ROLE, "OPTS"
    optShp.Name = "CLG_Options"
    SetCellText optShp.Table, 1, 1, U("Tùy chọn"), True
    SetCellText optShp.Table, 1, 2, U("Giá trị"), True
    For r = 0 To UBound(opts)
        v = CStr(opts(r)(1))
        If IsArray(optVals) Then
            If r <= UBound(optVals) Then
                If Len(CStr(optVals(r))) > 0 Then v = CStr(optVals(r))
            End If
        End If
        SetCellText optShp.Table, r + 2, 1, CStr(opts(r)(0)), False, 10
        SetCellText optShp.Table, r + 2, 2, v, False
    Next r
    optShp.Table.Columns(1).Width = SW * 0.2
    optShp.Table.Columns(2).Width = SW * 0.23

    ' Bang noi dung
    cols = GameCols(g)
    If data Is Nothing Then
        samples = GameSamples(g)
        Set data = New Collection
        For r = 0 To UBound(samples)
            data.Add samples(r)
        Next r
    End If
    nData = data.Count
    nRows = nData + IIf(g = "BANGDIEM" Or g = "DUAVEDICH", 2, IIf(nData > 20, 2, 6))
    Set tblShp = s.Shapes.AddTable(nRows + 1, UBound(cols) + 1, SW * 0.02, SH * 0.36, SW * 0.96, SH * 0.04 * (nRows + 1))
    tblShp.Tags.Add TAG_ROLE, "DATA"
    tblShp.Name = "CLG_Data"
    ' Bang dai: chu nho hon de vua slide hon
    cellSize = 12
    If nRows > 14 Then cellSize = 10
    If nRows > 24 Then cellSize = 8
    For c = 0 To UBound(cols)
        SetCellText tblShp.Table, 1, c + 1, CStr(cols(c)), True, cellSize
    Next c
    r = 1
    For Each row In data
        r = r + 1
        For c = 0 To UBound(cols)
            If c <= UBound(row) Then
                SetCellText tblShp.Table, r, c + 1, CStr(row(c)), False, cellSize
            Else
                SetCellText tblShp.Table, r, c + 1, "", False, cellSize
            End If
        Next c
    Next row
    For r = nData + 2 To nRows + 1
        For c = 1 To UBound(cols) + 1
            SetCellText tblShp.Table, r, c, "", False, cellSize
        Next c
    Next r
    For r = 1 To tblShp.Table.Rows.Count
        tblShp.Table.Rows(r).Height = FS(cellSize) * 1.6
    Next r

    ' Khung dan anh (Manh ghep, Gan nhan, Lat cap) va khung Goi y tuy chinh
    If g = "MANHGHEP" Or g = "GANNHAN" Or g = "LATCAP" Then
        Set hint = AddBox(s, SW * 0.55, SH * 0.5, SW * 0.43, SH * 0.07, RGB(255, 243, 205), IIf(g = "GANNHAN", U("Dán hình cần gắn nhãn vào slide này (Ctrl+V), đặt ở đâu cũng được"), U("Dán ảnh bí ẩn vào slide này (Ctrl+V), đặt ở đâu cũng được")), FS(11), RGB(102, 77, 3), th, False)
        hint.Name = "CLG_PictureHint"
    End If
    ' Ban 1.4: khung Goi y tuy chinh (slide nhap lieu an khi trinh chieu).
    '  Bang it cot: khung nam ben phai bang; bang nhieu cot: khung duoi bang tuy chon
    side = (UBound(cols) <= 3)
    tip = GoiYTip(g, IIf(side, 3, 1))
    If Len(tip) > 0 Then
        Set hint = AddTipBox(s, SW * 0.55, SH * 0.6, SW * 0.43, SH * 0.17, tip, th)
        If side Then hint.Tags.Add "CLG_SIDE", "1"
    End If
    ' Mac dinh cua toi (neu giao vien da luu)
    CfgInitInput s, g, Not IsArray(optVals)
    ' Ban 3.7: xep lai cho vua slide (do chieu cao that cua bang, thu nho chu khi can)
    FitInputLayout s, nData
    Set BuildInputSlide = s
End Function

' ---------------------------------------------------------------------------
'  Ban 3.7: xep slide nhap lieu vua khung slide
'   - Bang tuy chon (phai): nhan dai thi chu nho, dong "Go so: ..." nho hon nua
'   - Huong dan (trai): chu tu thu nho cho vua o
'   - Bang noi dung (duoi): cot rong theo do dai noi dung; qua cao thi bot dong
'     trong, thu nho chu (12 -> 7); khung Goi y ben phai bang co chieu cao vua cho
' ---------------------------------------------------------------------------
Public Sub FitInputLayout(ByVal s As Slide, ByVal nData As Long)
    Dim opt As Shape, tbl As Shape, helpL As Shape, pic As Shape, tipB As Shape, shp As Shape
    Dim sz As Single, y As Single, bot As Single, gap As Single, rightBot As Single
    Dim tipSide As Boolean, avail As Single, wTot As Single, extra As Long, ok As Boolean, v As Variant
    On Error Resume Next
    bot = SH * 0.975: gap = SH * 0.015
    Set opt = FindTable(s, "OPTS")
    Set tbl = FindTable(s, "DATA")
    If opt Is Nothing Or tbl Is Nothing Then Exit Sub
    For Each shp In s.Shapes
        If shp.Name = "CLG_PictureHint" Then Set pic = shp
        If shp.Tags(TAG_ROLE) = "TIP" Then Set tipB = shp
        If shp.Name = "CLG_InputHelp" Then Set helpL = shp
    Next shp
    If Not tipB Is Nothing Then tipSide = (tipB.Tags("CLG_SIDE") = "1")

    ' 1. Bang tuy chon: cot nhan rong hon, chu nho dan den khi cao toi da 45% slide
    opt.Table.Columns(1).Width = SW * 0.265
    opt.Table.Columns(2).Width = SW * 0.165
    For Each v In Array(10, 9, 8, 7)
        sz = CSng(v)
        OptFont opt.Table, sz
        If opt.Top + opt.Height <= SH * 0.55 Then Exit For
    Next v
    y = opt.Top + opt.Height + gap
    If Not pic Is Nothing Then
        pic.Top = y
        y = pic.Top + pic.Height + gap
    End If
    If Not tipB Is Nothing And Not tipSide Then
        ' Goi y duoi bang tuy chon: chi giu khi con cho (toi thieu 9% slide)
        avail = SH * 0.66 - y
        If avail < SH * 0.09 Then
            tipB.Delete
            Set tipB = Nothing
        Else
            If avail > SH * 0.17 Then avail = SH * 0.17
            FitTip tipB, SW * 0.55, y, SW * 0.43, avail
            y = tipB.Top + tipB.Height + gap
        End If
    End If
    rightBot = y

    ' 2. Huong dan ben trai: vua o tu 10% den day cot phai (it nhat 34%)
    If Not helpL Is Nothing Then
        helpL.TextFrame.WordWrap = msoTrue
        helpL.TextFrame.AutoSize = ppAutoSizeNone
        helpL.Width = SW * 0.51
        avail = rightBot - gap - helpL.Top
        If avail < SH * 0.24 Then avail = SH * 0.24
        helpL.Height = avail
        For Each v In Array(11, 10, 9, 8, 7)
            helpL.TextFrame.TextRange.Font.Size = FS(CSng(v))
            If helpL.TextFrame.TextRange.BoundHeight <= avail Then Exit For
        Next v
        If helpL.Top + avail + gap > y Then y = helpL.Top + avail + gap
    End If

    ' 3. Bang noi dung
    tbl.Top = y
    tbl.Left = SW * 0.02
    If Not tipB Is Nothing And tipSide Then wTot = SW * 0.71 Else wTot = SW * 0.96
    ColWidths tbl.Table, wTot
    extra = tbl.Table.Rows.Count - 1 - nData
    ok = False
    For Each v In Array(12, 11, 10, 9, 8, 7)
        sz = CSng(v)
        DataFont tbl.Table, sz
        ' Bot dong trong (giu it nhat 1) truoc khi phai nho chu hon 10
        Do While tbl.Top + tbl.Height > bot And extra > IIf(sz >= 10, 3, 1)
            tbl.Table.Rows(tbl.Table.Rows.Count).Delete
            extra = extra - 1
        Loop
        If tbl.Top + tbl.Height <= bot Then ok = True: Exit For
    Next v
    Do While tbl.Top + tbl.Height > bot And extra > 1
        tbl.Table.Rows(tbl.Table.Rows.Count).Delete
        extra = extra - 1
    Loop
    ' Van qua cao (du lieu rat dai): keo bang len sat duoi tieu de, che bot huong dan
    If tbl.Top + tbl.Height > bot And tbl.Height <= bot - SH * 0.1 Then
        tbl.Top = bot - tbl.Height
    End If

    ' 4. Goi y ben phai bang noi dung: chieu cao vua cho con lai
    If Not tipB Is Nothing And tipSide Then
        avail = bot - tbl.Top
        If avail > SH * 0.42 Then avail = SH * 0.42
        If avail < SH * 0.12 Then
            tipB.Delete
        Else
            FitTip tipB, SW * 0.75, tbl.Top, SW * 0.23, avail
        End If
    End If
End Sub

Private Sub OptFont(ByVal t As Table, ByVal sz As Single)
    Dim r As Long, tr As TextRange
    On Error Resume Next
    For r = 1 To t.Rows.Count
        Set tr = t.Cell(r, 1).Shape.TextFrame.TextRange
        tr.Font.Size = FS(sz)
        ' Dong "Go so: 1 = ..., 2 = ..." nho hon nhan
        If tr.Paragraphs.Count > 1 Then tr.Paragraphs(2, tr.Paragraphs.Count).Font.Size = FS(sz - 1)
        t.Cell(r, 2).Shape.TextFrame.TextRange.Font.Size = FS(sz + 1)
        t.Cell(r, 1).Shape.TextFrame.MarginTop = 1: t.Cell(r, 1).Shape.TextFrame.MarginBottom = 1
        t.Cell(r, 2).Shape.TextFrame.MarginTop = 1: t.Cell(r, 2).Shape.TextFrame.MarginBottom = 1
        t.Rows(r).Height = FS(sz) * 1.3
    Next r
End Sub

Private Sub DataFont(ByVal t As Table, ByVal sz As Single)
    Dim r As Long, c As Long
    On Error Resume Next
    For r = 1 To t.Rows.Count
        For c = 1 To t.Columns.Count
            With t.Cell(r, c).Shape.TextFrame
                .TextRange.Font.Size = FS(sz)
                .MarginTop = IIf(sz < 11, 1, 2): .MarginBottom = IIf(sz < 11, 1, 2)
            End With
        Next c
        t.Rows(r).Height = FS(sz) * 1.5
    Next r
End Sub

' Cot rong theo do dai noi dung (tieu de va du lieu), moi cot it nhat 7% tong
Private Sub ColWidths(ByVal t As Table, ByVal wTot As Single)
    Dim c As Long, r As Long, n As Long, w() As Single, sumW As Single, L As Long, mx As Long, minW As Single
    On Error Resume Next
    n = t.Columns.Count
    ReDim w(1 To n)
    For c = 1 To n
        mx = 6
        For r = 1 To t.Rows.Count
            L = Len(t.Cell(r, c).Shape.TextFrame.TextRange.Text)
            If r = 1 Then L = L * 0.8
            If L > mx Then mx = L
        Next r
        If mx > 40 Then mx = 40
        w(c) = mx
        sumW = sumW + mx
    Next c
    minW = wTot * 0.07
    If minW * n > wTot Then minW = wTot / n
    For c = 1 To n
        t.Columns(c).Width = minW + (wTot - minW * n) * w(c) / sumW
    Next c
End Sub

Private Sub FitTip(ByVal b As Shape, ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    Dim v As Variant
    On Error Resume Next
    b.Left = x: b.Top = y: b.Width = w: b.Height = h
    For Each v In Array(10, 9, 8, 7)
        b.TextFrame.TextRange.Font.Size = FS(CSng(v))
        If b.TextFrame.TextRange.BoundHeight <= h - 10 Then Exit For
    Next v
End Sub

Private Sub SetCellText(ByVal tbl As Table, ByVal r As Long, ByVal c As Long, ByVal text As String, ByVal header As Boolean, Optional ByVal size As Single = 12)
    With tbl.Cell(r, c).Shape.TextFrame
        If size < 12 Then
            .MarginTop = 1: .MarginBottom = 1
        End If
        With .TextRange
            .Text = text
            .Font.Name = "Arial"
            .Font.Size = FS(size)
            .Font.Bold = IIf(header, msoTrue, msoFalse)
        End With
    End With
End Sub

Public Function FindTable(ByVal s As Slide, ByVal role As String) As Shape
    Dim shp As Shape
    For Each shp In s.Shapes
        If shp.HasTable Then
            If shp.Tags(TAG_ROLE) = role Then
                Set FindTable = shp
                Exit Function
            End If
        End If
    Next shp
End Function

Public Function ReadRows(ByVal tbl As Table) As Collection
    Dim rows As New Collection, r As Long, c As Long, arr() As String, anyText As Boolean
    For r = 2 To tbl.Rows.Count
        ReDim arr(0 To tbl.Columns.Count - 1)
        anyText = False
        For c = 1 To tbl.Columns.Count
            arr(c - 1) = CleanText(tbl.Cell(r, c).Shape.TextFrame.TextRange.Text)
            If Len(arr(c - 1)) > 0 Then anyText = True
        Next c
        If anyText Then rows.Add arr
    Next r
    Set ReadRows = rows
End Function

Public Function ReadOpts(ByVal tbl As Table) As Variant
    Dim arr() As String, r As Long
    ReDim arr(0 To 9)
    For r = 2 To tbl.Rows.Count
        If r - 2 <= 9 Then arr(r - 2) = CleanText(tbl.Cell(r, 2).Shape.TextFrame.TextRange.Text)
    Next r
    ReadOpts = arr
End Function

Public Function FindPicture(ByVal s As Slide) As Shape
    Dim shp As Shape
    For Each shp In s.Shapes
        If Len(shp.Tags(TAG_IMG)) > 0 Then
            ' anh cua muc dang hinh, khong phai anh bi an
        ElseIf shp.Type = msoPicture Or shp.Type = msoLinkedPicture Then
            Set FindPicture = shp
            Exit Function
        End If
        If shp.Type = msoPlaceholder Then
            If shp.PlaceholderFormat.ContainedType = msoPicture Then
                Set FindPicture = shp
                Exit Function
            End If
        End If
    Next shp
End Function

' ---------------------------------------------------------------------------
'  Sinh tro choi
' ---------------------------------------------------------------------------
' Slide tro choi moi, chen tai gAt
Public Function NewGameSlide(ByRef th As ThemeT) As Slide
    Dim s As Slide
    Set s = NewBlankSlide(gAt)
    gAt = gAt + 1
    DecorateSlide s, th
    s.Tags.Add TAG_KIND, "GAME"
    s.Tags.Add TAG_ID, gCurId
    s.Tags.Add TAG_GAME, gGame
    s.SlideShowTransition.AdvanceOnClick = msoFalse
    s.SlideShowTransition.Hidden = msoFalse
    Set NewGameSlide = s
End Function

Public Sub GenerateGame()
    Dim inS As Slide, dataShp As Shape, optShp As Shape
    Dim rows As Collection, opts As Variant, th As ThemeT, title As String
    Dim g As String, id As String, err1 As String, minN As Long, maxN As Long
    Dim firstIdx As Long

    On Error GoTo fail
    If ActiveWindow Is Nothing Then Exit Sub
    Set inS = FindInputSlide()
    If inS Is Nothing Then
        Say U("Hãy chọn slide nhập liệu (hoặc một slide của trò chơi) rồi bấm Tạo / Cập nhật."), 48
        Exit Sub
    End If
    ReadSlideSize
    g = inS.Tags(TAG_GAME)
    id = inS.Tags(TAG_ID)
    Set dataShp = FindTable(inS, "DATA")
    Set optShp = FindTable(inS, "OPTS")
    If dataShp Is Nothing Or optShp Is Nothing Then
        Say U("Không tìm thấy bảng nhập liệu trên slide này. Hãy tạo lại từ thẻ Trò chơi lớp học."), 16
        Exit Sub
    End If
    ' Hinh anh: o ghi duong dan file anh -> luu anh vao slide nhap lieu
    Set gImgSlide = inS
    gImgErr = ""
    ImgConvertPaths inS, g
    Set rows = ReadRows(dataShp.Table)
    opts = ReadOpts(optShp.Table)
    ' Tuy chon dang chon so (1, 2...) -> doi ve ten lua chon; nhap sai thi bao ngay
    err1 = NormalizeOpts(g, opts, optShp.Table)
    If Len(err1) > 0 Then
        Say err1, 48
        Exit Sub
    End If
    title = opts(0)
    If Len(title) = 0 Then title = GameTitle(g)
    th = GetTheme(opts(1))
    ' Tuy chinh cua giao vien: phong chu, co chu, ngon ngu, nhan
    CfgBegin inS, th
    If gLang = "EN" And title = GameTitle(g) Then title = GameTitleEN(g)

    GameLimits g, minN, maxN
    If rows.Count < minN Or rows.Count > maxN Then
        Say U("Trò ") & GameTitle(g) & U(" cần từ ") & minN & U(" đến ") & maxN & U(" dòng nội dung. Hiện có ") & rows.Count & U(" dòng."), 48
        Exit Sub
    End If
    err1 = ImgCheck(g, rows)
    If Len(err1) > 0 Then
        Say err1, 48
        Exit Sub
    End If

    ' Tro dung macro: chen module runtime TRUOC, vi PowerPoint chi cho gan
    ' Action Settings > Run macro khi macro da ton tai trong bai giang
    If UsesMacro(g, opts) Then
        If Not EnsureRuntime(ActivePresentation) Then Exit Sub
    End If
    ' Keo tha: o noi chay theo chuot (khong tao duoc thi van keo truc tiep tren slide)
    If DragOn(g, opts) Or AlwaysDrag(g) Then EnsureDragForm ActivePresentation

    ' Luu du lieu vao slide nhap lieu (de doi tro hoac sao luu ve sau)
    inS.Tags.Add TAG_DATA, Serialize(rows)
    ' Ban 2.2: tron cau hoi, tron phuong an (chi luc tao, bang nhap lieu giu nguyen)
    Set rows = ApplyRowRules(g, rows, inS.Tags(TAG_CFG))

    gGame = g
    gTileMark = TileMarkOn(g, opts)
    gCurId = id & "_new"
    gAt = inS.SlideIndex + 1
    firstIdx = gAt

    Select Case g
        Case "DUNGSAI": err1 = GenDungSai(rows, title, th)
        Case "LOAITRU": err1 = GenLoaiTru(rows, title, th)
        Case "HOPQUA": err1 = GenHopQua(rows, title, th)
        Case "OCHU": err1 = GenOChu(rows, opts, title, th)
        Case "MANHGHEP": err1 = GenManhGhep(inS, rows, opts, title, th)
        Case "LATTHE": err1 = GenLatThe(rows, title, th)
        Case "LATCAP": err1 = GenLatCap(inS, rows, opts, title, th)
        Case "CHOTHUAN": err1 = GenChoThuAn(rows, opts, title, th)
        Case "GHEPTRANH": err1 = GenGhepTranh(rows, opts, title, th)
        Case "NEMBONG": err1 = GenNemBong(rows, opts, title, th)
        Case "CANBANG": err1 = GenCanBang(rows, opts, title, th)
        Case "DICHO": err1 = GenDiCho(rows, opts, title, th)
        Case "TRUCTG": err1 = GenTrucTG(rows, opts, title, th)
        Case "VONGQUAY": err1 = GenVongQuay(rows, title, th)
        Case "BANGDIEM": err1 = GenBangDiem(rows, opts, title, th)
        Case "BANGO": err1 = GenBangO(rows, title, th)
        Case "NHANH": err1 = GenNhanh(rows, opts, title, th)
        Case "XEPCHU": err1 = GenXepChu(rows, opts, title, th)
        Case "DOANCHU": err1 = GenDoanChu(rows, title, th)
        Case "DIENTU": err1 = GenDienTu(rows, opts, title, th)
        Case "NOICAP": err1 = GenNoiCap(rows, opts, title, th)
        Case "PHANLOAI": err1 = GenPhanLoai(rows, opts, title, th)
        Case "SAPXEP": err1 = GenSapXep(rows, opts, title, th)
        Case "THEGHINHO": err1 = GenTheGhiNho(rows, title, th)
        Case "HAIQUA": err1 = GenHaiQua(rows, opts, title, th)
        Case "BOCTHAM": err1 = GenBocTham(rows, opts, title, th)
        Case "DUAVEDICH": err1 = GenDuaVeDich(rows, opts, title, th)
        Case "DOHINH": err1 = GenDoHinh(rows, title, th)
        Case "HAITHAT": err1 = GenHaiThat(rows, title, th)
        Case "LEOTHANG": err1 = GenLeoThang(rows, opts, title, th)
        Case "MECUNG": err1 = GenMeCung(rows, title, th)
        Case "KHOBAU": err1 = GenKhoBau(rows, title, th)
        Case "MATTHU": err1 = GenMatThu(rows, opts, title, th)
        Case "HINHGIONG": err1 = GenHinhGiong(rows, title, th)
        Case "GHEPBONG": err1 = GenGhepBong(rows, opts, title, th)
        Case "DEMSO": err1 = GenDemSo(rows, opts, title, th)
        Case "BIENMAT": err1 = GenBienMat(rows, title, th)
        Case "NHANBIET": err1 = GenNhanBiet(rows, title, th)
        Case "NGHETIENG": err1 = GenNgheTieng(rows, title, th)
        Case "DIEMKHAC": err1 = GenDiemKhac(rows, title, th)
        Case "GANNHAN": err1 = GenGanNhan(inS, rows, opts, title, th)
        Case "KEOCO": err1 = GenKeoCo(rows, opts, title, th)
        Case "TRONGCAY": err1 = GenTrongCay(rows, opts, title, th)
        Case "COONTAP": err1 = GenCoOnTap(rows, opts, title, th)
        Case "THOATHIEM": err1 = GenThoatHiem(rows, title, th)
        Case "TIMTU": err1 = GenTimTu(rows, title, th)
        Case "CONGCU": err1 = GenCongCu(rows, opts, title, th)
        Case Else: err1 = U("Không nhận ra loại trò chơi: ") & g
    End Select

    ' Hoan thien giao dien (nut chuan, ghi chu cho giao vien) khi con ngon ngu, nhan cua giao vien
    If Len(err1) = 0 Then PolishSlides gCurId, th
    If Len(err1) = 0 Then AddGuideNotes gCurId, g
    If Len(err1) = 0 Then AddLogos gCurId
    If Len(err1) = 0 Then AddTimers gCurId, g, inS.Tags(TAG_CFG), th
    If Len(err1) = 0 Then StampGenerated gCurId
    gTileMark = False
    ImgCleanup
    CfgEnd
    If Len(err1) > 0 Then
        DeleteSlidesById gCurId
        Say err1, 48
        Exit Sub
    End If
    If Len(gImgErr) > 0 Then Say U("Lưu ý về hình ảnh: ") & gImgErr, 48

    ' Thay ban cu bang ban moi (giu hinh tu them va slide da khoa, ban 2.0)
    Dim keepMsg As String
    keepMsg = KeepEdits(id, gCurId)
    If Len(keepMsg) > 0 Then keepMsg = vbCr & vbCr & keepMsg
    DeleteSlidesById id
    RetagSlides gCurId, id
    ActiveWindow.View.GotoSlide inS.SlideIndex + 1

    If UsesMacro(g, opts) Then
        If LCase$(Right$(ActivePresentation.Name, 5)) <> ".pptm" Then
            Say U("Đã tạo xong. Trò này dùng macro: hãy lưu bài giảng dạng .pptm (File > Save As > PowerPoint Macro-Enabled Presentation), nếu không các nút bấm của trò sẽ không hoạt động.") & keepMsg, 48
            Exit Sub
        End If
    End If
    Say U("Đã tạo xong trò ") & title & U(". Bấm Chơi thử để xem.") & keepMsg, 64
    Exit Sub
fail:
    Dim msg As String
    msg = Err.Description
    On Error Resume Next
    ImgCleanup
    CfgEnd
    DeleteSlidesById gCurId
    Say U("Có lỗi khi tạo trò chơi: ") & msg, 16
End Sub

Public Sub DeleteSlidesById(ByVal id As String)
    Dim i As Long, s As Slide
    For i = ActivePresentation.Slides.Count To 1 Step -1
        Set s = ActivePresentation.Slides(i)
        If s.Tags(TAG_KIND) = "GAME" And s.Tags(TAG_ID) = id Then s.Delete
    Next i
End Sub

Private Sub RetagSlides(ByVal fromId As String, ByVal toId As String)
    Dim s As Slide
    For Each s In ActivePresentation.Slides
        If s.Tags(TAG_KIND) = "GAME" And s.Tags(TAG_ID) = fromId Then s.Tags.Add TAG_ID, toId
    Next s
End Sub

Private Function FirstGameSlide(ByVal id As String) As Slide
    Dim s As Slide
    For Each s In ActivePresentation.Slides
        If s.Tags(TAG_KIND) = "GAME" And s.Tags(TAG_ID) = id Then
            Set FirstGameSlide = s
            Exit Function
        End If
    Next s
End Function

Public Sub PlayTest()
    Dim cur As Slide, first As Slide
    Set cur = CurrentSlide()
    If cur Is Nothing Then Exit Sub
    Set first = FirstGameSlide(cur.Tags(TAG_ID))
    If first Is Nothing Then
        Say U("Slide đang chọn chưa có trò chơi. Hãy bấm Tạo / Cập nhật trước."), 48
        Exit Sub
    End If
    With ActivePresentation.SlideShowSettings
        .RangeType = ppShowAll
        .Run
    End With
    SlideShowWindows(SlideShowWindows.Count).View.GotoSlide first.SlideIndex
End Sub

Public Sub DeleteCurrentGame()
    Dim cur As Slide, id As String, s As Slide, i As Long
    Set cur = CurrentSlide()
    If cur Is Nothing Then Exit Sub
    id = cur.Tags(TAG_ID)
    If Len(id) = 0 Then
        Say U("Slide đang chọn không thuộc trò chơi nào."), 48
        Exit Sub
    End If
    If Not AskYesNo(U("Xóa toàn bộ trò chơi này, gồm cả slide nhập liệu?")) Then Exit Sub
    For i = ActivePresentation.Slides.Count To 1 Step -1
        Set s = ActivePresentation.Slides(i)
        If s.Tags(TAG_ID) = id Then s.Delete
    Next i
End Sub

' ---------------------------------------------------------------------------
'  Chen module runtime (cho tro dung macro) vao bai giang
' ---------------------------------------------------------------------------
Private Function RuntimePath() As String
    Dim a As AddIn, p As String
    For Each a In Application.AddIns
        If InStr(1, a.FullName, "TroChoiLopHoc", vbTextCompare) > 0 Then
            p = a.Path & "\CLG_Runtime.bas"
            If Len(Dir$(p)) > 0 Then
                RuntimePath = p
                Exit Function
            End If
        End If
    Next a
    p = Environ$("APPDATA") & "\Microsoft\AddIns\TroChoiLopHoc\CLG_Runtime.bas"
    If Len(Dir$(p)) > 0 Then RuntimePath = p
End Function

' Doc file .bas (ASCII), bo cac dong Attribute
Private Function ReadRuntimeCode(ByVal path As String) As String
    Dim f As Integer, ln As String, out As String
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        If Left$(ln, 10) <> "Attribute " Then out = out & ln & vbCrLf
    Loop
    Close #f
    ReadRuntimeCode = out
End Function

Public Function EnsureRuntime(ByVal pres As Presentation) As Boolean
    Dim comp As Object, path As String
    On Error Resume Next
    Set comp = pres.VBProject.VBComponents("CLG_Runtime")
    If Err.Number = 0 And Not comp Is Nothing Then
        ' Da co module: thay noi dung bang ban moi nhat di kem add-in
        Err.Clear
        path = RuntimePath()
        If Len(path) > 0 Then
            Dim code As String
            code = ReadRuntimeCode(path)
            If Len(code) > 0 Then
                With comp.CodeModule
                    If .CountOfLines > 0 Then .DeleteLines 1, .CountOfLines
                    .AddFromString code
                End With
            End If
        End If
        EnsureRuntime = True
        Exit Function
    End If
    Err.Clear
    path = RuntimePath()
    If Len(path) = 0 Then
        Say U("Không tìm thấy file CLG_Runtime.bas trong thư mục cài add-in. Hãy chạy lại bộ cài."), 16
        Exit Function
    End If
    pres.VBProject.VBComponents.Import path
    If Err.Number <> 0 Then
        Say U("Không chèn được mã macro vào bài giảng. Hãy chạy lại bộ cài và đồng ý cho phép add-in truy cập dự án VBA, hoặc bật: File > Options > Trust Center > Trust Center Settings > Macro Settings > Trust access to the VBA project object model."), 16
        Exit Function
    End If
    EnsureRuntime = True
End Function

' UserForm nho dung lam "o noi" khi keo tha (CLG_Runtime goi bang VBA.UserForms.Add)
Public Function EnsureDragForm(ByVal pres As Presentation) As Boolean
    Dim comp As Object, lbl As Object
    On Error Resume Next
    Set comp = pres.VBProject.VBComponents("CLG_DragForm")
    Err.Clear
    If comp Is Nothing Then
        Set comp = pres.VBProject.VBComponents.Add(3)    ' vbext_ct_MSForm
        If comp Is Nothing Then Exit Function
        comp.Name = "CLG_DragForm"
        comp.Properties("Caption") = "CLG_DRAGFORM"
        comp.Properties("Width") = 120
        comp.Properties("Height") = 60
        comp.Properties("ShowModal") = False
        comp.Properties("StartUpPosition") = 0
        Set lbl = comp.Designer.Controls.Add("Forms.Label.1", "lblCard")
        lbl.Left = 0: lbl.Top = 0: lbl.Width = 116: lbl.Height = 40
        lbl.TextAlign = 2
        lbl.WordWrap = True
    End If
    EnsureDragForm = (Err.Number = 0)
End Function
