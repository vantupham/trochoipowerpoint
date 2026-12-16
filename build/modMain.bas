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
        Case "DUNGSAI": GameTitle = U("\u0110\u00fang hay sai")
        Case "LOAITRU": GameTitle = U("Tr\u1eafc nghi\u1ec7m lo\u1ea1i tr\u1eeb")
        Case "HOPQUA": GameTitle = U("H\u1ed9p qu\u00e0 b\u00ed m\u1eadt")
        Case "OCHU": GameTitle = U("\u00d4 ch\u1eef")
        Case "MANHGHEP": GameTitle = U("M\u1ea3nh gh\u00e9p b\u00ed \u1ea9n")
        Case "LATTHE": GameTitle = U("L\u1eadt th\u1ebb tr\u00ed nh\u1edb")
        Case "LATCAP": GameTitle = U("L\u1eadt c\u1eb7p t\u00ecm h\u00ecnh")
        Case "CHOTHUAN": GameTitle = U("Cho th\u00fa \u0103n")
        Case "GHEPTRANH": GameTitle = U("Gh\u00e9p tranh")
        Case "NEMBONG": GameTitle = U("N\u00e9m b\u00f3ng v\u00e0o r\u1ed5")
        Case "CANBANG": GameTitle = U("C\u00e2n th\u0103ng b\u1eb1ng")
        Case "DICHO": GameTitle = U("\u0110i ch\u1ee3")
        Case "TRUCTG": GameTitle = U("Tr\u1ee5c th\u1eddi gian")
        Case "VONGQUAY": GameTitle = U("V\u00f2ng quay may m\u1eafn")
        Case "BANGDIEM": GameTitle = U("B\u1ea3ng \u0111i\u1ec3m thi \u0111ua")
        Case "BANGO": GameTitle = U("B\u1ea3ng \u00f4 \u0111i\u1ec3m")
        Case "NHANH": GameTitle = U("Ai nhanh h\u01a1n")
        Case "XEPCHU": GameTitle = U("X\u1ebfp ch\u1eef")
        Case "DOANCHU": GameTitle = U("\u0110o\u00e1n ch\u1eef c\u00e1i")
        Case "DIENTU": GameTitle = U("\u0110i\u1ec1n t\u1eeb c\u00f2n thi\u1ebfu")
        Case "NOICAP": GameTitle = U("N\u1ed1i c\u1eb7p")
        Case "PHANLOAI": GameTitle = U("Ph\u00e2n lo\u1ea1i")
        Case "SAPXEP": GameTitle = U("S\u1eafp x\u1ebfp th\u1ee9 t\u1ef1")
        Case "THEGHINHO": GameTitle = U("Th\u1ebb ghi nh\u1edb")
        Case "HAIQUA": GameTitle = U("H\u00e1i qu\u1ea3")
        Case "BOCTHAM": GameTitle = U("B\u1ed1c th\u0103m")
        Case "DUAVEDICH": GameTitle = U("\u0110ua v\u1ec1 \u0111\u00edch")
        Case "DOHINH": GameTitle = U("\u0110\u1ed1 h\u00ecnh")
        Case "HAITHAT": GameTitle = U("Hai th\u1eadt m\u1ed9t gi\u1ea3")
        Case "LEOTHANG": GameTitle = U("Leo thang c\u00e2u h\u1ecfi")
        Case "MECUNG": GameTitle = U("M\u00ea cung ki\u1ebfn th\u1ee9c")
        Case "KHOBAU": GameTitle = U("Truy t\u00ecm kho b\u00e1u")
        Case "MATTHU": GameTitle = U("Gi\u1ea3i m\u1eadt th\u01b0")
        Case "HINHGIONG": GameTitle = U("T\u00ecm h\u00ecnh gi\u1ed1ng nhau")
        Case "GHEPBONG": GameTitle = U("Gh\u00e9p h\u00ecnh v\u1edbi b\u00f3ng")
        Case "DEMSO": GameTitle = U("\u0110\u1ebfm v\u00e0 ch\u1ecdn s\u1ed1")
        Case "BIENMAT": GameTitle = U("C\u00e1i g\u00ec bi\u1ebfn m\u1ea5t")
        Case "NHANBIET": GameTitle = U("Nh\u1eadn bi\u1ebft ch\u1eef, s\u1ed1, m\u00e0u")
        Case "NGHETIENG": GameTitle = U("Nghe ti\u1ebfng \u0111o\u00e1n v\u1eadt")
        Case "DIEMKHAC": GameTitle = U("T\u00ecm \u0111i\u1ec3m kh\u00e1c nhau")
        Case "GANNHAN": GameTitle = U("G\u1eafn nh\u00e3n h\u00ecnh")
        Case "KEOCO": GameTitle = U("K\u00e9o co ki\u1ebfn th\u1ee9c")
        Case "TRONGCAY": GameTitle = U("Tr\u1ed3ng c\u00e2y, leo n\u00fai")
        Case "COONTAP": GameTitle = U("C\u1edd \u00f4n t\u1eadp")
        Case "THOATHIEM": GameTitle = U("Ph\u00f2ng tho\u00e1t hi\u1ec3m")
        Case "TIMTU": GameTitle = U("T\u00ecm t\u1eeb trong b\u1ea3ng ch\u1eef")
        Case "CONGCU": GameTitle = U("C\u00f4ng c\u1ee5 l\u1edbp h\u1ecdc")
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
    DragOn = (InStr(1, n, Norm(U("k\u00e9o")), vbBinaryCompare) > 0 Or InStr(1, n, "keo", vbBinaryCompare) > 0)
End Function

' "STAY": de nguyen cho tha, cham khi bam Kiem tra; "BACK": tha sai tra ve ngay
Public Function DropMode(ByVal opts As Variant, Optional ByVal idx As Long = 3) As String
    Dim n As String
    n = Norm(CStr(opts(idx)))
    If InStr(1, n, Norm(U("\u0111\u1ec3")), vbBinaryCompare) > 0 Or InStr(1, n, Norm(U("ki\u1ec3m")), vbBinaryCompare) > 0 Or InStr(1, n, "kiem", vbBinaryCompare) > 0 Then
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
    TileMarkOn = (ChoiceIndex(CStr(opts(k)), Split(U("Kh\u00f4ng|C\u00f3"), "|")) = 2)
End Function

Public Function GameCols(ByVal g As String) As Variant
    Select Case g
        Case "DUNGSAI": GameCols = Array(U("Nh\u1eadn \u0111\u1ecbnh"), U("\u0110\u00e1p \u00e1n (\u0110\u00fang/Sai)"), U("Gi\u1ea3i th\u00edch (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "LOAITRU": GameCols = Array(U("C\u00e2u h\u1ecfi"), "A", "B", "C", "D", U("\u0110\u00e1p \u00e1n \u0111\u00fang (A/B/C/D)"))
        Case "HOPQUA": GameCols = Array(U("C\u00e2u h\u1ecfi"), U("\u0110\u00e1p \u00e1n"), U("Ph\u1ea7n qu\u00e0 (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "OCHU": GameCols = Array(U("G\u1ee3i \u00fd h\u00e0ng ngang"), U("\u0110\u00e1p \u00e1n (vi\u1ebft li\u1ec1n)"), U("V\u1ecb tr\u00ed ch\u1eef kh\u00f3a (s\u1ed1)"))
        Case "MANHGHEP": GameCols = Array(U("C\u00e2u h\u1ecfi"), U("\u0110\u00e1p \u00e1n"))
        Case "LATTHE": GameCols = Array(U("Th\u1ebb th\u1ee9 nh\u1ea5t"), U("Th\u1ebb gh\u00e9p \u0111\u00f4i"))
        Case "LATCAP": GameCols = Array(U("Th\u1ebb th\u1ee9 nh\u1ea5t"), U("Th\u1ebb gh\u00e9p \u0111\u00f4i (tr\u1ed1ng: gi\u1ed1ng th\u1ebb th\u1ee9 nh\u1ea5t)"))
        Case "CHOTHUAN": GameCols = Array(U("C\u00e2u h\u1ecfi c\u1ee7a b\u1ea1n th\u00fa"), U("M\u00f3n \u0103n \u0111\u00fang (\u0111\u00e1p \u00e1n)"), U("M\u00f3n \u0103n sai 1"), U("M\u00f3n \u0103n sai 2 (kh\u00f4ng b\u1eaft bu\u1ed9c)"), U("M\u00f3n \u0103n sai 3 (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "GHEPTRANH": GameCols = Array(U("Tranh (b\u1ea5m Ch\u00e8n h\u00ecnh)"), U("T\u00ean tranh, hi\u1ec7n khi gh\u00e9p xong (kh\u00f4ng b\u1eaft bu\u1ed9c)"), U("S\u1ed1 m\u1ea3nh: 4, 6, 9, 12 (tr\u1ed1ng: 6)"))
        Case "CANBANG": GameCols = Array(U("V\u1eadt \u1edf \u0111\u0129a tr\u00e1i (t\u00ean, kh\u00f4ng b\u1eaft bu\u1ed9c)"), U("Kh\u1ed1i l\u01b0\u1ee3ng c\u1ee7a v\u1eadt (s\u1ed1)"), U("C\u00e1c qu\u1ea3 c\u00e2n (s\u1ed1, c\u00e1ch nhau d\u1ea5u ph\u1ea9y; s\u1ed1 l\u1ebb d\u00f9ng d\u1ea5u ch\u1ea5m)"))
        Case "DICHO": GameCols = Array(U("M\u00f3n h\u00e0ng (ch\u1eef ho\u1eb7c h\u00ecnh)"), U("Gi\u00e1 (\u0111\u1ed3ng, v\u00ed d\u1ee5 15000)"))
        Case "TRUCTG": GameCols = Array(U("S\u1ef1 ki\u1ec7n"), U("N\u0103m (tr\u01b0\u1edbc C\u00f4ng nguy\u00ean ghi s\u1ed1 \u00e2m)"))
        Case "NEMBONG": GameCols = Array(U("C\u00e2u h\u1ecfi"), "A", "B", U("C (kh\u00f4ng b\u1eaft bu\u1ed9c)"), U("D (kh\u00f4ng b\u1eaft bu\u1ed9c)"), U("\u0110\u00e1p \u00e1n \u0111\u00fang (A/B/C/D)"))
        Case "VONGQUAY": GameCols = Array(U("N\u1ed9i dung \u00f4 (t\u00ean, c\u00e2u h\u1ecfi, ph\u1ea7n th\u01b0\u1edfng)"))
        Case "BANGDIEM": GameCols = Array(U("T\u00ean \u0111\u1ed9i"))
        Case "BANGO": GameCols = Array(U("Ch\u1ee7 \u0111\u1ec1"), U("\u0110i\u1ec3m"), U("C\u00e2u h\u1ecfi"), U("\u0110\u00e1p \u00e1n"))
        Case "NHANH": GameCols = Array(U("C\u00e2u h\u1ecfi"), U("\u0110\u00e1p \u00e1n"), U("S\u1ed1 gi\u00e2y (tr\u1ed1ng: m\u1eb7c \u0111\u1ecbnh)"))
        Case "XEPCHU": GameCols = Array(U("T\u1eeb c\u1ea7n x\u1ebfp"), U("G\u1ee3i \u00fd (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "DOANCHU": GameCols = Array(U("T\u1eeb b\u00ed \u1ea9n"), U("G\u1ee3i \u00fd"))
        Case "DIENTU": GameCols = Array(U("C\u00e2u (d\u00f9ng ___ cho ch\u1ed7 tr\u1ed1ng)"), U("T\u1eeb \u0111\u00fang"), U("T\u1eeb sai 1"), U("T\u1eeb sai 2"), U("T\u1eeb sai 3"))
        Case "NOICAP": GameCols = Array(U("V\u1ebf A"), U("V\u1ebf B (gh\u00e9p \u0111\u00fang v\u1edbi A)"))
        Case "PHANLOAI": GameCols = Array(U("M\u1ee5c c\u1ea7n ph\u00e2n lo\u1ea1i"), U("Thu\u1ed9c nh\u00f3m"))
        Case "SAPXEP": GameCols = Array(U("C\u00e1c m\u1ee5c theo \u0110\u00daNG th\u1ee9 t\u1ef1, t\u1eeb tr\u00ean xu\u1ed1ng"))
        Case "THEGHINHO": GameCols = Array(U("M\u1eb7t tr\u01b0\u1edbc"), U("M\u1eb7t sau"))
        Case "HAIQUA": GameCols = Array(U("C\u00e2u h\u1ecfi"), U("\u0110\u00e1p \u00e1n"))
        Case "BOCTHAM": GameCols = Array(U("T\u00ean (h\u1ecdc sinh, nh\u00f3m, c\u00e2u h\u1ecfi...)"))
        Case "DUAVEDICH": GameCols = Array(U("T\u00ean \u0111\u1ed9i"))
        Case "DOHINH": GameCols = Array(U("H\u00ecnh (Ch\u00e8n h\u00ecnh) ho\u1eb7c c\u00e2u \u0111\u1ed1"), "A", "B", "C", "D", U("\u0110\u00e1p \u00e1n \u0111\u00fang (A/B/C/D)"))
        Case "HAITHAT": GameCols = Array(U("Nh\u1eadn \u0111\u1ecbnh 1"), U("Nh\u1eadn \u0111\u1ecbnh 2"), U("Nh\u1eadn \u0111\u1ecbnh 3"), U("C\u00e2u gi\u1ea3 (1/2/3)"), U("Gi\u1ea3i th\u00edch (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "LEOTHANG": GameCols = Array(U("C\u00e2u h\u1ecfi (d\u1ec5 tr\u01b0\u1edbc, kh\u00f3 sau)"), "A", "B", "C", "D", U("\u0110\u00e1p \u00e1n \u0111\u00fang (A/B/C/D)"), U("\u0110i\u1ec3m (tr\u1ed1ng: t\u1ef1 t\u00ednh)"))
        Case "MECUNG": GameCols = Array(U("C\u00e2u h\u1ecfi t\u1ea1i ng\u00e3 r\u1ebd"), U("C\u1eeda \u0111\u00fang"), U("C\u1eeda sai 1"), U("C\u1eeda sai 2 (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "KHOBAU": GameCols = Array(U("T\u00ean tr\u1ea1m"), U("Th\u1eed th\u00e1ch (c\u00e2u h\u1ecfi, nhi\u1ec7m v\u1ee5)"), U("\u0110\u00e1p \u00e1n (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "HINHGIONG": GameCols = Array(U("H\u00ecnh m\u1eabu"), U("H\u00ecnh gi\u1ed1ng (tr\u1ed1ng: d\u00f9ng h\u00ecnh m\u1eabu)"), U("H\u00ecnh kh\u00e1c 1"), U("H\u00ecnh kh\u00e1c 2"), U("H\u00ecnh kh\u00e1c 3 (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "GHEPBONG": GameCols = Array(U("H\u00ecnh (PNG n\u1ec1n trong su\u1ed1t)"), U("B\u00f3ng (tr\u1ed1ng: t\u1ef1 t\u1ea1o t\u1eeb h\u00ecnh)"))
        Case "DEMSO": GameCols = Array(U("\u0110\u1ed3 v\u1eadt (h\u00ecnh ho\u1eb7c ch\u1eef)"), U("S\u1ed1 l\u01b0\u1ee3ng (1\u201310)"), U("S\u1ed1 sai 1 (tr\u1ed1ng: t\u1ef1 ch\u1ecdn)"), U("S\u1ed1 sai 2 (tr\u1ed1ng: t\u1ef1 ch\u1ecdn)"))
        Case "BIENMAT": GameCols = Array(U("\u0110\u1ed3 v\u1eadt 1"), U("\u0110\u1ed3 v\u1eadt 2"), U("\u0110\u1ed3 v\u1eadt 3"), U("\u0110\u1ed3 v\u1eadt 4 (kh\u00f4ng b\u1eaft bu\u1ed9c)"), U("\u0110\u1ed3 v\u1eadt 5 (kh\u00f4ng b\u1eaft bu\u1ed9c)"), U("\u0110\u1ed3 v\u1eadt bi\u1ebfn m\u1ea5t (1\u20135)"))
        Case "NHANBIET": GameCols = Array(U("Y\u00eau c\u1ea7u (c\u00f4 \u0111\u1ecdc)"), U("\u0110\u00e1p \u00e1n \u0111\u00fang"), U("Sai 1"), U("Sai 2 (kh\u00f4ng b\u1eaft bu\u1ed9c)"), U("Sai 3 (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "NGHETIENG": GameCols = Array(U("\u00c2m thanh (Ch\u00e8n h\u00ecnh \u0111\u1ec3 ch\u1ecdn .mp3/.wav)"), U("\u0110\u00e1p \u00e1n \u0111\u00fang"), U("Sai 1"), U("Sai 2 (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "DIEMKHAC": GameCols = Array(U("Tranh g\u1ed1c"), U("Tranh c\u00f3 \u0111i\u1ec3m kh\u00e1c"), U("S\u1ed1 \u0111i\u1ec3m kh\u00e1c (1\u20137)"))
        Case "GANNHAN": GameCols = Array(U("Nh\u00e3n (t\u00ean b\u1ed9 ph\u1eadn)"))
        Case "KEOCO": GameCols = Array(U("C\u00e2u h\u1ecfi"), U("\u0110\u00e1p \u00e1n"))
        Case "TRONGCAY": GameCols = Array(U("C\u00e2u h\u1ecfi"), U("\u0110\u00e1p \u00e1n"))
        Case "COONTAP": GameCols = Array(U("C\u00e2u h\u1ecfi c\u1ee7a \u00f4 (\u00f4 1, 2, 3...)"), U("\u0110\u00e1p \u00e1n"))
        Case "THOATHIEM": GameCols = Array(U("C\u00e2u \u0111\u1ed1 c\u1ee7a ph\u00f2ng"), U("M\u00e3 m\u1edf c\u1eeda (1\u20136 ch\u1eef s\u1ed1)"), U("G\u1ee3i \u00fd (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
        Case "TIMTU": GameCols = Array(U("T\u1eeb c\u1ea7n t\u00ecm (kh\u00f4ng d\u1ea5u khi v\u00e0o b\u1ea3ng)"), U("Hi\u1ec7n trong danh s\u00e1ch (tr\u1ed1ng: hi\u1ec7n ch\u00ednh t\u1eeb \u0111\u00f3)"))
        Case "CONGCU": GameCols = Array(U("T\u00ean h\u1ecdc sinh (d\u00f9ng \u0111\u1ec3 chia nh\u00f3m)"))
        Case "MATTHU": GameCols = Array(U("Th\u00f4ng \u0111i\u1ec7p"), U("C\u00e1ch m\u00e3 h\u00f3a: 1 = Vi\u1ebft ng\u01b0\u1ee3c, 2 = S\u1ed1 thay ch\u1eef, 3 = D\u1eddi ch\u1eef"), U("G\u1ee3i \u00fd (kh\u00f4ng b\u1eaft bu\u1ed9c)"))
    End Select
End Function

Public Function GameSamples(ByVal g As String) As Variant
    Select Case g
        Case "DUNGSAI"
            GameSamples = Array( _
                Array(U("Con m\u00e8o c\u00f3 4 ch\u00e2n."), U("\u0110\u00fang"), U("M\u00e8o l\u00e0 \u0111\u1ed9ng v\u1eadt b\u1ed1n ch\u00e2n.")), _
                Array(U("5 + 3 = 9"), U("Sai"), U("5 + 3 = 8.")))
        Case "LOAITRU"
            GameSamples = Array( _
                Array(U("Th\u1ee7 \u0111\u00f4 c\u1ee7a Vi\u1ec7t Nam l\u00e0?"), U("H\u00e0 N\u1ed9i"), U("Hu\u1ebf"), U("\u0110\u00e0 N\u1eb5ng"), U("TP. H\u1ed3 Ch\u00ed Minh"), "A"), _
                Array(U("12 \u00d7 3 = ?"), "32", "36", "38", "42", "B"))
        Case "HOPQUA"
            GameSamples = Array( _
                Array(U("K\u1ec3 t\u00ean 3 lo\u00e0i hoa."), U("Hoa h\u1ed3ng, hoa c\u00fac, hoa sen..."), U("M\u1ed9t tr\u00e0ng ph\u00e1o tay!")), _
                Array(U("S\u1ed1 n\u00e0o l\u1edbn nh\u1ea5t: 19, 91, 59?"), "91", U("M\u1ed9t ng\u00f4i sao thi \u0111ua")))
        Case "OCHU"
            GameSamples = Array( _
                Array(U("Con v\u1eadt k\u00eau meo meo"), U("CONMEO"), "4"), _
                Array(U("M\u00f9a c\u00f3 hoa \u0111\u00e0o n\u1edf"), U("MUAXUAN"), "6"), _
                Array(U("Lo\u00e0i v\u1eadt bi\u1ebft bay, c\u00f3 l\u00f4ng v\u0169"), U("CHIM"), "2"))
        Case "MANHGHEP"
            GameSamples = Array( _
                Array(U("2 + 2 = ?"), "4"), _
                Array(U("M\u00e0u c\u1ee7a l\u00e1 c\u00e2y?"), U("Xanh l\u00e1")), _
                Array(U("Con g\u00ec k\u00eau \u00f2 \u00f3 o?"), U("Con g\u00e0 tr\u1ed1ng")), _
                Array(U("M\u1ed9t tu\u1ea7n c\u00f3 m\u1ea5y ng\u00e0y?"), "7"))
        Case "LATTHE"
            GameSamples = Array( _
                Array("cat", U("con m\u00e8o")), _
                Array("dog", U("con ch\u00f3")), _
                Array("bird", U("con chim")))
        Case "LATCAP"
            GameSamples = Array( _
                Array(U("3 + 4"), "7"), Array(U("2 \u00d7 5"), "10"), _
                Array(U("9 \u2212 6"), "3"), Array(U("8 : 2"), "4"), _
                Array(U("6 + 6"), "12"), Array(U("3 \u00d7 3"), "9"))
        Case "CHOTHUAN"
            GameSamples = Array( _
                Array(U("3 + 2 b\u1eb1ng m\u1ea5y?"), "5", "4", "6", ""), _
                Array(U("Con g\u00ec k\u00eau meo meo?"), U("Con m\u00e8o"), U("Con ch\u00f3"), U("Con g\u00e0"), U("Con v\u1ecbt")), _
                Array(U("Qu\u1ea3 chu\u1ed1i c\u00f3 m\u00e0u g\u00ec khi ch\u00edn?"), U("M\u00e0u v\u00e0ng"), U("M\u00e0u t\u00edm"), U("M\u00e0u xanh d\u01b0\u01a1ng"), ""))
        Case "GHEPTRANH"
            GameSamples = Array()
        Case "NEMBONG"
            GameSamples = Array( _
                Array(U("6 \u00d7 7 = ?"), "36", "42", "48", "", "B"), _
                Array(U("Th\u1ee7 \u0111\u00f4 c\u1ee7a Nh\u1eadt B\u1ea3n l\u00e0?"), U("B\u1eafc Kinh"), U("Seoul"), U("T\u00f4-ky-\u00f4"), U("B\u0103ng C\u1ed1c"), "C"), _
                Array(U("N\u01b0\u1edbc s\u00f4i \u1edf bao nhi\u00eau \u0111\u1ed9 C?"), U("100 \u00b0C"), U("90 \u00b0C"), "", "", "A"))
        Case "CANBANG"
            GameSamples = Array( _
                Array(U("Qu\u1ea3 d\u01b0a"), "7", "1, 2, 4, 5"), _
                Array(U("T\u00fai g\u1ea1o"), "10", "2, 3, 5, 6"), _
                Array("", "15", "3, 5, 7, 10"))
        Case "DICHO"
            GameSamples = Array(Array(U("Quy\u1ec3n v\u1edf"), "8000"), Array(U("H\u1ed9p b\u00fat"), "25000"), Array(U("Qu\u1ea3 b\u00f3ng"), "43000"))
        Case "TRUCTG"
            GameSamples = Array( _
                Array(U("Hai B\u00e0 Tr\u01b0ng kh\u1edfi ngh\u0129a"), "40"), _
                Array(U("Ng\u00f4 Quy\u1ec1n th\u1eafng tr\u1eadn B\u1ea1ch \u0110\u1eb1ng"), "938"), _
                Array(U("L\u00fd Th\u00e1i T\u1ed5 d\u1eddi \u0111\u00f4 v\u1ec1 Th\u0103ng Long"), "1010"), _
                Array(U("C\u00e1ch m\u1ea1ng th\u00e1ng T\u00e1m"), "1945"), _
                Array(U("Chi\u1ebfn th\u1eafng \u0110i\u1ec7n Bi\u00ean Ph\u1ee7"), "1954"))
        Case "VONGQUAY"
            GameSamples = Array(Array(U("T\u1ed5 1")), Array(U("T\u1ed5 2")), Array(U("T\u1ed5 3")), Array(U("T\u1ed5 4")))
        Case "BANGDIEM"
            GameSamples = Array(Array(U("\u0110\u1ed9i Sao Mai")), Array(U("\u0110\u1ed9i Hoa Sen")))
        Case "BANGO"
            GameSamples = Array( _
                Array(U("To\u00e1n"), "100", U("5 + 7 = ?"), "12"), _
                Array(U("To\u00e1n"), "200", U("9 \u00d7 6 = ?"), "54"), _
                Array(U("Ti\u1ebfng Vi\u1ec7t"), "100", U("T\u1eeb tr\u00e1i ngh\u0129a v\u1edbi \u201ccao\u201d l\u00e0 g\u00ec?"), U("th\u1ea5p")), _
                Array(U("Ti\u1ebfng Vi\u1ec7t"), "200", U("Ti\u1ebfng Vi\u1ec7t c\u00f3 m\u1ea5y thanh \u0111i\u1ec7u?"), U("6 thanh")), _
                Array(U("T\u1ef1 nhi\u00ean"), "100", U("Con v\u1eadt n\u00e0o \u0111\u1ebb tr\u1ee9ng: m\u00e8o, g\u00e0, ch\u00f3?"), U("Con g\u00e0")), _
                Array(U("T\u1ef1 nhi\u00ean"), "200", U("C\u00e2y c\u1ea7n g\u00ec \u0111\u1ec3 l\u1edbn l\u00ean?"), U("N\u01b0\u1edbc, \u00e1nh s\u00e1ng, kh\u00f4ng kh\u00ed, \u0111\u1ea5t")))
        Case "NHANH"
            GameSamples = Array( _
                Array(U("K\u1ec3 t\u00ean 3 con v\u1eadt s\u1ed1ng d\u01b0\u1edbi n\u01b0\u1edbc."), U("C\u00e1, t\u00f4m, cua..."), "15"), _
                Array(U("8 \u00d7 7 = ?"), "56", "10"), _
                Array(U("Th\u1ee7 \u0111\u00f4 c\u1ee7a n\u01b0\u1edbc Ph\u00e1p l\u00e0 g\u00ec?"), U("Pa-ri"), ""))
        Case "XEPCHU"
            GameSamples = Array( _
                Array(U("TR\u01af\u1edcNG H\u1eccC"), U("N\u01a1i em \u0111\u1ebfn h\u1ecdc m\u1ed7i ng\u00e0y")), _
                Array(U("B\u00daT CH\u00cc"), U("D\u00f9ng \u0111\u1ec3 vi\u1ebft, c\u00f3 th\u1ec3 t\u1ea9y \u0111\u01b0\u1ee3c")), _
                Array("APPLE", U("Qu\u1ea3 t\u00e1o (ti\u1ebfng Anh)")))
        Case "DOANCHU"
            GameSamples = Array( _
                Array(U("HOA SEN"), U("Lo\u00e0i hoa m\u1ecdc trong \u0111\u1ea7m, \u0111\u01b0\u1ee3c xem l\u00e0 qu\u1ed1c hoa")), _
                Array(U("C\u1ea6U V\u1ed2NG"), U("Hi\u1ec7n tr\u00ean b\u1ea7u tr\u1eddi sau c\u01a1n m\u01b0a, c\u00f3 b\u1ea3y m\u00e0u")), _
                Array("ELEPHANT", U("Con voi (ti\u1ebfng Anh)")))
        Case "DIENTU"
            GameSamples = Array( _
                Array(U("M\u1eb7t tr\u1eddi m\u1ecdc \u1edf h\u01b0\u1edbng ___."), U("\u0110\u00f4ng"), U("T\u00e2y"), U("Nam"), U("B\u1eafc")), _
                Array(U("Con ___ k\u00eau meo meo."), U("m\u00e8o"), U("ch\u00f3"), U("g\u00e0"), ""), _
                Array(U("She ___ a student."), "is", "are", "am", ""))
        Case "NOICAP"
            GameSamples = Array( _
                Array("cat", U("con m\u00e8o")), Array("dog", U("con ch\u00f3")), _
                Array("bird", U("con chim")), Array("fish", U("con c\u00e1")))
        Case "PHANLOAI"
            GameSamples = Array( _
                Array(U("Con c\u00e1"), U("S\u1ed1ng d\u01b0\u1edbi n\u01b0\u1edbc")), Array(U("Con b\u00f2"), U("S\u1ed1ng tr\u00ean c\u1ea1n")), _
                Array(U("Con t\u00f4m"), U("S\u1ed1ng d\u01b0\u1edbi n\u01b0\u1edbc")), Array(U("Con g\u00e0"), U("S\u1ed1ng tr\u00ean c\u1ea1n")), _
                Array(U("Con cua"), U("S\u1ed1ng d\u01b0\u1edbi n\u01b0\u1edbc")), Array(U("Con m\u00e8o"), U("S\u1ed1ng tr\u00ean c\u1ea1n")))
        Case "SAPXEP"
            GameSamples = Array(Array(U("Gieo h\u1ea1t")), Array(U("H\u1ea1t n\u1ea3y m\u1ea7m")), Array(U("C\u00e2y con l\u1edbn l\u00ean")), _
                                Array(U("C\u00e2y ra hoa")), Array(U("C\u00e2y k\u1ebft qu\u1ea3")))
        Case "THEGHINHO"
            GameSamples = Array( _
                Array(U("H\u00e0 N\u1ed9i"), U("Th\u1ee7 \u0111\u00f4 c\u1ee7a Vi\u1ec7t Nam")), _
                Array("H2O", U("C\u00f4ng th\u1ee9c h\u00f3a h\u1ecdc c\u1ee7a n\u01b0\u1edbc")), _
                Array(U("7 \u00d7 8"), "56"))
        Case "HAIQUA"
            GameSamples = Array( _
                Array(U("2 + 3 = ?"), "5"), Array(U("B\u1ea7u tr\u1eddi ban ng\u00e0y c\u00f3 m\u00e0u g\u00ec?"), U("M\u00e0u xanh")), _
                Array(U("Con g\u00ec c\u00f3 v\u00f2i d\u00e0i?"), U("Con voi")), Array(U("M\u1ed9t n\u0103m c\u00f3 m\u1ea5y th\u00e1ng?"), "12"))
        Case "BOCTHAM"
            GameSamples = Array(Array(U("Nguy\u1ec5n An")), Array(U("Tr\u1ea7n B\u00ecnh")), Array(U("L\u00ea Chi")), _
                                Array(U("Ph\u1ea1m D\u0169ng")), Array(U("Ho\u00e0ng Em")))
        Case "DUAVEDICH"
            GameSamples = Array(Array(U("\u0110\u1ed9i \u0110\u1ecf")), Array(U("\u0110\u1ed9i Xanh")), Array(U("\u0110\u1ed9i V\u00e0ng")))
        Case "DOHINH"
            GameSamples = Array( _
                Array(U("Con g\u00ec k\u00eau \u201cmeo meo\u201d, th\u00edch b\u1eaft chu\u1ed9t?"), U("Con ch\u00f3"), U("Con m\u00e8o"), U("Con g\u00e0"), "", "B"), _
                Array(U("Qu\u1ea3 g\u00ec v\u1ecf xanh, ru\u1ed9t \u0111\u1ecf, h\u1ea1t \u0111en, \u0103n m\u00f9a h\u00e8?"), U("Qu\u1ea3 d\u01b0a h\u1ea5u"), U("Qu\u1ea3 cam"), U("Qu\u1ea3 chu\u1ed1i"), U("Qu\u1ea3 t\u00e1o"), "A"))
        Case "HAITHAT"
            GameSamples = Array( _
                Array(U("M\u1eb7t Tr\u1eddi m\u1ecdc \u1edf h\u01b0\u1edbng \u0110\u00f4ng."), U("N\u01b0\u1edbc s\u00f4i \u1edf 100 \u00b0C (\u00e1p su\u1ea5t th\u01b0\u1eddng)."), U("C\u00e1 voi l\u00e0 lo\u00e0i c\u00e1."), "3", U("C\u00e1 voi l\u00e0 \u0111\u1ed9ng v\u1eadt c\u00f3 v\u00fa, th\u1edf b\u1eb1ng ph\u1ed5i.")), _
                Array(U("Vi\u1ec7t Nam c\u00f3 63 t\u1ec9nh, th\u00e0nh tr\u01b0\u1edbc n\u0103m 2025."), U("H\u00ecnh vu\u00f4ng c\u00f3 5 c\u1ea1nh."), U("Ong l\u00e0m ra m\u1eadt."), "2", U("H\u00ecnh vu\u00f4ng c\u00f3 4 c\u1ea1nh b\u1eb1ng nhau.")))
        Case "LEOTHANG"
            GameSamples = Array( _
                Array(U("5 + 4 = ?"), "8", "9", "10", "", "B", ""), _
                Array(U("Th\u1ee7 \u0111\u00f4 c\u1ee7a Vi\u1ec7t Nam l\u00e0?"), U("Hu\u1ebf"), U("\u0110\u00e0 N\u1eb5ng"), U("H\u00e0 N\u1ed9i"), U("C\u1ea7n Th\u01a1"), "C", ""), _
                Array(U("M\u1ed9t n\u0103m nhu\u1eadn c\u00f3 bao nhi\u00eau ng\u00e0y?"), "364", "365", "366", "367", "C", ""))
        Case "MECUNG"
            GameSamples = Array( _
                Array(U("3 \u00d7 4 = ?"), "12", "7", "34"), _
                Array(U("T\u1eeb n\u00e0o vi\u1ebft \u0111\u00fang ch\u00ednh t\u1ea3?"), U("Xinh \u0111\u1eb9p"), U("Sinh \u0111\u1eb9p"), ""), _
                Array(U("Con v\u1eadt n\u00e0o s\u1ed1ng d\u01b0\u1edbi n\u01b0\u1edbc?"), U("Con c\u00e1"), U("Con m\u00e8o"), U("Con g\u00e0")))
        Case "KHOBAU"
            GameSamples = Array( _
                Array(U("R\u1eebng xanh"), U("K\u1ec3 t\u00ean 3 lo\u00e0i c\u00e2y c\u00f3 trong r\u1eebng."), U("V\u00ed d\u1ee5: lim, th\u00f4ng, tre...")), _
                Array(U("Su\u1ed1i b\u1ea1c"), U("N\u01b0\u1edbc \u1edf th\u1ec3 r\u1eafn g\u1ecdi l\u00e0 g\u00ec?"), U("N\u01b0\u1edbc \u0111\u00e1")), _
                Array(U("Hang \u0111\u00e1"), U("C\u1ea3 \u0111\u1ed9i c\u00f9ng h\u00e1t m\u1ed9t b\u00e0i v\u1ec1 th\u1ea7y c\u00f4."), ""))
        Case "MATTHU"
            GameSamples = Array( _
                Array(U("H\u1ecdc, h\u1ecdc n\u1eefa, h\u1ecdc m\u00e3i"), "1", ""), _
                Array(U("Ch\u0103m ngoan"), "2", U("A = 1, B = 2...")), _
                Array(U("\u0110o\u00e0n k\u1ebft"), "3", U("D\u1eddi ng\u01b0\u1ee3c l\u1ea1i 3 ch\u1eef c\u00e1i")))
        Case "HINHGIONG"
            GameSamples = Array( _
                Array(U("h\u00ecnh tr\u00f2n"), "", U("h\u00ecnh vu\u00f4ng"), U("h\u00ecnh tam gi\u00e1c"), U("h\u00ecnh sao")), _
                Array(U("B\u00e9"), "", U("B\u00ea"), U("B\u00e8"), U("B\u1ebb")))
        Case "GHEPBONG"
            GameSamples = Array()
        Case "DEMSO"
            GameSamples = Array(Array(U("\u2605"), "3", "", ""), Array(U("\u25cf"), "5", "", ""))
        Case "BIENMAT"
            GameSamples = Array( _
                Array(U("m\u00e0u \u0111\u1ecf"), U("m\u00e0u v\u00e0ng"), U("m\u00e0u xanh"), U("m\u00e0u t\u00edm"), "", "2"), _
                Array(U("h\u00ecnh tr\u00f2n"), U("h\u00ecnh vu\u00f4ng"), U("h\u00ecnh sao"), U("h\u00ecnh tr\u00e1i tim"), U("h\u00ecnh tam gi\u00e1c"), "4"))
        Case "NHANBIET"
            GameSamples = Array( _
                Array(U("B\u00e9 t\u00ecm ch\u1eef A"), "A", U("\u0102"), U("\u00c2"), "", ""), _
                Array(U("M\u00e0u \u0111\u1ecf \u1edf \u0111\u00e2u?"), U("m\u00e0u \u0111\u1ecf"), U("m\u00e0u xanh"), U("m\u00e0u v\u00e0ng"), "", ""), _
                Array(U("H\u00ecnh tam gi\u00e1c \u1edf \u0111\u00e2u?"), U("h\u00ecnh tam gi\u00e1c"), U("h\u00ecnh tr\u00f2n"), U("h\u00ecnh vu\u00f4ng"), "", ""), _
                Array(U("S\u1ed1 5 \u1edf \u0111\u00e2u?"), "5", "2", "8", "", ""))
        Case "NGHETIENG", "DIEMKHAC"
            GameSamples = Array()
        Case "GANNHAN"
            GameSamples = Array(Array(U("R\u1ec5")), Array(U("Th\u00e2n")), Array(U("L\u00e1")), Array(U("Hoa")))
        Case "KEOCO", "TRONGCAY"
            GameSamples = Array(Array(U("9 + 6 = ?"), "15"), Array(U("Con v\u1eadt n\u00e0o l\u00e0 vua c\u1ee7a r\u1eebng xanh?"), U("Con h\u1ed5 (s\u01b0 t\u1eed)")), _
                                Array(U("Tr\u00e1i \u0110\u1ea5t quay quanh g\u00ec?"), U("M\u1eb7t Tr\u1eddi")), Array(U("M\u1ed9t tu\u1ea7n c\u00f3 m\u1ea5y ng\u00e0y?"), "7"))
        Case "COONTAP"
            GameSamples = Array(Array(U("2 \u00d7 7 = ?"), "14"), Array(U("K\u1ec3 t\u00ean 3 lo\u00e0i hoa."), ""), Array(U("Th\u1ee7 \u0111\u00f4 c\u1ee7a Vi\u1ec7t Nam?"), U("H\u00e0 N\u1ed9i")), _
                                Array(U("H\u00e1t m\u1ed9t b\u00e0i h\u00e1t."), ""), Array(U("S\u1ed1 li\u1ec1n sau 99 l\u00e0?"), "100"), Array(U("Con g\u00ec c\u00f3 8 ch\u00e2n?"), U("Con nh\u1ec7n")), _
                                Array(U("L\u00f9i 1 \u00f4? Kh\u00f4ng! Tr\u1ea3 l\u1eddi: 15 \u2212 8 = ?"), "7"), Array(U("N\u01b0\u1edbc \u0111\u00f3ng b\u0103ng \u1edf bao nhi\u00eau \u0111\u1ed9 C?"), "0 \u00b0C"))
        Case "THOATHIEM"
            GameSamples = Array( _
                Array(U("S\u1ed1 nh\u1ecf nh\u1ea5t c\u00f3 3 ch\u1eef s\u1ed1 l\u00e0?"), "100", U("N\u00f3 c\u00f3 1 ch\u1eef s\u1ed1 1 v\u00e0 2 ch\u1eef s\u1ed1 0")), _
                Array(U("M\u00e3 l\u00e0 s\u1ed1 ng\u00e0y trong th\u00e1ng Hai c\u1ee7a n\u0103m kh\u00f4ng nhu\u1eadn."), "28", ""), _
                Array(U("Gh\u00e9p ch\u1eef s\u1ed1: s\u1ed1 ch\u00e2n con g\u00e0, s\u1ed1 ch\u00e2n con ch\u00f3, s\u1ed1 c\u00e1nh con chim."), "242", U("G\u00e0 2 ch\u00e2n, ch\u00f3 4 ch\u00e2n")))
        Case "TIMTU"
            GameSamples = Array(Array(U("m\u00e8o"), ""), Array(U("ch\u00f3"), ""), Array(U("g\u00e0"), ""), Array(U("v\u1ecbt"), ""), Array(U("tr\u00e2u"), ""), Array(U("ng\u1ef1a"), U("Con v\u1eadt k\u00e9o xe, ch\u1ea1y nhanh")))
        Case "CONGCU"
            GameSamples = Array(Array(U("Nguy\u1ec5n An")), Array(U("Tr\u1ea7n B\u00ecnh")), Array(U("L\u00ea Chi")), Array(U("Ph\u1ea1m D\u0169ng")), _
                                Array(U("Ho\u00e0ng Em")), Array(U("V\u0169 Giang")), Array(U("\u0110\u1ed7 H\u00e0")), Array(U("B\u00f9i Khang")))
    End Select
End Function

Private Function GameHelp(ByVal g As String) As String
    Dim h As String
    Select Case g
        Case "DUNGSAI": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t nh\u1eadn \u0111\u1ecbnh. C\u1ed9t \u0110\u00e1p \u00e1n ghi \u0110\u00fang ho\u1eb7c Sai. Khi ch\u01a1i: b\u1ea5m n\u00fat \u0110\u00daNG ho\u1eb7c SAI \u0111\u1ec3 xem ph\u1ea3n h\u1ed3i.")
        Case "LOAITRU": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t c\u00e2u h\u1ecfi 2\u20134 l\u1ef1a ch\u1ecdn. C\u1ea3 l\u1edbp ghi \u0111\u00e1p \u00e1n A/B/C/D l\u00ean b\u1ea3ng con, ai sai th\u00ec ng\u1ed3i xu\u1ed1ng. B\u1ea5m n\u00fat \u0110\u00c1P \u00c1N \u0111\u1ec3 hi\u1ec7n \u0111\u00e1p \u00e1n \u0111\u00fang.")
        Case "HOPQUA": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t h\u1ed9p qu\u00e0 (2\u201312 h\u1ed9p). Khi ch\u01a1i: ch\u1ecdn h\u1ed9p, tr\u1ea3 l\u1eddi c\u00e2u h\u1ecfi, b\u1ea5m \u0110\u00c1P \u00c1N r\u1ed3i M\u1ede QU\u00c0.")
        Case "OCHU": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t h\u00e0ng ngang (2\u201312 h\u00e0ng). \u0110\u00e1p \u00e1n vi\u1ebft li\u1ec1n kh\u00f4ng d\u1ea5u c\u00e1ch. V\u1ecb tr\u00ed ch\u1eef kh\u00f3a l\u00e0 s\u1ed1 th\u1ee9 t\u1ef1 c\u1ee7a ch\u1eef c\u00e1i n\u1eb1m trong c\u1ed9t t\u1eeb kh\u00f3a. Khi ch\u01a1i: b\u1ea5m s\u1ed1 h\u00e0ng \u0111\u1ec3 hi\u1ec7n g\u1ee3i \u00fd, b\u1ea5m l\u1ea7n n\u1eefa \u0111\u1ec3 m\u1edf \u0111\u00e1p \u00e1n.")
        Case "MANHGHEP": h = U("D\u00e1n (Ctrl+V) m\u1ed9t b\u1ee9c \u1ea3nh b\u00ed \u1ea9n v\u00e0o slide n\u00e0y. M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t c\u00e2u h\u1ecfi \u1ee9ng v\u1edbi m\u1ed9t m\u1ea3nh gh\u00e9p (2\u201312). Khi ch\u01a1i: b\u1ea5m m\u1ea3nh, b\u1ea5m c\u00e2u h\u1ecfi \u0111\u1ec3 xem \u0111\u00e1p \u00e1n, b\u1ea5m l\u1ea7n n\u1eefa \u0111\u1ec3 l\u1eadt m\u1ea3nh.")
        Case "LATTHE": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t c\u1eb7p th\u1ebb (2\u201310 c\u1eb7p), v\u00ed d\u1ee5 t\u1eeb v\u00e0 ngh\u0129a, ph\u00e9p t\u00ednh v\u00e0 k\u1ebft qu\u1ea3. Mu\u1ed1n hai th\u1ebb gi\u1ed1ng nhau th\u00ec nh\u1eadp gi\u1ed1ng nhau. Th\u1ebb \u0111\u01b0\u1ee3c x\u00e1o ng\u1eabu nhi\u00ean m\u1ed7i l\u1ea7n b\u1ea5m T\u1ea1o.")
        Case "LATCAP": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t c\u1eb7p \u00f4 (4\u201310 c\u1eb7p): ch\u1eef, ph\u00e9p t\u00ednh ho\u1eb7c h\u00ecnh (Ch\u00e8n h\u00ecnh). \u0110\u1ec3 tr\u1ed1ng th\u1ebb gh\u00e9p \u0111\u00f4i th\u00ec hai \u00f4 gi\u1ed1ng h\u1ec7t nhau. D\u00e1n (Ctrl+V) \u1ea3nh b\u00ed \u1ea9n v\u00e0o slide n\u00e0y, ghi t\u1eeb kh\u00f3a \u1edf b\u1ea3ng t\u00f9y ch\u1ecdn. C\u00e1ch ch\u01a1i 2 (t\u1ef1 \u0111\u1ed9ng ch\u1ea5m) c\u1ea7n l\u01b0u .pptm.")
        Case "CHOTHUAN": h = U("M\u1ed7i d\u00f2ng m\u1ed9t c\u00e2u h\u1ecfi c\u1ee7a b\u1ea1n th\u00fa: \u0111\u00e1p \u00e1n \u0111\u00fang v\u00e0 1\u20133 \u0111\u00e1p \u00e1n sai, m\u1ed7i \u0111\u00e1p \u00e1n l\u00e0 m\u1ed9t m\u00f3n \u0103n (ch\u1eef ho\u1eb7c h\u00ecnh). Khi ch\u01a1i: k\u00e9o m\u00f3n \u0103n \u0111\u00fang v\u00e0o mi\u1ec7ng b\u1ea1n th\u00fa. C\u1ea7n l\u01b0u .pptm.")
        Case "GHEPTRANH": h = U("M\u1ed7i d\u00f2ng m\u1ed9t b\u1ee9c tranh: b\u1ea5m v\u00e0o \u00f4 Tranh r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh. S\u1ed1 m\u1ea3nh 4, 6, 9 ho\u1eb7c 12. Khi ch\u01a1i: k\u00e9o t\u1eebng m\u1ea3nh v\u00e0o \u0111\u00fang \u00f4 trong khung. C\u1ea7n l\u01b0u .pptm.")
        Case "NEMBONG": h = U("M\u1ed7i d\u00f2ng m\u1ed9t c\u00e2u h\u1ecfi c\u00f3 2\u20134 ph\u01b0\u01a1ng \u00e1n A\u2013D v\u00e0 \u0111\u00e1p \u00e1n \u0111\u00fang. Khi ch\u01a1i: k\u00e9o qu\u1ea3 b\u00f3ng v\u00e0o r\u1ed5 c\u00f3 \u0111\u00e1p \u00e1n \u0111\u00fang. C\u1ea7n l\u01b0u .pptm.")
        Case "CANBANG": h = U("M\u1ed7i d\u00f2ng m\u1ed9t l\u1ea7n c\u00e2n: v\u1eadt \u1edf \u0111\u0129a tr\u00e1i v\u00e0 kh\u1ed1i l\u01b0\u1ee3ng c\u1ee7a n\u00f3, c\u00e1c qu\u1ea3 c\u00e2n (2\u201310 qu\u1ea3, c\u00e1ch nhau d\u1ea5u ph\u1ea9y). Ph\u1ea3i c\u00f3 c\u00e1ch ch\u1ecdn qu\u1ea3 c\u00e2n b\u1eb1ng \u0111\u00fang kh\u1ed1i l\u01b0\u1ee3ng. Khi ch\u01a1i: k\u00e9o qu\u1ea3 c\u00e2n v\u00e0o \u0111\u0129a ph\u1ea3i. C\u1ea7n l\u01b0u .pptm.")
        Case "DICHO": h = U("M\u1ed7i d\u00f2ng m\u1ed9t m\u00f3n h\u00e0ng v\u00e0 gi\u00e1 (\u0111\u1ed3ng). T\u1edd ti\u1ec1n d\u00f9ng \u0111\u01b0\u1ee3c v\u00e0 s\u1ed1 t\u1edd m\u1ed7i lo\u1ea1i \u1edf b\u1ea3ng t\u00f9y ch\u1ecdn. Khi ch\u01a1i: k\u00e9o ti\u1ec1n v\u00e0o v\u00ed \u0111\u1ec3 tr\u1ea3 \u0111\u00fang gi\u00e1. C\u1ea7n l\u01b0u .pptm.")
        Case "TRUCTG": h = U("M\u1ed7i d\u00f2ng m\u1ed9t s\u1ef1 ki\u1ec7n v\u00e0 n\u0103m (3\u20138 s\u1ef1 ki\u1ec7n, m\u1ed7i s\u1ef1 ki\u1ec7n m\u1ed9t n\u0103m kh\u00e1c nhau). N\u0103m tr\u01b0\u1edbc C\u00f4ng nguy\u00ean ghi s\u1ed1 \u00e2m. D\u00f9ng \u0111\u01b0\u1ee3c cho tr\u1ee5c s\u1ed1: c\u1ed9t N\u0103m ghi s\u1ed1. Khi ch\u01a1i: k\u00e9o th\u1ebb v\u00e0o \u0111\u00fang m\u1ed1c tr\u00ean tr\u1ee5c. C\u1ea7n l\u01b0u .pptm.")
        Case "VONGQUAY": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t \u00f4 tr\u00ean v\u00f2ng quay (2\u201316 \u00f4). Tr\u00f2 n\u00e0y d\u00f9ng macro: h\u00e3y l\u01b0u b\u00e0i gi\u1ea3ng d\u1ea1ng .pptm.")
        Case "BANGDIEM": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t \u0111\u1ed9i (2\u20136 \u0111\u1ed9i). Tr\u00f2 n\u00e0y d\u00f9ng macro: h\u00e3y l\u01b0u b\u00e0i gi\u1ea3ng d\u1ea1ng .pptm. C\u00f3 th\u1ec3 \u0111\u1eb7t slide b\u1ea3ng \u0111i\u1ec3m \u1edf b\u1ea5t k\u1ef3 \u0111\u00e2u v\u00e0 quay l\u1ea1i b\u1eb1ng li\u00ean k\u1ebft.")
        Case "BANGO": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t \u00f4 tr\u00ean b\u1ea3ng (2\u201325 \u00f4): t\u1ed1i \u0111a 5 ch\u1ee7 \u0111\u1ec1, m\u1ed7i ch\u1ee7 \u0111\u1ec1 t\u1ed1i \u0111a 5 c\u00e2u. \u0110i\u1ec3m \u0111\u1ec3 tr\u1ed1ng s\u1ebd t\u1ef1 \u0111\u00e1nh 100, 200... Khi ch\u01a1i: ch\u1ecdn \u00f4, tr\u1ea3 l\u1eddi, b\u1ea5m \u0110\u00c1P \u00c1N r\u1ed3i quay v\u1ec1 b\u1ea3ng.")
        Case "NHANH": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t c\u00e2u h\u1ecfi t\u00ednh gi\u1edd. Khi ch\u01a1i: b\u1ea5m B\u1eaeT \u0110\u1ea6U, \u0111\u1ed3ng h\u1ed3 ch\u1ea1y, s\u1ed1 gi\u00e2y gi\u1ea3m d\u1ea7n t\u1eebng gi\u00e2y, h\u1ebft gi\u1edd th\u00ec hi\u1ec7n H\u1ebeT GI\u1edc. S\u1ed1 gi\u00e2y \u0111\u1ec3 tr\u1ed1ng s\u1ebd l\u1ea5y gi\u00e1 tr\u1ecb m\u1eb7c \u0111\u1ecbnh \u1edf b\u1ea3ng t\u00f9y ch\u1ecdn.")
        Case "XEPCHU": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t t\u1eeb ho\u1eb7c c\u1ee5m t\u1eeb (2\u201316 ch\u1eef c\u00e1i). C\u00e1c ch\u1eef c\u00e1i \u0111\u01b0\u1ee3c x\u00e1o tr\u1ed9n. C\u00e1ch ch\u01a1i K\u00e9o th\u1ea3 (m\u1eb7c \u0111\u1ecbnh, l\u01b0u b\u00e0i d\u1ea1ng .pptm): h\u1ecdc sinh k\u00e9o t\u1eebng ch\u1eef c\u00e1i v\u00e0o \u00f4, \u0111\u00fang th\u00ec ch\u1eef n\u1eb1m g\u1ecdn trong \u00f4. C\u00e1ch ch\u01a1i B\u1ea5m: b\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 hi\u1ec7n l\u1ea7n l\u01b0\u1ee3t t\u1eebng ch\u1eef.")
        Case "DOANCHU": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t t\u1eeb b\u00ed \u1ea9n (t\u1ed1i \u0111a 16 ch\u1eef c\u00e1i) k\u00e8m g\u1ee3i \u00fd. Khi ch\u01a1i: h\u1ecdc sinh \u0111o\u00e1n ch\u1eef c\u00e1i, b\u1ea5m ph\u00edm ch\u1eef tr\u00ean m\u00e0n h\u00ecnh \u0111\u1ec3 m\u1edf c\u00e1c \u00f4 c\u00f3 ch\u1eef \u0111\u00f3 (kh\u00f4ng ph\u00e2n bi\u1ec7t d\u1ea5u).")
        Case "DIENTU": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t c\u00e2u c\u00f3 ch\u1ed7 tr\u1ed1ng ghi b\u1eb1ng ___, m\u1ed9t t\u1eeb \u0111\u00fang v\u00e0 1\u20133 t\u1eeb sai. Khi ch\u01a1i: k\u00e9o t\u1eeb th\u1ea3 v\u00e0o c\u00e2u (C\u00e1ch ch\u01a1i 2, c\u1ea7n l\u01b0u .pptm) ho\u1eb7c b\u1ea5m v\u00e0o t\u1eeb (C\u00e1ch ch\u01a1i 1); t\u1eeb \u0111\u00fang s\u1ebd \u0111\u01b0\u1ee3c \u0111i\u1ec1n v\u00e0o c\u00e2u.")
        Case "NOICAP": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t c\u1eb7p gh\u00e9p \u0111\u00fang (2\u201324 c\u1eb7p, m\u1ed7i slide t\u1ed1i \u0111a 6 c\u1eb7p). C\u1ed9t B \u0111\u01b0\u1ee3c x\u00e1o tr\u1ed9n. M\u1eb7c \u0111\u1ecbnh ch\u01a1i K\u00e9o th\u1ea3: h\u1ecdc sinh k\u00e9o v\u1ebf A th\u1ea3 v\u00e0o v\u1ebf B \u0111\u00fang (c\u1ea7n l\u01b0u .pptm). C\u00e1ch ch\u01a1i = B\u1ea5m: b\u1ea5m v\u00e0o v\u1ebf A \u0111\u1ec3 hi\u1ec7n \u0111\u01b0\u1eddng n\u1ed1i t\u1edbi v\u1ebf B \u0111\u00fang.")
        Case "PHANLOAI": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t m\u1ee5c (4\u201316 m\u1ee5c) v\u00e0 t\u00ean nh\u00f3m c\u1ee7a n\u00f3 (2\u20134 nh\u00f3m). M\u1eb7c \u0111\u1ecbnh ch\u01a1i K\u00e9o th\u1ea3: h\u1ecdc sinh t\u1ef1 k\u00e9o m\u1ee5c v\u00e0o gi\u1ecf (c\u1ea7n l\u01b0u .pptm). C\u00e1ch ch\u01a1i = B\u1ea5m: b\u1ea5m v\u00e0o m\u1ee5c \u0111\u1ec3 \u0111\u01b0a v\u00e0o \u0111\u00fang gi\u1ecf, kh\u00f4ng c\u1ea7n macro.")
        Case "SAPXEP": h = U("Nh\u1eadp c\u00e1c m\u1ee5c theo \u0110\u00daNG th\u1ee9 t\u1ef1 t\u1eeb tr\u00ean xu\u1ed1ng (3\u201310 m\u1ee5c). Khi ch\u01a1i c\u00e1c th\u1ebb \u0111\u01b0\u1ee3c x\u00e1o tr\u1ed9n. M\u1eb7c \u0111\u1ecbnh ch\u01a1i K\u00e9o th\u1ea3: h\u1ecdc sinh k\u00e9o th\u1ebb v\u00e0o \u00f4 s\u1ed1 th\u1ee9 t\u1ef1 (c\u1ea7n l\u01b0u .pptm). C\u00e1ch ch\u01a1i = B\u1ea5m: b\u1ea5m v\u00e0o th\u1ebb \u0111\u1ec3 xem s\u1ed1 th\u1ee9 t\u1ef1 \u0111\u00fang, b\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 hi\u1ec7n l\u1ea7n l\u01b0\u1ee3t.")
        Case "THEGHINHO": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t th\u1ebb hai m\u1eb7t: t\u1eeb v\u00e0 ngh\u0129a, c\u00e2u h\u1ecfi v\u00e0 \u0111\u00e1p \u00e1n, kh\u00e1i ni\u1ec7m v\u00e0 \u0111\u1ecbnh ngh\u0129a... Khi ch\u01a1i: b\u1ea5m v\u00e0o th\u1ebb \u0111\u1ec3 l\u1eadt qua l\u1ea1i.")
        Case "HAIQUA": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t qu\u1ea3 tr\u00ean c\u00e2y (2\u201312 qu\u1ea3). Khi ch\u01a1i: ch\u1ecdn qu\u1ea3, tr\u1ea3 l\u1eddi c\u00e2u h\u1ecfi, b\u1ea5m \u0110\u00c1P \u00c1N r\u1ed3i quay v\u1ec1 c\u00e2y.")
        Case "BOCTHAM": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t l\u00e1 th\u0103m (2\u201360): t\u00ean h\u1ecdc sinh, nh\u00f3m ho\u1eb7c c\u00e2u h\u1ecfi. M\u1ed7i l\u1ea7n b\u1ea5m B\u1ed0C TH\u0102M s\u1ebd ch\u1ecdn ng\u1eabu nhi\u00ean, m\u1eb7c \u0111\u1ecbnh kh\u00f4ng b\u1ed1c tr\u00f9ng. Tr\u00f2 n\u00e0y d\u00f9ng macro: h\u00e3y l\u01b0u b\u00e0i gi\u1ea3ng d\u1ea1ng .pptm.")
        Case "DUAVEDICH": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t \u0111\u1ed9i (2\u20136 \u0111\u1ed9i). B\u1ea5m +1 \u0111\u1ec3 \u0111\u1ed9i ti\u1ebfn m\u1ed9t b\u01b0\u1edbc, \u0111\u1ed9i \u0111\u1ea7u ti\u00ean v\u1ec1 \u0111\u00edch s\u1ebd \u0111\u01b0\u1ee3c th\u00f4ng b\u00e1o. Tr\u00f2 n\u00e0y d\u00f9ng macro: h\u00e3y l\u01b0u b\u00e0i gi\u1ea3ng d\u1ea1ng .pptm.")
        Case "DOHINH": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t c\u00e2u: c\u1ed9t \u0111\u1ea7u l\u00e0 h\u00ecnh (b\u1ea5m v\u00e0o \u00f4 r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh) ho\u1eb7c c\u00e2u \u0111\u1ed1 b\u1eb1ng ch\u1eef, sau \u0111\u00f3 2\u20134 l\u1ef1a ch\u1ecdn v\u00e0 \u0111\u00e1p \u00e1n \u0111\u00fang A/B/C/D. Khi ch\u01a1i: b\u1ea5m v\u00e0o l\u1ef1a ch\u1ecdn \u0111\u1ec3 ki\u1ec3m tra.")
        Case "HAITHAT": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t l\u01b0\u1ee3t g\u1ed3m 3 nh\u1eadn \u0111\u1ecbnh, trong \u0111\u00f3 c\u00f3 1 c\u00e2u gi\u1ea3. C\u1ed9t C\u00e2u gi\u1ea3 ghi 1, 2 ho\u1eb7c 3. Khi ch\u01a1i: b\u1ea5m v\u00e0o t\u1eebng nh\u1eadn \u0111\u1ecbnh \u0111\u1ec3 l\u1eadt TH\u1eacT/GI\u1ea2; l\u1eddi gi\u1ea3i th\u00edch hi\u1ec7n c\u00f9ng c\u00e2u gi\u1ea3.")
        Case "LEOTHANG": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t b\u1eadc thang (3\u201315 c\u00e2u), x\u1ebfp t\u1eeb d\u1ec5 \u0111\u1ebfn kh\u00f3. \u0110i\u1ec3m \u0111\u1ec3 tr\u1ed1ng s\u1ebd t\u1ef1 \u0111\u00e1nh 10, 20, 30... B\u1eadc 5, 10, 15 l\u00e0 m\u1ed1c an to\u00e0n. Khi ch\u01a1i: b\u1ea5m l\u1ef1a ch\u1ecdn \u0111\u1ec3 ki\u1ec3m tra, n\u00fat 50:50 b\u1ecf b\u1edbt hai l\u1ef1a ch\u1ecdn sai.")
        Case "MECUNG": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t ng\u00e3 r\u1ebd (2\u201315): c\u00e2u h\u1ecfi, c\u1eeda \u0111\u00fang v\u00e0 1\u20132 c\u1eeda sai. C\u00e1c c\u1eeda \u0111\u01b0\u1ee3c x\u00e1o v\u1ecb tr\u00ed. Khi ch\u01a1i: ch\u1ecdn \u0111\u00fang c\u1eeda th\u00ec sang ng\u00e3 r\u1ebd ti\u1ebfp theo, ch\u1ecdn sai th\u00ec v\u00e0o ng\u00f5 c\u1ee5t v\u00e0 quay l\u1ea1i.")
        Case "KHOBAU": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t tr\u1ea1m tr\u00ean b\u1ea3n \u0111\u1ed3 (2\u20138 tr\u1ea1m): t\u00ean tr\u1ea1m, th\u1eed th\u00e1ch v\u00e0 \u0111\u00e1p \u00e1n. Khi ch\u01a1i: b\u1ea5m tr\u1ea1m \u0111ang s\u00e1ng \u0111\u1ec3 nh\u1eadn th\u1eed th\u00e1ch, xong th\u00ec v\u1ec1 b\u1ea3n \u0111\u1ed3 \u0111i ti\u1ebfp; qua h\u1ebft tr\u1ea1m s\u1ebd m\u1edf kho b\u00e1u.")
        Case "HINHGIONG": h = U("M\u1ed7i d\u00f2ng m\u1ed9t l\u01b0\u1ee3t: h\u00ecnh m\u1eabu, h\u00ecnh gi\u1ed1ng (\u0111\u1ec3 tr\u1ed1ng th\u00ec d\u00f9ng l\u1ea1i h\u00ecnh m\u1eabu) v\u00e0 1\u20133 h\u00ecnh kh\u00e1c. D\u00f9ng \u0111\u01b0\u1ee3c h\u00ecnh \u1ea3nh (Ch\u00e8n h\u00ecnh), ch\u1eef, t\u00ean m\u00e0u (m\u00e0u \u0111\u1ecf...) ho\u1eb7c t\u00ean h\u00ecnh kh\u1ed1i (h\u00ecnh tr\u00f2n...).")
        Case "GHEPBONG": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t con v\u1eadt, \u0111\u1ed3 v\u1eadt: b\u1ea5m v\u00e0o \u00f4 H\u00ecnh r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh. N\u00ean d\u00f9ng \u1ea3nh PNG n\u1ec1n trong su\u1ed1t: c\u1ed9t B\u00f3ng \u0111\u1ec3 tr\u1ed1ng th\u00ec add-in t\u1ef1 t\u1ea1o b\u00f3ng \u0111en. B\u00f3ng c\u1ee7a c\u00e1c d\u00f2ng kh\u00e1c l\u00e0m l\u1ef1a ch\u1ecdn sai, n\u00ean c\u1ea7n \u00edt nh\u1ea5t 2 d\u00f2ng (t\u1ed1t nh\u1ea5t 3).")
        Case "DEMSO": h = U("M\u1ed7i d\u00f2ng m\u1ed9t l\u01b0\u1ee3t: \u0111\u1ed3 v\u1eadt (h\u00ecnh ho\u1eb7c bi\u1ec3u t\u01b0\u1ee3ng nh\u01b0 \u2605 \u25cf), s\u1ed1 l\u01b0\u1ee3ng 1\u201310. Hai s\u1ed1 sai \u0111\u1ec3 tr\u1ed1ng s\u1ebd t\u1ef1 ch\u1ecdn s\u1ed1 g\u1ea7n \u0111\u00fang. Khi ch\u01a1i b\u00e9 \u0111\u1ebfm r\u1ed3i k\u00e9o s\u1ed1 v\u00e0o \u00f4 d\u1ea5u h\u1ecfi (C\u00e1ch ch\u01a1i 2, c\u1ea7n l\u01b0u .pptm) ho\u1eb7c b\u1ea5m s\u1ed1 (C\u00e1ch ch\u01a1i 1).")
        Case "BIENMAT": h = U("M\u1ed7i d\u00f2ng m\u1ed9t l\u01b0\u1ee3t: 3\u20135 \u0111\u1ed3 v\u1eadt (h\u00ecnh, ch\u1eef, m\u00e0u ho\u1eb7c h\u00ecnh kh\u1ed1i) v\u00e0 s\u1ed1 th\u1ee9 t\u1ef1 \u0111\u1ed3 v\u1eadt s\u1ebd bi\u1ebfn m\u1ea5t. Khi ch\u01a1i: b\u1ea5m NH\u1eaeM M\u1eaeT, m\u00e0n che hi\u1ec7n l\u00ean r\u1ed3i \u0111\u1ed3 v\u1eadt bi\u1ebfn m\u1ea5t; b\u1ea5m \u0110\u00c1P \u00c1N \u0111\u1ec3 n\u00f3 hi\u1ec7n l\u1ea1i.")
        Case "NHANBIET": h = U("M\u1ed7i d\u00f2ng m\u1ed9t y\u00eau c\u1ea7u c\u00f4 \u0111\u1ecdc cho b\u00e9, \u0111\u00e1p \u00e1n \u0111\u00fang v\u00e0 1\u20133 l\u1ef1a ch\u1ecdn sai. Ghi t\u00ean m\u00e0u (m\u00e0u \u0111\u1ecf, m\u00e0u xanh l\u00e1...) s\u1ebd hi\u1ec7n ch\u1ea5m m\u00e0u; ghi t\u00ean h\u00ecnh (h\u00ecnh tr\u00f2n, h\u00ecnh vu\u00f4ng, h\u00ecnh tam gi\u00e1c, h\u00ecnh sao, h\u00ecnh tr\u00e1i tim...) s\u1ebd hi\u1ec7n h\u00ecnh kh\u1ed1i; ch\u1eef v\u00e0 s\u1ed1 hi\u1ec7n ch\u1eef to.")
        Case "NGHETIENG": h = U("M\u1ed7i d\u00f2ng m\u1ed9t l\u01b0\u1ee3t: b\u1ea5m v\u00e0o \u00f4 \u00c2m thanh r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh \u0111\u1ec3 ch\u1ecdn file .mp3/.wav (\u00e2m thanh \u0111\u01b0\u1ee3c nh\u00fang v\u00e0o b\u00e0i). \u0110\u00e1p \u00e1n v\u00e0 l\u1ef1a ch\u1ecdn sai n\u00ean l\u00e0 h\u00ecnh \u1ea3nh. Khi ch\u01a1i: b\u1ea5m NGHE \u0111\u1ec3 ph\u00e1t.")
        Case "DIEMKHAC": h = U("M\u1ed7i d\u00f2ng m\u1ed9t c\u1eb7p tranh (Ch\u00e8n h\u00ecnh v\u00e0o hai \u00f4) v\u00e0 s\u1ed1 \u0111i\u1ec3m kh\u00e1c. Sau khi T\u1ea1o, k\u00e9o c\u00e1c v\u00f2ng tr\u00f2n \u0111\u1ecf tr\u00ean tranh b\u00ean PH\u1ea2I t\u1edbi \u0111\u00fang ch\u1ed7 kh\u00e1c nhau r\u1ed3i b\u1ea5m T\u1ea1o / C\u1eadp nh\u1eadt l\u1ea7n n\u1eefa: v\u00f9ng b\u1ea5m s\u1ebd kh\u1edbp theo v\u00f2ng \u0111\u1ecf.")
        Case "GANNHAN": h = U("D\u00e1n (Ctrl+V) h\u00ecnh c\u1ea7n g\u1eafn nh\u00e3n (c\u00e2y, c\u01a1 th\u1ec3, b\u1ea3n \u0111\u1ed3...) v\u00e0o slide n\u00e0y. M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t nh\u00e3n (2\u201310). Sau khi T\u1ea1o, k\u00e9o c\u00e1c ghim s\u1ed1 t\u1edbi \u0111\u00fang v\u1ecb tr\u00ed tr\u00ean h\u00ecnh r\u1ed3i b\u1ea5m T\u1ea1o / C\u1eadp nh\u1eadt l\u1ea7n n\u1eefa \u0111\u1ec3 gi\u1eef v\u1ecb tr\u00ed.")
        Case "KEOCO": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t c\u00e2u h\u1ecfi (2\u201350). \u0110\u1eb7t t\u00ean hai \u0111\u1ed9i v\u00e0 s\u1ed1 b\u01b0\u1edbc \u0111\u1ec3 th\u1eafng \u1edf b\u1ea3ng t\u00f9y ch\u1ecdn. Khi ch\u01a1i: \u0111\u1ed9i tr\u1ea3 l\u1eddi \u0111\u00fang th\u00ec b\u1ea5m n\u00fat c\u1ee7a \u0111\u1ed9i \u0111\u00f3, d\u00e2y nh\u00edch m\u1ed9t b\u01b0\u1edbc; C\u00e2u ti\u1ebfp \u0111\u1ed5i c\u00e2u h\u1ecfi. Tr\u00f2 n\u00e0y d\u00f9ng macro: l\u01b0u b\u00e0i d\u1ea1ng .pptm.")
        Case "TRONGCAY": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t c\u00e2u h\u1ecfi (2\u201320). Ki\u1ec3u Tr\u1ed3ng c\u00e2y: c\u00e2y l\u1edbn d\u1ea7n, ra qu\u1ea3. Ki\u1ec3u Leo n\u00fai: ng\u01b0\u1eddi leo l\u00ean d\u1ea7n t\u1edbi \u0111\u1ec9nh. Khi ch\u01a1i: tr\u1ea3 l\u1eddi \u0111\u00fang th\u00ec b\u1ea5m \u0110\u00daNG R\u1ed2I \u0111\u1ec3 hi\u1ec7n \u0111\u00e1p \u00e1n v\u00e0 c\u00e2y l\u1edbn th\u00eam.")
        Case "COONTAP": h = U("M\u1ed7i d\u00f2ng l\u00e0 c\u00e2u h\u1ecfi c\u1ee7a m\u1ed9t \u00f4 tr\u00ean b\u00e0n c\u1edd (6\u201330 \u00f4), theo th\u1ee9 t\u1ef1 \u00f4 1, 2, 3... Ch\u1ecdn s\u1ed1 \u0111\u1ed9i 1\u20134. Khi ch\u01a1i: b\u1ea5m TUNG X\u00daC X\u1eaeC, qu\u00e2n c\u1edd t\u1ef1 \u0111i, c\u00e2u h\u1ecfi c\u1ee7a \u00f4 hi\u1ec7n l\u00ean. Tr\u00f2 n\u00e0y d\u00f9ng macro: l\u01b0u b\u00e0i d\u1ea1ng .pptm.")
        Case "THOATHIEM": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t ph\u00f2ng (2\u201310): c\u00e2u \u0111\u1ed1, m\u00e3 m\u1edf c\u1eeda l\u00e0 s\u1ed1 1\u20136 ch\u1eef s\u1ed1, g\u1ee3i \u00fd n\u1ebfu c\u00f3. Khi ch\u01a1i: b\u1ea5m ph\u00edm s\u1ed1 r\u1ed3i M\u1ede; \u0111\u00fang m\u00e3 th\u00ec c\u1eeda m\u1edf v\u00e0 hi\u1ec7n n\u00fat sang ph\u00f2ng ti\u1ebfp. B\u1ea5m B\u1eaeT \u0110\u1ea6U \u1edf slide \u0111\u1ea7u \u0111\u1ec3 \u0111\u1eb7t l\u1ea1i c\u00e1c ph\u00f2ng. Tr\u00f2 n\u00e0y d\u00f9ng macro: l\u01b0u b\u00e0i d\u1ea1ng .pptm.")
        Case "TIMTU": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t t\u1eeb c\u1ea7n t\u00ecm (2\u201312 t\u1eeb, m\u1ed7i t\u1eeb t\u1ed1i \u0111a 12 ch\u1eef c\u00e1i). T\u1eeb \u0111\u01b0\u1ee3c b\u1ecf d\u1ea5u, b\u1ecf kho\u1ea3ng tr\u1eafng khi \u0111\u01b0a v\u00e0o b\u1ea3ng. C\u1ed9t th\u1ee9 hai (kh\u00f4ng b\u1eaft bu\u1ed9c) l\u00e0 g\u1ee3i \u00fd hi\u1ec7n trong danh s\u00e1ch thay cho t\u1eeb. Tr\u00f2 n\u00e0y d\u00f9ng macro: l\u01b0u b\u00e0i d\u1ea1ng .pptm.")
        Case "CONGCU": h = U("M\u1ed9t b\u1ed9 c\u00f4ng c\u1ee5: \u0111\u1ed3ng h\u1ed3 \u0111\u1ebfm ng\u01b0\u1ee3c, chia nh\u00f3m ng\u1eabu nhi\u00ean, t\u00edn hi\u1ec7u y\u00ean l\u1eb7ng. M\u1ed7i d\u00f2ng l\u00e0 t\u00ean m\u1ed9t h\u1ecdc sinh \u0111\u1ec3 chia nh\u00f3m (c\u00f3 th\u1ec3 \u0111\u1ec3 tr\u1ed1ng n\u1ebfu ch\u1ec9 d\u00f9ng \u0111\u1ed3ng h\u1ed3). Tr\u00f2 n\u00e0y d\u00f9ng macro: l\u01b0u b\u00e0i d\u1ea1ng .pptm.")
        Case "MATTHU": h = U("M\u1ed7i d\u00f2ng l\u00e0 m\u1ed9t m\u1eadt th\u01b0. C\u00e1ch m\u00e3 h\u00f3a: 1 = vi\u1ebft ng\u01b0\u1ee3c, 2 = s\u1ed1 thay ch\u1eef (A=1, B=2...), 3 = d\u1eddi ch\u1eef (s\u1ed1 b\u01b0\u1edbc \u1edf b\u1ea3ng t\u00f9y ch\u1ecdn). Th\u00f4ng \u0111i\u1ec7p \u0111\u01b0\u1ee3c b\u1ecf d\u1ea5u khi m\u00e3 h\u00f3a. Khi ch\u01a1i: b\u1ea5m QUY T\u1eaeC, G\u1ee2I \u00dd ho\u1eb7c GI\u1ea2I M\u00c3.")
    End Select
    GameHelp = h & vbCr & U("Th\u00eam d\u00f2ng: b\u1ea5m chu\u1ed9t v\u00e0o b\u1ea3ng, ch\u1ecdn Layout > Insert Below. C\u00f3 th\u1ec3 nh\u1eadp t\u1eeb Excel/CSV b\u1eb1ng n\u00fat Nh\u1eadp Excel. Xong th\u00ec b\u1ea5m ""T\u1ea1o / C\u1eadp nh\u1eadt"".")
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
    common1 = Array(U("Ti\u00eau \u0111\u1ec1 tr\u00f2 ch\u01a1i"), GameTitle(g))
    common2 = Choice(U("Giao di\u1ec7n"), U("Vui nh\u1ed9n|Bi\u1ec3n xanh|R\u1eebng xanh|K\u1eb9o ng\u1ecdt|\u0110\u00eam sao|T\u1ed1i gi\u1ea3n|M\u1ea7m non|Ti\u1ec3u h\u1ecdc|Trung h\u1ecdc"), DefaultThemeIdx(g))
    Select Case g
        Case "OCHU"
            GameOpts = Array(common1, common2, Array(U("T\u1eeb kh\u00f3a (\u0111\u1ec3 tr\u1ed1ng: t\u1ef1 gh\u00e9p)"), ""), Array(U("G\u1ee3i \u00fd t\u1eeb kh\u00f3a"), ""))
        Case "MANHGHEP"
            GameOpts = Array(common1, common2, Array(U("\u0110\u00e1p \u00e1n b\u1ee9c \u1ea3nh"), ""))
        Case "CHOTHUAN"
            GameOpts = Array(common1, common2, Choice(U("B\u1ea1n th\u00fa"), AnimalChoices(), 9), Choice(U("Khi k\u00e9o sai"), U("Tr\u1ea3 v\u1ec1 ngay|\u0110\u1ec3 nguy\u00ean, b\u1ea5m Ki\u1ec3m tra"), 1))
        Case "GHEPTRANH"
            GameOpts = Array(common1, common2, Choice(U("Hi\u1ec7n tranh m\u1edd l\u00e0m m\u1eabu trong khung"), U("Kh\u00f4ng|C\u00f3"), 2), Choice(U("Khi k\u00e9o sai"), U("Tr\u1ea3 v\u1ec1 ngay|\u0110\u1ec3 nguy\u00ean, b\u1ea5m Ki\u1ec3m tra"), 1))
        Case "CANBANG"
            GameOpts = Array(common1, common2, Choice(U("Hi\u1ec7n t\u1ed5ng \u1edf \u0111\u0129a ph\u1ea3i"), U("C\u00f3|Kh\u00f4ng"), 1))
        Case "DICHO"
            GameOpts = Array(common1, common2, Array(U("C\u00e1c t\u1edd ti\u1ec1n d\u00f9ng \u0111\u01b0\u1ee3c (ngh\u00ecn \u0111\u1ed3ng, c\u00e1ch nhau d\u1ea5u ph\u1ea9y)"), "1, 2, 5, 10, 20, 50"), Array(U("S\u1ed1 t\u1edd m\u1ed7i lo\u1ea1i (1\u20133)"), "2"))
        Case "TRUCTG"
            GameOpts = Array(common1, common2, Choice(U("Hi\u1ec7n n\u0103m \u1edf hai \u0111\u1ea7u tr\u1ee5c"), U("C\u00f3|Kh\u00f4ng"), 1), Choice(U("Khi k\u00e9o sai"), U("Tr\u1ea3 v\u1ec1 ngay|\u0110\u1ec3 nguy\u00ean, b\u1ea5m Ki\u1ec3m tra"), 1))
        Case "NEMBONG"
            GameOpts = Array(common1, common2, Choice(U("Khi k\u00e9o sai"), U("Tr\u1ea3 v\u1ec1 ngay|\u0110\u1ec3 nguy\u00ean, b\u1ea5m Ki\u1ec3m tra"), 1))
        Case "LATCAP"
            GameOpts = Array(common1, common2, Array(U("T\u1eeb kh\u00f3a c\u1ee7a \u1ea3nh b\u00ed \u1ea9n"), ""), Array(U("S\u1ed1 \u0111\u1ed9i (1\u20134)"), "2"), _
                             Array(U("\u0110i\u1ec3m m\u1ed7i c\u1eb7p"), "10"), Array(U("\u0110i\u1ec3m \u0111o\u00e1n \u0111\u00fang t\u1eeb kh\u00f3a"), "30"), _
                             Choice(U("C\u00e1ch ch\u01a1i"), U("Gi\u00e1o vi\u00ean t\u1ef1 l\u1eadt|T\u1ef1 \u0111\u1ed9ng ch\u1ea5m (c\u1ea7n l\u01b0u .pptm)"), 2))
        Case "BANGDIEM"
            GameOpts = Array(common1, common2, Array(U("\u0110i\u1ec3m m\u1ed7i l\u1ea7n b\u1ea5m"), "1"))
        Case "NHANH"
            GameOpts = Array(common1, common2, Array(U("S\u1ed1 gi\u00e2y m\u1eb7c \u0111\u1ecbnh m\u1ed7i c\u00e2u"), "15"), _
                             Choice(U("Ki\u1ec3u \u0111\u1ed3ng h\u1ed3"), U("Thanh ngang|V\u00f2ng tr\u00f2n"), 2))
        Case "HAIQUA"
            GameOpts = Array(common1, common2, Choice(U("Ki\u1ec3u"), U("C\u00e2y t\u00e1o|B\u00f3ng bay"), 1), _
                             Choice(U("\u0110\u00e1nh d\u1ea5u \u00f4 \u0111\u00e3 m\u1edf (c\u1ea7n l\u01b0u .pptm)"), U("Kh\u00f4ng|C\u00f3"), 1))
        Case "HOPQUA", "BANGO"
            GameOpts = Array(common1, common2, Choice(U("\u0110\u00e1nh d\u1ea5u \u00f4 \u0111\u00e3 m\u1edf (c\u1ea7n l\u01b0u .pptm)"), U("Kh\u00f4ng|C\u00f3"), 1))
        Case "BOCTHAM"
            GameOpts = Array(common1, common2, Choice(U("Cho b\u1ed1c tr\u00f9ng t\u00ean"), U("Kh\u00f4ng|C\u00f3"), 1))
        Case "DUAVEDICH"
            GameOpts = Array(common1, common2, Array(U("S\u1ed1 b\u01b0\u1edbc v\u1ec1 \u0111\u00edch (3\u201330)"), "10"))
        Case "PHANLOAI"
            GameOpts = Array(common1, common2, Choice(U("C\u00e1ch ch\u01a1i (k\u00e9o th\u1ea3 c\u1ea7n l\u01b0u .pptm)"), U("B\u1ea5m|K\u00e9o th\u1ea3"), 2), _
                             Choice(U("Khi k\u00e9o sai"), U("Tr\u1ea3 v\u1ec1 ngay|\u0110\u1ec3 nguy\u00ean, b\u1ea5m Ki\u1ec3m tra"), 1))
        Case "LEOTHANG"
            GameOpts = Array(common1, common2, Choice(U("Tr\u1ee3 gi\u00fap 50:50"), U("C\u00f3|Kh\u00f4ng"), 1))
        Case "XEPCHU"
            GameOpts = Array(common1, common2, Choice(U("C\u00e1ch ch\u01a1i (k\u00e9o th\u1ea3 c\u1ea7n l\u01b0u .pptm)"), U("B\u1ea5m|K\u00e9o th\u1ea3"), 2), _
                             Choice(U("Khi k\u00e9o sai"), U("Tr\u1ea3 v\u1ec1 ngay|\u0110\u1ec3 nguy\u00ean, b\u1ea5m Ki\u1ec3m tra"), 1))
        Case "SAPXEP", "NOICAP", "DIENTU", "GHEPBONG", "GANNHAN", "DEMSO"
            GameOpts = Array(common1, common2, Choice(U("C\u00e1ch ch\u01a1i (k\u00e9o th\u1ea3 c\u1ea7n l\u01b0u .pptm)"), U("B\u1ea5m|K\u00e9o th\u1ea3"), 2), _
                             Choice(U("Khi k\u00e9o sai"), U("Tr\u1ea3 v\u1ec1 ngay|\u0110\u1ec3 nguy\u00ean, b\u1ea5m Ki\u1ec3m tra"), 1))
        Case "KEOCO"
            GameOpts = Array(common1, common2, Array(U("T\u00ean \u0111\u1ed9i b\u00ean tr\u00e1i"), U("\u0110\u1ed9i \u0110\u1ecf")), Array(U("T\u00ean \u0111\u1ed9i b\u00ean ph\u1ea3i"), U("\u0110\u1ed9i Xanh")), Array(U("S\u1ed1 b\u01b0\u1edbc \u0111\u1ec3 th\u1eafng (3\u201310)"), "5"))
        Case "TRONGCAY"
            GameOpts = Array(common1, common2, Choice(U("Ki\u1ec3u"), U("Tr\u1ed3ng c\u00e2y|Leo n\u00fai"), 1))
        Case "COONTAP"
            GameOpts = Array(common1, common2, Array(U("S\u1ed1 \u0111\u1ed9i (1\u20134)"), "2"))
        Case "CONGCU"
            GameOpts = Array(common1, common2, Array(U("S\u1ed1 nh\u00f3m khi chia (2\u20138)"), "4"), Array(U("Th\u1eddi gian m\u1eb7c \u0111\u1ecbnh (ph\u00fat)"), "5"))
        Case "MATTHU"
            GameOpts = Array(common1, common2, Array(U("S\u1ed1 b\u01b0\u1edbc d\u1eddi ch\u1eef (c\u00e1ch 3, t\u1eeb 1 \u0111\u1ebfn 25)"), "3"))
        Case Else
            GameOpts = Array(common1, common2)
    End Select
End Function

' Tuy chon chon tu danh sach: o nhan ghi cac so quy doi, o gia tri ghi "1 ? Ten"
'  phan tu 0: nhan, 1: gia tri mac dinh, 2: cac lua chon (ngan bang |)
Private Function Choice(ByVal label As String, ByVal choices As String, ByVal defIdx As Long) As Variant
    Dim ch As Variant, i As Long, s As String
    ch = Split(choices, "|")
    s = label & vbCr & U("G\u00f5 s\u1ed1: ")
    For i = 0 To UBound(ch)
        If i > 0 Then s = s & ", "
        s = s & (i + 1) & " = " & ch(i)
    Next i
    Choice = Array(s, ChoiceText(ch, defIdx), choices)
End Function

Public Function ChoiceText(ByVal ch As Variant, ByVal k As Long) As String
    ChoiceText = k & U(" \u00b7 ") & ch(k - 1)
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
' "so ? ten" vao bang cho giao vien thay; tra ve thong bao loi neu nhap sai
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
                NormalizeOpts = U("T\u00f9y ch\u1ecdn """) & nm & U(""" \u0111ang ghi """) & CStr(opts(i)) & U(""", ch\u01b0a \u0111\u00fang.") & vbCr & _
                                U("H\u00e3y g\u00f5 m\u1ed9t s\u1ed1:") & s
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
    Say U("C\u00f3 l\u1ed7i khi t\u1ea1o b\u1ea3ng nh\u1eadp li\u1ec7u: ") & Err.Description, 16
End Sub

Public Sub CLG_OnGenerate(control As Object)
    GenerateGame
End Sub

Public Sub CLG_OnPlay(control As Object)
    On Error GoTo fail
    PlayTest
    Exit Sub
fail:
    Say U("Kh\u00f4ng ch\u1ea1y th\u1eed \u0111\u01b0\u1ee3c: ") & Err.Description, 16
End Sub

Public Sub CLG_OnDelete(control As Object)
    On Error GoTo fail
    DeleteCurrentGame
    Exit Sub
fail:
    Say U("Kh\u00f4ng x\u00f3a \u0111\u01b0\u1ee3c: ") & Err.Description, 16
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
    t = U("Phi\u00ean b\u1ea3n add-in: ") & APP_VERSION & U("   \u00b7   PowerPoint ") & v & vbCr
    t = t & U("Th\u01b0 m\u1ee5c c\u00e0i: ") & dir1 & vbCr & vbCr
    ' Tep di kem
    t = t & CheckLine(Len(Dir$(dir1 & "\CLG_Runtime.bas")) > 0, U("T\u1ec7p CLG_Runtime.bas (cho tr\u00f2 c\u00f3 macro)"), nBad)
    t = t & CheckLine(Len(Dir$(dir1 & "\GoiY.txt")) > 0, U("T\u1ec7p GoiY.txt (g\u1ee3i \u00fd)"), nBad)
    t = t & CheckLine(Len(Dir$(dir1 & "\MauNhapLieu.xlsx")) > 0, U("T\u1ec7p MauNhapLieu.xlsx (Excel m\u1eabu)"), nBad)
    ' Vi tri tin cay
    tl = ""
    tl = sh.RegRead("HKCU\Software\Microsoft\Office\" & v & "\PowerPoint\Security\Trusted Locations\TroChoiLopHoc\Path")
    t = t & CheckLine(Len(tl) > 0, U("Th\u01b0 m\u1ee5c c\u00e0i l\u00e0 v\u1ecb tr\u00ed tin c\u1eady"), nBad)
    tl = ""
    tl = sh.RegRead("HKCU\Software\Microsoft\Office\" & v & "\PowerPoint\Security\Trusted Locations\TroChoiLopHoc_BaiGiang\Path")
    If Len(tl) > 0 Then
        t = t & CheckLine(True, U("Th\u01b0 m\u1ee5c l\u01b0u b\u00e0i tin c\u1eady: ") & tl, nBad)
    Else
        t = t & CheckLine(False, U("Ch\u01b0a c\u00f3 th\u01b0 m\u1ee5c l\u01b0u b\u00e0i tin c\u1eady (c\u00e0i b\u1eb1ng 1_CaiDat.bat \u0111\u1ec3 t\u1ea1o)"), nBad)
    End If
    ' Quyen truy cap du an VBA: thu doc that
    Err.Clear
    Dim n As Long
    n = Application.VBE.VBProjects.Count
    vbom = (Err.Number = 0)
    Err.Clear
    t = t & CheckLine(vbom, IIf(vbom, U("Quy\u1ec1n ch\u00e8n macro (AccessVBOM): \u0111\u00e3 b\u1eadt, d\u00f9ng \u0111\u01b0\u1ee3c \u0111\u1ee7 47 tr\u00f2"), _
                                      U("Quy\u1ec1n ch\u00e8n macro (AccessVBOM): ch\u01b0a b\u1eadt, ch\u1ec9 d\u00f9ng \u0111\u01b0\u1ee3c 32 tr\u00f2 kh\u00f4ng macro")), nBad)
    t = t & vbCr
    If nBad = 0 Then
        t = t & U("C\u00e0i \u0111\u1eb7t \u0111\u1ea7y \u0111\u1ee7.")
    Else
        t = t & U("C\u00f3 m\u1ee5c ch\u01b0a \u0111\u1ea1t. C\u00e1ch s\u1eeda: \u0111\u00f3ng PowerPoint, ch\u1ea1y l\u1ea1i 1_CaiDat.bat trong g\u00f3i c\u00e0i \u0111\u1eb7t.")
    End If
    t = t & vbCr & vbCr & U("M\u1edf trang t\u1ea3i b\u1ea3n m\u1edbi nh\u1ea5t tr\u00ean GitHub?")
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
    Say U("C\u00e1ch d\u00f9ng:") & vbCr & _
        U("1. Ch\u1ecdn m\u1ed9t tr\u00f2 ch\u01a1i tr\u00ean th\u1ebb Tr\u00f2 ch\u01a1i l\u1edbp h\u1ecdc. Add-in ch\u00e8n m\u1ed9t slide nh\u1eadp li\u1ec7u (slide \u1ea9n, kh\u00f4ng hi\u1ec7n khi tr\u00ecnh chi\u1ebfu).") & vbCr & _
        U("2. Nh\u1eadp n\u1ed9i dung v\u00e0o b\u1ea3ng, c\u00f3 th\u1ec3 d\u00e1n t\u1eeb Excel ho\u1eb7c Word. \u1ede b\u1ea3ng t\u00f9y ch\u1ecdn, c\u00e1c m\u1ee5c c\u00f3 danh s\u00e1ch th\u00ec g\u00f5 s\u1ed1 (v\u00ed d\u1ee5 C\u00e1ch ch\u01a1i: 2 = K\u00e9o th\u1ea3).") & vbCr & _
        U("   D\u00f9ng h\u00ecnh: b\u1ea5m v\u00e0o m\u1ed9t \u00f4 c\u1ee7a b\u1ea3ng n\u1ed9i dung r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh (ch\u1ecdn \u0111\u01b0\u1ee3c nhi\u1ec1u \u1ea3nh, \u0111i\u1ec1n l\u1ea7n l\u01b0\u1ee3t xu\u1ed1ng d\u01b0\u1edbi).") & vbCr & _
        U("3. B\u1ea5m T\u1ea1o / C\u1eadp nh\u1eadt. C\u00e1c slide tr\u00f2 ch\u01a1i \u0111\u01b0\u1ee3c ch\u00e8n ngay sau slide nh\u1eadp li\u1ec7u.") & vbCr & _
        U("4. B\u1ea5m Ch\u01a1i th\u1eed \u0111\u1ec3 tr\u00ecnh chi\u1ebfu t\u1eeb slide \u0111\u1ea7u c\u1ee7a tr\u00f2.") & vbCr & vbCr & _
        U("Mu\u1ed1n s\u1eeda: quay l\u1ea1i slide nh\u1eadp li\u1ec7u, s\u1eeda b\u1ea3ng r\u1ed3i b\u1ea5m T\u1ea1o / C\u1eadp nh\u1eadt l\u1ea7n n\u1eefa.") & vbCr & _
        U("\u0110\u1ed5i tr\u00f2: chuy\u1ec3n n\u1ed9i dung sang tr\u00f2 kh\u00e1c. Th\u01b0 vi\u1ec7n: l\u01b0u v\u00e0 m\u1edf l\u1ea1i b\u1ed9 n\u1ed9i dung. Nh\u1eadp Excel: l\u1ea5y n\u1ed9i dung t\u1eeb file Excel ho\u1eb7c CSV.") & vbCr & _
        U("Tr\u00f2 c\u1ea7n macro (V\u00f2ng quay, B\u1ed1c th\u0103m, B\u1ea3ng \u0111i\u1ec3m, \u0110ua v\u1ec1 \u0111\u00edch, K\u00e9o co, C\u1edd \u00f4n t\u1eadp, Ph\u00f2ng tho\u00e1t hi\u1ec3m, T\u00ecm t\u1eeb, C\u00f4ng c\u1ee5 l\u1edbp h\u1ecdc, Cho th\u00fa \u0103n, Gh\u00e9p tranh, N\u00e9m b\u00f3ng v\u00e0o r\u1ed5, C\u00e2n th\u0103ng b\u1eb1ng, \u0110i ch\u1ee3, Tr\u1ee5c th\u1eddi gian), c\u00e1ch ch\u01a1i K\u00e9o th\u1ea3 v\u00e0 L\u1eadt c\u1eb7p t\u00ecm h\u00ecnh t\u1ef1 \u0111\u1ed9ng ch\u1ea5m c\u1ea7n l\u01b0u b\u00e0i d\u1ea1ng .pptm.") & vbCr & _
        U("Giao di\u1ec7n M\u1ea7m non, Ti\u1ec3u h\u1ecdc, Trung h\u1ecdc \u0111\u01b0\u1ee3c ch\u1ecdn s\u1eb5n theo c\u1ea5p h\u1ecdc c\u1ee7a tr\u00f2; \u0111\u1ed5i \u0111\u01b0\u1ee3c b\u1eb1ng c\u00e1ch g\u00f5 s\u1ed1 \u1edf \u00f4 Giao di\u1ec7n.") & vbCr & _
        U("T\u00f9y ch\u1ec9nh: ch\u1ecdn giao di\u1ec7n, ph\u00f4ng v\u00e0 c\u1ee1 ch\u1eef, lu\u1eadt ch\u01a1i, nh\u00e3n n\u00fat (Ti\u1ebfng Vi\u1ec7t ho\u1eb7c English) c\u00f3 xem tr\u01b0\u1edbc; l\u01b0u l\u00e0m m\u1eb7c \u0111\u1ecbnh cho c\u00e1c tr\u00f2 sau.") & vbCr & _
        U("In phi\u1ebfu h\u1ecdc t\u1eadp: t\u1ea1o t\u1ec7p A4 g\u1ed3m phi\u1ebfu cho h\u1ecdc sinh v\u00e0 trang \u0111\u00e1p \u00e1n t\u1eeb n\u1ed9i dung tr\u00f2 \u0111ang ch\u1ecdn.") & vbCr & _
        U("S\u1eeda tay tr\u00ean slide tr\u00f2 ch\u01a1i: h\u00ecnh b\u1ea1n t\u1ef1 th\u00eam \u0111\u01b0\u1ee3c gi\u1eef khi t\u1ea1o l\u1ea1i; mu\u1ed1n gi\u1eef nguy\u00ean c\u1ea3 slide th\u00ec b\u1ea5m Kh\u00f3a / m\u1edf kh\u00f3a slide.") & vbCr & vbCr & _
        U("Tr\u00f2 ch\u01a1i l\u1edbp h\u1ecdc, phi\u00ean b\u1ea3n ") & APP_VERSION & U(". Mi\u1ec5n ph\u00ed cho gi\u00e1o vi\u00ean.") & vbCr & _
        U("T\u00e1c gi\u1ea3: Ph\u1ea1m V\u0103n T\u00fa") & vbCr & _
        U("Xem video h\u01b0\u1edbng d\u1eabn t\u1ea1i k\u00eanh YouTube @phamvantu") & vbCr & _
        U("T\u1ea3i mi\u1ec5n ph\u00ed t\u1ea1i https://github.com/vantupham/trochoipowerpoint")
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
        Say U("H\u00e3y m\u1edf m\u1ed9t b\u00e0i tr\u00ecnh chi\u1ebfu tr\u01b0\u1edbc."), 48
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
    txt = U("G\u1ee2I \u00dd T\u00d9Y CH\u1ec8NH") & vbCr & Replace(Replace(tip, "[", "("), "]", ")")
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
    th = GetTheme(U("T\u1ed1i gi\u1ea3n"))
    gFlatFill = th.Flat
    If idx > ActivePresentation.Slides.Count + 1 Then idx = ActivePresentation.Slides.Count + 1

    Set s = NewBlankSlide(idx)
    SetBg s, RGB(255, 255, 255)
    s.Tags.Add TAG_KIND, "INPUT"
    s.Tags.Add TAG_GAME, g
    If Len(keepId) > 0 Then s.Tags.Add TAG_ID, keepId Else s.Tags.Add TAG_ID, NewGameId()
    s.SlideShowTransition.Hidden = msoTrue

    AddLabel s, SW * 0.02, SH * 0.01, SW * 0.96, SH * 0.08, U("B\u1ea2NG NH\u1eacP LI\u1ec6U \u00b7 ") & UCase$(GameTitle(g)) & U("  (slide \u1ea9n, kh\u00f4ng tr\u00ecnh chi\u1ebfu)"), FS(20), th.Primary, th, True, ppAlignLeft
    Set hint = AddLabel(s, SW * 0.02, SH * 0.1, SW * 0.5, SH * 0.24, GameHelp(g) & IIf(Len(ImgCols(g)) > 0, vbCr & U("D\u00f9ng h\u00ecnh \u1ea3nh: b\u1ea5m v\u00e0o m\u1ed9t \u00f4 r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh tr\u00ean th\u1ebb Tr\u00f2 ch\u01a1i l\u1edbp h\u1ecdc."), ""), FS(11), th.Text, th, False, ppAlignLeft)
    hint.Name = "CLG_InputHelp"

    ' Bang tuy chon
    opts = GameOpts(g)
    Set optShp = s.Shapes.AddTable(UBound(opts) + 2, 2, SW * 0.55, SH * 0.1, SW * 0.43, SH * 0.05 * (UBound(opts) + 2))
    optShp.Tags.Add TAG_ROLE, "OPTS"
    optShp.Name = "CLG_Options"
    SetCellText optShp.Table, 1, 1, U("T\u00f9y ch\u1ecdn"), True
    SetCellText optShp.Table, 1, 2, U("Gi\u00e1 tr\u1ecb"), True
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
        Set hint = AddBox(s, SW * 0.55, SH * 0.5, SW * 0.43, SH * 0.07, RGB(255, 243, 205), IIf(g = "GANNHAN", U("D\u00e1n h\u00ecnh c\u1ea7n g\u1eafn nh\u00e3n v\u00e0o slide n\u00e0y (Ctrl+V), \u0111\u1eb7t \u1edf \u0111\u00e2u c\u0169ng \u0111\u01b0\u1ee3c"), U("D\u00e1n \u1ea3nh b\u00ed \u1ea9n v\u00e0o slide n\u00e0y (Ctrl+V), \u0111\u1eb7t \u1edf \u0111\u00e2u c\u0169ng \u0111\u01b0\u1ee3c")), FS(11), RGB(102, 77, 3), th, False)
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
        Say U("H\u00e3y ch\u1ecdn slide nh\u1eadp li\u1ec7u (ho\u1eb7c m\u1ed9t slide c\u1ee7a tr\u00f2 ch\u01a1i) r\u1ed3i b\u1ea5m T\u1ea1o / C\u1eadp nh\u1eadt."), 48
        Exit Sub
    End If
    ReadSlideSize
    g = inS.Tags(TAG_GAME)
    id = inS.Tags(TAG_ID)
    Set dataShp = FindTable(inS, "DATA")
    Set optShp = FindTable(inS, "OPTS")
    If dataShp Is Nothing Or optShp Is Nothing Then
        Say U("Kh\u00f4ng t\u00ecm th\u1ea5y b\u1ea3ng nh\u1eadp li\u1ec7u tr\u00ean slide n\u00e0y. H\u00e3y t\u1ea1o l\u1ea1i t\u1eeb th\u1ebb Tr\u00f2 ch\u01a1i l\u1edbp h\u1ecdc."), 16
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
        Say U("Tr\u00f2 ") & GameTitle(g) & U(" c\u1ea7n t\u1eeb ") & minN & U(" \u0111\u1ebfn ") & maxN & U(" d\u00f2ng n\u1ed9i dung. Hi\u1ec7n c\u00f3 ") & rows.Count & U(" d\u00f2ng."), 48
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
        Case Else: err1 = U("Kh\u00f4ng nh\u1eadn ra lo\u1ea1i tr\u00f2 ch\u01a1i: ") & g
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
    If Len(gImgErr) > 0 Then Say U("L\u01b0u \u00fd v\u1ec1 h\u00ecnh \u1ea3nh: ") & gImgErr, 48

    ' Thay ban cu bang ban moi (giu hinh tu them va slide da khoa, ban 2.0)
    Dim keepMsg As String
    keepMsg = KeepEdits(id, gCurId)
    If Len(keepMsg) > 0 Then keepMsg = vbCr & vbCr & keepMsg
    DeleteSlidesById id
    RetagSlides gCurId, id
    ActiveWindow.View.GotoSlide inS.SlideIndex + 1

    If UsesMacro(g, opts) Then
        If LCase$(Right$(ActivePresentation.Name, 5)) <> ".pptm" Then
            Say U("\u0110\u00e3 t\u1ea1o xong. Tr\u00f2 n\u00e0y d\u00f9ng macro: h\u00e3y l\u01b0u b\u00e0i gi\u1ea3ng d\u1ea1ng .pptm (File > Save As > PowerPoint Macro-Enabled Presentation), n\u1ebfu kh\u00f4ng c\u00e1c n\u00fat b\u1ea5m c\u1ee7a tr\u00f2 s\u1ebd kh\u00f4ng ho\u1ea1t \u0111\u1ed9ng.") & keepMsg, 48
            Exit Sub
        End If
    End If
    Say U("\u0110\u00e3 t\u1ea1o xong tr\u00f2 ") & title & U(". B\u1ea5m Ch\u01a1i th\u1eed \u0111\u1ec3 xem.") & keepMsg, 64
    Exit Sub
fail:
    Dim msg As String
    msg = Err.Description
    On Error Resume Next
    ImgCleanup
    CfgEnd
    DeleteSlidesById gCurId
    Say U("C\u00f3 l\u1ed7i khi t\u1ea1o tr\u00f2 ch\u01a1i: ") & msg, 16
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
        Say U("Slide \u0111ang ch\u1ecdn ch\u01b0a c\u00f3 tr\u00f2 ch\u01a1i. H\u00e3y b\u1ea5m T\u1ea1o / C\u1eadp nh\u1eadt tr\u01b0\u1edbc."), 48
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
        Say U("Slide \u0111ang ch\u1ecdn kh\u00f4ng thu\u1ed9c tr\u00f2 ch\u01a1i n\u00e0o."), 48
        Exit Sub
    End If
    If Not AskYesNo(U("X\u00f3a to\u00e0n b\u1ed9 tr\u00f2 ch\u01a1i n\u00e0y, g\u1ed3m c\u1ea3 slide nh\u1eadp li\u1ec7u?")) Then Exit Sub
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
        Say U("Kh\u00f4ng t\u00ecm th\u1ea5y file CLG_Runtime.bas trong th\u01b0 m\u1ee5c c\u00e0i add-in. H\u00e3y ch\u1ea1y l\u1ea1i b\u1ed9 c\u00e0i."), 16
        Exit Function
    End If
    pres.VBProject.VBComponents.Import path
    If Err.Number <> 0 Then
        Say U("Kh\u00f4ng ch\u00e8n \u0111\u01b0\u1ee3c m\u00e3 macro v\u00e0o b\u00e0i gi\u1ea3ng. H\u00e3y ch\u1ea1y l\u1ea1i b\u1ed9 c\u00e0i v\u00e0 \u0111\u1ed3ng \u00fd cho ph\u00e9p add-in truy c\u1eadp d\u1ef1 \u00e1n VBA, ho\u1eb7c b\u1eadt: File > Options > Trust Center > Trust Center Settings > Macro Settings > Trust access to the VBA project object model."), 16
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
