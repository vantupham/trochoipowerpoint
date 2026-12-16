Attribute VB_Name = "modImage"
' ===========================================================================
'  Tro choi lop hoc - Muc la hinh anh
'   O trong bang nhap lieu ghi "[Hinh 3]" (co the kem chu: "[Hinh 3] con meo").
'   Anh goc luu ngay tren slide nhap lieu (ngoai vung slide), ten CLG_IMG_3,
'   the CLG_IMG = 3. Khi tao tro, moi hop chua "[Hinh n]" duoc to bang anh
'   (giu dung ti le, co vien mau cua hop); chu di kem nam o day hop.
' ===========================================================================
Option Explicit

Public Const TAG_IMG As String = "CLG_IMG"
Public gImgSlide As Slide          ' slide nhap lieu dang tao tro (tim anh o day truoc)
Public gImgErr As String           ' loi gap khi to anh (bao sau khi tao xong)
Private mTemp As Collection        ' file tam can xoa
Private mSeq As Long
Private mCache As Collection       ' anh da ghep (cung kich thuoc, mau nen) dung lai trong mot lan Tao
Private mSil As Boolean            ' ma vua tim la "[Bong n]" (bong den cua hinh n)

' ---------------------------------------------------------------------------
'  Ma "[Hinh n]"
' ---------------------------------------------------------------------------
Public Function ImgToken(ByVal id As Long) As String
    ImgToken = "[" & U("H\u00ecnh") & " " & id & "]"
End Function

Public Function SilToken(ByVal id As Long) As String
    SilToken = "[" & U("B\u00f3ng") & " " & id & "]"
End Function

Public Function AudToken(ByVal id As Long) As String
    AudToken = "[" & U("\u00c2m thanh") & " " & id & "]"
End Function

Public Function IsAudioShape(ByVal shp As Shape) As Boolean
    On Error Resume Next
    IsAudioShape = (shp.Type = msoMedia)
End Function

Public Function IsAudioPath(ByVal p As String) As Boolean
    Dim ext As String
    ext = LCase$(Mid$(p, InStrRev(p, ".") + 1))
    IsAudioPath = (ext = "mp3" Or ext = "wav" Or ext = "m4a" Or ext = "wma" Or ext = "mid")
End Function

' Chen am thanh cua ma "[Am thanh n]" vao slide (ngoai mep trai); tra ve hinh media
Public Function AudCopyTo(ByVal id As Long, ByVal s As Slide) As Shape
    Dim src As Shape, rng As ShapeRange, tries As Long
    Set src = ImgFind(id)
    If src Is Nothing Then Exit Function
    If Not IsAudioShape(src) Then Exit Function
    On Error Resume Next
    For tries = 1 To 3
        src.Copy
        DoEvents
        Set rng = s.Shapes.Paste
        If Not rng Is Nothing Then Exit For
    Next tries
    On Error GoTo 0
    If rng Is Nothing Then Exit Function
    rng(1).Left = -rng(1).Width - 10
    rng(1).Top = 10
    Set AudCopyTo = rng(1)
End Function

' Ma hinh trong o: id, chu kem theo, co phai bong den khong
Public Function ImgParseEx(ByVal text As String, ByRef id As Long, ByRef caption As String, ByRef sil As Boolean) As Boolean
    ImgParseEx = ImgParse(text, id, caption)
    sil = mSil And ImgParseEx
End Function

' Tim ma hinh trong chuoi: tra ve vi tri p, do dai L va so hieu id
Private Function FindToken(ByVal text As String, ByRef id As Long, ByRef p As Long, ByRef L As Long) As Boolean
    Dim q As Long, inner As String, k As Long, word As String, digits As String
    p = InStr(1, text, "[")
    Do While p > 0
        q = InStr(p + 1, text, "]")
        If q = 0 Then Exit Function
        inner = Trim$(Mid$(text, p + 1, q - p - 1))
        k = Len(inner)
        Do While k > 0
            If Mid$(inner, k, 1) Like "#" Then k = k - 1 Else Exit Do
        Loop
        digits = Mid$(inner, k + 1)
        word = Plain(Trim$(Left$(inner, k)))
        If Len(digits) > 0 And Len(digits) <= 6 Then
            mSil = (word = "bong")
            If word = "hinh" Or word = "anh" Or word = "img" Or word = "image" Or word = "h" Or word = "bong" _
               Or word = "am thanh" Or word = "am" Or word = "audio" Then
                id = CLng(digits)
                L = q - p + 1
                FindToken = True
                Exit Function
            End If
        End If
        p = InStr(q + 1, text, "[")
    Loop
End Function

' Bo dau tieng Viet + chu thuong (de so khop Hinh / hinh / HINH co dau)
Public Function Plain(ByVal s As String) As String
    Dim i As Long, out As String, ch As String
    s = LCase$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If AscW(ch) > 127 Or AscW(ch) < 0 Then ch = LCase$(BaseLetter(ch))
        out = out & ch
    Next i
    Plain = out
End Function

Public Function ImgParse(ByVal text As String, ByRef id As Long, ByRef caption As String) As Boolean
    Dim p As Long, L As Long
    If InStr(1, text, "[") = 0 Then Exit Function
    If Not FindToken(text, id, p, L) Then Exit Function
    caption = Trim$(Left$(text, p - 1)) & " " & Trim$(Mid$(text, p + L))
    caption = Trim$(caption)
    Do While Left$(caption, 1) = vbCr
        caption = Trim$(Mid$(caption, 2))
    Loop
    ImgParse = True
End Function

' Chu con lai sau khi bo ma hinh (dung de tinh co chu)
Public Function ImgCaption(ByVal text As String) As String
    Dim id As Long, cap As String
    If ImgParse(text, id, cap) Then ImgCaption = cap Else ImgCaption = text
End Function

' Cac cot (dem tu 0) cho phep dung hinh, tung tro
Public Function ImgCols(ByVal g As String) As String
    Select Case g
        Case "DUNGSAI": ImgCols = "0"
        Case "LOAITRU": ImgCols = "0,1,2,3,4"
        Case "HOPQUA": ImgCols = "0,1,2"
        Case "MANHGHEP": ImgCols = "0,1"
        Case "LATTHE", "LATCAP": ImgCols = "0,1"
        Case "CHOTHUAN", "NEMBONG": ImgCols = "0,1,2,3,4"
        Case "GHEPTRANH", "DICHO": ImgCols = "0"
        Case "BANGO": ImgCols = "2,3"
        Case "NHANH": ImgCols = "0,1"
        Case "HAIQUA": ImgCols = "0,1"
        Case "THEGHINHO": ImgCols = "0,1"
        Case "NOICAP": ImgCols = "0,1"
        Case "PHANLOAI": ImgCols = "0"
        Case "SAPXEP": ImgCols = "0"
        Case "DOHINH", "LEOTHANG": ImgCols = "0,1,2,3,4"
        Case "HAITHAT": ImgCols = "0,1,2"
        Case "MECUNG": ImgCols = "0,1,2,3"
        Case "KHOBAU": ImgCols = "1,2"
        Case "HINHGIONG", "BIENMAT": ImgCols = "0,1,2,3,4"
        Case "GHEPBONG": ImgCols = "0,1"
        Case "DEMSO": ImgCols = "0"
        Case "NHANBIET": ImgCols = "0,1,2,3,4"
        Case "NGHETIENG": ImgCols = "0,1,2,3"
        Case "DIEMKHAC": ImgCols = "0,1"
        Case "TRONGCAY": ImgCols = "0,1"
        Case Else: ImgCols = ""
    End Select
End Function

' Cot nhan am thanh (Nghe tieng doan vat: cot dau)
Public Function AudCol(ByVal g As String, ByVal c As Long) As Boolean
    AudCol = (g = "NGHETIENG" And c = 0)
End Function

Public Function ImgColOK(ByVal g As String, ByVal c As Long) As Boolean
    ImgColOK = (InStr(1, "," & ImgCols(g) & ",", "," & c & ",") > 0)
End Function

Private Function ImgGames() As String
    Dim gl As Variant, i As Long, s As String
    gl = GameList()
    For i = 0 To UBound(gl)
        If Len(ImgCols(CStr(gl(i)))) > 0 Then
            If Len(s) > 0 Then s = s & ", "
            s = s & GameTitle(CStr(gl(i)))
        End If
    Next i
    ImgGames = s
End Function

Private Function ColNames(ByVal g As String) As String
    Dim cols As Variant, parts As Variant, i As Long, s As String
    If Len(ImgCols(g)) = 0 Then Exit Function
    cols = GameCols(g)
    parts = Split(ImgCols(g), ",")
    For i = 0 To UBound(parts)
        If i > 0 Then s = s & ", "
        s = s & """" & cols(CLng(parts(i))) & """"
    Next i
    ColNames = s
End Function

' ---------------------------------------------------------------------------
'  Kho anh tren slide nhap lieu
' ---------------------------------------------------------------------------
Public Function ImgFind(ByVal id As Long) As Shape
    Dim s As Slide, shp As Shape
    If Not gImgSlide Is Nothing Then
        Set shp = FindOn(gImgSlide, id)
        If Not shp Is Nothing Then Set ImgFind = shp: Exit Function
    End If
    For Each s In ActivePresentation.Slides
        Set shp = FindOn(s, id)
        If Not shp Is Nothing Then Set ImgFind = shp: Exit Function
    Next s
End Function

Private Function FindOn(ByVal s As Slide, ByVal id As Long) As Shape
    Dim shp As Shape
    For Each shp In s.Shapes
        If shp.Tags(TAG_IMG) = CStr(id) Then Set FindOn = shp: Exit Function
    Next shp
End Function

Private Function NewImgId() As Long
    Dim s As Slide, shp As Shape, m As Long
    For Each s In ActivePresentation.Slides
        For Each shp In s.Shapes
            If Len(shp.Tags(TAG_IMG)) > 0 Then
                If Val(shp.Tags(TAG_IMG)) > m Then m = Val(shp.Tags(TAG_IMG))
            End If
        Next shp
    Next s
    NewImgId = m + 1
End Function

Private Function CountImgs(ByVal s As Slide) As Long
    Dim shp As Shape
    For Each shp In s.Shapes
        If Len(shp.Tags(TAG_IMG)) > 0 Then CountImgs = CountImgs + 1
    Next shp
End Function

' Dat anh (o ngoai mep phai slide) va danh dau; tra ve so hieu
Private Sub PlaceImg(ByVal s As Slide, ByVal pic As Shape, ByVal id As Long)
    Dim n As Long
    n = CountImgs(s)
    pic.LockAspectRatio = msoTrue
    If pic.Width > 110 Then pic.Width = 110
    If pic.Height > 80 Then pic.Height = 80
    pic.Left = SW + 12 + (n \ 6) * 120
    pic.Top = 12 + (n Mod 6) * 90
    pic.Name = "CLG_IMG_" & id
    pic.Tags.Add TAG_IMG, CStr(id)
    pic.AlternativeText = ImgToken(id)
End Sub

Public Function ImgStore(ByVal s As Slide, ByVal path As String) As Long
    Dim pic As Shape, id As Long
    id = NewImgId()
    If IsAudioPath(path) Then
        Set pic = s.Shapes.AddMediaObject2(path, msoFalse, msoTrue, SW + 12, 12)
    Else
        Set pic = s.Shapes.AddPicture(path, msoFalse, msoTrue, SW + 12, 12)
    End If
    PlaceImg s, pic, id
    If IsAudioShape(pic) Then pic.AlternativeText = AudToken(id)
    ImgStore = id
End Function

' ---------------------------------------------------------------------------
'  Ghep anh vao khung dung ti le roi xuat PNG
'   w, h: kich thuoc khung (diem); bg: mau nen; capFrac: phan day danh cho chu;
'   maxWFrac: be rong toi da cua anh so voi khung; atRight: anh nep phai
' ---------------------------------------------------------------------------
Private Function TempPng() As String
    Dim d As String
    d = Environ$("TEMP")
    If Len(d) = 0 Then d = CurDir$
    mSeq = mSeq + 1
    TempPng = d & "\clg_img_" & Format$(Now, "hhnnss") & "_" & mSeq & ".png"
    If mTemp Is Nothing Then Set mTemp = New Collection
    mTemp.Add TempPng
End Function

Public Sub ImgCleanup()
    Dim p As Variant
    On Error Resume Next
    Set mCache = Nothing
    If mTemp Is Nothing Then Exit Sub
    For Each p In mTemp
        Kill CStr(p)
    Next p
    Set mTemp = Nothing
End Sub

Private Sub ExportShape(ByVal shp As Object, ByVal path As String)
    ' Shape.Export (an trong trinh duyet doi tuong) co tu PowerPoint 2007
    shp.Export path, 2
End Sub

Private Function Compose(ByVal src As Shape, ByVal w As Single, ByVal h As Single, ByVal bg As Long, _
                         ByVal capFrac As Single, ByVal maxWFrac As Single, ByVal atRight As Boolean, _
                         Optional ByVal sil As Boolean = False) As String
    Dim sl As Slide, r As Shape, p As Shape, grp As Shape, m As Single, aw As Single, ah As Single
    Dim k As Single, path As String, nm1 As String, nm2 As String
    ' Lam o kich thuoc gap 2 de anh xuat ra du net khi chieu len man lon
    k = 2
    Set sl = src.Parent
    Set r = sl.Shapes.AddShape(msoShapeRectangle, -4000, -4000, w * k, h * k)
    r.Fill.Solid
    r.Fill.ForeColor.RGB = bg
    r.Line.Visible = msoFalse
    r.Shadow.Visible = msoFalse
    Set p = src.Duplicate.Item(1)
    p.LockAspectRatio = msoTrue
    p.Shadow.Visible = msoFalse
    ' Bong den: anh PNG nen trong suot -> do sang 0 thanh hinh bong mau den
    If sil Then p.PictureFormat.Brightness = 0
    m = IIf(w < h, w, h) * k * 0.07
    aw = w * k * maxWFrac - 2 * m
    ah = h * k * (1 - capFrac) - 2 * m
    If aw < 4 Or ah < 4 Then GoTo cleanup
    If p.Width / p.Height > aw / ah Then p.Width = aw Else p.Height = ah
    If atRight Then
        p.Left = r.Left + w * k - m - p.Width
    Else
        p.Left = r.Left + (w * k - p.Width) / 2
    End If
    p.Top = r.Top + m + (ah - p.Height) / 2
    mSeq = mSeq + 1
    nm1 = "CLG_TMPR_" & mSeq: nm2 = "CLG_TMPP_" & mSeq
    r.Name = nm1: p.Name = nm2
    Set grp = sl.Shapes.Range(Array(nm1, nm2)).Group
    path = TempPng()
    ExportShape grp, path
    grp.Delete
    Compose = path
    Exit Function
cleanup:
    r.Delete
    p.Delete
End Function

' Goi tu StyleText: neu chu co ma hinh thi to anh len hop, tra ve chu con lai
Public Function ImgApply(ByVal shp As Shape, ByRef text As String) As Boolean
    Dim id As Long, cap As String, src As Shape, path As String, bg As Long, sil As Boolean, key As String
    If Not ImgParseEx(text, id, cap, sil) Then Exit Function
    On Error GoTo fail
    Set src = ImgFind(id)
    If src Is Nothing Then
        gImgErr = U("Kh\u00f4ng t\u00ecm th\u1ea5y ") & ImgToken(id) & U(" tr\u00ean slide nh\u1eadp li\u1ec7u.")
        Exit Function
    End If
    If IsAudioShape(src) Then Exit Function
    bg = shp.Fill.ForeColor.RGB
    ' Dung lai anh da ghep cung kich thuoc (vd. Dem so: nhieu do vat giong nhau)
    key = id & "|" & CLng(shp.Width * 10) & "|" & CLng(shp.Height * 10) & "|" & bg & "|" & Len(cap) & "|" & sil
    If mCache Is Nothing Then Set mCache = New Collection
    On Error Resume Next
    path = mCache(key)
    On Error GoTo fail
    If Len(path) = 0 Then
        path = Compose(src, shp.Width, shp.Height, bg, IIf(Len(cap) > 0, 0.3, 0), 1, False, sil)
        If Len(path) = 0 Then Exit Function
        mCache.Add path, key
    End If
    shp.Fill.UserPicture path
    shp.Tags.Add "CLG_HASIMG", "1"
    text = cap
    ImgApply = True
    Exit Function
fail:
    gImgErr = U("Kh\u00f4ng ch\u00e8n \u0111\u01b0\u1ee3c ") & ImgToken(id) & ": " & Err.Description
End Function

' ---------------------------------------------------------------------------
'  Bang nhap lieu: xem truoc anh trong o, kiem tra, doi duong dan thanh anh
' ---------------------------------------------------------------------------
Private Sub PreviewCell(ByVal tbl As Table, ByVal r As Long, ByVal c As Long)
    Dim id As Long, cap As String, src As Shape, path As String
    On Error Resume Next
    If Not ImgParse(tbl.Cell(r, c).Shape.TextFrame.TextRange.Text, id, cap) Then Exit Sub
    Set src = ImgFind(id)
    If src Is Nothing Then Exit Sub
    If IsAudioShape(src) Then Exit Sub
    If tbl.Rows(r).Height < 46 Then tbl.Rows(r).Height = 46
    path = Compose(src, tbl.Columns(c).Width, tbl.Rows(r).Height, RGB(255, 255, 255), 0, 0.5, True)
    If Len(path) > 0 Then tbl.Cell(r, c).Shape.Fill.UserPicture path
End Sub

Public Sub ImgRefreshPreviews(ByVal s As Slide)
    Dim dataShp As Shape, r As Long, c As Long
    Set dataShp = FindTable(s, "DATA")
    If dataShp Is Nothing Then Exit Sub
    Set gImgSlide = s
    For r = 2 To dataShp.Table.Rows.Count
        For c = 1 To dataShp.Table.Columns.Count
            If InStr(1, dataShp.Table.Cell(r, c).Shape.TextFrame.TextRange.Text, "[") > 0 Then PreviewCell dataShp.Table, r, c
        Next c
    Next r
    ImgCleanup
End Sub

' Truoc khi tao: o chua duong dan file anh (vd. tu Excel) -> luu anh, doi thanh ma hinh
Public Sub ImgConvertPaths(ByVal s As Slide, ByVal g As String)
    Dim dataShp As Shape, tbl As Table, r As Long, c As Long, t As String, p As String, ext As String, id As Long
    Set dataShp = FindTable(s, "DATA")
    If dataShp Is Nothing Then Exit Sub
    Set tbl = dataShp.Table
    For r = 2 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            If ImgColOK(g, c - 1) Then
                t = Trim$(Replace(tbl.Cell(r, c).Shape.TextFrame.TextRange.Text, """", ""))
                If Len(t) > 4 And InStr(t, ".") > 0 Then
                    ext = LCase$(Mid$(t, InStrRev(t, ".") + 1))
                    If ext = "png" Or ext = "jpg" Or ext = "jpeg" Or ext = "gif" Or ext = "bmp" Or IsAudioPath(t) Then
                        p = ResolvePath(t)
                        If Len(p) > 0 Then
                            id = ImgStore(s, p)
                            tbl.Cell(r, c).Shape.TextFrame.TextRange.Text = IIf(IsAudioPath(p), AudToken(id), ImgToken(id))
                            PreviewCell tbl, r, c
                        End If
                    End If
                End If
            End If
        Next c
    Next r
    ImgCleanup
End Sub

Private Function ResolvePath(ByVal t As String) As String
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FileExists(t) Then ResolvePath = t: Exit Function
    If Len(ActivePresentation.Path) > 0 Then
        If fso.FileExists(ActivePresentation.Path & "\" & t) Then ResolvePath = ActivePresentation.Path & "\" & t
    End If
End Function

' Kiem tra ma hinh trong du lieu: dung cot cho phep, anh con ton tai
Public Function ImgCheck(ByVal g As String, ByVal rows As Collection) As String
    Dim r As Variant, i As Long, c As Long, id As Long, cap As String, cols As Variant
    cols = GameCols(g)
    For Each r In rows
        i = i + 1
        For c = 0 To UBound(r)
            If ImgParse(CStr(r(c)), id, cap) Then
                If Not ImgColOK(g, c) Then
                    If Len(ImgCols(g)) = 0 Then
                        ImgCheck = U("D\u00f2ng ") & i & U(": tr\u00f2 ") & GameTitle(g) & U(" ch\u01b0a d\u00f9ng \u0111\u01b0\u1ee3c h\u00ecnh \u1ea3nh (") & ImgToken(id) & U("). H\u00e3y thay b\u1eb1ng ch\u1eef.")
                    Else
                        ImgCheck = U("D\u00f2ng ") & i & U(", c\u1ed9t """) & cols(c) & U(""": c\u1ed9t n\u00e0y kh\u00f4ng d\u00f9ng h\u00ecnh. Tr\u00f2 ") & GameTitle(g) & U(" d\u00f9ng h\u00ecnh \u1edf c\u1ed9t ") & ColNames(g) & "."
                    End If
                    Exit Function
                End If
                If ImgFind(id) Is Nothing Then
                    ImgCheck = U("D\u00f2ng ") & i & U(": kh\u00f4ng t\u00ecm th\u1ea5y ") & ImgToken(id) & U(" (\u1ea3nh c\u00f3 th\u1ec3 \u0111\u00e3 b\u1ecb x\u00f3a kh\u1ecfi slide nh\u1eadp li\u1ec7u). H\u00e3y ch\u1ecdn \u00f4 \u0111\u00f3 r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh l\u1ea1i.")
                    Exit Function
                End If
            End If
        Next c
    Next r
End Function

' ---------------------------------------------------------------------------
'  Nut "Chen hinh": chon o trong bang noi dung, chon mot hoac nhieu anh
' ---------------------------------------------------------------------------
Public Sub CLG_OnInsertImage(control As Object)
    On Error GoTo fail
    InsertImages
    Exit Sub
fail:
    Say U("Kh\u00f4ng ch\u00e8n \u0111\u01b0\u1ee3c h\u00ecnh: ") & Err.Description, 16
End Sub

Private Sub InsertImages()
    Dim inS As Slide, g As String, dataShp As Shape, tbl As Table, sel As Object, shp As Shape
    Dim r0 As Long, c0 As Long, r As Long, c As Long, fd As Object, i As Long, id As Long, cap As String, oldId As Long

    Set inS = NeedInputSlide(U("Ch\u00e8n h\u00ecnh"))
    If inS Is Nothing Then Exit Sub
    ReadSlideSize
    g = inS.Tags(TAG_GAME)
    If Len(ImgCols(g)) = 0 Then
        Say U("Tr\u00f2 ") & GameTitle(g) & U(" d\u00f9ng ch\u1eef (gh\u00e9p ch\u1eef c\u00e1i, \u00f4 ch\u1eef, t\u00ean...) n\u00ean ch\u01b0a d\u00f9ng \u0111\u01b0\u1ee3c h\u00ecnh \u1ea3nh.") & vbCr & U("C\u00e1c tr\u00f2 d\u00f9ng \u0111\u01b0\u1ee3c h\u00ecnh: ") & ImgGames() & ".", 48
        Exit Sub
    End If
    Set dataShp = FindTable(inS, "DATA")
    Set tbl = dataShp.Table

    ' O dang chon trong bang noi dung
    On Error Resume Next
    Set sel = ActiveWindow.Selection
    Set shp = sel.ShapeRange(1)
    On Error GoTo 0
    If Not shp Is Nothing Then
        If shp.Name = dataShp.Name And shp.HasTable Then
            For r = 2 To tbl.Rows.Count
                For c = 1 To tbl.Columns.Count
                    If tbl.Cell(r, c).Selected Then r0 = r: c0 = c: Exit For
                Next c
                If r0 > 0 Then Exit For
            Next r
        End If
    End If
    If r0 = 0 Then
        Say U("H\u00e3y b\u1ea5m v\u00e0o m\u1ed9t \u00f4 trong b\u1ea3ng n\u1ed9i dung (b\u1ea3ng ph\u00eda d\u01b0\u1edbi) \u1edf c\u1ed9t ") & ColNames(g) & U(", r\u1ed3i b\u1ea5m Ch\u00e8n h\u00ecnh." & vbCr & vbCr & "Ch\u1ecdn nhi\u1ec1u \u1ea3nh c\u00f9ng l\u00fac: \u1ea3nh \u0111\u01b0\u1ee3c \u0111i\u1ec1n l\u1ea7n l\u01b0\u1ee3t xu\u1ed1ng c\u00e1c d\u00f2ng b\u00ean d\u01b0\u1edbi."), 64
        Exit Sub
    End If
    If Not ImgColOK(g, c0 - 1) Then
        Say U("C\u1ed9t n\u00e0y kh\u00f4ng d\u00f9ng h\u00ecnh. Tr\u00f2 ") & GameTitle(g) & U(" d\u00f9ng h\u00ecnh \u1edf c\u1ed9t ") & ColNames(g) & ".", 48
        Exit Sub
    End If

    Set fd = Application.FileDialog(3)    ' msoFileDialogFilePicker
    With fd
        .Title = U("Ch\u1ecdn h\u00ecnh \u1ea3nh (c\u00f3 th\u1ec3 ch\u1ecdn nhi\u1ec1u \u1ea3nh)")
        .AllowMultiSelect = True
        .Filters.Clear
        If AudCol(g, c0 - 1) Then
            .Title = U("Ch\u1ecdn file \u00e2m thanh (c\u00f3 th\u1ec3 ch\u1ecdn nhi\u1ec1u file)")
            .Filters.Add U("\u00c2m thanh"), "*.mp3;*.wav;*.m4a;*.wma"
        Else
            .Filters.Add U("H\u00ecnh \u1ea3nh"), "*.png;*.jpg;*.jpeg;*.gif;*.bmp"
        End If
        If .Show <> -1 Then Exit Sub
    End With

    For i = 1 To fd.SelectedItems.Count
        r = r0 + i - 1
        If r > tbl.Rows.Count Then tbl.Rows.Add
        ' Thay anh cu cua o (neu co) bang anh moi, giu phan chu di kem
        cap = ""
        If ImgParse(tbl.Cell(r, c0).Shape.TextFrame.TextRange.Text, oldId, cap) Then
            If Not FindOn(inS, oldId) Is Nothing Then FindOn(inS, oldId).Delete
        End If
        id = ImgStore(inS, fd.SelectedItems(i))
        tbl.Cell(r, c0).Shape.TextFrame.TextRange.Text = Trim$(IIf(IsAudioPath(CStr(fd.SelectedItems(i))), AudToken(id), ImgToken(id)) & " " & cap)
        PreviewCell tbl, r, c0
    Next i
    ImgCleanup
    Say U("\u0110\u00e3 ch\u00e8n ") & fd.SelectedItems.Count & U(" h\u00ecnh v\u00e0o b\u1ea3ng.") & vbCr & vbCr & _
        U("Mu\u1ed1n c\u00f3 ch\u1eef k\u00e8m h\u00ecnh, g\u00f5 th\u00eam sau m\u00e3, v\u00ed d\u1ee5: [H\u00ecnh 3] con m\u00e8o.") & vbCr & _
        U("B\u1ea5m T\u1ea1o / C\u1eadp nh\u1eadt \u0111\u1ec3 l\u00e0m tr\u00f2 ch\u01a1i."), 64
End Sub

' ---------------------------------------------------------------------------
'  Chuyen anh sang slide nhap lieu moi (Doi tro, Nhap Excel)
' ---------------------------------------------------------------------------
Public Sub ImgCarry(ByVal fromS As Slide, ByVal toS As Slide)
    Dim shp As Shape, rng As ShapeRange, id As String, tries As Long
    For Each shp In fromS.Shapes
        id = shp.Tags(TAG_IMG)
        If Len(id) > 0 Then
            On Error Resume Next
            Set rng = Nothing
            For tries = 1 To 3
                shp.Copy
                DoEvents
                Set rng = toS.Shapes.Paste
                If Not rng Is Nothing Then Exit For
            Next tries
            On Error GoTo 0
            If Not rng Is Nothing Then
                rng(1).Left = shp.Left: rng(1).Top = shp.Top
                rng(1).Name = shp.Name
                rng(1).Tags.Add TAG_IMG, id
            End If
        End If
    Next shp
    ImgRefreshPreviews toS
End Sub

' ---------------------------------------------------------------------------
'  Thu vien (.tcl): anh luu kem duoi dang base64
' ---------------------------------------------------------------------------
Public Function ImgUsedIds(ByVal rows As Collection) As Collection
    Dim r As Variant, c As Long, id As Long, cap As String, out As New Collection
    On Error Resume Next
    For Each r In rows
        For c = 0 To UBound(r)
            If ImgParse(CStr(r(c)), id, cap) Then out.Add id, "k" & id
        Next c
    Next r
    Set ImgUsedIds = out
End Function

' Mot dong "#IMG<tab>id<tab>base64" cho moi anh duoc dung
Public Function ImgLibLines(ByVal rows As Collection) As String
    Dim ids As Collection, v As Variant, src As Shape, path As String, out As String
    Set ids = ImgUsedIds(rows)
    For Each v In ids
        Set src = ImgFind(CLng(v))
        If src Is Nothing Then
        ElseIf IsAudioShape(src) Then
            ' am thanh chua luu kem trong thu vien
        Else
            path = TempPng()
            ExportShape src, path
            out = out & "#IMG" & vbTab & CLng(v) & vbTab & FileToB64(path) & vbCrLf
        End If
    Next v
    ImgCleanup
    ImgLibLines = out
End Function

' Nap cac anh tu thu vien vao slide moi va doi so hieu trong bang
Public Sub ImgLibLoad(ByVal s As Slide, ByVal imgLines As Collection)
    Dim ln As Variant, parts As Variant, path As String, oldIds As New Collection, newIds As New Collection
    Dim tbl As Table, r As Long, c As Long, t As String, id As Long, p As Long, L As Long, k As Long
    If imgLines.Count = 0 Then Exit Sub
    For Each ln In imgLines
        parts = Split(CStr(ln), vbTab)
        If UBound(parts) >= 2 Then
            path = TempPng()
            B64ToFile CStr(parts(2)), path
            oldIds.Add CLng(Val(parts(1)))
            newIds.Add ImgStore(s, path)
        End If
    Next ln
    Set tbl = FindTable(s, "DATA").Table
    For r = 2 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            t = tbl.Cell(r, c).Shape.TextFrame.TextRange.Text
            If InStr(1, t, "[") > 0 Then
                If FindToken(t, id, p, L) Then
                    For k = 1 To oldIds.Count
                        If oldIds(k) = id Then
                            tbl.Cell(r, c).Shape.TextFrame.TextRange.Text = Left$(t, p - 1) & ImgToken(newIds(k)) & Mid$(t, p + L)
                            Exit For
                        End If
                    Next k
                End If
            End If
        Next c
    Next r
    ImgCleanup
    ImgRefreshPreviews s
End Sub

Private Function FileToB64(ByVal path As String) As String
    Dim st As Object, bytes As Variant, doc As Object, el As Object
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.LoadFromFile path
    bytes = st.Read
    st.Close
    Set doc = CreateObject("MSXML2.DOMDocument")
    Set el = doc.createElement("b")
    el.DataType = "bin.base64"
    el.nodeTypedValue = bytes
    FileToB64 = Replace(Replace(el.Text, vbLf, ""), vbCr, "")
End Function

Private Sub B64ToFile(ByVal b64 As String, ByVal path As String)
    Dim st As Object, doc As Object, el As Object
    Set doc = CreateObject("MSXML2.DOMDocument")
    Set el = doc.createElement("b")
    el.DataType = "bin.base64"
    el.Text = b64
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write el.nodeTypedValue
    st.SaveToFile path, 2
    st.Close
End Sub

' ---------------------------------------------------------------------------
'  Ban 2.2: anh nen, logo (Giao dien cua toi) luu kem file .tcl
'   Dong: #LOOK<tab>khoa (BGIMG/LOGO)<tab>ten file<tab>base64
' ---------------------------------------------------------------------------
Public Function LookFileLines(ByVal cfg As String) As String
    Dim k As Variant, p As String, nm As String
    On Error Resume Next
    For Each k In Array("BGIMG", "LOGO")
        p = CfgGet(cfg, CStr(k))
        If Len(p) > 0 Then
            If Len(Dir$(p)) > 0 Then
                nm = Mid$(p, InStrRev(p, "\") + 1)
                LookFileLines = LookFileLines & "#LOOK" & vbTab & CStr(k) & vbTab & Replace(nm, vbTab, " ") & vbTab & FileToB64(p) & vbCrLf
            End If
        End If
    Next k
End Function

' Ghi anh vao thu muc giaodien (neu chua co) va tro cfg toi do
Public Function LookFileLoad(ByVal ln As String, ByVal cfg As String) As String
    Dim parts As Variant, path As String
    LookFileLoad = cfg
    On Error GoTo done
    parts = Split(ln, vbTab)
    If UBound(parts) < 3 Then Exit Function
    path = ThmFolder() & "\" & CStr(parts(2))
    If Len(Dir$(path)) = 0 Then B64ToFile CStr(parts(3)), path
    LookFileLoad = CfgSet(cfg, CStr(parts(1)), path)
done:
End Function
