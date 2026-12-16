Attribute VB_Name = "modKeep"
Option Explicit
' ---------------------------------------------------------------------------
'  Tuy bien dot 2 (ban 2.0)
'   1. Giu sua tay khi tao lai: hinh giao vien tu them tren slide tro choi
'      (khong co tag CLG_GEN, ten khong bat dau bang CLG) duoc chep sang
'      slide moi cung thu tu.
'   2. Khoa slide: slide co tag CLG_LOCK = 1 duoc giu nguyen khi tao lai,
'      thay cho slide moi cung thu tu; lien ket giua cac slide duoc noi lai.
' ---------------------------------------------------------------------------

Public Const TAG_LOCK As String = "CLG_LOCK"
Public Const TAG_GEN As String = "CLG_GEN"
Public Const TAG_STAMP As String = "CLG_STAMP"

' ---- Nut Khoa / Mo khoa slide ---------------------------------------------
Public Sub CLG_OnLock(control As Object)
    Dim s As Slide, n As Long
    On Error GoTo fail
    Set s = CurrentSlide()
    If s Is Nothing Then
        Say U("Hãy chọn một slide của trò chơi."), 48
        Exit Sub
    End If
    If s.Tags(TAG_KIND) <> "GAME" Then
        Say U("Chỉ khóa được slide của trò chơi (không phải slide nhập liệu)."), 48
        Exit Sub
    End If
    If s.Tags(TAG_LOCK) = "1" Then
        s.Tags.Delete TAG_LOCK
        n = CountLocked(s.Tags(TAG_ID))
        Say U("Đã mở khóa slide này. Lần Tạo / Cập nhật sau, slide sẽ được tạo lại theo bảng nhập liệu.") & IIf(n > 0, vbCr & U("Trò này còn ") & n & U(" slide đang khóa."), ""), 64
    Else
        s.Tags.Add TAG_LOCK, "1"
        n = CountLocked(s.Tags(TAG_ID))
        Say U("Đã khóa slide này: khi bấm Tạo / Cập nhật, slide được giữ nguyên như hiện tại (kể cả chữ, hình, hiệu ứng bạn đã sửa).") & vbCr & _
            U("Lưu ý: slide khóa không nhận nội dung mới từ bảng nhập liệu. Bấm nút này lần nữa để mở khóa.") & vbCr & _
            U("Trò này đang có ") & n & U(" slide khóa."), 64
    End If
    Exit Sub
fail:
    Say U("Không khóa được slide: ") & Err.Description, 16
End Sub

Public Function CountLocked(ByVal id As String) As Long
    Dim s As Slide
    For Each s In ActivePresentation.Slides
        If s.Tags(TAG_KIND) = "GAME" And s.Tags(TAG_ID) = id And s.Tags(TAG_LOCK) = "1" Then CountLocked = CountLocked + 1
    Next s
End Function

' ---- Danh dau hinh do add-in tao (goi ngay sau khi sinh tro) ---------------
Public Sub StampGenerated(ByVal id As String)
    Dim s As Slide, shp As Shape
    For Each s In ActivePresentation.Slides
        If s.Tags(TAG_KIND) = "GAME" And s.Tags(TAG_ID) = id Then
            s.Tags.Add TAG_STAMP, "1"
            For Each shp In s.Shapes
                shp.Tags.Add TAG_GEN, "1"
            Next shp
        End If
    Next s
End Sub

Private Function GameSlides(ByVal id As String) As Collection
    Dim s As Slide, c As New Collection
    For Each s In ActivePresentation.Slides
        If s.Tags(TAG_KIND) = "GAME" And s.Tags(TAG_ID) = id Then c.Add s
    Next s
    Set GameSlides = c
End Function

Private Function IsManual(ByVal shp As Shape) As Boolean
    If shp.Tags(TAG_GEN) = "1" Then Exit Function
    If UCase$(Left$(shp.Name, 3)) = "CLG" Then Exit Function
    If Len(shp.Tags("CLG_CHAR")) > 0 Or Len(shp.Tags("CLG_KID")) > 0 Then Exit Function
    IsManual = True
End Function

' ---- Goi truoc khi xoa ban cu. Tra ve cau thong bao ("" neu khong co gi) --
Public Function KeepEdits(ByVal oldId As String, ByVal newId As String) As String
    Dim olds As Collection, news As Collection, k As Long, j As Long, nOld As Long, nNew As Long
    Dim oS As Slide, nS As Slide, shp As Shape, i As Long, copied As Long, locked As Long, extra As Long
    Dim oldIds() As Long, newIds() As Long, isLocked() As Boolean, gone() As Boolean, t As Long

    Set olds = GameSlides(oldId)
    Set news = GameSlides(newId)
    nOld = olds.Count: nNew = news.Count
    If nOld = 0 Or nNew = 0 Then Exit Function
    ReDim oldIds(1 To nOld): ReDim newIds(1 To nNew): ReDim isLocked(1 To nOld): ReDim gone(1 To nNew)
    For k = 1 To nOld
        oldIds(k) = olds(k).SlideID
        isLocked(k) = (olds(k).Tags(TAG_LOCK) = "1")
    Next k
    For k = 1 To nNew
        newIds(k) = news(k).SlideID
    Next k

    ' 1. Hinh tu them: chep sang slide moi cung thu tu (slide khoa thi khong can)
    For k = 1 To nOld
        Set oS = olds(k)
        If Not isLocked(k) And oS.Tags(TAG_STAMP) = "1" And k <= nNew Then
            Set nS = news(k)
            For i = 1 To oS.Shapes.Count
                Set shp = oS.Shapes(i)
                If IsManual(shp) Then
                    If CopyShape(shp, nS) Then copied = copied + 1
                End If
            Next i
            ' Ghi chu (Notes) giao vien da viet them
            CopyNotes oS, nS
        End If
    Next k

    ' 2. Slide khoa: thay slide moi cung thu tu
    For k = 1 To nOld
        If isLocked(k) Then
            Set oS = olds(k)
            If k <= nNew Then
                Set nS = news(k)
                ' Lien ket tu cac slide moi toi slide k -> tro toi slide khoa
                For j = 1 To nNew
                    If j <> k And Not gone(j) Then Relink news(j), newIds(k), oS
                Next j
                ' Lien ket tren slide khoa toi ban cu -> ban moi cung thu tu
                For j = 1 To nOld
                    If j <> k And j <= nNew And Not isLocked(j) Then Relink oS, oldIds(j), news(j)
                Next j
                t = nS.SlideIndex
                oS.MoveTo t
                oS.SlideShowTransition.Hidden = nS.SlideShowTransition.Hidden
                nS.Delete
                gone(k) = True
            Else
                ' Ban moi it slide hon: giu slide khoa o cuoi tro
                j = nNew
                Do While j > 1 And gone(j)
                    j = j - 1
                Loop
                If gone(j) Then Set nS = oS Else Set nS = news(j)
                oS.MoveTo nS.SlideIndex + IIf(oS.SlideIndex > nS.SlideIndex, 1, 0)
                extra = extra + 1
            End If
            oS.Tags.Add TAG_ID, newId
            locked = locked + 1
        End If
    Next k
    If copied > 0 Then KeepEdits = KeepEdits & U("Đã giữ ") & copied & U(" hình bạn tự thêm trên các slide trò chơi. ")
    If locked > 0 Then KeepEdits = KeepEdits & U("Giữ nguyên ") & locked & U(" slide đã khóa. ")
    If extra > 0 Then KeepEdits = KeepEdits & U("(") & extra & U(" slide khóa không còn slide tương ứng nên được đặt ở cuối trò.) ")
End Function

Private Function CopyShape(ByVal shp As Shape, ByVal dest As Slide) As Boolean
    Dim r As ShapeRange
    On Error GoTo fail
    shp.Copy
    Set r = dest.Shapes.Paste
    r.Left = shp.Left
    r.Top = shp.Top
    CopyShape = True
    Exit Function
fail:
End Function

' Phan ghi chu giao vien them sau dong "GOI Y CHO GIAO VIEN" khong mat: chep neu slide moi chua co
Private Sub CopyNotes(ByVal fromS As Slide, ByVal toS As Slide)
    Dim a As String, b As String
    On Error Resume Next
    a = fromS.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
    b = toS.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text
    If Len(a) = 0 Or a = b Then Exit Sub
    If InStr(1, a, b) > 0 Then
        toS.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = a
    ElseIf Len(b) = 0 Then
        toS.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = a
    End If
End Sub

' Doi moi lien ket (hyperlink, tag CLG_GOTO) tren slide s dang tro toi fromId sang slide target
Private Sub Relink(ByVal s As Slide, ByVal fromId As Long, ByVal target As Slide)
    Dim shp As Shape
    For Each shp In s.Shapes
        RelinkShape shp, fromId, target
    Next shp
End Sub

Private Sub RelinkShape(ByVal shp As Shape, ByVal fromId As Long, ByVal target As Slide)
    Dim i As Long, sa As String
    If shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            RelinkShape shp.GroupItems(i), fromId, target
        Next i
    End If
    If shp.Tags("CLG_GOTO") = CStr(fromId) Then shp.Tags.Add "CLG_GOTO", CStr(target.SlideID)
    On Error Resume Next
    If shp.ActionSettings(ppMouseClick).Action = ppActionHyperlink Then
        sa = shp.ActionSettings(ppMouseClick).Hyperlink.SubAddress
        If Split(sa & ",", ",")(0) = CStr(fromId) Then
            shp.ActionSettings(ppMouseClick).Hyperlink.SubAddress = target.SlideID & "," & target.SlideIndex & ",Slide " & target.SlideIndex
        End If
    End If
    On Error GoTo 0
End Sub
