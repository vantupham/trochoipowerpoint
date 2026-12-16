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
        Say U("H\u00e3y ch\u1ecdn m\u1ed9t slide c\u1ee7a tr\u00f2 ch\u01a1i."), 48
        Exit Sub
    End If
    If s.Tags(TAG_KIND) <> "GAME" Then
        Say U("Ch\u1ec9 kh\u00f3a \u0111\u01b0\u1ee3c slide c\u1ee7a tr\u00f2 ch\u01a1i (kh\u00f4ng ph\u1ea3i slide nh\u1eadp li\u1ec7u)."), 48
        Exit Sub
    End If
    If s.Tags(TAG_LOCK) = "1" Then
        s.Tags.Delete TAG_LOCK
        n = CountLocked(s.Tags(TAG_ID))
        Say U("\u0110\u00e3 m\u1edf kh\u00f3a slide n\u00e0y. L\u1ea7n T\u1ea1o / C\u1eadp nh\u1eadt sau, slide s\u1ebd \u0111\u01b0\u1ee3c t\u1ea1o l\u1ea1i theo b\u1ea3ng nh\u1eadp li\u1ec7u.") & IIf(n > 0, vbCr & U("Tr\u00f2 n\u00e0y c\u00f2n ") & n & U(" slide \u0111ang kh\u00f3a."), ""), 64
    Else
        s.Tags.Add TAG_LOCK, "1"
        n = CountLocked(s.Tags(TAG_ID))
        Say U("\u0110\u00e3 kh\u00f3a slide n\u00e0y: khi b\u1ea5m T\u1ea1o / C\u1eadp nh\u1eadt, slide \u0111\u01b0\u1ee3c gi\u1eef nguy\u00ean nh\u01b0 hi\u1ec7n t\u1ea1i (k\u1ec3 c\u1ea3 ch\u1eef, h\u00ecnh, hi\u1ec7u \u1ee9ng b\u1ea1n \u0111\u00e3 s\u1eeda).") & vbCr & _
            U("L\u01b0u \u00fd: slide kh\u00f3a kh\u00f4ng nh\u1eadn n\u1ed9i dung m\u1edbi t\u1eeb b\u1ea3ng nh\u1eadp li\u1ec7u. B\u1ea5m n\u00fat n\u00e0y l\u1ea7n n\u1eefa \u0111\u1ec3 m\u1edf kh\u00f3a.") & vbCr & _
            U("Tr\u00f2 n\u00e0y \u0111ang c\u00f3 ") & n & U(" slide kh\u00f3a."), 64
    End If
    Exit Sub
fail:
    Say U("Kh\u00f4ng kh\u00f3a \u0111\u01b0\u1ee3c slide: ") & Err.Description, 16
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
    If copied > 0 Then KeepEdits = KeepEdits & U("\u0110\u00e3 gi\u1eef ") & copied & U(" h\u00ecnh b\u1ea1n t\u1ef1 th\u00eam tr\u00ean c\u00e1c slide tr\u00f2 ch\u01a1i. ")
    If locked > 0 Then KeepEdits = KeepEdits & U("Gi\u1eef nguy\u00ean ") & locked & U(" slide \u0111\u00e3 kh\u00f3a. ")
    If extra > 0 Then KeepEdits = KeepEdits & U("(") & extra & U(" slide kh\u00f3a kh\u00f4ng c\u00f2n slide t\u01b0\u01a1ng \u1ee9ng n\u00ean \u0111\u01b0\u1ee3c \u0111\u1eb7t \u1edf cu\u1ed1i tr\u00f2.) ")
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
