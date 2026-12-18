Attribute VB_Name = "JTCore"
Option Explicit
Private Type Frame
    sid As Long
    x As Single
    y As Single
    w As Single
    h As Single
    locked As Long
    title As String
    kind As Long
    cl As Single
    cr As Single
    ct As Single
    cb As Single
End Type
Private ui As Office.IRibbonUI
Private eventsSink As JTEvents
Private doc As Presentation
Private pageId As Long, refId As Long, countSaved As Long
Private oldFrames() As Frame, newFrames() As Frame
Private clipDoc As Presentation
Private clipX As Single, clipY As Single
Private caption As String

Private previousIds As Collection
Private automaticId As Long

Public Sub JTClose(ByVal pres As Presentation)
    If pres Is clipDoc Then Set clipDoc = Nothing
    If pres Is doc Then JTReset
End Sub

Public Sub JTPositionLabel(ByVal control As Office.IRibbonControl, ByRef result)
    result = "未复制位置"
    If clipDoc Is Nothing Then Exit Sub
    If Windows.Count = 0 Then Exit Sub
    If ActivePresentation Is clipDoc Then result = "X " & Format(clipX * 25.4 / 72, "0.0") & "   Y " & Format(clipY * 25.4 / 72, "0.0") & " mm"
End Sub
Public Sub JTLoad(ByVal ribbon As Office.IRibbonUI)
    Set ui = ribbon
    Set eventsSink = New JTEvents
    Set eventsSink.Host = Application
    JTReset
End Sub

Public Sub JTStatus(ByVal control As Office.IRibbonControl, ByRef result)
    result = caption
End Sub

Private Sub StatusText(ByVal s As String)
    caption = s
    On Error Resume Next
    ui.InvalidateControl "jtStatus"
    ui.InvalidateControl "jtPos"
End Sub

Public Sub JTReset()
    Set previousIds = Nothing
    automaticId = 0
    Set doc = Nothing
    refId = 0
    countSaved = 0
    Erase oldFrames
    Erase newFrames
    StatusText "自动：请逐张点选"
End Sub

Private Sub Require(ByVal ok As Boolean, ByVal reason As String)
    If Not ok Then Err.Raise vbObjectError + 501, "Juary", reason
End Sub

Private Function CurrentSlide() As Slide
    Require Application.Windows.Count > 0, "请先打开文稿。"
    Require ActiveWindow.ViewType = ppViewNormal, "请使用普通视图。"
    Require ActivePresentation.ReadOnly = msoFalse, "文稿为只读。"
    Set CurrentSlide = ActiveWindow.View.Slide
End Function

Private Function Lookup(ByVal pg As Slide, ByVal key As Long) As Shape
    Dim s As Shape
    For Each s In pg.Shapes
        If s.Id = key Then
            Set Lookup = s
            Exit Function
        End If
    Next
End Function

Public Sub JTCheckPage()
    On Error GoTo lost
    If doc Is Nothing Then Exit Sub
    Dim pg As Slide, s As Shape
    Set pg = CurrentSlide()
    If Not (ActivePresentation Is doc) Then GoTo lost
    If pg.SlideID <> pageId Then GoTo lost
    If refId = 0 Then Exit Sub
    Set s = Lookup(pg, refId)
    If s Is Nothing Then
        refId = 0
        StatusText "请重新设置基准"
    End If
    Exit Sub
lost:
    JTReset
End Sub

Private Sub ValidateObject(ByVal s As Shape)
    Dim ok As Boolean
    ok = s.Type = msoPicture Or s.Type = msoTextBox
    If s.Type = msoAutoShape Then ok = s.AutoShapeType = msoShapeRectangle
    Require ok And s.Rotation = 0, "仅支持未旋转的图片、矩形和文本框。"
    Require s.Width > 0 And s.Height > 0, "对象尺寸无效。"
End Sub

Private Function SelectedObjects(ByVal pg As Slide) As ShapeRange
    Dim s As Shape, topShape As Shape
    With ActiveWindow.Selection
        Require .Type = ppSelectionShapes, "请先选中对象。"
        Require .HasChildShapeRange = msoFalse, "暂不支持组合内部对象。"
        Set SelectedObjects = .ShapeRange
        For Each s In .ShapeRange
            Set topShape = Lookup(pg, s.Id)
            Require Not (topShape Is Nothing), "请选中本页独立对象。"
            ValidateObject s
        Next
    End With
End Function

Private Function ContainsId(ByVal ids As Collection, ByVal key As Long) As Boolean
    Dim v As Variant
    If ids Is Nothing Then Exit Function
    For Each v In ids
        If CLng(v) = key Then
            ContainsId = True
            Exit Function
        End If
    Next
End Function

Private Sub ShowAnchor(ByVal s As Shape)
    StatusText "自动：" & s.Name & "  " & Format(s.Width * 25.4 / 72, "0.0") & " × " & Format(s.Height * 25.4 / 72, "0.0") & " mm"
End Sub

Public Sub JTAuto(ByVal control As Office.IRibbonControl)
    refId = 0
    automaticId = 0
    Set previousIds = Nothing
    StatusText "自动：请重新逐张点选"
End Sub

Public Sub JTTrack(ByVal sel As Selection)
    On Error GoTo ambiguous
    Dim pg As Slide, ids As New Collection, s As Shape, added As Long, lastAdded As Shape
    JTCheckPage
    If refId <> 0 Then Exit Sub
    If sel.Type <> ppSelectionShapes Then GoTo ambiguous
    Set pg = CurrentSlide()
    Set doc = ActivePresentation
    pageId = pg.SlideID
    For Each s In sel.ShapeRange
        ValidateObject s
        ids.Add s.Id
        If Not ContainsId(previousIds, s.Id) Then
            added = added + 1
            Set lastAdded = s
        End If
    Next
    If ids.Count = 1 Then
        Set lastAdded = sel.ShapeRange(1)
    Else
        If previousIds Is Nothing Then GoTo ambiguous
        If added = 0 And ids.Count = previousIds.Count Then Exit Sub
        If added <> 1 Or ids.Count <> previousIds.Count + 1 Then GoTo ambiguous
    End If
    If ids.Count = 1 Then
        Set previousIds = ids
    Else
        previousIds.Add lastAdded.Id
    End If
    automaticId = lastAdded.Id
    ShowAnchor lastAdded
    Exit Sub
ambiguous:
    automaticId = 0
    Set previousIds = Nothing
    StatusText "自动：请逐张点选"
End Sub

Public Sub JTReference(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, targets As ShapeRange
    Set pg = CurrentSlide()
    Set targets = SelectedObjects(pg)
    Require targets.Count = 1, "请单选一个基准对象。"
    Set doc = ActivePresentation
    pageId = pg.SlideID
    With targets(1)
        refId = .Id
        StatusText "手动：" & .Name & "  " & Format(.Width * 25.4 / 72, "0.0") & " × " & Format(.Height * 25.4 / 72, "0.0") & " mm"
    End With
    Exit Sub
failed:
    MsgBox Err.Description, vbInformation, "Juary"
End Sub

Private Sub Capture(ByVal s As Shape, ByRef f As Frame)
    f.sid = s.Id
    f.title = s.Name
    f.x = s.Left
    f.y = s.Top
    f.w = s.Width
    f.h = s.Height
    f.locked = s.LockAspectRatio
    f.kind = s.Type
    If s.Type = msoPicture Then
        With s.PictureFormat
            f.cl = .CropLeft
            f.cr = .CropRight
            f.ct = .CropTop
            f.cb = .CropBottom
        End With
    End If
End Sub

Private Function Matches(ByVal s As Shape, ByRef f As Frame) As Boolean
    If s.Type <> f.kind Then Exit Function
    If s.Type = msoPicture Then
        With s.PictureFormat
            If Abs(.CropLeft - f.cl) + Abs(.CropRight - f.cr) + Abs(.CropTop - f.ct) + Abs(.CropBottom - f.cb) > 0.02 Then Exit Function
        End With
    End If
    Matches = s.Id = f.sid And s.Name = f.title And s.LockAspectRatio = f.locked And _
        Abs(s.Left - f.x) < 0.01 And Abs(s.Top - f.y) < 0.01 And _
        Abs(s.Width - f.w) < 0.01 And Abs(s.Height - f.h) < 0.01
End Function

Private Sub ApplyFrame(ByVal s As Shape, ByRef f As Frame)
    If s.Type = msoPicture Then
        With s.PictureFormat
            If Abs(.CropLeft - f.cl) > 0.001 Then .CropLeft = f.cl
            If Abs(.CropRight - f.cr) > 0.001 Then .CropRight = f.cr
            If Abs(.CropTop - f.ct) > 0.001 Then .CropTop = f.ct
            If Abs(.CropBottom - f.cb) > 0.001 Then .CropBottom = f.cb
        End With
    End If
    If Abs(s.Width - f.w) > 0.001 Or Abs(s.Height - f.h) > 0.001 Then
        s.LockAspectRatio = msoFalse
        s.Width = f.w
        s.Height = f.h
    End If
    If s.LockAspectRatio <> f.locked Then s.LockAspectRatio = f.locked
    If s.Left <> f.x Then s.Left = f.x
    If s.Top <> f.y Then s.Top = f.y
    Require Matches(s, f), "写入校验失败。"
End Sub

Private Function RollBackOne(ByVal s As Shape, ByRef f As Frame) As Boolean
    On Error GoTo failed
    ApplyFrame s, f
    RollBackOne = True
failed:
End Function

Private Sub ExecuteBatch(ByRef items() As Shape, ByRef before() As Frame, ByRef after() As Frame, ByVal n As Long)
    Dim i As Long, reason As String
    Application.StartNewUndoEntry
    On Error GoTo failed
    For i = 1 To n
        ApplyFrame items(i), after(i)
        Capture items(i), after(i)
    Next
    Exit Sub
failed:
    reason = Err.Description
    For i = i To 1 Step -1
        If Not RollBackOne(items(i), before(i)) Then reason = reason & vbCrLf & "未恢复 " & before(i).title
    Next
    Err.Raise vbObjectError + 502, "Juary", reason
End Sub

Private Sub Spread(ByRef b() As Frame, ByVal n As Long, ByVal horizontal As Boolean)
    Dim idx() As Long, pos() As Double, span() As Double
    Dim i As Long, j As Long, k As Long, total As Double, gap As Double, cursor As Double
    Require n >= 3, "等间距至少需要三个对象。"
    ReDim idx(1 To n), pos(1 To n), span(1 To n)
    For i = 1 To n
        pos(i) = IIf(horizontal, b(i).x, b(i).y)
        span(i) = IIf(horizontal, b(i).w, b(i).h)
        total = total + span(i)
        j = i
        Do While j > 1
            k = idx(j - 1)
            If pos(k) < pos(i) Or (pos(k) = pos(i) And b(k).sid < b(i).sid) Then Exit Do
            idx(j) = k
            j = j - 1
        Loop
        idx(j) = i
    Next
    gap = (pos(idx(n)) + span(idx(n)) - pos(idx(1)) - total) / (n - 1)
    Require gap >= -0.001, "首尾之间空间不足，无法等间距分布。"
    If gap < 0 Then gap = 0
    cursor = pos(idx(1))
    For i = 2 To n - 1
        cursor = cursor + span(idx(i - 1)) + gap
        If horizontal Then b(idx(i)).x = cursor Else b(idx(i)).y = cursor
    Next
End Sub

Private Sub PlanSnap(ByRef b() As Frame, ByVal n As Long, ByVal anchor As Shape, ByVal op As String)
    Dim i As Long, j As Long, stepN As Long, startN As Long, endN As Long
    Dim edge As Double, side As String, placed As Long
    Require n > 0, "请再选择一个要吸附的对象。"
    side = Right$(op, 1)
    Select Case side
        Case "L": edge = anchor.Left
        Case "R": edge = anchor.Left + anchor.Width
        Case "T": edge = anchor.Top
        Case "B": edge = anchor.Top + anchor.Height
    End Select
    If refId <> 0 Then
        Require n = 1, "手动基准支持单个吸附目标。多个目标请切回自动模式。"
        startN = 1: endN = 1: stepN = 1
    ElseIf Left$(op, 7) = "jtFirst" Then
        startN = 2: endN = n + 1: stepN = 1
    Else
        startN = n: endN = 1: stepN = -1
    End If
    For j = startN To endN Step stepN
        For i = 1 To n
            If refId = 0 Then
                If b(i).sid <> CLng(previousIds(j)) Then GoTo skipItem
            End If
            With b(i)
                Select Case side
                    Case "L": .x = edge - .w: edge = .x
                    Case "R": .x = edge: edge = edge + .w
                    Case "T": .y = edge - .h: edge = .y
                    Case "B": .y = edge: edge = edge + .h
                End Select
            End With
            placed = placed + 1
            Exit For
skipItem:
        Next
    Next
    Require placed = n, "无法确认点选顺序，请重新选择。"
End Sub

Public Sub JTCommand(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, anchor As Shape, targets As ShapeRange, s As Shape
    Dim items() As Shape, a() As Frame, b() As Frame, n As Long, i As Long
    Dim op As String, useRef As Boolean, m As Long, anchorKey As Long
    Dim firstMode As Boolean, snapMode As Boolean
    op = control.Id
    firstMode = Left$(op, 7) = "jtFirst"
    snapMode = firstMode Or Left$(op, 6) = "jtSnap"
    JTCheckPage
    Set pg = CurrentSlide()
    Set targets = SelectedObjects(pg)
    If firstMode Then Require refId = 0, "请先恢复自动基准再使用首选固定。"
    Set doc = ActivePresentation
    pageId = pg.SlideID
    Select Case op
        Case "jtCopy"
            Require targets.Count = 1, "请单选复制位置的对象。"
            clipX = targets(1).Left
            clipY = targets(1).Top
            Set clipDoc = doc
            ui.InvalidateControl "jtPos"
            Exit Sub
        Case "jtPaste"
            Require targets.Count = 1, "请单选粘贴位置的对象。"
            Require (clipDoc Is doc), "请在本文稿中先复制位置。"
        Case "jtSwap"
            Require targets.Count = 2, "请恰好选择两个对象。"
        Case "jtDX", "jtDY"
            Require targets.Count >= 3, "请选择至少三个对象。"
        Case Else
            useRef = True
    End Select
    If useRef Then
        If refId <> 0 Then
            Set anchor = Lookup(pg, refId)
        Else
            Require automaticId <> 0, "请按 Ctrl 逐个点选，最后点基准对象，或手动设为基准。"
            Require targets.Count = previousIds.Count, "选区已改变，请重新点选。"
            For Each s In targets
                Require ContainsId(previousIds, s.Id), "请重新点选。"
                If firstMode Then
                    If s.Id = CLng(previousIds(1)) Then Set anchor = s
                Else
                    If s.Id = automaticId Then Set anchor = s
                End If
            Next
        End If
        Require Not (anchor Is Nothing), "请重新选择基准。"
        ValidateObject anchor
        anchorKey = anchor.Id
    End If
    ReDim items(1 To targets.Count), a(1 To targets.Count), b(1 To targets.Count)
    For Each s In targets
        If Not useRef Then Require s.Id <> refId, "请先恢复自动基准，解除手动锁定。"
        If Not useRef Or s.Id <> anchorKey Then
            n = n + 1
            Set items(n) = s
            Capture s, a(n)
            Capture s, b(n)
            With b(n)
                Select Case op
                    Case "jtWidth"
                        .w = anchor.Width
                        If s.Type = msoPicture Then .h = CDbl(.w) * a(n).h / a(n).w
                    Case "jtHeight"
                        .h = anchor.Height
                        If s.Type = msoPicture Then .w = CDbl(.h) * a(n).w / a(n).h
                    Case "jtSize"
                        If s.Type = msoPicture Then Require Abs(CDbl(anchor.Width) * .h / .w - anchor.Height) < 0.01, "图片比例不同，请改用等宽或等高。"
                        .w = anchor.Width
                        .h = anchor.Height
                    Case "jtL": .x = anchor.Left
                    Case "jtR": .x = anchor.Left + anchor.Width - .w
                    Case "jtCX": .x = anchor.Left + (anchor.Width - .w) / 2
                    Case "jtT": .y = anchor.Top
                    Case "jtB": .y = anchor.Top + anchor.Height - .h
                    Case "jtCY": .y = anchor.Top + (anchor.Height - .h) / 2
                    Case "jtPaste": .x = clipX: .y = clipY
                    Case "jtSnapL", "jtSnapR", "jtSnapT", "jtSnapB", "jtFirstL", "jtFirstR", "jtFirstT", "jtFirstB"
                        ' Compute the ordered chain after capturing every target.
                    Case "jtExtendL", "jtExtendR", "jtExtendT", "jtExtendB"
                        Require s.Type <> msoPicture, "图片单边延伸会变形，请使用等宽或等高。"
                        Select Case op
                            Case "jtExtendL": .w = .x + .w - anchor.Left: .x = anchor.Left
                            Case "jtExtendR": .w = anchor.Left + anchor.Width - .x
                            Case "jtExtendT": .h = .y + .h - anchor.Top: .y = anchor.Top
                            Case "jtExtendB": .h = anchor.Top + anchor.Height - .y
                        End Select
                        Require .w >= a(n).w - 0.001 And .h >= a(n).h - 0.001, "该方向会缩小对象，请选择另一侧。"
                    Case "jtSwap", "jtDX", "jtDY"
                    Case Else: Require False, "未知操作。"
                End Select
            End With
        End If
    Next
    If snapMode Then PlanSnap b, n, anchor, op
    If op = "jtSwap" Then
        b(1).x = a(2).x: b(1).y = a(2).y
        b(2).x = a(1).x: b(2).y = a(1).y
    End If
    If op = "jtDX" Or op = "jtDY" Then Spread b, n, (op = "jtDX")
    For i = 1 To n
        With b(i)
            Require .x >= -0.001 And .y >= -0.001 And .x + .w <= doc.PageSetup.SlideWidth + 0.001 And _
                .y + .h <= doc.PageSetup.SlideHeight + 0.001, .title & " 将越界，整批取消。"
            If .kind <> msoPicture And (.w <> a(i).w Or .h <> a(i).h) Then
                Require items(i).TextFrame2.AutoSize = msoAutoSizeNone, .title & " 已开启自动调整，请先关闭。"
            End If
        End With
        If Not Matches(items(i), b(i)) Then
            m = m + 1
            Set items(m) = items(i)
            a(m) = a(i)
            b(m) = b(i)
        End If
    Next
    n = m
    Require n > 0, "没有需要更改的目标对象。"
    ExecuteBatch items, a, b, n
    ReDim oldFrames(1 To n), newFrames(1 To n)
    For i = 1 To n
        oldFrames(i) = a(i)
        newFrames(i) = b(i)
    Next
    countSaved = n
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "Juary"
End Sub

Public Sub JTRestore(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, items() As Shape, i As Long
    JTCheckPage
    Set pg = CurrentSlide()
    Require countSaved > 0, "本页没有可恢复的操作。"
    ReDim items(1 To countSaved)
    For i = 1 To countSaved
        Set items(i) = Lookup(pg, newFrames(i).sid)
        Require Not (items(i) Is Nothing), "对象已删除，取消恢复。"
        ValidateObject items(i)
        Require Matches(items(i), newFrames(i)), "对象已变化，取消恢复。"
    Next
    ExecuteBatch items, newFrames, oldFrames, countSaved
    countSaved = 0
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "Juary"
End Sub
