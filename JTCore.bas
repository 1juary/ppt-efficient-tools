Attribute VB_Name = "JTCore"
Option Explicit
Private Declare PtrSafe Function GetClipboardSequenceNumber Lib "user32" () As Long
Private copyOwner As Presentation, batchOwner As Presentation
Private copySeq As Long, copyCount As Long
Private pasteItems As Collection, pastePages As Collection
Private Type Frame
    sid As Long
    x As Single
    y As Single
    w As Single
    h As Single
    locked As Long
    title As String
    kind As Long
    angle As Single
    depth As Long
    textMode As Boolean
    fit As Long
    wrapState As Long
    ml As Single
    mr As Single
    mt As Single
    mb As Single
    body As String
    cl As Single
    cr As Single
    ct As Single
    cb As Single
End Type
Private copyFrames() As Frame, pasteFrames() As Frame
Private ui As Office.IRibbonUI
Private eventsSink As JTEvents
Private doc As Presentation
Private pageId As Long, refId As Long, countSaved As Long
Private oldFrames() As Frame, newFrames() As Frame
Private clipDoc As Presentation
Private clipX As Single, clipY As Single
Private caption As String
Private generated As Collection, originals As Collection
Private generatedState() As Frame
Private textBusy As Boolean
Private layerOrder As String

Private previousIds As Collection
Private automaticId As Long

Public Sub JTClose(ByVal pres As Presentation)
    If pres Is copyOwner Then
        Set copyOwner = Nothing
        Erase copyFrames
        copyCount = 0
    End If
    If pres Is batchOwner Then ClearPasteBatch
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
    ClearTextCopies
    countSaved = 0
    layerOrder = ""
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

Private Sub ValidateObject(ByVal s As Shape, Optional ByVal allowRotation As Boolean = False)
    Dim ok As Boolean
    ok = s.Type = msoPicture Or s.Type = msoTextBox
    If s.Type = msoAutoShape Then ok = s.AutoShapeType = msoShapeRectangle
    Require ok, "仅支持图片、矩形和文本框。"
    Require allowRotation Or s.Rotation = 0, "请先将对象旋转角度归零。"
    Require s.Width > 0 And s.Height > 0, "对象尺寸无效。"
End Sub

Private Function SelectedObjects(ByVal pg As Slide, Optional ByVal allowRotation As Boolean = False) As ShapeRange
    Dim s As Shape, topShape As Shape
    With ActiveWindow.Selection
        Require .Type = ppSelectionShapes, "请先选中对象。"
        Require .HasChildShapeRange = msoFalse, "暂不支持组合内部对象。"
        Set SelectedObjects = .ShapeRange
        For Each s In .ShapeRange
            Set topShape = Lookup(pg, s.Id)
            Require Not (topShape Is Nothing), "请选中本页独立对象。"
            ValidateObject s, allowRotation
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
    If textBusy Then Exit Sub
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
    f.angle = s.Rotation
    f.depth = s.ZOrderPosition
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
    If f.textMode Then
        With s.TextFrame2
            If .AutoSize <> f.fit Or .WordWrap <> f.wrapState Or .TextRange.Text <> f.body Then Exit Function
            If Abs(.MarginLeft - f.ml) + Abs(.MarginRight - f.mr) + Abs(.MarginTop - f.mt) + Abs(.MarginBottom - f.mb) > 0.04 Then Exit Function
        End With
    End If
    If Abs(s.Rotation - f.angle) > 0.005 Then Exit Function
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
    If f.textMode Then
        s.TextFrame2.AutoSize = msoAutoSizeNone
        s.TextFrame2.WordWrap = f.wrapState
    End If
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
    If Abs(s.Rotation - f.angle) > 0.005 Then s.Rotation = f.angle
    If s.Left <> f.x Then s.Left = f.x
    If s.Top <> f.y Then s.Top = f.y
    If f.textMode Then
        With s.TextFrame2
            .MarginLeft = f.ml
            .MarginRight = f.mr
            .MarginTop = f.mt
            .MarginBottom = f.mb
            .AutoSize = f.fit
        End With
    End If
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
    layerOrder = ""
    ClearTextCopies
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
    If Not (generated Is Nothing) Then
        RestoreTextCopies pg
        Exit Sub
    End If
    Require countSaved > 0, "本页没有可恢复的操作。"
    ReDim items(1 To countSaved)
    For i = 1 To countSaved
        Set items(i) = Lookup(pg, newFrames(i).sid)
        Require Not (items(i) Is Nothing), "对象已删除，取消恢复。"
        ValidateObject items(i), True
        Require Matches(items(i), newFrames(i)), "对象已变化，取消恢复。"
    Next
    If Len(layerOrder) > 0 Then
        Require PageOrder(pg) = layerOrder, "图层顺序或页面对象已变化，取消恢复。"
        RunLayers items, newFrames, oldFrames, countSaved
        layerOrder = ""
    Else
        ExecuteBatch items, newFrames, oldFrames, countSaved
    End If
    countSaved = 0
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "Juary"
End Sub

Private Function PageOrder(ByVal pg As Slide) As String
    Dim i As Long, key As String
    For i = 1 To pg.Shapes.Count
        key = key & "/" & CStr(pg.Shapes(i).Id)
    Next
    PageOrder = key
End Function

Private Sub MoveDepth(ByVal obj As Shape, ByVal goal As Long)
    Dim current As Long, delta As Long
    current = obj.ZOrderPosition
    Do While current <> goal
        delta = Sgn(goal - current)
        If delta > 0 Then
            obj.ZOrder msoBringForward
        Else
            obj.ZOrder msoSendBackward
        End If
        Require obj.ZOrderPosition = current + delta, "无法移动图层：" & obj.Name
        current = obj.ZOrderPosition
    Loop
End Sub

Private Sub SetDepths(ByRef items() As Shape, ByRef dest() As Frame, ByVal n As Long)
    Dim i As Long
    For i = 1 To n
        If items(i).ZOrderPosition > dest(i).depth Then MoveDepth items(i), dest(i).depth
    Next
    For i = n To 1 Step -1
        If items(i).ZOrderPosition < dest(i).depth Then MoveDepth items(i), dest(i).depth
    Next
    For i = 1 To n
        Require items(i).ZOrderPosition = dest(i).depth, "图层位置校验失败。"
    Next
End Sub

Private Sub RunLayers(ByRef items() As Shape, ByRef original() As Frame, ByRef dest() As Frame, ByVal n As Long)
    Dim reason As String
    Application.StartNewUndoEntry
    On Error GoTo failed
    SetDepths items, dest, n
    Exit Sub
failed:
    reason = Err.Description
    On Error Resume Next
    Err.Clear
    SetDepths items, original, n
    If Err.Number <> 0 Then reason = reason & vbCrLf & "图层未完全恢复，请检查选择窗格。"
    On Error GoTo 0
    Err.Raise vbObjectError + 503, "Juary", reason
End Sub

Private Sub PlanLayers(ByRef b() As Frame, ByVal n As Long, ByVal total As Long, ByVal op As String)
    Dim i As Long, limit As Long
    If op = "jtFront" Or op = "jtForward" Then
        limit = total
        For i = n To 1 Step -1
            If op = "jtFront" Then
                b(i).depth = limit
            ElseIf b(i).depth < limit Then
                b(i).depth = b(i).depth + 1
            End If
            limit = b(i).depth - 1
        Next
    Else
        limit = 1
        For i = 1 To n
            If op = "jtBack" Then
                b(i).depth = limit
            ElseIf b(i).depth > limit Then
                b(i).depth = b(i).depth - 1
            End If
            limit = b(i).depth + 1
        Next
    End If
End Sub

Private Sub PlanAngle(ByRef f As Frame, ByVal op As String, ByVal degrees As Double)
    Dim radians As Double, halfW As Double, halfH As Double, cx As Double, cy As Double
    If op = "jtLeft90" Then degrees = f.angle - 90
    If op = "jtRight90" Then degrees = f.angle + 90
    f.angle = degrees - 360# * Int(degrees / 360#)
    If f.angle >= 359.999 Then f.angle = 0
    radians = f.angle * 4# * Atn(1#) / 180#
    halfW = (Abs(Cos(radians)) * f.w + Abs(Sin(radians)) * f.h) / 2#
    halfH = (Abs(Sin(radians)) * f.w + Abs(Cos(radians)) * f.h) / 2#
    cx = f.x + f.w / 2#
    cy = f.y + f.h / 2#
    Require cx >= halfW - 0.001 And cy >= halfH - 0.001 And _
        cx + halfW <= doc.PageSetup.SlideWidth + 0.001 And cy + halfH <= doc.PageSetup.SlideHeight + 0.001, _
        f.title & " 旋转后越界，整批取消。"
End Sub

Public Sub JTArrange(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim op As String, textValue As String, degrees As Double, layers As Boolean
    Dim pg As Slide, targets As ShapeRange, items() As Shape, obj As Shape
    Dim a() As Frame, b() As Frame, i As Long, n As Long, changed As Boolean
    op = control.Id
    If op = "jtPane" Then
        On Error GoTo paneFailed
        Application.CommandBars.ExecuteMso "SelectionPane"
        Exit Sub
    End If
    JTCheckPage
    Set pg = CurrentSlide()
    Set targets = SelectedObjects(pg, True)
    Set doc = ActivePresentation
    pageId = pg.SlideID
    Select Case op
        Case "jtFront", "jtForward", "jtBackward", "jtBack"
            layers = True
        Case "jtAngle"
            textValue = Trim$(InputBox("输入绝对角度，正数顺时针，负数逆时针。", "指定角度", "30"))
            If Len(textValue) = 0 Then Exit Sub
            Require IsNumeric(textValue), "请输入数字。"
            degrees = CDbl(textValue)
            Require Abs(degrees) <= 360, "请输入 -360 到 360 之间的角度。"
        Case "jtLeft90", "jtRight90", "jtResetAngle"
            degrees = 0
        Case Else
            Exit Sub
    End Select
    ReDim items(1 To targets.Count), a(1 To targets.Count), b(1 To targets.Count)
    For Each obj In targets
        Require obj.Id <> refId, "选区包含手动锁定的基准，请先恢复自动基准。"
        n = n + 1
        i = n
        If layers Then
            Do While i > 1
                If items(i - 1).ZOrderPosition < obj.ZOrderPosition Then Exit Do
                Set items(i) = items(i - 1)
                i = i - 1
            Loop
        End If
        Set items(i) = obj
    Next
    For i = 1 To n
        Capture items(i), a(i)
        Capture items(i), b(i)
        If Not layers Then PlanAngle b(i), op, degrees
    Next
    If layers Then PlanLayers b, n, pg.Shapes.Count, op
    For i = 1 To n
        If b(i).depth <> a(i).depth Or Abs(b(i).angle - a(i).angle) > 0.005 Then changed = True
    Next
    If Not changed Then Exit Sub
    If layers Then
        RunLayers items, a, b, n
        layerOrder = PageOrder(pg)
    Else
        ExecuteBatch items, a, b, n
        layerOrder = ""
    End If
    ReDim oldFrames(1 To n), newFrames(1 To n)
    For i = 1 To n
        oldFrames(i) = a(i)
        newFrames(i) = b(i)
    Next
    ClearTextCopies
    countSaved = n
    Exit Sub
paneFailed:
    MsgBox "请按 Alt+F10 打开选择窗格。", vbInformation, "Juary"
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "Juary"
End Sub

Private Sub ClearTextCopies()
    Set generated = Nothing
    Set originals = Nothing
    Erase generatedState
End Sub

Private Sub ReadBox(ByVal obj As Shape, ByRef f As Frame)
    Capture obj, f
    f.textMode = True
    With obj.TextFrame2
        f.fit = .AutoSize
        f.wrapState = .WordWrap
        f.ml = .MarginLeft
        f.mr = .MarginRight
        f.mt = .MarginTop
        f.mb = .MarginBottom
        f.body = .TextRange.Text
    End With
End Sub

Private Function TextTargets(ByRef boxes() As Shape, ByRef skipped As Long) As Long
    Dim obj As Shape, n As Long, j As Long
    With ActiveWindow.Selection
        Require .Type = ppSelectionShapes, "请退出文字编辑，在画布上选中对象或按 Ctrl+A。"
        Require .HasChildShapeRange = msoFalse, "请退出组合编辑后选择独立文本框。"
        ReDim boxes(1 To .ShapeRange.Count)
        For Each obj In .ShapeRange
            If obj.Type <> msoTextBox Then GoTo skipBox
            If obj.Visible = msoTrue And obj.Id <> refId Then
                n = n + 1
                j = n
                Do While j > 1
                    If boxes(j - 1).Top < obj.Top Then Exit Do
                    If boxes(j - 1).Top = obj.Top And boxes(j - 1).Left <= obj.Left Then Exit Do
                    Set boxes(j) = boxes(j - 1)
                    j = j - 1
                Loop
                Set boxes(j) = obj
                GoTo nextBox
            End If
skipBox:
            skipped = skipped + 1
nextBox:
        Next
    End With
    TextTargets = n
End Function

Private Function MarginInput(ByRef vals() As Single) As Boolean
    Dim answer As String, parts As Variant, i As Long, value As Double
    answer = Trim$(InputBox("单位 mm。输入一个数字统一四边，或按左、右、上、下输入四个数字，用空格隔开。", "自定义边距", "2.5 2.5 1.25 1.25"))
    If answer = "" Then Exit Function
    Do While InStr(answer, "  ") > 0
        answer = Replace(answer, "  ", " ")
    Loop
    parts = Split(answer, " ")
    Require UBound(parts) = 0 Or UBound(parts) = 3, "请输入一个或四个数字。"
    For i = 0 To 3
        Require IsNumeric(parts(i Mod (UBound(parts) + 1))), "边距必须为数字。"
        value = CDbl(parts(i Mod (UBound(parts) + 1)))
        Require value >= 0 And value <= 1000, "边距须在 0 至 1000 mm 之间。"
        vals(i) = value * 72# / 25.4
    Next
    MarginInput = True
End Function

Private Sub CheckBoxBounds(ByVal obj As Shape)
    Dim f As Frame
    Capture obj, f
    PlanAngle f, "jtAngle", obj.Rotation
End Sub

Private Sub FormatBoxes(ByRef boxes() As Shape, ByVal n As Long, ByVal op As String, ByRef vals() As Single)
    Dim a() As Frame, b() As Frame, i As Long, reason As String, mode As Long
    ReDim a(1 To n), b(1 To n)
    For i = 1 To n
        ReadBox boxes(i), a(i)
        If op = "jtMargins" Then
            Require vals(0) + vals(1) < a(i).w And vals(2) + vals(3) < a(i).h, a(i).title & " 边距大于可用空间，未执行。"
        End If
    Next
    Application.StartNewUndoEntry
    On Error GoTo failed
    For i = 1 To n
        With boxes(i).TextFrame2
            Select Case op
                Case "jtFixed": .AutoSize = msoAutoSizeNone
                Case "jtGrow", "jtFitBoth"
                    .AutoSize = msoAutoSizeNone
                    If op = "jtGrow" Then
                        .WordWrap = msoTrue
                    Else
                        .WordWrap = msoFalse
                    End If
                    .AutoSize = msoAutoSizeShapeToFitText
                Case "jtWrapOn": .WordWrap = msoTrue
                Case "jtWrapOff": .WordWrap = msoFalse
                Case "jtShrink": .AutoSize = msoAutoSizeTextToFitShape
                Case "jtZero", "jtDefault", "jtMargins"
                    mode = .AutoSize
                    .AutoSize = msoAutoSizeNone
                    .MarginLeft = vals(0)
                    .MarginRight = vals(1)
                    .MarginTop = vals(2)
                    .MarginBottom = vals(3)
                    .AutoSize = mode
            End Select
        End With
        ReadBox boxes(i), b(i)
        Require b(i).body = a(i).body, "文字发生变化，取消处理。"
        Select Case op
            Case "jtGrow", "jtFitBoth"
                Require b(i).fit = msoAutoSizeShapeToFitText, "无法应用自适应模式。"
                Require b(i).wrapState = IIf(op = "jtGrow", msoTrue, msoFalse), "换行状态未生效。"
            Case "jtWrapOn", "jtWrapOff"
                Require b(i).fit = a(i).fit, "自动调整模式发生变化，已取消。"
                Require b(i).wrapState = IIf(op = "jtWrapOn", msoTrue, msoFalse), "换行状态未生效。"
        End Select
        If op = "jtGrow" Or op = "jtFitBoth" Or b(i).w <> a(i).w Or b(i).h <> a(i).h Then CheckBoxBounds boxes(i)
    Next
    On Error GoTo 0
    ReDim oldFrames(1 To n), newFrames(1 To n)
    For i = 1 To n
        oldFrames(i) = a(i)
        newFrames(i) = b(i)
    Next
    ClearTextCopies
    countSaved = n
    layerOrder = ""
    Exit Sub
failed:
    reason = Err.Description
    For i = i To 1 Step -1
        If Not RollBackOne(boxes(i), a(i)) Then reason = reason & vbCrLf & "未恢复：" & a(i).title
    Next
    Err.Raise vbObjectError + 510, "Juary", reason
End Sub

Public Sub JTText(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, boxes() As Shape, n As Long, skipped As Long, i As Long
    Dim op As String, vals(0 To 3) As Single, msg As String
    JTCheckPage
    Set pg = CurrentSlide()
    n = TextTargets(boxes, skipped)
    Require n > 0, "选区中没有可处理的独立文本框，未修改任何对象。"
    Set doc = ActivePresentation
    pageId = pg.SlideID
    op = control.Id
    msg = "文本框 " & n & " 个，跳过 " & skipped & " 个"
    Select Case op
        Case "jtOnlyText"
            For i = 1 To n
                boxes(i).Select IIf(i = 1, msoTrue, msoFalse)
            Next
            StatusText msg
            Exit Sub
        Case "jtDefault"
            vals(0) = 7.2: vals(1) = 7.2: vals(2) = 3.6: vals(3) = 3.6
        Case "jtMargins"
            If Not MarginInput(vals) Then Exit Sub
        Case "jtSplit", "jtMerge"
            TransformBoxes boxes, n, op
            Exit Sub
    End Select
    FormatBoxes boxes, n, op, vals
    StatusText msg
    Exit Sub
failed:
    textBusy = False
    MsgBox Err.Description, vbInformation, "Juary"
End Sub

Private Sub RestoreTextCopies(ByVal pg As Slide)
    Dim obj As Shape, i As Long, results As New Collection
    For i = 1 To generated.Count
        Set obj = Lookup(pg, generatedState(i).sid)
        Require Not (obj Is Nothing), "结果已被删除，取消恢复。"
        Require Matches(obj, generatedState(i)), "结果已被修改，取消恢复。"
        results.Add obj
    Next
    For Each obj In originals
        Require obj.Visible = msoFalse, "原文本框状态已变化，取消恢复。"
    Next
    If MsgBox("恢复将删除拆合结果，包括后续格式修改，并重新显示原文本框。继续吗？", vbOKCancel, "Juary") <> vbOK Then Exit Sub
    Application.StartNewUndoEntry
    For Each obj In originals
        obj.Visible = msoTrue
    Next
    For Each obj In results
        obj.Delete
    Next
    ClearTextCopies
End Sub

Private Sub TransformBoxes(ByRef boxes() As Shape, ByVal n As Long, ByVal op As String)
    Dim src As New Collection, made As New Collection, obj As Shape, dup As Shape
    Dim i As Long, j As Long, cnt As Long, total As Long, msg As String, reason As String
    Dim raw As String, merged As String, rows As Variant, y As Single, idx As Long, rowText As String
    For i = 1 To n
        Set obj = boxes(i)
        raw = obj.TextFrame.TextRange.Text
        If Len(Trim$(Replace(raw, vbCr, ""))) > 0 Then
            If op = "jtMerge" Or InStr(raw, vbCr) > 0 Then
                Require obj.Rotation = 0, "拆合前请将文本框角度归零。"
                src.Add obj
                If Len(merged) > 0 Then merged = merged & vbCr
                merged = merged & raw
            End If
        End If
    Next
    If op = "jtMerge" Then
        Require src.Count >= 2, "请至少选中两个有内容的文本框。"
        msg = "按从上到下、同高从左到右的顺序合并 " & src.Count & " 个文本框，使用首框样式。"
    Else
        Require src.Count > 0, "未找到多段文本框。按 Enter 分段，Shift+Enter 不拆分。"
        msg = "将 " & src.Count & " 个多段文本框按段落拆分。"
    End If
    If MsgBox(msg & vbCrLf & "原框会隐藏并保存在文稿中，可在选择窗格重新显示。继续吗？", vbOKCancel, "Juary") <> vbOK Then Exit Sub
    Application.StartNewUndoEntry
    textBusy = True
    On Error GoTo failed
    For Each obj In src
        y = obj.Top
        raw = obj.TextFrame.TextRange.Text
        rows = Split(raw, vbCr)
        cnt = UBound(rows)
        If op = "jtMerge" Then cnt = 0
        idx = 1
        For j = 0 To cnt
            rowText = rows(j)
            If op = "jtMerge" Or Len(Trim$(rowText)) > 0 Then
                Set dup = obj.Duplicate.Item(1)
                made.Add dup
                dup.TextFrame2.AutoSize = msoAutoSizeNone
                With dup.TextFrame.TextRange
                    If op = "jtMerge" Then
                        .Text = merged
                    Else
                        If idx + Len(rowText) <= Len(raw) Then .Characters(idx + Len(rowText), Len(raw) - idx - Len(rowText) + 1).Delete
                        If idx > 1 Then .Characters(1, idx - 1).Delete
                    End If
                End With
                If op = "jtSplit" Then Require dup.TextFrame.TextRange.Text = rowText, "无法完整保留段落，已取消。"
                dup.TextFrame2.WordWrap = msoTrue
                dup.Width = obj.Width
                dup.TextFrame2.AutoSize = msoAutoSizeShapeToFitText
                dup.Left = obj.Left
                dup.Top = y
                CheckBoxBounds dup
                y = dup.Top + dup.Height
            End If
            idx = idx + Len(rowText) + 1
        Next
        If op = "jtMerge" Then Exit For
    Next
    Require made.Count > 0, "没有可拆分的内容。"
    For Each obj In src
        obj.Visible = msoFalse
    Next
    ReDim generatedState(1 To made.Count)
    For i = 1 To made.Count
        Set dup = made(i)
        ReadBox dup, generatedState(i)
    Next
    Set originals = src
    Set generated = made
    countSaved = 0
    layerOrder = ""
    textBusy = False
    Set previousIds = Nothing
    automaticId = 0
    StatusText "已生成 " & made.Count & " 个文本框"
    Exit Sub
failed:
    reason = Err.Description
    On Error Resume Next
    For Each obj In src
        Err.Clear
        obj.Visible = msoTrue
        If Err.Number <> 0 Then reason = reason & vbCrLf & "请在选择窗格检查原框。"
    Next
    For Each dup In made
        Err.Clear
        dup.Delete
        If Err.Number <> 0 Then reason = reason & vbCrLf & "有副本未清理。"
    Next
    textBusy = False
    On Error GoTo 0
    Err.Raise vbObjectError + 511, "Juary", reason
End Sub

Private Sub AddGuides(ByVal lines As Object, ByVal axis As Long, ByVal extent As Double, ByRef coords() As Double, ByRef n As Long, ByRef repeated As Boolean)
    Dim g As Object, i As Long, p As Double
    For Each g In lines
        If g.Orientation = axis Then
            p = g.Position
            If p >= 0 And p <= extent Then
                For i = 1 To n
                    If Abs(coords(i) - p) < 0.01 Then
                        repeated = True
                        GoTo nextGuide
                    End If
                Next
                n = n + 1
                ReDim Preserve coords(1 To n)
                i = n
                Do While i > 1
                    If coords(i - 1) < p Then Exit Do
                    coords(i) = coords(i - 1)
                    i = i - 1
                Loop
                coords(i) = p
            End If
        End If
nextGuide:
    Next
End Sub

Private Function GuideChoice(ByVal pg As Slide, ByVal axis As Long, ByVal pair As Boolean, ByRef lo As Double, ByRef hi As Double) As Boolean
    Dim coords() As Double, extent As Double, n As Long, repeated As Boolean
    Dim i As Long, k As Long, prompt As String, answer As String, countOptions As Long
    Dim masterObj As Object, masterLines As Object, axisName As String
    If axis = ppVerticalGuide Then
        extent = doc.PageSetup.SlideWidth
        axisName = "竖向参考线（距左边）"
    Else
        extent = doc.PageSetup.SlideHeight
        axisName = "横向参考线（距顶边）"
    End If
    AddGuides doc.Guides, axis, extent, coords, n, repeated
    AddGuides pg.CustomLayout.Guides, axis, extent, coords, n, repeated
    Set masterObj = pg.Master
    On Error Resume Next
    Set masterLines = masterObj.Guides
    On Error GoTo 0
    If Not (masterLines Is Nothing) Then AddGuides masterLines, axis, extent, coords, n, repeated
    countOptions = n
    If pair Then countOptions = n - 1
    Require countOptions > 0, axisName & "数量不足，请在视图中添加参考线。重合线只计一次。"
    k = 1
    If countOptions > 1 Or repeated Then
        prompt = axisName & "，单位 mm。请输入" & IIf(pair, "区间", "参考线") & "编号。" & vbCrLf
        If repeated Then prompt = prompt & "已合并重合参考线。" & vbCrLf
        For i = 1 To countOptions
            prompt = prompt & i & ".  " & Format(coords(i) * 25.4 / 72, "0.0")
            If pair Then prompt = prompt & " - " & Format(coords(i + 1) * 25.4 / 72, "0.0")
            prompt = prompt & vbCrLf
            If Len(prompt) > 850 Then Exit For
        Next
        answer = Trim$(InputBox(prompt, "参考线布局", "1"))
        If answer = "" Then Exit Function
        Require Not (answer Like "*[!0-9]*"), "请输入有效编号。"
        k = CLng(answer)
        Require k >= 1 And k <= countOptions, "编号超出范围。"
    End If
    lo = coords(k)
    If pair Then hi = coords(k + 1)
    GuideChoice = True
End Function

Public Sub JTGuide(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, targets As ShapeRange, items() As Shape, obj As Shape
    Dim a() As Frame, b() As Frame, op As String, axis As Long, pair As Boolean
    Dim lo As Double, hi As Double, n As Long, i As Long
    JTCheckPage
    Set pg = CurrentSlide()
    Set targets = SelectedObjects(pg)
    Set doc = ActivePresentation
    pageId = pg.SlideID
    op = control.Id
    Select Case op
        Case "jtGL", "jtGCX", "jtGR", "jtGW": axis = ppVerticalGuide
        Case "jtGT", "jtGCY", "jtGB", "jtGH": axis = ppHorizontalGuide
        Case Else: Exit Sub
    End Select
    pair = (op = "jtGW" Or op = "jtGH")
    If Not GuideChoice(pg, axis, pair, lo, hi) Then Exit Sub
    ReDim items(1 To targets.Count), a(1 To targets.Count), b(1 To targets.Count)
    For Each obj In targets
        Require obj.Id <> refId, "请先解除手动基准。"
        i = n + 1
        Capture obj, a(i)
        Capture obj, b(i)
        If pair And obj.Type <> msoPicture Then Require obj.TextFrame2.AutoSize = msoAutoSizeNone, "请先关闭文本框自动调整。"
        With b(i)
            Select Case op
                Case "jtGL": .x = lo
                Case "jtGR": .x = lo - .w
                Case "jtGCX": .x = lo - .w / 2
                Case "jtGT": .y = lo
                Case "jtGB": .y = lo - .h
                Case "jtGCY": .y = lo - .h / 2
                Case "jtGW"
                    .x = lo: .w = hi - lo
                    If obj.Type = msoPicture Then .h = CDbl(.w) * a(i).h / a(i).w
                Case "jtGH"
                    .y = lo: .h = hi - lo
                    If obj.Type = msoPicture Then .w = CDbl(.h) * a(i).w / a(i).h
            End Select
            Require .x >= -0.001 And .y >= -0.001 And .x + .w <= doc.PageSetup.SlideWidth + 0.001 And _
                .y + .h <= doc.PageSetup.SlideHeight + 0.001, .title & " 将越界，整批取消。"
        End With
        If Not Matches(obj, b(i)) Then
            n = i
            Set items(n) = obj
        End If
    Next
    Require n > 0, "对象已在目标位置。"
    ExecuteBatch items, a, b, n
    ReDim oldFrames(1 To n), newFrames(1 To n)
    For i = 1 To n
        oldFrames(i) = a(i)
        newFrames(i) = b(i)
    Next
    ClearTextCopies
    layerOrder = ""
    countSaved = n
    Exit Sub
failed:
    MsgBox Err.Description, vbInformation, "Juary"
End Sub

Private Sub ClearPasteBatch()
    Set pasteItems = Nothing
    Set pastePages = Nothing
    Set batchOwner = Nothing
    Erase pasteFrames
End Sub

Private Sub RememberObjects()
    Dim pg As Slide, targets As ShapeRange, obj As Shape, i As Long, j As Long
    Set pg = CurrentSlide()
    Set targets = SelectedObjects(pg, True)
    Set copyOwner = Nothing
    copyCount = targets.Count
    ReDim copyFrames(1 To copyCount)
    For Each obj In targets
        i = i + 1
        j = i
        Do While j > 1
            If copyFrames(j - 1).depth < obj.ZOrderPosition Then Exit Do
            copyFrames(j) = copyFrames(j - 1)
            j = j - 1
        Loop
        Capture obj, copyFrames(j)
    Next
    targets.Copy
    copySeq = GetClipboardSequenceNumber()
    Require copySeq <> 0, "剪贴板暂不可用，请重新复制。"
    Set copyOwner = ActivePresentation
    StatusText "已复制 " & copyCount & " 个对象"
End Sub

Private Sub UndoPasteBatch()
    Dim i As Long, obj As Shape, pg As Slide, remembered As Shape
    Require Not (pasteItems Is Nothing), "没有可撤回的原位粘贴。"
    Require (batchOwner Is ActivePresentation), "请回到原位粘贴的文稿。"
    For i = 1 To pasteItems.Count
        Set pg = batchOwner.Slides.FindBySlideID(CLng(pastePages(i)))
        Set obj = Lookup(pg, pasteFrames(i).sid)
        Require Not (obj Is Nothing), "有副本已删除，取消撤回。"
        Set remembered = pasteItems(i)
        Require (obj Is remembered), "对象身份已变化，取消撤回。"
        Require Matches(obj, pasteFrames(i)), "副本已改变，取消撤回。"
    Next
    If MsgBox("将删除上次原位粘贴的 " & pasteItems.Count & " 个副本，包括后续样式修改。继续吗？", vbOKCancel, "Juary") <> vbOK Then Exit Sub
    Application.StartNewUndoEntry
    For i = pasteItems.Count To 1 Step -1
        pasteItems(i).Delete
    Next
    ClearPasteBatch
    StatusText "已撤回原位粘贴"
End Sub

Private Sub PasteToPages()
    Dim pages As New Collection, made As New Collection, pageKeys As New Collection
    Dim pg As Slide, groupPaste As ShapeRange, obj As Shape, sorted() As Shape
    Dim i As Long, j As Long, k As Long, reason As String, missed As Long
    Dim state() As Frame
    Require (copyOwner Is ActivePresentation), "请先在本文稿内使用原位复制。"
    If ActiveWindow.Selection.Type = ppSelectionSlides Then
        For Each pg In ActiveWindow.Selection.SlideRange
            pages.Add pg
        Next
    Else
        Set pg = CurrentSlide()
        pages.Add pg
    End If
    Require pages.Count > 0, "请先选择目标页。"
    If pages.Count > 1 Then
        If MsgBox("将向选中的 " & pages.Count & " 页各粘贴 " & copyCount & " 个对象，包含选区中的源页。继续吗？", vbOKCancel, "Juary") <> vbOK Then Exit Sub
    End If
    ReDim state(1 To pages.Count * copyCount)
    ReDim sorted(1 To copyCount)
    Application.StartNewUndoEntry
    On Error GoTo failed
    For Each pg In pages
        Require GetClipboardSequenceNumber() = copySeq, "剪贴板内容已变化，请重新原位复制。"
        Set groupPaste = pg.Shapes.Paste
        For Each obj In groupPaste
            made.Add obj
            pageKeys.Add pg.SlideID
        Next
        Require groupPaste.Count = copyCount, "粘贴对象数量不一致。"
        For i = 1 To copyCount
            Set obj = groupPaste(i)
            j = i
            Do While j > 1
                If sorted(j - 1).ZOrderPosition < obj.ZOrderPosition Then Exit Do
                Set sorted(j) = sorted(j - 1)
                j = j - 1
            Loop
            Set sorted(j) = obj
        Next
        For i = 1 To copyCount
            Set obj = sorted(i)
            With copyFrames(i)
                Require obj.Type = .kind And Abs(obj.Width - .w) < 0.05 And Abs(obj.Height - .h) < 0.05, "对象类型或尺寸已变化。"
                obj.Left = .x
                obj.Top = .y
                Require Abs(obj.Left - .x) < 0.01 And Abs(obj.Top - .y) < 0.01, "原位坐标校验失败。"
            End With
        Next
    Next
    For k = 1 To made.Count
        Set obj = made(k)
        If obj.Type = msoPicture Then
            Capture obj, state(k)
        Else
            ReadBox obj, state(k)
        End If
    Next
    On Error GoTo 0
    ReDim pasteFrames(1 To made.Count)
    For i = 1 To made.Count
        pasteFrames(i) = state(i)
    Next
    Set pasteItems = made
    Set pastePages = pageKeys
    Set batchOwner = ActivePresentation
    StatusText "已粘贴 " & made.Count & " 个对象至 " & pages.Count & " 页"
    Exit Sub
failed:
    reason = Err.Description
    On Error Resume Next
    For k = made.Count To 1 Step -1
        Err.Clear
        made(k).Delete
        If Err.Number <> 0 Then missed = missed + 1
    Next
    On Error GoTo 0
    If missed > 0 Then reason = reason & vbCrLf & "未能清理的副本数：" & missed
    Err.Raise vbObjectError + 514, "Juary", reason
End Sub

Public Sub JTClipboard(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Require Application.Windows.Count > 0, "请先打开文稿。"
    Require ActivePresentation.ReadOnly = msoFalse, "文稿为只读。"
    Select Case control.Id
        Case "jtCloneCopy": RememberObjects
        Case "jtClonePaste": PasteToPages
        Case "jtCloneUndo": UndoPasteBatch
    End Select
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "Juary"
End Sub
