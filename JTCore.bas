Attribute VB_Name = "JTCore"
Option Explicit
Private Declare PtrSafe Function GetClipboardSequenceNumber Lib "user32" () As Long
Private Type FontReport
    changed As Long
    symbols As Long
    charts As Long
    errors As Long
    firstError As String
End Type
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
    isMirror As Boolean
    mirrorAxis As Long
    flipH As Long
    flipV As Long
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

Private pinned As Boolean, tracking As Boolean, brushing As Boolean
Private stampDoc As Presentation, stampPage As Long, stamp As Frame
Private brushMode As String, brushWindow As DocumentWindow
Private gapX As Double, gapY As Double, gridCols As Long, gridMM As Double
Private seq As Long, seqDoc As Presentation
Private findings As Collection, auditDoc As Presentation, cursorIndex As Long
Private Const PTMM As Double = 2.83464566929134

Public Sub JTClose(ByVal pres As Presentation)
    If pres Is stampDoc Then
        StopBrush
        Set stampDoc = Nothing
    End If
    If pres Is auditDoc Then
        Set auditDoc = Nothing
        Set findings = Nothing
    End If
    If pres Is seqDoc Then Set seqDoc = Nothing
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
    If control.Id = "jtPos" Then
        result = "请先取样。连续刷开启时，单击目标即套用。"
        If Windows.Count > 0 Then
            If ActivePresentation Is stampDoc Then result = "样本 " & stamp.title & "  " & Format(stamp.w / PTMM, "0.0") & " × " & Format(stamp.h / PTMM, "0.0") & " mm"
        End If
        Exit Sub
    End If
    result = "未复制位置"
    If clipDoc Is Nothing Then Exit Sub
    If Windows.Count = 0 Then Exit Sub
    If ActivePresentation Is clipDoc Then result = "X " & Format(clipX * 25.4 / 72, "0.0") & "   Y " & Format(clipY * 25.4 / 72, "0.0") & " mm"
End Sub
Public Sub JTLoad(ByVal ribbon As Office.IRibbonUI)
    gapX = 3: gapY = 3: gridCols = 3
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
    ui.InvalidateControl "jtRef"
    ui.InvalidateControl "jtPaste"
End Sub

Public Sub JTReset()
    If brushing Then StopBrush
    ClearPageState
End Sub

Private Sub ClearPageState()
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
    If Not ok Then Err.Raise vbObjectError + 501, "排版工具", reason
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
    ClearPageState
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

Private Sub TrackCore(ByVal sel As Selection)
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
    MsgBox Err.Description, vbInformation, "排版工具"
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
    If f.isMirror Then
        If s.HorizontalFlip <> f.flipH Or s.VerticalFlip <> f.flipV Then Exit Function
    End If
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
    Err.Raise vbObjectError + 502, "排版工具", reason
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
            ui.InvalidateControl "jtPaste"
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
    MsgBox Err.Description, vbExclamation, "排版工具"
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
        If Not newFrames(i).isMirror And items(i).Type <> msoGroup Then ValidateObject items(i), True
        Require Matches(items(i), newFrames(i)), "对象已变化，取消恢复。"
    Next
    If newFrames(1).isMirror Then
        MirrorBatch items, newFrames, oldFrames, countSaved, newFrames(1).mirrorAxis, True
    ElseIf Len(layerOrder) > 0 Then
        Require PageOrder(pg) = layerOrder, "图层顺序或页面对象已变化，取消恢复。"
        RunLayers items, newFrames, oldFrames, countSaved
        layerOrder = ""
    Else
        ExecuteBatch items, newFrames, oldFrames, countSaved
    End If
    countSaved = 0
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "排版工具"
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
    Err.Raise vbObjectError + 503, "排版工具", reason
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
    MsgBox "请按 Alt+F10 打开选择窗格。", vbInformation, "排版工具"
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "排版工具"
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
    Err.Raise vbObjectError + 510, "排版工具", reason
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
    MsgBox Err.Description, vbInformation, "排版工具"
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
    If MsgBox("恢复将删除拆合结果，包括后续格式修改，并重新显示原文本框。继续吗？", vbOKCancel, "排版工具") <> vbOK Then Exit Sub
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
    If MsgBox(msg & vbCrLf & "原框会隐藏并保存在文稿中，可在选择窗格重新显示。继续吗？", vbOKCancel, "排版工具") <> vbOK Then Exit Sub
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
    Err.Raise vbObjectError + 511, "排版工具", reason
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
    If MsgBox("将删除上次原位粘贴的 " & pasteItems.Count & " 个副本，包括后续样式修改。继续吗？", vbOKCancel, "排版工具") <> vbOK Then Exit Sub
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
        If MsgBox("将向选中的 " & pages.Count & " 页各粘贴 " & copyCount & " 个对象，包含选区中的源页。继续吗？", vbOKCancel, "排版工具") <> vbOK Then Exit Sub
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
    Err.Raise vbObjectError + 514, "排版工具", reason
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
    MsgBox Err.Description, vbExclamation, "排版工具"
End Sub

Private Function IsIconFace(ByVal face As String) As Boolean
    Select Case LCase$(Trim$(face))
        Case "symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "marlett", _
             "segoe mdl2 assets", "segoe fluent icons", "segoe ui emoji", "segoe ui symbol", "cambria math"
            IsIconFace = True
        Case Else
            IsIconFace = LCase$(face) Like "font awesome*"
    End Select
End Function

Private Sub FontIssue(ByRef report As FontReport, ByVal whereAt As String, ByVal reason As String)
    report.errors = report.errors + 1
    If report.errors = 1 Then report.firstError = whereAt & " " & reason
End Sub

Private Sub SetRunFonts(ByVal piece As Object, ByRef report As FontReport, ByVal whereAt As String)
    On Error GoTo failed
    Dim latin As String, east As String
    With piece.Font
        latin = .NameAscii
        east = .NameFarEast
        If IsIconFace(latin) Or IsIconFace(.Name) Then
            report.symbols = report.symbols + 1
            Exit Sub
        End If
        If LCase$(latin) = "arial" And (east = "微软雅黑" Or LCase$(east) = "microsoft yahei") Then Exit Sub
        .NameAscii = "Arial"
        .NameFarEast = "微软雅黑"
    End With
    report.changed = report.changed + 1
    Exit Sub
failed:
    FontIssue report, whereAt, Err.Description
End Sub

Private Sub SetRangeFonts(ByVal contents As Object, ByRef report As FontReport, ByVal whereAt As String)
    On Error GoTo failed
    Dim i As Long, piece As Object
    If contents.Length = 0 Then Exit Sub
    For i = contents.Runs.Count To 1 Step -1
        Set piece = contents.Runs(i, 1)
        SetRunFonts piece, report, whereAt
    Next
    Exit Sub
failed:
    FontIssue report, whereAt, Err.Description
End Sub

Private Sub FontCell(ByVal tbl As Object, ByVal r As Long, ByVal c As Long, ByRef report As FontReport, ByVal whereAt As String)
    On Error GoTo failed
    Dim cellObj As Shape
    Set cellObj = tbl.Cell(r, c).Shape
    If cellObj.TextFrame2.HasText = msoTrue Then SetRangeFonts cellObj.TextFrame2.TextRange, report, whereAt
    Exit Sub
failed:
    FontIssue report, whereAt & " (" & r & "," & c & ")", Err.Description
End Sub

Private Sub FontShape(ByVal obj As Shape, ByRef report As FontReport, ByVal pageNo As Long)
    On Error GoTo failed
    Dim r As Long, c As Long, i As Long, child As Shape, node As Object, whereAt As String
    whereAt = "第 " & pageNo & " 页 " & obj.Name
    If obj.Type = msoGroup Then
        For i = 1 To obj.GroupItems.Count
            Set child = obj.GroupItems(i)
            FontShape child, report, pageNo
        Next
    ElseIf obj.HasTable = msoTrue Then
        For r = 1 To obj.Table.Rows.Count
            For c = 1 To obj.Table.Columns.Count
                FontCell obj.Table, r, c, report, whereAt
            Next
        Next
    ElseIf obj.HasSmartArt = msoTrue Then
        For Each node In obj.SmartArt.AllNodes
            SetRangeFonts node.TextFrame2.TextRange, report, whereAt
        Next
    ElseIf obj.HasChart = msoTrue Then
        report.charts = report.charts + 1
    ElseIf obj.HasTextFrame = msoTrue Then
        If obj.TextFrame2.HasText = msoTrue Then SetRangeFonts obj.TextFrame2.TextRange, report, whereAt
    End If
    Exit Sub
failed:
    FontIssue report, whereAt, Err.Description
End Sub

Public Sub JTAllFonts(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pres As Presentation, pg As Slide, obj As Shape, report As FontReport, msg As String
    Require Application.Windows.Count > 0, "请先打开文稿。"
    Set pres = ActivePresentation
    Require pres.ReadOnly = msoFalse, "文稿为只读。"
    msg = pres.Name & "  ·  共 " & pres.Slides.Count & " 页（含隐藏页）" & vbCrLf & _
        "中文使用微软雅黑，英文和数字使用 Arial。保留字号和样式，换行可能变化。" & vbCrLf & _
        "不处理母版、备注、图表内部或图片中的文字。继续吗？"
    If MsgBox(msg, vbOKCancel + vbDefaultButton2, "统一全文字体") <> vbOK Then Exit Sub
    Application.StartNewUndoEntry
    For Each pg In pres.Slides
        For Each obj In pg.Shapes
            FontShape obj, report, pg.SlideIndex
        Next
    Next
    msg = "已遍历 " & pres.Slides.Count & " 页，更新 " & report.changed & " 个文字片段。"
    If report.symbols > 0 Then msg = msg & vbCrLf & "保留符号字体片段 " & report.symbols & " 个。"
    If report.charts > 0 Then msg = msg & vbCrLf & "跳过图表 " & report.charts & " 个。"
    If report.errors > 0 Then msg = msg & vbCrLf & "异常 " & report.errors & " 处，首处：" & report.firstError
    MsgBox msg & vbCrLf & "请检查换行和溢出。需要撤销时请立即按 Ctrl+Z。", vbInformation, "排版工具"
    Exit Sub
failed:
    MsgBox Err.Description & vbCrLf & "如已发生修改，请检查并按需使用 Ctrl+Z。", vbExclamation, "排版工具"
End Sub

Private Function CanQuickGroup(ByVal obj As Shape) As Boolean
    If obj.Visible <> msoTrue Then Exit Function
    If obj.Type = msoPlaceholder Then Exit Function
    If obj.HasTable = msoTrue Then Exit Function
    Select Case obj.Type
        Case msoAutoShape, msoTextBox, msoPicture, msoLinkedPicture, msoGroup, _
             msoFreeform, msoLine, msoTextEffect, msoChart, msoSmartArt, msoGraphic, msoLinkedGraphic
            CanQuickGroup = True
    End Select
End Function

Public Sub JTQuickGroup(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, selected As ShapeRange, obj As Shape, targets As ShapeRange
    Dim combined As Shape, parts As ShapeRange, indices As Variant
    Dim n As Long, skipped As Long, splitMode As Boolean, eligible As Boolean
    Dim info As String, reason As String, i As Long, picked() As Long
    Set pg = CurrentSlide()
    splitMode = control.Id = "jtQuickUngroup"
    With ActiveWindow.Selection
        Require .Type = ppSelectionShapes, "请先在画布上选中对象。"
        Require .HasChildShapeRange = msoFalse, "请先退出组合内部编辑，再选中外层对象。"
        Set selected = .ShapeRange
    End With
    ReDim indices(1 To selected.Count)
    ReDim picked(1 To selected.Count)
    For Each obj In selected
        If splitMode Then
            eligible = (obj.Type = msoGroup And obj.Visible = msoTrue)
        Else
            eligible = CanQuickGroup(obj)
        End If
        If eligible Then
            n = n + 1
            indices(n) = obj.ZOrderPosition
            picked(n) = obj.Id
        End If
    Next
    skipped = selected.Count - n
    If splitMode Then
        Require n > 0, "选区中没有可拆开的组合，其他对象保持不变。"
    Else
        Require n >= 2, "至少需要两个可组合对象。表格、占位符等已跳过。"
    End If
    ReDim Preserve indices(1 To n)
    For i = 1 To n
        Require pg.Shapes(CLng(indices(i))).Id = picked(i), "选区已变化，请重新选择。"
    Next
    Set targets = pg.Shapes.Range(indices)
    Require targets.Count = n, "无法确认选区，请重新选择。"
    Application.StartNewUndoEntry
    If splitMode Then
        Set parts = targets.Ungroup
        info = "已拆开 " & n & " 个组合"
    Else
        Set combined = targets.Group
        info = "已组合 " & n & " 个对象"
    End If
    JTReset
    On Error Resume Next
    Err.Clear
    If splitMode Then
        parts.Select msoTrue
    Else
        combined.Select msoTrue
    End If
    If Err.Number <> 0 Then info = info & "，请重新点选结果"
    If skipped > 0 Then info = info & "，跳过 " & skipped & " 个"
    StatusText info
    Exit Sub
failed:
    reason = Err.Description
    MsgBox reason & vbCrLf & "如需撤销组合操作，请使用 Ctrl+Z。", vbInformation, "排版工具"
End Sub

Private Sub MirrorSnapshot(ByVal obj As Shape, ByRef f As Frame, ByVal axis As Long)
    Capture obj, f
    f.isMirror = True
    f.mirrorAxis = axis
    f.flipH = obj.HorizontalFlip
    f.flipV = obj.VerticalFlip
End Sub

Private Sub MirrorBatch(ByRef items() As Shape, ByRef prior() As Frame, ByRef result() As Frame, _
                        ByVal n As Long, ByVal axis As Long, ByVal restoring As Boolean)
    Dim i As Long, done As Long, reason As String, missed As Long
    Application.StartNewUndoEntry
    On Error GoTo failed
    For i = 1 To n
        items(i).Flip axis
        done = i
        With items(i)
            Require Abs(.Left - prior(i).x) < 0.05 And Abs(.Top - prior(i).y) < 0.05 And _
                Abs(.Width - prior(i).w) < 0.05 And Abs(.Height - prior(i).h) < 0.05, _
                .Name & " 镜像后位置或尺寸变化。"
        End With
        If restoring Then
            Require Matches(items(i), result(i)), "无法还原原始镜像状态。"
        Else
            MirrorSnapshot items(i), result(i), axis
        End If
    Next
    Exit Sub
failed:
    reason = Err.Description
    On Error Resume Next
    For i = done To 1 Step -1
        Err.Clear
        items(i).Flip axis
        If Err.Number <> 0 Then
            missed = missed + 1
        ElseIf Not Matches(items(i), prior(i)) Then
            missed = missed + 1
        End If
    Next
    On Error GoTo 0
    If missed > 0 Then reason = reason & vbCrLf & "请检查未恢复的对象数：" & missed
    Err.Raise vbObjectError + 516, "排版工具", reason
End Sub

Public Sub JTMirror(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, targets As ShapeRange, obj As Shape, items() As Shape
    Dim a() As Frame, b() As Frame, n As Long, i As Long, axis As Long
    Select Case control.Id
        Case "jtFlipH": axis = msoFlipHorizontal
        Case "jtFlipV": axis = msoFlipVertical
        Case Else: Exit Sub
    End Select
    JTCheckPage
    Set pg = CurrentSlide()
    With ActiveWindow.Selection
        Require .Type = ppSelectionShapes, "请在画布上选中图片、形状或组合。"
        Require .HasChildShapeRange = msoFalse, "请先退出组合内部编辑，选中完整组合。"
        Set targets = .ShapeRange
    End With
    ReDim items(1 To targets.Count), a(1 To targets.Count), b(1 To targets.Count)
    For Each obj In targets
        Select Case obj.Type
            Case msoPicture, msoLinkedPicture, msoAutoShape, msoFreeform, msoGroup, msoGraphic, msoLinkedGraphic, msoTextBox
                If obj.Visible = msoTrue Then
                    Require obj.Id <> refId, "选区包含手动锁定的基准，请先恢复自动基准。"
                    n = n + 1
                    Set items(n) = obj
                    MirrorSnapshot obj, a(n), axis
                End If
        End Select
    Next
    Require n > 0, "未选中可镜像对象，表格、图表和占位符会自动跳过。"
    Set doc = ActivePresentation
    pageId = pg.SlideID
    MirrorBatch items, a, b, n, axis, False
    ReDim oldFrames(1 To n), newFrames(1 To n)
    For i = 1 To n
        oldFrames(i) = a(i)
        newFrames(i) = b(i)
    Next
    ClearTextCopies
    layerOrder = ""
    countSaved = n
    StatusText "镜像 " & n & " 个，跳过 " & (targets.Count - n) & " 个"
    Exit Sub
failed:
    MsgBox Err.Description, vbInformation, "排版工具"
End Sub

' M1.4.7 - Only opt in to activating the tab, never poll Office.
Public Sub JTGetPin(ByVal control As Office.IRibbonControl, ByRef result)
    result = pinned
End Sub

Public Sub JTPin(ByVal control As Office.IRibbonControl, ByVal pressed As Boolean)
    pinned = pressed
End Sub

Private Sub StopBrush()
    brushing = False
    Set brushWindow = Nothing
    On Error Resume Next
    ui.InvalidateControl "jtRepeat"
    ui.InvalidateControl "jtPos"
End Sub

Public Sub JTTrack(ByVal sel As Selection)
    If tracking Or textBusy Then Exit Sub
    On Error GoTo failed
    tracking = True
    TrackCore sel
    If sel.Type <> ppSelectionShapes Then GoTo done
    If ActiveWindow.ViewType <> ppViewNormal Then GoTo done
    If sel.HasChildShapeRange = msoTrue Then GoTo done
    If brushing Then
        If (ActiveWindow Is brushWindow) And (ActivePresentation Is stampDoc) Then
            If sel.ShapeRange.Count = 1 Then PaintTargets brushMode
        Else
            StopBrush
        End If
    End If
    If pinned Then
        On Error GoTo pinFailed
        ui.ActivateTab "jtTab"
    End If
done:
    tracking = False
    Exit Sub
pinFailed:
    pinned = False
    On Error Resume Next
    ui.InvalidateControl "jtStatus"
    tracking = False
    MsgBox "当前 PowerPoint 无法激活排版工具，已关闭锁定。", vbInformation
    Exit Sub
failed:
    Dim why As String
    why = Err.Description
    tracking = False
    If brushing Then
        StopBrush
        MsgBox "连续刷已停止。" & why, vbExclamation
    End If
End Sub

Private Function Smaller(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then Smaller = a Else Smaller = b
End Function

Private Function Larger(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then Larger = a Else Larger = b
End Function

Private Function AskValue(ByVal prompt As String, ByRef v As Double, ByVal lo As Double, ByVal hi As Double, Optional ByVal integral As Boolean = False) As Boolean
    Dim response As String, num As Double
    response = Trim$(InputBox(prompt, "排版工具", CStr(v)))
    If response = "" Then Exit Function
    Require IsNumeric(response), "请输入数字。"
    num = CDbl(response)
    Require num >= lo And num <= hi, "允许范围 " & lo & " 到 " & hi
    If integral Then Require num = Fix(num), "请输入整数。"
    v = num
    AskValue = True
End Function

Private Function ActiveShapes() As ShapeRange
    With ActiveWindow.Selection
        Require .Type = ppSelectionShapes, "请在画布上选择对象，退出文字编辑。"
        Require .HasChildShapeRange = msoFalse, "请先退出组合内部编辑。"
        Set ActiveShapes = .ShapeRange
    End With
End Function

Private Function SolidColor(ByVal obj As Shape) As Long
    SolidColor = -1
    On Error Resume Next
    If obj.Fill.Visible = msoTrue And obj.Fill.Type = msoFillSolid Then SolidColor = obj.Fill.ForeColor.RGB
End Function

' A selection is the filter scope. Similarity and inversion search the slide.
Public Sub JTFilter(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, obj As Shape, src As Shape, chosen As New Collection
    Dim idx() As Variant, n As Long, i As Long, take As Boolean, op As String, colorKey As Long
    StopBrush
    Set pg = CurrentSlide()
    op = control.Id
    If ActiveWindow.Selection.Type = ppSelectionShapes Then
        For Each obj In ActiveShapes()
            chosen.Add obj.Id
            Set src = obj
        Next
    End If
    If op = "jtColor" Or op = "jtSimilar" Then
        Require chosen.Count = 1, "请单选一个样本。"
        If op = "jtColor" Then
            colorKey = SolidColor(src)
            Require colorKey <> -1, "样本需要纯色填充。"
        End If
    End If
    ReDim idx(1 To pg.Shapes.Count + 1)
    For i = 1 To pg.Shapes.Count
        Set obj = pg.Shapes(i)
        If obj.Visible <> msoTrue Then GoTo skip
        Select Case op
            Case "jtInverse": take = Not ContainsId(chosen, obj.Id)
            Case "jtColor": take = SolidColor(obj) = colorKey
            Case "jtSimilar": take = Abs(obj.Width - src.Width) < 0.1 And Abs(obj.Height - src.Height) < 0.1
            Case Else
                If chosen.Count > 0 Then
                    If Not ContainsId(chosen, obj.Id) Then GoTo skip
                End If
                Select Case op
                    Case "jtPics": take = obj.Type = msoPicture Or obj.Type = msoLinkedPicture
                    Case "jtTexts": take = obj.Type = msoTextBox
                    Case "jtTables": take = obj.HasTable = msoTrue
                    Case "jtGroups": take = obj.Type = msoGroup
                    Case "jtLines": take = obj.Type = msoLine
                End Select
        End Select
        If take Then
            n = n + 1
            idx(n) = i
        End If
skip:
    Next
    If n = 0 And op = "jtInverse" Then
        ActiveWindow.Selection.Unselect
        Exit Sub
    End If
    Require n > 0, "范围内没有匹配的可见对象。"
    ReDim Preserve idx(1 To n)
    pg.Shapes.Range(idx).Select
    Exit Sub
failed:
    MsgBox Err.Description, vbInformation, "智能选择"
End Sub

Private Sub CheckFrame(ByRef f As Frame)
    With ActivePresentation.PageSetup
        Require f.w > 0 And f.h > 0 And f.x >= -0.02 And f.y >= -0.02 And f.x + f.w <= .SlideWidth + 0.02 And f.y + f.h <= .SlideHeight + 0.02, "超出页面或尺寸无效：" & f.title & "。请减小间距、宽度或列数。"
    End With
End Sub

Private Sub CommitFrames(ByVal pg As Slide, ByRef targets() As Shape, ByRef a() As Frame, ByRef b() As Frame, ByVal n As Long)
    Dim i As Long
    For i = 1 To n
        CheckFrame b(i)
        If targets(i).Type = msoTextBox Or targets(i).Type = msoAutoShape Then
            If Abs(b(i).w - a(i).w) + Abs(b(i).h - a(i).h) > 0.001 Then Require targets(i).TextFrame2.AutoSize = msoAutoSizeNone, "请先关闭自动调整：" & a(i).title
        End If
    Next
    ExecuteBatch targets, a, b, n
    Set doc = ActivePresentation
    pageId = pg.SlideID
    layerOrder = ""
    ClearTextCopies
    ReDim oldFrames(1 To n), newFrames(1 To n)
    For i = 1 To n
        oldFrames(i) = a(i)
        newFrames(i) = b(i)
    Next
    countSaved = n
End Sub

Private Function LayoutTargets(ByRef targets() As Shape, ByVal mode As String) As Long
    Dim sr As ShapeRange, obj As Shape, prior As Shape, i As Long, n As Long, inOrder As Boolean
    Set sr = ActiveShapes()
    ReDim targets(1 To sr.Count)
    For Each obj In sr
        If obj.Visible <> msoTrue Then GoTo skip
        If obj.Type <> msoGroup Then ValidateObject obj
        Require obj.Rotation = 0 And obj.Id <> refId, "请先解除手动基准并将旋转角度归零。"
        n = n + 1
        i = n
        Do While i > 1
            Set prior = targets(i - 1)
            Select Case mode
                Case "X": inOrder = prior.Left <= obj.Left
                Case "Y": inOrder = prior.Top <= obj.Top
                Case Else
                    inOrder = prior.Top < obj.Top
                    If Abs(prior.Top - obj.Top) < 0.1 Then inOrder = prior.Left <= obj.Left
            End Select
            If inOrder Then Exit Do
            Set targets(i) = prior
            i = i - 1
        Loop
        Set targets(i) = obj
skip:
    Next
    Require n > 0, "请选中可见对象。"
    LayoutTargets = n
End Function

Public Sub JTLayout(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, items() As Shape, a() As Frame, b() As Frame, n As Long, i As Long
    Dim mode As String, dx As Double, dy As Double, cols As Double, mm As Double
    Dim colWidth() As Double, columnNo As Long
    Dim x0 As Double, y0 As Double, xx As Double, yy As Double, rowH As Double, span As Double
    StopBrush
    JTCheckPage
    Set pg = CurrentSlide()
    Select Case control.Id
        Case "jtGapX", "jtZeroX": mode = "X"
        Case "jtGapY", "jtZeroY": mode = "Y"
        Case "jtGrid": mode = "G"
    End Select
    n = LayoutTargets(items, mode)
    Require n >= 2, "请至少选择两个对象。"
    ReDim a(1 To n), b(1 To n)
    x0 = items(1).Left: y0 = items(1).Top
    For i = 1 To n
        Capture items(i), a(i)
        b(i) = a(i)
        x0 = Smaller(x0, a(i).x): y0 = Smaller(y0, a(i).y)
    Next
    dx = gapX: dy = gapY
    If mode = "G" Then
        cols = Smaller(gridCols, n): mm = gridMM
        If Not AskValue("每行列数（最后一行靠左）", cols, 1, n, True) Then Exit Sub
        If Not AskValue("统一宽度 mm，0 保留原尺寸", mm, 0, 1400) Then Exit Sub
    End If
    If control.Id = "jtZeroX" Then
        dx = 0
    ElseIf mode <> "Y" Then
        If Not AskValue("水平净间距 mm", dx, 0, 1400) Then Exit Sub
    End If
    If control.Id = "jtZeroY" Then
        dy = 0
    ElseIf mode <> "X" Then
        If Not AskValue("垂直净间距 mm", dy, 0, 1400) Then Exit Sub
    End If
    If mode = "G" Then
        ReDim colWidth(0 To CLng(cols) - 1)
        For i = 1 To n
            columnNo = (i - 1) Mod CLng(cols)
            If mm > 0 Then
                b(i).w = mm * PTMM
                b(i).h = b(i).w * a(i).h / a(i).w
            End If
            colWidth(columnNo) = Larger(colWidth(columnNo), b(i).w)
        Next
    End If
    xx = x0: yy = y0
    For i = 1 To n
        If mode = "G" Then
            columnNo = (i - 1) Mod CLng(cols)
            If i > 1 And columnNo = 0 Then
                yy = yy + rowH + dy * PTMM
                xx = x0: rowH = 0
            End If
            b(i).x = xx: b(i).y = yy
            rowH = Larger(rowH, b(i).h)
            span = Larger(span, xx + b(i).w - x0)
            xx = xx + colWidth(columnNo) + dx * PTMM
        ElseIf i > 1 Then
            If mode = "X" Then b(i).x = b(i - 1).x + b(i - 1).w + dx * PTMM
            If mode = "Y" Then b(i).y = b(i - 1).y + b(i - 1).h + dy * PTMM
        End If
        CheckFrame b(i)
    Next
    If mode = "G" Then
        If MsgBox(n & " 个对象，" & ((n - 1) \ CLng(cols) + 1) & " 行 × " & cols & " 列" & vbCrLf & "占用 " & Format(span / PTMM, "0.0") & " × " & Format((yy + rowH - y0) / PTMM, "0.0") & " mm。按上到下、同高从左到右排列，确认应用？", vbOKCancel, "矩阵预览") <> vbOK Then Exit Sub
    End If
    CommitFrames pg, items, a, b, n
    If control.Id <> "jtZeroX" Then gapX = dx
    If control.Id <> "jtZeroY" Then gapY = dy
    If mode = "G" Then gridCols = CLng(cols): gridMM = mm
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "间距与矩阵"
End Sub

' M1.4.9 - the template follows one presentation, not the system clipboard.
Public Sub JTBrushLabel(ByVal control As Office.IRibbonControl, ByRef result)
    If brushing Then result = "连刷中" Else result = "跨页刷"
End Sub

Public Sub JTBrushState(ByVal control As Office.IRibbonControl, ByRef result)
    result = brushing
End Sub

Public Sub JTRepeat(ByVal control As Office.IRibbonControl, ByVal pressed As Boolean)
    On Error GoTo failed
    Dim choice As Double
    StopBrush
    If Not pressed Then Exit Sub
    Require (ActivePresentation Is stampDoc), "请先在本文稿中取样。"
    choice = 1
    If Not AskValue("单击一个对象即套用。再次点击连续刷停止。" & vbCrLf & "1 位置   2 尺寸   3 位置和尺寸   4 样式   5 图片居中裁满", choice, 1, 5, True) Then Exit Sub
    brushMode = Choose(CLng(choice), "jtUseXY", "jtUseSize", "jtUseBoth", "jtUseStyle", "jtUseCrop")
    Set brushWindow = ActiveWindow
    brushing = True
    ui.InvalidateControl "jtRepeat"
    ui.InvalidateControl "jtPos"
    Exit Sub
failed:
    MsgBox Err.Description, vbInformation, "连续刷"
End Sub

Public Sub JTBrush(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, sr As ShapeRange
    StopBrush
    Set pg = CurrentSlide()
    If control.Id = "jtSample" Then
        Set sr = ActiveShapes()
        Require sr.Count = 1, "请选择一个样本。"
        If sr(1).Type <> msoGroup Then ValidateObject sr(1)
        Require sr(1).Rotation = 0, "样本请先归零角度。"
        Capture sr(1), stamp
        Set stampDoc = ActivePresentation
        stampPage = pg.SlideID
        StatusText "已取样：" & stamp.title
    Else
        PaintTargets control.Id
    End If
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "跨页刷"
End Sub

Private Sub FillPhoto(ByVal obj As Shape, ByRef box As Frame)
    Dim ratio As Double, pw As Double, ph As Double
    obj.LockAspectRatio = msoFalse
    With obj.PictureFormat.Crop
        pw = .PictureWidth: ph = .PictureHeight
        ratio = Larger(box.w / pw, box.h / ph)
        .ShapeWidth = box.w: .ShapeHeight = box.h
        .PictureWidth = pw * ratio: .PictureHeight = ph * ratio
        .PictureOffsetX = 0: .PictureOffsetY = 0
    End With
    obj.Left = box.x: obj.Top = box.y
    Require Abs(obj.Width - box.w) + Abs(obj.Height - box.h) < 0.05, "图片裁剪尺寸校验失败。"
End Sub

Private Sub PaintTargets(ByVal op As String)
    Dim items() As Shape, a() As Frame, b() As Frame, n As Long, pg As Slide, src As Shape
    Dim i As Long, ratio As Double, why As String
    JTCheckPage
    Set pg = CurrentSlide()
    Require (ActivePresentation Is stampDoc), "请在同一文稿中取样后再套用。"
    n = LayoutTargets(items, "G")
    ReDim a(1 To n), b(1 To n)
    For i = 1 To n
        If pg.SlideID = stampPage And items(i).Id = stamp.sid Then
            If n = 1 Then Exit Sub
            Require False, "请从目标中移除样本。"
        End If
        Capture items(i), a(i)
        b(i) = a(i)
        If op = "jtUseCrop" Then Require a(i).kind = msoPicture, "裁满仅支持嵌入图片。"
        If op = "jtUseXY" Or op = "jtUseBoth" Or op = "jtUseCrop" Then
            b(i).x = stamp.x: b(i).y = stamp.y
        End If
        If op = "jtUseSize" Or op = "jtUseBoth" Then
            b(i).w = stamp.w: b(i).h = stamp.h
            If a(i).kind = msoPicture Or a(i).kind = msoGroup Then
                ratio = Smaller(stamp.w / a(i).w, stamp.h / a(i).h)
                b(i).w = a(i).w * ratio: b(i).h = a(i).h * ratio
                If op = "jtUseBoth" Then
                    b(i).x = stamp.x + (stamp.w - b(i).w) / 2
                    b(i).y = stamp.y + (stamp.h - b(i).h) / 2
                End If
            End If
        End If
    Next
    If n > 1 And op <> "jtUseStyle" And op <> "jtUseSize" Then
        If MsgBox("这会让 " & n & " 个对象重叠在同一位置。继续？", vbOKCancel, "跨页刷") <> vbOK Then Exit Sub
    End If
    If op = "jtUseStyle" Then
        Set src = Lookup(stampDoc.Slides.FindBySlideID(stampPage), stamp.sid)
        Require Not (src Is Nothing), "样本已删除，请重新取样。"
        Application.StartNewUndoEntry
        countSaved = 0: ClearTextCopies
        src.PickUp
        On Error GoTo styleFailed
        For i = 1 To n
            items(i).Apply
        Next
    ElseIf op = "jtUseCrop" Then
        CheckFrame stamp
        Application.StartNewUndoEntry
        On Error GoTo cropFailed
        For i = 1 To n
            FillPhoto items(i), stamp
            items(i).LockAspectRatio = a(i).locked
        Next
        countSaved = 0: ClearTextCopies
    Else
        CommitFrames pg, items, a, b, n
    End If
    Exit Sub
styleFailed:
    Err.Raise vbObjectError + 511, , "样式应用不完整，可立即 Ctrl+Z。 " & Err.Description
cropFailed:
    why = Err.Description
    For i = i To 1 Step -1
        If Not RollBackOne(items(i), a(i)) Then why = why & " 请立即 Ctrl+Z。"
    Next
    Err.Raise vbObjectError + 512, , why
End Sub

' M1.5 - stage a new embedded picture before removing its predecessor.
Public Sub JTReplace(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, sr As ShapeRange, src As Shape, fresh As Shape, box As Frame
    Dim path As String, ratio As Double, why As String
    StopBrush
    JTCheckPage
    Set pg = CurrentSlide()
    Set sr = ActiveShapes()
    Require sr.Count = 1 And sr(1).Type = msoPicture, "请单选一张嵌入图片。"
    Set src = sr(1)
    ValidateObject src
    Require src.Id <> refId, "请先解除手动基准。"
    Capture src, box
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "选择替换图片"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "图片", "*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff"
        If .Show <> -1 Then Exit Sub
        path = .SelectedItems(1)
    End With
    If MsgBox("替换将新建图片并移除原图，动画、链接和特殊效果可能丢失。继续？", vbOKCancel, "原位换图") <> vbOK Then Exit Sub
    Application.StartNewUndoEntry
    Set fresh = pg.Shapes.AddPicture(path, msoFalse, msoTrue, box.x, box.y, -1, -1)
    Select Case control.Id
        Case "jtPhotoFill"
            FillPhoto fresh, box
        Case "jtPhotoFit"
            ratio = Smaller(box.w / fresh.Width, box.h / fresh.Height)
            fresh.LockAspectRatio = msoTrue
            fresh.Width = fresh.Width * ratio
            fresh.Left = box.x + (box.w - fresh.Width) / 2
            fresh.Top = box.y + (box.h - fresh.Height) / 2
        Case "jtPhotoExact"
            fresh.LockAspectRatio = msoFalse
            fresh.Width = box.w: fresh.Height = box.h
            fresh.Left = box.x: fresh.Top = box.y
        Case Else
            Require False, "未知换图模式。"
    End Select
    fresh.LockAspectRatio = box.locked
    MoveDepth fresh, box.depth + 1
    src.Delete
    On Error Resume Next
    fresh.Name = box.title
    JTReset
    fresh.Select
    Exit Sub
failed:
    why = Err.Description
    On Error Resume Next
    If Not (fresh Is Nothing) Then fresh.Delete
    MsgBox why, vbExclamation, "原位换图"
End Sub

' M1.6 - annotation shapes stay editable after the add-in is unloaded.
Private Function MarkShape(ByVal pg As Slide, ByVal made As Collection, ByVal kind As Long, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal ink As Long, Optional ByVal body As String = "") As Shape
    Dim obj As Shape
    x = Larger(0, Smaller(x, ActivePresentation.PageSetup.SlideWidth - w))
    y = Larger(0, Smaller(y, ActivePresentation.PageSetup.SlideHeight - h))
    Set obj = pg.Shapes.AddShape(kind, x, y, w, h)
    made.Add obj
    If Len(body) = 0 Then
        obj.Fill.Visible = msoFalse
        obj.Line.Visible = msoTrue
        obj.Line.ForeColor.RGB = ink
        obj.Line.Weight = 2
    Else
        obj.Line.Visible = msoFalse
        obj.Fill.Solid
        obj.Fill.ForeColor.RGB = ink
        With obj.TextFrame2
            .AutoSize = msoAutoSizeTextToFitShape
            .MarginLeft = 1: .MarginRight = 1: .MarginTop = 0: .MarginBottom = 0
            .VerticalAnchor = msoAnchorMiddle
            .WordWrap = msoFalse
            .TextRange.Text = body
            .TextRange.ParagraphFormat.Alignment = msoAlignCenter
            With .TextRange.Font
                .Name = "Arial": .NameFarEast = "微软雅黑"
                .Size = 12: .Bold = msoTrue
                .Fill.ForeColor.RGB = RGB(255, 255, 255)
            End With
        End With
    End If
    Set MarkShape = obj
End Function

Private Sub MarkLine(ByVal pg As Slide, ByVal made As Collection, ByVal x As Double, ByVal y As Double, ByVal u As Double, ByVal v As Double, ByVal ink As Long, ByVal both As Boolean)
    Dim obj As Shape
    Set obj = pg.Shapes.AddLine(x, y, u, v)
    made.Add obj
    With obj.Line
        .ForeColor.RGB = ink
        .Weight = 1.5
        .EndArrowheadStyle = msoArrowheadTriangle
        If both Then .BeginArrowheadStyle = msoArrowheadTriangle
    End With
End Sub

Public Sub JTMark(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, sr As ShapeRange, obj As Shape, tmp As Shape, made As New Collection
    Dim i As Long, j As Long, ordered() As Shape, n As Long, ink As Long, op As String
    Dim xx As Double, yy As Double, w As Double, h As Double, sw As Double, sh As Double
    Dim valMM As Double, body As String, startAt As Double, why As String, tagW As Double
    StopBrush
    Set pg = CurrentSlide()
    op = control.Id
    If Not (ActivePresentation Is seqDoc) Then
        Set seqDoc = ActivePresentation
        seq = 1
    End If
    If op = "jtStart" Then
        startAt = seq
        If AskValue("下一个编号，输入 1 即重置", startAt, 1, 9999, True) Then seq = CLng(startAt)
        Exit Sub
    End If
    Set sr = ActiveShapes()
    ReDim ordered(1 To sr.Count)
    For Each obj In sr
        If obj.Visible = msoTrue Then
            n = n + 1: j = n
            Do While j > 1
                If ordered(j - 1).Top < obj.Top Then Exit Do
                If ordered(j - 1).Top = obj.Top And ordered(j - 1).Left <= obj.Left Then Exit Do
                Set ordered(j) = ordered(j - 1)
                j = j - 1
            Loop
            Set ordered(j) = obj
        End If
    Next
    Require n > 0, "请先选中要标注的可见对象。"
    If op = "jtNumber" Then Require seq + n - 1 <= 9999, "请重设起始编号，最大为 9999。"
    sw = ActivePresentation.PageSetup.SlideWidth
    sh = ActivePresentation.PageSetup.SlideHeight
    ink = RGB(198, 59, 35)
    Select Case op
        Case "jtDimW", "jtDimH"
            Require n = 1, "请单选一个对象标注尺寸。"
            If Not AskValue("输入已知实际尺寸 mm。输入 0 只标注幻灯片上的图形尺寸。", valMM, 0, 1000000) Then Exit Sub
            ink = RGB(17, 103, 130)
        Case "jtRisk", "jtVersion"
            If op = "jtVersion" Then ink = RGB(14, 112, 109)
            body = Trim$(InputBox("标签内容", "工程标注", IIf(op = "jtRisk", "风险待确认", "V1.0")))
            If Len(body) = 0 Then Exit Sub
            tagW = Smaller(sw, Larger(54, Len(body) * 13 + 14))
    End Select
    Application.StartNewUndoEntry
    For i = 1 To n
        Set obj = ordered(i)
        xx = obj.Left: yy = obj.Top: w = obj.Width: h = obj.Height
        Select Case op
            Case "jtNumber"
                Set tmp = MarkShape(pg, made, msoShapeOval, xx - 11, yy - 11, 24, 24, ink, CStr(seq + i - 1))
            Case "jtBox", "jtCircle"
                Set tmp = MarkShape(pg, made, IIf(op = "jtBox", msoShapeRectangle, msoShapeOval), xx - 4, yy - 4, w + 8, h + 8, ink)
            Case "jtLeader"
                xx = xx + w / 2: yy = yy + h / 2
                MarkLine pg, made, xx + IIf(xx < sw / 2, 65, -65), yy + IIf(yy < sh / 2, 40, -40), xx, yy, ink, False
            Case "jtDimW", "jtDimH"
                Require obj.Rotation = 0, "尺寸标注需要未旋转对象。"
                If valMM = 0 Then
                    body = "图上 " & Format(IIf(op = "jtDimW", w, h) / PTMM, "0.##") & " mm"
                Else
                    body = CStr(valMM) & " mm"
                End If
                If op = "jtDimW" Then
                    yy = IIf(yy + h + 26 <= sh, yy + h + 14, Larger(10, yy - 14))
                    MarkLine pg, made, xx, yy, xx + w, yy, ink, True
                    Set tmp = MarkShape(pg, made, msoShapeRectangle, xx + w / 2 - 48, yy - 10, 96, 20, ink, body)
                Else
                    xx = IIf(xx + w + 112 <= sw, xx + w + 10, Larger(3, xx - 10))
                    MarkLine pg, made, xx, yy, xx, yy + h, ink, True
                    Set tmp = MarkShape(pg, made, msoShapeRectangle, xx + IIf(xx + 102 < sw, 4, -100), yy + h / 2 - 10, 96, 20, ink, body)
                End If
            Case "jtRisk", "jtVersion"
                Set tmp = MarkShape(pg, made, msoShapeRoundedRectangle, xx + w - tagW, yy - 24, tagW, 22, ink, body)
        End Select
    Next
    If op = "jtNumber" Then seq = seq + n
    countSaved = 0: ClearTextCopies
    Exit Sub
failed:
    why = Err.Description
    On Error Resume Next
    For i = made.Count To 1 Step -1
        made(i).Delete
    Next
    MsgBox why, vbExclamation, "工程标注"
End Sub

' M1.7 - review only. A Flat OPC copy is used solely for source pixel counts.
Private Function MediaIndex(ByVal pres As Presentation, ByRef notice As String) As Object
    On Error GoTo failed
    Dim fs As Object, tempDir As String, path As String, xml As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    tempDir = fs.BuildPath(fs.GetSpecialFolder(2).Path, fs.GetTempName)
    fs.CreateFolder tempDir
    path = fs.BuildPath(tempDir, "audit.xml")
    pres.SaveCopyAs path, ppSaveAsXMLPresentation
    Set xml = CreateObject("MSXML2.DOMDocument.6.0")
    xml.async = False
    xml.resolveExternals = False
    xml.setProperty "ProhibitDTD", True
    xml.setProperty "SelectionNamespaces", "xmlns:pkg='http://schemas.microsoft.com/office/2006/xmlPackage' xmlns:p='http://schemas.openxmlformats.org/presentationml/2006/main' xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xmlns:rel='http://schemas.openxmlformats.org/package/2006/relationships'"
    If Not xml.Load(path) Then GoTo failed
    If xml.selectSingleNode("/pkg:package") Is Nothing Then GoTo failed
    Set MediaIndex = xml
    GoTo cleanup
failed:
    notice = "未能读取图片原始像素，已跳过分辨率检查。"
cleanup:
    On Error Resume Next
    If Len(path) > 0 Then
        If fs.FileExists(path) Then Kill path
        If fs.FileExists(path) Then notice = notice & vbCrLf & "请清理临时副本 " & path
        RmDir tempDir
    End If
End Function

Private Function MediaPart(ByVal xml As Object, ByVal part As String) As Object
    Set MediaPart = xml.selectSingleNode("/pkg:package/pkg:part[@pkg:name='" & part & "']")
End Function

Private Function PicturePPI(ByVal xml As Object, ByVal pg As Slide, ByVal obj As Shape) As Long
    On Error GoTo unavailable
    Dim slideName As String, relId As String, fileName As String, node As Object, vec As Object, img As Object
    Dim pw As Double, ph As Double
    PicturePPI = -1
    relId = MediaPart(xml, "/ppt/presentation.xml").selectSingleNode(".//p:sldId[@id='" & pg.SlideID & "']/@r:id").Text
    slideName = MediaPart(xml, "/ppt/_rels/presentation.xml.rels").selectSingleNode(".//rel:Relationship[@Id='" & relId & "']/@Target").Text
    slideName = Mid$(slideName, InStrRev(slideName, "/") + 1)
    Set node = MediaPart(xml, "/ppt/slides/" & slideName).selectSingleNode(".//p:pic[p:nvPicPr/p:cNvPr/@id='" & obj.Id & "']/p:blipFill/a:blip/@r:embed")
    relId = node.Text
    fileName = MediaPart(xml, "/ppt/slides/_rels/" & slideName & ".rels").selectSingleNode(".//rel:Relationship[@Id='" & relId & "']/@Target").Text
    fileName = Mid$(fileName, InStrRev(fileName, "/") + 1)
    Set node = MediaPart(xml, "/ppt/media/" & fileName).selectSingleNode("pkg:binaryData")
    node.DataType = "bin.base64"
    Set vec = CreateObject("WIA.Vector")
    vec.BinaryData = node.nodeTypedValue
    Set img = vec.ImageFile
    pw = obj.PictureFormat.Crop.PictureWidth
    ph = obj.PictureFormat.Crop.PictureHeight
    PicturePPI = CLng(Smaller(img.Width * 72# / pw, img.Height * 72# / ph))
unavailable:
End Function

Private Sub AddFinding(ByVal pg As Slide, ByVal sid As Long, ByVal message As String)
    findings.Add Array(pg.SlideID, sid, "第 " & pg.SlideIndex & " 页  " & message)
End Sub

Private Function HasHan(ByVal chars As String) As Boolean
    Dim i As Long, cp As Long
    For i = 1 To Len(chars)
        cp = AscW(Mid$(chars, i, 1)) And &HFFFF&
        If cp >= &H4E00 And cp <= &H9FFF& Then HasHan = True: Exit Function
    Next
End Function

Private Function TextRisks(ByVal obj As Shape, ByVal minSize As Double) As String
    On Error GoTo unable
    Dim tr As Object, piece As Object, i As Long, face As String, east As String
    Dim small As Boolean, wrong As Boolean, tiny As Double, chars As String, mismatch As String
    If obj.HasTextFrame <> msoTrue Then Exit Function
    If obj.TextFrame2.HasText <> msoTrue Then Exit Function
    Set tr = obj.TextFrame2.TextRange
    For i = 1 To tr.Runs.Count
        Set piece = tr.Runs(i, 1)
        chars = piece.Text
        With piece.Font
            If .Size > 0 And .Size < minSize Then
                If Not small Or .Size < tiny Then tiny = .Size
                small = True
            End If
            face = .NameAscii: east = .NameFarEast
            If Not IsIconFace(face) And Not IsIconFace(.Name) Then
                If chars Like "*[A-Za-z0-9]*" And LCase$(face) <> "arial" Then mismatch = face: wrong = True
                If HasHan(chars) And east <> "微软雅黑" And LCase$(east) <> "microsoft yahei" Then mismatch = east: wrong = True
            End If
        End With
    Next
    If wrong Then TextRisks = "字体待核对 " & mismatch & "  "
    If small Then TextRisks = TextRisks & "小字号 " & Format(tiny, "0.#") & " pt  "
    With obj.TextFrame2
        If tr.BoundHeight > obj.Height - .MarginTop - .MarginBottom + 1 Or tr.BoundWidth > obj.Width - .MarginLeft - .MarginRight + 1 Then TextRisks = TextRisks & "文字可能溢出  "
    End With
    Exit Function
unable:
    TextRisks = TextRisks & "文字未完整检查  "
End Function

Private Sub InspectShape(ByVal pg As Slide, ByVal obj As Shape, ByVal rootId As Long, ByVal minSize As Double, ByVal xml As Object, ByVal minPPI As Double, ByRef missed As Long)
    On Error GoTo failed
    Dim note As String, child As Shape, rr As Long, cc As Long, ppi As Long, msg As String
    Dim theta As Double, ex As Double, ey As Double, cx As Double, cy As Double
    If obj.Visible = msoFalse Then note = "隐藏对象  "
    If rootId = obj.Id Then
        theta = obj.Rotation * 3.14159265358979 / 180#
        ex = (Abs(Cos(theta)) * obj.Width + Abs(Sin(theta)) * obj.Height) / 2
        ey = (Abs(Sin(theta)) * obj.Width + Abs(Cos(theta)) * obj.Height) / 2
        cx = obj.Left + obj.Width / 2: cy = obj.Top + obj.Height / 2
        With auditDoc.PageSetup
            If cx - ex < -0.5 Or cy - ey < -0.5 Or cx + ex > .SlideWidth + 0.5 Or cy + ey > .SlideHeight + 0.5 Then note = note & "超出页面  "
        End With
    End If
    If obj.Type = msoGroup Then
        For Each child In obj.GroupItems
            InspectShape pg, child, rootId, minSize, xml, minPPI, missed
        Next
    ElseIf obj.HasTable = msoTrue Then
        For rr = 1 To obj.Table.Rows.Count
            For cc = 1 To obj.Table.Columns.Count
                msg = TextRisks(obj.Table.Cell(rr, cc).Shape, minSize)
                If Len(msg) Then AddFinding pg, rootId, obj.Name & " [" & rr & "," & cc & "]  " & msg
            Next
        Next
    ElseIf obj.Type = msoPicture Or obj.Type = msoLinkedPicture Then
        If Not (xml Is Nothing) Then
            ppi = PicturePPI(xml, pg, obj)
            If ppi < 0 Then
                missed = missed + 1
            ElseIf ppi < minPPI Then
                note = note & "分辨率偏低 " & ppi & " ppi  "
            End If
        End If
    Else
        note = note & TextRisks(obj, minSize)
    End If
    If Len(note) Then AddFinding pg, rootId, obj.Name & "  " & note
    Exit Sub
failed:
    AddFinding pg, rootId, obj.Name & "  部分属性未能检查 " & note
End Sub

Private Function HasNotes(ByVal pg As Slide) As Boolean
    Dim obj As Shape
    For Each obj In pg.NotesPage.Shapes
        If obj.Type = msoPlaceholder Then
            If obj.PlaceholderFormat.Type <> ppPlaceholderBody Then GoTo skip
        End If
        If obj.HasTextFrame = msoTrue Then
            If Len(Trim$(Replace(obj.TextFrame.TextRange.Text, vbCr, ""))) > 0 Then HasNotes = True: Exit Function
        End If
skip:
    Next
End Function

Private Sub VisitFinding(ByVal delta As Long)
    Dim entry As Variant, pg As Slide, obj As Shape, note As String
    cursorIndex = cursorIndex + delta
    If cursorIndex > findings.Count Then cursorIndex = 1
    If cursorIndex < 1 Then cursorIndex = findings.Count
    entry = findings(cursorIndex)
    On Error Resume Next
    Set pg = auditDoc.Slides.FindBySlideID(CLng(entry(0)))
    If pg Is Nothing Then
        note = "页面已删除，请重新检查。"
    Else
        ActiveWindow.View.GotoSlide pg.SlideIndex
        ActiveWindow.Selection.Unselect
        If CLng(entry(1)) <> 0 Then
            Set obj = Lookup(pg, CLng(entry(1)))
            If obj Is Nothing Then
                note = "对象已删除，请重新检查。"
            ElseIf obj.Visible = msoTrue Then
                obj.Select
            End If
        End If
    End If
    MsgBox entry(2) & vbCrLf & note, vbInformation, "文稿检查 " & cursorIndex & " / " & findings.Count
End Sub

Public Sub JTAudit(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, obj As Shape, xml As Object, notice As String, missed As Long
    Dim sizeLimit As Double, ppiLimit As Double, entry As Variant, path As String, fs As Object, reportFile As Object
    StopBrush
    Require Windows.Count > 0, "请打开文稿。"
    Require ActiveWindow.ViewType = ppViewNormal, "请使用普通视图。"
    If control.Id = "jtScan" Then
        sizeLimit = 12: ppiLimit = 96
        If Not AskValue("提示低于此字号的文字（pt），0 不提示", sizeLimit, 0, 500) Then Exit Sub
        If Not AskValue("低于多少 ppi 提示？会在本机临时生成文稿 XML 副本，读取后删除。输入 0 跳过图片检查。", ppiLimit, 0, 2400) Then Exit Sub
        Set auditDoc = ActivePresentation
        Set findings = New Collection
        cursorIndex = 0
        If ppiLimit > 0 Then Set xml = MediaIndex(auditDoc, notice)
        For Each pg In auditDoc.Slides
            If pg.SlideShowTransition.Hidden = msoTrue Then AddFinding pg, 0, "隐藏幻灯片"
            If HasNotes(pg) Then AddFinding pg, 0, "含演讲者备注"
            For Each obj In pg.Shapes
                InspectShape pg, obj, obj.Id, sizeLimit, xml, ppiLimit, missed
            Next
        Next
        Set xml = Nothing
        If missed Then notice = notice & vbCrLf & missed & " 张图片无法读取像素。"
        If findings.Count = 0 Then
            MsgBox "已检查 " & auditDoc.Slides.Count & " 页，未发现提示项。" & vbCrLf & notice, vbInformation
            Exit Sub
        End If
        If MsgBox(auditDoc.Slides.Count & " 页，共 " & findings.Count & " 条提示。现在定位第一条？" & vbCrLf & notice, vbYesNo, "文稿检查") <> vbYes Then Exit Sub
    End If
    Require (ActivePresentation Is auditDoc), "请先检查当前文稿。"
    Require Not (findings Is Nothing), "请先执行检查。"
    Require findings.Count > 0, "当前没有检查结果。"
    Select Case control.Id
        Case "jtReport"
            path = OutputFolder("检查")
            If Len(path) = 0 Then Exit Sub
            Set fs = CreateObject("Scripting.FileSystemObject")
            Set reportFile = fs.CreateTextFile(path & "\检查结果.txt", False, True)
            reportFile.WriteLine auditDoc.Name & "   " & findings.Count & " 条提示（检查时快照）"
            For Each entry In findings
                reportFile.WriteLine entry(2)
            Next
            reportFile.Close
            MsgBox path & "\检查结果.txt", vbInformation
        Case "jtPrev": VisitFinding -1
        Case "jtScan", "jtNext": VisitFinding 1
    End Select
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "文稿检查"
End Sub

Private Function OutputFolder(ByVal suffix As String) As String
    Dim fs As Object, basePath As String, folder As String, part As String, i As Long
    Set fs = CreateObject("Scripting.FileSystemObject")
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "选择输出位置，将自动新建文件夹"
        If .Show <> -1 Then Exit Function
        folder = .SelectedItems(1)
    End With
    part = Left$(fs.GetBaseName(ActivePresentation.Name), 60)
    basePath = fs.BuildPath(folder, part & "_" & suffix & "_" & Format(Now, "yyyymmdd_hhnnss"))
    folder = basePath
    Do While fs.FolderExists(folder) Or fs.FileExists(folder)
        i = i + 1: folder = basePath & "_" & i
    Loop
    fs.CreateFolder folder
    OutputFolder = folder
End Function

Private Sub CheckPNG(ByVal path As String, ByVal w As Long, ByVal h As Long)
    Dim fileNo As Integer, header(0 To 23) As Byte, px As Double, py As Double, i As Long
    fileNo = FreeFile
    Open path For Binary Access Read As #fileNo
    Get #fileNo, 1, header
    Close #fileNo
    For i = 0 To 3
        px = px * 256 + header(16 + i)
        py = py * 256 + header(20 + i)
    Next
    Require px = w And py = h, "实际输出 " & px & " × " & py & "，与请求尺寸不符。请降低宽度或减少页数。"
End Sub

Private Sub StitchPages(ByVal paths As Collection, ByVal folder As String, ByVal w As Long, ByVal h As Long)
    On Error GoTo failed
    Dim temp As Presentation, pg As Slide, i As Long, renderScale As Double, why As String, path As String
    Dim pic As Shape, tileH As Double
    renderScale = 4000# / Larger(w, h * paths.Count)
    Require w * renderScale >= 73, "长图过高，请分批选择。"
    Set temp = Application.Presentations.Add(msoFalse)
    temp.PageSetup.SlideWidth = w * renderScale
    temp.PageSetup.SlideHeight = h * paths.Count * renderScale
    tileH = temp.PageSetup.SlideHeight / paths.Count
    Set pg = temp.Slides.Add(1, ppLayoutBlank)
    For i = 1 To paths.Count
        Set pic = pg.Shapes.AddPicture(CStr(paths(i)), msoFalse, msoTrue, 0, (i - 1) * tileH, temp.PageSetup.SlideWidth, tileH)
    Next
    path = folder & "\长图_" & w & "px.png"
    pg.Export path, "PNG", w, h * paths.Count
    CheckPNG path, w, h * paths.Count
    temp.Saved = msoTrue
    temp.Close
    Exit Sub
failed:
    why = Err.Description
    On Error Resume Next
    If Not (temp Is Nothing) Then
        temp.Saved = msoTrue
        temp.Close
    End If
    On Error GoTo 0
    Err.Raise vbObjectError + 520, , "长图生成失败，已保留单页。" & why
End Sub

Public Sub JTExport(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pres As Presentation, pg As Slide, pages As New Collection, paths As New Collection
    Dim folder As String, path As String, w As Long, h As Long, choice As Double
    Dim stitch As Boolean, hidden As Long, selected As Object
    StopBrush
    Require Windows.Count > 0, "请打开文稿。"
    Set pres = ActivePresentation
    Set selected = CreateObject("Scripting.Dictionary")
    Select Case control.Id
        Case "jtPNGCurrent"
            Require ActiveWindow.ViewType = ppViewNormal, "请在普通视图导出当前页。"
            Set pg = ActiveWindow.View.Slide
            selected.Add pg.SlideID, True
        Case "jtPNGRange", "jtLongRange"
            Require ActiveWindow.Selection.Type = ppSelectionSlides, "请在左侧缩略图中选择要导出的页面。"
            For Each pg In ActiveWindow.Selection.SlideRange
                selected.Add pg.SlideID, True
            Next
        Case "jtPNGAll", "jtLongAll"
            For Each pg In pres.Slides
                selected.Add pg.SlideID, True
            Next
    End Select
    stitch = control.Id = "jtLongRange" Or control.Id = "jtLongAll"
    For Each pg In pres.Slides
        If selected.Exists(pg.SlideID) Then
            pages.Add pg
            If pg.SlideShowTransition.Hidden = msoTrue Then hidden = hidden + 1
        End If
    Next
    Require pages.Count > 0, "没有可导出的页面。"
    If hidden > 0 Then
        If MsgBox("本次将包含 " & hidden & " 张隐藏页，是否继续导出？", vbYesNo + vbDefaultButton2, "高清导出") <> vbYes Then Exit Sub
    End If
    choice = 1920
    If Not AskValue("输出宽度 px，可输入 1920、2560 或 3840", choice, 1920, 3840, True) Then Exit Sub
    w = CLng(choice)
    Require w = 1920 Or w = 2560 Or w = 3840, "请选择 1920、2560 或 3840。"
    h = CLng(w * CDbl(pres.PageSetup.SlideHeight) / pres.PageSetup.SlideWidth)
    If stitch Then Require CDbl(h) * pages.Count <= 30000 And CDbl(w) * h * pages.Count <= 80000000, "长图超过 30000 像素高或 8000 万像素。请降低宽度或分批选择。"
    folder = OutputFolder("PNG")
    If Len(folder) = 0 Then Exit Sub
    For Each pg In pages
        path = folder & "\P" & Format(pg.SlideIndex, "000") & "_" & w & "px.png"
        pg.Export path, "PNG", w, h
        CheckPNG path, w, h
        paths.Add path
    Next
    If stitch Then StitchPages paths, folder, w, h
    MsgBox "已导出 " & paths.Count & " 页" & IIf(stitch, "及纵向长图", "") & vbCrLf & folder, vbInformation, "高清导出"
    Exit Sub
failed:
    MsgBox Err.Description & vbCrLf & folder, vbExclamation, "高清导出"
End Sub
