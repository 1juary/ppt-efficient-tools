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
End Type
Private ui As Office.IRibbonUI
Private eventsSink As JTEvents
Private doc As Presentation
Private pageId As Long, refId As Long, countSaved As Long
Private oldFrames() As Frame, newFrames() As Frame
Private caption As String
Private previousIds As Collection
Private automaticId As Long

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

Private Sub ValidatePicture(ByVal s As Shape)
    Require s.Type = msoPicture And s.Rotation = 0, "仅支持未旋转的嵌入图片。"
    Require s.Width > 0 And s.Height > 0, "图片尺寸无效。"
    With s.PictureFormat
        Require Abs(.CropLeft) + Abs(.CropRight) + Abs(.CropTop) + Abs(.CropBottom) < 0.001, "暂不支持裁剪图片。"
    End With
End Sub

Private Function SelectedPictures(ByVal pg As Slide) As ShapeRange
    Dim s As Shape, topShape As Shape
    With ActiveWindow.Selection
        Require .Type = ppSelectionShapes, "请先选中图片。"
        Require .HasChildShapeRange = msoFalse, "暂不支持组合内部图片。"
        Set SelectedPictures = .ShapeRange
        For Each s In .ShapeRange
            Set topShape = Lookup(pg, s.Id)
            Require Not (topShape Is Nothing), "请选中本页独立图片。"
            ValidatePicture s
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
        If s.Type <> msoPicture Then GoTo ambiguous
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
    Set previousIds = ids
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
    Set targets = SelectedPictures(pg)
    Require targets.Count = 1, "请单选一张基准图。"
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
End Sub

Private Function Matches(ByVal s As Shape, ByRef f As Frame) As Boolean
    Matches = s.Id = f.sid And s.Name = f.title And s.LockAspectRatio = f.locked And _
        Abs(s.Left - f.x) < 0.01 And Abs(s.Top - f.y) < 0.01 And _
        Abs(s.Width - f.w) < 0.01 And Abs(s.Height - f.h) < 0.01
End Function

Private Sub ApplyFrame(ByVal s As Shape, ByRef f As Frame)
    s.LockAspectRatio = msoFalse
    s.Width = f.w
    s.Height = f.h
    s.Left = f.x
    s.Top = f.y
    s.LockAspectRatio = f.locked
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

Public Sub JTWidth(ByVal control As Office.IRibbonControl)
    On Error GoTo failed
    Dim pg As Slide, anchor As Shape, targets As ShapeRange, s As Shape
    Dim items() As Shape, a() As Frame, b() As Frame, n As Long, i As Long
    JTCheckPage
    Set pg = CurrentSlide()
    Set targets = SelectedPictures(pg)
    If refId <> 0 Then
        Set anchor = Lookup(pg, refId)
    Else
        Require automaticId <> 0, "无法识别最后点选的图片，请逐张点选或手动设为基准。"
        Require targets.Count = previousIds.Count, "选区已改变，请重新点选。"
        For Each s In targets
            Require ContainsId(previousIds, s.Id), "选区已改变，请重新点选。"
            If s.Id = automaticId Then Set anchor = s
        Next
        Require Not (anchor Is Nothing), "请重新点选基准图。"
    End If
    ValidatePicture anchor
    ReDim items(1 To targets.Count), a(1 To targets.Count), b(1 To targets.Count)
    For Each s In targets
        If s.Id <> anchor.Id And Abs(s.Width - anchor.Width) > 0.001 Then
            n = n + 1
            Set items(n) = s
            Capture s, a(n)
            Capture s, b(n)
            With b(n)
                .w = anchor.Width
                .h = CDbl(.w) * a(n).h / a(n).w
                Require .x >= 0 And .y >= 0 And .x + .w <= doc.PageSetup.SlideWidth + 0.001 And _
                    .y + .h <= doc.PageSetup.SlideHeight + 0.001, .title & " 等宽后越界，整批取消。"
            End With
        End If
    Next
    Require n > 0, "没有需要调整宽度的目标图片。"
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
        Require Not (items(i) Is Nothing), "图片已删除，取消恢复。"
        ValidatePicture items(i)
        Require Matches(items(i), newFrames(i)), "图片已变化，取消恢复。"
    Next
    ExecuteBatch items, newFrames, oldFrames, countSaved
    countSaved = 0
    Exit Sub
failed:
    MsgBox Err.Description, vbExclamation, "Juary"
End Sub
