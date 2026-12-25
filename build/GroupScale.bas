Option Explicit

'=====================================================================
' 组合等比缩放（含文字）- PowerPoint 加载项 (v2.0)
'
' 修复：
'   1. 彻底修复“一缩放就出现黑框”的 Bug：
'      PowerPoint 对混合内容的组合 (msoGroup) 会返回 Line.Visible = msoTrue，
'      对组合本身设置 Line.Weight 会广播到所有子形状，导致无边框的图片/
'      文本框被强制加上纯黑边框，并使原有线条被二次缩放。
'      现在严格跳过组合容器自身的 Line / TextFrame2 / Table，
'      仅对真正 Line.Visible = msoTrue 且 Weight > 0 的叶子形状缩放线宽。
'   2. 修复 Line.Visible / LineRule* 未严格对比 msoTrue / msoFalse 导致
'      msoTriStateMixed (-2) 被误判为 True 的隐患。
'   3. 缩放时临时关闭 LockAspectRatio 再恢复，避免比例漂移。
'
' 新增：
'   - 浮动非模态滑块面板 frmScaleSlider（实时预览、无损快照、
'     预设快捷按钮、微调、中心/左上角基准切换、cm 尺寸显示）。
'   - 功能区快捷缩放按钮 (50% ~ 200%)。
'=====================================================================

Private Const PT_PER_CM As Double = 28.3464567

' ---- 公共快照结构 ----
Private Type RunSnap
    HasSize As Boolean
    Size As Single
    HasSpacing As Boolean
    Spacing As Single
End Type

Private Type ParaSnap
    ScaleBefore As Boolean
    SpaceBefore As Single
    ScaleAfter As Boolean
    SpaceAfter As Single
    ScaleWithin As Boolean
    SpaceWithin As Single
End Type

Private Type TextSnap
    TF As TextFrame2
    OrigAutoSize As Long
    HasText As Boolean
    RunCount As Long
    Runs() As RunSnap
    ParaCount As Long
    Paras() As ParaSnap
    MarginL As Single
    MarginR As Single
    MarginT As Single
    MarginB As Single
    HasMargins As Boolean
End Type

Private Type LineSnap
    Shp As Shape
    Weight As Single
End Type

Private Type TopShapeSnap
    Shp As Shape
    Left As Single
    Top As Single
    Width As Single
    Height As Single
    LockAspect As Long
End Type

' 当前会话的快照状态（供滑块实时无损预览）
Private mHasSnap As Boolean
Private mTopCount As Long
Private mTop() As TopShapeSnap
Private mTextCount As Long
Private mTexts() As TextSnap
Private mLineCount As Long
Private mLines() As LineSnap

Private mGroupLeft As Double
Private mGroupTop As Double
Private mGroupWidth As Double
Private mGroupHeight As Double
Private mCenterX As Double
Private mCenterY As Double
Private mTargetLabel As String
Private mSlideIndex As Long
Private mPresName As String
Private mLastFactor As Double
Private mRibbon As IRibbonUI

' ---- 功能区回调 ----
Public Sub RibbonOnLoad(ribbon As IRibbonUI)
    Set mRibbon = ribbon
End Sub

' 兼容旧版回调名称
Public Sub BtnScaleGroup_Click(control As IRibbonControl)
    OpenScaleSlider
End Sub

Public Sub BtnScaleSlider_Click(control As IRibbonControl)
    OpenScaleSlider
End Sub

Public Sub BtnScaleInput_Click(control As IRibbonControl)
    ScaleSelectionInteractive
End Sub

Public Sub BtnQuickScale_Click(control As IRibbonControl)
    Dim f As Double
    On Error GoTo ErrHandler
    f = CDbl(control.Tag)
    If f < 0.01 Or f > 20# Then Exit Sub
    ScaleSelectionBy f
    Exit Sub
ErrHandler:
    MsgBox "快捷缩放失败：" & Err.Description, vbExclamation, "组合等比缩放"
End Sub

' ---- 交互入口 1：打开实时预览滑块面板 ----
Public Sub OpenScaleSlider()
    Dim fLoaded As Boolean
    Dim frm As Object

    ' 检查是否已经打开，如果打开了就尝试读取当前选中并置前
    For Each frm In VBA.UserForms
        If frm.Name = "frmScaleSlider" Then
            fLoaded = True
            Exit For
        End If
    Next frm

    If fLoaded Then
        frmScaleSlider.ReloadSelection
        frmScaleSlider.Show vbModeless
        Exit Sub
    End If

    If Not CaptureSelectionSnapshot() Then
        MsgBox "请先在幻灯片中选中要缩放的组合或元素。", vbExclamation, "组合等比缩放"
        Exit Sub
    End If

    frmScaleSlider.Show vbModeless
End Sub

' ---- 交互入口 2：传统输入百分比 ----
Public Sub ScaleSelectionInteractive()
    Dim sr As ShapeRange
    Dim s As String
    Dim f As Double

    Set sr = GetSelectedShapeRange()
    If sr Is Nothing Then
        MsgBox "请先在幻灯片中选中要缩放的组合或多个元素。", vbExclamation, "组合等比缩放"
        Exit Sub
    End If

    s = InputBox("请输入缩放百分比，例如：150 表示放大到 150%，50 表示缩小到 50%。" & vbCrLf & vbCrLf & _
                 "文字字号、字符间距、段间距、文本框边距和可见线条粗细会同步等比缩放。", _
                 "组合等比缩放（含文字）", "150")
    If Trim$(s) = "" Then Exit Sub

    s = Replace$(Replace$(Replace$(s, "%", ""), ChrW$(65285), ""), " ", "")
    If Not IsNumeric(s) Then
        MsgBox "请输入数字，例如 150。", vbExclamation, "组合等比缩放"
        Exit Sub
    End If

    f = CDbl(s)
    If f >= 20# Then f = f / 100#
    If f < 0.01 Or f > 20# Then
        MsgBox "缩放比例超出范围（支持 1% ~ 2000%）。", vbExclamation, "组合等比缩放"
        Exit Sub
    End If

    On Error Resume Next
    Application.StartNewUndoEntry
    On Error GoTo 0
    ScaleShapeRangeOnce sr, f, 0
End Sub

' ---- 供自动化/其他宏调用的兼容接口 ----
Public Sub ScaleSelectionBy(factor As Double)
    Dim sr As ShapeRange
    Set sr = GetSelectedShapeRange()
    If sr Is Nothing Then
        MsgBox "请先在幻灯片中选中要缩放的组合或多个元素。", vbExclamation, "组合等比缩放"
        Exit Sub
    End If
    If factor < 0.01 Or factor > 20# Then Exit Sub

    On Error Resume Next
    Application.StartNewUndoEntry
    On Error GoTo 0
    ScaleShapeRangeOnce sr, factor, 0
End Sub

Public Sub ScaleShapeOnSlide(slideIndex As Long, shapeIndex As Long, factor As Double)
    Dim sr As ShapeRange
    If factor < 0.01 Or factor > 20# Then Exit Sub
    Set sr = ActivePresentation.Slides(slideIndex).Shapes.Range(Array(shapeIndex))
    ScaleShapeRangeOnce sr, factor, 0
End Sub

' ---- 无损快照 API（供 frmScaleSlider 调用）----
Public Function HasSnapshot() As Boolean
    HasSnapshot = mHasSnap
End Function

Public Function GetTargetLabel() As String
    GetTargetLabel = mTargetLabel
End Function

Public Function GetLastFactor() As Double
    If mLastFactor <= 0 Then
        GetLastFactor = 1#
    Else
        GetLastFactor = mLastFactor
    End If
End Function

Public Function GetScaledSizeText(f As Double) As String
    Dim wCm As Double, hCm As Double
    wCm = (mGroupWidth * f) / PT_PER_CM
    hCm = (mGroupHeight * f) / PT_PER_CM
    GetScaledSizeText = Format$(wCm, "0.00") & " × " & Format$(hCm, "0.00") & " cm"
End Function

Public Function GetOriginalSizeText() As String
    Dim wCm As Double, hCm As Double
    wCm = mGroupWidth / PT_PER_CM
    hCm = mGroupHeight / PT_PER_CM
    GetOriginalSizeText = Format$(wCm, "0.00") & " × " & Format$(hCm, "0.00") & " cm"
End Function

Public Function CaptureSelectionSnapshot() As Boolean
    Dim sr As ShapeRange
    Dim i As Long
    Dim minL As Double, minT As Double, maxR As Double, maxB As Double
    Dim shp As Shape

    ClearSnapshot

    Set sr = GetSelectedShapeRange()
    If sr Is Nothing Then Exit Function
    If sr.Count = 0 Then Exit Function

    On Error Resume Next
    Application.StartNewUndoEntry
    mPresName = ActivePresentation.Name
    mSlideIndex = ActiveWindow.View.Slide.SlideIndex
    On Error GoTo 0

    mTopCount = sr.Count
    ReDim mTop(1 To mTopCount)

    minL = 1E+30: minT = 1E+30: maxR = -1E+30: maxB = -1E+30

    For i = 1 To sr.Count
        Set shp = sr(i)
        With mTop(i)
            Set .Shp = shp
            .Left = shp.Left
            .Top = shp.Top
            .Width = shp.Width
            .Height = shp.Height
            .LockAspect = msoFalse
            On Error Resume Next
            .LockAspect = shp.LockAspectRatio
            On Error GoTo 0

            If .Left < minL Then minL = .Left
            If .Top < minT Then minT = .Top
            If .Left + .Width > maxR Then maxR = .Left + .Width
            If .Top + .Height > maxB Then maxB = .Top + .Height
        End With

        CaptureLeavesRecursive shp
    Next i

    mGroupLeft = minL
    mGroupTop = minT
    mGroupWidth = maxR - minL
    mGroupHeight = maxB - minT
    If mGroupWidth < 0 Then mGroupWidth = 0
    If mGroupHeight < 0 Then mGroupHeight = 0
    mCenterX = mGroupLeft + mGroupWidth / 2#
    mCenterY = mGroupTop + mGroupHeight / 2#

    If mTopCount = 1 Then
        If mTop(1).Shp.Type = msoGroup Then
            mTargetLabel = mTop(1).Shp.Name & "（组合）"
        Else
            mTargetLabel = mTop(1).Shp.Name
        End If
    Else
        mTargetLabel = mTopCount & " 个选中元素"
    End If

    mLastFactor = 1#
    mHasSnap = True
    CaptureSelectionSnapshot = True
End Function

Public Sub ClearSnapshot()
    mHasSnap = False
    mTopCount = 0
    mTextCount = 0
    mLineCount = 0
    mTargetLabel = ""
    mLastFactor = 1#
    Erase mTop
    Erase mTexts
    Erase mLines
End Sub

' 从快照按绝对比例应用（anchorMode: 0=中心, 1=左上角; restoreAutoSize: 仅在还原100%时为True）
Public Function ApplySnapshotScale(f As Double, anchorMode As Long, Optional restoreAutoSize As Boolean = False) As Boolean
    Dim i As Long, j As Long
    Dim ax As Double, ay As Double
    Dim newL As Double, newT As Double, newW As Double, newH As Double
    Dim newSize As Single, newSpace As Single, newWgt As Single

    If Not mHasSnap Then Exit Function
    If f < 0.01 Then f = 0.01
    If f > 20# Then f = 20#

    On Error Resume Next

    ' 1) 验证顶层形状仍有效（未被删除）
    Dim testName As String
    testName = mTop(1).Shp.Name
    If Err.Number <> 0 Then
        Err.Clear
        ApplySnapshotScale = False
        Exit Function
    End If

    ' 2) 先更新所有文本（字号、间距、段距、边距）
    For i = 1 To mTextCount
        With mTexts(i)
            If Not .TF Is Nothing Then
                If restoreAutoSize Then
                    .TF.AutoSize = .OrigAutoSize
                Else
                    If .TF.AutoSize <> msoAutoSizeNone Then .TF.AutoSize = msoAutoSizeNone
                End If

                If .HasText Then
                    For j = 1 To .RunCount
                        If .Runs(j).HasSize Then
                            newSize = ClampSingle(.Runs(j).Size * f, 1#, 4000#)
                            .TF.TextRange.Runs(j).Font.Size = newSize
                        End If
                        If .Runs(j).HasSpacing Then
                            newSpace = ClampSingle(.Runs(j).Spacing * f, -1000#, 1000#)
                            .TF.TextRange.Runs(j).Font.Spacing = newSpace
                        End If
                    Next j

                    For j = 1 To .ParaCount
                        If .Paras(j).ScaleBefore Then
                            .TF.TextRange.Paragraphs(j).ParagraphFormat.SpaceBefore = ClampSingle(.Paras(j).SpaceBefore * f, 0#, 10000#)
                        End If
                        If .Paras(j).ScaleAfter Then
                            .TF.TextRange.Paragraphs(j).ParagraphFormat.SpaceAfter = ClampSingle(.Paras(j).SpaceAfter * f, 0#, 10000#)
                        End If
                        If .Paras(j).ScaleWithin Then
                            .TF.TextRange.Paragraphs(j).ParagraphFormat.SpaceWithin = ClampSingle(.Paras(j).SpaceWithin * f, 0#, 10000#)
                        End If
                    Next j
                End If

                If .HasMargins Then
                    .TF.MarginLeft = ClampSingle(.MarginL * f, 0#, 1000#)
                    .TF.MarginRight = ClampSingle(.MarginR * f, 0#, 1000#)
                    .TF.MarginTop = ClampSingle(.MarginT * f, 0#, 1000#)
                    .TF.MarginBottom = ClampSingle(.MarginB * f, 0#, 1000#)
                End If
            End If
        End With
    Next i

    ' 3) 缩放顶层几何位置与尺寸
    If anchorMode = 1 Then
        ax = mGroupLeft
        ay = mGroupTop
    Else
        ax = mCenterX
        ay = mCenterY
    End If

    For i = 1 To mTopCount
        With mTop(i)
            newL = ax + (.Left - ax) * f
            newT = ay + (.Top - ay) * f
            newW = .Width * f
            newH = .Height * f

            .Shp.LockAspectRatio = msoFalse
            .Shp.Width = newW
            .Shp.Height = newH
            .Shp.Left = newL
            .Shp.Top = newT
            .Shp.LockAspectRatio = .LockAspect
        End With
    Next i

    ' 4) 仅对快照中真正有可见边框的叶子形状缩放线宽（绝不触碰 msoGroup 或无边框图形！）
    For i = 1 To mLineCount
        With mLines(i)
            newWgt = ClampSingle(.Weight * f, 0.05, 1584#)
            .Shp.Line.Weight = newWgt
        End With
    Next i

    On Error GoTo 0
    mLastFactor = f
    ApplySnapshotScale = True
End Function

' ---- 一次性缩放（供 InputBox / 快捷按钮 / 外部宏调用）----
Private Sub ScaleShapeRangeOnce(sr As ShapeRange, f As Double, anchorMode As Long)
    Dim prevHas As Boolean
    ' 直接复用快照引擎，保证单次缩放和滑块缩放逻辑 100% 一致
    Dim savedTopCount As Long
    prevHas = mHasSnap
    If prevHas Then
        ' 不破坏当前打开的滑块快照，临时走递归路径
        ScaleDirectRecursive sr, f, anchorMode
    Else
        If CaptureRangeSnapshot(sr) Then
            ApplySnapshotScale f, anchorMode, False
            ClearSnapshot
        End If
    End If
End Sub

Private Function CaptureRangeSnapshot(sr As ShapeRange) As Boolean
    Dim i As Long
    Dim minL As Double, minT As Double, maxR As Double, maxB As Double
    Dim shp As Shape

    ClearSnapshot
    If sr Is Nothing Then Exit Function
    If sr.Count = 0 Then Exit Function

    mTopCount = sr.Count
    ReDim mTop(1 To mTopCount)
    minL = 1E+30: minT = 1E+30: maxR = -1E+30: maxB = -1E+30

    For i = 1 To sr.Count
        Set shp = sr(i)
        With mTop(i)
            Set .Shp = shp
            .Left = shp.Left
            .Top = shp.Top
            .Width = shp.Width
            .Height = shp.Height
            .LockAspect = msoFalse
            On Error Resume Next
            .LockAspect = shp.LockAspectRatio
            On Error GoTo 0
            If .Left < minL Then minL = .Left
            If .Top < minT Then minT = .Top
            If .Left + .Width > maxR Then maxR = .Left + .Width
            If .Top + .Height > maxB Then maxB = .Top + .Height
        End With
        CaptureLeavesRecursive shp
    Next i

    mGroupLeft = minL: mGroupTop = minT
    mGroupWidth = maxR - minL: mGroupHeight = maxB - minT
    mCenterX = mGroupLeft + mGroupWidth / 2#
    mCenterY = mGroupTop + mGroupHeight / 2#
    mHasSnap = True
    CaptureRangeSnapshot = True
End Function

Private Sub ScaleDirectRecursive(sr As ShapeRange, f As Double, anchorMode As Long)
    Dim i As Long
    Dim minL As Double, minT As Double, maxR As Double, maxB As Double
    Dim ax As Double, ay As Double
    Dim origLock As Long
    Dim origL As Single, origT As Single, origW As Single, origH As Single

    minL = 1E+30: minT = 1E+30: maxR = -1E+30: maxB = -1E+30
    For i = 1 To sr.Count
        ScaleLeafDirect sr(i), f
        If sr(i).Left < minL Then minL = sr(i).Left
        If sr(i).Top < minT Then minT = sr(i).Top
        If sr(i).Left + sr(i).Width > maxR Then maxR = sr(i).Left + sr(i).Width
        If sr(i).Top + sr(i).Height > maxB Then maxB = sr(i).Top + sr(i).Height
    Next i

    If anchorMode = 1 Then
        ax = minL: ay = minT
    Else
        ax = (minL + maxR) / 2#
        ay = (minT + maxB) / 2#
    End If

    On Error Resume Next
    For i = 1 To sr.Count
        With sr(i)
            origL = .Left: origT = .Top: origW = .Width: origH = .Height
            origLock = msoFalse
            origLock = .LockAspectRatio
            .LockAspectRatio = msoFalse
            .Width = origW * f
            .Height = origH * f
            .Left = ax + (origL - ax) * f
            .Top = ay + (origT - ay) * f
            .LockAspectRatio = origLock
        End With
    Next i
    On Error GoTo 0
End Sub

Private Sub ScaleLeafDirect(shp As Shape, f As Double)
    Dim i As Long, j As Long
    Dim tbl As Table

    If shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            ScaleLeafDirect shp.GroupItems(i), f
        Next i
        ' 严禁对组合容器本身操作 Line / TextFrame2 / Table
        Exit Sub
    End If

    On Error Resume Next
    If shp.HasTextFrame = msoTrue Then
        ScaleTextFrameDirect shp.TextFrame2, f
    End If

    If shp.HasTable = msoTrue Then
        Set tbl = shp.Table
        For i = 1 To tbl.Rows.Count
            For j = 1 To tbl.Columns.Count
                ScaleTextFrameDirect tbl.Cell(i, j).Shape.TextFrame2, f
            Next j
        Next i
    End If

    If IsShapeLineScalable(shp) Then
        shp.Line.Weight = ClampSingle(shp.Line.Weight * f, 0.05, 1584#)
    End If
    On Error GoTo 0
End Sub

Private Sub ScaleTextFrameDirect(tf As TextFrame2, f As Double)
    Dim r As Long, p As Long
    Dim tr As TextRange2
    Dim sz As Single, sp As Single

    On Error Resume Next
    If tf.AutoSize <> msoAutoSizeNone Then tf.AutoSize = msoAutoSizeNone
    If tf.HasText = msoTrue Then
        Set tr = tf.TextRange
        For r = 1 To tr.Runs.Count
            sz = tr.Runs(r).Font.Size
            If sz > 0 And sz < 4000 Then tr.Runs(r).Font.Size = ClampSingle(sz * f, 1#, 4000#)
            sp = tr.Runs(r).Font.Spacing
            If sp > -1000 And sp < 1000 Then tr.Runs(r).Font.Spacing = ClampSingle(sp * f, -1000#, 1000#)
        Next r
        For p = 1 To tr.Paragraphs.Count
            With tr.Paragraphs(p).ParagraphFormat
                If .LineRuleBefore = msoFalse Then
                    If .SpaceBefore >= 0 And .SpaceBefore < 10000 Then .SpaceBefore = ClampSingle(.SpaceBefore * f, 0#, 10000#)
                End If
                If .LineRuleAfter = msoFalse Then
                    If .SpaceAfter >= 0 And .SpaceAfter < 10000 Then .SpaceAfter = ClampSingle(.SpaceAfter * f, 0#, 10000#)
                End If
                If .LineRuleWithin = msoFalse Then
                    If .SpaceWithin >= 0 And .SpaceWithin < 10000 Then .SpaceWithin = ClampSingle(.SpaceWithin * f, 0#, 10000#)
                End If
            End With
        Next p
    End If
    tf.MarginLeft = ClampSingle(tf.MarginLeft * f, 0#, 1000#)
    tf.MarginRight = ClampSingle(tf.MarginRight * f, 0#, 1000#)
    tf.MarginTop = ClampSingle(tf.MarginTop * f, 0#, 1000#)
    tf.MarginBottom = ClampSingle(tf.MarginBottom * f, 0#, 1000#)
    On Error GoTo 0
End Sub

' ---- 递归采集叶子快照 ----
Private Sub CaptureLeavesRecursive(shp As Shape)
    Dim i As Long, j As Long
    Dim tbl As Table
    Dim wgt As Single

    ' 关键修复：遇到组合只递归子项，绝不记录组合容器自身的 Line / TextFrame2 / Table
    If shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            CaptureLeavesRecursive shp.GroupItems(i)
        Next i
        Exit Sub
    End If

    On Error Resume Next

    If shp.HasTextFrame = msoTrue Then
        CaptureTextFrame shp.TextFrame2
    End If

    If shp.HasTable = msoTrue Then
        Set tbl = shp.Table
        For i = 1 To tbl.Rows.Count
            For j = 1 To tbl.Columns.Count
                CaptureTextFrame tbl.Cell(i, j).Shape.TextFrame2
            Next j
        Next i
    End If

    If IsShapeLineScalable(shp) Then
        wgt = shp.Line.Weight
        mLineCount = mLineCount + 1
        ReDim Preserve mLines(1 To mLineCount)
        Set mLines(mLineCount).Shp = shp
        mLines(mLineCount).Weight = wgt
    End If

    On Error GoTo 0
End Sub

Private Sub CaptureTextFrame(tf As TextFrame2)
    Dim tr As TextRange2
    Dim r As Long, p As Long
    Dim sz As Single, sp As Single
    Dim lr As Long, sv As Single
    Dim idx As Long

    On Error Resume Next
    If tf Is Nothing Then Exit Sub

    mTextCount = mTextCount + 1
    ReDim Preserve mTexts(1 To mTextCount)
    idx = mTextCount

    Set mTexts(idx).TF = tf
    mTexts(idx).OrigAutoSize = tf.AutoSize
    mTexts(idx).HasMargins = False
    mTexts(idx).MarginL = tf.MarginLeft
    mTexts(idx).MarginR = tf.MarginRight
    mTexts(idx).MarginT = tf.MarginTop
    mTexts(idx).MarginB = tf.MarginBottom
    If Err.Number = 0 Then
        If mTexts(idx).MarginL >= 0 And mTexts(idx).MarginR >= 0 And mTexts(idx).MarginT >= 0 And mTexts(idx).MarginB >= 0 Then
            mTexts(idx).HasMargins = True
        End If
    Else
        Err.Clear
    End If

    mTexts(idx).HasText = (tf.HasText = msoTrue)
    If mTexts(idx).HasText Then
        Set tr = tf.TextRange
        mTexts(idx).RunCount = tr.Runs.Count
        If mTexts(idx).RunCount > 0 Then
            ReDim mTexts(idx).Runs(1 To mTexts(idx).RunCount)
            For r = 1 To mTexts(idx).RunCount
                sz = -1: sp = -99999
                Err.Clear
                sz = tr.Runs(r).Font.Size
                If Err.Number = 0 And sz > 0 And sz < 4000 Then
                    mTexts(idx).Runs(r).HasSize = True
                    mTexts(idx).Runs(r).Size = sz
                End If
                Err.Clear
                sp = tr.Runs(r).Font.Spacing
                If Err.Number = 0 And sp > -1000 And sp < 1000 Then
                    mTexts(idx).Runs(r).HasSpacing = True
                    mTexts(idx).Runs(r).Spacing = sp
                End If
            Next r
        End If

        mTexts(idx).ParaCount = tr.Paragraphs.Count
        If mTexts(idx).ParaCount > 0 Then
            ReDim mTexts(idx).Paras(1 To mTexts(idx).ParaCount)
            For p = 1 To mTexts(idx).ParaCount
                With tr.Paragraphs(p).ParagraphFormat
                    Err.Clear
                    lr = .LineRuleBefore
                    sv = .SpaceBefore
                    If Err.Number = 0 And lr = msoFalse And sv >= 0 And sv < 10000 Then
                        mTexts(idx).Paras(p).ScaleBefore = True
                        mTexts(idx).Paras(p).SpaceBefore = sv
                    End If
                    Err.Clear
                    lr = .LineRuleAfter
                    sv = .SpaceAfter
                    If Err.Number = 0 And lr = msoFalse And sv >= 0 And sv < 10000 Then
                        mTexts(idx).Paras(p).ScaleAfter = True
                        mTexts(idx).Paras(p).SpaceAfter = sv
                    End If
                    Err.Clear
                    lr = .LineRuleWithin
                    sv = .SpaceWithin
                    If Err.Number = 0 And lr = msoFalse And sv >= 0 And sv < 10000 Then
                        mTexts(idx).Paras(p).ScaleWithin = True
                        mTexts(idx).Paras(p).SpaceWithin = sv
                    End If
                End With
            Next p
        End If
    End If

    On Error GoTo 0
End Sub

' 严格判断一个非组合形状是否拥有真正可见、可缩放的边框线条
Private Function IsShapeLineScalable(shp As Shape) As Boolean
    Dim lv As Long
    Dim lw As Single
    Dim tr As Single

    On Error GoTo NotScalable
    If shp.Type = msoGroup Then GoTo NotScalable

    lv = shp.Line.Visible
    If lv <> msoTrue Then GoTo NotScalable

    lw = shp.Line.Weight
    If lw <= 0# Or lw >= 1584# Then GoTo NotScalable

    tr = shp.Line.Transparency
    If tr >= 1# Then GoTo NotScalable

    IsShapeLineScalable = True
    Exit Function
NotScalable:
    IsShapeLineScalable = False
End Function

Private Function GetSelectedShapeRange() As ShapeRange
    Dim sr As ShapeRange
    On Error Resume Next
    Set sr = ActiveWindow.Selection.ShapeRange
    On Error GoTo 0
    If sr Is Nothing Then Exit Function
    If sr.Count = 0 Then Exit Function
    Set GetSelectedShapeRange = sr
End Function

Private Function ClampSingle(val As Double, minV As Double, maxV As Double) As Single
    If val < minV Then
        ClampSingle = CSng(minV)
    ElseIf val > maxV Then
        ClampSingle = CSng(maxV)
    Else
        ClampSingle = CSng(val)
    End If
End Function
