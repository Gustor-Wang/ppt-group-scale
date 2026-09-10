Option Explicit

'=========================================================
' 组合等比缩放（含文字）- PowerPoint 加载项
' 作用：缩放组合或多个元素时，同步等比缩放其中的
'       文字字号、字符间距、段间距、文本框边距、线条粗细，
'       保证图片与文字完全对齐、不换行错位。
'=========================================================

' ---- 功能区回调 ----
Public Sub RibbonOnLoad(ribbon As IRibbonUI)
End Sub

Public Sub BtnScaleGroup_Click(control As IRibbonControl)
    ScaleSelectionInteractive
End Sub

' ---- 交互入口：按百分比缩放选中内容 ----
Public Sub ScaleSelectionInteractive()
    Dim sr As ShapeRange
    Dim s As String
    Dim f As Double

    On Error Resume Next
    Set sr = ActiveWindow.Selection.ShapeRange
    On Error GoTo 0
    If sr Is Nothing Then GoTo NoSel
    If sr.Count = 0 Then GoTo NoSel

    s = InputBox("请输入缩放百分比，例如：150 表示放大到 150%，50 表示缩小到 50%。" & vbCrLf & vbCrLf & _
                 "文字字号、行距、文本框边距、线条粗细会随图形一起等比缩放，组合内的图片与文字保持完全对齐。", _
                 "组合等比缩放（含文字）", "150")
    If Trim(s) = "" Then Exit Sub

    s = Replace(Replace(Replace(s, "%", ""), ChrW(65285), ""), " ", "")
    If Not IsNumeric(s) Then
        MsgBox "请输入数字，例如 150。", vbExclamation, "组合等比缩放"
        Exit Sub
    End If

    f = CDbl(s)
    If f >= 20 Then f = f / 100#
    If f < 0.01 Or f > 20 Then
        MsgBox "缩放比例超出范围（支持 1% ~ 2000%）。", vbExclamation, "组合等比缩放"
        Exit Sub
    End If

    ScaleShapeRange sr, f
    Exit Sub
NoSel:
    MsgBox "请先在幻灯片中选中要缩放的组合或多个元素。", vbExclamation, "组合等比缩放"
End Sub

' ---- 供自动化/其他宏调用的接口 ----
Public Sub ScaleSelectionBy(factor As Double)
    Dim sr As ShapeRange
    Set sr = ActiveWindow.Selection.ShapeRange
    ScaleShapeRange sr, factor
End Sub

Public Sub ScaleShapeOnSlide(slideIndex As Long, shapeIndex As Long, factor As Double)
    Dim sr As ShapeRange
    Set sr = ActivePresentation.Slides(slideIndex).Shapes.Range(Array(shapeIndex))
    ScaleShapeRange sr, factor
End Sub

' ---- 核心：缩放一组形状 ----
Private Sub ScaleShapeRange(sr As ShapeRange, f As Double)
    Dim i As Long
    Dim cx As Double, cy As Double

    For i = 1 To sr.Count
        ScaleTextAndStyle sr(i), f
    Next i

    On Error Resume Next
    cx = sr.Left + sr.Width / 2#
    cy = sr.Top + sr.Height / 2#
    For i = 1 To sr.Count
        With sr(i)
            .Left = cx + (.Left - cx) * f
            .Top = cy + (.Top - cy) * f
            .Width = .Width * f
            .Height = .Height * f
        End With
    Next i
End Sub

' ---- 递归缩放文字与样式（几何由顶层统一缩放）----
Private Sub ScaleTextAndStyle(shp As Shape, f As Double)
    Dim i As Long, j As Long, r As Long
    Dim tf As TextFrame2
    Dim tbl As Table
    Dim tr As TextRange2

    On Error Resume Next

    If shp.Type = msoGroup Then
        For i = 1 To shp.GroupItems.Count
            ScaleTextAndStyle shp.GroupItems(i), f
        Next i
    End If

    If shp.HasTextFrame Then
        Set tf = shp.TextFrame2
        ' 先关闭自动调整文字，避免字号变化触发布局重排导致错位
        If tf.AutoSize <> msoAutoSizeNone Then tf.AutoSize = msoAutoSizeNone
        If tf.HasText Then
            Set tr = tf.TextRange
            For r = 1 To tr.Runs.Count
                If tr.Runs(r).Font.Size > 0 Then tr.Runs(r).Font.Size = tr.Runs(r).Font.Size * f
                tr.Runs(r).Font.Spacing = tr.Runs(r).Font.Spacing * f
            Next r
            If Not tr.ParagraphFormat.LineRuleBefore Then tr.ParagraphFormat.SpaceBefore = tr.ParagraphFormat.SpaceBefore * f
            If Not tr.ParagraphFormat.LineRuleAfter Then tr.ParagraphFormat.SpaceAfter = tr.ParagraphFormat.SpaceAfter * f
            If Not tr.ParagraphFormat.LineRuleWithin Then tr.ParagraphFormat.SpaceWithin = tr.ParagraphFormat.SpaceWithin * f
        End If
        tf.MarginLeft = tf.MarginLeft * f
        tf.MarginRight = tf.MarginRight * f
        tf.MarginTop = tf.MarginTop * f
        tf.MarginBottom = tf.MarginBottom * f
    End If

    If shp.HasTable Then
        Set tbl = shp.Table
        For i = 1 To tbl.Rows.Count
            For j = 1 To tbl.Columns.Count
                Set tr = tbl.Cell(i, j).Shape.TextFrame2.TextRange
                For r = 1 To tr.Runs.Count
                    If tr.Runs(r).Font.Size > 0 Then tr.Runs(r).Font.Size = tr.Runs(r).Font.Size * f
                Next r
            Next j
        Next i
    End If

    If shp.Line.Visible Then
        shp.Line.Weight = shp.Line.Weight * f
    End If
End Sub
