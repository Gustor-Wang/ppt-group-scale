Option Explicit

Private mUpdating As Boolean
Private mCurrentPct As Double
Private mReverted As Boolean

Private Sub UserForm_Initialize()
    mUpdating = True
    mReverted = False
    mCurrentPct = 100#

    With scrScale
        .Min = 10
        .Max = 300
        .SmallChange = 1
        .LargeChange = 10
        .Value = 100
    End With

    optCenter.Value = True
    txtPct.Text = "100"
    UpdateTargetUI
    mUpdating = False
End Sub

Private Sub UserForm_Activate()
    UpdateTargetUI
End Sub

Public Sub ReloadSelection()
    If CaptureSelectionSnapshot() Then
        mUpdating = True
        mCurrentPct = 100#
        scrScale.Value = 100
        txtPct.Text = "100"
        UpdateTargetUI
        mUpdating = False
    Else
        MsgBox "请先在幻灯片中选中要缩放的组合或元素。", vbExclamation, "组合等比缩放"
    End If
End Sub

Private Sub UpdateTargetUI()
    If HasSnapshot() Then
        lblTarget.Caption = "对象：" & GetTargetLabel()
        lblSize.Caption = "尺寸：" & GetOriginalSizeText() & "  →  " & GetScaledSizeText(mCurrentPct / 100#)
    Else
        lblTarget.Caption = "对象：（未选中）"
        lblSize.Caption = "尺寸：—"
    End If
End Sub

Private Function AnchorMode() As Long
    If optTopLeft.Value Then
        AnchorMode = 1
    Else
        AnchorMode = 0
    End If
End Function

Private Sub ApplyPct(pct As Double, Optional syncSlider As Boolean = True, Optional syncText As Boolean = True, Optional restoreAuto As Boolean = False)
    Dim f As Double
    Dim ok As Boolean

    If pct < 1# Then pct = 1#
    If pct > 2000# Then pct = 2000#

    mUpdating = True
    mCurrentPct = pct

    If syncSlider Then
        If pct < scrScale.Min Then
            scrScale.Value = scrScale.Min
        ElseIf pct > scrScale.Max Then
            scrScale.Value = scrScale.Max
        Else
            scrScale.Value = CLng(Round(pct, 0))
        End If
    End If

    If syncText Then
        If Abs(pct - Round(pct, 0)) < 0.001 Then
            txtPct.Text = CStr(CLng(Round(pct, 0)))
        Else
            txtPct.Text = Format$(pct, "0.#")
        End If
    End If

    f = pct / 100#
    ok = ApplySnapshotScale(f, AnchorMode(), restoreAuto)
    If ok Then
        lblSize.Caption = "尺寸：" & GetOriginalSizeText() & "  →  " & GetScaledSizeText(f)
    Else
        lblSize.Caption = "原对象已失效，请重新读取选中"
    End If

    mUpdating = False
End Sub

' ---- 滑块拖动实时预览 ----
Private Sub scrScale_Scroll()
    If mUpdating Then Exit Sub
    ApplyPct CDbl(scrScale.Value), False, True, (scrScale.Value = 100)
End Sub

Private Sub scrScale_Change()
    If mUpdating Then Exit Sub
    ApplyPct CDbl(scrScale.Value), False, True, (scrScale.Value = 100)
End Sub

' ---- 文本框输入 ----
Private Sub txtPct_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then ' Enter
        CommitTextBox
        KeyCode = 0
    End If
End Sub

Private Sub txtPct_AfterUpdate()
    If mUpdating Then Exit Sub
    CommitTextBox
End Sub

Private Sub CommitTextBox()
    Dim s As String
    Dim v As Double

    s = Replace$(Replace$(Replace$(Trim$(txtPct.Text), "%", ""), ChrW$(65285), ""), " ", "")
    If s = "" Then Exit Sub
    If Not IsNumeric(s) Then
        txtPct.Text = Format$(mCurrentPct, "0.#")
        Exit Sub
    End If
    v = CDbl(s)
    If v < 1# Then v = 1#
    If v > 2000# Then v = 2000#
    ApplyPct v, True, True, (Abs(v - 100#) < 0.001)
End Sub

' ---- 微调按钮 ----
Private Sub cmdMinus5_Click()
    ApplyPct mCurrentPct - 5#, True, True, False
End Sub

Private Sub cmdMinus1_Click()
    ApplyPct mCurrentPct - 1#, True, True, False
End Sub

Private Sub cmdPlus1_Click()
    ApplyPct mCurrentPct + 1#, True, True, False
End Sub

Private Sub cmdPlus5_Click()
    ApplyPct mCurrentPct + 5#, True, True, False
End Sub

' ---- 快捷预设按钮 ----
Private Sub cmdP50_Click()
    ApplyPct 50#, True, True, False
End Sub

Private Sub cmdP75_Click()
    ApplyPct 75#, True, True, False
End Sub

Private Sub cmdP80_Click()
    ApplyPct 80#, True, True, False
End Sub

Private Sub cmdP100_Click()
    ApplyPct 100#, True, True, True
End Sub

Private Sub cmdP125_Click()
    ApplyPct 125#, True, True, False
End Sub

Private Sub cmdP150_Click()
    ApplyPct 150#, True, True, False
End Sub

Private Sub cmdP200_Click()
    ApplyPct 200#, True, True, False
End Sub

' ---- 缩放基准切换 ----
Private Sub optCenter_Click()
    If mUpdating Then Exit Sub
    ApplyPct mCurrentPct, False, False, (Abs(mCurrentPct - 100#) < 0.001)
End Sub

Private Sub optTopLeft_Click()
    If mUpdating Then Exit Sub
    ApplyPct mCurrentPct, False, False, (Abs(mCurrentPct - 100#) < 0.001)
End Sub

' ---- 读取当前选中 / 还原 / 完成 / 撤销退出 ----
Private Sub cmdReload_Click()
    ReloadSelection
End Sub

Private Sub cmdReset_Click()
    ApplyPct 100#, True, True, True
End Sub

Private Sub cmdOK_Click()
    ClearSnapshot
    Unload Me
End Sub

Private Sub cmdCancel_Click()
    mReverted = True
    If HasSnapshot() Then
        ApplySnapshotScale 1#, AnchorMode(), True
    End If
    ClearSnapshot
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' 点右上角 X 时保留当前调整结果并清理快照（可用 Ctrl+Z 撤销）
    ClearSnapshot
End Sub
