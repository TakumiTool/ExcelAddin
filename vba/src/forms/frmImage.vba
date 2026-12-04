Option Explicit

'==============================================================
' 画像貼り付けウィンドウ（モードレス）
'   開いている間、シートにドロップ／貼り付けされた画像をセルに合わせる。
'==============================================================

Private mLoading As Boolean

Private Sub UserForm_Initialize()
    mLoading = True
    With cboFit
        .AddItem "セルに合わせる（縦横比を維持）"
        .AddItem "セルいっぱいに引き伸ばす"
        .AddItem "元のサイズのまま配置"
    End With
    With cboNext
        .AddItem "下のセルへ"
        .AddItem "右のセルへ"
        .AddItem "移動しない"
    End With
    cboFit.ListIndex = ClampIndex(GetSetting(APP_NAME, "Image", "Fit", "0"), 2)
    cboNext.ListIndex = ClampIndex(GetSetting(APP_NAME, "Image", "Next", "0"), 2)
    txtPad.Text = GetSetting(APP_NAME, "Image", "Padding", "2")
    If GetSetting(APP_NAME, "Image", "Dest", "0") = "1" Then
        optDropPos.Value = True
    Else
        optSelected.Value = True
    End If
    mLoading = False

    ApplyOptions
    StartImageWatch
    SetStatus "待機中：画像をシートへドラッグ＆ドロップしてください。"
End Sub

Private Function ClampIndex(ByVal s As String, ByVal maxIdx As Long) As Long
    Dim v As Long
    v = Val(s)
    If v < 0 Or v > maxIdx Then v = 0
    ClampIndex = v
End Function

Private Sub ApplyOptions()
    Dim pad As Double
    If mLoading Then Exit Sub
    pad = Val(txtPad.Text)
    If pad < 0 Then pad = 0
    SetImageOptions cboFit.ListIndex, pad, cboNext.ListIndex, CBool(optDropPos.Value)
    cboNext.Enabled = Not CBool(optDropPos.Value)
    lblNext.Enabled = cboNext.Enabled

    SaveSetting APP_NAME, "Image", "Fit", CStr(cboFit.ListIndex)
    SaveSetting APP_NAME, "Image", "Next", CStr(cboNext.ListIndex)
    SaveSetting APP_NAME, "Image", "Padding", CStr(pad)
    SaveSetting APP_NAME, "Image", "Dest", IIf(optDropPos.Value, "1", "0")
End Sub

Public Sub SetStatus(ByVal msg As String)
    lblStatus.Caption = msg
End Sub

Private Sub cboFit_Change()
    ApplyOptions
End Sub

Private Sub cboNext_Change()
    ApplyOptions
End Sub

Private Sub txtPad_Change()
    ApplyOptions
End Sub

Private Sub optSelected_Click()
    ApplyOptions
End Sub

Private Sub optDropPos_Click()
    ApplyOptions
End Sub

Private Sub btnFile_Click()
    InsertImagesFromDialog
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    StopImageWatch
End Sub

Private Sub UserForm_Terminate()
    StopImageWatch
End Sub
