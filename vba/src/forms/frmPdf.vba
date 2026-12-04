Option Explicit

'==============================================================
' PDF出力ダイアログ
'==============================================================

Private mLoading As Boolean

Private Sub UserForm_Initialize()
    Dim wb As Workbook
    mLoading = True
    Set wb = ActiveWorkbook

    chkDate.Value = (GetSetting(APP_NAME, "PDF", "UseDate", "1") = "1")
    txtFmt.Text = GetSetting(APP_NAME, "PDF", "DateFormat", "yyyymmdd")
    txtSep.Text = GetSetting(APP_NAME, "PDF", "Separator", "_")
    chkOpen.Value = (GetSetting(APP_NAME, "PDF", "OpenAfter", "0") = "1")
    txtName.Text = BookBaseName(wb)
    txtFolder.Text = DefaultPdfFolder(wb)

    optSelected.Enabled = (ActiveWindow.SelectedSheets.Count > 1)
    optRange.Enabled = (TypeName(ActiveSheet) = "Worksheet")
    If optSelected.Enabled Then
        optSelected.Value = True
    Else
        optActive.Value = True
    End If

    mLoading = False
    UpdatePreview
End Sub

Private Function SelectedTarget() As Long
    If optSelected.Value Then
        SelectedTarget = PDF_SELECTED_SHEETS
    ElseIf optBook.Value Then
        SelectedTarget = PDF_WORKBOOK
    ElseIf optRange.Value Then
        SelectedTarget = PDF_SELECTION
    Else
        SelectedTarget = PDF_ACTIVE_SHEET
    End If
End Function

Private Sub UpdatePreview()
    If mLoading Then Exit Sub
    txtFmt.Enabled = chkDate.Value
    txtSep.Enabled = chkDate.Value
    lblPreview.Caption = "出力ファイル名：" & vbCrLf & _
        BuildPdfFileName(txtName.Text, CBool(chkDate.Value), txtFmt.Text, txtSep.Text)
End Sub

Private Sub chkDate_Click()
    UpdatePreview
End Sub

Private Sub txtFmt_Change()
    UpdatePreview
End Sub

Private Sub txtSep_Change()
    UpdatePreview
End Sub

Private Sub txtName_Change()
    UpdatePreview
End Sub

Private Sub btnBrowse_Click()
    Dim p As String
    p = txtFolder.Text
    If Len(p) > 0 And Right$(p, 1) <> "\" Then p = p & "\"
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "PDFの保存先フォルダを選択"
        .InitialFileName = p
        If .Show = -1 Then txtFolder.Text = .SelectedItems(1)
    End With
End Sub

Private Sub btnOK_Click()
    Dim fso As Object, folder As String, fileName As String, fullPath As String

    Set fso = CreateObject("Scripting.FileSystemObject")
    folder = Trim$(txtFolder.Text)
    If Len(folder) = 0 Or Not fso.FolderExists(folder) Then
        MsgBox "保存先フォルダが見つかりません。", vbExclamation, APP_NAME
        txtFolder.SetFocus
        Exit Sub
    End If
    If Len(Trim$(txtName.Text)) = 0 And Not CBool(chkDate.Value) Then
        MsgBox "ファイル名を入力してください。", vbExclamation, APP_NAME
        txtName.SetFocus
        Exit Sub
    End If

    fileName = BuildPdfFileName(txtName.Text, CBool(chkDate.Value), txtFmt.Text, txtSep.Text)
    fullPath = fso.BuildPath(folder, fileName)
    If fso.FileExists(fullPath) Then
        If MsgBox("同じ名前のファイルが既にあります。上書きしますか？" & vbCrLf & vbCrLf & fullPath, _
                  vbQuestion + vbYesNo + vbDefaultButton2, APP_NAME) <> vbYes Then Exit Sub
    End If

    SaveSetting APP_NAME, "PDF", "UseDate", IIf(chkDate.Value, "1", "0")
    SaveSetting APP_NAME, "PDF", "DateFormat", txtFmt.Text
    SaveSetting APP_NAME, "PDF", "Separator", txtSep.Text
    SaveSetting APP_NAME, "PDF", "OpenAfter", IIf(chkOpen.Value, "1", "0")
    SaveSetting APP_NAME, "PDF", "LastFolder", folder

    Me.Hide
    If ExportPdf(SelectedTarget(), fullPath, CBool(chkOpen.Value)) Then
        ShowStatus "PDFを出力しました：" & fullPath, 10
    End If
    Unload Me
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub
