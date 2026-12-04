Option Explicit

'==============================================================
' 参照先一覧（モードレス）
'==============================================================

Private mOrigin As Range
Private mRefs As Collection

Public Sub LoadRefs(ByVal origin As Range, ByVal refs As Collection)
    Dim i As Long, r As Range
    Set mOrigin = origin
    Set mRefs = refs
    lblFormula.Caption = origin.Worksheet.Name & "!" & origin.Address(False, False) & "  の数式：" & _
                         vbCrLf & origin.Formula
    lstRefs.Clear
    For i = 1 To refs.Count
        Set r = refs(i)
        lstRefs.AddItem DisplayAddress(r, origin)
        lstRefs.List(i - 1, 1) = PreviewValue(r)
    Next
    If lstRefs.ListCount > 0 Then lstRefs.ListIndex = 0
End Sub

Private Function DisplayAddress(ByVal r As Range, ByVal origin As Range) As String
    If r.Worksheet.Parent.Name <> origin.Worksheet.Parent.Name Then
        DisplayAddress = "[" & r.Worksheet.Parent.Name & "]" & r.Worksheet.Name & "!" & r.Address(False, False)
    ElseIf r.Worksheet.Name <> origin.Worksheet.Name Then
        DisplayAddress = r.Worksheet.Name & "!" & r.Address(False, False)
    Else
        DisplayAddress = r.Address(False, False)
    End If
End Function

Private Function PreviewValue(ByVal r As Range) As String
    On Error Resume Next
    PreviewValue = r.Cells(1, 1).Text
    If r.CountLarge > 1 Then PreviewValue = PreviewValue & " …（" & r.CountLarge & " セル）"
End Function

Private Sub JumpSelected()
    If mRefs Is Nothing Then Exit Sub
    If lstRefs.ListIndex < 0 Then Exit Sub
    PushHistory mOrigin
    JumpTo mRefs(lstRefs.ListIndex + 1)
End Sub

Private Sub btnJump_Click()
    JumpSelected
End Sub

Private Sub lstRefs_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    JumpSelected
End Sub

Private Sub lstRefs_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyReturn Then JumpSelected
End Sub

Private Sub btnBack_Click()
    If Not mOrigin Is Nothing Then JumpTo mOrigin
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
