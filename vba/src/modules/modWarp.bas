Option Explicit

'==============================================================
' 数式の参照先へワープ
'   参照先が1つなら直接移動、複数なら一覧から選んで移動する。
'   別シート・別ブック（開いているもの）の参照にも対応。
'==============================================================

Private mHistory As Collection

Public Sub WarpToPrecedent()
    Dim origin As Range, refs As Collection

    If Not IsWorksheetActive() Then Exit Sub
    Set origin = ActiveCell
    If Not origin.HasFormula Then
        MsgBox "アクティブセルに数式がありません。", vbInformation, APP_NAME
        Exit Sub
    End If

    Set refs = GetPrecedents(origin)
    If refs.Count = 0 Then
        MsgBox "参照先のセルが見つかりませんでした。" & vbCrLf & vbCrLf & _
               "※ 定数だけの数式、INDIRECT 等の間接参照、閉じているブックへの参照は辿れません。", _
               vbInformation, APP_NAME
        Exit Sub
    End If

    If refs.Count = 1 Then
        PushHistory origin
        JumpTo refs(1)
    Else
        frmWarp.LoadRefs origin, refs
        frmWarp.Show vbModeless
    End If
End Sub

' 参照元トレース矢印を辿って直接の参照先を集める
Public Function GetPrecedents(ByVal origin As Range) As Collection
    Dim result As New Collection, seen As Object
    Dim arrowNum As Long, linkNum As Long, found As Boolean
    Dim tgt As Range, key As String, prevKey As String, originKey As String
    Dim su As Boolean

    Set seen = CreateObject("Scripting.Dictionary")
    originKey = origin.Address(External:=True)
    su = Application.ScreenUpdating
    Application.ScreenUpdating = False

    On Error Resume Next
    origin.Worksheet.ClearArrows
    origin.ShowPrecedents
    If Err.Number <> 0 Then GoTo Done

    For arrowNum = 1 To 200
        found = False
        prevKey = ""
        For linkNum = 1 To 200
            Application.Goto origin
            Err.Clear
            origin.NavigateArrow True, arrowNum, linkNum
            If Err.Number <> 0 Then Exit For
            If TypeName(Selection) <> "Range" Then Exit For
            Set tgt = Selection
            key = tgt.Address(External:=True)
            If key = originKey Or key = prevKey Then Exit For
            found = True
            prevKey = key
            If Not seen.Exists(key) Then
                seen.Add key, True
                result.Add tgt
            End If
        Next
        If Not found Then Exit For
    Next

Done:
    Err.Clear
    origin.Worksheet.ClearArrows
    Application.Goto origin
    Application.ScreenUpdating = su
    On Error GoTo 0
    Set GetPrecedents = result
End Function

Public Sub JumpTo(ByVal rng As Range)
    On Error GoTo EH
    If rng.Worksheet.Visible <> xlSheetVisible Then
        MsgBox "参照先のシート「" & rng.Worksheet.Name & "」は非表示のため移動できません。", vbExclamation, APP_NAME
        Exit Sub
    End If
    Application.Goto rng
    Exit Sub
EH:
    MsgBox "移動できませんでした。" & vbCrLf & Err.Description, vbExclamation, APP_NAME
End Sub

Public Sub PushHistory(ByVal r As Range)
    Dim last As Range
    If mHistory Is Nothing Then Set mHistory = New Collection
    If mHistory.Count > 0 Then
        Set last = mHistory(mHistory.Count)
        If SameRange(last, r) Then Exit Sub
    End If
    mHistory.Add r
    If mHistory.Count > 50 Then mHistory.Remove 1
End Sub

Private Function SameRange(ByVal a As Range, ByVal b As Range) As Boolean
    On Error Resume Next
    SameRange = (a.Address(External:=True) = b.Address(External:=True))
End Function

' 直前のワープ元へ戻る
Public Sub WarpBack()
    Dim r As Range, addr As String
    If Not mHistory Is Nothing Then
        Do While mHistory.Count > 0
            Set r = mHistory(mHistory.Count)
            mHistory.Remove mHistory.Count
            addr = ""
            On Error Resume Next
            addr = r.Address(External:=True)     ' ブックが閉じられていれば失敗する
            On Error GoTo 0
            If Len(addr) > 0 Then
                JumpTo r
                Exit Sub
            End If
        Loop
    End If
    MsgBox "戻り先の履歴がありません。", vbInformation, APP_NAME
End Sub
