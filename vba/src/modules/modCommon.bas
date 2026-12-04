Option Explicit

'==============================================================
' 共通処理
'==============================================================

Public Const APP_NAME As String = "ExcelTools"

Private mStatusClearAt As Date

' OnTime / OnUndo に渡すマクロ名（アドイン内のプロシージャを確実に指す）
Public Function MacroName(ByVal proc As String) As String
    MacroName = "'" & ThisWorkbook.Name & "'!" & proc
End Function

' ワークシートがアクティブかどうか
Public Function IsWorksheetActive(Optional ByVal showMessage As Boolean = True) As Boolean
    If Not ActiveWorkbook Is Nothing Then
        If TypeName(ActiveSheet) = "Worksheet" Then
            IsWorksheetActive = True
            Exit Function
        End If
    End If
    If showMessage Then
        MsgBox "ワークシートを表示した状態で実行してください。", vbExclamation, APP_NAME
    End If
End Function

' ステータスバーに一定時間メッセージを表示
Public Sub ShowStatus(ByVal msg As String, Optional ByVal seconds As Long = 6)
    On Error Resume Next
    Application.StatusBar = msg
    If mStatusClearAt <> 0 Then
        Application.OnTime mStatusClearAt, MacroName("modCommon.ClearStatus"), , False
    End If
    mStatusClearAt = Now + TimeSerial(0, 0, seconds)
    Application.OnTime mStatusClearAt, MacroName("modCommon.ClearStatus")
End Sub

Public Sub ClearStatus()
    mStatusClearAt = 0
    Application.StatusBar = False
End Sub

' 結合セルの左上セル（または結合されていないセル）か
Public Function IsMergeTopLeft(ByVal cel As Range) As Boolean
    If cel.MergeCells Then
        IsMergeTopLeft = (cel.MergeArea.Row = cel.Row And cel.MergeArea.Column = cel.Column)
    Else
        IsMergeTopLeft = True
    End If
End Function

' 非表示の行・列にあるセルか
Public Function IsHiddenCell(ByVal cel As Range) As Boolean
    IsHiddenCell = cel.EntireRow.Hidden Or cel.EntireColumn.Hidden
End Function
