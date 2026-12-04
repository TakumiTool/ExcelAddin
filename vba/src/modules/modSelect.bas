Option Explicit

'==============================================================
' 条件選択
'   範囲を選択していればその範囲内、単一セルなら使用範囲全体から探す。
'   「同じ〜」はアクティブセルを基準にする。
'==============================================================

Public Const SEL_FORMULAS As Long = 1
Public Const SEL_BLANKS As Long = 2
Public Const SEL_COLORED As Long = 3
Public Const SEL_SAME_FILL As Long = 4
Public Const SEL_SAME_FONT_COLOR As Long = 5
Public Const SEL_SAME_FONT_SIZE As Long = 6

Private mResult As Range
Private mChunk As Range
Private mChunkCount As Long

Private mRefFillNone As Boolean
Private mRefFill As Long
Private mRefFontColor As Variant
Private mRefFontSize As Variant

Public Sub SelectByCondition(ByVal kind As Long)
    Dim scope As Range, found As Range, ref As Range, label As String

    If Not IsWorksheetActive() Then Exit Sub
    Set ref = ActiveCell
    Set scope = GetSearchScope()
    label = KindLabel(kind)
    If scope Is Nothing Then
        MsgBox "検索対象のセルがありません。", vbInformation, APP_NAME
        Exit Sub
    End If

    Select Case kind
    Case SEL_SAME_FILL
        mRefFillNone = (ref.Interior.ColorIndex = xlColorIndexNone)
        mRefFill = ref.Interior.Color
    Case SEL_SAME_FONT_COLOR
        mRefFontColor = ref.Font.Color
        If IsNull(mRefFontColor) Then
            MsgBox "アクティブセルに複数の文字色が混在しているため、基準にできません。", vbExclamation, APP_NAME
            Exit Sub
        End If
    Case SEL_SAME_FONT_SIZE
        mRefFontSize = ref.Font.Size
        If IsNull(mRefFontSize) Then
            MsgBox "アクティブセルに複数の文字サイズが混在しているため、基準にできません。", vbExclamation, APP_NAME
            Exit Sub
        End If
    End Select

    Application.ScreenUpdating = False
    Select Case kind
    Case SEL_FORMULAS
        Set found = SpecialCellsOrNothing(scope, xlCellTypeFormulas)
    Case SEL_BLANKS
        Set found = SpecialCellsOrNothing(scope, xlCellTypeBlanks)
    Case Else
        Set found = ScanCells(scope, kind)
    End Select
    Application.StatusBar = False
    Application.ScreenUpdating = True

    If found Is Nothing Then
        MsgBox "条件（" & label & "）に一致するセルはありません。", vbInformation, APP_NAME
        Exit Sub
    End If

    found.Select
    If Not Intersect(found, ref) Is Nothing Then ref.Activate
    ShowStatus label & "：" & Format$(found.CountLarge, "#,##0") & " 個のセルを選択しました"
End Sub

Private Function KindLabel(ByVal kind As Long) As String
    Select Case kind
    Case SEL_FORMULAS: KindLabel = "数式"
    Case SEL_BLANKS: KindLabel = "空白セル"
    Case SEL_COLORED: KindLabel = "色付きセル"
    Case SEL_SAME_FILL: KindLabel = "同じ背景色"
    Case SEL_SAME_FONT_COLOR: KindLabel = "同じ文字色"
    Case SEL_SAME_FONT_SIZE: KindLabel = "同じ文字サイズ"
    End Select
End Function

Private Function GetSearchScope() As Range
    Dim sel As Range, used As Range
    Set sel = ActiveWindow.RangeSelection
    Set used = ActiveSheet.UsedRange
    If sel.Areas.Count = 1 Then
        If sel.CountLarge = 1 Or sel.Address = sel.Cells(1, 1).MergeArea.Address Then
            Set GetSearchScope = used
            Exit Function
        End If
    End If
    Set GetSearchScope = Intersect(sel, used)
End Function

Private Function SpecialCellsOrNothing(ByVal rng As Range, ByVal cellType As XlCellType) As Range
    On Error Resume Next
    Set SpecialCellsOrNothing = rng.SpecialCells(cellType)
End Function

' セルを1つずつ調べ、行ごとの連続範囲にまとめて Union する
Private Function ScanCells(ByVal scope As Range, ByVal kind As Long) As Range
    Dim ar As Range, ws As Worksheet
    Dim r As Long, c As Long, runStart As Long, nRows As Long, nCols As Long

    Set mResult = Nothing
    Set mChunk = Nothing
    mChunkCount = 0
    Set ws = scope.Worksheet

    For Each ar In scope.Areas
        nRows = ar.Rows.Count
        nCols = ar.Columns.Count
        For r = 1 To nRows
            runStart = 0
            For c = 1 To nCols
                If CellMatches(ar.Cells(r, c), kind) Then
                    If runStart = 0 Then runStart = c
                ElseIf runStart > 0 Then
                    AddFound ws.Range(ar.Cells(r, runStart), ar.Cells(r, c - 1))
                    runStart = 0
                End If
            Next
            If runStart > 0 Then AddFound ws.Range(ar.Cells(r, runStart), ar.Cells(r, nCols))
            If r Mod 200 = 0 Then
                Application.StatusBar = "検索中… " & r & " / " & nRows & " 行"
                DoEvents
            End If
        Next
    Next
    FlushChunk
    Set ScanCells = mResult
End Function

Private Function CellMatches(ByVal cel As Range, ByVal kind As Long) As Boolean
    Dim v As Variant
    Select Case kind
    Case SEL_COLORED
        CellMatches = (cel.Interior.ColorIndex <> xlColorIndexNone)
    Case SEL_SAME_FILL
        If cel.Interior.ColorIndex = xlColorIndexNone Then
            CellMatches = mRefFillNone
        ElseIf Not mRefFillNone Then
            CellMatches = (cel.Interior.Color = mRefFill)
        End If
    Case SEL_SAME_FONT_COLOR
        v = cel.Font.Color
        If Not IsNull(v) Then CellMatches = (v = mRefFontColor)
    Case SEL_SAME_FONT_SIZE
        v = cel.Font.Size
        If Not IsNull(v) Then CellMatches = (v = mRefFontSize)
    End Select
End Function

Private Sub AddFound(ByVal rng As Range)
    If mChunk Is Nothing Then
        Set mChunk = rng
    Else
        Set mChunk = Union(mChunk, rng)
    End If
    mChunkCount = mChunkCount + 1
    If mChunkCount >= 200 Then FlushChunk
End Sub

Private Sub FlushChunk()
    If mChunk Is Nothing Then Exit Sub
    If mResult Is Nothing Then
        Set mResult = mChunk
    Else
        Set mResult = Union(mResult, mChunk)
    End If
    Set mChunk = Nothing
    mChunkCount = 0
End Sub
