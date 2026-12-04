Option Explicit

'==============================================================
' 結合セル対応コピペ
'   コピー : 選択範囲の値を「結合セルは1つの値」として読み取り、
'            クリップボードにもテキスト（タブ区切り）で置く。
'   貼り付け: 貼り付け先の結合セルを1つのセルとして扱い、値を順番に格納する。
'     ・範囲を選択している場合 … その範囲のセルに順番に格納
'     ・1セル（1つの結合セル）だけ選択 … コピー元の行・列の形を保って展開
'   非表示の行・列（フィルターで隠れた行など）は飛ばす。
'==============================================================

Private mBufferText As String     ' 直近に本機能でコピーしたテキスト
Private mBuffer As Variant        ' 行ごとの値配列（型を保持）
Private mHasBuffer As Boolean

Private mUndoSheet As Worksheet
Private mUndoItems As Collection

Public Function GetVerticalOrder() As Boolean
    GetVerticalOrder = (GetSetting(APP_NAME, "Paste", "Vertical", "0") = "1")
End Function

Public Sub SetVerticalOrder(ByVal pressed As Boolean)
    SaveSetting APP_NAME, "Paste", "Vertical", IIf(pressed, "1", "0")
End Sub

'--------------------------------------------------------------
' コピー
'--------------------------------------------------------------
Public Sub MergeCopy()
    Dim src As Range, cel As Range, rowVals As Collection
    Dim grid() As Variant, r As Long, c As Long, nRows As Long, nItems As Long
    Dim rowText As String, allText As String

    If Not IsWorksheetActive() Then Exit Sub
    Set src = ActiveWindow.RangeSelection
    If src.Areas.Count > 1 Then
        MsgBox "複数の範囲をまとめてコピーすることはできません。", vbExclamation, APP_NAME
        Exit Sub
    End If
    If src.CountLarge > 200000 Then
        MsgBox "選択範囲が大きすぎます（20万セルまで）。", vbExclamation, APP_NAME
        Exit Sub
    End If

    ReDim grid(1 To src.Rows.Count)
    For r = 1 To src.Rows.Count
        If Not src.Cells(r, 1).EntireRow.Hidden Then
            Set rowVals = New Collection
            rowText = ""
            For c = 1 To src.Columns.Count
                Set cel = src.Cells(r, c)
                If Not cel.EntireColumn.Hidden Then
                    If IsMergeTopLeft(cel) Then
                        rowVals.Add cel.Value
                        If rowVals.Count > 1 Then rowText = rowText & vbTab
                        rowText = rowText & QuoteTsv(CellText(cel))
                    End If
                End If
            Next
            If rowVals.Count > 0 Then
                nRows = nRows + 1
                grid(nRows) = CollectionToArray(rowVals)
                nItems = nItems + rowVals.Count
                allText = allText & rowText & vbCrLf
            End If
        End If
    Next

    If nRows = 0 Then
        MsgBox "コピーできるセルがありません。", vbExclamation, APP_NAME
        Exit Sub
    End If
    ReDim Preserve grid(1 To nRows)

    mBuffer = grid
    mBufferText = allText
    mHasBuffer = True

    Application.CutCopyMode = False
    If Not SetClipText(allText) Then
        MsgBox "クリップボードへの書き込みに失敗しました。", vbExclamation, APP_NAME
        Exit Sub
    End If
    ShowStatus nItems & " 個の値をコピーしました（結合セル対応）。貼り付け先を選んで［順番に貼り付け］を押してください。"
End Sub

Private Function CellText(ByVal cel As Range) As String
    Dim v As Variant
    v = cel.Value
    If IsError(v) Then
        CellText = cel.Text
    ElseIf IsEmpty(v) Then
        CellText = ""
    ElseIf VarType(v) = vbBoolean Then
        CellText = IIf(v, "TRUE", "FALSE")
    Else
        CellText = CStr(v)
    End If
End Function

Private Function QuoteTsv(ByVal s As String) As String
    If InStr(s, vbTab) > 0 Or InStr(s, vbLf) > 0 Or InStr(s, vbCr) > 0 Or Left$(s, 1) = """" Then
        QuoteTsv = """" & Replace(s, """", """""") & """"
    Else
        QuoteTsv = s
    End If
End Function

Private Function CollectionToArray(ByVal col As Collection) As Variant
    Dim a() As Variant, i As Long
    ReDim a(0 To col.Count - 1)
    For i = 1 To col.Count
        a(i - 1) = col(i)
    Next
    CollectionToArray = a
End Function

'--------------------------------------------------------------
' 貼り付け
'--------------------------------------------------------------
Public Sub MergePaste()
    Dim grid As Variant, typed As Boolean, dest As Range
    Dim items As Collection, targets As Collection
    Dim i As Long, n As Long, total As Long, written As Long, errMsg As String

    If Not IsWorksheetActive() Then Exit Sub
    If Not LoadSource(grid, typed) Then
        MsgBox "貼り付ける値がありません。" & vbCrLf & _
               "先に［コピー］ボタン（または Ctrl+C）で値をコピーしてください。", vbExclamation, APP_NAME
        Exit Sub
    End If

    Set dest = ActiveWindow.RangeSelection
    total = CountItems(grid)
    Set mUndoSheet = ActiveSheet
    Set mUndoItems = New Collection

    Application.ScreenUpdating = False
    On Error GoTo EH
    If IsSingleLogicalCell(dest) Then
        written = PasteFromAnchor(dest.Cells(1, 1), grid, typed)
    Else
        Set items = FlattenGrid(grid, GetVerticalOrder())
        Set targets = CollectTargets(dest, GetVerticalOrder(), items.Count)
        n = targets.Count
        If n > items.Count Then n = items.Count
        For i = 1 To n
            WriteCell targets(i), items(i), typed
            written = written + 1
        Next
    End If

Finish:
    On Error GoTo 0
    Application.ScreenUpdating = True
    If mUndoItems.Count > 0 Then
        Application.OnUndo "結合セル対応の貼り付け", MacroName("modMergePaste.UndoMergePaste")
    End If

    If Len(errMsg) > 0 Then
        MsgBox written & " 件を貼り付けたところでエラーが発生しました。" & vbCrLf & vbCrLf & errMsg, vbExclamation, APP_NAME
    ElseIf written < total Then
        MsgBox written & " 件を貼り付けました。" & vbCrLf & _
               "貼り付け先のセルが足りないため、残りの " & (total - written) & " 件は貼り付けていません。", _
               vbInformation, APP_NAME
    Else
        ShowStatus written & " 件の値を貼り付けました（結合セル対応）。元に戻すには Ctrl+Z"
    End If
    Exit Sub
EH:
    errMsg = Err.Description
    Resume Finish
End Sub

' 貼り付け元：本機能でコピーした内容がクリップボードに残っていれば型付きの値、
' それ以外はクリップボードのテキストを使う。
Private Function LoadSource(ByRef grid As Variant, ByRef typed As Boolean) As Boolean
    Dim txt As String
    txt = GetClipText()
    If mHasBuffer Then
        If txt = mBufferText Or Len(txt) = 0 Then
            grid = mBuffer
            typed = True
            LoadSource = True
            Exit Function
        End If
    End If
    If Len(txt) = 0 Then Exit Function
    grid = ParseTsv(txt)
    typed = False
    LoadSource = IsArray(grid)
End Function

Private Function IsSingleLogicalCell(ByVal rng As Range) As Boolean
    If rng.Areas.Count <> 1 Then Exit Function
    If rng.CountLarge = 1 Then
        IsSingleLogicalCell = True
    Else
        IsSingleLogicalCell = (rng.Address = rng.Cells(1, 1).MergeArea.Address)
    End If
End Function

Private Function CountItems(ByVal grid As Variant) As Long
    Dim r As Long
    For r = LBound(grid) To UBound(grid)
        CountItems = CountItems + UBound(grid(r)) - LBound(grid(r)) + 1
    Next
End Function

Private Function FlattenGrid(ByVal grid As Variant, ByVal vertical As Boolean) As Collection
    Dim col As New Collection, r As Long, c As Long, maxC As Long
    If vertical Then
        maxC = -1
        For r = LBound(grid) To UBound(grid)
            If UBound(grid(r)) > maxC Then maxC = UBound(grid(r))
        Next
        For c = 0 To maxC
            For r = LBound(grid) To UBound(grid)
                If c <= UBound(grid(r)) Then col.Add grid(r)(c)
            Next
        Next
    Else
        For r = LBound(grid) To UBound(grid)
            For c = LBound(grid(r)) To UBound(grid(r))
                col.Add grid(r)(c)
            Next
        Next
    End If
    Set FlattenGrid = col
End Function

' 貼り付け先のセル（結合セルは左上のみ）を順番に集める
Private Function CollectTargets(ByVal dest As Range, ByVal vertical As Boolean, ByVal maxCount As Long) As Collection
    Dim col As New Collection, ar As Range, cel As Range
    Dim i As Long, j As Long, nOuter As Long, nInner As Long

    For Each ar In dest.Areas
        If vertical Then
            nOuter = ar.Columns.Count
            nInner = ar.Rows.Count
        Else
            nOuter = ar.Rows.Count
            nInner = ar.Columns.Count
        End If
        For i = 1 To nOuter
            For j = 1 To nInner
                If vertical Then
                    Set cel = ar.Cells(j, i)
                Else
                    Set cel = ar.Cells(i, j)
                End If
                If IsMergeTopLeft(cel) Then
                    If Not IsHiddenCell(cel) Then
                        col.Add cel
                        If col.Count >= maxCount Then GoTo Done
                    End If
                End If
            Next
        Next
    Next
Done:
    Set CollectTargets = col
End Function

' 1セルを起点に、コピー元の行・列の形を保って展開する
Private Function PasteFromAnchor(ByVal anchor As Range, ByVal grid As Variant, ByVal typed As Boolean) As Long
    Dim used As Object, rowCursor As Range, cel As Range, r As Long, c As Long

    Set used = CreateObject("Scripting.Dictionary")
    Set rowCursor = anchor
    For r = LBound(grid) To UBound(grid)
        If r > LBound(grid) Then
            Set rowCursor = StepCell(rowCursor, True, used)
            If rowCursor Is Nothing Then Exit For
        End If
        Set cel = rowCursor
        For c = LBound(grid(r)) To UBound(grid(r))
            If c > LBound(grid(r)) Then
                Set cel = StepCell(cel, False, used)
                If cel Is Nothing Then Exit For
            End If
            WriteCell cel, grid(r)(c), typed
            used(cel.MergeArea.Cells(1, 1).Address) = True
            PasteFromAnchor = PasteFromAnchor + 1
        Next
    Next
End Function

' 下（down=True）または右へ、次の結合範囲に移動する（非表示・書き込み済みは飛ばす）
Private Function StepCell(ByVal cel As Range, ByVal down As Boolean, ByVal used As Object) As Range
    Dim ws As Worksheet, area As Range, nxt As Range, guard As Long
    On Error GoTo Edge
    Set ws = cel.Worksheet
    Set area = cel.MergeArea
    Do
        If down Then
            Set nxt = ws.Cells(area.Row + area.Rows.Count, cel.Column)
        Else
            Set nxt = ws.Cells(cel.Row, area.Column + area.Columns.Count)
        End If
        If Not IsHiddenCell(nxt) And Not used.Exists(nxt.MergeArea.Cells(1, 1).Address) Then
            Set StepCell = nxt
            Exit Function
        End If
        Set cel = nxt
        Set area = nxt.MergeArea
        guard = guard + 1
        If guard > 100000 Then Exit Function
    Loop
Edge:
End Function

Private Sub WriteCell(ByVal cel As Range, ByVal v As Variant, ByVal typed As Boolean)
    Dim tgt As Range
    Set tgt = cel.MergeArea.Cells(1, 1)
    RecordUndo tgt
    If typed Then
        WriteTypedValue tgt, v
    Else
        tgt.Value = v       ' テキストは通常の入力と同じように解釈される
    End If
End Sub

' 型を保ったまま書き込む（"007" のような文字列が数値に変わらないようにする）
Private Sub WriteTypedValue(ByVal tgt As Range, ByVal v As Variant)
    If VarType(v) = vbString Then
        If NeedsQuote(CStr(v)) Then
            tgt.Value = "'" & v
        Else
            tgt.Value = v
        End If
    Else
        tgt.Value = v
    End If
End Sub

Private Function NeedsQuote(ByVal s As String) As Boolean
    If Len(s) = 0 Then Exit Function
    Select Case Left$(s, 1)
    Case "=", "+", "-", "@", "'"
        NeedsQuote = True
    Case Else
        NeedsQuote = IsNumeric(s) Or IsDate(s) Or UCase$(s) = "TRUE" Or UCase$(s) = "FALSE"
    End Select
End Function

'--------------------------------------------------------------
' タブ区切りテキストの解析（Excel のコピー形式。"…" 内の改行・タブに対応）
'--------------------------------------------------------------
Private Function ParseTsv(ByVal s As String) As Variant
    Dim rowsArr() As Variant, nRows As Long, fields As Collection
    Dim i As Long, n As Long, ch As String, cur As String, inQ As Boolean, atStart As Boolean

    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    If Right$(s, 1) = vbLf Then s = Left$(s, Len(s) - 1)
    If Len(s) = 0 Then
        ParseTsv = Empty
        Exit Function
    End If

    Set fields = New Collection
    atStart = True
    n = Len(s)
    i = 1
    Do While i <= n
        ch = Mid$(s, i, 1)
        If inQ Then
            If ch = """" Then
                If i < n And Mid$(s, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQ = False
                End If
            Else
                cur = cur & ch
            End If
        ElseIf ch = """" And atStart Then
            inQ = True
            atStart = False
        ElseIf ch = vbTab Then
            fields.Add cur
            cur = ""
            atStart = True
        ElseIf ch = vbLf Then
            fields.Add cur
            cur = ""
            atStart = True
            nRows = nRows + 1
            ReDim Preserve rowsArr(1 To nRows)
            rowsArr(nRows) = CollectionToArray(fields)
            Set fields = New Collection
        Else
            cur = cur & ch
            atStart = False
        End If
        i = i + 1
    Loop
    fields.Add cur
    nRows = nRows + 1
    ReDim Preserve rowsArr(1 To nRows)
    rowsArr(nRows) = CollectionToArray(fields)

    ParseTsv = rowsArr
End Function

'--------------------------------------------------------------
' 元に戻す（Ctrl+Z）
'--------------------------------------------------------------
Private Sub RecordUndo(ByVal tgt As Range)
    If tgt.HasFormula Then
        mUndoItems.Add Array(tgt.Address, True, tgt.Formula, tgt.NumberFormat)
    Else
        mUndoItems.Add Array(tgt.Address, False, tgt.Value, tgt.NumberFormat)
    End If
End Sub

Public Sub UndoMergePaste()
    Dim i As Long, it As Variant, tgt As Range
    If mUndoSheet Is Nothing Or mUndoItems Is Nothing Then Exit Sub
    On Error Resume Next
    Application.ScreenUpdating = False
    For i = mUndoItems.Count To 1 Step -1
        it = mUndoItems(i)
        Set tgt = mUndoSheet.Range(it(0))
        tgt.NumberFormat = it(3)
        If it(1) Then
            tgt.Formula = it(2)
        Else
            WriteTypedValue tgt, it(2)
        End If
    Next
    Application.ScreenUpdating = True
    Set mUndoSheet = Nothing
    Set mUndoItems = Nothing
End Sub
