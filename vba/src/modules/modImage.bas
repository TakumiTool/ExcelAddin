Option Explicit

'==============================================================
' 画像貼り付け
'   「画像貼り付け」ウィンドウを開いている間、シートにドラッグ＆ドロップ
'   （または Ctrl+V）された画像を検出し、選択セルに合わせて配置する。
'==============================================================

Public Const IMG_FIT_KEEP_ASPECT As Long = 0
Public Const IMG_FIT_STRETCH As Long = 1
Public Const IMG_FIT_NONE As Long = 2

Public Const IMG_NEXT_DOWN As Long = 0
Public Const IMG_NEXT_RIGHT As Long = 1
Public Const IMG_NEXT_NONE As Long = 2

Private mFit As Long
Private mPad As Double
Private mNextDir As Long
Private mUseDropPos As Boolean

Private mWatching As Boolean
Private mNextTick As Date
Private mSheetKey As String
Private mKnownIds As Object       ' Scripting.Dictionary: 既知の図形ID
Private mKnownCount As Long

Public Sub ShowImageTool()
    If Not IsWorksheetActive() Then Exit Sub
    frmImage.Show vbModeless
End Sub

Public Sub SetImageOptions(ByVal fitMode As Long, ByVal padding As Double, _
                           ByVal nextDir As Long, ByVal useDropPos As Boolean)
    mFit = fitMode
    mPad = padding
    mNextDir = nextDir
    mUseDropPos = useDropPos
End Sub

'--------------------------------------------------------------
' 監視（1秒ごとに新しく追加された画像を探す）
'--------------------------------------------------------------
Public Sub StartImageWatch()
    StopImageWatch
    mWatching = True
    ResetBaseline
    ScheduleTick
End Sub

Public Sub StopImageWatch()
    mWatching = False
    On Error Resume Next
    If mNextTick <> 0 Then
        Application.OnTime mNextTick, MacroName("modImage.ImageWatchTick"), , False
    End If
    mNextTick = 0
End Sub

Private Sub ScheduleTick()
    mNextTick = Now + TimeSerial(0, 0, 1)
    Application.OnTime mNextTick, MacroName("modImage.ImageWatchTick")
End Sub

Public Sub ImageWatchTick()
    mNextTick = 0
    If Not mWatching Then Exit Sub
    On Error Resume Next
    CheckNewPictures
    On Error GoTo 0
    If mWatching Then ScheduleTick
End Sub

Private Function SheetKey(ByVal ws As Worksheet) As String
    SheetKey = ws.Parent.FullName & "|" & ws.Name
End Function

Private Sub ResetBaseline()
    Dim shp As Shape, ws As Worksheet
    Set mKnownIds = CreateObject("Scripting.Dictionary")
    mSheetKey = ""
    mKnownCount = 0
    If Not IsWorksheetActive(False) Then Exit Sub
    Set ws = ActiveSheet
    mSheetKey = SheetKey(ws)
    For Each shp In ws.Shapes
        mKnownIds(CStr(shp.ID)) = True
    Next
    mKnownCount = ws.Shapes.Count
End Sub

Private Sub MarkKnown(ByVal shp As Shape)
    If mKnownIds Is Nothing Then Exit Sub
    If SheetKey(shp.Parent) <> mSheetKey Then Exit Sub
    mKnownIds(CStr(shp.ID)) = True
    mKnownCount = shp.Parent.Shapes.Count
End Sub

Private Sub CheckNewPictures()
    Dim ws As Worksheet, shp As Shape, newShapes As Collection

    If Not IsWorksheetActive(False) Then Exit Sub
    Set ws = ActiveSheet
    If mKnownIds Is Nothing Or SheetKey(ws) <> mSheetKey Then
        ResetBaseline           ' シートが切り替わったら基準を取り直す
        Exit Sub
    End If
    If ws.Shapes.Count = mKnownCount Then Exit Sub

    Set newShapes = New Collection
    For Each shp In ws.Shapes
        If Not mKnownIds.Exists(CStr(shp.ID)) Then
            mKnownIds(CStr(shp.ID)) = True
            If IsPictureShape(shp) Then newShapes.Add shp
        End If
    Next
    mKnownCount = ws.Shapes.Count
    If newShapes.Count = 0 Then Exit Sub

    PlaceShapes newShapes
End Sub

Private Function IsPictureShape(ByVal shp As Shape) As Boolean
    Select Case shp.Type
    Case msoPicture, msoLinkedPicture, 28, 29   ' 28/29 = msoGraphic / msoLinkedGraphic (SVG)
        IsPictureShape = True
    End Select
End Function

Private Sub PlaceShapes(ByVal shapes As Collection)
    Dim shp As Shape, target As Range, i As Long

    Application.ScreenUpdating = False
    Set target = ActiveWindow.RangeSelection.Cells(1, 1)
    For i = 1 To shapes.Count
        Set shp = shapes(i)
        If mUseDropPos Then
            Set target = shp.TopLeftCell
            FitShapeToCell shp, target
        Else
            FitShapeToCell shp, target
            If i < shapes.Count Or mNextDir <> IMG_NEXT_NONE Then Set target = NextTarget(target)
        End If
    Next
    ' 図形の選択を解除し、次の貼り付け先セルを選択しておく
    target.MergeArea.Select
    Application.ScreenUpdating = True

    NotifyForm shapes.Count & " 枚の画像を貼り付けました（" & Format$(Time, "hh:nn:ss") & "）"
End Sub

' 次の貼り付け先（結合セル・非表示行列を考慮）
Private Function NextTarget(ByVal cel As Range) As Range
    Dim area As Range, nxt As Range, guard As Long
    Set NextTarget = cel
    If mNextDir = IMG_NEXT_NONE Then Exit Function
    On Error GoTo Edge
    Set area = cel.MergeArea
    Do
        If mNextDir = IMG_NEXT_RIGHT Then
            Set nxt = cel.Worksheet.Cells(cel.Row, area.Column + area.Columns.Count)
        Else
            Set nxt = cel.Worksheet.Cells(area.Row + area.Rows.Count, cel.Column)
        End If
        If Not IsHiddenCell(nxt) Then Exit Do
        Set cel = nxt
        Set area = nxt.MergeArea
        guard = guard + 1
        If guard > 100000 Then Exit Function
    Loop
    Set NextTarget = nxt.MergeArea.Cells(1, 1)
Edge:
End Function

' 図形をセル（結合セルなら結合範囲）に合わせる
Public Sub FitShapeToCell(ByVal shp As Shape, ByVal cel As Range)
    Dim area As Range
    Dim L As Double, T As Double, W As Double, H As Double
    Dim ratio As Double, nw As Double, nh As Double

    Set area = cel.MergeArea
    L = area.Left + mPad
    T = area.Top + mPad
    W = area.Width - mPad * 2
    H = area.Height - mPad * 2
    If W < 2 Then W = 2
    If H < 2 Then H = 2

    shp.LockAspectRatio = msoFalse
    Select Case mFit
    Case IMG_FIT_STRETCH
        shp.Left = L
        shp.Top = T
        shp.Width = W
        shp.Height = H
    Case IMG_FIT_NONE
        shp.Left = L
        shp.Top = T
    Case Else
        ratio = shp.Width / shp.Height
        If W / H > ratio Then
            nh = H
            nw = H * ratio
        Else
            nw = W
            nh = W / ratio
        End If
        shp.Width = nw
        shp.Height = nh
        shp.Left = L + (W - nw) / 2
        shp.Top = T + (H - nh) / 2
        shp.LockAspectRatio = msoTrue
    End Select
    shp.Placement = xlMoveAndSize
End Sub

'--------------------------------------------------------------
' ファイルを選択して挿入
'--------------------------------------------------------------
Public Sub InsertImagesFromDialog()
    Const FILTER As String = "画像ファイル (*.png;*.jpg;*.jpeg;*.gif;*.bmp;*.tif;*.tiff;*.emf;*.wmf;*.svg;*.webp;*.ico)," & _
        "*.png;*.jpg;*.jpeg;*.gif;*.bmp;*.tif;*.tiff;*.emf;*.wmf;*.svg;*.webp;*.ico,すべてのファイル (*.*),*.*"
    Dim files As Variant
    If Not IsWorksheetActive() Then Exit Sub
    files = Application.GetOpenFilename(FILTER, 1, "貼り付ける画像を選択（複数選択可）", , True)
    If Not IsArray(files) Then Exit Sub
    InsertImageFiles files
End Sub

Public Sub InsertImageFiles(ByVal files As Variant)
    Dim ws As Worksheet, target As Range, shp As Shape, i As Long, ok As Long, failed As String

    SortStrings files
    Set ws = ActiveSheet
    Set target = ActiveWindow.RangeSelection.Cells(1, 1)
    Application.ScreenUpdating = False
    For i = LBound(files) To UBound(files)
        Set shp = Nothing
        On Error Resume Next
        Set shp = ws.Shapes.AddPicture(CStr(files(i)), msoFalse, msoTrue, target.Left, target.Top, -1, -1)
        On Error GoTo 0
        If shp Is Nothing Then
            failed = failed & vbCrLf & CStr(files(i))
        Else
            MarkKnown shp
            FitShapeToCell shp, target
            ok = ok + 1
            If i < UBound(files) Or mNextDir <> IMG_NEXT_NONE Then Set target = NextTarget(target)
        End If
    Next
    target.MergeArea.Select
    Application.ScreenUpdating = True

    NotifyForm ok & " 枚の画像を貼り付けました（" & Format$(Time, "hh:nn:ss") & "）"
    If Len(failed) > 0 Then
        MsgBox "次のファイルは画像として読み込めませんでした。" & failed, vbExclamation, APP_NAME
    End If
End Sub

Private Sub SortStrings(ByRef a As Variant)
    Dim i As Long, j As Long, tmp As Variant
    For i = LBound(a) To UBound(a) - 1
        For j = i + 1 To UBound(a)
            If StrComp(a(j), a(i), vbTextCompare) < 0 Then
                tmp = a(i): a(i) = a(j): a(j) = tmp
            End If
        Next
    Next
End Sub

Private Sub NotifyForm(ByVal msg As String)
    Dim f As Object
    For Each f In VBA.UserForms
        If TypeName(f) = "frmImage" Then f.SetStatus msg
    Next
End Sub
