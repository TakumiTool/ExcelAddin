Option Explicit

'==============================================================
' PDF出力
'==============================================================

Public Const PDF_ACTIVE_SHEET As Long = 0
Public Const PDF_SELECTED_SHEETS As Long = 1
Public Const PDF_WORKBOOK As Long = 2
Public Const PDF_SELECTION As Long = 3

Public Sub ShowPdfDialog()
    Dim f As frmPdf
    If ActiveWorkbook Is Nothing Then
        MsgBox "ブックを開いた状態で実行してください。", vbExclamation, APP_NAME
        Exit Sub
    End If
    Set f = New frmPdf
    f.Show vbModal
    Set f = Nothing
End Sub

' 出力ファイル名を組み立てる（例: 20261204_報告書.pdf）
Public Function BuildPdfFileName(ByVal baseName As String, ByVal useDate As Boolean, _
                                 ByVal dateFormat As String, ByVal separator As String, _
                                 Optional ByVal stamp As Date = 0) As String
    Dim nm As String
    baseName = Trim$(baseName)
    If LCase$(Right$(baseName, 4)) = ".pdf" Then baseName = Left$(baseName, Len(baseName) - 4)
    If stamp = 0 Then stamp = Now
    If Len(Trim$(dateFormat)) = 0 Then dateFormat = "yyyymmdd"

    If useDate Then
        If Len(baseName) = 0 Then
            nm = Format$(stamp, dateFormat)
        Else
            nm = Format$(stamp, dateFormat) & separator & baseName
        End If
    Else
        nm = baseName
    End If
    BuildPdfFileName = SanitizeFileName(nm) & ".pdf"
End Function

' ファイル名に使えない文字を "_" に置き換える
Public Function SanitizeFileName(ByVal s As String) As String
    Dim ch As Variant
    For Each ch In Array("\", "/", ":", "*", "?", """", "<", ">", "|", vbTab, vbCr, vbLf)
        s = Replace(s, ch, "_")
    Next
    SanitizeFileName = Trim$(s)
End Function

' 拡張子を除いたブック名
Public Function BookBaseName(ByVal wb As Workbook) As String
    Dim p As Long
    p = InStrRev(wb.Name, ".")
    If p > 1 Then
        BookBaseName = Left$(wb.Name, p - 1)
    Else
        BookBaseName = wb.Name
    End If
End Function

' 既定の保存先フォルダ（ブックの保存先 → 前回の保存先 → ドキュメント）
Public Function DefaultPdfFolder(ByVal wb As Workbook) As String
    Dim p As String, fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    p = wb.Path
    If Len(p) > 0 And InStr(1, p, "://") = 0 Then
        If fso.FolderExists(p) Then
            DefaultPdfFolder = p
            Exit Function
        End If
    End If

    p = GetSetting(APP_NAME, "PDF", "LastFolder", "")
    If Len(p) > 0 Then
        If fso.FolderExists(p) Then
            DefaultPdfFolder = p
            Exit Function
        End If
    End If

    DefaultPdfFolder = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
End Function

' PDFを出力する
Public Function ExportPdf(ByVal target As Long, ByVal fullPath As String, ByVal openAfter As Boolean) As Boolean
    Dim sh As Object, grp As Object
    On Error GoTo EH

    Select Case target
    Case PDF_ACTIVE_SHEET
        Set sh = ActiveSheet
        Set grp = ActiveWindow.SelectedSheets
        ' 複数シートがグループ選択されているとまとめて出力されるため、一時的に解除
        If grp.Count > 1 Then sh.Select
        sh.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fullPath, Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=openAfter
        If grp.Count > 1 Then
            grp.Select
            sh.Activate
        End If

    Case PDF_SELECTED_SHEETS
        ' グループ選択中のシートは ActiveSheet の出力でまとめて1つのPDFになる
        ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fullPath, Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=openAfter

    Case PDF_WORKBOOK
        ActiveWorkbook.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fullPath, Quality:=xlQualityStandard, _
            IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=openAfter

    Case PDF_SELECTION
        ActiveWindow.RangeSelection.ExportAsFixedFormat Type:=xlTypePDF, Filename:=fullPath, _
            Quality:=xlQualityStandard, IncludeDocProperties:=True, IgnorePrintAreas:=True, _
            OpenAfterPublish:=openAfter
    End Select

    ExportPdf = True
    Exit Function
EH:
    MsgBox "PDFの出力に失敗しました。" & vbCrLf & vbCrLf & Err.Description, vbExclamation, APP_NAME
End Function
