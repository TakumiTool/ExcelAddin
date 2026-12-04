Option Explicit

'==============================================================
' ビルド専用：ユーザーフォームのレイアウトを生成する
' （build.ps1 から実行され、ビルド後に削除される）
'==============================================================

Private Const FONT_NAME As String = "Meiryo UI"
Private Const FONT_SIZE As Single = 9

Public Sub BuildForms()
    BuildPdfForm
    BuildImageForm
    BuildWarpForm
End Sub

Private Function NewForm(ByVal formName As String, ByVal caption As String, _
                         ByVal w As Single, ByVal h As Single) As Object
    Dim vbc As Object
    Set vbc = ThisWorkbook.VBProject.VBComponents.Add(3)
    vbc.Properties("Caption") = caption
    vbc.Properties("Width") = w
    vbc.Properties("Height") = h
    vbc.Designer.Font.Name = FONT_NAME
    vbc.Designer.Font.Size = FONT_SIZE
    vbc.Name = formName
    Set NewForm = vbc
End Function

Private Function AddCtl(ByVal vbc As Object, ByVal progId As String, ByVal ctlName As String, _
                        ByVal l As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single, _
                        Optional ByVal caption As Variant) As Object
    Dim c As Object
    Set c = vbc.Designer.Controls.Add(progId, ctlName, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    c.Font.Name = FONT_NAME
    c.Font.Size = FONT_SIZE
    If Not IsMissing(caption) Then c.Caption = caption
    Set AddCtl = c
End Function

Private Sub BuildPdfForm()
    Dim f As Object, c As Object
    Set f = NewForm("frmPdf", "PDF出力", 336, 300)

    AddCtl f, "Forms.Label.1", "lblTarget", 12, 10, 300, 14, "出力対象"
    Set c = AddCtl(f, "Forms.OptionButton.1", "optActive", 20, 27, 140, 17, "アクティブシート")
    c.GroupName = "target"
    Set c = AddCtl(f, "Forms.OptionButton.1", "optSelected", 166, 27, 160, 17, "選択中のシート（複数）")
    c.GroupName = "target"
    Set c = AddCtl(f, "Forms.OptionButton.1", "optBook", 20, 46, 140, 17, "ブック全体")
    c.GroupName = "target"
    Set c = AddCtl(f, "Forms.OptionButton.1", "optRange", 166, 46, 160, 17, "選択範囲")
    c.GroupName = "target"

    AddCtl f, "Forms.CheckBox.1", "chkDate", 12, 74, 300, 17, "ファイル名の先頭に日付を付ける"
    AddCtl f, "Forms.Label.1", "lblFmt", 28, 97, 56, 14, "日付の書式"
    AddCtl f, "Forms.TextBox.1", "txtFmt", 88, 94, 100, 18
    AddCtl f, "Forms.Label.1", "lblSep", 200, 97, 36, 14, "区切り"
    AddCtl f, "Forms.TextBox.1", "txtSep", 238, 94, 40, 18

    AddCtl f, "Forms.Label.1", "lblName", 12, 125, 70, 14, "ファイル名"
    AddCtl f, "Forms.TextBox.1", "txtName", 88, 122, 230, 18
    AddCtl f, "Forms.Label.1", "lblFolder", 12, 151, 70, 14, "保存先"
    AddCtl f, "Forms.TextBox.1", "txtFolder", 88, 148, 180, 18
    AddCtl f, "Forms.CommandButton.1", "btnBrowse", 272, 147, 46, 20, "参照..."

    Set c = AddCtl(f, "Forms.Label.1", "lblPreview", 12, 176, 306, 30, "")
    c.WordWrap = True
    c.ForeColor = RGB(0, 84, 166)

    AddCtl f, "Forms.CheckBox.1", "chkOpen", 12, 210, 220, 17, "出力後にPDFを開く"

    Set c = AddCtl(f, "Forms.CommandButton.1", "btnOK", 156, 238, 76, 24, "出力")
    c.Default = True
    Set c = AddCtl(f, "Forms.CommandButton.1", "btnCancel", 242, 238, 76, 24, "キャンセル")
    c.Cancel = True
End Sub

Private Sub BuildImageForm()
    Dim f As Object, c As Object
    Set f = NewForm("frmImage", "画像貼り付け", 306, 312)

    Set c = AddCtl(f, "Forms.Label.1", "lblInfo", 12, 10, 276, 44, _
        "このウィンドウを開いている間、シートにドラッグ＆ドロップ（または Ctrl+V で貼り付け）した画像を、自動でセルに合わせて配置します。")
    c.WordWrap = True

    AddCtl f, "Forms.Label.1", "lblDest", 12, 62, 100, 14, "貼り付け先"
    Set c = AddCtl(f, "Forms.OptionButton.1", "optSelected", 20, 78, 100, 17, "選択セル")
    c.GroupName = "dest"
    Set c = AddCtl(f, "Forms.OptionButton.1", "optDropPos", 124, 78, 164, 17, "ドロップした位置のセル")
    c.GroupName = "dest"

    AddCtl f, "Forms.Label.1", "lblFit", 12, 106, 66, 14, "サイズ"
    Set c = AddCtl(f, "Forms.ComboBox.1", "cboFit", 82, 103, 206, 18)
    c.Style = 2   ' fmStyleDropDownList

    AddCtl f, "Forms.Label.1", "lblPad", 12, 131, 66, 14, "余白 (pt)"
    AddCtl f, "Forms.TextBox.1", "txtPad", 82, 128, 50, 18

    AddCtl f, "Forms.Label.1", "lblNext", 12, 156, 66, 14, "次の貼り付け"
    Set c = AddCtl(f, "Forms.ComboBox.1", "cboNext", 82, 153, 120, 18)
    c.Style = 2

    AddCtl f, "Forms.CommandButton.1", "btnFile", 12, 184, 190, 24, "ファイルを選んで挿入..."

    Set c = AddCtl(f, "Forms.Label.1", "lblStatus", 12, 216, 276, 30, "")
    c.WordWrap = True
    c.ForeColor = RGB(0, 120, 60)

    Set c = AddCtl(f, "Forms.CommandButton.1", "btnClose", 212, 252, 76, 24, "閉じる")
    c.Cancel = True
End Sub

Private Sub BuildWarpForm()
    Dim f As Object, c As Object
    Set f = NewForm("frmWarp", "参照先へワープ", 390, 270)

    Set c = AddCtl(f, "Forms.Label.1", "lblFormula", 12, 8, 356, 32, "")
    c.WordWrap = True

    Set c = AddCtl(f, "Forms.ListBox.1", "lstRefs", 12, 44, 356, 144)
    c.ColumnCount = 2
    c.ColumnWidths = "150 pt;190 pt"

    AddCtl f, "Forms.CommandButton.1", "btnJump", 12, 198, 90, 24, "ジャンプ"
    AddCtl f, "Forms.CommandButton.1", "btnBack", 108, 198, 110, 24, "元のセルへ戻る"
    Set c = AddCtl(f, "Forms.CommandButton.1", "btnClose", 292, 198, 76, 24, "閉じる")
    c.Cancel = True
End Sub
