Option Explicit

'==============================================================
' リボンのコールバック
'==============================================================

' --- PDF ---
Public Sub Rb_PdfExport(control As IRibbonControl)
    ShowPdfDialog
End Sub

' --- 画像 ---
Public Sub Rb_ImagePaste(control As IRibbonControl)
    ShowImageTool
End Sub

' --- 条件選択 ---
Public Sub Rb_SelFormulas(control As IRibbonControl)
    SelectByCondition SEL_FORMULAS
End Sub

Public Sub Rb_SelBlanks(control As IRibbonControl)
    SelectByCondition SEL_BLANKS
End Sub

Public Sub Rb_SelColored(control As IRibbonControl)
    SelectByCondition SEL_COLORED
End Sub

Public Sub Rb_SelSameFill(control As IRibbonControl)
    SelectByCondition SEL_SAME_FILL
End Sub

Public Sub Rb_SelSameFontColor(control As IRibbonControl)
    SelectByCondition SEL_SAME_FONT_COLOR
End Sub

Public Sub Rb_SelSameFontSize(control As IRibbonControl)
    SelectByCondition SEL_SAME_FONT_SIZE
End Sub

' --- 結合セル対応コピペ ---
Public Sub Rb_MergeCopy(control As IRibbonControl)
    MergeCopy
End Sub

Public Sub Rb_MergePaste(control As IRibbonControl)
    MergePaste
End Sub

Public Sub Rb_VerticalOrder(control As IRibbonControl, pressed As Boolean)
    SetVerticalOrder pressed
End Sub

Public Sub Rb_VerticalOrder_GetPressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetVerticalOrder()
End Sub

' --- 参照先へワープ ---
Public Sub Rb_Warp(control As IRibbonControl)
    WarpToPrecedent
End Sub

Public Sub Rb_WarpBack(control As IRibbonControl)
    WarpBack
End Sub
