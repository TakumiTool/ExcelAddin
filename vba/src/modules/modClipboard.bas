Option Explicit

'==============================================================
' クリップボード（Unicode テキスト）の読み書き
'   MSForms.DataObject はエクスプローラー起動中に文字化けする不具合が
'   あるため Win32 API を使う。
'==============================================================

Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hWndNewOwner As LongPtr) As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function IsClipboardFormatAvailable Lib "user32" (ByVal wFormat As Long) As Long
Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal wFormat As Long) As LongPtr
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal wFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal wFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Private Const CF_UNICODETEXT As Long = 13
Private Const GHND As Long = &H42

Private Function OpenClipboardRetry() As Boolean
    Dim i As Long
    For i = 1 To 20
        If OpenClipboard(0) <> 0 Then
            OpenClipboardRetry = True
            Exit Function
        End If
        Sleep 25
    Next
End Function

Public Function GetClipText() As String
    Dim h As LongPtr, p As LongPtr, n As Long, s As String
    If IsClipboardFormatAvailable(CF_UNICODETEXT) = 0 Then Exit Function
    If Not OpenClipboardRetry() Then Exit Function
    h = GetClipboardData(CF_UNICODETEXT)
    If h <> 0 Then
        p = GlobalLock(h)
        If p <> 0 Then
            n = lstrlenW(p)
            If n > 0 Then
                s = String$(n, vbNullChar)
                CopyMemory StrPtr(s), p, CLngPtr(n) * 2
            End If
            GlobalUnlock h
        End If
    End If
    CloseClipboard
    GetClipText = s
End Function

Public Function SetClipText(ByVal s As String) As Boolean
    Dim h As LongPtr, p As LongPtr
    h = GlobalAlloc(GHND, (CLngPtr(Len(s)) + 1) * 2)
    If h = 0 Then Exit Function
    p = GlobalLock(h)
    If p = 0 Then
        GlobalFree h
        Exit Function
    End If
    If Len(s) > 0 Then CopyMemory p, StrPtr(s), CLngPtr(Len(s)) * 2
    GlobalUnlock h

    If Not OpenClipboardRetry() Then
        GlobalFree h
        Exit Function
    End If
    EmptyClipboard
    If SetClipboardData(CF_UNICODETEXT, h) = 0 Then
        GlobalFree h
    Else
        SetClipText = True
    End If
    CloseClipboard
End Function
