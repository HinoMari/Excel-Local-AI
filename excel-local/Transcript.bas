Option Explicit

Private Type ClientRect
    left As Long
    top As Long
    right As Long
    bottom As Long
End Type

Private Declare PtrSafe Function CreateWindowEx Lib "user32" Alias "CreateWindowExW" (ByVal exStyle As Long, ByVal cls As LongPtr, ByVal title As LongPtr, ByVal style As Long, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal parent As LongPtr, ByVal menu As LongPtr, ByVal instance As LongPtr, ByVal param As LongPtr) As LongPtr
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hwnd As LongPtr, ByRef rect As ClientRect) As Long
Private Declare PtrSafe Function MoveWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal repaint As Long) As Long
Private Declare PtrSafe Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hwnd As LongPtr, ByVal msg As Long, ByVal wp As LongPtr, ByVal lp As LongPtr) As LongPtr
Private Declare PtrSafe Function GetStockObject Lib "gdi32" (ByVal index As Long) As LongPtr

Public Sub LayoutTranscript(ByVal form As Object, ByVal box As Object, ByRef handle As LongPtr)
    Dim parent As LongPtr, bounds As ClientRect, sx As Double, sy As Double
    parent = AssistantWindow(form.Caption)
    If parent = 0 Then Exit Sub
    If GetClientRect(parent, bounds) = 0 Then Exit Sub
    If form.InsideWidth <= 0 Or form.InsideHeight <= 0 Then Exit Sub
    sx = bounds.right / form.InsideWidth
    sy = bounds.bottom / form.InsideHeight
    If handle = 0 Then
        ' Child, visible, vertical scrollbar, tab stop, multiline, auto-scroll, read-only.
        handle = CreateWindowEx(&H200, StrPtr("EDIT"), 0, &H50210844, 0, 0, 0, 0, parent, 0, 0, 0)
        If handle = 0 Then Exit Sub
        box.Visible = False
        SendMessage handle, &H30, GetStockObject(17), 0
        UpdateTranscript handle, box.Text
    End If
    MoveWindow handle, CLng(box.left * sx), CLng(box.top * sy), CLng(box.Width * sx), CLng(box.Height * sy), 1
End Sub

Public Sub UpdateTranscript(ByVal handle As LongPtr, ByVal value As String)
    If handle = 0 Then Exit Sub
    SendMessage handle, &HC, 0, StrPtr(value)
    SendMessage handle, &HB1, Len(value), Len(value)
    SendMessage handle, &HB7, 0, 0
End Sub
