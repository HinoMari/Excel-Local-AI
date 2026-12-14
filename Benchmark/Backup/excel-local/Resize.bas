Option Explicit

Private Declare PtrSafe Function FindWindowEx Lib "user32" Alias "FindWindowExW" (ByVal parent As LongPtr, ByVal after As LongPtr, ByVal className As LongPtr, ByVal title As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, ByRef processId As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As LongPtr, ByVal index As Long) As Long
Private Declare PtrSafe Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As LongPtr, ByVal index As Long, ByVal value As Long) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal after As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As LongPtr, ByVal buffer As String, ByVal size As Long) As Long
Private Declare PtrSafe Function CreateWindowEx Lib "user32" Alias "CreateWindowExW" (ByVal exStyle As Long, ByVal className As LongPtr, ByVal windowName As LongPtr, ByVal style As Long, ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long, ByVal parent As LongPtr, ByVal menu As LongPtr, ByVal instance As LongPtr, ByVal options As LongPtr) As LongPtr
Private Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryW" (ByVal file As LongPtr) As LongPtr
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function MoveWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long, ByVal repaint As Long) As Long
Private Declare PtrSafe Function SetWindowText Lib "user32" Alias "SetWindowTextW" (ByVal hwnd As LongPtr, ByVal text As LongPtr) As Long
Private Declare PtrSafe Function SendMessage Lib "user32" Alias "SendMessageW" (ByVal hwnd As LongPtr, ByVal message As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function GetStockObject Lib "gdi32" (ByVal objectType As Long) As LongPtr
Private Declare PtrSafe Function RedrawWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal bounds As LongPtr, ByVal region As LongPtr, ByVal flags As Long) As Long
Private Declare PtrSafe Function GetParent Lib "user32" (ByVal hwnd As LongPtr) As LongPtr

Public Function AssistantWindow(ByVal caption As String) As LongPtr
    Dim hwnd As LongPtr, className As String, processId As Long
    Do
        hwnd = FindWindowEx(0, hwnd, 0, StrPtr(caption))
        If hwnd = 0 Then Exit Function
        GetWindowThreadProcessId hwnd, processId
    Loop Until processId = GetCurrentProcessId()
    className = String$(64, vbNullChar)
    If GetClassName(hwnd, className, Len(className)) = 0 Then Exit Function
    If Left$(className, 7) = "Thunder" Then AssistantWindow = hwnd
End Function

Public Sub EnableAssistantResize(ByVal caption As String)
    Const styleIndex As Long = -16
    Const thickFrame As Long = &H40000
    Const updateFrame As Long = &H37
    Dim hwnd As LongPtr, style As Long
    hwnd = AssistantWindow(caption)
    If hwnd = 0 Then Exit Sub
    style = GetWindowLong(hwnd, styleIndex)
    If (style And thickFrame) <> 0 Then Exit Sub
    SetWindowLong hwnd, styleIndex, style Or thickFrame
    SetWindowPos hwnd, 0, 0, 0, 0, 0, updateFrame
End Sub

Public Function OpenTranscript(ByVal caption As String) As LongPtr
    Dim hwnd As LongPtr
    hwnd = AssistantWindow(caption)
    If hwnd = 0 Then Exit Function
    ' Read-only transcript with keyboard focus and selection visible when focus moves.
    OpenTranscript = CreateWindowEx(&H200, StrPtr("EDIT"), 0, &H50210944, 0, 0, 0, 0, hwnd, 0, 0, 0)
    If OpenTranscript <> 0 Then
        SetWindowLong hwnd, -16, GetWindowLong(hwnd, -16) Or &H2000000
        SendMessage OpenTranscript, &H30, GetStockObject(17), 1
        SendMessage OpenTranscript, &HC5, 0, 50000
    End If
End Function

Public Sub LayoutTranscript(ByVal hwnd As LongPtr, ByVal area As Object)
    Dim dpiFactor As Double
    dpiFactor = GetDpiForWindow(hwnd) / 72#
    If dpiFactor = 0 Then dpiFactor = 96# / 72#
    MoveWindow hwnd, CLng(area.Left * dpiFactor), CLng(area.Top * dpiFactor), CLng(area.Width * dpiFactor), CLng(area.Height * dpiFactor), 1
End Sub

Public Sub UpdateTranscript(ByVal hwnd As LongPtr, ByVal value As String)
    SetWindowText hwnd, StrPtr(value & vbCrLf)
    SendMessage hwnd, &HB1, Len(value) + 2, Len(value) + 2
    SendMessage hwnd, &HB7, 0, 0
    SendMessage hwnd, &H115, 7, 0
    RedrawWindow hwnd, 0, 0, &H105
End Sub


Public Function TranscriptAttached(ByVal hwnd As LongPtr, ByVal caption As String) As Boolean
    If hwnd = 0 Then Exit Function
    Dim parent As LongPtr
    parent = GetParent(hwnd)
    TranscriptAttached = parent <> 0 And parent = AssistantWindow(caption)
End Function
