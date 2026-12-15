Option Explicit

Private Declare PtrSafe Function FindWindowEx Lib "user32" Alias "FindWindowExW" (ByVal parent As LongPtr, ByVal after As LongPtr, ByVal className As LongPtr, ByVal title As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hwnd As LongPtr, ByRef processId As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As LongPtr, ByVal index As Long) As Long
Private Declare PtrSafe Function SetWindowLong Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As LongPtr, ByVal index As Long, ByVal value As Long) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal after As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal flags As Long) As Long
Private Declare PtrSafe Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd As LongPtr, ByVal buffer As String, ByVal size As Long) As Long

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
