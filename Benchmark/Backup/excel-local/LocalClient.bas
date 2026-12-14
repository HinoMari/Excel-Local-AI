Option Explicit

Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)

Private Const SettingsRoot As String = "HKEY_CURRENT_USER\Software\ExcelAIAssistantLocal\"
Private Const Host As String = "http://127.0.0.1:"

Public Function LocalSetting(ByVal key As String, ByVal defaultValue As String) As String
    On Error GoTo Missing
    LocalSetting = CStr(CreateObject("WScript.Shell").RegRead(SettingsRoot & key))
    If Len(LocalSetting) = 0 Then LocalSetting = defaultValue
    Exit Function
Missing:
    LocalSetting = defaultValue
End Function

Public Function LocalPort() As String
    LocalPort = LocalSetting("Port", "1234")
End Function

Public Function LocalModel() As String
    LocalModel = LocalSetting("Model", "excel-qwen3-4b")
End Function

Public Function ValidPort(ByVal port As String) As Boolean
    If Len(port) = 0 Or Len(port) > 5 Or port Like "*[!0-9]*" Then Exit Function
    ValidPort = CLng(port) > 0 And CLng(port) <= 65535
End Function

Public Sub SaveLocalConnection(ByVal port As String, ByVal model As String)
    If Not ValidPort(port) Or Len(Trim$(model)) = 0 Then Err.Raise 5
    Dim shell As Object
    Set shell = CreateObject("WScript.Shell")
    shell.RegWrite SettingsRoot & "Port", port, "REG_SZ"
    shell.RegWrite SettingsRoot & "Model", model, "REG_SZ"
End Sub

Private Function LocalHttp(ByVal verb As String, ByVal port As String, ByVal path As String, Optional ByVal body As String, Optional ByVal progress As Object) As String
    If Not ValidPort(port) Then Err.Raise 5
    Dim http As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.SetTimeouts 1500, 1500, 5000, 45000
    http.Open verb, Host & port & path, verb = "POST"
    http.SetProxy 1
    If verb = "POST" Then
        http.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
        http.Send body
        Dim deadline As Date
        deadline = DateAdd("s", 90, Now)
        Do While http.readyState <> 4
            If Now >= deadline Then
                http.Abort
                Err.Raise vbObjectError + 43, , "Модель не ответила за 90 секунд."
            End If
            If Not progress Is Nothing Then progress.UpdateElapsed
            DoEvents
            Sleep 25
        Loop
    Else
        http.Send
    End If
    If http.Status <> 200 Then Err.Raise vbObjectError + 42, , "HTTP " & http.Status
    LocalHttp = http.ResponseText
End Function

Public Function LoadedModels(ByVal port As String) As Collection
    Dim json As String, lists As Object, ids As Object, block As Object, model As Object
    json = LocalHttp("GET", port, "/api/v1/models")
    Set lists = CreateObject("VBScript.RegExp")
    lists.Global = True
    lists.Pattern = """loaded_instances""\s*:\s*\[([^\]]*)\]"
    Set ids = CreateObject("VBScript.RegExp")
    ids.Global = True
    ids.Pattern = """id""\s*:\s*""([^""\\]+)"""
    Set LoadedModels = New Collection
    For Each block In lists.Execute(json)
        For Each model In ids.Execute(block.SubMatches(0))
            LoadedModels.Add CStr(model.SubMatches(0))
        Next model
    Next block
End Function

Public Function ConnectionMessage(ByVal port As String, ByVal model As String, ByRef ready As Boolean) As String
    On Error GoTo Unavailable
    Dim items As Collection, item As Variant
    ready = False
    Set items = LoadedModels(port)
    For Each item In items
        If item = model Then
            ready = True
            ConnectionMessage = "Подключено  ·  " & model
            Exit Function
        End If
    Next item
    ConnectionMessage = "Загрузите модель в LM Studio. Проверка повторится при отправке."
    Exit Function
Unavailable:
    ready = False
    ConnectionMessage = "Запустите сервер LM Studio. Проверка повторится при отправке."
End Function

Public Function SendLocalRequest(ByVal request As String, ByVal analysisOnly As Boolean, Optional ByVal progress As Object) As String
    Dim context As String
    If HasExplicitSelection() Then
        context = GetSelectedData()
    Else
        context = WorkbookContext(Application.ActiveWorkbook)
    End If
    SendLocalRequest = ReadLocalReply(LocalHttp("POST", LocalPort(), "/v1/chat/completions", LocalPayload(request, context, LocalModel(), analysisOnly), progress))
End Function
