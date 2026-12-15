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
    If verb = "POST" Then
        ' Let the form cancel first so the HTTP layer does not time out mid-generation.
        http.SetTimeouts 1500, 1500, 5000, 95000
    Else
        http.SetTimeouts 1500, 1500, 3000, 5000
    End If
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

Public Function SendLocalRequest(ByVal request As String, ByVal analysisOnly As Boolean, Optional ByVal progress As Object, Optional ByVal previousTurn As String, Optional ByVal hasSavedFilter As Boolean) As String
    Dim context As String
    If HasExplicitSelection() Then
        context = GetSelectedData()
        Dim refs As String
        refs = ReferencedCells(Application.Selection, request)
        If Len(refs) > 0 Then context = context & vbCrLf & "Точные адреса из вопроса:" & refs
        If Selection.Columns.Count > 10 Then context = context & vbCrLf & "Видны только первые 10 столбцов."
    Else
        context = WorkbookContext(Application.ActiveWorkbook)
    End If
    Dim schema As String
    If analysisOnly And HasExplicitSelection() Then schema = TableQuery(Application.Selection, request, hasSavedFilter)
    If Len(schema) > 0 Then
        context = schema
    End If
    If analysisOnly And Len(schema) = 0 And Len(previousTurn) > 0 Then
        context = context & vbCrLf & "Предыдущая реплика для уточнения ссылок. Сверяй её с текущими данными:" & vbCrLf & previousTurn
    End If
    Dim response As String
    response = LocalHttp("POST", LocalPort(), "/v1/chat/completions", LocalPayload(request, context, LocalModel(), analysisOnly), progress)
    If InStr(Replace(response, " ", ""), """finish_reason"":""length""") > 0 Then
        SendLocalRequest = "Модель не закончила ответ. Сузьте вопрос или диапазон."
        Exit Function
    End If
    SendLocalRequest = ReadLocalReply(response)
    If Len(schema) > 0 Then
        If InStr(1, request, " или ", vbTextCompare) > 0 Then
            SendLocalRequest = "Для альтернативных условий нужны отдельные расчёты. Уточните один набор условий."
            Exit Function
        End If
        Dim prefix As String
        SendLocalRequest = Trim$(SendLocalRequest)
        If UCase$(Left$(SendLocalRequest, 12)) = "EXCEL_QUERY:" Then SendLocalRequest = Mid$(SendLocalRequest, 13)
        prefix = UCase$(Split(SendLocalRequest & "|", "|")(0))
        Dim action As String
        action = Mid$(Split(schema, vbCrLf)(0), 13)
        If action = "AGG" Then
            Select Case prefix
                Case "SUM", "MIN", "MAX", "AVG": action = prefix
            End Select
        End If
        If prefix <> action Or action = "AGG" Or InStr(SendLocalRequest, "|") = 0 Then
            SendLocalRequest = "Не удалось определить условия расчёта. Уточните столбцы и критерии."
        End If
    ElseIf analysisOnly And HasExplicitSelection() Then
        If Selection.Rows.Count > 30 Or Selection.Columns.Count > 10 Then
            If InStr(SendLocalRequest, "|") = 0 Then SendLocalRequest = SendLocalRequest & vbCrLf & "Ответ по фрагменту. Модель видит до 30 строк и 10 столбцов плюс названные ячейки."
        End If
    End If
End Function

Private Function ReferencedCells(ByVal area As Range, ByVal request As String) As String
    Dim pattern As Object, hit As Object, cell As Range, key As String, value As Variant
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.Global = True
    pattern.IgnoreCase = True
    pattern.Pattern = "(^|[^A-Za-z0-9_!])([$]?[A-Z]{1,3}[$]?[1-9][0-9]{0,6})(?![A-Za-z0-9_])"
    For Each hit In pattern.Execute(request)
        key = hit.SubMatches(1)
        Set cell = Nothing
        On Error Resume Next
        Set cell = area.Parent.Range(key)
        On Error GoTo 0
        If Not cell Is Nothing Then
            If Not Application.Intersect(cell, area) Is Nothing Then
                value = cell.Value
                If IsError(value) Then value = "#Ошибка"
                ReferencedCells = ReferencedCells & " " & key & "=" & Left$(CStr(value), 60)
            End If
        End If
        If Len(ReferencedCells) > 500 Then Exit For
    Next hit
End Function

Private Function TableQuery(ByVal area As Range, ByVal request As String, ByVal hasSavedFilter As Boolean) As String
    Dim probe As Object, col As Long, heading As Variant, fields As String, op As String
    If area.Areas.Count <> 1 Or area.Rows.Count < 2 Or area.Columns.Count > 64 Then Exit Function
    Set probe = CreateObject("VBScript.RegExp")
    probe.IgnoreCase = True
    probe.Pattern = "(^|[^A-Z0-9])[$]?[A-Z]{1,3}[$]?[0-9]+"
    If probe.Test(request) Then Exit Function
    probe.Pattern = "(сколько|количество|число строк|подсчитай|посчитай).*(услови|строк|заказ|запис|товар|статус|скидк)"
    If probe.Test(request) Then op = "COUNT"
    probe.Pattern = "(для кода|по коду|для артикула|по артикулу)\s*[0-9]+"
    If probe.Test(request) Then op = "LOOKUP"
    probe.Pattern = "^(максимум|минимум|максимальная цена|минимальная цена|какова максимальная|какова минимальная|сумма столбца|сумма всех|среднее по столбцу)"
    If probe.Test(Trim$(request)) Then op = "AGG"
    probe.Pattern = "(какого|какой|у кого|верни|название|покажи|найди).*(сам[а-я]+|максим|миним|наибольш|наименьш|топ)"
    If probe.Test(request) Then op = "TOP"
    probe.Pattern = "(найди|покажи|выведи|выбери|перечисли).*(заказ|товар|строк|запис)"
    If op = "" And probe.Test(request) Then op = "ROWS"
    probe.Pattern = "(этих|эти|найденных|найденные|по ним)"
    If hasSavedFilter And probe.Test(request) Then op = "SHOW"
    If op = "" Then Exit Function
    probe.Pattern = "уникаль|разных|без учёт|средн.*и |вычти|умнож|сравни"
    If probe.Test(request) And op <> "SHOW" Then Exit Function
    For col = 1 To area.Columns.Count
        heading = area.Cells(1, col).Value2
        If VarType(heading) <> vbString Then Exit Function
        fields = fields & Split(area.Cells(1, col).Address, "$")(1) & "=" & Left$(heading, 40) & vbCrLf
    Next col
    If op = "TOP" Or op = "ROWS" Then
        Dim examples As Object, cellValue As Variant, rowIndex As Long
        For col = 1 To area.Columns.Count
            Set examples = CreateObject("Scripting.Dictionary")
            For rowIndex = 2 To Application.Min(area.Rows.Count, 16)
                cellValue = area.Cells(rowIndex, col).Value2
                If VarType(cellValue) = vbString Then
                    If Len(cellValue) > 0 And Len(cellValue) <= 24 Then examples(cellValue) = True
                End If
            Next rowIndex
            If examples.Count > 0 And examples.Count <= 6 Then
                fields = fields & Split(area.Cells(1, col).Address, "$")(1) & " значения: " & Join(examples.Keys, ", ") & vbCrLf
            End If
        Next col
    End If
    TableQuery = "EXCEL_QUERY:" & op & vbCrLf & fields
End Function
