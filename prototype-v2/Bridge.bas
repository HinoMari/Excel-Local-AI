Option Explicit

Private Const base As String = "http://127.0.0.1:12426"
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)
Private token As String
Private cancelled As Boolean

Public Sub CancelQuery()
    cancelled = True
End Sub

Private Function Quote(ByVal value As String) As String
    Dim i As Long, ch As String, code As Long, result As String
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        code = AscW(ch)
        Select Case ch
            Case """", "\": result = result & "\" & ch
            Case Else
                If code >= 0 And code < 32 Then
                    result = result & "\u" & Right$("000" & Hex$(code), 4)
                Else
                    result = result & ch
                End If
        End Select
    Next
    Quote = """" & result & """"
End Function

Private Function JsonCell(ByVal v As Variant) As String
    Select Case VarType(v)
        Case vbEmpty, vbError: JsonCell = "null"
        Case vbDouble, vbInteger, vbLong, vbCurrency: JsonCell = Trim$(Str$(v))
            If Left$(JsonCell, 1) = "." Then JsonCell = "0" & JsonCell
            If Left$(JsonCell, 2) = "-." Then JsonCell = "-0" & Mid$(JsonCell, 2)
        Case vbBoolean: JsonCell = LCase$(CStr(v))
        Case Else: JsonCell = Quote(CStr(v))
    End Select
End Function

Private Function Online() As Boolean
    On Error Resume Next
    Dim h As Object
    Set h = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    h.setTimeouts 200, 200, 200, 200
    h.Open "GET", base & "/health", False
    h.Send
    Online = h.responseText = "ExcelLocalAI/2.0-workflows-clear"
End Function

Public Function QueryV2(ByVal q As String, ByVal form As Object, ByVal editing As Boolean, ByRef undo As Boolean) As String
    Dim area As Range, v As Variant, headers() As String, cells() As String, rows() As String, pct As String
    Dim i As Long, j As Long, body As String, h As Object, finish As Date, pos As Long, scope As String
    cancelled = False
    Set area = Selection
    If area.CountLarge = 1 Then Set area = ActiveSheet.UsedRange
    If area.Areas.Count <> 1 Or area.Rows.Count < 2 Or area.CountLarge > 250000 Then Err.Raise 5, , "Выберите таблицу с заголовками до 250 000 ячеек."
    scope = area.Parent.Parent.FullName & "|" & area.Parent.CodeName & "|" & area.Address
    If Not Online() Then
        Shell """" & ThisWorkbook.Path & "\ExcelLocalAI.exe""", vbHide
        finish = DateAdd("s", 15, Now)
        Do Until Online()
            DoEvents
            If cancelled Then GoTo Aborted
            If Now >= finish Then Err.Raise 5, , "Локальный компонент 2.0 недоступен."
            Sleep 80
        Loop
    End If
    v = area.Value2
    ReDim headers(1 To area.Columns.Count): ReDim cells(1 To area.Columns.Count): ReDim rows(2 To area.Rows.Count)
    For j = 1 To UBound(headers)
        headers(j) = Quote(CStr(v(1, j)))
        If InStr(area.Cells(2, j).NumberFormat, "%") Then pct = pct & "," & headers(j)
    Next
    For i = 2 To UBound(v)
        For j = 1 To UBound(headers): cells(j) = JsonCell(v(i, j)): Next
        rows(i) = "[" & Join(cells, ",") & "]"
    Next
    body = "{""source"":{""sheet"":" & Quote(area.Parent.Name) & ",""row"":" & area.Row & ",""column"":" & area.Column & ",""count"":" & area.Rows.Count & "},""mode"":" & Quote(IIf(editing, "edit", "analysis")) & ",""scope"":" & Quote(scope) & ",""previous"":" & Quote(token) & ",""request"":" & Quote(q) & ",""headers"":[" & Join(headers, ",") & "],""rows"":[" & Join(rows, ",") & "],""percent"":[" & Mid$(pct, 2) & "]}"
    Set h = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    h.Open "POST", base & "/v2/query", True
    h.setRequestHeader "Content-Type", "application/json; charset=utf-8"
    h.Send body
    finish = DateAdd("s", 75, Now)
    Do While h.readyState <> 4
        DoEvents
        form.UpdateElapsed
        If cancelled Then
            h.abort
            GoTo Aborted
        End If
        If Now >= finish Then
            h.abort
            Err.Raise 5, , "Истекло время ожидания модели."
        End If
        Sleep 25
    Loop
    If h.Status <> 200 Then Err.Raise 5, , h.responseText
    pos = InStr(h.responseText, vbLf)
    If pos = 0 Then Err.Raise 5, , "Некорректный ответ компонента."
    If form.ScopeChanged Then
        token = ""
        QueryV2 = "Область изменилась. Повторите запрос."
        Exit Function
    End If
    If Left$(h.responseText, pos - 1) = "CLEAR" Then
        Dim clearTarget As Range, clearAddress As String, checkAddress As Object
        If Not editing Then Err.Raise 5
        clearAddress = Mid$(h.responseText, pos + 1)
        Set checkAddress = CreateObject("VBScript.RegExp")
        checkAddress.Pattern = "^[A-Z]{1,3}[1-9][0-9]*:[A-Z]{1,3}[1-9][0-9]*$"
        If Not checkAddress.Test(clearAddress) Then Err.Raise 5
        Set clearTarget = area.Parent.Range(clearAddress)
        If Application.Intersect(clearTarget, area) Is Nothing Then Err.Raise 5, , "Диапазон очистки вне выделения."
        If Application.Intersect(clearTarget, area).Address <> clearTarget.Address Then Err.Raise 5, , "Диапазон очистки выходит за выделение."
        QueryV2 = ApplyReversible("CLEAR_CONTENTS|" & clearTarget.Address, area.Parent, 100000)
        undo = QueryV2 Like "Выполнено действий: * из *"
        token = ""
        If undo Then QueryV2 = "Очищено содержимое " & clearTarget.Address(False, False) & "."
        Exit Function
    End If
    If Left$(h.responseText, pos - 1) = "TABLE" Then
        Dim tableRows() As String, tableCells() As String, tableData() As Variant, formulaGrid() As Variant, r As Long, c As Long, width As Long, title As String, suffix As Long, existing As Object
        If Not editing Then Err.Raise 5
        tableRows = Split(Mid$(h.responseText, pos + 1), vbLf)
        width = UBound(Split(tableRows(0), vbTab)) + 1
        ReDim tableData(1 To UBound(tableRows) + 1, 1 To width)
        ReDim formulaGrid(1 To UBound(tableRows) + 1, 1 To width)
        For r = 0 To UBound(tableRows)
            tableCells = Split(tableRows(r), vbTab)
            If UBound(tableCells) + 1 <> width Then Err.Raise 5
            For c = 0 To UBound(tableCells)
                If Left$(tableCells(c), 2) = "f:" Then
                    formulaGrid(r + 1, c + 1) = Mid$(tableCells(c), 3)
                ElseIf Left$(tableCells(c), 2) = "n:" Then
                    tableData(r + 1, c + 1) = CDbl(Replace(Mid$(tableCells(c), 3), ".", Application.DecimalSeparator))
                Else
                    tableData(r + 1, c + 1) = Mid$(tableCells(c), 3)
                End If
            Next
        Next
        suffix = 1
        Do
            title = "Результат AI " & suffix
            Set existing = Nothing
            On Error Resume Next
            Set existing = area.Parent.Parent.Sheets(title)
            On Error GoTo 0
            If existing Is Nothing Then Exit Do
            suffix = suffix + 1
        Loop
        QueryV2 = PublishLocalSheet(area.Parent, title, tableData, undo, formulaGrid)
        token = ""
        Exit Function
    End If
    If Left$(h.responseText, pos - 1) = "FORMULA" Then
        Dim formulaArgs() As String, formulaTarget As Range, formulaText As String, sourceIndex As Long, offset As Long
        If Not editing Then Err.Raise 5
        formulaArgs = Split(Mid$(h.responseText, pos + 1), "|")
        If UBound(formulaArgs) <> 1 Then Err.Raise 5
        Set formulaTarget = area.Parent.Range(formulaArgs(0) & area.Row + 1).Resize(area.Rows.Count - 1)
        If Application.Intersect(formulaTarget, area) Is Nothing Then Err.Raise 5
        If Application.Intersect(formulaTarget, area).Address <> formulaTarget.Address Then Err.Raise 5
        If Application.CountA(formulaTarget) > 0 Then Err.Raise 5, , "Столбец содержит данные. Отмените прежнюю запись или выберите пустой столбец."
        formulaText = formulaArgs(1)
        For sourceIndex = 0 To area.Columns.Count - 1
            offset = area.Column + sourceIndex - formulaTarget.Column
            If offset = 0 And InStr(formulaText, "RC[" & sourceIndex & "]") > 0 Then Err.Raise 5, , "Формула создаёт циклическую ссылку."
            formulaText = Replace(formulaText, "RC[" & sourceIndex & "]", "{REF" & offset & "}")
        Next
        formulaText = Replace(Replace(formulaText, "{REF", "RC["), "}", "]")
        QueryV2 = ApplyReversible("LOCAL_FORMULA|" & formulaTarget.Address & "|=" & formulaText, area.Parent, 100000)
        undo = QueryV2 Like "Выполнено действий: * из *"
        token = ""
        Exit Function
    End If
    If Left$(h.responseText, pos - 1) = "WRITE" Then
        Dim writeArgs() As String, numbers() As String, target As Range, writeCommands As String, rowIndex As Long
        If Not editing Then Err.Raise 5
        writeArgs = Split(Mid$(h.responseText, pos + 1), "|")
        If UBound(writeArgs) <> 1 Then Err.Raise 5
        Set target = area.Parent.Range(writeArgs(0) & area.Row + 1).Resize(area.Rows.Count - 1)
        If Application.Intersect(target, area) Is Nothing Then Err.Raise 5, , "Назначение вне выделения."
        If Application.Intersect(target, area).Address <> target.Address Then Err.Raise 5
        If Application.CountA(target) > 0 Then Err.Raise 5, , "Столбец содержит данные. Уточните замену."
        numbers = Split(writeArgs(1), ",")
        If UBound(numbers) + 1 <> target.Rows.Count Then Err.Raise 5

        For rowIndex = 0 To UBound(numbers)
            If Not IsNumeric(Replace(numbers(rowIndex), ".", Application.DecimalSeparator)) Then Err.Raise 5
        Next
        writeCommands = "LOCAL_WRITE|" & target.Address & "|" & writeArgs(1)
        QueryV2 = ApplyReversible(writeCommands, area.Parent, 100000)
        undo = QueryV2 Like "Выполнено действий: * из *"
        token = ""
        Exit Function
    End If
    If Left$(h.responseText, pos - 1) = "SORT" Then
        Dim args() As String, commands As String
        If Not editing Then Err.Raise 5, , "Для сортировки нужен режим редактирования."
        args = Split(Mid$(h.responseText, pos + 1), "|")
        If UBound(args) <> 1 Then Err.Raise 5, , "Неверный план сортировки."
        If Not IsNumeric(args(0)) Then Err.Raise 5
        If CLng(args(0)) < 1 Or CLng(args(0)) > area.Columns.Count Then Err.Raise 5
        If args(1) <> "ascending" And args(1) <> "descending" Then Err.Raise 5
        commands = "LOCAL_SORT|" & area.Address & "|" & IIf(args(1) = "ascending", CLng(args(0)), -CLng(args(0)))
        QueryV2 = ApplyReversible(commands, area.Parent, 100000)
        undo = QueryV2 Like "Выполнено действий: * из *"
        token = ""
        If undo Then QueryV2 = "Таблица " & area.Address(False, False) & " отсортирована по столбцу «" & area.Cells(1, CLng(args(0))).Text & "» " & IIf(args(1) = "ascending", "по возрастанию.", "по убыванию.")
        Exit Function
    End If
    If Left$(h.responseText, pos - 1) = "ADD_PRICE" Then
        token = ""
        If Not editing Then Err.Raise 5, , "Для правки нужен режим редактирования."
        If Not ApprovedPriceRequest(q) Then Err.Raise 5, , "Уточните, нужно ли добавить цену по артикулу из прайса в новый столбец для всего выделения."
        QueryV2 = AddPrice(area, undo)
        Exit Function
    End If
    token = Left$(h.responseText, pos - 1)
    QueryV2 = Mid$(h.responseText, pos + 1)
    Exit Function
Aborted:
    QueryV2 = "Запрос отменён."
End Function


Private Function ApprovedPriceRequest(ByVal q As String) As Boolean
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.IgnoreCase = True
    rx.Pattern = "^(добавь|подтяни|подставь|вставь) (цену|цены)( из| по| с) прайс[ау]?( по артикулу)?( в новый столбец)?[.! ]*$"
    ApprovedPriceRequest = rx.Test(Trim$(q))
End Function
