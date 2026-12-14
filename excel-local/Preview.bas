Option Explicit

Public Const PreviewErrorPrefix As String = "Ошибка: "

Public Function SelectionCaption() As String
    If TypeName(Application.ActiveSheet) <> "Worksheet" Then
        SelectionCaption = "Откройте лист Excel"
    ElseIf Not HasExplicitSelection() Then
        SelectionCaption = "Весь документ"
    Else
        SelectionCaption = "Выделение: " & Application.Selection.Address(False, False)
    End If
End Function

Public Function PreviewText(ByVal commands As String, ByVal sheet As Worksheet) As String
    On Error GoTo InvalidProposal
    Dim line As Variant, fields() As String, action As String, label As String
    Dim number As Long, address As String, target As Range, origin As Worksheet, section As String
    Set origin = sheet
    For Each line In Split(Replace(commands, vbCr, ""), vbLf)
        line = Trim$(line)
        If Len(line) > 0 Then
            fields = Split(line, "|")
            action = UCase$(Trim$(fields(0)))
            If Not KnownCommand(action) Then Err.Raise 5, , "Неизвестная команда: " & action
            address = Part(fields, 1)
            Select Case action
                Case "ACTIVATE_SHEET"
                    If UBound(fields) <> 1 Then Err.Raise 5, , "Не указан лист для переключения."
                    Set sheet = origin.Parent.Worksheets(address)
                    If sheet.Visible <> xlSheetVisible Then Err.Raise 5, , "Лист недоступен: " & address
                    label = "Перейти на лист «" & sheet.Name & "»"
                Case "SET_VALUE"
                    Set target = CellRange(sheet, address)
                    If Left$(LTrim$(Part(fields, 2)), 1) = "=" Then Err.Raise 5, , "Формула должна быть отдельной командой."
                    If UBound(fields) <> 2 Then Err.Raise 5, , "Не удалось прочитать значение для " & address
                    label = "Записать в " & address & " значение «" & fields(2) & "»"
                Case "SET_FORMULA"
                    Set target = CellRange(sheet, address)
                    If UBound(fields) <> 2 Or Left$(LTrim$(Part(fields, 2)), 1) <> "=" Then Err.Raise 5, , "Не удалось прочитать формулу для " & address
                    CheckFormula target, fields(2)
                    label = "Вставить в " & address & " формулу " & fields(2)
                Case "FILL_DOWN"
                    Set target = CellRange(sheet, address & ":" & Part(fields, 2))
                    label = "Протянуть формулу из " & address & " до " & fields(2)
                Case "SORT"
                    Set target = CellRange(sheet, address)
                    If UBound(fields) <> 3 Then Err.Raise 5, , "У сортировки не указан столбец или порядок."
                    Dim tableArea As Range
                    If HasExplicitSelection() And sheet Is Application.ActiveSheet Then
                        Set tableArea = Application.Selection
                    Else
                        Set tableArea = target.Cells(1, 1).CurrentRegion
                    End If
                    If tableArea.Areas.Count <> 1 Or tableArea.Address <> target.Address Then _
                        Err.Raise 5, , "Для сортировки выделите всю таблицу вместе с заголовком. Диапазон команды не совпадает с таблицей."
                    If target.Columns.Count = 1 And target.Cells(1, 1).CurrentRegion.Columns.Count > 1 Then _
                        Err.Raise 5, , "Сортировка одного столбца нарушит связи строк. Выделите всю таблицу."
                    Dim sortColumn As String
                    sortColumn = UCase$(Trim$(fields(2)))
                    If IsNumeric(sortColumn) Then
                        If Val(sortColumn) < 1 Or Val(sortColumn) > target.Columns.Count Or sortColumn Like "*[!0-9]*" Then Err.Raise 5, , "Проверьте номер столбца сортировки."
                    Else
                        If Len(sortColumn) = 0 Or Len(sortColumn) > 3 Or sortColumn Like "*[!A-Z]*" Then Err.Raise 5, , "Проверьте столбец сортировки."
                        If Application.Intersect(target, sheet.Columns(sortColumn)) Is Nothing Then Err.Raise 5, , "Столбец сортировки вне диапазона."
                    End If
                    Select Case UCase$(fields(3))
                        Case "ASC": label = "по возрастанию"
                        Case "DESC": label = "по убыванию"
                        Case Else: Err.Raise 5, , "У сортировки неизвестный порядок."
                    End Select
                    label = "Отсортировать " & address & " по столбцу " & fields(2) & " " & label
                Case "UPPER_CASE", "LOWER_CASE", "PROPER_CASE"
                    Set target = CellRange(sheet, address)
                    Select Case action
                        Case "UPPER_CASE": label = "Перевести текст в верхний регистр"
                        Case "LOWER_CASE": label = "Перевести текст в нижний регистр"
                        Case "PROPER_CASE": label = "Начать каждое слово с заглавной буквы"
                    End Select
                    label = label & " в " & address
                Case "BOLD"
                    Set target = CellRange(sheet, address)
                    label = "Сделать " & address & " полужирным"
                Case Else
                    label = "Операция " & action
                    If UBound(fields) > 0 Then label = label & "  ·  " & Replace(Mid$(line, InStr(line, "|") + 1), "|", ", ")
                    If action Like "DELETE_*" Or action Like "CLEAR_*" Or action Like "*_DELETE*" Then label = "Внимание: " & label
            End Select
            number = number + 1
            section = ""
            If Not sheet Is origin And action <> "ACTIVATE_SHEET" Then section = "«" & sheet.Name & "»: "
            PreviewText = PreviewText & number & ". " & section & label & vbCrLf
        End If
    Next line
    Exit Function
InvalidProposal:
    PreviewText = PreviewErrorPrefix & Err.Description
End Function

Private Function Part(ByRef fields() As String, ByVal index As Long) As String
    If index <= UBound(fields) Then Part = Trim$(fields(index))
End Function

Private Function CellRange(ByVal sheet As Worksheet, ByVal address As String) As Range
    On Error GoTo Invalid
    Set CellRange = sheet.Range(address)
    If Not CellRange.Parent Is sheet Then GoTo Invalid
    Exit Function
Invalid:
    Err.Raise 5, , "Некорректный диапазон на текущем листе: " & address
End Function

Private Sub CheckFormula(ByVal target As Range, ByVal formula As String)
    Dim scanner As Object, reference As Object, source As Range, qualified As String
    Set scanner = CreateObject("VBScript.RegExp")
    scanner.Global = True
    scanner.IgnoreCase = True
    scanner.Pattern = """([^""]|"""")*"""
    formula = scanner.Replace(formula, " ")
    scanner.Pattern = "(^|[^A-Z0-9_.$])(('([^']|'')+'|[A-Z0-9_.\u0400-\u04FF]+)!)?(\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}(:\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6})?)(?![A-Z0-9_.(!])"
    For Each reference In scanner.Execute(formula)
        qualified = Replace(reference.SubMatches(1), "!", "")
        qualified = Replace(qualified, "'", "")
        If Len(qualified) = 0 Or StrComp(qualified, target.Parent.Name, vbTextCompare) = 0 Then
            Set source = Nothing
            On Error Resume Next
            Set source = target.Parent.Range(reference.SubMatches(4))
            On Error GoTo 0
            If Not source Is Nothing Then
                If Not Application.Intersect(source, target) Is Nothing Then
                    Err.Raise 5, , "Формула ссылается на свою ячейку: " & target.Address(False, False) & ". Уточните запрос."
                End If
            End If
        End If
    Next reference
End Sub
