Option Explicit

Public Function HasExplicitSelection() As Boolean
    If TypeName(Application.Selection) <> "Range" Then Exit Function
    HasExplicitSelection = Application.Selection.CountLarge > 1
End Function

Public Function WorkbookContext(ByVal book As Workbook) As String
    Const maxCharacters As Long = 4200
    Const maxRows As Long = 8
    Const maxColumns As Long = 8
    Dim sheet As Worksheet, data As Range, row As Long, col As Long
    Dim value As Variant, detail As String, names As String, heading As String
    For Each sheet In book.Worksheets
        If sheet.Visible = xlSheetVisible Then
            If Len(names) > 500 Then
                names = names & "…"
                Exit For
            End If
            names = names & " [" & sheet.Name & "]"
        End If
    Next sheet
    WorkbookContext = "Область задачи: вся книга. Доступные листы:" & names & vbCrLf
    WorkbookContext = WorkbookContext & "Активный лист: " & Application.ActiveSheet.Name & ". Для правок на другом листе сначала используй ACTIVATE_SHEET." & vbCrLf

    For Each sheet In book.Worksheets
        If sheet.Visible = xlSheetVisible Then
            Set data = sheet.UsedRange
            heading = vbCrLf & "Лист " & sheet.Name & " (" & data.Address(False, False) & "):" & vbCrLf
            If Len(WorkbookContext) + Len(heading) > maxCharacters - 40 Then Exit For
            WorkbookContext = WorkbookContext & heading
            For row = 1 To Application.Min(data.Rows.Count, maxRows)
                detail = ""
                For col = 1 To Application.Min(data.Columns.Count, maxColumns)
                    value = data.Cells(row, col).Value2
                    If IsError(value) Then
                        detail = detail & data.Cells(row, col).Address(False, False) & "=#Ошибка" & vbTab
                    ElseIf Len(CStr(value)) > 0 Then
                        detail = detail & data.Cells(row, col).Address(False, False) & "=" & Left$(CStr(value), 48) & vbTab
                    End If
                Next col
                If Len(WorkbookContext) + Len(detail) > maxCharacters - 40 Then Exit For
                If Len(detail) > 0 Then WorkbookContext = WorkbookContext & detail & vbCrLf
            Next row
        End If
    Next sheet
    WorkbookContext = WorkbookContext & "Значения показаны фрагментами."
End Function

Private Function DataColumn(ByVal area As Range, ByVal letter As String) As Range
    letter = UCase$(Trim$(letter))
    If Len(letter) = 0 Or Len(letter) > 3 Or letter Like "*[!A-Z]*" Then Err.Raise 5
    Dim index As Long
    index = area.Parent.Range(letter & "1").Column - area.Column + 1
    If index < 1 Or index > area.Columns.Count Then Err.Raise 5
    Set DataColumn = area.Cells(2, index).Resize(area.Rows.Count - 1, 1)
End Function

Private Function NormalizeConditions(ByVal command As String) As String
    Dim fields() As String, item As Long, parser As Object, matches As Object
    Dim expanded As String, operatorText As String, value As String
    NormalizeConditions = command
    fields = Split(command, "|")
    If UBound(fields) < 1 Then Exit Function
    Set parser = CreateObject("VBScript.RegExp")
    parser.IgnoreCase = True
    parser.Pattern = "^([A-Z]{1,3})[ ]*(>=|<=|<>|=|<|>)[ ]*(.+)$"
    expanded = "COUNT"
    For item = 1 To UBound(fields)
        Set matches = parser.Execute(Trim$(fields(item)))
        If matches.Count <> 1 Then Exit Function
        operatorText = matches(0).SubMatches(1)
        value = matches(0).SubMatches(2)
        If operatorText = "=" Then operatorText = ""
        expanded = expanded & "|" & matches(0).SubMatches(0) & "|" & operatorText & value
    Next item
    NormalizeConditions = expanded
End Function

Public Function AnalyzeReply(ByVal reply As String, Optional ByRef savedFilter As String) As String
    Dim parts() As String, op As String, area As Range, col As Range, output As Range
    Dim filters(1 To 5) As Range, criteria(1 To 5) As String
    Dim i As Long, pairs As Long, answer As Variant, lookupKey As Variant
    AnalyzeReply = reply
    If InStr(reply, "|") = 0 Then Exit Function
    If UCase$(Left$(reply, 6)) = "COUNT|" Then reply = NormalizeConditions(reply)
    parts = Split(Trim$(Replace(Replace(reply, vbCr, ""), vbLf, " ")), "|")
    op = UCase$(Trim$(parts(0)))
    parts(0) = op
    If op = "SHOW" And Len(savedFilter) > 0 And UBound(parts) = 1 Then
        AnalyzeReply = AnalyzeReply("ROWS|" & parts(1) & "|" & savedFilter)
        Exit Function
    End If
    Select Case op
        Case "COUNT", "LOOKUP", "SUM", "MIN", "MAX", "AVG", "ROWS", "TOP"
        Case Else
            Exit Function
    End Select
    On Error GoTo Invalid
    If Not HasExplicitSelection() Then GoTo Invalid
    Set area = Application.Selection
    If area.Areas.Count <> 1 Or area.Rows.Count < 2 Then GoTo Invalid
    If op = "ROWS" Or op = "TOP" Then
        Dim prefixLength As Long, suffix As String, offset As Long
        prefixLength = 1
        If op = "TOP" Then prefixLength = 4
        For offset = 0 To prefixLength
            suffix = suffix & parts(offset) & "|"
        Next offset
        If Len(reply) > Len(suffix) Then
            reply = suffix & Mid$(NormalizeConditions("COUNT|" & Mid$(reply, Len(suffix) + 1)), 7)
            parts = Split(reply, "|")
            parts(0) = op
        End If
        AnalyzeReply = RenderRows(area, parts)
        If op = "ROWS" And UBound(parts) > 1 Then savedFilter = Mid$(reply, Len(parts(0)) + Len(parts(1)) + 3)
        Exit Function
    End If
    Set col = DataColumn(area, parts(1))
    If VarType(col.Cells(1).Offset(-1).Value2) <> vbString Then GoTo Invalid
    If (op = "MAX" Or op = "MIN") And UBound(parts) = 2 Then
        Dim rank() As String
        rank = Split("TOP|" & parts(2) & "|" & parts(1) & "|" & op & "|1", "|")
        AnalyzeReply = RenderRows(area, rank)
        Exit Function
    End If
    With Application.WorksheetFunction
        Select Case op
            Case "COUNT"
                If UBound(parts) Mod 2 <> 0 Then GoTo Invalid
                pairs = UBound(parts) \ 2
                If pairs < 1 Or pairs > 5 Then GoTo Invalid
                For i = 1 To pairs
                    Set filters(i) = DataColumn(area, parts(i * 2 - 1))
                    criteria(i) = Trim$(parts(i * 2))
                Next i
                ' Repeating the last condition keeps the same intersection.
                For i = pairs + 1 To 5
                    Set filters(i) = filters(pairs)
                    criteria(i) = criteria(pairs)
                Next i
                answer = .CountIfs(filters(1), criteria(1), filters(2), criteria(2), filters(3), criteria(3), filters(4), criteria(4), filters(5), criteria(5))
            Case "LOOKUP"
                If UBound(parts) <> 3 Then GoTo Invalid
                Set output = DataColumn(area, parts(3))
                lookupKey = Trim$(parts(2))
                If IsNumeric(lookupKey) And VarType(col.Cells(1).Value2) = vbDouble Then lookupKey = CDbl(lookupKey)
                answer = output.Cells(.Match(lookupKey, col, 0), 1).Value
            Case Else
                If UBound(parts) <> 1 Or .Count(col) = 0 Then GoTo Invalid
                Select Case op
                    Case "SUM": answer = .Sum(col)
                    Case "MAX": answer = .Max(col)
                    Case "MIN": answer = .Min(col)
                    Case "AVG": answer = .Average(col)
                End Select
        End Select
    End With
    If op = "COUNT" Then savedFilter = Mid$(reply, 7)
    Dim details As String
    Select Case op
        Case "COUNT"
            For i = 1 To pairs
                If i > 1 Then details = details & ", "
                details = details & filters(i).Cells(1).Offset(-1).Text & " " & criteria(i)
            Next i
        Case "LOOKUP"
            details = "Первое совпадение " & lookupKey & " в " & col.Address(False, False)
        Case Else
            details = op & " " & col.Address(False, False)
    End Select
    AnalyzeReply = CStr(answer) & vbCrLf & details & vbCrLf & "Строк без заголовка в Excel: " & (area.Rows.Count - 1)
    Exit Function
Invalid:
    AnalyzeReply = "Не удалось выполнить расчёт. Полученная команда имеет неверный формат или ссылается на столбец вне выделения."
End Function

Private Function ColumnValues(ByVal col As Range) As Variant
    If col.Rows.Count > 1 Then
        ColumnValues = col.Value2
    Else
        Dim item(1 To 1, 1 To 1) As Variant
        item(1, 1) = col.Value2
        ColumnValues = item
    End If
End Function

Private Function FitsCondition(ByVal value As Variant, ByVal criterion As String) As Boolean
    If IsError(value) Then Exit Function
    Dim op As String, cmp As Long
    op = Left$(criterion, 2)
    Select Case op
        Case ">=", "<=", "<>": criterion = Mid$(criterion, 3)
        Case Else
            op = Left$(criterion, 1)
            Select Case op
                Case ">", "<", "=": criterion = Mid$(criterion, 2)
                Case Else: op = "="
            End Select
    End Select
    If IsNumeric(criterion) And VarType(value) = vbDouble Then
        cmp = Sgn(CDbl(value) - CDbl(criterion))
    Else
        If op <> "=" And op <> "<>" Then Exit Function
        cmp = StrComp(CStr(value), criterion, vbTextCompare)
    End If
    Select Case op
        Case "=": FitsCondition = cmp = 0
        Case "<>": FitsCondition = cmp <> 0
        Case ">": FitsCondition = cmp > 0
        Case "<": FitsCondition = cmp < 0
        Case ">=": FitsCondition = cmp >= 0
        Case "<=": FitsCondition = cmp <= 0
    End Select
End Function

Private Function RenderRows(ByVal area As Range, ByRef parts() As String) As String
    Dim fields() As String, outputs() As Range, filters(1 To 5) As Variant, criteria(1 To 5) As String
    Dim key As Range, values As Variant, value As Variant, best(1 To 20) As Double, ids(1 To 20) As Long
    Dim first As Long, limit As Long, count As Long, row As Long, i As Long, j As Long, pos As Long
    Dim matched As Long, stored As Long, order As String, accepted As Boolean, ties As Boolean
    first = 2
    limit = 20
    fields = Split(parts(1), ",")
    If UBound(fields) > 5 Then Err.Raise 5
    ReDim outputs(UBound(fields))
    For i = 0 To UBound(fields)
        Set outputs(i) = DataColumn(area, fields(i))
    Next i
    If parts(0) = "TOP" Then
        Set key = DataColumn(area, parts(2))
        values = ColumnValues(key)
        order = UCase$(Trim$(parts(3)))
        If order <> "MAX" And order <> "MIN" Then Err.Raise 5
        If parts(4) Like "*[!0-9]*" Or Len(parts(4)) > 2 Then Err.Raise 5
        limit = CLng(parts(4))
        If limit < 1 Or limit > 20 Then Err.Raise 5
        ties = limit = 1
        If ties Then limit = 20
        first = 5
    End If
    If (UBound(parts) + 1 - first) Mod 2 <> 0 Then Err.Raise 5
    count = (UBound(parts) + 1 - first) \ 2
    If count > 5 Then Err.Raise 5
    For i = 1 To count
        filters(i) = ColumnValues(DataColumn(area, parts(first + (i - 1) * 2)))
        criteria(i) = Trim$(parts(first + (i - 1) * 2 + 1))
    Next i
    For row = 1 To area.Rows.Count - 1
        accepted = True
        For i = 1 To count
            If Not FitsCondition(filters(i)(row, 1), criteria(i)) Then
                accepted = False
                Exit For
            End If
        Next i
        If accepted Then
            If key Is Nothing Then
                matched = matched + 1
                If matched <= limit Then ids(matched) = row
            Else
                value = values(row, 1)
                If VarType(value) = vbDouble Then
                    If order = "MIN" Then value = -value
                    If ties And stored > 0 Then
                        If value < best(1) Then GoTo NextRow
                        If value > best(1) Then stored = 0: matched = 0
                    End If
                    matched = matched + 1
                    pos = stored + 1
                    For j = 1 To stored
                        If value > best(j) Then pos = j: Exit For
                    Next j
                    If pos <= limit Then
                        If stored < limit Then stored = stored + 1
                        For j = stored To pos + 1 Step -1
                            best(j) = best(j - 1)
                            ids(j) = ids(j - 1)
                        Next j
                        best(pos) = value
                        ids(pos) = row
                    End If
                End If
            End If
        End If
NextRow:
    Next row
    If key Is Nothing Then stored = Application.Min(limit, matched)
    For j = 1 To stored
        RenderRows = RenderRows & "Строка " & area.Row + ids(j) & " — "
        For i = 0 To UBound(fields)
            If i > 0 Then RenderRows = RenderRows & ", "
            RenderRows = RenderRows & outputs(i).Cells(ids(j), 1).Text
        Next i
        If Not key Is Nothing Then RenderRows = RenderRows & " (" & key.Cells(ids(j), 1).Text & ")"
        RenderRows = RenderRows & vbCrLf
    Next j
    If stored = 0 Then RenderRows = "Подходящих строк нет." Else RenderRows = RenderRows & "Показано " & stored & " из " & matched & " подходящих строк."
End Function
