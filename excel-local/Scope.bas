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

Public Function AnalyzeReply(ByVal reply As String) As String
    Dim parts() As String, op As String, area As Range, col As Range, output As Range
    Dim filters(1 To 5) As Range, criteria(1 To 5) As String
    Dim i As Long, pairs As Long, answer As Variant, lookupKey As Variant
    AnalyzeReply = reply
    If InStr(reply, "|") = 0 Then Exit Function
    If UCase$(Left$(reply, 6)) = "COUNT|" Then reply = NormalizeConditions(reply)
    parts = Split(Trim$(Replace(Replace(reply, vbCr, ""), vbLf, " ")), "|")
    op = UCase$(Trim$(parts(0)))
    Select Case op
        Case "COUNT", "LOOKUP", "SUM", "MIN", "MAX", "AVG"
        Case Else
            Exit Function
    End Select
    On Error GoTo Invalid
    If Not HasExplicitSelection() Then GoTo Invalid
    Set area = Application.Selection
    If area.Areas.Count <> 1 Or area.Rows.Count < 2 Then GoTo Invalid
    Set col = DataColumn(area, parts(1))
    If VarType(col.Cells(1).Offset(-1).Value2) <> vbString Then GoTo Invalid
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
    AnalyzeReply = "Не удалось выполнить расчёт. Проверьте столбцы и выделите таблицу с заголовком."
End Function
