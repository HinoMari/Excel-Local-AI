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
