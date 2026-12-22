Option Explicit

Private addedSheet As Worksheet
Private undoCopy As Workbook
Private undoRanges As Collection
Private undoOrigin As Worksheet
Private undoRunning As Boolean
Private undoValid As Boolean

Public Function AssistantUndoBusy() As Boolean
    AssistantUndoBusy = undoRunning
End Function

Public Function AssistantUndoAvailable() As Boolean
    AssistantUndoAvailable = undoValid And (Not undoCopy Is Nothing Or Not addedSheet Is Nothing)
End Function

Public Sub InvalidateAssistantUndo()
    If Not undoRunning Then undoValid = False
End Sub

Public Sub ForgetAssistantUndo()
    On Error Resume Next
    If Not undoCopy Is Nothing Then undoCopy.Close False
    On Error GoTo 0
    Set addedSheet = Nothing
    Set undoCopy = Nothing
    Set undoRanges = Nothing
    Set undoOrigin = Nothing
    undoValid = False
End Sub

Public Function UndoPreflight(ByVal commands As String, ByVal origin As Worksheet) As String
    On Error GoTo Failed
    Dim targets As Collection
    Set targets = UndoTargets(commands, origin)
    Exit Function
Failed:
    UndoPreflight = Err.Description
End Function

Private Function UndoTargets(ByVal commands As String, ByVal origin As Worksheet, Optional ByVal maxCells As Long = 10000) As Collection
    Dim item As Variant, fields() As String, action As String, address As String
    Dim sheet As Worksheet, target As Range, cell As Range, table As ListObject, pivot As PivotTable
    Dim count As Double, merged As Variant
    Set UndoTargets = New Collection
    Set sheet = origin
    For Each item In Split(Replace(commands, vbCr, ""), vbLf)
        If Len(Trim$(item)) > 0 Then
            fields = Split(Trim$(item), "|")
            action = UCase$(Trim$(fields(0)))
            address = ""
            Select Case action
                Case "ACTIVATE_SHEET"
                    Set sheet = origin.Parent.Worksheets(fields(1))
                Case "FILL_DOWN", "FILL_RIGHT"
                    address = fields(1) & ":" & fields(2)
                Case "LOCAL_FORMULA", "LOCAL_WRITE", "LOCAL_SORT", "LOCAL_TRIM", "LOCAL_HEADING", "LOCAL_HIGHLIGHT", "LOCAL_MONEY", _
                     "SET_VALUE", "SET_FORMULA", "CLEAR_CONTENTS", "SORT", _
                     "UPPER_CASE", "LOWER_CASE", "PROPER_CASE", _
                     "BOLD", "ITALIC", "UNDERLINE", "STRIKETHROUGH", _
                     "FONT_NAME", "FONT_SIZE", "FONT_COLOR", "FILL_COLOR"
                    address = fields(1)
                Case Else
                    Err.Raise 5, , "Для операции " & action & " пока нет безопасной отмены. Правки не применены."
            End Select
            If Len(address) > 0 Then
                Set target = sheet.Range(address)
                count = count + target.CountLarge
                merged = target.MergeCells
                If Not target.Parent Is sheet Or target.Areas.Count <> 1 Or IsNull(merged) Or count > maxCells Or UndoTargets.Count >= 64 Then _
                    Err.Raise 5, , "Этот диапазон нельзя сохранить для отмены. Сузьте область правок."
                If merged Then Err.Raise 5, , "Для объединённых ячеек откат пока недоступен."
                If sheet.ProtectContents Then Err.Raise 5, , "Лист защищён от изменений."
                For Each table In sheet.ListObjects
                    If Not Application.Intersect(target, table.Range) Is Nothing Then Err.Raise 5, , "Откат для структурированной таблицы Excel пока недоступен."
                Next table
                For Each pivot In sheet.PivotTables
                    If Not Application.Intersect(target, pivot.TableRange2) Is Nothing Then Err.Raise 5, , "Откат для сводной таблицы пока недоступен."
                Next pivot
                For Each cell In target.Cells
                    If cell.HasArray Then Err.Raise 5, , "Откат формул массива пока недоступен."
                Next cell
                UndoTargets.Add target
            End If
        End If
    Next item
    If UndoTargets.Count = 0 Then Err.Raise 5, , "В предложении нет изменений ячеек."
End Function

Private Sub SaveUndoRanges(ByVal targets As Collection)
    Dim target As Range, shadow As Worksheet, copy As Range, formulas As Object, cell As Range
    Set undoCopy = Application.Workbooks.Add(xlWBATWorksheet)
    undoCopy.Windows(1).Visible = False
    Set undoRanges = New Collection
    For Each target In targets
        If undoRanges.Count = 0 Then
            Set shadow = undoCopy.Worksheets(1)
        Else
            Set shadow = undoCopy.Worksheets.Add
        End If
        Set copy = shadow.Range(target.Address)
        target.Copy copy
        Set formulas = CreateObject("Scripting.Dictionary")
        For Each cell In target.Cells
            If cell.HasFormula Then formulas.Add cell.Address, cell.Formula
        Next cell
        undoRanges.Add Array(target, copy, formulas)
    Next target
    undoCopy.Saved = True
    Application.CutCopyMode = False
End Sub

Private Sub RestoreUndoRanges()
    Dim record As Variant, target As Range, copy As Range, formulas As Object, address As Variant
    For Each record In undoRanges
        Set target = record(0)
        Set copy = record(1)
        Set formulas = record(2)
        copy.Copy target
        For Each address In formulas.Keys
            target.Parent.Range(address).Formula = formulas(address)
        Next address
    Next record
    Application.CutCopyMode = False
End Sub

Public Function ApplyReversible(ByVal commands As String, ByVal origin As Worksheet, Optional ByVal maxCells As Long = 10000) As String
    Dim targets As Collection, priorSelection As Object, counts() As String, result As String
    Dim applying As Boolean, message As String
    On Error GoTo Failed
    Set targets = UndoTargets(commands, origin, maxCells)
    Dim previousUpdating As Boolean, priorCell As Range
    previousUpdating = Application.ScreenUpdating
    Set priorSelection = Application.Selection
    Set priorCell = Application.ActiveCell
    Application.ScreenUpdating = False
    undoRunning = True
    ForgetAssistantUndo
    Set undoOrigin = origin
    SaveUndoRanges targets
    origin.Parent.Activate
    origin.Activate
    If TypeName(priorSelection) = "Range" Then priorSelection.Select
    applying = True
    If Left$(commands, 6) = "LOCAL_" Then
        Dim instruction As Variant, completed As Long
        For Each instruction In Split(commands, vbLf)
            result = ExecuteLocalCommand(CStr(instruction), origin)
            completed = completed + 1
        Next
        result = "Выполнено действий: " & completed & " из " & completed
    Else
        result = ExecuteCommands(commands)
    End If
    If Not result Like "Выполнено действий: * из *" Then Err.Raise 5, , result
    counts = Split(Mid$(result, Len("Выполнено действий: ") + 1), " из ")
    If counts(0) <> counts(1) Then Err.Raise 5, , result
    undoRunning = False
    undoValid = True
    ApplyReversible = result
    GoTo Finish
Failed:
    message = Err.Description
    If undoRunning Then
        On Error Resume Next
        If applying Then
            Err.Clear
            RestoreUndoRanges
            If Err.Number = 0 Then
                message = message & " Исходные данные восстановлены."
            Else
                message = message & " Не удалось восстановить все данные. Проверьте лист."
            End If
        End If
        ForgetAssistantUndo
        undoRunning = False
    End If
    ApplyReversible = "Ошибка: " & message
Finish:
    On Error Resume Next
    If Not priorCell Is Nothing Then
        origin.Parent.Activate
        origin.Activate
        If TypeName(priorSelection) = "Range" Then
            priorSelection.Select
            priorCell.Activate
        End If
        Application.ScreenUpdating = previousUpdating
    End If
End Function

Public Sub RegisterAssistantUndo()
    If AssistantUndoAvailable() Then
        Application.OnUndo "Отменить правки AI-ассистента", "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!UndoAssistantChange"
    End If
End Sub

Public Sub UndoAssistantChange()
    If Not AssistantUndoAvailable() Or undoRunning Then Exit Sub
    On Error GoTo Failed
    undoRunning = True
    If addedSheet Is Nothing Then
        RestoreUndoRanges
    Else
        Dim alerts As Boolean
        alerts = Application.DisplayAlerts
        Application.DisplayAlerts = False
        addedSheet.Delete
        Application.DisplayAlerts = alerts
    End If
    undoOrigin.Parent.Activate
    undoOrigin.Activate
    ForgetAssistantUndo
    undoRunning = False
    frmLocalChat.NoteAssistantUndo "Последние правки ассистента отменены."
    Exit Sub
Failed:
    undoRunning = False
    If Not addedSheet Is Nothing Then Application.DisplayAlerts = alerts
    MsgBox "Не удалось отменить изменения: " & Err.Description, vbExclamation
End Sub
Public Function PublishLocalSheet(ByVal origin As Worksheet, ByVal title As String, ByRef data As Variant, ByRef undo As Boolean, Optional ByVal formulaGrid As Variant) As String
    Dim item As Object, target As Worksheet, body As Range, before As Boolean, failure As String
    For Each item In origin.Parent.Sheets
        If StrComp(item.Name, title, vbTextCompare) = 0 Then Err.Raise 5, , "Лист «" & title & "» уже существует. Выберите другое имя."
    Next
    On Error GoTo Failed
    before = Application.DisplayAlerts
    Set target = origin.Parent.Worksheets.Add(After:=origin.Parent.Sheets(origin.Parent.Sheets.Count))
    target.Name = title
    Set body = target.Range("A1").Resize(UBound(data), UBound(data, 2))
    Dim r As Long, col As Long
    For r = 1 To UBound(data)
        For col = 1 To UBound(data, 2)
            If VarType(data(r, col)) = vbString Then data(r, col) = "'" & data(r, col)
        Next
    Next
    body.Value2 = data
    If Not IsMissing(formulaGrid) Then
        For r = 1 To UBound(formulaGrid)
            For col = 1 To UBound(formulaGrid, 2)
                If Not IsEmpty(formulaGrid(r, col)) Then body.Cells(r, col).Formula = formulaGrid(r, col)
            Next
        Next
    End If
    For col = 1 To body.Columns.Count
        If body.Cells(1, col).Value2 = "Дата" Then body.Columns(col).NumberFormat = "dd.mm.yyyy"
    Next
    If title = "Готовые заказы" And UBound(data) > 1 Then body.Sort Key1:=body.Columns(body.Columns.Count), Order1:=xlDescending, Header:=xlYes
    body.Rows(1).Font.Bold = True: body.Columns.AutoFit
    origin.Activate
    ForgetAssistantUndo
    Set addedSheet = target: Set undoOrigin = origin: undoValid = True: undo = True
    PublishLocalSheet = "Создан лист «" & title & "», диапазон " & body.Address(False, False)
    Exit Function
Failed:
    failure = Err.Description
    If Not target Is Nothing Then
        Application.DisplayAlerts = False: target.Delete: Application.DisplayAlerts = before
    End If
    Err.Raise 5, , failure
End Function
