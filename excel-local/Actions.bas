Option Explicit

Private rememberedSheet As Worksheet
Private rememberedArea As String
Private orderKey As String
Private priceSheet As Worksheet
Private priceAddress As String

Private Function Has(ByVal text As String, ByVal expression As String) As Boolean
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp")
    rx.Pattern = expression
    rx.IgnoreCase = True
    Has = rx.Test(text)
End Function

Public Sub ResetActionMemory()
    Set rememberedSheet = Nothing
    Set priceSheet = Nothing
    orderKey = ""
End Sub

Private Function Field(ByVal area As Range, ByVal names As String) As Long
    Dim col As Long, heading As String
    For col = 1 To area.Columns.Count
        heading = LCase$(Trim$(Split(CStr(area.Cells(1, col).Value2) & ",", ",")(0)))
        If InStr("|" & names & "|", "|" & heading & "|") > 0 And Len(heading) > 0 Then
            If Field <> 0 Then Err.Raise 5, , "В таблице несколько столбцов «" & heading & "». Уточните выделение."
            Field = col
        End If
    Next
    If Field = 0 Then Err.Raise 5, , "В выделенной таблице нужен столбец «" & Split(names, "|")(0) & "»."
End Function

Private Function Body(ByVal area As Range, ByVal names As String) As Range
    Set Body = area.Cells(2, Field(area, names)).Resize(area.Rows.Count - 1)
End Function

Private Function ColumnRef(ByVal area As Range, ByVal names As String) As String
    ColumnRef = area.Cells(2, Field(area, names)).Address(False, False)
End Function

Private Function SameContext(ByVal area As Range) As Boolean
    If rememberedSheet Is Nothing Then Exit Function
    SameContext = rememberedSheet Is area.Parent And rememberedArea = area.Address
End Function

Private Function RankedDiscount(ByVal area As Range, ByVal lowest As Boolean) As String
    Dim data As Variant, i As Long, discount As Long, product As Long, key As Long, best As Double, found As Boolean, n As Long
    discount = Field(area, "скидка"): product = Field(area, "товар|название товара"): key = Field(area, "заказ|номер заказа")
    data = area.Value2
    For i = 2 To UBound(data)
        If IsNumeric(data(i, discount)) And Not IsEmpty(data(i, discount)) Then
            If Not found Or (lowest And data(i, discount) < best) Or (Not lowest And data(i, discount) > best) Then best = data(i, discount)
            found = True
        End If
    Next
    If Not found Then Err.Raise 5, , "Нет числовых скидок."
    For i = 2 To UBound(data)
        If Not IsEmpty(data(i, discount)) And data(i, discount) = best Then
            n = n + 1
            RankedDiscount = RankedDiscount & data(i, product) & " · " & PercentText(best) & " · заказ " & data(i, key) & vbCrLf
            orderKey = CStr(data(i, key))
        End If
    Next
    If n <> 1 Then orderKey = ""
    Set rememberedSheet = area.Parent
    rememberedArea = area.Address
End Function

Private Function FollowOrder(ByVal area As Range, ByVal others As Boolean) As String
    Dim data As Variant, key As Long, product As Long, discount As Long, row As Long, i As Long
    If Not SameContext(area) Or Len(orderKey) = 0 Then Err.Raise 5, , "Какой заказ вы имеете в виду? Укажите его номер."
    key = Field(area, "заказ|номер заказа")
    data = area.Value2
    For i = 2 To UBound(data)
        If CStr(data(i, key)) = orderKey Then
            If row > 0 Then Err.Raise 5, , "Номер заказа встречается несколько раз. Уточните товар."
            row = i
        End If
    Next
    If row = 0 Then Err.Raise 5, , "Прежнего заказа уже нет в выделении."
    If Not others Then
        FollowOrder = data(row, Field(area, "цена|цена продажи")) & " руб. · заказ " & orderKey
        Exit Function
    End If
    product = Field(area, "товар|название товара"): discount = Field(area, "скидка")
    For i = 2 To UBound(data)
        If i <> row And data(i, product) = data(row, product) Then FollowOrder = FollowOrder & data(i, key) & " · " & PercentText(data(i, discount)) & vbCrLf
    Next
    If Len(FollowOrder) = 0 Then FollowOrder = "Других заказов с этим товаром нет."
End Function

Private Function FillColumn(ByVal target As Range, ByVal heading As String, ByVal formula As String, ByRef undo As Boolean) As String
    Dim commands As String, preview As String, first As Range
    If Len(heading) > 0 Then
        If Application.CountA(target) > 0 Then Err.Raise 5, , "Место для нового столбца занято."
        commands = "SET_VALUE|" & target.Cells(1).Address(False, False) & "|" & heading & vbLf
    End If
    Set first = target.Cells(2)
    commands = commands & "SET_FORMULA|" & first.Address(False, False) & "|" & formula
    If target.Rows.Count > 2 Then commands = commands & vbLf & "FILL_DOWN|" & first.Address(False, False) & "|" & target.Cells(target.Rows.Count).Address(False, False)
    preview = PreviewText(commands, target.Parent)
    If Left$(preview, Len(PreviewErrorPrefix)) = PreviewErrorPrefix Then Err.Raise 5, , preview
    FillColumn = ApplyReversible(commands, target.Parent, IIf(Len(heading) > 0, 100002, 10000))
    undo = FillColumn Like "Выполнено действий: * из *"
    If undo Then FillColumn = "Заполнен столбец «" & target.Cells(1).Text & "», диапазон " & target.Address(False, False) & "."
End Function

Public Function AddPrice(ByVal area As Range, ByRef undo As Boolean) As String
    Dim catalogue As Worksheet, source As Range, sku As Range, prices As Range, target As Range, seen As Object, cell As Range
    Dim prefix As String, formula As String, missing As Long, item As String, sample As String
    On Error Resume Next
    Set catalogue = area.Parent.Parent.Worksheets("Прайс")
    On Error GoTo 0
    If catalogue Is Nothing Then Err.Raise 5, , "В книге нет листа «Прайс»."
    If catalogue Is area.Parent Then Err.Raise 5, , "Выберите таблицу заказов для добавления цены."
    Set source = catalogue.UsedRange
    Set sku = Body(source, "артикул"): Set prices = Body(source, "цена|цена продажи")
    Set seen = CreateObject("Scripting.Dictionary"): seen.CompareMode = vbTextCompare
    For Each cell In sku.Cells
        item = CStr(cell.Value2)
        If Len(item) > 0 Then
            If InStr(item, "*") Or InStr(item, "?") Or InStr(item, "~") Then Err.Raise 5, , "В артикулах используются специальные символы поиска. Нужно точное сопоставление."
            If seen.Exists(item) Then Err.Raise 5, , "В прайсе повторяется артикул " & item & ". Уточните цену."
            seen.Add item, True
        End If
    Next
    For Each cell In Body(area, "артикул").Cells
        item = CStr(cell.Value2)
        If Not seen.Exists(item) Then
            missing = missing + 1
            If missing <= 5 Then sample = sample & " " & item
        End If
    Next
    If missing > 0 Then Err.Raise 5, , "В прайсе нет соответствия для строк: " & missing & ". Артикулы:" & sample & "."
    For Each cell In area.Rows(1).Cells
        If StrComp(CStr(cell.Value2), "Цена по прайсу", vbTextCompare) = 0 Then Err.Raise 5, , "Столбец «Цена по прайсу» уже существует."
    Next
    Set target = area.Columns(area.Columns.Count).Offset(0, 1)
    If Application.CountA(target.EntireColumn) <> 0 Then Err.Raise 5, , "Столбец справа занят. Укажите свободное место."
    prefix = "'" & Replace(catalogue.Name, "'", "''") & "'!"
    formula = "=INDEX(" & prefix & prices.Address & ",MATCH(" & ColumnRef(area, "артикул") & "," & prefix & sku.Address & ",0))"
    AddPrice = FillColumn(target, "Цена по прайсу", formula, undo)
    If undo Then
        Set priceSheet = area.Parent
        priceAddress = target.Address
    End If
End Function

Public Function RouteAction(ByVal q As String, ByVal editing As Boolean, ByRef answer As String, ByRef undo As Boolean) As Boolean
    Dim area As Range, qty As Range, price As Range, formula As String, expected As String, rx As Object
    On Error GoTo Failed
    q = LCase$(Replace(q, "ё", "е"))
    If TypeName(Selection) <> "Range" Then Exit Function
    Set area = Selection
    If area.CountLarge = 1 Then Set area = ActiveSheet.UsedRange
    Set area = Application.Intersect(area, ActiveSheet.UsedRange)
    If area Is Nothing Then Exit Function
    If area.Areas.Count <> 1 Or area.Rows.Count < 2 Then Exit Function
    RouteAction = True
    If editing And Has(q, "только для|только в строк|кроме|за исключением|для города|для заказов из|для строк где|только где") Then
        answer = "Чтобы ограничить правку, выделите нужные строки и укажите операцию отдельно."
        Exit Function
    End If
    If editing And Has(q, "умнож.*цен.*количеств|цен.*умнож.*количеств") And Has(q, "заполн") And Not Has(q, "скидк|себестоим|прибыл|лимит|если|больше|меньше") Then
        Set rx = CreateObject("VBScript.RegExp")
        rx.Pattern = "столб(ец|це) +([a-z]{1,3})([^a-z0-9]|$)"
        If rx.Test(q) Then
            Dim destination As Range, destCol As Long
            destCol = area.Parent.Range(rx.Execute(q)(0).SubMatches(1) & "1").Column
            Set destination = area.Parent.Cells(area.Row, destCol).Resize(area.Rows.Count, 1)
            If Application.Intersect(destination, area) Is Nothing Then Err.Raise 5, , "Столбец назначения вне выделенной таблицы."
            If Application.Intersect(destination, area).Address <> destination.Address Then Err.Raise 5
            If destCol = area.Column + Field(area, "цена|цена продажи") - 1 Or destCol = area.Column + Field(area, "количество|кол-во") - 1 Then Err.Raise 5, , "Столбец назначения содержит исходную цену или количество. Выберите столбец результата."
            If Application.CountA(destination.Offset(1).Resize(destination.Rows.Count - 1)) > 0 Then Err.Raise 5, , "Столбец назначения уже содержит данные. Уточните, нужно ли их заменить."
            formula = "=" & ColumnRef(area, "цена|цена продажи") & "*" & ColumnRef(area, "количество|кол-во")
            answer = FillColumn(destination, "", formula, undo)
            Exit Function
        End If
    End If
    If editing And Has(q, "(добав|заполн|подтян|рассчитай)") And Has(q, "(в столбец|в столбце|в ячейку|начиная с) +[a-z]{1,3}([0-9]+|[^а-яa-z0-9]|$)") Then
        answer = "Указан отдельный адрес назначения. Выделите целевую таблицу и используйте название столбца, чтобы проверить границы записи."
        Exit Function
    End If
    If Has(q, "цен.*не нашлась|не нашлась.*цен") And Not priceSheet Is Nothing Then
        If Not priceSheet Is area.Parent Then Err.Raise 5, , "Выберите лист последнего сопоставления."
        Dim pc As Range, targetPrice As Range, bad As Long, itemCol As Long
        Set pc = priceSheet.Range(priceAddress)
        If pc.Cells(1).Value2 <> "Цена по прайсу" Then Err.Raise 5, , "Столбец последнего сопоставления изменился."
        itemCol = Field(area, "товар")
        For Each targetPrice In pc.Cells
            If IsError(targetPrice.Value2) Then
                bad = bad + 1
                answer = answer & priceSheet.Cells(targetPrice.Row, area.Column + itemCol - 1).Text & vbCrLf
            End If
        Next
        answer = answer & "Строк без цены: " & bad
    ElseIf Has(q, "(другие|остальные).*(заказ).*(товар|с ним)") Then
        answer = FollowOrder(area, True)
    ElseIf Has(q, "(у него|в этом заказе|этот товар|он|она) (стоит|цена)|цен.*(у него|этом заказе|этот товар)|сколько стоит (он|она|этот товар)|какая у него цена") Then
        answer = FollowOrder(area, False)
    ElseIf Not editing And Has(q, "скидк") And Has(q, "(наибольш|максималь|самая большая|самой большой|больше всего|наименьш|минималь)") And Not Has(q, "(город|статус|москв|тул|отсорт|поставь|подсвет|первые|топ)") Then
        answer = RankedDiscount(area, Has(q, "минималь|наименьш"))
    ElseIf editing And Has(q, "(добав|подтян|подстав|встав)") And Has(q, "цен") And Has(q, "прайс") And Not Has(q, "новом листе|новый лист") Then
        answer = AddPrice(area, undo)
    ElseIf editing And Has(q, "результат") And Has(q, "формул|рассчитай|посчитай") And Has(q, "стоимост|прибыл|лимит") Then
        formula = ColumnRef(area, "цена|цена продажи") & "*" & ColumnRef(area, "количество|кол-во")
        If Has(q, "прибыл") Then formula = "(" & ColumnRef(area, "цена|цена продажи") & "-" & ColumnRef(area, "себестоимость") & ")*" & ColumnRef(area, "количество|кол-во")
        If Has(q, "выше лимита") Then formula = "IF(" & formula & ">" & ColumnRef(area, "лимит") & ",""Выше лимита"",""В пределах"")"
        answer = FillColumn(area.Columns(Field(area, "результат")), "", "=" & formula, undo)
    ElseIf Has(q, "на какую общую сумму|общая стоимость|суммарная стоимость") And Not Has(q, "скидк|город|статус|готов|москв|если|по городам") Then
        Set price = Body(area, "цена|цена продажи"): Set qty = Body(area, "количество|кол-во")
        answer = Application.WorksheetFunction.SumProduct(price, qty) & " руб."
    ElseIf Has(q, "^(сколько|выведи кол-во|посчитай количество) строк") And Has(q, "количеств|кол-во") And Has(q, "больше (десяти|[0-9]+)[?. ]*$") And Not Has(q, " и | или |город|статус") Then
        Set rx = CreateObject("VBScript.RegExp"): rx.Pattern = "больше (десяти|[0-9]+)"
        expected = rx.Execute(q)(0).SubMatches(0)
        If expected = "десяти" Then expected = "10"
        answer = Application.CountIf(Body(area, "количество|кол-во"), ">" & expected) & " из " & area.Rows.Count - 1
    ElseIf OrderSelection(q, area, answer) Then
        orderKey = ""
    ElseIf ExtraAction(q, area, editing, answer, undo) Then
        orderKey = ""
    ElseIf SheetActions(q, area, editing, answer, undo) Then
        orderKey = ""
    ElseIf MoreActions(q, area, editing, answer, undo) Then
        orderKey = ""
    Else
        Set rememberedSheet = Nothing: orderKey = ""
        RouteAction = False
    End If
    Exit Function
Failed:
    RouteAction = True: answer = Err.Description
End Function

Public Function EditBoundary(ByVal q As String, ByVal commands As String, ByVal area As Range) As String
    Dim line As Variant, fields() As String, target As Range, allowed As Range, rx As Object, m As Object
    Dim styleOnly As Boolean, sorting As Boolean
    q = LCase$(q)
    If Has(q, "добав|новый столбец|новом листе|создай лист") Then
        EditBoundary = "Уточните, откуда взять данные и куда добавить новый результат."
        Exit Function
    End If
    If area.CountLarge = 1 Then Set area = area.Parent.UsedRange
    Set rx = CreateObject("VBScript.RegExp")
    rx.Pattern = "(^|[^a-z0-9])([$]?[a-z]{1,3}[$]?[1-9][0-9]*(:[$]?[a-z]{1,3}[$]?[1-9][0-9]*)?)([^a-z0-9]|$)"
    rx.IgnoreCase = True
    If rx.Test(q) Then
        Set m = rx.Execute(q)(0)
        On Error Resume Next
        Set allowed = area.Parent.Range(m.SubMatches(1))
        On Error GoTo 0
    End If
    styleOnly = Has(q, "подсвет|полужир|жирным|выдели цвет|оформ|формат|перенос текста|залив")
    sorting = Has(q, "сортиров|отсорт|сортиру|рассорт")
    On Error GoTo Denied
    For Each line In Split(Replace(commands, vbCr, ""), vbLf)
        If Len(Trim$(line)) Then
            fields = Split(Trim$(line), "|")
            Set target = area.Parent.Range(fields(1))
            If Not target.Parent Is area.Parent Then GoTo Denied
            Select Case UCase$(fields(0))
                Case "SORT"
                    If Not sorting Or target.Address <> area.Address Then GoTo Denied
                Case "BOLD", "ITALIC", "FONT_COLOR", "FILL_COLOR", "FONT_SIZE", "FONT_NAME", "UNDERLINE"
                    If Not styleOnly Then GoTo Denied
                    If Not Application.Intersect(area, target).Address = target.Address Then GoTo Denied
                Case "SET_VALUE", "SET_FORMULA", "FILL_DOWN", "FILL_RIGHT", "CLEAR_CONTENTS", "UPPER_CASE", "LOWER_CASE", "PROPER_CASE"
                    If styleOnly Or allowed Is Nothing Then GoTo Denied
                    If UCase$(fields(0)) Like "FILL_*" Then Set target = area.Parent.Range(fields(1) & ":" & fields(2))
                    If Not Has(q, "запиши|заполн|встав|замени|очист|удали|протян|регистр") Then GoTo Denied
                    If Application.Intersect(target, allowed).Address <> target.Address Then GoTo Denied
                Case Else
                    GoTo Denied
            End Select
        End If
    Next
    Exit Function
Denied:
    EditBoundary = "Уточните действие и целевой диапазон. Предложенные команды выходят за разрешённые границы запроса."
End Function

Public Function NeedsAnalysis(ByVal q As String) As Boolean
    If Has(q, "в рублях.*(разделител|после запятой)") Then Exit Function
    NeedsAnalysis = Has(LCase$(Trim$(q)), "^(покажи|найди|сколько|како|каки|у како|на какую|есть ли|что |где |назови|выведи|чему|когда)")
End Function

Public Function ClarifyAction(ByVal q As String) As String
    q = LCase$(q)
    If Has(q, "удал.*лишн|оставь правильн") Then ClarifyAction = "По каким признакам определить лишнюю запись и какую запись сохранить?"
    If Has(q, "заполн.*как обычно") Then ClarifyAction = "По какому правилу заполнить пропуски и в каком столбце?"
End Function
Private Function NativeCommand(ByVal area As Range, ByVal op As String, ByVal args As String, ByRef undo As Boolean) As String
    NativeCommand = ApplyReversible("LOCAL_" & op & "|" & area.Address & "|" & args, area.Parent)
    undo = NativeCommand Like "Выполнено действий: * из *"
    If undo Then NativeCommand = "Готово · " & area.Parent.Name & " · " & area.Address(False, False)
End Function

Public Function ExecuteLocalCommand(ByVal command As String, ByVal sheet As Worksheet) As String
    Dim f() As String, area As Range, i As Long, col As Long, key As Variant, cell As Range, value As String, fmt As FormatCondition
    f = Split(command, "|")
    Set area = sheet.Range(f(1))
    Select Case f(0)
        Case "LOCAL_FORMULA"
            area.FormulaR1C1 = f(2)
        Case "LOCAL_WRITE"
            ExecuteLocalCommand = WriteCalculatedColumn(area, Split(f(2), ","))
            Exit Function
        Case "LOCAL_SORT"
            With sheet.Sort
                .SortFields.Clear
                For Each key In Split(f(2), ",")
                    col = CLng(key)
                    .SortFields.Add Key:=area.Columns(Abs(col)), Order:=IIf(col > 0, xlAscending, xlDescending)
                Next
                .SetRange area
                .Header = xlYes
                .Orientation = xlTopToBottom
                .Apply
            End With
        Case "LOCAL_HEADING"
            area.Font.Bold = True: area.WrapText = True
        Case "LOCAL_MONEY"
            area.NumberFormat = "#,##0.00 ""руб."""
        Case "LOCAL_TRIM"
            For Each cell In area.Cells
                If Not cell.HasFormula And VarType(cell.Value2) = vbString Then
                    value = Trim$(cell.Value2)
                    If value <> cell.Value2 Then cell.Value2 = "'" & value
                End If
            Next
        Case "LOCAL_HIGHLIGHT"
            Set fmt = area.FormatConditions.Add(xlExpression, Formula1:="=(" & f(2) & "=0)*(" & f(2) & "<>"""")")
            fmt.Interior.Color = RGB(255, 242, 180)
        Case Else
            Err.Raise 5, , "Неизвестный тип локального действия."
    End Select
    ExecuteLocalCommand = "Выполнено действий: 1 из 1"
End Function

Private Function MoreActions(ByVal q As String, ByVal area As Range, ByVal editing As Boolean, ByRef answer As String, ByRef undo As Boolean) As Boolean
    Dim target As Range, keys As String, data As Variant, i As Long, row As Long, a As Long, b As Long, c As Long, n As Long
    Dim value As Double, best As Double, label As String, qty As Range
    MoreActions = True
    If editing And Has(q, "отсорт|сортиров|поставь.*сверху") Then
        If Has(q, "городу|городам") And Has(q, "дорог") Then
            keys = Field(area, "город") & "," & -Field(area, "цена")
        ElseIf Has(q, "скидк") And Has(q, "ранн") And Has(q, "номер") Then
            keys = -Field(area, "скидка") & "," & Field(area, "дата") & "," & Field(area, "заказ")
        ElseIf Has(q, "дешев.*дорог|цен.*возрастан") Then
            keys = Field(area, "цена")
        ElseIf Has(q, "дорог.*дешев|цен.*убыван") Then
            keys = -Field(area, "цена")
        Else
            answer = "По каким столбцам сортировать и в каком порядке?"
            Exit Function
        End If
        answer = NativeCommand(area, "SORT", keys, undo)
    ElseIf editing And Has(q, "заголов") And Has(q, "полужир") And Has(q, "перенос") Then
        answer = NativeCommand(area.Rows(1), "HEADING", "", undo)
    ElseIf editing And Has(q, "условн.*формат|подсвечивай|подсвет") And Has(q, "количеств.*(равно нулю|равно 0)") And Has(q, "желт") Then
        Set target = area.Offset(1).Resize(area.Rows.Count - 1)
        answer = NativeCommand(target, "HIGHLIGHT", Body(area, "количество|кол-во").Cells(1).Address(False, True), undo)
    ElseIf editing And Has(q, "пробел") And Has(q, "крайни|начале и конце") Then
        If Has(q, "поставщик") Then
            Set target = Body(area, "код поставщика")
        ElseIf Has(q, "товар") Then
            Set target = Body(area, "товар|название товара")
        Else
            answer = "В каком столбце убрать крайние пробелы?"
            Exit Function
        End If
        answer = NativeCommand(target, "TRIM", "", undo)
    ElseIf Has(q, "по каждой линии|какой линии") And Has(q, "средняя температура|процентиль") Then
        Dim re As Object
        Set re = CreateObject("VBScript.RegExp"): re.Pattern = "([0-9]+)[^ ]* процентиль"
        If Has(q, "процентиль") Then
            If Not re.Test(q) Then Err.Raise 5, , "Какой процентиль нужен?"
            value = CDbl(re.Execute(q)(0).SubMatches(0)) / 100
        End If
        answer = GroupStats(area, Has(q, "процентиль"), value)
    ElseIf Has(q, "медиан") And Has(q, "длительност") And Not Has(q, "по |кажд|лини") Then
        answer = Application.WorksheetFunction.Median(Body(area, "длительность")) & " с"
    ElseIf Has(q, "последн.*заказ") And Has(q, "товар") Then
        answer = "Заказ " & area.Cells(area.Rows.Count, Field(area, "заказ")).Text & " · " & area.Cells(area.Rows.Count, Field(area, "товар")).Text
    ElseIf Has(q, "статус.*отменен") And Has(q, "долю|доля") And Not Has(q, "город|цена|скидк") Then
        n = Application.CountIf(Body(area, "статус"), "Отменён")
        answer = n & " из " & area.Rows.Count - 1 & " · " & PercentText(n / (area.Rows.Count - 1))
    ElseIf Has(q, "закрыли позже срока|закрыты позже срока") Then
        data = area.Value2: a = Field(area, "срок"): b = Field(area, "закрыт"): c = Field(area, "документ")
        For i = 2 To UBound(data)
            If IsNumeric(data(i, b)) And Not IsEmpty(data(i, a)) Then
                If data(i, b) > data(i, a) Then answer = answer & data(i, c) & " · " & data(i, b) - data(i, a) & " дн." & vbCrLf
            End If
        Next
        If Len(answer) = 0 Then answer = "Просроченных закрытых документов нет."
    ElseIf Has(q, "получен раньше всех|самый ранний документ") Then
        Set target = Body(area, "получен")
        best = Application.Min(target)
        row = Application.Match(best, target, 0) + 1
        answer = "Документ " & area.Cells(row, Field(area, "документ")).Text & " · " & Format$(CDate(best), "dd.mm.yyyy")
    ElseIf Has(q, "прибыл") And Has(q, "больше всего|максималь") And Not editing Then
        data = area.Value2: a = Field(area, "цена"): b = Field(area, "себестоимость"): c = Field(area, "количество")
        For i = 2 To UBound(data)
            value = (data(i, a) - data(i, b)) * data(i, c)
            If row = 0 Or value > best Then best = value: row = i
        Next
        answer = data(row, Field(area, "товар")) & " · строка " & row + area.Row - 1 & " · " & best & " руб."
    Else
        MoreActions = False
    End If
End Function

Private Function PercentText(ByVal value As Double) As String
    PercentText = CStr(Round(value * 100, 2)) & "%"
End Function
Private Function GroupRevenue(ByVal area As Range, ByVal onlyReady As Boolean) As Variant
    Dim data As Variant, totals As Object, counts As Object, key As Variant, keyList As Variant, i As Long, j As Long
    Dim city As Long, status As Long, price As Long, qty As Long, discount As Long, amount As Double, output() As Variant
    Set totals = CreateObject("Scripting.Dictionary"): Set counts = CreateObject("Scripting.Dictionary")
    data = area.Value2: city = Field(area, "город"): status = Field(area, "статус")
    price = Field(area, "цена"): qty = Field(area, "количество"): discount = Field(area, "скидка")
    For i = 2 To UBound(data)
        If (onlyReady And data(i, status) = "Готов") Or (Not onlyReady And data(i, status) <> "Отменён") Then
            key = CStr(data(i, city))
            amount = CDbl(data(i, price)) * CDbl(data(i, qty)) * (1 - CDbl(data(i, discount)))
            totals(key) = totals(key) + amount: counts(key) = counts(key) + 1
        End If
    Next
    If totals.Count = 0 Then Err.Raise 5, , "Подходящих заказов нет."
    keyList = totals.Keys
    For i = 0 To UBound(keyList) - 1
        For j = i + 1 To UBound(keyList)
            If totals(keyList(j)) > totals(keyList(i)) Then
                key = keyList(j): keyList(j) = keyList(i): keyList(i) = key
            End If
        Next
    Next
    ReDim output(1 To totals.Count + 2, 1 To 3)
    output(1, 1) = "Город": output(1, 2) = "Выручка": output(1, 3) = "Число заказов"
    For i = 0 To UBound(keyList)
        key = keyList(i): output(i + 2, 1) = key: output(i + 2, 2) = Round(totals(key), 2): output(i + 2, 3) = counts(key)
        output(UBound(output), 2) = output(UBound(output), 2) + output(i + 2, 2)
        output(UBound(output), 3) = output(UBound(output), 3) + counts(key)
    Next
    output(UBound(output), 1) = "Итого": GroupRevenue = output
End Function

Private Function GroupStats(ByVal area As Range, ByVal percentile As Boolean, ByVal fraction As Double) As String
    Dim data As Variant, groups As Object, series As Collection, line As Long, measure As Long, i As Long, j As Long, key As Variant
    Dim values() As Variant, result As Double, leader As String, best As Double
    data = area.Value2: line = Field(area, "линия")
    If percentile Then measure = Field(area, "длительность") Else measure = Field(area, "температура")
    Set groups = CreateObject("Scripting.Dictionary")
    For i = 2 To UBound(data)
        key = CStr(data(i, line))
        If IsNumeric(data(i, measure)) And Not IsEmpty(data(i, measure)) Then
            If Not groups.Exists(key) Then
                Set series = New Collection: groups.Add key, series
            End If
            groups(key).Add CDbl(data(i, measure))
        End If
    Next
    For Each key In groups.Keys
        Set series = groups(key): ReDim values(1 To series.Count)
        For j = 1 To series.Count: values(j) = series(j): Next
        If percentile Then
            result = Application.WorksheetFunction.Percentile_Inc(values, fraction)
        Else
            result = Application.WorksheetFunction.Average(values)
        End If
        If Len(leader) = 0 Or result > best Then leader = CStr(key): best = result
        GroupStats = GroupStats & key & " · " & Round(result, IIf(percentile, 1, 3)) & " · замеров: " & series.Count & vbCrLf
    Next
    If Not percentile Then GroupStats = "Наибольшая средняя температура: " & leader & vbCrLf & GroupStats
End Function

Private Function JoinIndex(ByVal area As Range, ByVal outputName As String) As Object
    Dim keyCol As Long, valueCol As Long, i As Long, data As Variant, result As Object, key As String
    keyCol = Field(area, "артикул"): valueCol = Field(area, outputName): data = area.Value2
    Set result = CreateObject("Scripting.Dictionary"): result.CompareMode = vbTextCompare
    For i = 2 To UBound(data)
        key = CStr(data(i, keyCol))
        If Len(key) > 0 Then
            If result.Exists(key) Then Err.Raise 5, , "Повтор артикула " & key & " в справочнике " & area.Parent.Name
            result.Add key, data(i, valueCol)
        End If
    Next
    Set JoinIndex = result
End Function

Private Function SheetActions(ByVal q As String, ByVal area As Range, ByVal editing As Boolean, ByRef answer As String, ByRef undo As Boolean) As Boolean
    Dim data As Variant, output As Variant, t() As Variant, n As Long, i As Long, j As Long, name As String
    Dim prices As Object, stocks As Object, names As Object, demands As Object, key As Variant, rx As Object, missing As String
    Dim sku As Long, price As Long, qty As Long, status As Long, ord As Long, discount As Long
    Dim pr As Range, stock As Range
    SheetActions = True
    If Has(q, "город") And Has(q, "выручк") And (Has(q, "три|топ.3") Or (editing And Has(q, "отчет"))) Then
        output = GroupRevenue(area, Not editing)
        If editing Then
            name = "Отчёт по городам"
        Else
            For i = 2 To Application.Min(4, UBound(output) - 1)
                answer = answer & output(i, 1) & " · " & output(i, 2) & " руб." & vbCrLf
            Next
            Exit Function
        End If
    ElseIf editing And Has(q, "новом листе|новый лист") And Has(q, "готовые заказы") And Has(q, "ненулев") Then
        data = area.Value2: status = Field(area, "статус"): qty = Field(area, "количество"): price = Field(area, "цена"): discount = Field(area, "скидка")
        For i = 2 To UBound(data)
            If data(i, status) = "Готов" And data(i, qty) <> 0 Then n = n + 1
        Next
        ReDim t(1 To n + 1, 1 To UBound(data, 2) + 1)
        For j = 1 To UBound(data, 2): t(1, j) = data(1, j): Next
        t(1, UBound(t, 2)) = "Сумма после скидки": n = 1
        For i = 2 To UBound(data)
            If data(i, status) = "Готов" And data(i, qty) <> 0 Then
                n = n + 1
                For j = 1 To UBound(data, 2): t(n, j) = data(i, j): Next
                t(n, UBound(t, 2)) = data(i, qty) * data(i, price) * (1 - data(i, discount))
            End If
        Next
        output = t: name = "Готовые заказы"
    ElseIf Has(q, "прайс|остат") And (Has(q, "артикул|сводка склада|потребность")) Then
        Set pr = area.Parent.Parent.Worksheets("Прайс").UsedRange
        Set stock = area.Parent.Parent.Worksheets("Остатки").UsedRange
        Set prices = JoinIndex(pr, "цена"): Set stocks = JoinIndex(stock, "остаток")
        If editing And Has(q, "сводка склада|потребность") Then
            Set names = JoinIndex(pr, "товар"): Set demands = CreateObject("Scripting.Dictionary")
            If Has(q, "потребность") Then
                name = "Потребность": sku = Field(area, "артикул"): status = Field(area, "статус"): qty = Field(area, "количество"): data = area.Value2
                For i = 2 To UBound(data)
                    If data(i, status) = "Ожидает" Then
                        key = CStr(data(i, sku))
                        If Not stocks.Exists(key) Or Not prices.Exists(key) Then Err.Raise 5, , "Артикул отсутствует в справочниках: " & key
                        demands(key) = demands(key) + data(i, qty)
                    End If
                Next
            Else
                name = "Сводка склада"
            End If
            ReDim t(1 To prices.Count + 1, 1 To 4)
            t(1, 1) = "Артикул": t(1, 2) = "Товар": t(1, 3) = "Цена": t(1, 4) = "Остаток"
            If name = "Потребность" Then t(1, 2) = "Ожидает, шт.": t(1, 3) = "Остаток": t(1, 4) = "Не хватает"
            n = 1
            For Each key In prices.Keys
                If Not stocks.Exists(key) Then Err.Raise 5, , "Нет остатка для " & key
                n = n + 1: t(n, 1) = key
                If name = "Потребность" Then
                    t(n, 2) = CDbl(demands(key)): t(n, 3) = stocks(key): t(n, 4) = Application.Max(0, t(n, 2) - t(n, 3))
                Else
                    t(n, 2) = names(key): t(n, 3) = prices(key): t(n, 4) = stocks(key)
                End If
            Next
            output = t
        ElseIf Not editing And Has(q, "ниже цены|которых нет") Then
            data = area.Value2: sku = Field(area, "артикул"): ord = Field(area, "заказ"): price = Field(area, "цена")
            For i = 2 To UBound(data)
                key = CStr(data(i, sku))
                If Has(q, "ниже цены") Then
                    If prices.Exists(key) Then
                        If data(i, price) < prices(key) Then answer = answer & data(i, ord) & " · " & key & " · " & data(i, price) & " / " & prices(key) & " руб." & vbCrLf
                    End If
                Else
                    missing = "": If Not prices.Exists(key) Then missing = "Прайс "
                    If Not stocks.Exists(key) Then missing = missing & "Остатки"
                    If Len(missing) > 0 Then answer = answer & key & " · " & missing & vbCrLf
                End If
            Next
            If Len(answer) = 0 Then answer = "Совпадений с условием нет."
            Exit Function
        ElseIf Not editing And Has(q, "стоит") And Has(q, "остат") Then
            For Each key In prices.Keys
                If InStr(" " & q & " ", " " & LCase$(key) & " ") > 0 Then
                    If Not stocks.Exists(key) Then Err.Raise 5, , "Нет записи об остатке."
                    answer = key & " · " & prices(key) & " руб. · остаток " & stocks(key) & " шт.": Exit Function
                End If
            Next
            answer = "Уточните артикул из прайса.": Exit Function
        Else
            SheetActions = False: Exit Function
        End If
    Else
        SheetActions = False: Exit Function
    End If
    answer = PublishLocalSheet(area.Parent, name, output, undo)
End Function
Private Function CutoffDate(ByVal q As String) As Date
    Dim rx As Object, m As Object, months As Variant, i As Long, result As Date
    Set rx = CreateObject("VBScript.RegExp")
    rx.Pattern = "([0-9]{1,2}) ([а-я]+) ([0-9]{4})"
    months = Split("января февраля марта апреля мая июня июля августа сентября октября ноября декабря")
    If rx.Test(q) Then
        Set m = rx.Execute(q)(0)
        For i = 0 To 11
            If months(i) = m.SubMatches(1) Then
                result = DateSerial(CLng(m.SubMatches(2)), i + 1, CLng(m.SubMatches(0)))
                If Day(result) = CLng(m.SubMatches(0)) Then CutoffDate = result: Exit Function
            End If
        Next
    End If
    Err.Raise 5, , "Укажите дату, например 31 декабря 2025."
End Function

Private Function ExtraAction(ByVal q As String, ByVal area As Range, ByVal editing As Boolean, ByRef answer As String, ByRef undo As Boolean) As Boolean
    Dim i As Long, a As Long, b As Long, c As Long, data As Variant, target As Range, formula As String, cmds As String, key As Variant, cutoff As Date
    Dim re As Object, token As String, n As Long
    ExtraAction = True
    If Has(q, "стоит.*строк") And Has(q, "количеств") Then
        Set re = CreateObject("VBScript.RegExp"): re.Pattern = "в (третьей|первой|второй|[0-9]+)(-й)? строке"
        If Not re.Test(q) Then ExtraAction = False: Exit Function
        token = re.Execute(q)(0).SubMatches(0)
        Select Case token
            Case "первой": n = 1
            Case "второй": n = 2
            Case "третьей": n = 3
            Case Else: n = CLng(token)
        End Select
        i = n - area.Row + 1
        If i < 2 Or i > area.Rows.Count Then Err.Raise 5, , "Строка вне данных выделенной таблицы."
        answer = area.Cells(i, Field(area, "цена")).Value2 * area.Cells(i, Field(area, "количество")).Value2 & " руб."
    ElseIf Has(q, "просрочен") And Has(q, "на конец") Then
        cutoff = CutoffDate(q): data = area.Value2
        a = Field(area, "получен"): b = Field(area, "срок"): c = Field(area, "закрыт"): n = Field(area, "документ")
        For i = 2 To UBound(data)
            If Not IsEmpty(data(i, a)) And Not IsEmpty(data(i, b)) Then
                If data(i, a) <= CDbl(cutoff) And data(i, b) < CDbl(cutoff) And (IsEmpty(data(i, c)) Or data(i, c) > CDbl(cutoff)) Then answer = answer & data(i, n) & vbCrLf
            End If
        Next
        If Len(answer) = 0 Then answer = "Таких документов нет."
    ElseIf editing And Has(q, "проверка контакта") And Has(q, "добав") And Has(q, "есть контакт") Then
        Set target = area.Columns(area.Columns.Count).Offset(0, 1)
        If Application.CountA(target.EntireColumn) <> 0 Then Err.Raise 5, , "Столбец справа занят."
        formula = "=IF(LEN(TRIM(" & ColumnRef(area, "контакт") & "))=0,""Заполнить"",""Есть контакт"")"
        answer = FillColumn(target, "Проверка контакта", formula, undo)
    ElseIf editing And Has(q, "добав") And Has(q, "сумма после скидки") Then
        Set target = area.Columns(area.Columns.Count).Offset(0, 1)
        If Application.CountA(target.EntireColumn) <> 0 Then Err.Raise 5, , "Столбец справа занят."
        formula = "=" & ColumnRef(area, "цена") & "*" & ColumnRef(area, "количество") & "*(1-" & ColumnRef(area, "скидка") & ")"
        answer = FillColumn(target, "Сумма после скидки", formula, undo)
        If undo Then target.Offset(1).Resize(target.Rows.Count - 1).NumberFormat = "#,##0.00 ""руб."""
    ElseIf editing And Has(q, "в рублях") And Has(q, "разделител|после запятой") Then
        For Each key In Array("цена", "себестоимость", "лимит")
            If Has(q, Left$(key, 3)) Then
                Set target = Body(area, CStr(key))
                If Len(cmds) > 0 Then cmds = cmds & vbLf
                cmds = cmds & "LOCAL_MONEY|" & target.Address & "|"
            End If
        Next
        If Len(cmds) = 0 Then Err.Raise 5, , "Укажите столбцы для денежного формата."
        answer = ApplyReversible(cmds, area.Parent): undo = answer Like "Выполнено действий: * из *"
    Else
        ExtraAction = False
    End If
End Function
Private Function Consume(ByRef text As String, ByVal pattern As String) As Object
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp"): rx.Pattern = pattern
    If rx.Test(text) Then
        Set Consume = rx.Execute(text)(0)
        text = rx.Replace(text, " ")
    End If
End Function

Private Function OrderSelection(ByVal question As String, ByVal area As Range, ByRef answer As String) As Boolean
    Dim text As String, city As String, status As String, m As Object, data As Variant, i As Long, n As Long
    Dim priceMax As Double, minQty As Double, maxQty As Double, minDiscount As Double, positive As Boolean
    Dim cityCol As Long, statusCol As Long, priceCol As Long, qtyCol As Long, discountCol As Long, keyCol As Long, productCol As Long
    Dim withName As Boolean, countOnly As Boolean, result As String
    If Not Has(question, "заказ|товар") Or Not Has(question, "готов|ожида|отменен") Then Exit Function
    text = Replace(Replace(Replace(Replace(question, "«", ""), "»", ""), ChrW(&H20BD), ""), ChrW(160), " ")
    Set m = Consume(text, "(из |город )(москв[аы]|тул[аы]|омск[а]?|казан[ьи])")
    If m Is Nothing Then Exit Function
    Select Case Left$(m.SubMatches(1), 3)
        Case "мос": city = "Москва"
        Case "тул": city = "Тула"
        Case "омс": city = "Омск"
        Case "каз": city = "Казань"
    End Select
    Set m = Consume(text, "(статус(ом)? )?(готов(ых|ые|ы)?|ожида(ют|ет)|отменен(ы|ные|ных)?)")
    If m Is Nothing Then Exit Function
    Select Case Left$(m.SubMatches(2), 3)
        Case "гот": status = "Готов"
        Case "ожи": status = "Ожидает"
        Case "отм": status = "Отменён"
    End Select
    priceMax = 1E+100: minQty = -1E+100: maxQty = 1E+100: minDiscount = -1E+100
    Set m = Consume(text, "(цена ниже|стоят дешевле|дешевле|ценой ниже) ([0-9][0-9 ]*)")
    If Not m Is Nothing Then priceMax = CDbl(Replace(m.SubMatches(1), " ", ""))
    Set m = Consume(text, "количество от ([0-9]+) до ([0-9]+)( включительно)?")
    If Not m Is Nothing Then minQty = CLng(m.SubMatches(0)): maxQty = CLng(m.SubMatches(1))
    Set m = Consume(text, "(заказаны в количестве|количество) больше (нуля|0)")
    positive = Not m Is Nothing
    Set m = Consume(text, "скидка не меньше ([0-9]+) *%")
    If Not m Is Nothing Then minDiscount = CDbl(m.SubMatches(0)) / 100
    withName = Has(text, "товар"): countOnly = Has(text, "^сколько") And Not Has(text, "номер")
    Dim rx As Object
    Set rx = CreateObject("VBScript.RegExp"): rx.Global = True
    rx.Pattern = "(^|[^а-я])(покажи|какие|сколько|найди|выведи|верни|номера|номер|товары|товар|заказы|заказов|заказа|где|одновременно|общее|число|совпадений|и)(?=[^а-я]|$)"
    text = rx.Replace(text, " ")
    rx.Pattern = "[ ,.?!]+": text = rx.Replace(text, "")
    If Len(text) > 0 Then Exit Function
    data = area.Value2: keyCol = Field(area, "заказ"): cityCol = Field(area, "город"): statusCol = Field(area, "статус")
    If withName Then productCol = Field(area, "товар")
    If priceMax < 1E+100 Then priceCol = Field(area, "цена")
    If positive Or minQty > -1E+100 Then qtyCol = Field(area, "количество")
    If minDiscount > -1E+100 Then discountCol = Field(area, "скидка")
    For i = 2 To UBound(data)
        If StrComp(data(i, cityCol), city, vbTextCompare) Or StrComp(data(i, statusCol), status, vbTextCompare) Then GoTo NextOrder
        If priceCol Then
            If data(i, priceCol) >= priceMax Then GoTo NextOrder
        End If
        If qtyCol Then
            If data(i, qtyCol) < minQty Or data(i, qtyCol) > maxQty Or (positive And data(i, qtyCol) <= 0) Then GoTo NextOrder
        End If
        If discountCol Then
            If data(i, discountCol) < minDiscount Then GoTo NextOrder
        End If
        n = n + 1
        If Not countOnly And n <= 200 Then
            result = result & data(i, keyCol)
            If withName Then result = result & " · " & data(i, productCol)
            result = result & vbCrLf
        End If
NextOrder:
    Next
    answer = result & "Совпадений: " & n
    If Not countOnly And n > 200 Then answer = answer & " (показаны первые 200)"
    OrderSelection = True
End Function


Public Function WriteCalculatedColumn(ByVal target As Range, ByVal values As Variant) As String
    Dim i As Long
    For i = LBound(values) To UBound(values)
        target.Cells(i + 1).Value2 = CDbl(Replace(values(i), ".", Application.DecimalSeparator))
    Next
    WriteCalculatedColumn = "Выполнено действий: 1 из 1"
End Function
