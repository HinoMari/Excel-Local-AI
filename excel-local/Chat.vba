Option Explicit

Private WithEvents excelEvents As Excel.Application
Private contextChangedWhileWaiting As Boolean
Private transcriptHandle As LongPtr
Private busy As Boolean
Private startedAt As Double
Private lastSecond As Long
Private ready As Boolean
Private laidOut As Boolean
Private adjusting As Boolean
Private editing As Boolean
Private previousTurn As String
Private savedFilter As String
Private requests As Collection
Private requestIndex As Long
Private draft As String
Private navigating As Boolean

Private Sub UserForm_Initialize()
    StyleAssistantForm Me
    Set excelEvents = Application
    Set requests = New Collection
    requestIndex = 1
    Set imgMode.Picture = SwitchPicture(False)
    Set imgEditing.Picture = SwitchPicture(True)
    UpdateMode
    txtChat.Text = "Ассистент: Задайте вопрос о таблице или переключитесь в режим редактирования."
    UpdateSelection
    RefreshConnection
    laidOut = True
    UserForm_Resize
End Sub

Private Sub UserForm_Activate()
    EnableAssistantResize Me.Caption
    LayoutTranscript Me, txtChat, transcriptHandle
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub

Private Sub UserForm_Resize()
    If Not laidOut Or adjusting Then Exit Sub
    adjusting = True
    If Me.Width < 386 Then Me.Width = 386
    If Me.Height < 350 Then Me.Height = 350
    Dim contentWidth As Single, contentBottom As Single
    contentWidth = Me.InsideWidth
    contentBottom = Me.InsideHeight - 17
    lblConnection.Width = contentWidth - 32
    lblScope.Width = contentWidth - 32
    txtChat.Width = contentWidth - 32
    txtChat.Height = contentBottom - txtChat.Top - 64
    lblStatus.Top = contentBottom - 58
    lblStatus.Width = contentWidth - 32
    txtRequest.Top = contentBottom - 41
    txtRequest.Width = contentWidth - 138
    btnSend.Left = contentWidth - 114
    btnSend.Top = contentBottom - 41
    LayoutTranscript Me, txtChat, transcriptHandle
    adjusting = False
End Sub

Private Sub UpdateSelection()
    lblScope.Caption = SelectionCaption()
End Sub

Private Sub AppendChat(ByVal author As String, ByVal message As String)
    If Len(Trim$(message)) = 0 Then Exit Sub
    If busy And author = "Ассистент" Then
        message = message & vbCrLf & "Завершено в " & Format$(Now, "hh:nn:ss") & "  ·  Затрачено " & ElapsedText(ElapsedSeconds())
    End If
    If Len(txtChat.Text) > 45000 Then
        Dim boundary As Long
        boundary = InStr(10000, txtChat.Text, vbCrLf & vbCrLf)
        If boundary > 0 Then txtChat.Text = Mid$(txtChat.Text, boundary + 4)
    End If
    txtChat.Text = txtChat.Text & vbCrLf & vbCrLf & author & ": " & message
    txtChat.SelStart = Len(txtChat.Text)
    txtChat.SelLength = 0
    UpdateTranscript transcriptHandle, txtChat.Text
End Sub

Public Sub NoteAssistantUndo(ByVal message As String)
    AppendChat "Ассистент", message
End Sub

Private Sub RefreshConnection()
    lblConnection.Caption = ConnectionMessage(LocalPort(), LocalModel(), ready)
    If ready Then
        lblConnection.ForeColor = RGB(20, 99, 69)
    Else
        lblConnection.ForeColor = RGB(132, 76, 28)
    End If
End Sub

Private Sub UpdateSend()
    btnSend.Enabled = Not busy And Len(Trim$(txtRequest.Text)) > 0 And TypeName(Application.ActiveSheet) = "Worksheet"
End Sub

Private Sub ContextChanged()
    previousTurn = ""
    savedFilter = ""
    If busy Then contextChangedWhileWaiting = True
    UpdateSelection
    UpdateSend
End Sub

Private Sub excelEvents_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    ContextChanged
End Sub

Private Sub excelEvents_SheetActivate(ByVal Sh As Object)
    ContextChanged
End Sub

Private Sub excelEvents_WorkbookActivate(ByVal Wb As Workbook)
    ContextChanged
End Sub

Private Sub excelEvents_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    previousTurn = ""
    savedFilter = ""
    If busy Then contextChangedWhileWaiting = True
    InvalidateAssistantUndo
End Sub

Private Sub txtRequest_Change()
    If Not navigating Then requestIndex = requests.Count + 1
    UpdateSend
End Sub

Private Sub txtRequest_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If Shift = 2 And KeyCode = vbKeyM Then
        KeyCode = 0
        imgMode_Click
        Exit Sub
    End If
    If Shift = 2 And KeyCode = vbKeyZ And Len(txtRequest.Text) = 0 Then
        If AssistantUndoAvailable() Then
            KeyCode = 0
            UndoAssistantChange
            Exit Sub
        End If
    End If
    If Shift = 0 And (KeyCode = vbKeyUp Or KeyCode = vbKeyDown) Then
        If InStr(txtRequest.Text, vbLf) = 0 Or requestIndex <= requests.Count Then
            BrowseRequests KeyCode
            KeyCode = 0
            Exit Sub
        End If
    End If
    If KeyCode = vbKeyReturn And (Shift And 1) = 0 Then
        KeyCode = 0
        If btnSend.Enabled Then btnSend_Click
    End If
End Sub

Private Sub BrowseRequests(ByVal key As Long)
    If requests.Count = 0 Then Exit Sub
    If key = vbKeyUp Then
        If requestIndex = requests.Count + 1 Then draft = txtRequest.Text
        If requestIndex > 1 Then requestIndex = requestIndex - 1
    ElseIf requestIndex <= requests.Count Then
        requestIndex = requestIndex + 1
    Else
        Exit Sub
    End If
    navigating = True
    If requestIndex > requests.Count Then
        txtRequest.Text = draft
    Else
        txtRequest.Text = requests(requestIndex)
    End If
    txtRequest.SelStart = Len(txtRequest.Text)
    navigating = False
End Sub

Private Sub UpdateMode()
    lblAnalysis.Font.Bold = Not editing
    lblEdit.Font.Bold = editing
    imgMode.Visible = Not editing
    imgEditing.Visible = editing
    imgEditing.ControlTipText = "Перейти в анализ"
    imgMode.ControlTipText = "Перейти в редактирование"
End Sub

Private Sub imgEditing_Click()
    imgMode_Click
End Sub

Private Sub imgMode_Click()
    If busy Then Exit Sub
    ResetActionMemory
    previousTurn = ""
    savedFilter = ""
    editing = Not editing
    UpdateMode
End Sub

Private Sub lblAnalysis_Click()
    If editing Then imgMode_Click
End Sub

Private Sub lblEdit_Click()
    If Not editing Then imgMode_Click
End Sub

Private Sub btnSettings_Click()
    If busy Then Exit Sub
    previousTurn = ""
    savedFilter = ""
    frmLocalSettings.Show vbModal
    RefreshConnection
End Sub

Private Sub btnHelp_Click()
    If busy Then Exit Sub
    frmLocalHelp.Show vbModal
End Sub

Private Function ElapsedText(ByVal seconds As Long) As String
    ElapsedText = Format$(seconds \ 60, "00") & ":" & Format$(seconds Mod 60, "00")
End Function

Private Function ElapsedSeconds() As Long
    Dim elapsed As Double
    elapsed = Timer - startedAt
    If elapsed < 0 Then elapsed = elapsed + 86400
    ElapsedSeconds = Fix(elapsed)
End Function

Public Sub UpdateElapsed()
    Dim seconds As Long
    seconds = ElapsedSeconds()
    If seconds = lastSecond Then Exit Sub
    lastSecond = seconds
    lblStatus.Caption = "Модель отвечает…  " & ElapsedText(seconds)
End Sub

Private Sub btnSend_Click()
    If Not btnSend.Enabled Then Exit Sub
    Dim request As String, reply As String, commands As String
    Dim origin As Worksheet, analysisOnly As Boolean, colon As Long, registerUndo As Boolean
    Dim summary As String, result As String
    On Error GoTo Failed
    request = Trim$(txtRequest.Text)
    requests.Add request
    If requests.Count > 100 Then requests.Remove 1
    requestIndex = requests.Count + 1
    draft = ""
    AppendChat "Вы", request
    txtRequest.Text = ""
    lblStatus.Caption = ""
    analysisOnly = Not editing Or NeedsAnalysis(request)

    contextChangedWhileWaiting = False
    startedAt = Timer
    busy = True
    UpdateSend
    reply = ClarifyAction(request)
    If Len(reply) = 0 Then
        If RouteAction(request, Not analysisOnly, reply, registerUndo) Then
            previousTurn = request & vbCrLf & reply
            savedFilter = ""
            AppendChat "Ассистент", reply
            GoTo Finished
        End If
    Else
        AppendChat "Ассистент", reply
        GoTo Finished
    End If
    If Not ready Then RefreshConnection
    If Not ready Then
        AppendChat "Ассистент", lblConnection.Caption
        txtRequest.Text = request
        GoTo Finished
    End If
    Set origin = Application.ActiveSheet
    lastSecond = -1
    UpdateElapsed
    reply = SendLocalRequest(request, analysisOnly, Me, previousTurn, Len(savedFilter) > 0)
    lblStatus.Caption = ""
    colon = InStr(1, reply, "```commands", vbTextCompare)
    If analysisOnly Then
        If contextChangedWhileWaiting Then
            AppendChat "Ассистент", "Область изменилась во время расчёта. Повторите запрос."
            GoTo Finished
        End If
        Dim nextFilter As String
        nextFilter = savedFilter
        reply = AnalyzeReply(reply, nextFilter)
        savedFilter = nextFilter
        If colon > 0 Then
            reply = Trim$(Left$(reply, colon - 1))
            If Len(reply) = 0 Then reply = "Модель вернула команды вместо анализа. Переформулируйте вопрос."
        End If
        previousTurn = "Пользователь: " & Left$(request, 450) & vbCrLf & "Ассистент: " & Left$(reply, 650)
        AppendChat "Ассистент", reply
        GoTo Finished
    End If
    If contextChangedWhileWaiting Or Not Application.ActiveSheet Is origin Then
        AppendChat "Ассистент", "Книга, данные или выделение изменились во время запроса. Отправьте его снова."
        GoTo Finished
    End If
    commands = ExtractCommands(reply)
    If Len(Trim$(Replace(Replace(commands, vbCr, ""), vbLf, ""))) = 0 Then
        AppendChat "Ассистент", reply
        GoTo Finished
    End If
    summary = EditBoundary(request, commands, Application.Selection)
    If Len(summary) > 0 Then
        AppendChat "Ассистент", summary
        GoTo Finished
    End If
    summary = PreviewText(commands, origin)
    If Left$(summary, Len(PreviewErrorPrefix)) = PreviewErrorPrefix Then
        AppendChat "Ассистент", summary
        GoTo Finished
    End If
    result = ApplyReversible(commands, origin)
    registerUndo = result Like "Выполнено действий: * из *"
    If registerUndo Then result = result & "." & vbCrLf & summary
    AppendChat "Ассистент", result
Finished:
    busy = False
    lblStatus.Caption = ""
    UpdateSelection
    UpdateSend
    If Me.Visible Then txtRequest.SetFocus
    If registerUndo Then RegisterAssistantUndo
    Exit Sub
Failed:
    Dim failure As String
    failure = Err.Description
    RefreshConnection
    AppendChat "Ассистент", "Не удалось выполнить запрос. " & failure
    Resume Finished
End Sub
