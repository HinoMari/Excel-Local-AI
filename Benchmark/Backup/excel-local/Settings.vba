Option Explicit

Private Sub UserForm_Initialize()
    StyleAssistantForm Me
    txtPort.Text = LocalPort()
    cmbModel.Text = LocalModel()
    LoadModels
End Sub

Private Sub LoadModels()
    Dim items As Collection, item As Variant, previous As String, ready As Boolean
    previous = cmbModel.Text
    If Not ValidPort(Trim$(txtPort.Text)) Then
        lblResult.Caption = "Введите порт от 1 до 65535."
        Exit Sub
    End If
    On Error GoTo Unavailable
    Set items = LoadedModels(Trim$(txtPort.Text))
    cmbModel.Clear
    For Each item In items
        cmbModel.AddItem item
        If item = previous Then ready = True
    Next item
    cmbModel.Text = previous
    If ready Then
        lblResult.Caption = "Подключено. Модель готова."
    Else
        lblResult.Caption = "Выберите загруженную модель или загрузите её в LM Studio."
    End If
    Exit Sub
Unavailable:
    lblResult.Caption = "Сервер недоступен. Запустите его в LM Studio и обновите список."
End Sub

Private Sub btnRefresh_Click()
    LoadModels
End Sub

Private Sub btnSave_Click()
    On Error GoTo Failed
    SaveLocalConnection Trim$(txtPort.Text), Trim$(cmbModel.Text)
    Unload Me
    Exit Sub
Failed:
    lblResult.Caption = "Укажите порт от 1 до 65535 и название модели."
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
