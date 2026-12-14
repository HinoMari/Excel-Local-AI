Option Explicit

Private laidOut As Boolean
Private adjusting As Boolean

Private Sub UserForm_Initialize()
    StyleAssistantForm Me
    txtHelp.Text = "Как запустить LM Studio?" & vbCrLf & _
        "Загрузите модель, откройте Developer и запустите сервер. Порт по умолчанию — 1234." & vbCrLf & vbCrLf & _
        "Какие данные получает модель?" & vbCrLf & _
        "Модель получает до 30 строк и 10 столбцов выделения или фрагменты видимых листов. Для расчёта по всей таблице выделите её с заголовками. Сверяйте диапазон и условия под ответом." & vbCrLf & vbCrLf & _
        "Как работают режимы?" & vbCrLf & _
        "«Анализ» отвечает без правок. В «Редактировании» правки применяются автоматически после ответа модели. Ctrl+Z отменяет последнюю применённую правку." & vbCrLf & vbCrLf & _
        "Как повторить запрос?" & vbCrLf & _
        "В поле ввода нажмите ↑ для предыдущего запроса и ↓ для следующего. Ctrl+M переключает режим." & vbCrLf & vbCrLf & _
        "Что делать при ошибке?" & vbCrLf & _
        "Откройте настройки и нажмите «Обновить и проверить». Если связь есть, уточните запрос и нужный диапазон."
    laidOut = True
    UserForm_Resize
End Sub

Private Sub UserForm_Activate()
    EnableAssistantResize Me.Caption
End Sub

Private Sub UserForm_Resize()
    If Not laidOut Or adjusting Then Exit Sub
    adjusting = True
    If Me.Width < 320 Then Me.Width = 320
    If Me.Height < 230 Then Me.Height = 230
    txtHelp.Width = Me.InsideWidth - 32
    txtHelp.Height = Me.InsideHeight - txtHelp.Top - 48
    btnClose.Left = Me.InsideWidth - 116
    btnClose.Top = Me.InsideHeight - 37
    adjusting = False
End Sub

Private Sub btnClose_Click()
    Unload Me
End Sub
