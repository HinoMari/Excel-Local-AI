Option Explicit

Public Sub StyleAssistantForm(ByVal form As Object)
    Dim item As Object
    For Each item In form.Controls
        If TypeName(item) <> "Image" Then
            item.Font.Name = "Segoe UI"
            item.Font.Size = 10
        End If
        Select Case item.Tag
            Case "title"
                item.Font.Size = 20
                item.Font.Bold = True
            Case "heading", "primary"
                item.Font.Bold = True
            Case "small"
                item.Font.Size = 9
        End Select
    Next item
End Sub

Public Sub ShowAIAssistant()
    frmLocalChat.Show vbModeless
End Sub

Public Sub OpenAssistant(ByVal control As Office.IRibbonControl)
    ShowAIAssistant
End Sub

Public Sub OpenLocalSettings(ByVal control As Office.IRibbonControl)
    frmLocalSettings.Show vbModal
End Sub

Public Sub OpenLocalHelp(ByVal control As Office.IRibbonControl)
    frmLocalHelp.Show vbModal
End Sub
