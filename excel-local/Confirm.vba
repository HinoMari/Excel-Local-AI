Option Explicit

Public Accepted As Boolean

Private Sub UserForm_Initialize()
    StyleAssistantForm Me
    btnCancel.Cancel = True
End Sub

Public Sub ShowProposal(ByVal text As String)
    Accepted = False
    txtProposal.Text = text & vbCrLf
    Me.Show vbModal
End Sub

Private Sub btnApply_Click()
    Accepted = True
    Me.Hide
End Sub

Private Sub btnCancel_Click()
    Accepted = False
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        btnCancel_Click
    End If
End Sub
