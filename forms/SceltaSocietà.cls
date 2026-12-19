Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit
Dim NomeForm As String
Dim nomeControllo As String
Dim Codice As String

Private Sub Form_Activate()
    Dim FineParametro1 As Integer
    On Error Resume Next
    FineParametro1 = InStr(1, Me.OpenArgs, ";")
    NomeForm = mID(Me.OpenArgs, 1, FineParametro1 - 1)
    nomeControllo = mID(Me.OpenArgs, FineParametro1 + 1)
End Sub
Private Sub Form_Close()
    'On Error Resume Next
    'If NomeForm <> "" Then
        'If Not IsNull(Codice) Then
            'Forms(NomeForm)(NomeControllo) = Codice
        'End If
        'DoCmd.OpenForm (NomeForm)
    'End If
End Sub

Private Sub Form_Current()
    Codice = Me.CodSocietà
End Sub

Private Sub Form_DblClick(Cancel As Integer)
    DoCmd.Close
End Sub
Private Sub Esci_Click()
On Error GoTo Err_Esci_Click

    Me.Visible = False
    'DoCmd.Close

Exit_Esci_Click:
    Exit Sub

Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Esci_Click

End Sub
