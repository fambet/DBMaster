Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

Private Sub ElencoAtletiExcel_Click()
    Call ElencoAtletiToExcel
End Sub

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click
    DoCmd.Close
Exit_Esci_Click:
    Exit Sub

Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Esci_Click
End Sub

Private Sub Form_Activate()
    LocalitàTxt = Forms!ImpostaLocalitàMeeting!CercaLocalità.Column(1)
End Sub

Private Sub Form_Close()
    DoCmd.SetWarnings False
    If Not IsNull(Me.OpenArgs) Then
        On Error GoTo Err_Form_Close
        Me.OpenArgs.SetFocus
    Else
        DoCmd.OpenForm "Inizio"
    End If
    DoCmd.SetWarnings True
Exit_Form_Close:
    Exit Sub
Err_Form_Close:
    DoCmd.OpenForm (Me.OpenArgs)
    Resume Next
End Sub

Private Sub Stampa_Click()
On Error GoTo Err_Stampa_Click
    Dim stDocName As String
    'If FileHtml Then
        'Risposta = MiglioriPrestazioniHtml()
    'End If
    stDocName = "ElencoAtleti"
    DoCmd.OpenReport stDocName, acViewPreview
Exit_Stampa_Click:
    DoCmd.SetWarnings True
    Exit Sub
Err_Stampa_Click:
    GestisciErrore "Stampa_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Stampa_Click
End Sub
