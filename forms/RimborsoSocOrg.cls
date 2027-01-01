Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click
    DoCmd.Close
Exit_Esci_Click:
    Exit Sub
Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Esci_Click

End Sub

Private Sub SocietàOspitante_NotInList(NewData As String, Response As Integer)
    DoCmd.CancelEvent
    Response = acDataErrContinue
    DoCmd.OpenForm "SceltaSocietà", , , "Società Like '*" & NewData & "*'", , , Me.Name & ";" & "SocietàOspitante"
End Sub

Private Sub Stampa_Click()
On Error GoTo Err_Stampa_Click

    Dim stDocName As String

    stDocName = "VisiteMediche"
    DoCmd.OpenReport stDocName, acPreview

Exit_Stampa_Click:
    Exit Sub

Err_Stampa_Click:
    GestisciErrore "Stampa_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Stampa_Click

End Sub
