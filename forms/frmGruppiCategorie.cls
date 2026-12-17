Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub Esci_Click()
On Error GoTo Err_Esci_Click
    DoCmd.OpenQuery "cmdAggGruppoCategoriaAtleti"
    DoCmd.Close
Exit_Esci_Click:
    Exit Sub
Err_Esci_Click:
    GestisciErrore "Esci_Click"   ' revisione: messaggio + registro + ripristino avvisi (era: MsgBox Err.Description)
    Resume Exit_Esci_Click
End Sub

Private Sub Form_Close()
    'DoCmd.SetWarnings False
    Call ChiudiMaschera(Me.OpenArgs, Me.Name)
End Sub
