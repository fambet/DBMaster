Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database
Option Explicit

' =============================================================================
' StampaClassificaCombinata - stampa di una classifica combinata a punti
' (26/12/2026). Non si apre da sola: prima ClCombCalcola prepara la classifica in
' memoria, poi la query del report e le sue caselle la leggono con le funzioni
' ClComb... di modClassificheCombinate. Si usa dai pulsanti Anteprima e PDF
' della maschera ClassificheCombinateDef.
' =============================================================================

Private Sub Report_Open(Cancel As Integer)
    ImpostaLoghiReport Me                  ' loghi del comitato (modPercorsi)
End Sub

' Report aperto direttamente, senza una classifica calcolata.
Private Sub Report_NoData(Cancel As Integer)
    MsgBox "Aprire questa stampa dalla maschera Classifiche combinate a punti.", vbInformation, "Classifiche combinate a punti"
    Cancel = True
End Sub
