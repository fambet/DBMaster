Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database   'Utilizza il tipo di ordinamento del database per i confronti fra stringhe
Option Explicit   ' obbligo di dichiarare le variabili (revisione fase 2, 16/12/2026)

Private Sub IntestazionePagina0_Format(Cancel As Integer, FormatCount As Integer)
    Me.Titolo1 = "CLASSIFICA INDIVIDUALE - ASSOLUTA " & Forms!ClassificheStagionali!TipoCampionato.Column(1)
    Me.Titolo2 = "Aggiornamento alla manifestazione di " & Forms!ClassificheStagionali!UltimaManifestazione & " - " & Forms!ClassificheStagionali!UltimaData
End Sub
